"""Idempotent, retried GitHub Release resolution and publication helper."""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
import time
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

_HTTP_STATUS_LINE_RE = re.compile(r"^HTTP/\d(?:\.\d)?\s+(\d{3})\b")
_HTTP_STATUS_ANY_RE = re.compile(r"\bHTTP(?:/\d(?:\.\d)?)?\s+(\d{3})\b")
_NON_RETRYABLE_HTTP_STATUSES = frozenset({401, 403})


@dataclass(frozen=True)
class CommandResult:
    """Captured result from invoking an external CLI command."""

    returncode: int
    stdout: str = ""
    stderr: str = ""


CommandRunner = Callable[[list[str]], CommandResult]
SleepFn = Callable[[float], None]


@dataclass(frozen=True)
class ReleaseTarget:
    """Resolved release action for the current workflow run."""

    mode: Literal["new", "recover", "none"]
    released: bool
    tag: str


class ReleasePublishError(RuntimeError):
    """Raised when GitHub Release resolution or publication cannot complete."""


def _run_command(args: list[str]) -> CommandResult:
    completed = subprocess.run(args, capture_output=True, text=True, check=False)
    return CommandResult(
        returncode=completed.returncode,
        stdout=completed.stdout,
        stderr=completed.stderr,
    )


def _format_failure(result: CommandResult) -> str:
    detail = (result.stderr or result.stdout).strip()
    if detail:
        return detail
    return f"exit code {result.returncode}"


def extract_http_status(stdout: str, stderr: str) -> int | None:
    """Extract an HTTP status code from `gh` command output."""
    first_line = stdout.splitlines()[0] if stdout else ""
    if match := _HTTP_STATUS_LINE_RE.match(first_line):
        return int(match.group(1))
    if match := _HTTP_STATUS_ANY_RE.search(stderr):
        return int(match.group(1))
    if match := _HTTP_STATUS_ANY_RE.search(stdout):
        return int(match.group(1))
    return None


def release_exists(
    repo: str,
    tag: str,
    *,
    run: CommandRunner = _run_command,
    sleep: SleepFn = time.sleep,
    max_attempts: int = 5,
    base_delay: float = 2.0,
) -> bool:
    """Return whether a GitHub Release exists for `tag`, retrying transient errors."""
    if max_attempts < 1:
        raise ValueError("max_attempts must be >= 1")

    cmd = ["gh", "api", "--include", f"repos/{repo}/releases/tags/{tag}"]
    last_detail = ""
    for attempt in range(max_attempts):
        result = run(cmd)
        if result.returncode == 0:
            return True

        status = extract_http_status(result.stdout, result.stderr)
        if status == 404:
            return False

        last_detail = _format_failure(result)
        if status in _NON_RETRYABLE_HTTP_STATUSES:
            raise ReleasePublishError(
                f"Non-retryable error checking GitHub Release `{tag}` in `{repo}` "
                f"(HTTP {status}): {last_detail}"
            )

        if attempt + 1 < max_attempts:
            delay = base_delay * (2**attempt)
            print(
                f"Transient error checking GitHub Release `{tag}` "
                f"(attempt {attempt + 1}/{max_attempts}): {last_detail}; retrying in {delay:.1f}s",
                file=sys.stderr,
            )
            sleep(delay)

    raise ReleasePublishError(
        f"Failed to check GitHub Release `{tag}` in `{repo}` after {max_attempts} attempts: "
        f"{last_detail}"
    )


def resolve_release_target(
    *,
    repo: str,
    psr_released: bool,
    psr_tag: str,
    republish_tag: str,
    latest_tag: str,
    run: CommandRunner = _run_command,
    sleep: SleepFn = time.sleep,
    max_attempts: int = 5,
    base_delay: float = 2.0,
) -> ReleaseTarget:
    """Decide whether to publish a new release, recover an existing tag, or do nothing."""
    republish_tag = republish_tag.strip()
    psr_tag = psr_tag.strip()
    latest_tag = latest_tag.strip()

    if republish_tag:
        return ReleaseTarget(mode="recover", released=True, tag=republish_tag)

    if psr_released:
        if not psr_tag:
            raise ReleasePublishError(
                "python-semantic-release reported `released=true` without a tag"
            )
        return ReleaseTarget(mode="new", released=True, tag=psr_tag)

    if latest_tag and not release_exists(
        repo,
        latest_tag,
        run=run,
        sleep=sleep,
        max_attempts=max_attempts,
        base_delay=base_delay,
    ):
        return ReleaseTarget(mode="recover", released=True, tag=latest_tag)

    return ReleaseTarget(mode="none", released=False, tag="")


def collect_dist_files(dist_dir: Path) -> list[Path]:
    """Return sorted non-hidden distribution files in `dist_dir`."""
    if not dist_dir.is_dir():
        raise ReleasePublishError(f"Distribution directory does not exist: {dist_dir}")

    files = sorted(
        path for path in dist_dir.iterdir() if path.is_file() and not path.name.startswith(".")
    )
    if not files:
        raise ReleasePublishError(f"No distribution files found in {dist_dir}")
    return files


def _ensure_release_created(
    *,
    repo: str,
    tag: str,
    run: CommandRunner,
    sleep: SleepFn,
    max_attempts: int,
    base_delay: float,
) -> None:
    if release_exists(
        repo,
        tag,
        run=run,
        sleep=sleep,
        max_attempts=max_attempts,
        base_delay=base_delay,
    ):
        print(f"GitHub Release `{tag}` already exists; skipping creation.", file=sys.stderr)
        return

    cmd = [
        "gh",
        "release",
        "create",
        tag,
        "--repo",
        repo,
        "--title",
        tag,
        "--generate-notes",
        "--verify-tag",
    ]
    last_detail = ""
    for attempt in range(max_attempts):
        result = run(cmd)
        if result.returncode == 0:
            if result.stdout.strip():
                print(result.stdout.strip())
            return

        status = extract_http_status(result.stdout, result.stderr)
        last_detail = _format_failure(result)
        if status in _NON_RETRYABLE_HTTP_STATUSES:
            raise ReleasePublishError(
                f"Non-retryable error creating GitHub Release `{tag}` in `{repo}` "
                f"(HTTP {status}): {last_detail}"
            )

        try:
            if release_exists(
                repo,
                tag,
                run=run,
                sleep=sleep,
                max_attempts=1,
                base_delay=0.0,
            ):
                print(
                    f"GitHub Release `{tag}` exists after failed create response; continuing.",
                    file=sys.stderr,
                )
                return
        except ReleasePublishError:
            pass

        if attempt + 1 < max_attempts:
            delay = base_delay * (2**attempt)
            print(
                f"Failed to create GitHub Release `{tag}` "
                f"(attempt {attempt + 1}/{max_attempts}): {last_detail}; retrying in {delay:.1f}s",
                file=sys.stderr,
            )
            sleep(delay)

    raise ReleasePublishError(
        f"Failed to create GitHub Release `{tag}` in `{repo}` after {max_attempts} attempts: "
        f"{last_detail}"
    )


def _upload_release_assets(
    *,
    repo: str,
    tag: str,
    files: list[Path],
    run: CommandRunner,
    sleep: SleepFn,
    max_attempts: int,
    base_delay: float,
) -> None:
    cmd = [
        "gh",
        "release",
        "upload",
        tag,
        *(str(path) for path in files),
        "--repo",
        repo,
        "--clobber",
    ]
    last_detail = ""
    for attempt in range(max_attempts):
        result = run(cmd)
        if result.returncode == 0:
            return

        status = extract_http_status(result.stdout, result.stderr)
        last_detail = _format_failure(result)
        if status in _NON_RETRYABLE_HTTP_STATUSES:
            raise ReleasePublishError(
                f"Non-retryable error uploading assets to GitHub Release `{tag}` in `{repo}` "
                f"(HTTP {status}): {last_detail}"
            )

        if attempt + 1 < max_attempts:
            delay = base_delay * (2**attempt)
            print(
                f"Failed to upload assets to GitHub Release `{tag}` "
                f"(attempt {attempt + 1}/{max_attempts}): {last_detail}; retrying in {delay:.1f}s",
                file=sys.stderr,
            )
            sleep(delay)

    raise ReleasePublishError(
        f"Failed to upload assets to GitHub Release `{tag}` in `{repo}` after "
        f"{max_attempts} attempts: {last_detail}"
    )


def publish_github_release(
    *,
    repo: str,
    tag: str,
    dist_dir: Path,
    run: CommandRunner = _run_command,
    sleep: SleepFn = time.sleep,
    max_attempts: int = 5,
    base_delay: float = 2.0,
) -> None:
    """Ensure the GitHub Release for `tag` exists and upload `dist_dir` assets."""
    if max_attempts < 1:
        raise ValueError("max_attempts must be >= 1")

    files = collect_dist_files(dist_dir)
    _ensure_release_created(
        repo=repo,
        tag=tag,
        run=run,
        sleep=sleep,
        max_attempts=max_attempts,
        base_delay=base_delay,
    )
    _upload_release_assets(
        repo=repo,
        tag=tag,
        files=files,
        run=run,
        sleep=sleep,
        max_attempts=max_attempts,
        base_delay=base_delay,
    )


def _write_github_output(path: Path, values: dict[str, str]) -> None:
    with path.open("a", encoding="utf-8") as handle:
        for key, value in values.items():
            handle.write(f"{key}={value}\n")


def _parse_bool(raw: str) -> bool:
    return raw.strip().lower() == "true"


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Resolve and idempotently publish GitHub Releases with retries."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    resolve_parser = subparsers.add_parser(
        "resolve",
        help="Resolve whether to create a new release, recover an existing tag, or skip.",
    )
    resolve_parser.add_argument("--repo", default=os.environ.get("GITHUB_REPOSITORY", ""))
    resolve_parser.add_argument("--psr-released", default="false")
    resolve_parser.add_argument("--psr-tag", default="")
    resolve_parser.add_argument("--republish-tag", default="")
    resolve_parser.add_argument("--latest-tag", default="")
    resolve_parser.add_argument("--github-output", type=Path, default=None)
    resolve_parser.add_argument("--max-attempts", type=int, default=5)
    resolve_parser.add_argument("--base-delay", type=float, default=2.0)

    publish_parser = subparsers.add_parser(
        "publish",
        help="Create the GitHub Release (if missing) and upload distribution assets.",
    )
    publish_parser.add_argument("--repo", default=os.environ.get("GITHUB_REPOSITORY", ""))
    publish_parser.add_argument("--tag", required=True)
    publish_parser.add_argument("--dist-dir", type=Path, default=Path("dist"))
    publish_parser.add_argument("--max-attempts", type=int, default=5)
    publish_parser.add_argument("--base-delay", type=float, default=2.0)

    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI entry point for release workflow steps."""
    args = _build_parser().parse_args(argv)
    if not args.repo:
        raise SystemExit("--repo (or GITHUB_REPOSITORY) is required")

    if args.command == "resolve":
        target = resolve_release_target(
            repo=args.repo,
            psr_released=_parse_bool(args.psr_released),
            psr_tag=args.psr_tag,
            republish_tag=args.republish_tag,
            latest_tag=args.latest_tag,
            run=_run_command,
            sleep=time.sleep,
            max_attempts=args.max_attempts,
            base_delay=args.base_delay,
        )
        outputs = {
            "mode": target.mode,
            "released": "true" if target.released else "false",
            "tag": target.tag,
        }
        if args.github_output is not None:
            _write_github_output(args.github_output, outputs)
        else:
            for key, value in outputs.items():
                print(f"{key}={value}")
        return 0

    publish_github_release(
        repo=args.repo,
        tag=args.tag,
        dist_dir=args.dist_dir,
        run=_run_command,
        sleep=time.sleep,
        max_attempts=args.max_attempts,
        base_delay=args.base_delay,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
