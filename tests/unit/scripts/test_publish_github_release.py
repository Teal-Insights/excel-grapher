from __future__ import annotations

from pathlib import Path

import pytest

from scripts.publish_github_release import (
    CommandResult,
    ReleasePublishError,
    ReleaseTarget,
    collect_dist_files,
    extract_http_status,
    main,
    publish_github_release,
    release_exists,
    resolve_release_target,
)


class FakeRunner:
    """Scripted command runner for deterministic CLI unit tests."""

    def __init__(self, responses: list[CommandResult]) -> None:
        self._responses = list(responses)
        self.calls: list[list[str]] = []

    def __call__(self, args: list[str]) -> CommandResult:
        self.calls.append(list(args))
        if not self._responses:
            raise AssertionError(f"Unexpected extra command invocation: {args}")
        return self._responses.pop(0)


def _create_dist(tmp_path: Path) -> Path:
    dist_dir = tmp_path / "dist"
    dist_dir.mkdir()
    (dist_dir / ".gitignore").write_text("*\n", encoding="utf-8")
    (dist_dir / "excel_grapher-25.9.0-py3-none-any.whl").write_bytes(b"wheel")
    (dist_dir / "excel_grapher-25.9.0.tar.gz").write_bytes(b"sdist")
    return dist_dir


def test_extract_http_status_from_headers_and_stderr() -> None:
    assert extract_http_status("HTTP/2.0 404 Not Found\r\nServer: github.com\r\n", "") == 404
    assert extract_http_status("HTTP/1.1 200 OK\n", "") == 200
    assert (
        extract_http_status(
            "",
            "HTTP 500 (https://api.github.com/repos/Teal-Insights/excel-grapher/releases)\n",
        )
        == 500
    )
    assert extract_http_status("", "gh: Validation Failed (HTTP 422)\n") == 422
    assert extract_http_status("", "dial tcp: lookup api.github.com: i/o timeout") is None


def test_collect_dist_files_excludes_dotfiles_and_directories(tmp_path: Path) -> None:
    dist_dir = _create_dist(tmp_path)
    (dist_dir / "subdir").mkdir()

    files = collect_dist_files(dist_dir)

    assert [p.name for p in files] == [
        "excel_grapher-25.9.0-py3-none-any.whl",
        "excel_grapher-25.9.0.tar.gz",
    ]


def test_collect_dist_files_raises_when_no_artifacts_present(tmp_path: Path) -> None:
    dist_dir = tmp_path / "dist"
    dist_dir.mkdir()
    (dist_dir / ".gitignore").write_text("*\n", encoding="utf-8")

    with pytest.raises(ReleasePublishError, match="No distribution files"):
        collect_dist_files(dist_dir)


def test_release_exists_distinguishes_200_404_and_retries_500() -> None:
    sleeps: list[float] = []
    runner = FakeRunner(
        [
            CommandResult(1, "HTTP/2.0 500 Internal Server Error\n", "gh: HTTP 500"),
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
        ]
    )

    exists = release_exists(
        "Teal-Insights/excel-grapher",
        "v25.9.0",
        run=runner,
        sleep=sleeps.append,
        max_attempts=3,
        base_delay=1.5,
    )

    assert exists is False
    assert sleeps == [1.5]
    assert len(runner.calls) == 2


def test_release_exists_fails_immediately_on_403_without_assuming_missing() -> None:
    sleeps: list[float] = []
    runner = FakeRunner(
        [
            CommandResult(1, "HTTP/2.0 403 Forbidden\n", "gh: Resource not accessible (HTTP 403)"),
        ]
    )

    with pytest.raises(ReleasePublishError, match="403"):
        release_exists(
            "Teal-Insights/excel-grapher",
            "v25.9.0",
            run=runner,
            sleep=sleeps.append,
        )

    assert sleeps == []
    assert len(runner.calls) == 1


def test_resolve_release_target_prefers_explicit_republish_tag() -> None:
    runner = FakeRunner([])

    target = resolve_release_target(
        repo="Teal-Insights/excel-grapher",
        psr_released=False,
        psr_tag="",
        republish_tag="v25.9.0",
        latest_tag="v25.9.0",
        run=runner,
        sleep=lambda _: None,
    )

    assert target == ReleaseTarget(mode="recover", released=True, tag="v25.9.0")
    assert runner.calls == []


def test_resolve_release_target_returns_new_when_psr_released() -> None:
    runner = FakeRunner([])

    target = resolve_release_target(
        repo="Teal-Insights/excel-grapher",
        psr_released=True,
        psr_tag="v25.10.0",
        republish_tag="",
        latest_tag="v25.9.0",
        run=runner,
        sleep=lambda _: None,
    )

    assert target == ReleaseTarget(mode="new", released=True, tag="v25.10.0")
    assert runner.calls == []


def test_resolve_release_target_recovers_latest_tag_missing_github_release() -> None:
    runner = FakeRunner(
        [
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
        ]
    )

    target = resolve_release_target(
        repo="Teal-Insights/excel-grapher",
        psr_released=False,
        psr_tag="",
        republish_tag="",
        latest_tag="v25.9.0",
        run=runner,
        sleep=lambda _: None,
    )

    assert target == ReleaseTarget(mode="recover", released=True, tag="v25.9.0")


def test_resolve_release_target_is_noop_when_latest_tag_already_released() -> None:
    runner = FakeRunner([CommandResult(0, "HTTP/2.0 200 OK\n{}")])

    target = resolve_release_target(
        repo="Teal-Insights/excel-grapher",
        psr_released=False,
        psr_tag="",
        republish_tag="",
        latest_tag="v25.9.0",
        run=runner,
        sleep=lambda _: None,
    )

    assert target == ReleaseTarget(mode="none", released=False, tag="")


def test_publish_github_release_retries_transient_500_then_uploads_assets(tmp_path: Path) -> None:
    dist_dir = _create_dist(tmp_path)
    sleeps: list[float] = []
    runner = FakeRunner(
        [
            # Initial existence check -> 404
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
            # First create attempt -> HTTP 500
            CommandResult(
                1,
                "",
                "HTTP 500 (https://api.github.com/repos/Teal-Insights/excel-grapher/releases)\n",
            ),
            # Re-check after 500 -> still 404
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
            # Second create attempt -> success
            CommandResult(
                0,
                "https://github.com/Teal-Insights/excel-grapher/releases/tag/v25.9.0\n",
            ),
            # Asset upload -> success
            CommandResult(0, ""),
        ]
    )

    publish_github_release(
        repo="Teal-Insights/excel-grapher",
        tag="v25.9.0",
        dist_dir=dist_dir,
        run=runner,
        sleep=sleeps.append,
        max_attempts=4,
        base_delay=2.0,
    )

    assert sleeps == [2.0]
    create_call = runner.calls[1]
    assert create_call == [
        "gh",
        "release",
        "create",
        "v25.9.0",
        "--repo",
        "Teal-Insights/excel-grapher",
        "--title",
        "v25.9.0",
        "--generate-notes",
        "--verify-tag",
    ]
    upload_call = runner.calls[4]
    assert upload_call == [
        "gh",
        "release",
        "upload",
        "v25.9.0",
        str(dist_dir / "excel_grapher-25.9.0-py3-none-any.whl"),
        str(dist_dir / "excel_grapher-25.9.0.tar.gz"),
        "--repo",
        "Teal-Insights/excel-grapher",
        "--clobber",
    ]


def test_publish_github_release_handles_500_when_release_was_created_server_side(
    tmp_path: Path,
) -> None:
    dist_dir = _create_dist(tmp_path)
    sleeps: list[float] = []
    runner = FakeRunner(
        [
            # Initial check -> 404
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
            # Create fails with 500 even though server created it
            CommandResult(1, "", "HTTP 500"),
            # Re-check -> 200 (release exists now!)
            CommandResult(0, "HTTP/2.0 200 OK\n{}"),
            # Upload succeeds without retrying create
            CommandResult(0, ""),
        ]
    )

    publish_github_release(
        repo="Teal-Insights/excel-grapher",
        tag="v25.9.0",
        dist_dir=dist_dir,
        run=runner,
        sleep=sleeps.append,
    )

    assert sleeps == []
    assert len(runner.calls) == 4


def test_publish_github_release_skips_create_when_release_already_exists(tmp_path: Path) -> None:
    dist_dir = _create_dist(tmp_path)
    runner = FakeRunner(
        [
            CommandResult(0, "HTTP/2.0 200 OK\n{}"),
            CommandResult(0, ""),
        ]
    )

    publish_github_release(
        repo="Teal-Insights/excel-grapher",
        tag="v25.9.0",
        dist_dir=dist_dir,
        run=runner,
        sleep=lambda _: None,
    )

    assert len(runner.calls) == 2
    assert runner.calls[1][:3] == ["gh", "release", "upload"]


def test_publish_github_release_retries_upload_on_transient_error(tmp_path: Path) -> None:
    dist_dir = _create_dist(tmp_path)
    sleeps: list[float] = []
    runner = FakeRunner(
        [
            CommandResult(0, "HTTP/2.0 200 OK\n{}"),
            CommandResult(1, "", "HTTP 502 Bad Gateway"),
            CommandResult(1, "", "HTTP 503 Service Unavailable"),
            CommandResult(0, ""),
        ]
    )

    publish_github_release(
        repo="Teal-Insights/excel-grapher",
        tag="v25.9.0",
        dist_dir=dist_dir,
        run=runner,
        sleep=sleeps.append,
        max_attempts=4,
        base_delay=1.0,
    )

    assert sleeps == [1.0, 2.0]


def test_publish_github_release_raises_after_exhausting_retries(tmp_path: Path) -> None:
    dist_dir = _create_dist(tmp_path)
    sleeps: list[float] = []
    runner = FakeRunner(
        [
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
            CommandResult(1, "", "HTTP 500"),
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
            CommandResult(1, "", "HTTP 500"),
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
        ]
    )

    with pytest.raises(ReleasePublishError, match="Failed to create GitHub Release"):
        publish_github_release(
            repo="Teal-Insights/excel-grapher",
            tag="v25.9.0",
            dist_dir=dist_dir,
            run=runner,
            sleep=sleeps.append,
            max_attempts=2,
            base_delay=1.0,
        )

    assert sleeps == [1.0]


def test_cli_resolve_writes_github_output(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    output_file = tmp_path / "github_output"
    runner = FakeRunner(
        [
            CommandResult(1, "HTTP/2.0 404 Not Found\n", "gh: Not Found (HTTP 404)"),
        ]
    )
    monkeypatch.setattr("scripts.publish_github_release._run_command", runner)

    rc = main(
        [
            "resolve",
            "--repo",
            "Teal-Insights/excel-grapher",
            "--psr-released",
            "false",
            "--psr-tag",
            "",
            "--republish-tag",
            "",
            "--latest-tag",
            "v25.9.0",
            "--github-output",
            str(output_file),
        ]
    )

    assert rc == 0
    assert output_file.read_text(encoding="utf-8") == ("mode=recover\nreleased=true\ntag=v25.9.0\n")
