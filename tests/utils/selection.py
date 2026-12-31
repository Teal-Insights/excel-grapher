"""Conservative path-based selection for local and PR test runs."""

import subprocess
from collections.abc import Iterable
from pathlib import Path

_VIEWS = {
    "excel_grapher/grapher/lightweight_viz.py",
    "excel_grapher/grapher/lightweight_viz_template.html",
    "excel_grapher/grapher/viz_layout.py",
    "excel_grapher/grapher/viz_force.js",
    "excel_grapher/exporter/lightweight_viz.py",
    "excel_grapher/exporter/semantic_viz.py",
    "excel_grapher/exporter/semantic_viz_layout.js",
    "excel_grapher/exporter/semantic_viz_template.html",
    "excel_grapher/exporter/web_viz_layout.py",
}


def changed_paths(root: Path, base: str) -> set[str]:
    """Include both sides of renames, working tree edits and untracked sources."""

    def git(*args: str) -> str:
        return subprocess.check_output(["git", *args], cwd=root, encoding="utf-8")

    commit = git("rev-parse", "--verify", "--end-of-options", base + "^{commit}").strip()
    merge_base = git("merge-base", commit, "HEAD").strip()
    tracked = git("diff", "--name-only", "--no-renames", "-z", merge_base, "--")
    untracked = git("ls-files", "--others", "--exclude-standard", "-z")
    return set((tracked + untracked).split("\0")) - {""}


def affected_tests(changed: Iterable[str]) -> tuple[str, ...]:
    """Return test path prefixes, or an empty tuple for the full suite."""
    selected: set[str] = set()
    for path in changed:
        if path in {"README.md", "CHANGELOG.md", "scripts/format_qmd.py"} or (
            path.startswith(("user_guide/", "examples/")) and path.endswith((".qmd", ".md"))
        ):
            selected.update(
                ("tests/unit/scripts/", "tests/unit/series_bindings/test_authoring_skill.py")
            )
        elif path in _VIEWS or path.startswith(
            (
                "tests/unit/grapher/test_viz_",
                "tests/unit/exporter/test_semantic_viz.",
                "tests/integration/grapher/test_export_lightweight_viz_",
                "tests/integration/exporter/test_web_viz_",
            )
        ):
            selected.update(
                (
                    "tests/unit/cli/",
                    "tests/unit/grapher/",
                    "tests/integration/grapher/",
                    "tests/integration/exporter/",
                    "tests/unit/exporter/test_",
                    "tests/unit/semantic_model/",
                    "tests/unit/test_package_boundaries.py",
                )
            )
        elif path.startswith(("excel_grapher/cli/", "tests/unit/cli/test_")):
            selected.update(
                ("tests/unit/cli/", "tests/integration/user_flows/", "tests/unit/scripts/")
            )
        elif path.startswith(
            ("excel_grapher/exporter/inverted_tree/", "tests/unit/exporter/inverted_tree/test_")
        ):
            # Core, evaluator and binding tests also generate real packages.
            selected.update(
                (
                    "tests/integration/",
                    "tests/unit/exporter/",
                    "tests/unit/core/",
                    "tests/unit/evaluator/",
                    "tests/unit/cli/",
                    "tests/unit/gaps/",
                    "tests/unit/semantic_model/",
                    "tests/unit/series_bindings/",
                    "tests/unit/scripts/",
                    "tests/unit/test_package_boundaries.py",
                )
            )
        else:
            # Test files can supply fixtures or helpers to other modules.
            return ()
    return tuple(sorted(selected))
