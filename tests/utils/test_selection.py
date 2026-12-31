"""Change-based selection must widen on shared or unexpected edits."""

import subprocess
from pathlib import Path
from types import SimpleNamespace

import pytest

from tests import conftest as root_conftest
from tests.utils.selection import affected_tests, changed_paths


@pytest.mark.parametrize(
    "path",
    [
        "excel_grapher/core/operators.py",
        "excel_grapher/exporter/export_runtime/math.py",
        "excel_grapher/series_bindings/input_coerce.py",
        "tests/conftest.py",
        "tests/unit/exporter/inverted_tree/helpers.py",
        "tests/fixtures/test.xlsx",
        "uv.lock",
        "unrecognized.py",
    ],
)
def test_shared_change_uses_full_suite(path: str) -> None:
    assert affected_tests(["README.md", path]) == ()


def test_empty_diff_uses_full_suite() -> None:
    assert affected_tests([]) == ()


def test_rename_and_mixed_changes_take_union() -> None:
    paths = affected_tests(
        [
            "README.md",
            "excel_grapher/cli/bindings.py",
            "excel_grapher/grapher/viz_force.js",
            "tests/unit/cli/test_bindings_validate.py",
            "tests/unit/grapher/test_viz_force_js.py",
        ]
    )
    assert "tests/unit/cli/test_bindings_validate.py".startswith(paths)
    assert "tests/unit/series_bindings/test_authoring_skill.py".startswith(paths)
    assert "tests/unit/grapher/test_viz_force_js.py".startswith(paths)
    assert "tests/unit/exporter/test_semantic_viz.py".startswith(paths)
    assert not "tests/unit/exporter/inverted_tree/test_design_properties.py".startswith(paths)


@pytest.mark.parametrize(
    "path",
    [
        "excel_grapher/grapher/lightweight_viz.py",
        "excel_grapher/grapher/viz_layout.py",
        "excel_grapher/exporter/semantic_viz.py",
    ],
)
def test_view_change_includes_boundary_guards(path: str) -> None:
    paths = affected_tests([path])
    assert "tests/unit/test_package_boundaries.py".startswith(paths)
    assert "tests/unit/semantic_model/test_import_boundaries.py".startswith(paths)


def test_export_change_includes_cross_package_parity() -> None:
    paths = affected_tests(
        [
            "excel_grapher/exporter/inverted_tree/emit.py",
            "tests/unit/exporter/inverted_tree/test_family_folding.py",
        ]
    )
    assert "tests/integration/evaluator/test_abs_parity.py".startswith(paths)
    assert "tests/unit/exporter/inverted_tree/test_design_properties.py".startswith(paths)
    assert "tests/unit/core/test_operators_integration_perf.py".startswith(paths)
    assert "tests/unit/series_bindings/test_smoke.py".startswith(paths)


def _init_git_repo(root: Path) -> None:
    subprocess.run(["git", "init", "-b", "main"], cwd=root, check=True, capture_output=True)
    subprocess.run(
        ["git", "config", "user.name", "Test"], cwd=root, check=True, capture_output=True
    )
    subprocess.run(
        ["git", "config", "user.email", "test@example.com"],
        cwd=root,
        check=True,
        capture_output=True,
    )


def _commit_all(root: Path, message: str) -> None:
    subprocess.run(["git", "add", "-A"], cwd=root, check=True, capture_output=True)
    subprocess.run(["git", "commit", "-m", message], cwd=root, check=True, capture_output=True)


def test_changed_paths_includes_edits_both_rename_sides_and_untracked(tmp_path: Path) -> None:
    _init_git_repo(tmp_path)
    (tmp_path / "edited.txt").write_text("v1\n", encoding="utf-8")
    (tmp_path / "old_name.txt").write_text("same content\n", encoding="utf-8")
    _commit_all(tmp_path, "initial")

    (tmp_path / "edited.txt").write_text("v2\n", encoding="utf-8")
    subprocess.run(
        ["git", "mv", "old_name.txt", "new_name.txt"], cwd=tmp_path, check=True, capture_output=True
    )
    (tmp_path / "untracked.txt").write_text("new\n", encoding="utf-8")

    assert changed_paths(tmp_path, "HEAD") == {
        "edited.txt",
        "old_name.txt",
        "new_name.txt",
        "untracked.txt",
    }


def test_changed_paths_uses_merge_base_when_base_branch_advances(tmp_path: Path) -> None:
    _init_git_repo(tmp_path)
    (tmp_path / "README.md").write_text("base\n", encoding="utf-8")
    (tmp_path / "shared.py").write_text("v1\n", encoding="utf-8")
    _commit_all(tmp_path, "initial")

    subprocess.run(
        ["git", "checkout", "-b", "feature"], cwd=tmp_path, check=True, capture_output=True
    )
    (tmp_path / "README.md").write_text("feature edit\n", encoding="utf-8")
    _commit_all(tmp_path, "feature commit")

    subprocess.run(["git", "checkout", "main"], cwd=tmp_path, check=True, capture_output=True)
    (tmp_path / "shared.py").write_text("v2\n", encoding="utf-8")
    _commit_all(tmp_path, "main advances")

    subprocess.run(["git", "checkout", "feature"], cwd=tmp_path, check=True, capture_output=True)
    assert changed_paths(tmp_path, "main") == {"README.md"}


@pytest.mark.parametrize("rev", ["no-such-revision", "--all"])
def test_changed_paths_rejects_invalid_or_option_like_rev(tmp_path: Path, rev: str) -> None:
    _init_git_repo(tmp_path)
    (tmp_path / "a.txt").write_text("a\n", encoding="utf-8")
    _commit_all(tmp_path, "initial")

    with pytest.raises(subprocess.CalledProcessError):
        changed_paths(tmp_path, rev)


def test_conftest_modifyitems_narrows_selection_and_warns_on_bad_rev(tmp_path: Path) -> None:
    _init_git_repo(tmp_path)
    (tmp_path / "README.md").write_text("v1\n", encoding="utf-8")
    _commit_all(tmp_path, "initial")
    (tmp_path / "README.md").write_text("v2\n", encoding="utf-8")

    deselected: list[object] = []

    def _make_config(base: str) -> object:
        return SimpleNamespace(
            rootpath=tmp_path,
            getoption=lambda name: base if name == "--changed-since" else None,
            hook=SimpleNamespace(pytest_deselected=lambda items: deselected.extend(items)),
        )

    keep_item = SimpleNamespace(nodeid="tests/unit/scripts/test_format_qmd.py::test_ok")
    drop_item = SimpleNamespace(nodeid="tests/unit/core/test_range_single_prefix.py::test_x")
    items = [keep_item, drop_item]
    root_conftest.pytest_collection_modifyitems(_make_config("HEAD"), items)  # type: ignore[arg-type]
    assert items == [keep_item]
    assert deselected == [drop_item]

    all_items = [keep_item, drop_item]
    with pytest.warns(pytest.PytestWarning, match="Cannot determine changes"):
        root_conftest.pytest_collection_modifyitems(_make_config("no-such-rev"), all_items)  # type: ignore[arg-type]
    assert all_items == [keep_item, drop_item]
