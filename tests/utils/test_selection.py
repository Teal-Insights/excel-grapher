"""Change-based selection must widen on shared or unexpected edits."""

import pytest

from tests.utils.selection import affected_tests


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
