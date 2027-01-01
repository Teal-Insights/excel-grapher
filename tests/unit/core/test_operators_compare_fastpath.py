"""Vectorized comparison fast paths for binary operators."""

# ruff: noqa: E402
from __future__ import annotations

import pytest

np = pytest.importorskip("numpy")

from excel_grapher.core.operators import xl_eq
from excel_grapher.core.types import XlError
from tests.bench.operators_bench import (
    bench_workload,
    build_workloads,
    category_column,
    iso_date_compare_columns,
    load_baseline_document,
    numeric_column,
    numeric_string_column,
    whitespace_numeric_string_column,
)
from tests.unit.core.operators_test_helpers import (
    COMPARE_OPS,
    array_tolist,
    assert_compare_matches_reference,
)
from tests.unit.core.test_operators_baseline import BASELINE_PATH

LARGE_SHAPE = (10_000, 1)
MEDIUM_SHAPE = (1_000, 1)
EQ_STRING_10K_BASELINE_SPEEDUP_FACTOR = 1.25
GT_NUMERIC_1K_BASELINE_SPEEDUP_FACTOR = 5.0
EQ_NUMERIC_STRING_10K_BASELINE_SPEEDUP_FACTOR = 1.5


@pytest.mark.parametrize("op", COMPARE_OPS)
def test_compare_fastpath_matches_reference_on_large_string_equality(op: str) -> None:
    categories = category_column(LARGE_SHAPE, seed=31)
    assert_compare_matches_reference(op, categories, "Software")


@pytest.mark.parametrize("op", [">", ">=", "<", "<="])
def test_compare_fastpath_matches_reference_on_large_numeric_threshold(op: str) -> None:
    numbers = numeric_column(MEDIUM_SHAPE, seed=41)
    assert_compare_matches_reference(op, numbers, 200)


def test_compare_fastpath_string_equality_is_case_insensitive_at_scale() -> None:
    labels = np.array([["software", "SOFTWARE", "Software"]], dtype=object)
    assert array_tolist(xl_eq(labels, "software")) == [[True, True, True]]


def test_compare_fastpath_matches_reference_with_numeric_strings() -> None:
    left = np.array([["10", " 2.5 "], ["0", ""]], dtype=object)
    right = np.array([[10.0, 2.5], [0.0, 0.0]], dtype=object)
    assert_compare_matches_reference("=", left, right)
    assert_compare_matches_reference("<=", left, right)


@pytest.mark.parametrize("op", COMPARE_OPS)
def test_compare_fastpath_matches_reference_on_large_numeric_strings(op: str) -> None:
    left = numeric_string_column(LARGE_SHAPE, seed=51)
    right = numeric_column(LARGE_SHAPE, seed=52)
    assert_compare_matches_reference(op, left, right)


@pytest.mark.parametrize("op", COMPARE_OPS)
def test_compare_fastpath_matches_reference_on_large_whitespace_numeric_strings(op: str) -> None:
    left = whitespace_numeric_string_column(LARGE_SHAPE, seed=53)
    right = numeric_column(LARGE_SHAPE, seed=54)
    assert_compare_matches_reference(op, left, right)


@pytest.mark.parametrize("op", COMPARE_OPS)
def test_compare_fastpath_matches_reference_on_large_iso_date_strings(op: str) -> None:
    left, right = iso_date_compare_columns(LARGE_SHAPE, seed=55)
    assert_compare_matches_reference(op, left, right)


def test_compare_fastpath_falls_back_on_mixed_type_cells() -> None:
    left = np.array([["TRUE", 2.0]], dtype=object)
    right = np.array([[True, "2"]], dtype=object)
    assert_compare_matches_reference("=", left, right)


def test_compare_fastpath_falls_back_on_non_numeric_string_with_number() -> None:
    left = np.array([["abc", 2.0]], dtype=object)
    right = np.array([[0.0, 2.0]], dtype=object)
    assert_compare_matches_reference("=", left, right)


def test_compare_fastpath_left_error_wins_over_right_error_per_cell() -> None:
    left = np.array([[XlError.REF, XlError.NA]], dtype=object)
    right = np.array([[XlError.NA, XlError.REF]], dtype=object)
    assert array_tolist(xl_eq(left, right)) == [[XlError.REF, XlError.NA]]


@pytest.mark.parametrize("op", COMPARE_OPS)
def test_compare_fastpath_preserves_embedded_errors_at_scale(op: str) -> None:
    from excel_grapher.core.operator_thresholds import MIN_OPERATOR_FASTPATH_CELLS

    nrows = MIN_OPERATOR_FASTPATH_CELLS * 2
    left = np.array([[float(i)] for i in range(nrows)], dtype=object)
    right = np.array([[float(i)] for i in range(nrows)], dtype=object)
    left[3, 0] = XlError.DIV
    right[7, 0] = XlError.NA
    left[11, 0] = XlError.REF
    right[11, 0] = XlError.VALUE
    assert_compare_matches_reference(op, left, right)


@pytest.mark.parametrize("op", COMPARE_OPS)
def test_compare_fastpath_matches_reference_on_15_sig_digit_floats(op: str) -> None:
    """Vectorized numeric compare matches 15-significant-digit reference semantics (#1148)."""
    from excel_grapher.core.operators_fastpath import try_fastpath_compare_array

    pairs = [
        (0.1 + 0.2, 0.3),
        (-(0.1 + 0.2), -0.3),
        (16.507447382610895, 16.50744738261089),
        (-16.507447382610895, -16.50744738261089),
        (7.2 - 7, 0.2),
        (8.2 - 8, 0.2),
        (1.000000000000004, 1.0),
        (1.000000000000006, 1.0),
        (9.999999999999995, 10.0),
        (9.999999999999996, 10.0),
        (1e-300, 0.0),
        (-1e-300, 1e-300),
        (-1e308, 1e308),
        (0.0, -0.0),
        (None, 0.0),
        (None, 1e-300),
    ]
    # Repeat to exceed MIN_OPERATOR_FASTPATH_CELLS (64).
    rows = pairs * 6
    left = np.array([[a] for a, _ in rows], dtype=object)
    right = np.array([[b] for _, b in rows], dtype=object)

    assert try_fastpath_compare_array(op, left, right) is not None
    assert_compare_matches_reference(op, left, right)


@pytest.mark.slow
def test_xl_eq_string_10k_beats_baseline() -> None:
    workload = next(w for w in build_workloads() if w.name == "xl_eq_string_10k")
    baseline_doc = load_baseline_document(BASELINE_PATH)["workloads"]
    baseline_cps = next(
        entry["cells_per_sec"] for entry in baseline_doc if entry["name"] == "xl_eq_string_10k"
    )
    result = bench_workload(workload, warmup_rounds=2, bench_rounds=5)
    assert result.cells_per_sec >= baseline_cps * EQ_STRING_10K_BASELINE_SPEEDUP_FACTOR, (
        f"xl_eq string 10k: {result.cells_per_sec:.0f} cells/s, "
        f"expected >= {baseline_cps * EQ_STRING_10K_BASELINE_SPEEDUP_FACTOR:.0f}"
    )


@pytest.mark.slow
def test_xl_gt_numeric_1k_beats_baseline() -> None:
    workload = next(w for w in build_workloads() if w.name == "xl_gt_numeric_1k")
    baseline_doc = load_baseline_document(BASELINE_PATH)["workloads"]
    baseline_cps = next(
        entry["cells_per_sec"] for entry in baseline_doc if entry["name"] == "xl_gt_numeric_1k"
    )
    result = bench_workload(workload, warmup_rounds=2, bench_rounds=5)
    assert result.cells_per_sec >= baseline_cps * GT_NUMERIC_1K_BASELINE_SPEEDUP_FACTOR, (
        f"xl_gt numeric 1k: {result.cells_per_sec:.0f} cells/s, "
        f"expected >= {baseline_cps * GT_NUMERIC_1K_BASELINE_SPEEDUP_FACTOR:.0f}"
    )


@pytest.mark.slow
@pytest.mark.parametrize(
    ("workload_name", "speedup_factor"),
    [
        ("xl_eq_numeric_string_10k", EQ_NUMERIC_STRING_10K_BASELINE_SPEEDUP_FACTOR),
        ("xl_eq_numeric_string_ws_10k", EQ_NUMERIC_STRING_10K_BASELINE_SPEEDUP_FACTOR),
    ],
)
def test_xl_eq_numeric_string_workloads_beats_baseline(
    workload_name: str, speedup_factor: float
) -> None:
    workload = next(w for w in build_workloads() if w.name == workload_name)
    baseline_doc = load_baseline_document(BASELINE_PATH)["workloads"]
    baseline_cps = next(
        entry["cells_per_sec"] for entry in baseline_doc if entry["name"] == workload_name
    )
    result = bench_workload(workload, warmup_rounds=2, bench_rounds=5)
    assert result.cells_per_sec >= baseline_cps * speedup_factor, (
        f"{workload_name}: {result.cells_per_sec:.0f} cells/s, "
        f"expected >= {baseline_cps * speedup_factor:.0f}"
    )
