"""Numeric comparisons use Excel's 15 significant digits of precision (GitHub #1148)."""

from __future__ import annotations

import math

import pytest

from excel_grapher.core.operators import xl_eq, xl_ge, xl_gt, xl_le, xl_lt, xl_ne
from excel_grapher.core.operators_reference import compare_scalars

_COMPARE_DISPATCH = {
    "=": xl_eq,
    "<>": xl_ne,
    "<": xl_lt,
    ">": xl_gt,
    "<=": xl_le,
    ">=": xl_ge,
}


def _assert_all_ops(left: object, right: object, expected_cmp: int) -> None:
    expected = {
        "=": expected_cmp == 0,
        "<>": expected_cmp != 0,
        "<": expected_cmp < 0,
        ">": expected_cmp > 0,
        "<=": expected_cmp <= 0,
        ">=": expected_cmp >= 0,
    }
    swapped = {
        "=": expected_cmp == 0,
        "<>": expected_cmp != 0,
        "<": expected_cmp > 0,
        ">": expected_cmp < 0,
        "<=": expected_cmp >= 0,
        ">=": expected_cmp <= 0,
    }
    for op, want in expected.items():
        assert compare_scalars(op, left, right) is want, (op, left, right)
        assert _COMPARE_DISPATCH[op](left, right) is want, (op, left, right)
    for op, want in swapped.items():
        assert compare_scalars(op, right, left) is want, (op, right, left)
        assert _COMPARE_DISPATCH[op](right, left) is want, (op, right, left)


@pytest.mark.parametrize(
    ("left", "right"),
    [
        (0.1 + 0.2, 0.3),
        (-(0.1 + 0.2), -0.3),
        (16.507447382610895, 16.50744738261089),
        (-16.507447382610895, -16.50744738261089),
        (7.2 - 7, 0.2),
        (1.000000000000004, 1.0),
        (0.9999999999999996, 1.0),
        (9.999999999999996, 10.0),
        (999999999999999.6, 1000000000000000.0),
        (1e100, math.nextafter(1e100, math.inf)),
        (1e-300, math.nextafter(1e-300, math.inf)),
        (-0.0, 0.0),
        (None, 0.0),
        (None, -0.0),
        (math.inf, math.inf),
        (-math.inf, -math.inf),
    ],
)
def test_compare_scalars_equal_within_15_significant_digits(left: object, right: object) -> None:
    """Floats agreeing to 15 significant digits compare equal across all 6 operators."""
    _assert_all_ops(left, right, expected_cmp=0)


@pytest.mark.parametrize(
    ("smaller", "larger"),
    [
        # Genuinely different within 15 significant digits (8.2 - 8 is 0.199999999999999)
        (8.2 - 8, 0.2),
        (1.0, 1.000000000000006),
        (1.0, 1.00000000000001),
        (9.999999999999995, 10.0),
        (999999999999999.4, 1000000000000000.0),
        (-1.00000000000001, -1.0),
        (1e100, 1e100 * (1.0 + 1e-14)),
        # Non-zero small numbers never compare equal to zero
        (0.0, 1e-300),
        (-1e-300, 0.0),
        (None, 1e-300),
        (-1e-300, None),
        (0.0, 5e-324),
        (5e-324, 1e-323),
        # Opposite signs (including huge values where left - right overflows)
        (-1e-300, 1e-300),
        (-1e308, 1e308),
        # Infinities vs finite values
        (1e308, math.inf),
        (-math.inf, -1e308),
        (-math.inf, math.inf),
    ],
)
def test_compare_scalars_distinct_within_15_significant_digits(
    smaller: object, larger: object
) -> None:
    """Floats differing within 15 significant digits preserve strict ordering."""
    _assert_all_ops(smaller, larger, expected_cmp=-1)


def test_compare_small_array_uses_15_significant_digits() -> None:
    """Small array comparisons (operator_maps path) agree with scalar 15-digit precision."""
    left = [[0.1 + 0.2, 16.507447382610895, 8.2 - 8, 1e-300]]
    right = [[0.3, 16.50744738261089, 0.2, 0.0]]
    assert xl_eq(left, right) == [[True, True, False, False]]
    assert xl_ne(left, right) == [[False, False, True, True]]
    assert xl_gt(left, right) == [[False, False, False, True]]
    assert xl_lt(left, right) == [[False, False, True, False]]
    assert xl_ge(left, right) == [[True, True, False, True]]
    assert xl_le(left, right) == [[True, True, True, False]]


def test_criteria_functions_use_15_significant_digits() -> None:
    """COUNTIF/SUMIF/SUMIFS/AVERAGEIF criteria match Excel's 15 significant digits."""
    from excel_grapher.core.math_funcs import (
        averageif_cells,
        countif_cells,
        sumif_cells,
        sumifs_cells,
    )

    values = [[0.1 + 0.2], [16.507447382610895], [8.2 - 8], ["0.3"]]
    weights = [[10.0], [20.0], [30.0], [40.0]]

    # Exact-at-15-digits equality (including numeric text cell "0.3" vs 0.1 + 0.2)
    assert countif_cells([[0.1 + 0.2]], 0.3) == 1
    assert countif_cells([[0.1 + 0.2]], "=0.3") == 1
    assert countif_cells([[0.1 + 0.2]], "<>0.3") == 0
    assert countif_cells([[0.1 + 0.2]], ">0.3") == 0
    assert countif_cells([[0.1 + 0.2]], "<0.3") == 0
    assert countif_cells([[0.1 + 0.2]], ">=0.3") == 1
    assert countif_cells([[0.1 + 0.2]], "<=0.3") == 1
    assert countif_cells([["0.3"]], 0.1 + 0.2) == 1

    # Genuinely distinct at 15 digits (8.2 - 8 is 0.199999999999999 < 0.2)
    assert countif_cells([[8.2 - 8]], 0.2) == 0
    assert countif_cells([[8.2 - 8]], "<0.2") == 1
    assert countif_cells([[8.2 - 8]], "<>0.2") == 1

    # IDA21 pair (16.507447382610895 vs 16.50744738261089)
    assert countif_cells(values, 16.50744738261089) == 1
    assert sumif_cells(values, 16.50744738261089, weights) == 20.0
    assert sumif_cells(values, 0.3, weights) == 50.0  # 0.1+0.2 (10) + "0.3" (40)
    assert sumif_cells(values, ">0.3", weights) == 20.0  # only 16.507... (> 0.3)
    assert averageif_cells(values, 0.3, weights) == 25.0
    assert sumifs_cells(weights, values, 0.3) == 50.0
    assert sumifs_cells(weights, values, ">=0.3", values, "<=0.3") == 10.0  # ordering skips text


def test_match_exact_retains_binary_float_comparison() -> None:
    """Exact MATCH compares raw binary64 values (matches Excel divergence from `=`)."""
    from excel_grapher.core.lookup_funcs import match_cells
    from excel_grapher.core.types import XlError

    assert match_cells(0.3, [[0.1 + 0.2]], 0) is XlError.NA
    assert match_cells(0.3, [[0.3]], 0) == 1
