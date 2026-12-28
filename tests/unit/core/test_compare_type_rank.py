"""Scalar comparison uses Excel type-rank (number < text < logical) and blank coercion."""

from __future__ import annotations

import pytest

from excel_grapher.core.operators import xl_eq, xl_ge, xl_gt, xl_le, xl_lt, xl_ne
from excel_grapher.core.operators_reference import compare_scalars
from excel_grapher.core.types import XlError


def test_compare_scalars_type_rank_matches_excel() -> None:
    assert compare_scalars(">", True, 100) is True
    assert compare_scalars("=", "10", 10) is False
    assert compare_scalars("=", "", 0) is False
    assert compare_scalars(">", "", 0) is True
    assert compare_scalars("=", "", False) is False
    assert compare_scalars("<", "", False) is True
    assert compare_scalars("=", 0, False) is False
    assert compare_scalars("<", 0, False) is True
    assert compare_scalars("=", "abc", "ABC") is True
    assert compare_scalars("<", "a", 1) is False
    assert compare_scalars("=", True, 1) is False
    assert compare_scalars("=", None, 0) is True


@pytest.mark.parametrize(
    ("other", "expected_cmp"),
    [
        (None, 0),
        (0, 0),
        (0.0, 0),
        (5, -1),
        (-5, 1),
        ("", 0),
        ("a", -1),
        (" ", -1),
        ("0", -1),
        (False, 0),
        (True, -1),
    ],
)
def test_compare_scalars_blank_coerces_to_other_operand_type(
    other: object,
    expected_cmp: int,
) -> None:
    """Excel coerces blank (`None`) to `0`, `""`, or `FALSE` to match the other operand."""
    expected_by_op = {
        "=": expected_cmp == 0,
        "<>": expected_cmp != 0,
        "<": expected_cmp < 0,
        ">": expected_cmp > 0,
        "<=": expected_cmp <= 0,
        ">=": expected_cmp >= 0,
    }
    swapped_by_op = {
        "=": expected_cmp == 0,
        "<>": expected_cmp != 0,
        "<": expected_cmp > 0,
        ">": expected_cmp < 0,
        "<=": expected_cmp >= 0,
        ">=": expected_cmp <= 0,
    }
    for op, expected in expected_by_op.items():
        assert compare_scalars(op, None, other) is expected, (op, None, other)
    for op, expected in swapped_by_op.items():
        assert compare_scalars(op, other, None) is expected, (op, other, None)


def test_compare_scalars_errors_win_over_blank() -> None:
    assert compare_scalars("=", XlError.NA, None) is XlError.NA
    assert compare_scalars("=", None, XlError.DIV) is XlError.DIV


def test_xl_compare_wrappers_follow_type_rank() -> None:
    assert xl_gt(True, 100) is True
    assert xl_eq("10", 10) is False
    assert xl_eq("", 0) is False
    assert xl_lt("a", 1) is False
    assert xl_eq(True, 1) is False


def test_xl_compare_wrappers_handle_blank_cells() -> None:
    assert xl_eq(None, "") is True
    assert xl_ne(None, "") is False
    assert xl_le(None, "") is True
    assert xl_ge(None, "") is True
    assert xl_lt(None, "") is False
    assert xl_gt(None, "") is False
    assert xl_lt(None, "a") is True
    assert xl_gt("a", None) is True
    assert xl_eq(None, False) is True
    assert xl_ne(None, False) is False
    assert xl_lt(None, True) is True
    assert xl_gt(True, None) is True
    assert xl_eq(None, 0) is True
    assert xl_eq(None, None) is True
