"""Element-wise array semantics for shared Excel operators."""

# ruff: noqa: E402
from __future__ import annotations

import pytest

np = pytest.importorskip("numpy")

from excel_grapher.core.operators import xl_concat, xl_eq, xl_pow
from excel_grapher.core.types import XlError
from tests.unit.core.operators_test_helpers import array_tolist


def test_xl_pow_elementwise_array_and_scalar() -> None:
    left = np.array([[2.0, 3.0], [4.0, 5.0]], dtype=object)
    result = xl_pow(left, 2)
    rows = array_tolist(result)
    assert len(rows) == 2 and len(rows[0]) == 2
    assert rows == [[4.0, 9.0], [16.0, 25.0]]


def test_xl_pow_broadcasts_scalar_base_across_array_exponent() -> None:
    right = np.array([[2.0, 3.0]], dtype=object)
    assert array_tolist(xl_pow(3.0, right)) == [[9.0, 27.0]]


def test_xl_pow_shape_mismatch_returns_value() -> None:
    left = np.array([[1.0, 2.0]], dtype=object)
    right = np.array([[1.0, 2.0, 3.0]], dtype=object)
    assert xl_pow(left, right) == XlError.VALUE


def test_xl_pow_broadcasts_scalar_errors_per_cell() -> None:
    left = np.array([[2.0, XlError.REF]], dtype=object)
    assert array_tolist(xl_pow(XlError.DIV, left)) == [[XlError.DIV, XlError.DIV]]
    assert array_tolist(xl_pow(left, XlError.NA)) == [[XlError.NA, XlError.REF]]


def test_xl_pow_invalid_power_returns_num() -> None:
    assert xl_pow(-1.0, 0.5) == XlError.NUM


def test_xl_eq_elementwise_string_equality() -> None:
    left = np.array([["Software", "Hardware"], ["Software", "Other"]], dtype=object)
    assert array_tolist(xl_eq(left, "Software")) == [[True, False], [True, False]]


def test_xl_concat_elementwise_arrays() -> None:
    left = np.array([["a", "b"], ["c", "d"]], dtype=object)
    right = np.array([["1", "2"], ["3", "4"]], dtype=object)
    assert array_tolist(xl_concat(left, right)) == [["a1", "b2"], ["c3", "d4"]]


def test_xl_concat_broadcasts_scalar_suffix() -> None:
    left = np.array([["x", "y"]], dtype=object)
    assert array_tolist(xl_concat(left, "!")) == [["x!", "y!"]]


def test_xl_concat_broadcasts_scalar_prefix() -> None:
    right = np.array([[1.0, 2.0]], dtype=object)
    assert array_tolist(xl_concat("v", right)) == [["v1", "v2"]]


def test_xl_concat_shape_mismatch_returns_value() -> None:
    left = np.array([["a"]], dtype=object)
    right = np.array([["b", "c"]], dtype=object)
    assert xl_concat(left, right) == XlError.VALUE


def test_xl_concat_broadcasts_scalar_errors_per_cell() -> None:
    left = np.array([["a", XlError.DIV]], dtype=object)
    assert array_tolist(xl_concat(XlError.REF, left)) == [[XlError.REF, XlError.REF]]
    assert array_tolist(xl_concat(left, XlError.VALUE)) == [[XlError.VALUE, XlError.DIV]]


def test_xl_pow_scalar_path_unchanged() -> None:
    assert xl_pow(2.0, 3.0) == 8.0


@pytest.mark.parametrize("nrows", [63, 64])
def test_scalar_error_broadcast_preserves_sentinel_across_fastpath_threshold(nrows: int) -> None:
    """`np.full` must not coerce scalar `XlError` (`StrEnum`) into plain `str` at >=64 cells."""
    from excel_grapher.core.operators import xl_add, xl_div, xl_gt, xl_mul, xl_ne, xl_sub

    nums = np.array([[float(i + 1)] for i in range(nrows)], dtype=object)
    with_ref = np.array([[float(i + 1)] for i in range(nrows)], dtype=object)
    with_ref[0, 0] = XlError.REF

    for fn in (xl_eq, xl_ne, xl_gt, xl_concat, xl_add, xl_sub, xl_mul, xl_div, xl_pow):
        right_err = array_tolist(fn(nums, XlError.DIV))
        assert right_err[0][0] is XlError.DIV
        assert right_err[-1][0] is XlError.DIV

        left_err = array_tolist(fn(XlError.DIV, nums))
        assert left_err[0][0] is XlError.DIV
        assert left_err[-1][0] is XlError.DIV

        # Left array error wins over broadcast scalar right error at row 0.
        left_wins = array_tolist(fn(with_ref, XlError.DIV))
        assert left_wins[0][0] is XlError.REF
        assert left_wins[1][0] is XlError.DIV

        # Broadcast scalar left error wins over right array error at row 0.
        scalar_left_wins = array_tolist(fn(XlError.DIV, with_ref))
        assert scalar_left_wins[0][0] is XlError.DIV
        assert scalar_left_wins[1][0] is XlError.DIV
