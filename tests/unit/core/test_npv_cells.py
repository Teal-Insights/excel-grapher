"""NPV: Excel skips text, booleans and blanks inside references (like SUM)."""

from __future__ import annotations

import pytest

from excel_grapher.core import XlError
from excel_grapher.core.math_funcs import npv_cells


def test_npv_skips_non_numeric_cells_in_ranges() -> None:
    cash_flows = [[-1000.0], [300.0], ["x"], [400.0], [None], [500.0], [True]]
    expected = -1000 / 1.1 + 300 / 1.1**2 + 400 / 1.1**3 + 500 / 1.1**4
    assert npv_cells(0.1, cash_flows) == pytest.approx(expected)


def test_npv_direct_args_coerce_like_sum() -> None:
    expected = 100 / 1.1 + 200 / 1.1**2 + 1 / 1.1**3
    assert npv_cells(0.1, 100.0, "200", True) == pytest.approx(expected)


@pytest.mark.parametrize(
    "cash_flows",
    [
        [None, None],
        [[None], [None]],
        ["", True, False, None, "text"],
        [[""], [True], [None]],
    ],
)
def test_npv_non_numeric_range_returns_zero(cash_flows: list[object]) -> None:
    assert npv_cells(0.05, cash_flows) == 0.0


def test_npv_direct_non_numeric_scalar_returns_value_error() -> None:
    assert npv_cells(0.05, "text") == XlError.VALUE
    assert npv_cells(0.05, "") == XlError.VALUE


def test_npv_no_cash_flow_args_returns_value_error() -> None:
    assert npv_cells(0.05) == XlError.VALUE


def test_npv_rate_of_minus_one_is_div_error() -> None:
    assert npv_cells(-1.0, 100.0) == XlError.DIV
    assert npv_cells(-1.0, 0.0) == XlError.DIV
    assert npv_cells(-1.0, [None, None]) == XlError.DIV
    assert npv_cells(-1.0, ["text", True]) == XlError.DIV


def test_npv_rate_of_minus_one_propagates_value_errors_first() -> None:
    assert npv_cells(-1.0, XlError.NA) == XlError.NA
    assert npv_cells(-1.0, [None, None], XlError.NA) == XlError.NA
    assert npv_cells(-1.0, 100.0, XlError.NA) == XlError.NA
    assert npv_cells(-1.0, [[100.0], [XlError.NA]]) == XlError.NA
    assert npv_cells(-1.0, "text") == XlError.VALUE
    assert npv_cells(-1.0, 100.0, "text") == XlError.VALUE


def test_npv_rate_error_takes_precedence() -> None:
    assert npv_cells(XlError.NA, [None, None]) == XlError.NA
    assert npv_cells(XlError.DIV, XlError.NA) == XlError.DIV
