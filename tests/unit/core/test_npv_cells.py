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


def test_npv_rate_of_minus_one_is_div_error() -> None:
    assert npv_cells(-1.0, 100.0) == XlError.DIV
