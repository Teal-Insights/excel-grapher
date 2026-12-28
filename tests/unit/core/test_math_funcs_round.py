"""Excel ROUND uses ties-away-from-zero, not Python bankers rounding."""

from __future__ import annotations

import pytest

from excel_grapher.core.math_funcs import round_number, rounddown_number
from excel_grapher.core.types import CellValue, XlError


@pytest.mark.parametrize(
    ("number", "num_digits", "expected"),
    [
        (1.25, 1, 1.3),
        (-1.25, 1, -1.3),
        (2.5, 0, 3.0),
        (-2.5, 0, -3.0),
        (125, -1, 130.0),
        (-125, -1, -130.0),
        (2.567, 2, 2.57),
        (1.24, 1, 1.2),
        (1.26, 1, 1.3),
        (0.5, 0, 1.0),
        (-0.5, 0, -1.0),
        (0, 0, 0.0),
        (True, 0, 1.0),
        ("1.25", 1, 1.3),
        (1.25, 400, 1.25),
        (1.25, -400, 0.0),
        # Floating-point residue slightly below a decimal tie (issue #1134)
        (2.0214999999999996, 3, 2.022),
        (-2.0214999999999996, 3, -2.022),
        # Genuinely below the tie within 15 significant digits
        (2.02149999999999, 3, 2.021),
        (-2.02149999999999, 3, -2.021),
    ],
)
def test_round_number_excel_half_away_from_zero(
    number: CellValue, num_digits: CellValue, expected: float
) -> None:
    assert round_number(number, num_digits) == expected


def test_round_number_text_returns_value_error() -> None:
    assert round_number("not a number", 0) == XlError.VALUE
    assert round_number(1.25, "digits") == XlError.VALUE


def test_round_number_propagates_xl_error() -> None:
    assert round_number(XlError.DIV, 0) == XlError.DIV
    assert round_number(1.25, XlError.NA) == XlError.NA


@pytest.mark.parametrize(
    ("number", "num_digits", "expected"),
    [
        (2.567, 2, 2.56),
        (2.9, 0, 2.0),
        (-1.29, 1, -1.2),
        (125, -1, 120.0),
        (-125, -1, -120.0),
        (0, 0, 0.0),
        (1.25, 400, 1.25),
        (1.25, -400, 0.0),
        # Binary floating-point residue slightly below an exact decimal boundary (issue #1134)
        (1.005 * 100, 1, 100.5),
        (-(1.005 * 100), 1, -100.5),
        (0.29 * 100, 0, 29.0),
        (-(0.29 * 100), 0, -29.0),
        (1.15, 2, 1.15),
        (-1.15, 2, -1.15),
        # Genuinely below the boundary within 15 significant digits
        (100.499999999999, 1, 100.4),
        (-100.499999999999, 1, -100.4),
    ],
)
def test_rounddown_number_excel_toward_zero(
    number: CellValue, num_digits: CellValue, expected: float
) -> None:
    assert rounddown_number(number, num_digits) == expected


def test_rounddown_number_text_returns_value_error() -> None:
    assert rounddown_number("not a number", 0) == XlError.VALUE
    assert rounddown_number(1.25, "digits") == XlError.VALUE


def test_rounddown_number_propagates_xl_error() -> None:
    assert rounddown_number(XlError.DIV, 0) == XlError.DIV
    assert rounddown_number(1.25, XlError.NA) == XlError.NA
