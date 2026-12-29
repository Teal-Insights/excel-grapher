"""Number ↔ text conversions match Excel (expectations probed against live Excel).

- General number → text (concatenation, `CONCATENATE`, text functions) keeps 15
  significant digits and switches to scientific notation past 20 characters.
- `TEXT` rounds halves away from zero on the 15-digit decimal value and never
  shows a negative zero.
- `VALUE` / `NUMBERVALUE` parsing edge cases.
"""

from __future__ import annotations

import pytest

from excel_grapher.core import XlError
from excel_grapher.core.coercions import to_string
from excel_grapher.core.text_funcs import numbervalue_parse, text_format, value_from_text


@pytest.mark.parametrize(
    ("number", "text"),
    [
        (0.1 + 0.2, "0.3"),
        (1 - 0.9, "0.1"),
        (1 / 3, "0.333333333333333"),
        (-1 / 3, "-0.333333333333333"),
        (2 / 3 * 1000000, "666666.666666667"),
        (2**0.5, "1.4142135623731"),
        (1e-7, "0.0000001"),
        (1.5e-7, "0.00000015"),
        (1e-18, "0.000000000000000001"),
        (-1e-18, "-0.000000000000000001"),
        (1.5e-18, "1.5E-18"),
        (1.23456789e-11, "1.23456789E-11"),
        (1.2345678901e-9, "1.2345678901E-09"),
        (1e-307, "1E-307"),
        (1e15, "1000000000000000"),
        (1e19, "10000000000000000000"),
        (-1.23456789012345e19, "-12345678901234500000"),
        (1e20, "1E+20"),
        (-1e20, "-1E+20"),
        (1.5e20, "1.5E+20"),
        (1e100, "1E+100"),
        (123456789012.0, "123456789012"),
        (100000.0, "100000"),
        (-0.0, "0"),
        (0.0, "0"),
    ],
)
def test_general_number_to_text(number: float, text: str) -> None:
    assert to_string(number) == text


@pytest.mark.parametrize(
    ("number", "fmt", "text"),
    [
        (2.5, "0", "3"),
        (-2.5, "0", "-3"),
        (0.125, "0.00", "0.13"),
        (0.0055, "0.000", "0.006"),
        (1234567.125, "0.00", "1234567.13"),
        (1234567.125, "#,##0.00", "1,234,567.13"),
        (1234.5, "#,##0", "1,235"),
        (0.125, "0%", "13%"),
        (0.0055, "0.0%", "0.6%"),
        (-0.0001, "0.0", "0.0"),
        (-0.0001, "0.00", "0.00"),
        (-0.0001, "0.0%", "0.0%"),
        (1.5, "General", "1.5"),
        (0.0, "#", ""),
        (-0.0, "#", ""),
        (0.4, "#", ""),
        (-0.4, "#", ""),
        (-0.0001, "#", ""),
        (0.5, "#", "1"),
        (-0.5, "#", "-1"),
        (2.5, "#", "3"),
        (-2.5, "#", "-3"),
        (3.7, "#", "4"),
        (-3.7, "#", "-4"),
        (1234.5, "#", "1235"),
        (0.49999999999999994, "#", "1"),
    ],
)
def test_text_format_rounds_like_excel(number: float, fmt: str, text: str) -> None:
    assert text_format(number, fmt) == text


def test_text_format_keeps_booleans_and_text_as_text() -> None:
    assert text_format(True, "0") == "TRUE"
    assert text_format("abc", "0.00") == "abc"
    assert text_format("12.5", "0.00") == "12.50"


def test_text_format_hash_blank_text_booleans_and_errors() -> None:
    assert text_format(None, "#") == ""
    assert text_format("0", "#") == ""
    assert text_format("3.7", "#") == "4"
    assert text_format("", "#") == ""
    assert text_format("abc", "#") == "abc"
    assert text_format(True, "#") == "TRUE"
    assert text_format(False, "#") == "FALSE"
    assert text_format(XlError.REF, "#") is XlError.REF


def test_value_of_empty_text_is_value_error() -> None:
    assert value_from_text("") == XlError.VALUE
    assert value_from_text("  ") == XlError.VALUE
    assert value_from_text("$1,000") == 1000.0
    assert value_from_text("(5)") == -5.0


def test_numbervalue_repeated_percent_and_inner_spaces() -> None:
    assert numbervalue_parse("12%%") == pytest.approx(0.0012)
    assert numbervalue_parse(" 1 2 ") == 12.0
    assert numbervalue_parse("") == 0.0


def test_numbervalue_decimal_separator_overrides_default_group_separator() -> None:
    assert numbervalue_parse("3,5", ",") == 3.5
    assert numbervalue_parse("1.234,5", ",", ".") == 1234.5
    assert numbervalue_parse("1.2.3") == XlError.VALUE
