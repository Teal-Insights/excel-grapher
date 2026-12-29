from __future__ import annotations

from datetime import UTC, date, datetime, time

import pytest

from excel_grapher.core.coercions import (
    datetime_to_excel_serial,
    excel_compare_key,
    to_number,
)
from excel_grapher.core.datetime_funcs import day_of_date, month_of_date, year_of_date
from excel_grapher.core.grid import Range
from excel_grapher.core.types import ExcelRange, XlError


@pytest.mark.parametrize(
    "value, expected",
    [
        (datetime(2028, 8, 15), (2028, 8, 15)),
        (datetime(2028, 8, 15, 14, 30, 45), (2028, 8, 15)),
        (datetime(2028, 8, 15, 12, 0, tzinfo=UTC), (2028, 8, 15)),
        (date(2024, 2, 29), (2024, 2, 29)),
        (date(2000, 2, 29), (2000, 2, 29)),
        (date(1900, 1, 1), (1900, 1, 1)),
        (date(1900, 2, 28), (1900, 2, 28)),
        (date(1900, 3, 1), (1900, 3, 1)),
        (date(9999, 12, 31), (9999, 12, 31)),
        (time(0, 0), (1900, 1, 0)),
        (time(12, 30), (1900, 1, 0)),
    ],
)
def test_date_datetime_and_time_inputs(value: object, expected: tuple[int, int, int]) -> None:
    year, month, day = expected
    assert year_of_date(value) == year
    assert month_of_date(value) == month
    assert day_of_date(value) == day


@pytest.mark.parametrize(
    "serial, expected",
    [
        (0, (1900, 1, 0)),
        (0.5, (1900, 1, 0)),
        (-0.0, (1900, 1, 0)),
        (None, (1900, 1, 0)),
        (False, (1900, 1, 0)),
        (True, (1900, 1, 1)),
        (1, (1900, 1, 1)),
        (1.9, (1900, 1, 1)),
        (31, (1900, 1, 31)),
        (32, (1900, 2, 1)),
        (59, (1900, 2, 28)),
        (60, (1900, 2, 29)),
        (60.5, (1900, 2, 29)),
        (61, (1900, 3, 1)),
        (46980, (2028, 8, 15)),
        (46980.75, (2028, 8, 15)),
        (2958465, (9999, 12, 31)),
        (2958465.9999, (9999, 12, 31)),
    ],
)
def test_excel_serial_numbers(serial: object, expected: tuple[int, int, int]) -> None:
    year, month, day = expected
    assert year_of_date(serial) == year
    assert month_of_date(serial) == month
    assert day_of_date(serial) == day


@pytest.mark.parametrize(
    "text, expected",
    [
        ("46980", (2028, 8, 15)),
        ("60", (1900, 2, 29)),
        ("2028-08-15", (2028, 8, 15)),
        ("2028-08-15T14:30:00", (2028, 8, 15)),
        ("1900-01-15", (1900, 1, 15)),
        ("1900-02-28", (1900, 2, 28)),
        ("1900-03-01", (1900, 3, 1)),
    ],
)
def test_string_coercion(text: str, expected: tuple[int, int, int]) -> None:
    year, month, day = expected
    assert year_of_date(text) == year
    assert month_of_date(text) == month
    assert day_of_date(text) == day


@pytest.mark.parametrize(
    "value, expected_error",
    [
        (-1, XlError.NUM),
        (-0.5, XlError.NUM),
        (-1e-9, XlError.NUM),
        (2958466, XlError.NUM),
        (float("inf"), XlError.NUM),
        (float("-inf"), XlError.NUM),
        (float("nan"), XlError.NUM),
        (date(1899, 12, 31), XlError.NUM),
        (datetime(1899, 12, 31, 23, 59, 59), XlError.NUM),
        (datetime(1850, 6, 15), XlError.NUM),
        ("abc", XlError.VALUE),
        ("", XlError.VALUE),
        ("   ", XlError.VALUE),
        ("1899-12-31", XlError.VALUE),
        (XlError.NA, XlError.NA),
        (XlError.REF, XlError.REF),
        (XlError.DIV, XlError.DIV),
        (XlError.VALUE, XlError.VALUE),
        ([[46980]], XlError.VALUE),
        (ExcelRange("S", 1, 1, 2, 1), XlError.VALUE),
        (Range("S", 1, 1, 2, 1, lambda _addr: 46980), XlError.VALUE),
    ],
)
def test_errors_and_invalid_inputs(value: object, expected_error: XlError) -> None:
    assert year_of_date(value) == expected_error
    assert month_of_date(value) == expected_error
    assert day_of_date(value) == expected_error


def test_wrong_arity_returns_value_error() -> None:
    for fn in (year_of_date, month_of_date, day_of_date):
        assert fn() == XlError.VALUE
        assert fn(46980, 46980) == XlError.VALUE


def test_return_types_are_plain_int() -> None:
    assert type(year_of_date(46980.5)) is int
    assert type(month_of_date(46980.5)) is int
    assert type(day_of_date(46980.5)) is int


@pytest.mark.parametrize(
    "dt, expected_serial",
    [
        (datetime(1899, 12, 31), -1.0),
        (datetime(1899, 12, 31, 12, 0), -0.5),
        (datetime(1900, 1, 1), 1.0),
        (datetime(1900, 1, 15), 15.0),
        (datetime(1900, 2, 28), 59.0),
        (datetime(1900, 3, 1), 61.0),
        (datetime(2028, 8, 15), 46980.0),
    ],
)
def test_datetime_to_excel_serial_lotus_1900(dt: datetime, expected_serial: float) -> None:
    assert datetime_to_excel_serial(dt) == expected_serial
    assert to_number(dt) == expected_serial
    if dt.year >= 1900:
        assert (
            year_of_date(expected_serial),
            month_of_date(expected_serial),
            day_of_date(expected_serial),
        ) == (
            dt.year,
            dt.month,
            dt.day,
        )


def test_to_number_and_compare_key_for_date_datetime_time() -> None:
    assert to_number(datetime(2028, 8, 15, 12, 0)) == 46980.5
    assert to_number(date(2028, 8, 15)) == 46980.0
    assert to_number(time(12, 0)) == 0.5
    assert to_number(time(0, 0)) == 0.0
    assert excel_compare_key(datetime(2028, 8, 15)) == (0, 46980.0)
    assert excel_compare_key(date(1900, 1, 1)) == (0, 1.0)
    assert excel_compare_key(time(12, 0)) == (0, 0.5)
