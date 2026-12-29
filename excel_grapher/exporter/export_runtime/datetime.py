"""Raise-only boundary wrappers for date/time worksheet functions."""

from __future__ import annotations

from excel_grapher.core.datetime_funcs import day_of_date, month_of_date, year_of_date

from .errors import raise_if_sentinel_int

__all__ = [
    "xl_day",
    "xl_month",
    "xl_year",
]


def xl_year(serial_number: object) -> int:
    """Return the year of an Excel date serial or `date`/`datetime`, raising on Excel errors."""
    return raise_if_sentinel_int(year_of_date(serial_number))


def xl_month(serial_number: object) -> int:
    """Return the month of an Excel date serial or `date`/`datetime`, raising on Excel errors."""
    return raise_if_sentinel_int(month_of_date(serial_number))


def xl_day(serial_number: object) -> int:
    """Return the day of an Excel date serial or `date`/`datetime`, raising on Excel errors."""
    return raise_if_sentinel_int(day_of_date(serial_number))
