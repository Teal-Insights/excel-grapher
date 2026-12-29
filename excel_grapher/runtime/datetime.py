"""Excel date/time functions for the export runtime."""

from __future__ import annotations

from datetime import date, datetime

from excel_grapher.core.coercions import datetime_to_excel_serial
from excel_grapher.core.datetime_funcs import day_of_date, month_of_date, year_of_date
from excel_grapher.core.types import XlError

__all__ = ["xl_day", "xl_month", "xl_today", "xl_year"]


def xl_today() -> float:
    """Return today's date as an Excel serial number."""
    today = datetime.combine(date.today(), datetime.min.time())
    return datetime_to_excel_serial(today)


def xl_year(serial_number: object) -> int | XlError:
    """Return the year of an Excel date serial or `date`/`datetime`."""
    return year_of_date(serial_number)


def xl_month(serial_number: object) -> int | XlError:
    """Return the month of an Excel date serial or `date`/`datetime`."""
    return month_of_date(serial_number)


def xl_day(serial_number: object) -> int | XlError:
    """Return the day of the month of an Excel date serial or `date`/`datetime`."""
    return day_of_date(serial_number)
