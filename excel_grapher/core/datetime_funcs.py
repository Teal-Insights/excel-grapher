"""Shared date/time worksheet function implementations."""

from __future__ import annotations

import math
from datetime import date, time, timedelta
from typing import cast

from .coercions import as_scalar, to_number
from .types import CellValue, XlError

__all__ = [
    "day_of_date",
    "month_of_date",
    "year_of_date",
]

_EXCEL_EPOCH_DATE = date(1899, 12, 30)
_EXCEL_PRE_LOTUS_EPOCH_DATE = date(1899, 12, 31)
# Serial number for 9999-12-31 in Excel's 1900 date system.
_EXCEL_MAX_SERIAL = 2_958_465


def _serial_to_ymd(serial_number: object) -> tuple[int, int, int] | XlError:
    """Resolve an Excel serial number, `date`, `datetime`, or `time` to `(year, month, day)`.

    Matches Excel's 1900 date system:
    - `0 <= serial < 1` (including blank `None`, `False`, and `datetime.time`) maps to `(1900, 1, 0)`.
    - `1 <= int(serial) <= 59` maps to `1900-01-01` .. `1900-02-28`.
    - `int(serial) == 60` maps to `(1900, 2, 29)` (Lotus 1-2-3 leap day).
    - `61 <= int(serial) <= 2958465` maps to `1900-03-01` .. `9999-12-31`.
    - Negative, non-finite, or `> 2958465` serials return `XlError.NUM`.
    - Non-numeric / non-date strings and multi-cell ranges return `XlError.VALUE`.
    """
    scalar = as_scalar(serial_number)
    if isinstance(scalar, XlError):
        return scalar
    if isinstance(scalar, date):
        if scalar.year < 1900 or scalar.year > 9999:
            return XlError.NUM
        return (scalar.year, scalar.month, scalar.day)
    if isinstance(scalar, time):
        return (1900, 1, 0)
    serial = to_number(cast(CellValue, scalar))
    if isinstance(serial, XlError):
        return serial
    if not math.isfinite(serial) or serial < 0.0:
        return XlError.NUM
    day_num = int(serial)
    if day_num > _EXCEL_MAX_SERIAL:
        return XlError.NUM
    if day_num == 0:
        return (1900, 1, 0)
    if day_num < 60:
        resolved = _EXCEL_PRE_LOTUS_EPOCH_DATE + timedelta(days=day_num)
        return (resolved.year, resolved.month, resolved.day)
    if day_num == 60:
        return (1900, 2, 29)
    resolved = _EXCEL_EPOCH_DATE + timedelta(days=day_num)
    return (resolved.year, resolved.month, resolved.day)


def year_of_date(serial_number: object) -> int | XlError:
    """Return the year (1900..9999) of an Excel date (Excel `YEAR`)."""
    ymd = _serial_to_ymd(serial_number)
    if isinstance(ymd, XlError):
        return ymd
    return ymd[0]


def month_of_date(serial_number: object) -> int | XlError:
    """Return the month (1..12) of an Excel date (Excel `MONTH`)."""
    ymd = _serial_to_ymd(serial_number)
    if isinstance(ymd, XlError):
        return ymd
    return ymd[1]


def day_of_date(serial_number: object) -> int | XlError:
    """Return the day of the month (0..31) of an Excel date (Excel `DAY`)."""
    ymd = _serial_to_ymd(serial_number)
    if isinstance(ymd, XlError):
        return ymd
    return ymd[2]
