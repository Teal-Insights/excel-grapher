"""Error-consuming functions for exported code (raise-based error channel).

Exported expressions raise `XlErrorException`, so error-consuming functions
receive lazily-evaluated thunks instead of pre-evaluated values. Each helper
also handles `XlError` sentinel returns from embedded shared functions that
still use the sentinel channel internally.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import cast

from excel_grapher.core import XlError
from excel_grapher.core.types import XlErrorException

from .errors import _raise_if_error
from .ranges import Range
from .values import CellValue

__all__ = [
    "xl_iferror",
    "xl_ifna",
    "xl_isblank",
    "xl_iserror",
    "xl_isna",
    "xl_isnumber",
    "xl_istext",
]


def _resolve_scalar(value_fn: Callable[[], CellValue]) -> CellValue:
    """Evaluate a thunk, resolving 1x1 range views to their single cell value."""
    value = value_fn()
    if isinstance(value, Range) and value.shape == (1, 1):
        return cast("CellValue", value.cell(1, 1))
    return value


def _is_na_error(value: object) -> bool:
    """True only for the `#N/A` sentinel, not the literal text `"#N/A"`."""
    return isinstance(value, XlError) and value is XlError.NA


def xl_iferror(
    value_fn: Callable[[], CellValue], fallback_fn: Callable[[], CellValue]
) -> CellValue:
    """Excel IFERROR over lazily-evaluated value and fallback thunks."""
    try:
        value = _resolve_scalar(value_fn)
    except XlErrorException as exc:
        value = exc.code
    if isinstance(value, XlError):
        return _raise_if_error(_resolve_scalar(fallback_fn))
    return value


def xl_ifna(value_fn: Callable[[], CellValue], fallback_fn: Callable[[], CellValue]) -> CellValue:
    """Excel IFNA: catch `#N/A` only; other Excel errors propagate."""
    try:
        value = _resolve_scalar(value_fn)
    except XlErrorException as exc:
        if exc.code != XlError.NA:
            raise
        value = exc.code
    if _is_na_error(value):
        value = _resolve_scalar(fallback_fn)
    return _raise_if_error(value)


def xl_iserror(value_fn: Callable[[], CellValue]) -> bool:
    """Excel ISERROR: True when evaluating the argument produces any Excel error."""
    try:
        value = _resolve_scalar(value_fn)
    except XlErrorException:
        return True
    return isinstance(value, XlError)


def xl_isna(value_fn: Callable[[], CellValue]) -> bool:
    """Excel ISNA: True when evaluating the argument produces `#N/A`."""
    try:
        value = _resolve_scalar(value_fn)
    except XlErrorException as exc:
        return exc.code == XlError.NA
    return _is_na_error(value)


def xl_isblank(value_fn: Callable[[], CellValue]) -> bool:
    """Excel ISBLANK: IS functions do not propagate errors."""
    try:
        value = value_fn()
    except XlErrorException:
        return False
    if isinstance(value, Range):
        if value.shape != (1, 1):
            return False
        value = value.value_at(1, 1)
    return value is None


def xl_isnumber(value_fn: Callable[[], CellValue]) -> bool:
    """Excel ISNUMBER: False for errors; True only for non-bool numbers."""
    try:
        value = _resolve_scalar(value_fn)
    except XlErrorException:
        return False
    if isinstance(value, XlError):
        return False
    return not isinstance(value, bool) and isinstance(value, (int, float))


def xl_istext(value_fn: Callable[[], CellValue]) -> bool:
    """Excel ISTEXT: False for errors; True only for non-error strings."""
    try:
        value = _resolve_scalar(value_fn)
    except XlErrorException:
        return False
    # XlError subclasses str; Excel ISTEXT returns FALSE for error values.
    return isinstance(value, str) and not isinstance(value, XlError)
