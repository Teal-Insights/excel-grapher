"""Coerce workbook and manifest values into series-binding scalars."""

from __future__ import annotations

from datetime import date, datetime, timedelta
from typing import Any

from excel_grapher.series_bindings.types import Scalar

_EXCEL_EPOCH = datetime(1899, 12, 30)
_EXCEL_PRE_LOTUS_EPOCH = datetime(1899, 12, 31)
_BOOL_TRUE = frozenset({"true", "1", "yes"})
_BOOL_FALSE = frozenset({"false", "0", "no"})
# Bound at import time so inlined codegen keeps working when later blocks import the
# ``datetime`` module for compute literals.
_DATETIME_CLS = datetime
_DATE_CLS = date

__all__ = ["coerce_constant", "coerce_scalar", "validate_binding_scalar"]


def _ensure_naive_datetime(value: datetime) -> datetime:
    if value.tzinfo is None:
        return value
    raise ValueError(f"Timezone-aware datetime values are not supported: {value!r}")


def _normalize_date(value: date) -> datetime:
    return datetime.combine(value, datetime.min.time())


def _parse_iso_datetime(text: str) -> datetime:
    stripped = text.strip()
    if not stripped:
        raise ValueError(f"Cannot coerce {text!r} to datetime")
    if "T" in stripped or " " in stripped:
        parsed = datetime.fromisoformat(stripped.replace("Z", "+00:00"))
        return _ensure_naive_datetime(parsed)
    return _normalize_date(date.fromisoformat(stripped))


def _excel_serial_to_datetime(serial: float) -> datetime:
    """Convert an Excel 1900-system day-fraction serial to a naive datetime."""
    if 60.0 <= serial < 61.0:
        raise ValueError(f"Excel serial {serial!r} falls on non-existent 1900-02-29")
    if 1.0 <= serial < 60.0:
        return _EXCEL_PRE_LOTUS_EPOCH + timedelta(days=serial)
    return _EXCEL_EPOCH + timedelta(days=serial)


def _coerce_datetime(raw: Any, *, excel_serial: bool) -> datetime:
    if isinstance(raw, _DATETIME_CLS):
        return _ensure_naive_datetime(raw)
    if isinstance(raw, _DATE_CLS):
        return _normalize_date(raw)
    if isinstance(raw, str):
        return _parse_iso_datetime(raw)
    if excel_serial and isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return _excel_serial_to_datetime(float(raw))
    raise ValueError(f"Cannot coerce {raw!r} to datetime")


def _coerce_bool(raw: Any) -> bool:
    if isinstance(raw, bool):
        return raw
    if isinstance(raw, int) and not isinstance(raw, bool):
        if raw == 0:
            return False
        if raw == 1:
            return True
        raise ValueError(f"Cannot coerce {raw!r} to bool")
    if isinstance(raw, float):
        if raw == 0.0:
            return False
        if raw == 1.0:
            return True
        raise ValueError(f"Cannot coerce {raw!r} to bool")
    text = str(raw).strip().lower()
    if text in _BOOL_TRUE:
        return True
    if text in _BOOL_FALSE:
        return False
    raise ValueError(f"Cannot coerce {raw!r} to bool")


def coerce_scalar(raw: Any, read_as: str) -> Scalar:
    """Coerce a workbook or manifest value using an explicit or automatic read mode."""
    if raw is None:
        return None
    if read_as == "auto":
        if isinstance(raw, bool):
            return raw
        if isinstance(raw, int) and not isinstance(raw, bool):
            return raw
        if isinstance(raw, float):
            return raw
        if isinstance(raw, str):
            return raw
        if isinstance(raw, _DATETIME_CLS):
            return _ensure_naive_datetime(raw)
        if isinstance(raw, _DATE_CLS):
            return _normalize_date(raw)
        return str(raw)
    if read_as == "string":
        return str(raw)
    if read_as == "int":
        return int(raw)
    if read_as == "float":
        return float(raw)
    if read_as == "number":
        if isinstance(raw, int) and not isinstance(raw, bool):
            return raw
        return float(raw)
    if read_as == "bool":
        return _coerce_bool(raw)
    if read_as == "datetime":
        return _coerce_datetime(raw, excel_serial=True)
    raise ValueError(f"Unknown read mode: {read_as!r}")


def coerce_constant(value: Any, *, read_as: str) -> Scalar:
    """Coerce a manifest constant using the effective read mode."""
    return coerce_scalar(value, read_as)


def _type_error(dtype: str, raw: Any) -> TypeError:
    return TypeError(f"expected {dtype}, got {type(raw).__name__}: {raw!r}")


def _as_builtin_scalar(raw: Any) -> Any:
    """Unwrap 0-d array-like scalars (e.g. numpy) to Python builtins via `.item()`.

    Does not import numpy. Multi-element arrays keep their original value so later
    isinstance checks reject them.
    """
    if raw is None or isinstance(
        raw, (str, bytes, bytearray, bool, int, float, _DATETIME_CLS, _DATE_CLS)
    ):
        return raw
    item = getattr(raw, "item", None)
    if not callable(item):
        return raw
    try:
        converted = item()
    except (ValueError, TypeError, RuntimeError):
        return raw
    if converted is None or isinstance(
        converted, (str, bool, int, float, _DATETIME_CLS, _DATE_CLS)
    ):
        return converted
    return raw


def validate_binding_scalar(raw: Any, dtype: str) -> Scalar:
    """Validate a caller-supplied scalar against a binding dtype.

    Unlike `coerce_scalar`, this rejects values that are not already the expected
    Python type (with limited safe coercions such as `int` -> `float`). Numpy
    0-d numeric/bool scalars are accepted after conversion to builtins.

    Args:
        raw: Caller-supplied measure or field value.
        dtype: Binding dtype (`string`, `int`, `float`, `number`, `bool`, `datetime`,
            or `auto`).

    Returns:
        The validated scalar, possibly after a safe coercion.

    Raises:
        TypeError: When `raw` does not match `dtype`.
        ValueError: When a datetime value is timezone-aware or `dtype` is unknown.
    """
    if raw is None or dtype == "auto":
        return raw
    raw = _as_builtin_scalar(raw)
    if dtype == "float":
        if isinstance(raw, bool) or not isinstance(raw, (int, float)):
            raise _type_error(dtype, raw)
        return float(raw)
    if dtype == "number":
        if isinstance(raw, bool) or not isinstance(raw, (int, float)):
            raise _type_error(dtype, raw)
        return raw
    if dtype == "int":
        if isinstance(raw, bool) or not isinstance(raw, int):
            raise _type_error(dtype, raw)
        return raw
    if dtype == "bool":
        if not isinstance(raw, bool):
            raise _type_error(dtype, raw)
        return raw
    if dtype == "string":
        if not isinstance(raw, str):
            raise _type_error(dtype, raw)
        return raw
    if dtype == "datetime":
        if isinstance(raw, _DATETIME_CLS):
            return _ensure_naive_datetime(raw)
        if isinstance(raw, _DATE_CLS):
            return _normalize_date(raw)
        raise _type_error(dtype, raw)
    raise ValueError(f"Unknown binding dtype: {dtype!r}")
