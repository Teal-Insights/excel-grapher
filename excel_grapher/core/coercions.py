"""Excel-style scalar coercions and value helpers (representation-agnostic)."""

from __future__ import annotations

import numbers
import re
from collections.abc import Iterable, Iterator
from datetime import date, datetime, time
from functools import lru_cache
from typing import TypeVar, cast

# Imported for isinstance checks; stripped when coercions are embedded (Range is
# already inlined from core.grid.ranges ahead of this module).
from excel_grapher.core.grid.grid import Scalar, _as_nested_rows_from_ndarray
from excel_grapher.core.grid.ranges import Range

from .types import CellValue, ExcelRange, FormulaValue, XlError

_EXCEL_EPOCH = datetime(1899, 12, 30)
_EXCEL_LOTUS_CUTOFF = datetime(1900, 3, 1)
_EXCEL_MIN_DATE = datetime(1900, 1, 1)
T = TypeVar("T")


def _is_ndarray_like(value: object) -> bool:
    """Duck-type NumPy ndarrays without importing NumPy.

    Fast-path materialization buffers expose ``ndim`` / ``flat`` / ``tolist``.
    Matches `Grid.wrap` / `_as_nested_rows_from_ndarray` so coercions stay
    import-light for NumPy-free installs and exports.
    """
    if _as_nested_rows_from_ndarray(value) is not None:
        return True
    ndim = getattr(value, "ndim", None)
    return isinstance(ndim, int) and ndim >= 1 and hasattr(value, "flat")


_PLAIN_SCALAR_TYPES = frozenset({bool, int, float, str, type(None)})


def as_scalar(value: object) -> Scalar:
    """Collapse range/array values to `#VALUE!` for scalar coercion contexts.

    Lazy `Range`, unbound `ExcelRange`, and nested lists are not valid scalar
    operands. Materialized ndarray buffers (fast-path internals) also collapse
    to `#VALUE!`. Does not evaluate cells inside a `Range`.

    Cells of an exact plain scalar type return immediately: `_is_ndarray_like`
    probes several attributes that miss on every ordinary cell, and `to_number`
    / `to_string` call this once per cell in the per-cell loops.
    """
    if type(value) in _PLAIN_SCALAR_TYPES:
        return cast("float | int | str | bool | None", value)
    if isinstance(value, (Range, ExcelRange, list, tuple)) or _is_ndarray_like(value):
        return XlError.VALUE
    return cast(Scalar, value)


def datetime_to_excel_serial(value: datetime) -> float:
    """Convert a `datetime` to an Excel 1900-system serial number.

    Follows Excel's Lotus 1-2-3 leap-year convention: `1900-01-01` -> `1.0`,
    `1900-02-28` -> `59.0`, `1900-03-01` -> `61.0` (serial `60` is Excel's
    fictitious `1900-02-29`). Pre-`1900-01-01` values return strictly negative
    serials relative to `1900-01-01` so date functions reject them with `#NUM!`.
    Timezone info, if present, is stripped without shifting wall time.
    """
    naive = value.replace(tzinfo=None) if value.tzinfo is not None else value
    if naive < _EXCEL_MIN_DATE:
        delta = naive - _EXCEL_MIN_DATE
        return delta.days + (delta.seconds + delta.microseconds / 1_000_000) / 86_400.0
    delta = naive - _EXCEL_EPOCH
    days = delta.days - 1 if naive < _EXCEL_LOTUS_CUTOFF else delta.days
    return days + (delta.seconds + delta.microseconds / 1_000_000) / 86_400.0


def _try_parse_iso_date_serial(text: str) -> float | None:
    stripped = text.strip()
    if not stripped:
        return None
    try:
        if "T" in stripped or " " in stripped:
            parsed = datetime.fromisoformat(stripped.replace("Z", "+00:00"))
            if parsed.tzinfo is not None:
                parsed = parsed.replace(tzinfo=None)
        else:
            parsed = datetime.combine(date.fromisoformat(stripped), datetime.min.time())
        if parsed < _EXCEL_MIN_DATE:
            return None
        return datetime_to_excel_serial(parsed)
    except ValueError:
        return None


def try_coerce_string_to_float(text: str) -> float | None:
    """Parse one Excel numeric string; empty/whitespace text fails (`None`)."""
    stripped = text.strip()
    if stripped == "":
        return None
    try:
        return float(stripped)
    except ValueError:
        return _try_parse_iso_date_serial(stripped)


def to_native(value: T) -> T:
    """Unwrap numpy scalars; otherwise return *value* unchanged."""
    item = getattr(value, "item", None)
    if callable(item):
        return cast("T", item())
    return value


def to_number(value: FormulaValue) -> float | XlError:
    scalar = as_scalar(value)
    if isinstance(scalar, XlError):
        return scalar
    value = cast(CellValue, scalar)
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return 1.0 if value else 0.0
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, datetime):
        return datetime_to_excel_serial(value)
    if isinstance(value, date):
        return datetime_to_excel_serial(datetime.combine(value, datetime.min.time()))
    if isinstance(value, time):
        return (
            value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1_000_000
        ) / 86_400.0
    if isinstance(value, str):
        number = try_coerce_string_to_float(value)
        if number is None:
            return XlError.VALUE
        return number
    return XlError.VALUE


def to_int(value: FormulaValue) -> int | XlError:
    """Coerce a CellValue to an integer using Excel-style numeric coercion.

    For functions that operate on integer indices (e.g. CHOOSE/INDEX/MATCH)
    while propagating Excel errors.
    """
    n = to_number(value)
    if isinstance(n, XlError):
        return n
    return int(n)


def format_general_number(value: float | int) -> str:
    """Format a number as Excel's General format does when converting to text.

    The value keeps 15 significant digits (trailing zeros trimmed). Fixed-point
    notation is used while it fits in 20 characters (sign excluded); longer
    values switch to scientific notation with at least two exponent digits
    (`1E+20`, `1.2345678901E-09`).
    """
    f = float(value)
    if f == 0 or f != f or f in (float("inf"), float("-inf")):
        return "0" if f == 0 else str(f)
    mantissa, exponent_text = f"{abs(f):.14e}".split("e")
    exponent = int(exponent_text)
    digits = mantissa.replace(".", "").rstrip("0") or "0"
    if exponent >= 0:
        if len(digits) <= exponent + 1:
            fixed = digits + "0" * (exponent + 1 - len(digits))
        else:
            fixed = f"{digits[: exponent + 1]}.{digits[exponent + 1 :]}"
    else:
        fixed = f"0.{'0' * (-exponent - 1)}{digits}"
    if len(fixed) <= 20:
        text = fixed
    else:
        fraction = f".{digits[1:]}" if len(digits) > 1 else ""
        sign = "+" if exponent >= 0 else "-"
        text = f"{digits[0]}{fraction}E{sign}{abs(exponent):02d}"
    return f"-{text}" if f < 0 else text


def to_string(value: FormulaValue) -> str:
    scalar = as_scalar(value)
    if isinstance(scalar, XlError):
        return scalar.value
    value = cast(CellValue, scalar)
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return format_general_number(float(value))
    if isinstance(value, str):
        return value
    return str(value)


def to_bool(value: FormulaValue) -> bool | XlError:
    scalar = as_scalar(value)
    if isinstance(scalar, XlError):
        return scalar
    value = cast(CellValue, scalar)
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return float(value) != 0.0
    if isinstance(value, str):
        s = value.strip().upper()
        if s == "":
            return False
        if s == "TRUE":
            return True
        if s == "FALSE":
            return False
        return XlError.VALUE
    return XlError.VALUE


def excel_casefold(value: str) -> str:
    return value.casefold()


def excel_compare_key(value: FormulaValue) -> tuple[int, float | str | bool]:
    """Return `(type_rank, key)` using Excel's number < text < logical order.

    A blank (`None`) compares as the number `0`. `date`/`datetime`/`time` values
    compare as their Excel serial numbers. The empty string is text. Comparison
    never coerces across types.
    """
    if value is None:
        return 0, 0.0
    if isinstance(value, bool):
        return 2, value
    if isinstance(value, numbers.Real):
        return 0, float(value)
    if isinstance(value, (date, time)):
        serial = to_number(cast(CellValue, value))
        if not isinstance(serial, XlError):
            return 0, serial
    if isinstance(value, str):
        return 1, excel_casefold(value)
    return 1, excel_casefold(to_string(value))


@lru_cache(maxsize=256)
def wildcard_regex(
    pattern: str, *, anchored: bool, trailing_tilde_literal: bool = True
) -> re.Pattern[str]:
    """Compile an Excel wildcard pattern into a case-insensitive regex.

    `*` matches any run of characters (including line breaks), `?` any single
    character (including line breaks), and `~` escapes the next character.
    Criteria functions (`COUNTIF`, `SUMIF`, …) match the whole string
    (`anchored=True`) and treat a trailing `~` as literal; `SEARCH` finds the
    pattern anywhere (`anchored=False`) and ignores a trailing `~`.

    Args:
        pattern: Excel wildcard text.
        anchored: Whether the regex must match the whole string.
        trailing_tilde_literal: Whether a trailing unescaped `~` matches a
            literal tilde (`True` for criteria functions, `False` for `SEARCH`).

    Returns:
        The compiled pattern.
    """
    out: list[str] = [r"\A"] if anchored else []
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~":
            if i + 1 < len(pattern):
                i += 1
                out.append(re.escape(pattern[i]))
            elif trailing_tilde_literal:
                out.append(re.escape(ch))
        elif ch == "*":
            if not out or out[-1] != ".*":
                out.append(".*")
        elif ch == "?":
            out.append(".")
        else:
            out.append(re.escape(ch))
        i += 1
    if anchored:
        out.append(r"\Z")
    return re.compile("".join(out), re.IGNORECASE | re.DOTALL)


def flatten(*args: object) -> Iterator[FormulaValue]:
    """Flatten nested lists, lazy `Range` values, and ndarray buffers in row-major order.

    Full-scan reductions (`SUM`, `COUNTIF`, …) and generic-function error
    prechecks (`get_error`) use this helper to walk multi-cell args. Selective
    consumers (`INDEX`, `MATCH`, lookups) skip `get_error` so they are not
    forced to evaluate sibling cells. Ndarray inputs are supported only for
    fast-path materialization buffers, not as persisted `CellValue` results.
    """
    for arg in args:
        if _is_ndarray_like(arg):
            flat = getattr(arg, "flat", None)
            if flat is not None:
                yield from (cast("FormulaValue", v) for v in flat)
            else:
                rows = _as_nested_rows_from_ndarray(arg)
                assert rows is not None
                yield from flatten(*rows)
            continue
        if isinstance(arg, Range):
            yield from arg.iter_raw()
            continue
        if isinstance(arg, (list, tuple)):
            yield from flatten(*arg)
            continue
        yield cast("CellValue", arg)


def get_error(*args: object) -> XlError | None:
    """Return the first flattened `XlError`, if any.

    Walks ndarrays, nested lists, and lazy `Range` cells via `flatten`. Lookup
    functions skip this precheck so selective Grid access stays consumer-driven.
    """
    for v in flatten(*args):
        if isinstance(v, XlError):
            return v
    return None


def numeric_values(values: Iterable[FormulaValue]) -> tuple[list[float], XlError | None]:
    nums: list[float] = []
    for v in values:
        n = to_number(v)
        if isinstance(n, XlError):
            return ([], n)
        nums.append(float(n))
    return (nums, None)
