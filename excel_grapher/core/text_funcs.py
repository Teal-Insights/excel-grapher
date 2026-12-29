"""Shared text worksheet function implementations."""

from __future__ import annotations

import math
from decimal import ROUND_HALF_UP, Decimal
from typing import NamedTuple, cast

from .coercions import as_scalar, format_general_number, to_number, to_string, wildcard_regex
from .types import CellValue, XlError

__all__ = [
    "concatenate_cells",
    "left_chars",
    "len_text",
    "lower_text",
    "mid_chars",
    "numbervalue_parse",
    "right_chars",
    "search_text",
    "substitute_text",
    "text_format",
    "trim_text",
    "upper_text",
    "value_from_text",
]

_SUBSTITUTE_ALL = object()


def left_chars(text: CellValue, num_chars: CellValue = 1) -> str | XlError:
    """Return the leftmost characters of text."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    s = to_string(cast(CellValue, scalar))
    n = to_number(num_chars)
    if isinstance(n, XlError):
        return n
    chars = int(n)
    if chars < 0:
        return XlError.VALUE
    return s[:chars]


def right_chars(text: CellValue, num_chars: CellValue = 1) -> str | XlError:
    """Return the rightmost characters of text."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    s = to_string(cast(CellValue, scalar))
    n = to_number(num_chars)
    if isinstance(n, XlError):
        return n
    chars = int(n)
    if chars < 0:
        return XlError.VALUE
    if chars == 0:
        return ""
    return s[-chars:]


def mid_chars(text: CellValue, start_num: CellValue, num_chars: CellValue) -> str | XlError:
    """Return characters from the middle of text."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    s = to_string(cast(CellValue, scalar))
    start = to_number(start_num)
    if isinstance(start, XlError):
        return start
    num = to_number(num_chars)
    if isinstance(num, XlError):
        return num
    start_idx = int(start) - 1
    chars = int(num)
    if start_idx < 0 or chars < 0:
        return XlError.VALUE
    return s[start_idx : start_idx + chars]


def concatenate_cells(*args: CellValue) -> str | XlError:
    """Concatenate text values."""
    parts: list[str] = []
    for a in args:
        if isinstance(a, XlError):
            return a
        scalar = as_scalar(a)
        if isinstance(scalar, XlError):
            return scalar
        parts.append(to_string(cast(CellValue, scalar)))
    return "".join(parts)


class _FixedTextFormat(NamedTuple):
    """Decimal places, thousands grouping, percent, and zero suppression."""

    decimals: int
    grouped: bool
    percent: bool
    suppress_zero: bool


_FIXED_TEXT_FORMATS: dict[str, _FixedTextFormat] = {
    "#": _FixedTextFormat(0, False, False, True),
    "0": _FixedTextFormat(0, False, False, False),
    "0.0": _FixedTextFormat(1, False, False, False),
    "0.00": _FixedTextFormat(2, False, False, False),
    "0.000": _FixedTextFormat(3, False, False, False),
    "#,##0": _FixedTextFormat(0, True, False, False),
    "#,##0.00": _FixedTextFormat(2, True, False, False),
    "0%": _FixedTextFormat(0, False, True, False),
    "0.0%": _FixedTextFormat(1, False, True, False),
    "0.00%": _FixedTextFormat(2, False, True, False),
}


def _format_fixed(number: float, spec: _FixedTextFormat) -> str:
    """Round like Excel (halves away from zero on the 15-digit value).

    A rounded zero is `""` when `spec.suppress_zero` is set; otherwise it is
    shown with the requested decimal places. Negative zero is never shown.
    """
    value = Decimal(f"{number:.15g}")
    if spec.percent:
        value *= 100
    rounded = value.quantize(Decimal(1).scaleb(-spec.decimals), rounding=ROUND_HALF_UP)
    if rounded == 0:
        if spec.suppress_zero:
            return ""
        rounded = abs(rounded)
    text = f"{rounded:,.{spec.decimals}f}" if spec.grouped else f"{rounded:.{spec.decimals}f}"
    return f"{text}%" if spec.percent else text


def text_format(value: CellValue, format_text: CellValue) -> str | XlError:
    """Format a value as text using a format string (Excel `TEXT`).

    Text and booleans pass through as text. Unsupported formats fall back to
    Excel's General number format.
    """
    scalar = as_scalar(value)
    if isinstance(scalar, XlError):
        return scalar
    if isinstance(format_text, XlError):
        return format_text
    fmt = to_string(format_text)
    if isinstance(scalar, bool):
        return to_string(scalar)
    n = to_number(cast(CellValue, scalar))
    if isinstance(n, XlError):
        return to_string(cast(CellValue, scalar))
    spec = _FIXED_TEXT_FORMATS.get(fmt)
    if spec is not None:
        return _format_fixed(n, spec)
    return format_general_number(n)


def numbervalue_parse(
    text: CellValue,
    decimal_separator: CellValue = ".",
    group_separator: CellValue = None,
) -> float | XlError:
    """Convert text to a number with explicit separators (Excel `NUMBERVALUE`).

    Only the first character of each separator is used. An omitted group
    separator defaults to `,` unless that is the decimal separator. Spaces are
    ignored anywhere, empty text is `0`, and each trailing `%` divides by 100.
    """
    if isinstance(text, XlError):
        return text
    if isinstance(decimal_separator, XlError):
        return decimal_separator
    if isinstance(group_separator, XlError):
        return group_separator

    if not isinstance(text, str):
        return to_number(text)

    dec_sep = to_string(decimal_separator)[:1]
    if group_separator is None:
        grp_sep = "" if dec_sep == "," else ","
    else:
        grp_sep = to_string(group_separator)[:1]
    if dec_sep == "" or dec_sep == grp_sep:
        return XlError.VALUE

    # `split()` also drops non-breaking spaces.
    s = "".join(text.split())
    if s == "":
        return 0.0
    currency_symbols = "$€£¥"
    s = s.strip(currency_symbols)
    if s == "":
        return XlError.VALUE
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
        if s == "":
            return XlError.VALUE
    percent_count = len(s) - len(s.rstrip("%"))
    s = s.rstrip("%")
    if s == "":
        return XlError.VALUE
    sign = 1.0
    if s.startswith(("+", "-")):
        if s[0] == "-":
            sign = -1.0
        s = s[1:]
    s = s.strip(currency_symbols)
    if s == "" or s.count(dec_sep) > 1:
        return XlError.VALUE
    integer_part, _, fraction_part = s.partition(dec_sep)
    if grp_sep and grp_sep in fraction_part:
        return XlError.VALUE
    if grp_sep:
        integer_part = integer_part.replace(grp_sep, "")
    try:
        value = float(f"{integer_part}.{fraction_part}" if fraction_part else integer_part)
    except ValueError:
        return XlError.VALUE
    value /= 100.0**percent_count
    if negative:
        value = -abs(value)
    return value * sign


def lower_text(text: CellValue) -> str | XlError:
    """Return lowercase text."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    return to_string(cast(CellValue, scalar)).lower()


def upper_text(text: CellValue) -> str | XlError:
    """Return uppercase text."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    return to_string(cast(CellValue, scalar)).upper()


def trim_text(text: CellValue) -> str | XlError:
    """Remove leading, trailing, and repeated ASCII spaces (Excel `TRIM`)."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    s = to_string(cast(CellValue, scalar))
    return " ".join(part for part in s.split(" ") if part)


def len_text(text: CellValue) -> int | XlError:
    """Return the character length of text (Excel `LEN`)."""
    scalar = as_scalar(text)
    if isinstance(scalar, XlError):
        return scalar
    return len(to_string(cast(CellValue, scalar)))


def substitute_text(
    text: CellValue,
    old_text: CellValue,
    new_text: CellValue,
    instance_num: object = _SUBSTITUTE_ALL,
) -> str | XlError:
    """Replace occurrences of `old_text` with `new_text` (Excel `SUBSTITUTE`)."""
    text_scalar = as_scalar(text)
    if isinstance(text_scalar, XlError):
        return text_scalar
    old_scalar = as_scalar(old_text)
    if isinstance(old_scalar, XlError):
        return old_scalar
    new_scalar = as_scalar(new_text)
    if isinstance(new_scalar, XlError):
        return new_scalar

    s = to_string(cast(CellValue, text_scalar))
    old_str = to_string(cast(CellValue, old_scalar))
    new_str = to_string(cast(CellValue, new_scalar))

    if instance_num is _SUBSTITUTE_ALL:
        if old_str == "":
            return s
        return s.replace(old_str, new_str)

    inst_num = to_number(cast(CellValue, instance_num))
    if isinstance(inst_num, XlError):
        return inst_num
    occurrence = int(inst_num)
    if occurrence < 1:
        return XlError.VALUE
    if old_str == "":
        return s

    start = 0
    for _ in range(occurrence):
        pos = s.find(old_str, start)
        if pos == -1:
            return s
        start = pos + len(old_str)
    pos = start - len(old_str)
    return s[:pos] + new_str + s[start:]


def value_from_text(text: CellValue) -> float | XlError:
    """Convert locale-formatted text to a number (Excel VALUE).

    Unlike `NUMBERVALUE`, empty or all-space text is `#VALUE!`.
    """
    if isinstance(text, str) and text.strip() == "":
        return XlError.VALUE
    parsed = numbervalue_parse(text)
    if parsed is XlError.VALUE and isinstance(text, str):
        return to_number(text)
    return parsed


def search_text(
    find_text: CellValue, within_text: CellValue, start_num: CellValue = 1
) -> int | XlError:
    """Return the 1-based position of `find_text` in `within_text` (Excel `SEARCH`).

    Matching is case-insensitive and supports Excel wildcards (`?`, `*`, `~`).
    Numbers and booleans are searched as their text. An empty `find_text`
    matches at `start_num`.

    Args:
        find_text: Text or wildcard pattern to find.
        within_text: Text to search.
        start_num: 1-based position to start from; truncated to an integer.

    Returns:
        The position of the first match at or after `start_num`; the first
        error argument; or `#VALUE!` when `start_num` is below 1 or past the
        end of `within_text`, or there is no match.
    """
    find_scalar = as_scalar(find_text)
    if isinstance(find_scalar, XlError):
        return find_scalar
    within_scalar = as_scalar(within_text)
    if isinstance(within_scalar, XlError):
        return within_scalar
    start_value = to_number(start_num)
    if isinstance(start_value, XlError):
        return start_value
    within = to_string(cast(CellValue, within_scalar))
    if not math.isfinite(start_value):
        return XlError.VALUE
    start = int(start_value)
    if start < 1 or start > len(within):
        return XlError.VALUE
    find = to_string(cast(CellValue, find_scalar))
    if not find:
        return start
    found = wildcard_regex(find, anchored=False, trailing_tilde_literal=False).search(
        within, start - 1
    )
    return XlError.VALUE if found is None else found.start() + 1
