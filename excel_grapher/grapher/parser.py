from __future__ import annotations

import functools
import re
import warnings
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from typing import Literal as TypingLiteral

import fastpyxl.utils.cell

from excel_grapher.core import address_keys as _address_keys
from excel_grapher.core.address_keys import (
    format_cell_key,
    format_range_key,
    quoted_sheet_name_regex,
    quoted_sheet_prefix_regex,
    unescape_formula_sheet_name,
)
from excel_grapher.core.addressing import (
    EXCEL_MAX_COL,
    EXCEL_MAX_ROW,
    resize_criteria_target_range,
)
from excel_grapher.core.excel_function_meta import ref_only_function_names
from excel_grapher.core.excel_function_names import excel_function_call_prefixes
from excel_grapher.core.formula_normalization import (
    NamedRangeReplacementState,
    build_named_range_replacement_state,
    normalize_excel_formula_with_name_state,
    string_literal_spans,
)
from excel_grapher.core.range_shorthand import (
    SheetBounds,
    expand_whole_column_span_deps,
    expand_whole_row_span_deps,
    resolve_whole_column_span,
    resolve_whole_row_span,
)
from excel_grapher.core.types import ExcelRange

from .guard import And, Arith, Compare, GuardExpr, Literal, Neg, Not, Or, RangeRef, intern_guard
from .guard import CellRef as GuardCellRef
from .node import NodeKey

DEFAULT_MAX_RANGE_CELLS = 50_000
"""Inclusive rectangular expansion budget shared by `max_range_cells` defaults."""

# Re-exported for `from excel_grapher.grapher.parser import format_key, ...`
format_key = _address_keys.format_key
normalize_key = _address_keys.normalize_key
parse_address = _address_keys.parse_address
needs_quoting = _address_keys.needs_quoting


@dataclass(frozen=True)
class CellRef:
    sheet: str | None
    column: str
    row: int
    is_absolute_col: bool = False
    is_absolute_row: bool = False
    range_kind: TypingLiteral["cell", "whole_column", "whole_row"] = "cell"


_FUNC_LIKE = {"IF", "OR", "AND", "NOT", "SUM", "MAX", "MIN", "AVG"}

_QUOTED_SHEET_QS = quoted_sheet_name_regex(capture_group="qs")
_QUOTED_SHEET_PREFIX = quoted_sheet_prefix_regex()


def _sheet_from_cell_match(m: re.Match[str]) -> str:
    qs = m.group("qs")
    if qs is not None:
        return unescape_formula_sheet_name(qs)
    us = m.group("us")
    assert us is not None
    return us


def _sheet_from_quoted_group(m: re.Match[str], *, group: str = "sheet") -> str:
    return unescape_formula_sheet_name(m.group(group))


_SHEET_CELL_RE = re.compile(
    rf"(?:{_QUOTED_SHEET_QS}|(?P<us>[A-Za-z][A-Za-z0-9_]*))!\$?(?P<col>[A-Z]{{1,3}})\$?(?P<row>\d+)"
)
# Do not treat `Col` in `Sheet!$Col$Row` as a local ref: the column letter can follow `!$`.
# Sheet tokens may look like A1 (e.g. `S2` / `'S2'`); do not match those as local refs.
# Exclude `:` so bare endpoints in single-prefix ranges (`Sheet1!A1:A3`) are not
# treated as local cells; callers that also expand ranges should still mask spans.
_LOCAL_CELL_RE = re.compile(
    r"(?<![!A-Za-z0-9_.:])(?<!\$)\$?(?P<col>[A-Z]{1,3})\$?(?P<row>\d+)(?![A-Za-z0-9_.!'])"
)

_RANGE_QUOTED_RE = re.compile(
    _QUOTED_SHEET_PREFIX
    + r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)"
)
_RANGE_UNQUOTED_RE = re.compile(
    r"(?<![A-Za-z_])(?P<sheet>[A-Za-z][A-Za-z0-9_]*)!\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)"
)
_RANGE_QUOTED_BOTH_ENDPOINTS_RE = re.compile(
    _QUOTED_SHEET_PREFIX
    + r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*'(?P=sheet)'!\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)"
)
_RANGE_UNQUOTED_BOTH_ENDPOINTS_RE = re.compile(
    r"(?<![A-Za-z_])(?P<sheet>[A-Za-z][A-Za-z0-9_]*)!\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*(?P=sheet)!\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)"
)
_RANGE_LOCAL_RE = re.compile(
    r"(?<![!A-Za-z0-9_.])(?<!\$)\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)(?![A-Za-z0-9_.])"
)
_RANGE_WHOLE_COL_QUOTED_RE = re.compile(
    _QUOTED_SHEET_PREFIX + r"\$?(?P<c1>[A-Z]{1,3})\s*:\s*\$?(?P<c2>[A-Z]{1,3})(?![A-Za-z0-9_])",
    re.IGNORECASE,
)
_RANGE_WHOLE_COL_UNQUOTED_RE = re.compile(
    r"(?<![A-Za-z_'])(?P<sheet>[A-Za-z][A-Za-z0-9_]*)!"
    r"\$?(?P<c1>[A-Z]{1,3})\s*:\s*\$?(?P<c2>[A-Z]{1,3})(?![A-Za-z0-9_])",
    re.IGNORECASE,
)
_RANGE_WHOLE_COL_LOCAL_RE = re.compile(
    r"(?<![!A-Za-z0-9_'])(?<!\$)\$?(?P<c1>[A-Z]{1,3})\s*:\s*\$?(?P<c2>[A-Z]{1,3})"
    r"(?![A-Za-z0-9_])",
    re.IGNORECASE,
)
_RANGE_WHOLE_ROW_QUOTED_RE = re.compile(
    _QUOTED_SHEET_PREFIX + r"\$?(?P<r1>\d+)\s*:\s*\$?(?P<r2>\d+)(?!\d)"
)
_RANGE_WHOLE_ROW_UNQUOTED_RE = re.compile(
    r"(?<![A-Za-z_'])(?P<sheet>[A-Za-z][A-Za-z0-9_]*)!\$?(?P<r1>\d+)\s*:\s*\$?(?P<r2>\d+)(?!\d)"
)
_RANGE_WHOLE_ROW_LOCAL_RE = re.compile(
    r"(?<![!A-Za-z0-9_'])(?<!\$)\$?(?P<r1>\d+)\s*:\s*\$?(?P<r2>\d+)(?!\d)"
)


def _reject_unmasked_ranges(formula: str, *, allow_unmasked_ranges: bool) -> None:
    """Raise if *formula* still contains range spans and opt-in was not given.

    *formula* must already have Excel string literals masked.
    """
    if allow_unmasked_ranges:
        return
    if _scan_range_refs_with_spans(formula):
        raise ValueError(
            "Formula text still contains unmasked range spans; "
            "prefer parse_standalone_cell_refs (or mask_spans) so range endpoints "
            "are not treated as standalone cells, or pass allow_unmasked_ranges=True"
        )


def _scan_cell_refs(formula: str, *, allow_unmasked_ranges: bool = False) -> list[CellRef]:
    """Scan cell refs in formula text whose string literals are already masked."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return []

    _reject_unmasked_ranges(formula, allow_unmasked_ranges=allow_unmasked_ranges)

    out: list[CellRef] = []

    for m in _SHEET_CELL_RE.finditer(formula):
        sheet = _sheet_from_cell_match(m)
        out.append(CellRef(sheet=sheet, column=m.group("col"), row=int(m.group("row"))))

    for m in _LOCAL_CELL_RE.finditer(formula):
        col = m.group("col")
        if col in _FUNC_LIKE:
            continue
        out.append(CellRef(sheet=None, column=col, row=int(m.group("row"))))

    return out


def parse_cell_refs(formula: str, *, allow_unmasked_ranges: bool = False) -> list[CellRef]:
    """Extract single-cell references outside Excel string literals.

    This function does not expand ranges. Use `parse_range_refs_with_spans`
    plus expand_range.
    By default it refuses formula text that still contains range spans — prefer
    `parse_standalone_cell_refs` (or mask spans yourself). Pass
    `allow_unmasked_ranges=True` only when intentionally inspecting raw text
    that may include ranges (for example lookbehind regression tests).
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return []

    return _scan_cell_refs(
        mask_string_literals(formula), allow_unmasked_ranges=allow_unmasked_ranges
    )


def parse_standalone_cell_refs(formula: str) -> list[CellRef]:
    """Extract cell refs after masking range spans.

    Prefer this over `parse_cell_refs` whenever ranges may appear in the same
    text, so single-prefix forms like `Sheet1!A1:A3` do not yield a bare `A3`
    or double-count the range start as a sheet-qualified cell.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    masked = mask_string_literals(formula)
    spans = [span for _start, _end, span in _scan_range_refs_with_spans(masked)]
    return _scan_cell_refs(mask_spans(masked, spans) if spans else masked)


def _scan_cell_refs_with_spans(
    formula: str, *, allow_unmasked_ranges: bool = False
) -> list[tuple[CellRef, tuple[int, int]]]:
    """Scan cell refs and spans in formula text whose string literals are already masked."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return []

    _reject_unmasked_ranges(formula, allow_unmasked_ranges=allow_unmasked_ranges)

    out: list[tuple[CellRef, tuple[int, int]]] = []

    for m in _SHEET_CELL_RE.finditer(formula):
        sheet = _sheet_from_cell_match(m)
        ref = CellRef(sheet=sheet, column=m.group("col"), row=int(m.group("row")))
        out.append((ref, m.span()))

    for m in _LOCAL_CELL_RE.finditer(formula):
        col = m.group("col")
        if col in _FUNC_LIKE:
            continue
        ref = CellRef(sheet=None, column=col, row=int(m.group("row")))
        out.append((ref, m.span()))

    return out


def parse_cell_refs_with_spans(
    formula: str, *, allow_unmasked_ranges: bool = False
) -> list[tuple[CellRef, tuple[int, int]]]:
    """Like parse_cell_refs, but returns (CellRef, (start, end)) span positions in `formula`."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return []

    return _scan_cell_refs_with_spans(
        mask_string_literals(formula), allow_unmasked_ranges=allow_unmasked_ranges
    )


def parse_standalone_cell_refs_with_spans(
    formula: str,
) -> list[tuple[CellRef, tuple[int, int]]]:
    """Like `parse_standalone_cell_refs`, but keep character spans in `formula`.

    Spans remain valid in the original text because `mask_spans` only replaces
    range characters with spaces of the same width.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    masked = mask_string_literals(formula)
    spans = [span for _start, _end, span in _scan_range_refs_with_spans(masked)]
    return _scan_cell_refs_with_spans(mask_spans(masked, spans) if spans else masked)


def parse_range_refs_with_spans(formula: str) -> list[tuple[CellRef, CellRef, tuple[int, int]]]:
    """Extract range references from a formula as (start, end, (span_start, span_end)).

    The span corresponds to the exact matched substring in the original formula and is
    intended for masking to prevent endpoint tokens from being re-parsed as separate refs.
    String literals are ignored so quoted range text is not treated as a dependency.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    return _scan_range_refs_with_spans(mask_string_literals(formula))


def _scan_range_refs_with_spans(formula: str) -> list[tuple[CellRef, CellRef, tuple[int, int]]]:
    """Scan range refs in formula text whose string literals are already masked."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return []

    out: list[tuple[CellRef, CellRef, tuple[int, int]]] = []

    for m in _RANGE_WHOLE_COL_QUOTED_RE.finditer(formula):
        sheet = _sheet_from_quoted_group(m)
        start = CellRef(sheet=sheet, column=m.group("c1").upper(), row=0, range_kind="whole_column")
        end = CellRef(sheet=sheet, column=m.group("c2").upper(), row=0, range_kind="whole_column")
        out.append((start, end, m.span()))

    for m in _RANGE_WHOLE_COL_UNQUOTED_RE.finditer(formula):
        sheet = m.group("sheet")
        start = CellRef(sheet=sheet, column=m.group("c1").upper(), row=0, range_kind="whole_column")
        end = CellRef(sheet=sheet, column=m.group("c2").upper(), row=0, range_kind="whole_column")
        out.append((start, end, m.span()))

    for m in _RANGE_WHOLE_COL_LOCAL_RE.finditer(formula):
        c1 = m.group("c1").upper()
        if c1 in _FUNC_LIKE:
            continue
        start = CellRef(sheet=None, column=c1, row=0, range_kind="whole_column")
        end = CellRef(sheet=None, column=m.group("c2").upper(), row=0, range_kind="whole_column")
        out.append((start, end, m.span()))

    for m in _RANGE_WHOLE_ROW_QUOTED_RE.finditer(formula):
        sheet = _sheet_from_quoted_group(m)
        start = CellRef(sheet=sheet, column="", row=int(m.group("r1")), range_kind="whole_row")
        end = CellRef(sheet=sheet, column="", row=int(m.group("r2")), range_kind="whole_row")
        out.append((start, end, m.span()))

    for m in _RANGE_WHOLE_ROW_UNQUOTED_RE.finditer(formula):
        sheet = m.group("sheet")
        start = CellRef(sheet=sheet, column="", row=int(m.group("r1")), range_kind="whole_row")
        end = CellRef(sheet=sheet, column="", row=int(m.group("r2")), range_kind="whole_row")
        out.append((start, end, m.span()))

    for m in _RANGE_WHOLE_ROW_LOCAL_RE.finditer(formula):
        start = CellRef(sheet=None, column="", row=int(m.group("r1")), range_kind="whole_row")
        end = CellRef(sheet=None, column="", row=int(m.group("r2")), range_kind="whole_row")
        out.append((start, end, m.span()))

    for m in _RANGE_QUOTED_BOTH_ENDPOINTS_RE.finditer(formula):
        sheet = _sheet_from_quoted_group(m)
        out.append(
            (
                CellRef(sheet=sheet, column=m.group("c1"), row=int(m.group("r1"))),
                CellRef(sheet=sheet, column=m.group("c2"), row=int(m.group("r2"))),
                m.span(),
            )
        )

    for m in _RANGE_UNQUOTED_BOTH_ENDPOINTS_RE.finditer(formula):
        sheet = m.group("sheet")
        out.append(
            (
                CellRef(sheet=sheet, column=m.group("c1"), row=int(m.group("r1"))),
                CellRef(sheet=sheet, column=m.group("c2"), row=int(m.group("r2"))),
                m.span(),
            )
        )

    for m in _RANGE_QUOTED_RE.finditer(formula):
        sheet = _sheet_from_quoted_group(m)
        out.append(
            (
                CellRef(sheet=sheet, column=m.group("c1"), row=int(m.group("r1"))),
                CellRef(sheet=sheet, column=m.group("c2"), row=int(m.group("r2"))),
                m.span(),
            )
        )

    for m in _RANGE_UNQUOTED_RE.finditer(formula):
        sheet = m.group("sheet")
        out.append(
            (
                CellRef(sheet=sheet, column=m.group("c1"), row=int(m.group("r1"))),
                CellRef(sheet=sheet, column=m.group("c2"), row=int(m.group("r2"))),
                m.span(),
            )
        )

    for m in _RANGE_LOCAL_RE.finditer(formula):
        out.append(
            (
                CellRef(sheet=None, column=m.group("c1"), row=int(m.group("r1"))),
                CellRef(sheet=None, column=m.group("c2"), row=int(m.group("r2"))),
                m.span(),
            )
        )

    return out


def expand_range(
    *,
    sheet: str,
    start_col: str,
    start_row: int,
    end_col: str,
    end_row: int,
    max_cells: int,
) -> list[tuple[str, str]]:
    """Expand an A1 range into individual `(sheet, A1)` dependencies.

    A range whose cell count is at most `max_cells` is enumerated in full
    (row-major). A range of exactly `max_cells` cells is included; one extra
    cell is enough to reject the rectangle.

    Args:
        sheet: Sheet that owns the rectangle.
        start_col: Start column letters (either corner).
        start_row: Start row (either corner).
        end_col: End column letters (either corner).
        end_row: End row (either corner).
        max_cells: Inclusive expansion budget.

    Returns:
        One `(sheet, A1)` pair per cell in the rectangle.

    Raises:
        ValueError: If the rectangle has more than `max_cells` cells.
    """
    c1i = fastpyxl.utils.cell.column_index_from_string(start_col)
    c2i = fastpyxl.utils.cell.column_index_from_string(end_col)
    rlo, rhi = (start_row, end_row) if start_row <= end_row else (end_row, start_row)
    clo, chi = (c1i, c2i) if c1i <= c2i else (c2i, c1i)
    n_cells = (rhi - rlo + 1) * (chi - clo + 1)
    if n_cells > max_cells:
        label = format_range_key(sheet, f"{start_col}{start_row}", f"{end_col}{end_row}")
        raise ValueError(f"Range {label} has {n_cells} cells, exceeding max_cells={max_cells}")

    out: list[tuple[str, str]] = []
    for rr in range(rlo, rhi + 1):
        for cc in range(clo, chi + 1):
            out.append((sheet, f"{fastpyxl.utils.cell.get_column_letter(cc)}{rr}"))
    return out


def expand_range_ref(
    *,
    start: CellRef,
    end: CellRef,
    default_sheet: str,
    max_cells: int,
    sheet_bounds: SheetBounds | None = None,
) -> list[tuple[str, str]]:
    """Expand a parsed range reference, using workbook bounds for whole-column/row forms.

    Rectangular ranges follow `expand_range` and raise `ValueError` when they
    exceed `max_cells`. Whole-column/row shorthands expand to the used-range
    extent regardless of `max_cells`.
    """
    sheet = start.sheet if start.sheet is not None else default_sheet
    bounds = sheet_bounds or {}

    if start.range_kind == "whole_column":
        return expand_whole_column_span_deps(sheet, start.column, end.column, bounds)
    if start.range_kind == "whole_row":
        return expand_whole_row_span_deps(sheet, start.row, end.row, bounds)

    return expand_range(
        sheet=sheet,
        start_col=start.column,
        start_row=start.row,
        end_col=end.column,
        end_row=end.row,
        max_cells=max_cells,
    )


def expand_lookup_table_lines(
    rng: ExcelRange,
    *,
    fn: str,
    indices: int | Iterable[int],
    max_cells: int,
    enforce_max_cells: bool = True,
) -> list[tuple[str, str]]:
    """Expand only the key line and selected result lines of an `HLOOKUP`/`VLOOKUP` table.

    Narrows the table geometry before materializing any cell coordinates so
    skipped columns/rows are never allocated or counted against `max_cells`.
    Indices are 1-based relative to the table's top-left corner; out-of-range
    indices keep only the key line (Excel returns `#REF!`).

    Args:
        rng: Normalized `ExcelRange` for the lookup table.
        fn: `"HLOOKUP"` or `"VLOOKUP"`.
        indices: One positive 1-based line index or an iterable of them.
        max_cells: Inclusive expansion budget for materialized cells.
        enforce_max_cells: When `False` (used for whole-column/row shorthands),
            skip the `max_cells` check to match `expand_range_ref`.

    Returns:
        `(sheet, a1)` pairs in row-major order for the kept lines only.

    Raises:
        ValueError: If `enforce_max_cells` is true and the narrowed cell count
            exceeds `max_cells`.
    """
    rlo, rhi = (
        (rng.start_row, rng.end_row)
        if rng.start_row <= rng.end_row
        else (rng.end_row, rng.start_row)
    )
    clo, chi = (
        (rng.start_col, rng.end_col)
        if rng.start_col <= rng.end_col
        else (rng.end_col, rng.start_col)
    )
    index_iter = (indices,) if isinstance(indices, int) else indices
    horizontal = fn == "HLOOKUP"
    sheet = rng.sheet

    if horizontal:
        candidate_rows = {rlo}
        for idx in index_iter:
            if idx >= 1:
                candidate_rows.add(rlo + idx - 1)
        kept_rows = sorted(r for r in candidate_rows if rlo <= r <= rhi)
        n_cols = chi - clo + 1
        n_cells = len(kept_rows) * n_cols
        if enforce_max_cells and n_cells > max_cells:
            label = format_range_key(
                sheet,
                f"{fastpyxl.utils.cell.get_column_letter(clo)}{rlo}",
                f"{fastpyxl.utils.cell.get_column_letter(chi)}{rhi}",
            )
            raise ValueError(
                f"Range {label} has {n_cells} narrowed lookup cells, exceeding max_cells={max_cells}"
            )
        col_letters = [fastpyxl.utils.cell.get_column_letter(cc) for cc in range(clo, chi + 1)]
        return [(sheet, f"{col_letter}{rr}") for rr in kept_rows for col_letter in col_letters]

    candidate_cols = {clo}
    for idx in index_iter:
        if idx >= 1:
            candidate_cols.add(clo + idx - 1)
    kept_cols = sorted(c for c in candidate_cols if clo <= c <= chi)
    n_rows = rhi - rlo + 1
    n_cells = n_rows * len(kept_cols)
    if enforce_max_cells and n_cells > max_cells:
        label = format_range_key(
            sheet,
            f"{fastpyxl.utils.cell.get_column_letter(clo)}{rlo}",
            f"{fastpyxl.utils.cell.get_column_letter(chi)}{rhi}",
        )
        raise ValueError(
            f"Range {label} has {n_cells} narrowed lookup cells, exceeding max_cells={max_cells}"
        )
    kept_col_letters = [fastpyxl.utils.cell.get_column_letter(cc) for cc in kept_cols]
    return [
        (sheet, f"{col_letter}{rr}")
        for rr in range(rlo, rhi + 1)
        for col_letter in kept_col_letters
    ]


def expand_lookup_table_range_ref(
    *,
    start: CellRef,
    end: CellRef,
    default_sheet: str,
    fn: str,
    indices: int | Iterable[int],
    max_cells: int,
    sheet_bounds: SheetBounds | None = None,
) -> list[tuple[str, str]]:
    """Expand only the key and selected result lines of a parsed range reference.

    Handles rectangular ranges, whole-column spans, and whole-row spans without
    materializing skipped columns or rows.
    """
    sheet = start.sheet if start.sheet is not None else default_sheet
    bounds = sheet_bounds or {}

    if start.range_kind == "whole_column":
        rng = resolve_whole_column_span(sheet, start.column, end.column, bounds)
        return expand_lookup_table_lines(
            rng, fn=fn, indices=indices, max_cells=max_cells, enforce_max_cells=False
        )
    if start.range_kind == "whole_row":
        rng = resolve_whole_row_span(sheet, start.row, end.row, bounds)
        return expand_lookup_table_lines(
            rng, fn=fn, indices=indices, max_cells=max_cells, enforce_max_cells=False
        )

    c1 = fastpyxl.utils.cell.column_index_from_string(start.column)
    c2 = fastpyxl.utils.cell.column_index_from_string(end.column)
    rng = ExcelRange(
        sheet=sheet,
        start_row=min(start.row, end.row),
        start_col=min(c1, c2),
        end_row=max(start.row, end.row),
        end_col=max(c1, c2),
    )
    return expand_lookup_table_lines(
        rng, fn=fn, indices=indices, max_cells=max_cells, enforce_max_cells=True
    )


def mask_spans(s: str, spans: list[tuple[int, int]]) -> str:
    """Replace characters in the specified spans with spaces.

    Useful to prevent endpoint tokens from being re-parsed as separate refs.
    """
    if not spans:
        return s
    buf = list(s)
    for a, b in spans:
        for i in range(a, b):
            buf[i] = " "
    return "".join(buf)


def mask_string_literals(formula: str) -> str:
    """Mask Excel string literals with spaces of the same width.

    Offsets stay aligned with `formula` so later range, cell, and defined-name
    scans can ignore quoted text without shifting spans.
    """
    return mask_spans(formula, string_literal_spans(formula))


def _has_unquoted_open_paren(text: str) -> bool:
    """Return True when `text` contains `(` outside single- or double-quoted spans."""
    quote: str | None = None
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if quote is not None:
            if ch == quote:
                if i + 1 < n and text[i + 1] == quote:
                    i += 2
                    continue
                quote = None
        elif ch in ("'", '"'):
            quote = ch
        elif ch == "(":
            return True
        i += 1
    return False


def ref_only_function_spans(formula: str) -> list[tuple[int, int]]:
    """Return spans of address/shape-only `ROW`/`COLUMN`/`ROWS`/`COLUMNS` calls.

    Only calls whose arguments contain no nested function calls are included.
    Those arguments are used solely for address/shape (`is_ref_only_arg`), so
    they must not create value dependency edges. Nested calls such as
    `ROW(INDEX(...))` are left unmasked so refs inside the nested expression
    remain visible for dependency extraction.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    spans: list[tuple[int, int]] = []
    for _fn, inner, span in _find_function_calls_with_spans(formula, ref_only_function_names()):
        # Nested calls may evaluate values (e.g. INDEX row selector); keep them.
        if _has_unquoted_open_paren(inner):
            continue
        spans.append(span)
    return spans


def mask_ref_only_function_calls(formula: str) -> str:
    """Mask address-only `ROW`/`COLUMN`/`ROWS`/`COLUMNS` calls in `formula`."""
    return mask_spans(formula, ref_only_function_spans(formula))


class FormulaNormalizer:
    """Cached regex formula normalizer (transitional, non-authoritative).

    AST `render_formula` (`A1_ABSOLUTE`) is the `normalized_formula` dialect.
    Use this class for unparseable-cell fallback and for string-based ref
    scans. Do not treat its output as a peer of `Node.normalized_formula`.

    Compared to calling `normalize_excel_formula` repeatedly:

    - Named-range substitution is done in a **single regex pass** over the
      formula string (one compiled alternation pattern for all names), rather
      than one `re.sub` call per name.  This reduces per-call cost from
      O(names) to O(formula_length). The compiled `name_state` is also reused
      by `parse_preserving_axes` during graph extraction.
    - Results are **cached** by `(formula, current_sheet)` for the lifetime
      of the normalizer, so repeated calls (common during graph traversal) are
      O(1) dictionary lookups.

    Usage::

        normalizer = FormulaNormalizer(named_ranges, named_range_ranges)
        norm = normalizer.normalize(formula, current_sheet)
    """

    def __init__(
        self,
        named_ranges: dict[str, tuple[str, str]] | None = None,
        named_range_ranges: dict[str, tuple[str, str, str]] | None = None,
    ) -> None:
        self._name_state = build_named_range_replacement_state(
            named_ranges,
            named_range_ranges,
        )
        self._replacements = self._name_state.replacements
        self._names_re = self._name_state.names_re

        # Per-instance cache: (formula, current_sheet) -> normalized string
        self._cache: dict[tuple[str, str], str] = {}

    @property
    def name_state(self) -> NamedRangeReplacementState:
        """Compiled defined-name substitutions for this normalizer."""
        return self._name_state

    def normalize(self, formula: str, current_sheet: str) -> str:
        """Return the normalized form of *formula*, using the cache when available."""
        if not formula or not formula.startswith("="):
            return formula

        key = (formula, current_sheet)
        cached = self._cache.get(key)
        if cached is not None:
            return cached

        result = self._compute(formula, current_sheet)
        self._cache[key] = result
        return result

    def _compute(self, formula: str, current_sheet: str) -> str:
        """Run the full normalization pipeline (no caching)."""
        return normalize_excel_formula_with_name_state(
            formula,
            current_sheet,
            replacements=self._replacements,
            names_re=self._names_re,
        )


@functools.lru_cache(maxsize=4096)
def split_top_level_if(formula: str) -> tuple[str, str, str] | None:
    """If formula is a top-level IF(...), return (cond, then_expr, else_expr) strings."""
    args = split_top_level_function(formula, "IF")
    if args is None or len(args) != 3:
        return None
    cond, then_expr, else_expr = args
    if not cond or not then_expr:
        return None
    # Excel allows empty else, treat as "" expression (no deps).
    return cond, then_expr, else_expr


def split_top_level_function(formula: str, fn: str) -> list[str] | None:
    """If formula is a top-level FN(...), return the top-level argument strings.

    This is a lightweight splitter that is aware of nested parentheses and quoted
    string literals (") so commas inside those don't split arguments.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    s = formula[1:].lstrip()
    fn_u = fn.upper()
    prefixes = excel_function_call_prefixes(fn_u)
    if not any(s[: len(p)].upper() == p for p in prefixes):
        return None

    # Parse the argument list at the top level of FN(...).
    i = s.find("(")
    if i < 0:
        return None
    inner = s[i + 1 :]

    args: list[str] = []
    buf: list[str] = []
    depth = 0
    in_str = False
    j = 0
    while j < len(inner):
        ch = inner[j]
        if ch == '"':
            in_str = not in_str
            buf.append(ch)
            j += 1
            continue
        if in_str:
            buf.append(ch)
            j += 1
            continue
        if ch == "(":
            depth += 1
            buf.append(ch)
            j += 1
            continue
        if ch == ")":
            if depth == 0:
                args.append("".join(buf).strip())
                buf = []
                j += 1
                break
            depth -= 1
            buf.append(ch)
            j += 1
            continue
        if ch == "," and depth == 0:
            args.append("".join(buf).strip())
            buf = []
            j += 1
            continue
        buf.append(ch)
        j += 1

    # Check for trailing content - if present, this is not a top-level function
    remaining = inner[j:].strip()
    if remaining:
        return None

    if in_str or depth != 0:
        return None
    return args


@functools.lru_cache(maxsize=4096)
def split_top_level_ifs(formula: str) -> list[str] | None:
    """If formula is a top-level IFS(...), return argument strings."""
    return split_top_level_function(formula, "IFS")


@functools.lru_cache(maxsize=4096)
def split_top_level_choose(formula: str) -> list[str] | None:
    """If formula is a top-level CHOOSE(...), return argument strings."""
    return split_top_level_function(formula, "CHOOSE")


@functools.lru_cache(maxsize=4096)
def split_top_level_switch(formula: str) -> list[str] | None:
    """If formula is a top-level SWITCH(...), return argument strings."""
    return split_top_level_function(formula, "SWITCH")


_CELL_TOKEN_RE = re.compile(
    rf"^(?:{_QUOTED_SHEET_QS}|(?P<us>[A-Za-z][A-Za-z0-9_]*))!\$?(?P<col>[A-Z]{{1,3}})\$?(?P<row>\d+)$"
)
_LOCAL_CELL_TOKEN_RE = re.compile(r"^\$?(?P<col>[A-Z]{1,3})\$?(?P<row>\d+)$")
_NUMBER_TOKEN_RE = re.compile(r"^-?\d+(?:\.\d+)?$")
_INT_TOKEN_RE = re.compile(r"^[+-]?\d+$")
_RANGE_TOKEN_QUOTED_RE = re.compile(
    "^"
    + _QUOTED_SHEET_PREFIX
    + r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)$"
)
_RANGE_TOKEN_UNQUOTED_RE = re.compile(
    r"^(?P<sheet>[A-Za-z][A-Za-z0-9_]*)!\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)$"
)
_RANGE_TOKEN_LOCAL_RE = re.compile(
    r"^\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)\s*:\s*\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)$"
)


def _to_node_key(sheet: str, col: str, row: int) -> NodeKey:
    return format_cell_key(sheet, col, row)


def _parse_int_literal(s: str) -> int | None:
    s = s.strip()
    if not _INT_TOKEN_RE.match(s):
        return None
    try:
        return int(s)
    except ValueError:
        return None


_WARNED_CACHED_DYNAMIC = False


def _warn_cached_dynamic_once() -> None:
    global _WARNED_CACHED_DYNAMIC
    if _WARNED_CACHED_DYNAMIC:
        return
    _WARNED_CACHED_DYNAMIC = True
    warnings.warn(
        "Resolved OFFSET/INDIRECT references from cached workbook values; these "
        "dependencies are fixed at graph-build time. Changing an input that shifts a "
        "resolution target outside the graph makes the graph uncomputable. Pass "
        "`dynamic_refs` to resolve over an input domain instead.",
        UserWarning,
        stacklevel=2,
    )


def _parse_string_literal(s: str) -> str | None:
    s = s.strip()
    if len(s) < 2 or s[0] != '"' or s[-1] != '"':
        return None
    # Excel escapes quotes as doubled quotes within string literals.
    return s[1:-1].replace('""', '"')


def _eval_row_expr(
    expr: str,
    *,
    current_sheet: str,
    current_cell_a1: str | None,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None,
) -> int | None:
    s = expr.strip()
    if not s:
        return None
    # Reject unsupported operators
    if "*" in s or "/" in s or "^" in s:
        return None

    def eval_term(term: str) -> int | None:
        term = term.strip()
        if not term:
            return None
        lit = _parse_int_literal(term)
        if lit is not None:
            return lit
        m = re.match(r"^ROW\s*\((?P<inner>.*)\)$", term, flags=re.IGNORECASE)
        if m:
            inner = m.group("inner").strip()
            if inner == "":
                if current_cell_a1 is None:
                    return None
                _col, row = fastpyxl.utils.cell.coordinate_from_string(current_cell_a1)
                return int(row)
            parsed = _parse_ref_or_range_token(
                inner,
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
            )
            if parsed is None:
                return None
            start_ref, end_ref = parsed
            if start_ref.sheet is None:
                start_ref = CellRef(sheet=current_sheet, column=start_ref.column, row=start_ref.row)
            if end_ref.sheet is None:
                end_ref = CellRef(sheet=current_sheet, column=end_ref.column, row=end_ref.row)
            if (
                (start_ref.sheet != end_ref.sheet)
                or (start_ref.column != end_ref.column)
                or (start_ref.row != end_ref.row)
            ):
                return None
            return start_ref.row
        return None

    parts = re.split(r"([+-])", s)
    if not parts:
        return None
    acc = eval_term(parts[0])
    if acc is None:
        return None
    idx = 1
    while idx < len(parts):
        op = parts[idx]
        term = parts[idx + 1] if idx + 1 < len(parts) else ""
        val = eval_term(term)
        if val is None:
            return None
        if op == "+":
            acc += val
        elif op == "-":
            acc -= val
        else:
            return None
        idx += 2
    return acc


def _resolve_numeric_token(
    token: str,
    *,
    current_sheet: str,
    current_cell_a1: str | None,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None,
    value_resolver: Callable[[str, str], object] | None,
) -> int | None:
    lit = _parse_int_literal(token)
    if lit is not None:
        return lit

    row_expr = _eval_row_expr(
        token,
        current_sheet=current_sheet,
        current_cell_a1=current_cell_a1,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
    )
    if row_expr is not None:
        return row_expr

    parsed = _parse_ref_or_range_token(
        token,
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
    )
    if parsed is None:
        return None
    start_ref, end_ref = parsed
    if (
        (start_ref.sheet != end_ref.sheet)
        or (start_ref.column != end_ref.column)
        or (start_ref.row != end_ref.row)
    ):
        return None
    sheet = start_ref.sheet if start_ref.sheet is not None else current_sheet
    if value_resolver is None:
        return None
    raw = value_resolver(sheet, f"{start_ref.column}{start_ref.row}")
    if isinstance(raw, bool):
        return None
    if isinstance(raw, int):
        _warn_cached_dynamic_once()
        return raw
    if isinstance(raw, float) and raw.is_integer():
        _warn_cached_dynamic_once()
        return int(raw)
    return None


def _parse_index_call(
    token: str,
    *,
    current_sheet: str,
    current_cell_a1: str | None,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None,
) -> CellRef | None:
    s = token.strip()
    if not s.upper().startswith("INDEX("):
        return None
    if not s.endswith(")"):
        return None
    inner = s[s.find("(") + 1 : -1]
    args = _split_function_args(inner)
    if args is None or len(args) < 2:
        return None
    base_arg = args[0]
    row_arg = args[1]
    col_arg = args[2] if len(args) >= 3 else "1"

    base = _parse_ref_or_range_token(
        base_arg,
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
    )
    if base is None:
        return None
    base_start, base_end = base
    sheet = base_start.sheet or current_sheet

    row_num = _resolve_numeric_token(
        row_arg,
        current_sheet=current_sheet,
        current_cell_a1=current_cell_a1,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        value_resolver=None,
    )
    if row_num is None:
        return None
    col_num = _parse_int_literal(col_arg)
    if col_num is None:
        return None

    start_col = fastpyxl.utils.cell.column_index_from_string(base_start.column)
    end_col = fastpyxl.utils.cell.column_index_from_string(base_end.column)
    start_row = base_start.row
    end_row = base_end.row
    min_col = min(start_col, end_col)
    max_col = max(start_col, end_col)
    min_row = min(start_row, end_row)
    max_row = max(start_row, end_row)

    if row_num < 1 or col_num < 1:
        return None
    target_row = min_row + row_num - 1
    target_col = min_col + col_num - 1
    if target_row < min_row:
        target_row = min_row
    elif target_row > max_row:
        target_row = max_row
    if target_col < min_col:
        target_col = min_col
    elif target_col > max_col:
        target_col = max_col

    return CellRef(
        sheet=sheet,
        column=fastpyxl.utils.cell.get_column_letter(target_col),
        row=target_row,
    )


def _parse_ref_or_range_token(
    token: str,
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None = None,
) -> tuple[CellRef, CellRef] | None:
    tok = token.strip()
    if not tok:
        return None

    # Named range (single-cell)
    if tok in named_ranges:
        sheet, addr = named_ranges[tok]
        m = re.match(r"^(?P<col>[A-Z]{1,3})(?P<row>\d+)$", addr)
        if not m:
            return None
        ref = CellRef(sheet=sheet, column=m.group("col"), row=int(m.group("row")))
        return ref, ref

    # Named range (range)
    if named_range_ranges is not None and tok in named_range_ranges:
        sheet, start_a1, end_a1 = named_range_ranges[tok]
        m1 = re.match(r"^(?P<col>[A-Z]{1,3})(?P<row>\d+)$", start_a1)
        m2 = re.match(r"^(?P<col>[A-Z]{1,3})(?P<row>\d+)$", end_a1)
        if not m1 or not m2:
            return None
        return (
            CellRef(sheet=sheet, column=m1.group("col"), row=int(m1.group("row"))),
            CellRef(sheet=sheet, column=m2.group("col"), row=int(m2.group("row"))),
        )

    # Quoted sheet range
    m = _RANGE_TOKEN_QUOTED_RE.match(tok)
    if m:
        sheet = _sheet_from_quoted_group(m)
        return (
            CellRef(sheet=sheet, column=m.group("c1"), row=int(m.group("r1"))),
            CellRef(sheet=sheet, column=m.group("c2"), row=int(m.group("r2"))),
        )

    # Unquoted sheet range
    m = _RANGE_TOKEN_UNQUOTED_RE.match(tok)
    if m:
        sheet = m.group("sheet")
        return (
            CellRef(sheet=sheet, column=m.group("c1"), row=int(m.group("r1"))),
            CellRef(sheet=sheet, column=m.group("c2"), row=int(m.group("r2"))),
        )

    # Local range
    m = _RANGE_TOKEN_LOCAL_RE.match(tok)
    if m:
        return (
            CellRef(sheet=None, column=m.group("c1"), row=int(m.group("r1"))),
            CellRef(sheet=None, column=m.group("c2"), row=int(m.group("r2"))),
        )

    # Sheet-qualified cell
    m = _CELL_TOKEN_RE.match(tok)
    if m:
        sheet = _sheet_from_cell_match(m)
        ref = CellRef(sheet=sheet, column=m.group("col"), row=int(m.group("row")))
        return ref, ref

    # Local cell
    m = _LOCAL_CELL_TOKEN_RE.match(tok)
    if m:
        col = m.group("col")
        if col in _FUNC_LIKE:
            return None
        ref = CellRef(sheet=None, column=col, row=int(m.group("row")))
        return ref, ref

    return None


def _split_function_args(inner: str) -> list[str] | None:
    return _split_top_level_args(inner)


_LOOKUP_LINE_FN_NAMES = frozenset({"HLOOKUP", "VLOOKUP"})
_CRITERIA_RESIZE_FN_NAMES = frozenset({"SUMIF", "AVERAGEIF"})
_POSITIVE_NUMBER_LITERAL_RE = re.compile(r"^\+?(?:\d+(?:\.\d*)?|\.\d+)$")


def _top_level_arg_spans(s: str, start: int, end: int) -> list[tuple[int, int]] | None:
    """Return whitespace-stripped spans of top-level comma-separated args in `s[start:end]`."""
    spans: list[tuple[int, int]] = []
    depth = 0
    in_str = False
    in_single_quote = False
    arg_start = start
    for i in range(start, end + 1):
        ch = s[i] if i < end else ","
        if ch == '"' and not in_single_quote:
            in_str = not in_str
        elif in_str:
            continue
        elif ch == "'":
            in_single_quote = not in_single_quote
        elif in_single_quote:
            continue
        elif ch in "({":
            depth += 1
        elif ch in ")}":
            depth -= 1
        elif ch == "," and depth == 0:
            a, b = arg_start, i
            while a < b and s[a].isspace():
                a += 1
            while b > a and s[b - 1].isspace():
                b -= 1
            spans.append((a, b))
            arg_start = i + 1
    if in_str or in_single_quote or depth != 0:
        return None
    return spans


def _strip_wrapping_paren_span(s: str, span: tuple[int, int]) -> tuple[int, int]:
    """Peel balanced outer parentheses and surrounding whitespace from `span`."""
    a, b = span
    while a < b:
        while a < b and s[a].isspace():
            a += 1
        while b > a and s[b - 1].isspace():
            b -= 1
        if b - a < 2 or s[a] != "(" or s[b - 1] != ")":
            break
        depth = 0
        in_str = False
        in_sq = False
        wraps = True
        for i in range(a, b):
            ch = s[i]
            if ch == '"' and not in_sq:
                in_str = not in_str
            elif in_str:
                continue
            elif ch == "'":
                in_sq = not in_sq
            elif in_sq:
                continue
            elif ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0 and i < b - 1:
                    wraps = False
                    break
        if not wraps or depth != 0:
            break
        a += 1
        b -= 1
    return a, b


def lookup_table_line_cells(
    cells: list[tuple[str, str]],
    fn: str,
    index: int | Iterable[int],
    *,
    origin_col: int,
    origin_row: int,
) -> list[tuple[str, str]]:
    """Keep the `(sheet, a1)` table cells a narrowed lookup can read.

    `HLOOKUP` reads the key row and row(s) `index`; `VLOOKUP` the key column
    and column(s) `index`. Lines are counted from the table origin
    (`origin_col`, `origin_row`, both 1-based). An index past the table keeps
    the key line only, since Excel then returns `#REF!`.

    Prefer `expand_lookup_table_range_ref` / `expand_lookup_table_lines` on hot
    paths so skipped columns or rows are never materialized.
    """
    horizontal = fn == "HLOOKUP"
    origin = origin_row if horizontal else origin_col
    index_iter = (index,) if isinstance(index, int) else index
    lines = {origin} | {origin + idx - 1 for idx in index_iter if idx >= 1}
    kept: list[tuple[str, str]] = []
    for sheet, a1 in cells:
        col, row = fastpyxl.utils.cell.coordinate_from_string(a1)
        line = row if horizontal else fastpyxl.utils.cell.column_index_from_string(col)
        if line in lines:
            kept.append((sheet, a1))
    return kept


def lookup_table_arg_spans(formula: str) -> dict[tuple[int, int], tuple[str, int]]:
    """Map literal-index `HLOOKUP`/`VLOOKUP` table-argument spans to `(function, index)`.

    This helper matches bare positive numeric literals only (truncating
    fractional indices). For non-literal expressions, affine chains, finite
    branches, `dynamic_refs`, and cached evaluation, use
    `excel_grapher.grapher.lookup_index.LookupIndexResolver.resolve_table_arg_spans`.

    Args:
        formula: Formula text with a leading `=`.

    Returns:
        `{(start, end): (function_name, index)}` for each qualifying table arg.
    """
    if "LOOKUP(" not in formula.upper():
        return {}
    out: dict[tuple[int, int], tuple[str, int]] = {}
    for fn, inner, (_call_start, call_end) in _find_function_calls_with_spans(
        formula, _LOOKUP_LINE_FN_NAMES, include_nested=True
    ):
        inner_end = call_end - 1
        inner_start = inner_end - len(inner)
        arg_spans = _top_level_arg_spans(formula, inner_start, inner_end)
        if arg_spans is None or len(arg_spans) not in (3, 4):
            continue
        index_text = formula[arg_spans[2][0] : arg_spans[2][1]]
        if not _POSITIVE_NUMBER_LITERAL_RE.match(index_text):
            continue
        index = int(float(index_text))
        if index < 1:
            continue
        out[_strip_wrapping_paren_span(formula, arg_spans[1])] = (fn, index)
    return out


def _parse_static_criteria_ref_geometry(
    token: str,
    *,
    current_sheet: str,
    is_criteria: bool,
    sheet_bounds: SheetBounds | None,
    ensure_sheet_bounds: Callable[[str], None] | None,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None,
) -> tuple[ExcelRange, bool] | None:
    """Parse one static worksheet ref token into `(ExcelRange, is_whole_axis)`."""
    tok = token.strip()
    if not tok:
        return None

    # Both-endpoint sheet-qualified ranges (`Sheet!A1:Sheet!A4` or quoted).
    for pattern, quoted in (
        (_RANGE_QUOTED_BOTH_ENDPOINTS_RE, True),
        (_RANGE_UNQUOTED_BOTH_ENDPOINTS_RE, False),
    ):
        m = pattern.fullmatch(tok)
        if m:
            sheet = _sheet_from_quoted_group(m) if quoted else m.group("sheet")
            c1 = fastpyxl.utils.cell.column_index_from_string(m.group("c1"))
            c2 = fastpyxl.utils.cell.column_index_from_string(m.group("c2"))
            r1, r2 = int(m.group("r1")), int(m.group("r2"))
            return (
                ExcelRange(sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)),
                False,
            )

    parsed = _parse_ref_or_range_token(
        tok,
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
    )
    if parsed is not None:
        start_ref, end_ref = parsed
        start_sheet = start_ref.sheet if start_ref.sheet is not None else current_sheet
        end_sheet = end_ref.sheet if end_ref.sheet is not None else start_sheet
        if start_sheet != end_sheet:
            return None
        c1 = fastpyxl.utils.cell.column_index_from_string(start_ref.column)
        c2 = fastpyxl.utils.cell.column_index_from_string(end_ref.column)
        r1, r2 = start_ref.row, end_ref.row
        return (
            ExcelRange(start_sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)),
            False,
        )

    # Whole-column shorthand (`A:A`, `Sheet!A:B`, `'My Sheet'!$A:$B`).
    for pattern, kind in (
        (_RANGE_WHOLE_COL_QUOTED_RE, "quoted"),
        (_RANGE_WHOLE_COL_UNQUOTED_RE, "unquoted"),
        (_RANGE_WHOLE_COL_LOCAL_RE, "local"),
    ):
        m = pattern.fullmatch(tok)
        if m:
            if kind == "quoted":
                sheet = _sheet_from_quoted_group(m)
            elif kind == "unquoted":
                sheet = m.group("sheet")
            else:
                sheet = current_sheet
            c1_s, c2_s = m.group("c1").upper(), m.group("c2").upper()
            if is_criteria:
                if ensure_sheet_bounds is not None:
                    ensure_sheet_bounds(sheet)
                if sheet_bounds is None or sheet not in sheet_bounds:
                    return None
                return resolve_whole_column_span(sheet, c1_s, c2_s, sheet_bounds), True
            if sheet_bounds is not None and sheet in sheet_bounds:
                return resolve_whole_column_span(sheet, c1_s, c2_s, sheet_bounds), True
            c1 = fastpyxl.utils.cell.column_index_from_string(c1_s)
            c2 = fastpyxl.utils.cell.column_index_from_string(c2_s)
            return ExcelRange(sheet, 1, min(c1, c2), EXCEL_MAX_ROW, max(c1, c2)), True

    # Whole-row shorthand (`1:1`, `Sheet!2:4`, `'My Sheet'!$2:$4`).
    for pattern, kind in (
        (_RANGE_WHOLE_ROW_QUOTED_RE, "quoted"),
        (_RANGE_WHOLE_ROW_UNQUOTED_RE, "unquoted"),
        (_RANGE_WHOLE_ROW_LOCAL_RE, "local"),
    ):
        m = pattern.fullmatch(tok)
        if m:
            if kind == "quoted":
                sheet = _sheet_from_quoted_group(m)
            elif kind == "unquoted":
                sheet = m.group("sheet")
            else:
                sheet = current_sheet
            r1, r2 = int(m.group("r1")), int(m.group("r2"))
            if is_criteria:
                if ensure_sheet_bounds is not None:
                    ensure_sheet_bounds(sheet)
                if sheet_bounds is None or sheet not in sheet_bounds:
                    return None
                return resolve_whole_row_span(sheet, r1, r2, sheet_bounds), True
            if sheet_bounds is not None and sheet in sheet_bounds:
                return resolve_whole_row_span(sheet, r1, r2, sheet_bounds), True
            return ExcelRange(sheet, min(r1, r2), 1, max(r1, r2), EXCEL_MAX_COL), True

    return None


def criteria_resized_ranges(
    formula: str,
    *,
    current_sheet: str,
    sheet_bounds: SheetBounds | None = None,
    ensure_sheet_bounds: Callable[[str], None] | None = None,
    named_ranges: dict[str, tuple[str, str]] | None = None,
    named_range_ranges: dict[str, tuple[str, str, str]] | None = None,
) -> list[tuple[tuple[int, int], ExcelRange]]:
    """Return `(span, effective_range)` overrides for resized `SUMIF`/`AVERAGEIF` args.

    Only 3-argument `SUMIF` / `AVERAGEIF` calls whose 1st and 3rd arguments are
    static worksheet references are inspected. Calls whose effective target
    matches the syntactic 3rd argument (and needs no boundary clipping) emit no
    overrides so existing extraction and provenance stay unchanged.
    """
    nr = named_ranges or {}
    out: list[tuple[tuple[int, int], ExcelRange]] = []
    for _fn, inner, (_call_start, call_end) in _find_function_calls_with_spans(
        formula, _CRITERIA_RESIZE_FN_NAMES, include_nested=True
    ):
        inner_end = call_end - 1
        inner_start = inner_end - len(inner)
        arg_spans = _top_level_arg_spans(formula, inner_start, inner_end)
        if arg_spans is None or len(arg_spans) != 3:
            continue
        arg0_span, _arg1_span, arg2_span = arg_spans
        crit_parsed = _parse_static_criteria_ref_geometry(
            formula[arg0_span[0] : arg0_span[1]],
            current_sheet=current_sheet,
            is_criteria=True,
            sheet_bounds=sheet_bounds,
            ensure_sheet_bounds=ensure_sheet_bounds,
            named_ranges=nr,
            named_range_ranges=named_range_ranges,
        )
        if crit_parsed is None:
            continue
        target_parsed = _parse_static_criteria_ref_geometry(
            formula[arg2_span[0] : arg2_span[1]],
            current_sheet=current_sheet,
            is_criteria=False,
            sheet_bounds=sheet_bounds,
            ensure_sheet_bounds=ensure_sheet_bounds,
            named_ranges=nr,
            named_range_ranges=named_range_ranges,
        )
        if target_parsed is None:
            continue
        crit_geom, _crit_whole = crit_parsed
        target_geom, target_whole = target_parsed
        try:
            eff_crit, eff_target = resize_criteria_target_range(crit_geom, target_geom)
        except ValueError:
            continue
        if eff_crit != crit_geom:
            out.append((arg0_span, eff_crit))
        if eff_target != target_geom or target_whole:
            out.append((arg2_span, eff_target))
    return out


@functools.lru_cache(maxsize=4096)
def _find_function_calls_with_spans(
    formula: str,
    fn_names: frozenset[str],
    include_nested: bool = False,
) -> list[tuple[str, str, tuple[int, int]]]:
    s = formula
    out: list[tuple[str, str, tuple[int, int]]] = []
    i = 0
    in_str = False
    in_sq = False
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == '"' and not in_sq:
            in_str = not in_str
            i += 1
            continue
        if in_str:
            i += 1
            continue
        if ch == "'":
            in_sq = not in_sq
            i += 1
            continue
        if in_sq:
            i += 1
            continue
        if ch.isalpha() or ch == "_":
            start = i
            j = i + 1
            while j < n and (s[j].isalnum() or s[j] in "_."):
                j += 1
            token = s[start:j]
            token_u = token.upper()
            fn = None
            if token_u in fn_names:
                fn = token_u
            else:
                for name in fn_names:
                    if token_u.endswith(f".{name}"):
                        fn = name
                        break
            if fn is not None:
                k = j
                while k < n and s[k].isspace():
                    k += 1
                if k < n and s[k] == "(":
                    depth = 0
                    in_call_str = False
                    in_call_sq = False
                    m = k
                    while m < n:
                        ch2 = s[m]
                        if ch2 == '"' and not in_call_sq:
                            in_call_str = not in_call_str
                            m += 1
                            continue
                        if in_call_str:
                            m += 1
                            continue
                        if ch2 == "'":
                            in_call_sq = not in_call_sq
                            m += 1
                            continue
                        if in_call_sq:
                            m += 1
                            continue
                        if ch2 == "(":
                            depth += 1
                        elif ch2 == ")":
                            depth -= 1
                            if depth == 0:
                                inner = s[k + 1 : m]
                                out.append((fn, inner, (start, m + 1)))
                                # Nested scan stays inside the call so INDEX(INDEX(...))
                                # is visible. The default skips the body (outermost only).
                                i = (k + 1) if include_nested else (m + 1)
                                break
                        m += 1
                    else:
                        i = j
                    continue
            i = j
            continue
        i += 1
    return out


def _parse_offset_call(
    args: list[str],
    *,
    current_sheet: str,
    current_cell_a1: str | None,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None,
    value_resolver: Callable[[str, str], object] | None,
) -> tuple[CellRef, CellRef]:
    if len(args) < 3 or len(args) > 5:
        raise ValueError("OFFSET expects 3 to 5 arguments")
    base_arg, rows_arg, cols_arg = args[0], args[1], args[2]
    height_arg = args[3] if len(args) >= 4 else None
    width_arg = args[4] if len(args) >= 5 else None

    base = _parse_ref_or_range_token(
        base_arg,
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
    )
    if base is None:
        index_ref = _parse_index_call(
            base_arg,
            current_sheet=current_sheet,
            current_cell_a1=current_cell_a1,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
        )
        if index_ref is None:
            raise ValueError("OFFSET base must be a cell or range reference")
        base_start = index_ref
        base_end = index_ref
    else:
        base_start, base_end = base
    sheet = base_start.sheet or current_sheet

    base_start_col = fastpyxl.utils.cell.column_index_from_string(base_start.column)
    base_end_col = fastpyxl.utils.cell.column_index_from_string(base_end.column)
    base_start_row = base_start.row
    base_end_row = base_end.row
    base_min_col = min(base_start_col, base_end_col)
    base_max_col = max(base_start_col, base_end_col)
    base_min_row = min(base_start_row, base_end_row)
    base_max_row = max(base_start_row, base_end_row)

    rows = _resolve_numeric_token(
        rows_arg,
        current_sheet=current_sheet,
        current_cell_a1=current_cell_a1,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        value_resolver=value_resolver,
    )
    cols = _resolve_numeric_token(
        cols_arg,
        current_sheet=current_sheet,
        current_cell_a1=current_cell_a1,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        value_resolver=value_resolver,
    )
    if rows is None or cols is None:
        raise ValueError("OFFSET rows/cols must be integer literals or cached numeric refs")

    base_height = base_max_row - base_min_row + 1
    base_width = base_max_col - base_min_col + 1

    height = (
        base_height
        if height_arg is None or height_arg == ""
        else _resolve_numeric_token(
            height_arg,
            current_sheet=current_sheet,
            current_cell_a1=current_cell_a1,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            value_resolver=value_resolver,
        )
    )
    width = (
        base_width
        if width_arg is None or width_arg == ""
        else _resolve_numeric_token(
            width_arg,
            current_sheet=current_sheet,
            current_cell_a1=current_cell_a1,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            value_resolver=value_resolver,
        )
    )
    if height is None or width is None:
        raise ValueError(
            "OFFSET height/width must be integer literals or cached numeric refs when provided"
        )
    if height <= 0 or width <= 0:
        raise ValueError("OFFSET height/width must be positive")

    target_start_row = base_min_row + rows
    target_start_col = base_min_col + cols
    if target_start_row <= 0 or target_start_col <= 0:
        raise ValueError("OFFSET target reference is out of bounds")

    target_end_row = target_start_row + height - 1
    target_end_col = target_start_col + width - 1
    if target_end_row <= 0 or target_end_col <= 0:
        raise ValueError("OFFSET target reference is out of bounds")

    start_ref = CellRef(
        sheet=sheet,
        column=fastpyxl.utils.cell.get_column_letter(target_start_col),
        row=target_start_row,
    )
    end_ref = CellRef(
        sheet=sheet,
        column=fastpyxl.utils.cell.get_column_letter(target_end_col),
        row=target_end_row,
    )
    return start_ref, end_ref


def _parse_indirect_call(
    args: list[str],
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]] | None,
) -> tuple[CellRef, CellRef]:
    if len(args) < 1 or len(args) > 2:
        raise ValueError("INDIRECT expects 1 or 2 arguments")
    text_arg = args[0]
    literal = _parse_string_literal(text_arg)
    if literal is None:
        raise ValueError("INDIRECT text must be a string literal")

    if len(args) == 2:
        a1_arg = args[1].strip()
        if a1_arg.upper() in {"TRUE", "1"}:
            pass
        elif a1_arg.upper() in {"FALSE", "0"}:
            raise ValueError("INDIRECT R1C1 style is not supported")
        else:
            raise ValueError("INDIRECT A1/R1C1 flag must be a literal TRUE/FALSE or 1/0")

    parsed = _parse_ref_or_range_token(
        literal,
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
    )
    if parsed is None:
        raise ValueError("INDIRECT text must resolve to a cell or range reference")
    start_ref, end_ref = parsed
    if start_ref.sheet is None:
        start_ref = CellRef(sheet=current_sheet, column=start_ref.column, row=start_ref.row)
    if end_ref.sheet is None:
        end_ref = CellRef(sheet=current_sheet, column=end_ref.column, row=end_ref.row)
    return start_ref, end_ref


def parse_dynamic_range_refs_with_spans(
    formula: str,
    *,
    current_sheet: str,
    current_cell_a1: str | None = None,
    named_ranges: dict[str, tuple[str, str]] | None = None,
    named_range_ranges: dict[str, tuple[str, str, str]] | None = None,
    normalizer: FormulaNormalizer | None = None,
    value_resolver: Callable[[str, str], object] | None = None,
) -> list[tuple[CellRef, CellRef, tuple[int, int], list[CellRef]]]:
    """Extract dynamic range references (OFFSET/INDIRECT).

    Returns:
        Tuples of (start, end, span, arg_refs).

    Raises:
        ValueError: Non-literal offsets or non-literal INDIRECT references.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    if named_ranges is None:
        named_ranges = {}
    if normalizer is None:
        normalizer = FormulaNormalizer(named_ranges, named_range_ranges)

    calls = _find_function_calls_with_spans(formula, frozenset({"OFFSET", "INDIRECT"}))
    out: list[tuple[CellRef, CellRef, tuple[int, int], list[CellRef]]] = []
    for fn, inner, span in calls:
        args = _split_function_args(inner)
        if args is None:
            raise ValueError(f"{fn} has unbalanced parentheses or strings")
        if fn == "OFFSET":
            arg_refs: list[CellRef] = []
            for arg in args[1:]:
                normalized = normalizer.normalize(
                    "=" + arg,
                    current_sheet,
                )
                value_expr = mask_ref_only_function_calls(normalized)
                for ref in parse_standalone_cell_refs(value_expr):
                    sheet = ref.sheet if ref.sheet is not None else current_sheet
                    arg_refs.append(
                        CellRef(
                            sheet=sheet,
                            column=ref.column,
                            row=ref.row,
                        )
                    )
            start_ref, end_ref = _parse_offset_call(
                args,
                current_sheet=current_sheet,
                current_cell_a1=current_cell_a1,
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
                value_resolver=value_resolver,
            )
        else:
            start_ref, end_ref = _parse_indirect_call(
                args,
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
            )
            arg_refs = []
        out.append((start_ref, end_ref, span, arg_refs))
    return out


def parse_guard_expr(
    expr: str,
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]] | None = None,
    allow_ranges: bool = False,
) -> GuardExpr | None:
    """Parse a minimal boolean expression suitable for IF(...) conditions.

    Args:
        expr: The condition text (no leading `=`).
        current_sheet: Sheet used to qualify unqualified references.
        named_ranges: Single-cell named ranges available to the formula.
        allow_ranges: Parse multi-cell range operands into `RangeRef` template
            nodes, for array-context conditions evaluated element-wise. Ranges
            are still rejected inside `AND`/`OR`, which collapse an array to a
            single boolean rather than evaluating it element-wise.

    Returns:
        The parsed guard, or `None` when the syntax is unsupported.
        Successful results are passed through `intern_guard`.
    """
    parsed = _parse_guard_expr(
        expr,
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        allow_ranges=allow_ranges,
    )
    return None if parsed is None else intern_guard(parsed)


def _parse_guard_expr(
    expr: str,
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]] | None = None,
    allow_ranges: bool = False,
) -> GuardExpr | None:
    if named_ranges is None:
        named_ranges = {}
    s = expr.strip()
    if not s:
        return None

    s = _strip_outer_parens(s)
    if not s:
        return None

    # Function-like: AND(...), OR(...), NOT(...)
    m = re.match(r"^(?P<fn>AND|OR|NOT)\s*\((?P<inner>.*)\)$", s, flags=re.IGNORECASE)
    if m:
        fn = m.group("fn").upper()
        inner = m.group("inner")
        parts = _split_top_level_args(inner)
        if parts is None:
            return None
        if fn == "NOT":
            if len(parts) != 1:
                return None
            operand = parse_guard_expr(
                parts[0],
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                allow_ranges=allow_ranges,
            )
            return None if operand is None else Not(operand)
        if fn in {"AND", "OR"}:
            if len(parts) < 1:
                return None
            ops: list[GuardExpr] = []
            for p in parts:
                # `allow_ranges=False`: AND/OR reduce an array operand to one
                # boolean, so their operands are not element-wise templates.
                ge = parse_guard_expr(p, current_sheet=current_sheet, named_ranges=named_ranges)
                if ge is None:
                    return None
                ops.append(ge)
            return And(tuple(ops)) if fn == "AND" else Or(tuple(ops))

    # Comparison: left op right
    for op in ("<>", "<=", ">=", "=", "<", ">"):
        if op in s:
            left_s, right_s = (p.strip() for p in s.split(op, 1))
            left = _parse_guard_operand(
                left_s,
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                allow_ranges=allow_ranges,
            )
            right = _parse_guard_operand(
                right_s,
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                allow_ranges=allow_ranges,
            )
            if left is None or right is None:
                return None
            return Compare(left=left, op=op, right=right)

    # Atom (truthy cell ref or literal)
    return _parse_guard_atom(
        s, current_sheet=current_sheet, named_ranges=named_ranges, allow_ranges=allow_ranges
    )


def _strip_outer_parens(s: str) -> str:
    """Strip parentheses that wrap all of `s` (`(A1)+(B1)` keeps its own)."""
    while s.startswith("(") and s.endswith(")") and _closing_paren_index(s) == len(s) - 1:
        s = s[1:-1].strip()
    return s


def _closing_paren_index(s: str) -> int | None:
    """Return the index of the `)` matching the `(` at `s[0]`, skipping quoted text."""
    depth = 0
    quote: str | None = None
    for i, ch in enumerate(s):
        if quote is not None:
            if ch == quote:
                quote = None
        elif ch in "\"'":
            quote = ch
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0:
                return i
    return None


def _split_additive_terms(s: str) -> list[tuple[str, str]] | None:
    """Split `s` on top-level binary `+`/`-` into `(sign, term)` pairs.

    A sign at the start of `s` or right after another operator is unary and
    stays part of its term. Returns `None` for unbalanced text or an empty term.
    """
    terms: list[tuple[str, str]] = []
    sign = "+"
    start = 0
    depth = 0
    quote: str | None = None
    unary = True
    for i, ch in enumerate(s):
        if quote is not None:
            if ch == quote:
                quote = None
            continue
        if ch in "\"'":
            quote = ch
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth < 0:
                return None
        elif ch in "+-" and depth == 0 and not unary:
            terms.append((sign, s[start:i].strip()))
            sign, start, unary = ch, i + 1, True
            continue
        if not ch.isspace():
            unary = False
    if quote is not None or depth != 0:
        return None
    terms.append((sign, s[start:].strip()))
    if any(not term for _, term in terms):
        return None
    return terms


def _parse_guard_operand(
    s: str,
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]],
    allow_ranges: bool = False,
) -> GuardExpr | None:
    """Parse a comparison operand: an atom, or `+`/`-`/unary-minus arithmetic over atoms."""
    terms = _split_additive_terms(s)
    if terms is None:
        return None
    if len(terms) > 1:
        out: GuardExpr | None = None
        for sign, term_s in terms:
            term = _parse_guard_operand(
                term_s,
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                allow_ranges=allow_ranges,
            )
            if term is None or not _is_numeric_operand(term):
                return None
            out = term if out is None else Arith(left=out, op=sign, right=term)
        return out

    stripped = _strip_outer_parens(s)
    if stripped != s:
        return _parse_guard_operand(
            stripped,
            current_sheet=current_sheet,
            named_ranges=named_ranges,
            allow_ranges=allow_ranges,
        )
    atom = _parse_guard_atom(
        s, current_sheet=current_sheet, named_ranges=named_ranges, allow_ranges=allow_ranges
    )
    if atom is not None or not s.startswith("-"):
        return atom
    operand = _parse_guard_operand(
        s[1:].strip(),
        current_sheet=current_sheet,
        named_ranges=named_ranges,
        allow_ranges=allow_ranges,
    )
    if operand is None or not _is_numeric_operand(operand):
        return None
    return Neg(operand=operand)


def _is_numeric_operand(expr: GuardExpr) -> bool:
    """Return whether `expr` may appear under `+`/`-` (text and booleans may not)."""
    if isinstance(expr, Literal):
        return isinstance(expr.value, (int, float)) and not isinstance(expr.value, bool)
    return True


def _split_top_level_args(s: str) -> list[str] | None:
    buf: list[str] = []
    args: list[str] = []
    depth = 0
    in_str = False
    in_sq = False
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == '"' and not in_sq:
            in_str = not in_str
            buf.append(ch)
            i += 1
            continue
        if in_str:
            buf.append(ch)
            i += 1
            continue
        if ch == "'":
            in_sq = not in_sq
            buf.append(ch)
            i += 1
            continue
        if in_sq:
            buf.append(ch)
            i += 1
            continue
        if ch == "(":
            depth += 1
            buf.append(ch)
            i += 1
            continue
        if ch == ")":
            if depth == 0:
                return None
            depth -= 1
            buf.append(ch)
            i += 1
            continue
        if ch == "," and depth == 0:
            args.append("".join(buf).strip())
            buf = []
            i += 1
            continue
        buf.append(ch)
        i += 1
    if in_str or in_sq or depth != 0:
        return None
    args.append("".join(buf).strip())
    return [a for a in args if a != ""]


def _parse_guard_atom(
    s: str,
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]],
    allow_ranges: bool = False,
) -> GuardExpr | None:
    if not s:
        return None

    # Multi-cell range (array-context conditions only)
    if allow_ranges:
        range_ref = _parse_guard_range_atom(s, current_sheet=current_sheet)
        if range_ref is not None:
            return range_ref

    # TRUE/FALSE
    if s.upper() == "TRUE":
        return Literal(True)
    if s.upper() == "FALSE":
        return Literal(False)

    # Number literal
    if _NUMBER_TOKEN_RE.match(s):
        if "." in s:
            try:
                return Literal(float(s))
            except ValueError:
                return None
        try:
            return Literal(int(s))
        except ValueError:
            return None

    # String literal
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return Literal(s[1:-1])

    # Named range (single-cell only)
    if s in named_ranges:
        sheet, addr = named_ranges[s]
        m2 = re.match(r"^(?P<col>[A-Z]{1,3})(?P<row>\d+)$", addr)
        if not m2:
            return None
        return GuardCellRef(_to_node_key(sheet, m2.group("col"), int(m2.group("row"))))

    # Sheet-qualified cell
    m = _CELL_TOKEN_RE.match(s)
    if m:
        sheet = _sheet_from_cell_match(m)
        return GuardCellRef(_to_node_key(str(sheet), m.group("col"), int(m.group("row"))))

    # Local cell
    m = _LOCAL_CELL_TOKEN_RE.match(s)
    if m:
        col = m.group("col")
        if col in _FUNC_LIKE:
            return None
        return GuardCellRef(_to_node_key(current_sheet, col, int(m.group("row"))))

    return None


def _parse_guard_range_atom(s: str, *, current_sheet: str) -> RangeRef | None:
    """Parse a bare multi-cell range token into a `RangeRef` guard template."""
    for regex, sheet_of in (
        (_RANGE_TOKEN_QUOTED_RE, _sheet_from_quoted_group),
        (_RANGE_TOKEN_UNQUOTED_RE, lambda m: m.group("sheet")),
        (_RANGE_TOKEN_LOCAL_RE, lambda _m: current_sheet),
    ):
        m = regex.match(s)
        if m is None:
            continue
        sheet = sheet_of(m)
        key = _address_keys.parse_node_key(
            _address_keys.format_range_key(
                sheet,
                f"{m.group('c1')}{m.group('r1')}",
                f"{m.group('c2')}{m.group('r2')}",
            )
        )
        if not isinstance(key, _address_keys.RangeKey):
            # A 1x1 "range" is a scalar; leave it to the cell atom parser.
            return None
        return RangeRef(str(key))
    return None


# Functions whose result at each array position depends only on the operands at
# that same position. Ranges nested anywhere else (aggregates such as `SUM`,
# lookups, `OFFSET`/`INDIRECT`/`INDEX`) are not element-aligned with an
# enclosing array condition, so their cells stay unguarded.
_ELEMENT_WISE_FN_NAMES = frozenset(
    {
        "ABS",
        "CEILING",
        "EXP",
        "FLOOR",
        "IF",
        "IFERROR",
        "IFNA",
        "IFS",
        "INT",
        "LN",
        "LOG",
        "LOG10",
        "MOD",
        "MROUND",
        "N",
        "NOT",
        "POWER",
        "ROUND",
        "ROUNDDOWN",
        "ROUNDUP",
        "SIGN",
        "SQRT",
        "SWITCH",
        "T",
        "TRUNC",
        "VALUE",
    }
)

_FUNCTION_CALL_HEAD_RE = re.compile(r"(?P<name>[A-Za-z_][A-Za-z0-9_.]*)\s*\(")


@functools.lru_cache(maxsize=4096)
def _find_all_function_call_spans(formula: str) -> tuple[tuple[str, tuple[int, int]], ...]:
    """Return `(function_name, span)` for every function call in `formula`."""
    out: list[tuple[str, tuple[int, int]]] = []
    for m in _FUNCTION_CALL_HEAD_RE.finditer(formula):
        open_idx = m.end() - 1
        depth = 0
        in_str = False
        i = open_idx
        while i < len(formula):
            ch = formula[i]
            if ch == '"':
                in_str = not in_str
            elif not in_str:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        name = m.group("name").upper().rsplit(".", 1)[-1]
                        out.append((name, (m.start(), i + 1)))
                        break
            i += 1
    return tuple(out)


def element_aligned_range_cells(
    expr: str,
    *,
    current_sheet: str,
    shape: tuple[int, int],
    max_cells: int,
) -> dict[tuple[str, str], tuple[int, int]]:
    """Map cells of `expr`'s element-aligned ranges to their `(row, col)` offsets.

    A range is element-aligned with an enclosing array condition when it has the
    same shape and every function call enclosing it evaluates element-wise (see
    `_ELEMENT_WISE_FN_NAMES`). Cells that would take two different offsets (from
    overlapping ranges) are dropped, since no single element guard describes them.

    Args:
        expr: Branch expression text (with or without a leading `=`).
        current_sheet: Sheet used to qualify unqualified references.
        shape: `(n_rows, n_cols)` of the condition's range.
        max_cells: Range-expansion budget; larger ranges are skipped because
            their dependencies are not expanded per cell either.

    Returns:
        A `(sheet, a1) -> (row_offset, col_offset)` mapping, possibly empty.
    """
    f = expr if expr.startswith("=") else "=" + expr
    call_spans = _find_all_function_call_spans(f)

    offsets: dict[tuple[str, str], tuple[int, int]] = {}
    ambiguous: set[tuple[str, str]] = set()
    for start, end, span in parse_range_refs_with_spans(f):
        if start.range_kind != "cell":
            continue
        if any(
            name not in _ELEMENT_WISE_FN_NAMES
            for name, call_span in call_spans
            if call_span[0] <= span[0] and span[1] <= call_span[1]
        ):
            continue

        sheet = start.sheet if start.sheet is not None else current_sheet
        c1 = fastpyxl.utils.cell.column_index_from_string(start.column)
        c2 = fastpyxl.utils.cell.column_index_from_string(end.column)
        col_lo, col_hi = (c1, c2) if c1 <= c2 else (c2, c1)
        row_lo, row_hi = (start.row, end.row) if start.row <= end.row else (end.row, start.row)
        n_rows = row_hi - row_lo + 1
        n_cols = col_hi - col_lo + 1
        if (n_rows, n_cols) != shape or n_rows * n_cols > max_cells:
            continue

        for row_offset in range(n_rows):
            for col_offset in range(n_cols):
                column = fastpyxl.utils.cell.get_column_letter(col_lo + col_offset)
                cell = (sheet, f"{column}{row_lo + row_offset}")
                existing = offsets.get(cell)
                if existing is not None and existing != (row_offset, col_offset):
                    ambiguous.add(cell)
                offsets[cell] = (row_offset, col_offset)

    for cell in ambiguous:
        offsets.pop(cell, None)
    return offsets
