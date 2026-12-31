"""Static edge-count estimation and edge-budget guards for graph building.

Large Excel workbooks can generate millions of dependency edges when formulas
repeat lookups or fan-in across many worksheets. Because
`create_dependency_graph` stores static range references as compact range edges
(`DependencyGraph.edge_count() == direct_edge_count() + range_edge_count()`),
`max_edges` guards **stored edges** rather than expanded per-cell logical
edges. This module provides:

- `estimate_dependency_graph_edges`: a fast static reachability estimator that
  computes both stored compact edge counts (`direct + range`) and expanded
  logical cell-to-cell edge counts without expanding ranges into cell lists or
  allocating graph edges. Dynamic references (`OFFSET`, `INDIRECT`, `INDEX`,
  including literal-argument forms) are masked so the estimate is a
  conservative static lower bound that never false-positives when
  `dynamic_refs` narrows them.
- `EdgeBudgetExceededError` and `EdgeBudgetReport`: structured diagnostics
  distinguishing stored edges (`direct + range`) from expanded logical edges,
  identifying top contributing worksheets, top contributing formula/range
  patterns, and top static range references, together with actionable guidance.
"""

from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from collections import deque
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

import fastpyxl
import fastpyxl.utils.cell
from fastpyxl.worksheet.formula import ArrayFormula
from fastpyxl.worksheet.worksheet import Worksheet

from excel_grapher.core.address_keys import (
    CellKey,
    RangeKey,
    format_key,
    format_range_key,
    needs_quoting,
    normalize_key,
    parse_address,
)
from excel_grapher.core.formula_ast import AstNode, parse_preserving_axes_optional
from excel_grapher.core.formula_normalization import DEFINED_NAME_TOKEN_RE, string_literal_spans
from excel_grapher.core.range_shorthand import (
    SheetBounds,
    resolve_whole_column_span,
    resolve_whole_row_span,
)
from excel_grapher.core.types import ExcelRange

from .ast_precedents import ARRAY_CONSUMING_FN_NAMES, compile_shape_precedents
from .blank_ranges import BlankRangeRect, cell_in_blank_ranges, normalize_blank_range_specs
from .graph import DependencyGraph
from .lookup_index import LookupIndexResolver
from .parser import (
    DEFAULT_MAX_RANGE_CELLS,
    FormulaNormalizer,
    _find_function_calls_with_spans,
    _scan_cell_refs,
    _scan_range_refs_with_spans,
    criteria_resized_ranges,
    mask_ref_only_function_calls,
    mask_spans,
    mask_string_literals,
)
from .provenance_collect import _sheet_bounds_from_workbook
from .range_index import range_key_to_rect
from .resolver import build_named_range_map
from .target_expansion import expand_targets_to_roots

DEFAULT_MAX_EDGES = 5_000_000
"""Default stored-edge budget for `create_dependency_graph`. Pass `max_edges=None` to disable."""

_MAX_TRACKED_BUCKETS = 4096
_PRUNE_TO_BUCKETS = 1024
_MAX_ANALYSIS_CACHE = 4096
_MAX_REACHED_POINTS = 100_000

_DYNAMIC_REF_FN_NAMES = frozenset({"OFFSET", "INDIRECT", "INDEX"})
_IF_CALL_RE = re.compile(r"(?<![A-Z0-9_.])IF\s*\(", re.IGNORECASE)
_ARRAY_CONSUMING_CALL_RE = re.compile(
    r"(?<![A-Z0-9_.])(?:"
    + "|".join(re.escape(name) for name in sorted(ARRAY_CONSUMING_FN_NAMES))
    + r")\s*\(",
    re.IGNORECASE,
)
_SAMPLE_FORMULA_MAX_LEN = 140
_PATTERN_CELL_RE = re.compile(
    r"(?<![A-Za-z0-9_'])"
    r"(?P<col_abs>\$?)(?P<col>[A-Z]{1,3})"
    r"(?P<row_abs>\$?)(?P<row>\d+)"
    r"(?![A-Za-z0-9_(!'])",
    re.IGNORECASE,
)
_QUOTED_SHEET_SPAN_RE = re.compile(r"'(?:''|[^'])*'!")
_QUOTED_SHEET_RE = re.compile(r"'(?:''|[^'])*'")
_LOWERCASE_CELL_HINT_RE = re.compile(r"(?<![A-Za-z0-9_'])\$?[a-z]{1,3}\$?\d+(?![A-Za-z0-9_])")
_THREE_D_REF_RE = re.compile(
    r"(?:'(?:''|[^'])*:(?:''|[^'])*'|"
    r"(?<![A-Za-z0-9_'!$:])[A-Za-z][A-Za-z0-9_]*:[A-Za-z][A-Za-z0-9_]*)"
    r"!\$?[A-Z]{1,3}\$?\d+(?:\s*:\s*\$?[A-Z]{1,3}\$?\d+)?",
    re.IGNORECASE,
)
_SIG_RANGE_RE = re.compile(r"([?$A-Z0-9#]+):([?$A-Z0-9#]+)")
_POS_SENSITIVE_LOOKUP_RE = re.compile(r"\b(?:ROW|COLUMN)\s*\(\s*\)", re.IGNORECASE)

_Rect = tuple[int, int, int, int]  # (r1, c1, r2, c2), 1-based inclusive


@dataclass(frozen=True)
class SheetEdgeContribution:
    """Edge contribution summary for a single worksheet.

    Attributes:
        sheet: Worksheet name.
        estimated_edges: Number of stored edges (direct + compact range edges)
            attributed to formulas on `sheet`.
        formula_cells: Number of formula cells on `sheet` counted in the report.
        estimated_expanded_edges: Number of expanded logical cell-to-cell edges
            attributed to formulas on `sheet`.
    """

    sheet: str
    estimated_edges: int
    formula_cells: int
    estimated_expanded_edges: int = 0


@dataclass(frozen=True)
class FormulaPatternContribution:
    """Edge contribution summary for a recurring formula or range pattern.

    Attributes:
        sheet: Worksheet name where the pattern occurs.
        sample_cell: Canonical cell key (`Sheet1!A1`) of a representative cell.
        sample_formula: Representative formula text (truncated if very long).
        largest_range_ref: Largest static range reference seen in this pattern,
            or `None` when the pattern has no range reference.
        largest_range_cells: Cell count of `largest_range_ref` (`0` when `None`).
        formula_count: Number of formula cells grouped into this pattern.
        total_edges: Total stored edges (direct + compact range edges)
            contributed across all formulas in this pattern.
        max_edges_per_formula: Maximum stored edges contributed by a single
            formula cell in this pattern.
        total_expanded_edges: Total expanded logical cell-to-cell edges
            contributed across all formulas in this pattern.
    """

    sheet: str
    sample_cell: str
    sample_formula: str
    largest_range_ref: str | None
    largest_range_cells: int
    formula_count: int
    total_edges: int
    max_edges_per_formula: int
    total_expanded_edges: int = 0


@dataclass(frozen=True)
class RangeRefContribution:
    """Edge contribution summary for a static range reference across formulas.

    Attributes:
        range_ref: Canonical range key (`Sheet1!A1:B10` or `'My Sheet'!A1:B10`).
        cell_count: Effective cell count per occurrence (excluding `blank_ranges`).
        occurrences: Number of counted formulas that referenced this range.
        total_edges: Cumulative stored compact range edges contributed across
            all occurrences.
        sample_cell: Canonical cell key of a representative formula cell.
        total_expanded_edges: Cumulative expanded logical edges represented
            across all occurrences (`cell_count * occurrences`).
    """

    range_ref: str
    cell_count: int
    occurrences: int
    total_edges: int
    sample_cell: str
    total_expanded_edges: int = 0


def _format_sheet_display(sheet: str) -> str:
    if needs_quoting(sheet):
        escaped = sheet.replace("'", "''")
        return f"'{escaped}'"
    return sheet


def _truncate_formula(formula: str, *, max_len: int = _SAMPLE_FORMULA_MAX_LEN) -> str:
    if len(formula) <= max_len:
        return formula
    return formula[: max_len - 3] + "..."


@dataclass(frozen=True)
class EdgeBudgetReport:
    """Summary of an edge-count estimate or edge-budget violation.

    Attributes:
        estimated_edges: Observed or estimated **stored** edge count
            (`estimated_direct_edges + estimated_range_edges`, consistent with
            `DependencyGraph.edge_count()`). During `phase="precheck"` this is
            a conservative static lower bound when `truncated` is True or
            dynamic references (`OFFSET`/`INDIRECT`/`INDEX`) were masked.
        max_edges: Configured stored-edge budget, or `None` when unbounded.
        exceeded: Whether `max_edges` was exceeded.
        truncated: Whether scanning or building stopped early before visiting
            all reachable formulas.
        phase: `"precheck"` for the static pre-build estimator, or `"build"`
            for the streaming BFS guard.
        scanned_formulas: Number of formula cells accounted for before stopping.
        queued_formulas: Number of additional cells still queued when stopping.
        top_sheets: Highest-contributing worksheets, sorted descending by
            stored edges.
        top_patterns: Highest-contributing formula/range patterns, sorted
            descending by stored edges.
        top_ranges: Highest-contributing static range references aggregated
            across formulas and patterns, sorted descending by stored range
            edges.
        estimated_direct_edges: Observed or estimated stored direct
            cell-to-cell edges (consistent with `DependencyGraph.direct_edge_count()`).
        estimated_range_edges: Observed or estimated stored compact
            cell-to-range hyperedges (consistent with `DependencyGraph.range_edge_count()`).
        estimated_expanded_edges: Observed or estimated expanded logical
            cell-to-cell edges (consistent with `DependencyGraph.expanded_edge_count()`).
    """

    estimated_edges: int
    max_edges: int | None
    exceeded: bool
    truncated: bool
    phase: Literal["precheck", "build"]
    scanned_formulas: int
    queued_formulas: int
    top_sheets: tuple[SheetEdgeContribution, ...]
    top_patterns: tuple[FormulaPatternContribution, ...]
    top_ranges: tuple[RangeRefContribution, ...] = ()
    estimated_direct_edges: int = 0
    estimated_range_edges: int = 0
    estimated_expanded_edges: int = 0

    def format_message(self) -> str:
        """Render a human-readable diagnostic summary."""
        cmp_prefix = ">= " if self.truncated else ""
        phase_label = "static pre-check" if self.phase == "precheck" else "graph build"
        queue_note = (
            f" with {self.queued_formulas:,} more queued" if self.queued_formulas > 0 else ""
        )
        breakdown = (
            f"{self.estimated_direct_edges:,} direct + {self.estimated_range_edges:,} range; "
            f"{cmp_prefix}{self.estimated_expanded_edges:,} expanded logical edges"
        )
        if self.exceeded and self.max_edges is not None:
            header = (
                f"Dependency graph edge budget exceeded: estimated {cmp_prefix}"
                f"{self.estimated_edges:,} stored edges (limit: {self.max_edges:,}; "
                f"{breakdown}; stopped during {phase_label} after "
                f"{self.scanned_formulas:,} formula cell(s){queue_note})."
            )
        else:
            limit_note = f"; limit: {self.max_edges:,}" if self.max_edges is not None else ""
            header = (
                f"Dependency graph edge estimate: {cmp_prefix}{self.estimated_edges:,} "
                f"stored edges ({breakdown}{limit_note}) across "
                f"{self.scanned_formulas:,} formula cell(s)."
            )

        lines: list[str] = [header]
        if self.top_sheets:
            lines.append("Top contributing sheets:")
            for item in self.top_sheets:
                expanded_note = (
                    f" ({item.estimated_expanded_edges:,} expanded logical)"
                    if item.estimated_expanded_edges != item.estimated_edges
                    else ""
                )
                lines.append(
                    f"  - {_format_sheet_display(item.sheet)}: "
                    f"{item.estimated_edges:,} stored edges{expanded_note} "
                    f"across {item.formula_cells:,} formula(s)"
                )

        if self.top_patterns:
            lines.append("Top contributing formula / range patterns:")
            for pat in self.top_patterns:
                avg = pat.total_edges // pat.formula_count if pat.formula_count else 0
                expanded_part = (
                    f" [{pat.total_expanded_edges:,} expanded logical]"
                    if pat.total_expanded_edges != pat.total_edges
                    else ""
                )
                range_part = ""
                if pat.largest_range_ref is not None:
                    range_part = (
                        f"; largest range: {pat.largest_range_ref} "
                        f"[{pat.largest_range_cells:,} cells]"
                    )
                lines.append(
                    f"  - {_format_sheet_display(pat.sheet)} (e.g. {pat.sample_cell}, "
                    f"{pat.formula_count:,} formula(s), {pat.total_edges:,} stored edges"
                    f"{expanded_part}, ~{avg:,}/formula{range_part}): {pat.sample_formula}"
                )

        if self.top_ranges:
            lines.append("Top static range references (stored compactly as range edges):")
            for rng in self.top_ranges:
                lines.append(
                    f"  - {rng.range_ref}: {rng.total_edges:,} stored range edge(s) "
                    f"across {rng.occurrences:,} formula(s) "
                    f"({rng.cell_count:,} cells each, {rng.total_expanded_edges:,} "
                    f"expanded logical; e.g. {rng.sample_cell})"
                )

        if self.exceeded:
            lines.append("Suggestions:")
            lines.append(
                "  - Increase `max_edges` (or pass `max_edges=None` / `--max-edges none` to "
                "disable the guard) if you have sufficient memory and time."
            )
            lines.append(
                "  - Static ranges are stored compactly as range edges; pass "
                "`expand_ranges=False` only if you want to omit static range dependencies "
                "altogether."
            )
            lines.append(
                "  - Tighten `dynamic_refs` constraints (to reduce per-cell "
                "OFFSET/INDIRECT/INDEX direct edges), or narrow `targets` / `max_depth`."
            )
            lines.append(
                "  - For full-workbook evaluation without materializing dependency edges, "
                "pass `materialize_edges=False`."
            )
        return "\n".join(lines)


class EdgeBudgetExceededError(ValueError):
    """Raised when `create_dependency_graph` exceeds its `max_edges` stored-edge budget.

    Subclasses `ValueError` (consistent with `DynamicRefError` and `CycleError`);
    handle `EdgeBudgetExceededError` before broad `except ValueError` clauses if
    you need to distinguish budget failures from other validation errors.

    Attributes:
        report: Structured `EdgeBudgetReport` with counts and top contributors.
        max_edges: Configured stored-edge budget that was exceeded.
        estimated_edges: Observed or estimated stored edge count when aborting.
        estimated_expanded_edges: Observed or estimated expanded logical edge
            count when aborting.
        phase: `"precheck"` or `"build"`, indicating when the guard tripped.
    """

    def __init__(self, report: EdgeBudgetReport) -> None:
        if report.max_edges is None:
            raise ValueError("EdgeBudgetExceededError requires report.max_edges to be set")
        self.report = report
        self.max_edges = report.max_edges
        self.estimated_edges = report.estimated_edges
        self.estimated_expanded_edges = report.estimated_expanded_edges
        self.phase = report.phase
        super().__init__(report.format_message())


def validate_max_edges(max_edges: int | None) -> int | None:
    """Validate the `max_edges` argument for graph building and estimation."""
    if max_edges is None:
        return None
    if isinstance(max_edges, bool) or not isinstance(max_edges, int):
        raise TypeError(f"max_edges must be an int or None, got {type(max_edges).__name__}")
    if max_edges < 0:
        raise ValueError(f"max_edges must be non-negative or None, got {max_edges}")
    return max_edges


def _extract_formula_text(raw: object) -> str | None:
    """Return formula string starting with `=`, or `None` for non-formula values."""
    if isinstance(raw, ArrayFormula):
        text = raw.text or ""
        if not text:
            return None
        return text if text.startswith("=") else f"={text}"
    if isinstance(raw, str) and raw.startswith("="):
        return raw
    return None


class _SheetFormulaIndex:
    """Sparse row/column index of populated formula cells on a single worksheet."""

    __slots__ = ("rows", "by_row", "by_coord", "array_coords")

    def __init__(
        self,
        ws: Worksheet,
        *,
        sheet: str,
        blank_rects: tuple[BlankRangeRect, ...],
        overrides_for_sheet: Mapping[tuple[int, int], str] | None,
    ) -> None:
        by_coord: dict[tuple[int, int], str] = {}
        array_coords: set[tuple[int, int]] = set()
        raw_cells = getattr(ws, "_cells", None)
        if raw_cells is not None:
            for (r, c), cell in raw_cells.items():
                if blank_rects and cell_in_blank_ranges(sheet, r, c, blank_rects):
                    continue
                formula = _extract_formula_text(cell.value)
                if formula is not None:
                    by_coord[(r, c)] = formula
                    if isinstance(cell.value, ArrayFormula):
                        array_coords.add((r, c))

        if overrides_for_sheet:
            for (r, c), raw_override in overrides_for_sheet.items():
                array_coords.discard((r, c))
                if blank_rects and cell_in_blank_ranges(sheet, r, c, blank_rects):
                    by_coord.pop((r, c), None)
                    continue
                formula = _extract_formula_text(raw_override)
                if formula is not None:
                    by_coord[(r, c)] = formula
                else:
                    by_coord.pop((r, c), None)

        by_row: dict[int, list[tuple[int, str]]] = {}
        for (r, c), formula in by_coord.items():
            by_row.setdefault(r, []).append((c, formula))
        for cols in by_row.values():
            cols.sort(key=lambda pair: pair[0])

        self.by_coord = by_coord
        self.array_coords = array_coords
        self.by_row = by_row
        self.rows = sorted(by_row)

    def iter_formulas_in_rect(
        self, r1: int, c1: int, r2: int, c2: int
    ) -> Iterable[tuple[int, int]]:
        """Yield `(row, col)` coordinates of formula cells inside the inclusive rect."""
        lo = bisect_left(self.rows, r1)
        hi = bisect_right(self.rows, r2)
        for idx in range(lo, hi):
            row_num = self.rows[idx]
            cols = self.by_row[row_num]
            c_lo = bisect_left(cols, (c1, ""))
            for j in range(c_lo, len(cols)):
                col_num = cols[j][0]
                if col_num > c2:
                    break
                yield row_num, col_num


def _rects_pairwise_disjoint(rects: list[_Rect]) -> bool:
    n = len(rects)
    for i in range(n):
        r1a, c1a, r2a, c2a = rects[i]
        for j in range(i + 1, n):
            r1b, c1b, r2b, c2b = rects[j]
            if not (r2a < r1b or r2b < r1a or c2a < c1b or c2b < c1a):
                return False
    return True


def _rects_union_area(rects: list[_Rect]) -> int:
    """Return the exact number of integer grid cells covered by the union of `rects`.

    Uses O(1)/O(N) fast paths for small or pairwise-disjoint inputs and an exact
    O(N log N) sweep-line with a coordinate-compressed segment tree otherwise.
    """
    if not rects:
        return 0
    if len(rects) == 1:
        r1, c1, r2, c2 = rects[0]
        return (r2 - r1 + 1) * (c2 - c1 + 1)
    if len(rects) <= 8 and _rects_pairwise_disjoint(rects):
        return sum((r2 - r1 + 1) * (c2 - c1 + 1) for r1, c1, r2, c2 in rects)

    unique_rects = list(dict.fromkeys(rects))
    if len(unique_rects) == 1:
        r1, c1, r2, c2 = unique_rects[0]
        return (r2 - r1 + 1) * (c2 - c1 + 1)

    if len(unique_rects) <= 32:
        # Coordinate compression along rows + merged column intervals per horizontal strip.
        ys = sorted({coord for r1, _, r2, _ in unique_rects for coord in (r1, r2 + 1)})
        area = 0
        for i in range(len(ys) - 1):
            y_lo = ys[i]
            y_hi = ys[i + 1]
            height = y_hi - y_lo
            if height <= 0:
                continue
            x_intervals: list[tuple[int, int]] = []
            for r1, c1, r2, c2 in unique_rects:
                if r1 <= y_lo and y_hi - 1 <= r2:
                    x_intervals.append((c1, c2))
            if not x_intervals:
                continue
            x_intervals.sort()
            cur_lo, cur_hi = x_intervals[0]
            width = 0
            for lo, hi in x_intervals[1:]:
                if lo <= cur_hi + 1:
                    if hi > cur_hi:
                        cur_hi = hi
                else:
                    width += cur_hi - cur_lo + 1
                    cur_lo, cur_hi = lo, hi
            width += cur_hi - cur_lo + 1
            area += height * width
        return area

    # Exact O(N log N) sweep-line with coordinate-compressed segment tree over x.
    xs = sorted({c for _, c1, _, c2 in unique_rects for c in (c1, c2 + 1)})
    x_idx = {x: i for i, x in enumerate(xs)}
    m = len(xs) - 1
    cover = [0] * (4 * m)
    covered_len = [0] * (4 * m)

    def _update(node: int, nl: int, nr: int, ql: int, qr: int, delta: int) -> None:
        if ql <= nl and nr <= qr:
            cover[node] += delta
        else:
            mid = (nl + nr) >> 1
            if ql < mid:
                _update(node << 1, nl, mid, ql, qr, delta)
            if qr > mid:
                _update((node << 1) | 1, mid, nr, ql, qr, delta)
        if cover[node] > 0:
            covered_len[node] = xs[nr] - xs[nl]
        elif nr - nl == 1:
            covered_len[node] = 0
        else:
            covered_len[node] = covered_len[node << 1] + covered_len[(node << 1) | 1]

    events: list[tuple[int, int, int, int]] = []
    for r1, c1, r2, c2 in unique_rects:
        l_idx = x_idx[c1]
        r_idx = x_idx[c2 + 1]
        events.append((r1, 1, l_idx, r_idx))
        events.append((r2 + 1, -1, l_idx, r_idx))
    events.sort(key=lambda ev: ev[0])

    area = 0
    prev_y = events[0][0]
    i = 0
    n_events = len(events)
    while i < n_events:
        cur_y = events[i][0]
        if cur_y > prev_y and covered_len[1] > 0:
            area += (cur_y - prev_y) * covered_len[1]
        while i < n_events and events[i][0] == cur_y:
            _, delta, ql, qr = events[i]
            _update(1, 0, m, ql, qr, delta)
            i += 1
        prev_y = cur_y
    return area


def _clip_rects_against_blanks(rects: list[_Rect], blanks: list[_Rect]) -> list[_Rect]:
    """Return pairwise intersections of `rects` with `blanks` on one worksheet."""
    overlaps: list[_Rect] = []
    for r1, c1, r2, c2 in rects:
        for br1, bc1, br2, bc2 in blanks:
            or1 = r1 if r1 >= br1 else br1
            or2 = r2 if r2 <= br2 else br2
            if or1 > or2:
                continue
            oc1 = c1 if c1 >= bc1 else bc1
            oc2 = c2 if c2 <= bc2 else bc2
            if oc1 <= oc2:
                overlaps.append((or1, oc1, or2, oc2))
    return overlaps


def _sheet_unique_cell_count(
    rects: list[_Rect],
    points: set[tuple[int, int]],
    blanks: list[_Rect] | None = None,
) -> int:
    """Return exact unique cell count of `rects` union `points`, excluding `blanks`."""
    if not rects:
        if not blanks:
            return len(points)
        return sum(
            1
            for r, c in points
            if not any(br1 <= r <= br2 and bc1 <= c <= bc2 for br1, bc1, br2, bc2 in blanks)
        )
    area = _rects_union_area(rects)
    if blanks:
        overlaps = _clip_rects_against_blanks(rects, blanks)
        if overlaps:
            area -= _rects_union_area(overlaps)
    if not points:
        return area
    extra = 0
    for r, c in points:
        if any(r1 <= r <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in rects):
            continue
        if blanks and any(br1 <= r <= br2 and bc1 <= c <= bc2 for br1, bc1, br2, bc2 in blanks):
            continue
        extra += 1
    return area + extra


def _rect_survives_blanks(rect: _Rect, blanks: list[_Rect] | None) -> bool:
    """Return True if at least one cell in `rect` lies outside `blanks`."""
    if not blanks:
        return True
    r1, c1, r2, c2 = rect
    area = (r2 - r1 + 1) * (c2 - c1 + 1)
    clipped = _clip_rects_against_blanks([rect], blanks)
    if not clipped:
        return True
    return _rects_union_area(clipped) < area


def _sheet_stored_edge_counts(
    rects: list[_Rect],
    points: set[tuple[int, int]],
    blanks: list[_Rect] | None = None,
) -> tuple[int, int, list[_Rect]]:
    """Return `(direct_count, range_count, surviving_rects)` excluding `blanks`."""
    if not blanks:
        return len(points), len(rects), rects
    direct_count = sum(
        1
        for r, c in points
        if not any(br1 <= r <= br2 and bc1 <= c <= bc2 for br1, bc1, br2, bc2 in blanks)
    )
    surviving_rects = [rect for rect in rects if _rect_survives_blanks(rect, blanks)]
    return direct_count, len(surviving_rects), surviving_rects


def _sheet_frontier_edge_counts(
    src_rects: list[_Rect],
    src_points: set[tuple[int, int]],
    reached_rects: list[_Rect],
    reached_points: set[tuple[int, int]],
    blanks: list[_Rect] | None,
) -> tuple[int, int, int]:
    """Return `(direct_count, range_count, expanded_count)` surviving at `depth == max_depth`."""
    if not reached_rects and not reached_points:
        return 0, 0, 0

    direct_count = (
        _sheet_frontier_cell_count([], src_points, reached_rects, reached_points, blanks)
        if src_points
        else 0
    )
    range_count = 0
    if src_rects:
        for rect in src_rects:
            if _sheet_frontier_cell_count([rect], set(), reached_rects, reached_points, blanks) > 0:
                range_count += 1
    expanded_count = _sheet_frontier_cell_count(
        src_rects, src_points, reached_rects, reached_points, blanks
    )
    return direct_count, range_count, expanded_count


def _sheet_frontier_cell_count(
    src_rects: list[_Rect],
    src_points: set[tuple[int, int]],
    reached_rects: list[_Rect],
    reached_points: set[tuple[int, int]],
    blanks: list[_Rect] | None,
) -> int:
    """Return unique cells in `(src_rects U src_points)` intersected with reached nodes, excluding `blanks`."""
    if not reached_rects and not reached_points:
        return 0

    inter_rects: list[_Rect] = []
    if src_rects and reached_rects:
        for r1a, c1a, r2a, c2a in src_rects:
            for r1b, c1b, r2b, c2b in reached_rects:
                if r2a < r1b or r2b < r1a or c2a < c1b or c2b < c1a:
                    continue
                inter_rects.append((max(r1a, r1b), max(c1a, c1b), min(r2a, r2b), min(c2a, c2b)))

    inter_pts: set[tuple[int, int]] = set()
    if src_points:
        for pt in src_points:
            if pt in reached_points or any(
                r1 <= pt[0] <= r2 and c1 <= pt[1] <= c2 for r1, c1, r2, c2 in reached_rects
            ):
                inter_pts.add(pt)
    if src_rects and reached_points:
        for pt in reached_points:
            if any(r1 <= pt[0] <= r2 and c1 <= pt[1] <= c2 for r1, c1, r2, c2 in src_rects):
                inter_pts.add(pt)

    if not inter_rects and not inter_pts:
        return 0
    return _sheet_unique_cell_count(inter_rects, inter_pts, blanks)


def _formula_pattern_signature(formula: str) -> str:
    """Collapse relative A1 cell coordinates so copied formulas group together."""
    protected: list[tuple[int, int]] = list(string_literal_spans(formula))
    for m in _QUOTED_SHEET_SPAN_RE.finditer(formula):
        protected.append(m.span())
    protected.sort()

    def _in_protected(pos: int) -> bool:
        for lo, hi in protected:
            if lo <= pos < hi:
                return True
            if lo > pos:
                break
        return False

    def _replace(match: re.Match[str]) -> str:
        if _in_protected(match.start()):
            return match.group(0)
        col_abs = match.group("col_abs")
        row_abs = match.group("row_abs")
        col_tok = f"${match.group('col').upper()}" if col_abs else "?"
        row_tok = f"${match.group('row')}" if row_abs else "#"
        return f"{col_tok}{row_tok}"

    return _PATTERN_CELL_RE.sub(_replace, formula)


def _needs_normalization(formula: str, normalizer: FormulaNormalizer) -> bool:
    """Return True only when regex normalization is required before static scanning."""
    names_re = normalizer.name_state.names_re
    if names_re is not None and names_re.search(formula):
        return True
    if " !" in formula or "! " in formula:
        return True
    if formula.isupper():
        return False
    stripped = mask_string_literals(formula) if '"' in formula else formula
    if "'" in stripped:
        stripped = _QUOTED_SHEET_RE.sub(" ", stripped)
    return bool(_LOWERCASE_CELL_HINT_RE.search(stripped))


def _lookup_line_rects(
    *,
    fn: str,
    indices: Iterable[int],
    r1: int,
    c1: int,
    r2: int,
    c2: int,
) -> list[_Rect]:
    """Return thin rectangles matching `expand_lookup_table_range_ref`."""
    if fn == "HLOOKUP":
        candidate_rows = {r1}
        for idx in indices:
            if idx >= 1:
                candidate_rows.add(r1 + idx - 1)
        return [(r, c1, r, c2) for r in sorted(candidate_rows) if r1 <= r <= r2]
    candidate_cols = {c1}
    for idx in indices:
        if idx >= 1:
            candidate_cols.add(c1 + idx - 1)
    return [(r1, c, r2, c) for c in sorted(candidate_cols) if c1 <= c <= c2]


def _has_expanding_range_in_sig(sig: str) -> bool:
    """Return True if `sig` contains a range with mixed absolute/relative axes across `:`."""
    if ":" not in sig:
        return False
    for match in _SIG_RANGE_RE.finditer(sig):
        left, right = match.group(1), match.group(2)
        if ("#" in left) != ("#" in right) or ("?" in left) != ("?" in right):
            return True
    return False


@dataclass(slots=True)
class _StaticFormulaAnalysis:
    direct_edge_count: int
    range_edge_count: int
    expanded_edge_count: int
    rects_by_sheet: dict[str, list[_Rect]]
    points_by_sheet: dict[str, set[tuple[int, int]]]
    largest_range_ref: str | None = None
    largest_range_cells: int = 0
    largest_range_shape: tuple[int, int] | None = None
    range_contribs: tuple[tuple[str, int], ...] = ()
    uses_fallback: bool = False

    @property
    def edge_count(self) -> int:
        return self.direct_edge_count + self.range_edge_count


def _analyze_formula_static(
    formula_str: str,
    current_sheet: str,
    *,
    current_a1: str,
    is_array_formula: bool = False,
    normalizer: FormulaNormalizer,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    sheet_bounds: SheetBounds,
    ensure_sheet_bounds: Callable[[str], None],
    expand_ranges: bool,
    max_range_cells: int,
    valid_sheets: set[str],
    blanks_by_sheet: Mapping[str, list[_Rect]],
    collect_ranges: bool,
    lookup_index_resolver: LookupIndexResolver,
) -> _StaticFormulaAnalysis:
    """Compute exact static stored and expanded edge counts without expanding ranges."""
    f = (
        normalizer._compute(formula_str, current_sheet)
        if _needs_normalization(formula_str, normalizer)
        else formula_str
    )
    upper = f.upper()
    masked = f
    lookup_source = f

    if "OFFSET" in upper or "INDIRECT" in upper or "INDEX" in upper:
        dyn_spans = [
            span for _fn, _inner, span in _find_function_calls_with_spans(f, _DYNAMIC_REF_FN_NAMES)
        ]
        if dyn_spans:
            masked = mask_spans(masked, dyn_spans)
            lookup_source = masked

    if "ROW" in upper or "COL" in upper or "SHEET" in upper or "AREA" in upper:
        masked = mask_ref_only_function_calls(masked)
    if '"' in masked:
        masked = mask_string_literals(masked)
    # Mask unsupported 3D sheet-range tokens (e.g. `Sheet1:Sheet2!A1`) so they
    # are not misread as single-sheet refs.
    if ":" in masked and "!" in masked:
        three_d_spans = [m.span() for m in _THREE_D_REF_RE.finditer(masked)]
        if three_d_spans:
            masked = mask_spans(masked, three_d_spans)

    rects_by_sheet: dict[str, list[_Rect]] = {}
    rects_seen_by_sheet: dict[str, set[_Rect]] = {}
    points_by_sheet: dict[str, set[tuple[int, int]]] = {}
    largest_range_ref: str | None = None
    largest_range_cells = 0
    largest_range_shape: tuple[int, int] | None = None
    range_contribs: list[tuple[str, int]] = []

    def _add_rect(sheet: str, r1: int, c1: int, r2: int, c2: int) -> None:
        if r1 == r2 and c1 == c2:
            points_by_sheet.setdefault(sheet, set()).add((r1, c1))
            return
        rect = (r1, c1, r2, c2)
        seen = rects_seen_by_sheet.setdefault(sheet, set())
        if rect not in seen:
            seen.add(rect)
            rects_by_sheet.setdefault(sheet, []).append(rect)

    def _note_range(sheet: str, r1: int, c1: int, r2: int, c2: int, eff_cells: int) -> None:
        nonlocal largest_range_ref, largest_range_cells, largest_range_shape
        if not collect_ranges or eff_cells <= 0 or sheet not in valid_sheets:
            return
        start_a1 = f"{fastpyxl.utils.cell.get_column_letter(c1)}{r1}"
        end_a1 = f"{fastpyxl.utils.cell.get_column_letter(c2)}{r2}"
        label = format_range_key(sheet, start_a1, end_a1)
        range_contribs.append((label, eff_cells))
        if eff_cells > largest_range_cells:
            largest_range_ref = label
            largest_range_cells = eff_cells
            largest_range_shape = (r2 - r1 + 1, c2 - c1 + 1)

    has_colon = ":" in masked
    if expand_ranges:
        if "SUMIF" in upper or "AVERAGEIF" in upper:
            resized_criteria = criteria_resized_ranges(
                masked,
                current_sheet=current_sheet,
                sheet_bounds=sheet_bounds,
                ensure_sheet_bounds=ensure_sheet_bounds,
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
            )
            if resized_criteria:
                masked = mask_spans(masked, [span for span, _rng in resized_criteria])
                for _span, eff_rng in resized_criteria:
                    r1, c1, r2, c2 = (
                        eff_rng.start_row,
                        eff_rng.start_col,
                        eff_rng.end_row,
                        eff_rng.end_col,
                    )
                    area = (r2 - r1 + 1) * (c2 - c1 + 1)
                    if area > max_range_cells:
                        continue
                    _add_rect(eff_rng.sheet, r1, c1, r2, c2)
                has_colon = ":" in masked

        if has_colon:
            lookup_tables = (
                lookup_index_resolver.resolve_table_arg_spans(
                    lookup_source,
                    current_sheet=current_sheet,
                    current_a1=current_a1,
                )
                if ("VLOOKUP" in upper or "HLOOKUP" in upper)
                else {}
            )
            range_spans: list[tuple[int, int]] = []
            for start, end, span in _scan_range_refs_with_spans(masked):
                range_spans.append(span)
                sheet = start.sheet if start.sheet is not None else current_sheet
                ensure_sheet_bounds(sheet)
                if start.range_kind == "whole_column":
                    rng = resolve_whole_column_span(sheet, start.column, end.column, sheet_bounds)
                    r1, c1, r2, c2 = rng.start_row, rng.start_col, rng.end_row, rng.end_col
                    skip_cap = True
                elif start.range_kind == "whole_row":
                    rng = resolve_whole_row_span(sheet, start.row, end.row, sheet_bounds)
                    r1, c1, r2, c2 = rng.start_row, rng.start_col, rng.end_row, rng.end_col
                    skip_cap = True
                else:
                    sc = fastpyxl.utils.cell.column_index_from_string(start.column)
                    ec = fastpyxl.utils.cell.column_index_from_string(end.column)
                    r1, r2 = (start.row, end.row) if start.row <= end.row else (end.row, start.row)
                    c1, c2 = (sc, ec) if sc <= ec else (ec, sc)
                    skip_cap = False

                lookup = lookup_tables.get(span)
                if lookup is not None:
                    fn, indices = lookup
                    eff_rects = _lookup_line_rects(
                        fn=fn,
                        indices=indices,
                        r1=r1,
                        c1=c1,
                        r2=r2,
                        c2=c2,
                    )
                    eff_area = _rects_union_area(eff_rects)
                    if not skip_cap and eff_area > max_range_cells:
                        continue
                    for lr1, lc1, lr2, lc2 in eff_rects:
                        _add_rect(sheet, lr1, lc1, lr2, lc2)
                else:
                    raw_area = (r2 - r1 + 1) * (c2 - c1 + 1)
                    if not skip_cap and raw_area > max_range_cells:
                        # Let normal `expand_range` raise its max_cells ValueError in BFS.
                        continue
                    _add_rect(sheet, r1, c1, r2, c2)

            if range_spans:
                masked = mask_spans(masked, range_spans)
    elif has_colon:
        # Mask range spans so bare endpoints of single-prefix ranges are not parsed as cells.
        range_spans = [span for _start, _end, span in _scan_range_refs_with_spans(masked)]
        if range_spans:
            masked = mask_spans(masked, range_spans)

    for ref in _scan_cell_refs(masked):
        sh = ref.sheet if ref.sheet is not None else current_sheet
        col_idx = fastpyxl.utils.cell.column_index_from_string(ref.column)
        points_by_sheet.setdefault(sh, set()).add((ref.row, col_idx))

    if named_ranges or named_range_ranges:
        for m in DEFINED_NAME_TOKEN_RE.finditer(masked):
            token = m.group("name")
            if token is None:
                continue
            resolved = named_ranges.get(token)
            if resolved is not None:
                rsh, a1 = resolved
                col_s, row_i = fastpyxl.utils.cell.coordinate_from_string(a1)
                points_by_sheet.setdefault(rsh, set()).add(
                    (int(row_i), fastpyxl.utils.cell.column_index_from_string(col_s))
                )
                continue
            resolved_range = named_range_ranges.get(token)
            if resolved_range is not None and expand_ranges:
                rsh, start_a1, end_a1 = resolved_range
                sc_s, sr_i = fastpyxl.utils.cell.coordinate_from_string(start_a1)
                ec_s, er_i = fastpyxl.utils.cell.coordinate_from_string(end_a1)
                sc = fastpyxl.utils.cell.column_index_from_string(sc_s)
                ec = fastpyxl.utils.cell.column_index_from_string(ec_s)
                r1, r2 = min(int(sr_i), int(er_i)), max(int(sr_i), int(er_i))
                c1, c2 = min(sc, ec), max(sc, ec)
                area = (r2 - r1 + 1) * (c2 - c1 + 1)
                if area <= max_range_cells:
                    _add_rect(rsh, r1, c1, r2, c2)

    all_sheets = rects_by_sheet.keys() | points_by_sheet.keys()
    direct_edge_count = 0
    range_edge_count = 0
    expanded_edge_count = 0
    for sh in all_sheets:
        if sh not in valid_sheets:
            continue
        sh_rects = rects_by_sheet.get(sh, [])
        sh_pts = points_by_sheet.get(sh, set())
        sh_blanks = blanks_by_sheet.get(sh)
        d_cnt, r_cnt, surviving_rects = _sheet_stored_edge_counts(sh_rects, sh_pts, sh_blanks)
        direct_edge_count += d_cnt
        range_edge_count += r_cnt
        expanded_edge_count += _sheet_unique_cell_count(surviving_rects, sh_pts, sh_blanks)
        if collect_ranges and surviving_rects:
            for r1, c1, r2, c2 in surviving_rects:
                eff_cells = (
                    _sheet_unique_cell_count([(r1, c1, r2, c2)], set(), sh_blanks)
                    if sh_blanks
                    else (r2 - r1 + 1) * (c2 - c1 + 1)
                )
                _note_range(sh, r1, c1, r2, c2, eff_cells)

    uses_fallback = False
    if range_edge_count > 0 and (
        direct_edge_count + range_edge_count > expanded_edge_count
        or (
            _IF_CALL_RE.search(upper) is not None
            and (is_array_formula or _ARRAY_CONSUMING_CALL_RE.search(upper) is not None)
        )
    ):
        formula_ast = parse_preserving_axes_optional(
            formula_str,
            anchor=CellKey(format_key(current_sheet, current_a1)),
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            name_state=normalizer.name_state,
        )
        if (
            formula_ast is None
            or compile_shape_precedents(
                formula_ast, is_array_formula=is_array_formula
            ).has_array_if_guards
        ):
            uses_fallback = True
            direct_edge_count = expanded_edge_count
            range_edge_count = 0
            range_contribs = []

    return _StaticFormulaAnalysis(
        direct_edge_count=direct_edge_count,
        range_edge_count=range_edge_count,
        expanded_edge_count=expanded_edge_count,
        rects_by_sheet=rects_by_sheet,
        points_by_sheet=points_by_sheet,
        largest_range_ref=largest_range_ref,
        largest_range_cells=largest_range_cells,
        largest_range_shape=largest_range_shape,
        range_contribs=tuple(range_contribs),
        uses_fallback=uses_fallback,
    )


@dataclass(slots=True)
class _PatternBucket:
    sheet: str
    sample_cell: str
    sample_formula: str
    largest_range_ref: str | None
    largest_range_cells: int
    formula_count: int
    total_edges: int
    max_edges_per_formula: int
    total_expanded_edges: int


@dataclass(slots=True)
class _RangeBucket:
    range_ref: str
    cell_count: int
    occurrences: int
    total_edges: int
    sample_cell: str
    total_expanded_edges: int


class _DiagnosticAccumulator:
    """Bounded-memory streaming accumulator for sheets, patterns, and ranges."""

    __slots__ = (
        "_sheet_edges",
        "_sheet_expanded_edges",
        "_sheet_formulas",
        "_patterns",
        "_ranges",
    )

    def __init__(self) -> None:
        self._sheet_edges: dict[str, int] = {}
        self._sheet_expanded_edges: dict[str, int] = {}
        self._sheet_formulas: dict[str, int] = {}
        self._patterns: dict[tuple[str, object], _PatternBucket] = {}
        self._ranges: dict[str, _RangeBucket] = {}

    def record(
        self,
        *,
        sheet: str,
        cell_key: str,
        formula: str,
        n_edges: int,
        n_expanded_edges: int,
        largest_range_ref: str | None,
        largest_range_cells: int,
        largest_range_shape: tuple[int, int] | None,
        range_contribs: Iterable[tuple[str, int]],
        pattern_key: object | None = None,
    ) -> None:
        self._sheet_edges[sheet] = self._sheet_edges.get(sheet, 0) + n_edges
        self._sheet_expanded_edges[sheet] = (
            self._sheet_expanded_edges.get(sheet, 0) + n_expanded_edges
        )
        self._sheet_formulas[sheet] = self._sheet_formulas.get(sheet, 0) + 1

        if pattern_key is None:
            sig = _formula_pattern_signature(formula)
            shape_part = None if _has_expanding_range_in_sig(sig) else largest_range_shape
            pkey: tuple[str, object] = (sheet, (sig, shape_part))
        else:
            pkey = (sheet, pattern_key)
        bucket = self._patterns.get(pkey)
        if bucket is None:
            self._patterns[pkey] = _PatternBucket(
                sheet=sheet,
                sample_cell=cell_key,
                sample_formula=_truncate_formula(formula),
                largest_range_ref=largest_range_ref,
                largest_range_cells=largest_range_cells,
                formula_count=1,
                total_edges=n_edges,
                max_edges_per_formula=n_edges,
                total_expanded_edges=n_expanded_edges,
            )
            if len(self._patterns) > _MAX_TRACKED_BUCKETS:
                self._prune_patterns()
        else:
            bucket.formula_count += 1
            bucket.total_edges += n_edges
            bucket.total_expanded_edges += n_expanded_edges
            if n_edges > bucket.max_edges_per_formula or (
                n_edges == bucket.max_edges_per_formula
                and largest_range_cells > bucket.largest_range_cells
            ):
                bucket.max_edges_per_formula = n_edges
                bucket.sample_cell = cell_key
                bucket.sample_formula = _truncate_formula(formula)
            if largest_range_cells > bucket.largest_range_cells:
                bucket.largest_range_cells = largest_range_cells
                bucket.largest_range_ref = largest_range_ref

        self.record_ranges(range_contribs, sample_cell=cell_key, occurrences=1)

    def record_ranges(
        self,
        range_contribs: Iterable[tuple[str, int]],
        *,
        sample_cell: str,
        occurrences: int,
    ) -> None:
        seen: set[str] | None = None
        for range_ref, cell_count in range_contribs:
            if cell_count <= 0:
                continue
            if seen is None:
                seen = set()
            if range_ref in seen:
                continue
            seen.add(range_ref)
            added_stored = occurrences
            added_expanded = cell_count * occurrences
            rb = self._ranges.get(range_ref)
            if rb is None:
                self._ranges[range_ref] = _RangeBucket(
                    range_ref=range_ref,
                    cell_count=cell_count,
                    occurrences=occurrences,
                    total_edges=added_stored,
                    sample_cell=sample_cell,
                    total_expanded_edges=added_expanded,
                )
                if len(self._ranges) > _MAX_TRACKED_BUCKETS:
                    self._prune_ranges()
            else:
                rb.occurrences += occurrences
                rb.total_edges += added_stored
                rb.total_expanded_edges += added_expanded
                if cell_count > rb.cell_count:
                    rb.cell_count = cell_count

    def _prune_patterns(self) -> None:
        keep = sorted(
            self._patterns.items(),
            key=lambda kv: (
                -kv[1].total_edges,
                -kv[1].total_expanded_edges,
                -kv[1].largest_range_cells,
                -kv[1].formula_count,
            ),
        )[:_PRUNE_TO_BUCKETS]
        self._patterns = dict(keep)

    def _prune_ranges(self) -> None:
        keep = sorted(
            self._ranges.items(),
            key=lambda kv: (-kv[1].total_edges, -kv[1].total_expanded_edges, -kv[1].cell_count),
        )[:_PRUNE_TO_BUCKETS]
        self._ranges = dict(keep)

    def finalize(
        self, *, top_n: int
    ) -> tuple[
        tuple[SheetEdgeContribution, ...],
        tuple[FormulaPatternContribution, ...],
        tuple[RangeRefContribution, ...],
    ]:
        top_sheets = tuple(
            sorted(
                (
                    SheetEdgeContribution(
                        sheet=sh,
                        estimated_edges=edges,
                        formula_cells=self._sheet_formulas[sh],
                        estimated_expanded_edges=self._sheet_expanded_edges.get(sh, 0),
                    )
                    for sh, edges in self._sheet_edges.items()
                ),
                key=lambda item: (
                    -item.estimated_edges,
                    -item.estimated_expanded_edges,
                    -item.formula_cells,
                    item.sheet,
                ),
            )[:top_n]
        )
        top_patterns = tuple(
            sorted(
                (
                    FormulaPatternContribution(
                        sheet=b.sheet,
                        sample_cell=b.sample_cell,
                        sample_formula=b.sample_formula,
                        largest_range_ref=b.largest_range_ref,
                        largest_range_cells=b.largest_range_cells,
                        formula_count=b.formula_count,
                        total_edges=b.total_edges,
                        max_edges_per_formula=b.max_edges_per_formula,
                        total_expanded_edges=b.total_expanded_edges,
                    )
                    for b in self._patterns.values()
                ),
                key=lambda item: (
                    -item.total_edges,
                    -item.total_expanded_edges,
                    -item.largest_range_cells,
                    -item.formula_count,
                    item.sample_cell,
                ),
            )[:top_n]
        )
        top_ranges = tuple(
            sorted(
                (
                    RangeRefContribution(
                        range_ref=b.range_ref,
                        cell_count=b.cell_count,
                        occurrences=b.occurrences,
                        total_edges=b.total_edges,
                        sample_cell=b.sample_cell,
                        total_expanded_edges=b.total_expanded_edges,
                    )
                    for b in self._ranges.values()
                ),
                key=lambda item: (
                    -item.total_edges,
                    -item.total_expanded_edges,
                    -item.cell_count,
                    item.range_ref,
                ),
            )[:top_n]
        )
        return top_sheets, top_patterns, top_ranges


def _group_overrides_by_sheet(
    formula_override_map: Mapping[str, str],
) -> dict[str, dict[tuple[int, int], str]]:
    out: dict[str, dict[tuple[int, int], str]] = {}
    for key, val in formula_override_map.items():
        sh, a1 = parse_address(key)
        col_s, row_i = fastpyxl.utils.cell.coordinate_from_string(a1)
        col_i = fastpyxl.utils.cell.column_index_from_string(col_s)
        out.setdefault(sh, {})[(int(row_i), col_i)] = val
    return out


def _group_blanks_by_sheet(
    blank_rects: tuple[BlankRangeRect, ...],
) -> dict[str, list[_Rect]]:
    out: dict[str, list[_Rect]] = {}
    for sh, r1, c1, r2, c2 in blank_rects:
        out.setdefault(sh, []).append((r1, c1, r2, c2))
    return out


def estimate_static_edges_from_workbook(
    wb_formulas: fastpyxl.Workbook,
    target_roots: list[tuple[str, str]],
    *,
    normalizer: FormulaNormalizer,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    sheet_bounds: SheetBounds,
    get_ws_f: Callable[[str], Worksheet],
    ensure_sheet_bounds: Callable[[str], None],
    max_depth: int,
    expand_ranges: bool,
    max_range_cells: int,
    max_edges: int | None,
    blank_rects: tuple[BlankRangeRect, ...],
    formula_override_map: Mapping[str, str],
    lookup_index_resolver: LookupIndexResolver | None = None,
    collect_diagnostics: bool = True,
    top_n: int = 5,
) -> EdgeBudgetReport:
    """Run a fast static reachability edge count on an already-loaded workbook.

    Matches `create_dependency_graph`'s rebuilt `edge_count()` on static graphs
    by excluding unknown-sheet targets, `blank_ranges` cells, and frontier
    outbound edges at `depth >= max_depth` whose precedents are never
    materialized as nodes.
    """
    valid_sheets = set(wb_formulas.sheetnames)
    overrides_by_sheet = (
        _group_overrides_by_sheet(formula_override_map) if formula_override_map else {}
    )
    blanks_by_sheet = _group_blanks_by_sheet(blank_rects) if blank_rects else {}
    sheet_indexes: dict[str, _SheetFormulaIndex] = {}

    def _get_index(sheet: str) -> _SheetFormulaIndex:
        idx = sheet_indexes.get(sheet)
        if idx is None:
            idx = _SheetFormulaIndex(
                get_ws_f(sheet),
                sheet=sheet,
                blank_rects=blank_rects,
                overrides_for_sheet=overrides_by_sheet.get(sheet),
            )
            sheet_indexes[sheet] = idx
        return idx

    if lookup_index_resolver is None:
        ast_cache: dict[str, AstNode | None] = {}

        def _get_cell_ast(addr: str) -> AstNode | None:
            if addr in ast_cache:
                return ast_cache[addr]
            try:
                sh, cell_a1 = parse_address(addr)
            except ValueError:
                ast_cache[addr] = None
                return None
            if sh not in valid_sheets:
                ast_cache[addr] = None
                return None
            col_s, row_i = fastpyxl.utils.cell.coordinate_from_string(cell_a1)
            coord = (int(row_i), fastpyxl.utils.cell.column_index_from_string(col_s))
            idx = _get_index(sh)
            if coord in idx.array_coords:
                ast_cache[addr] = None
                return None
            formula = idx.by_coord.get(coord)
            if formula is None:
                ast_cache[addr] = None
                return None
            ast = parse_preserving_axes_optional(
                formula,
                anchor=CellKey(addr),
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
                name_state=normalizer.name_state,
            )
            ast_cache[addr] = ast
            return ast

        def _is_formula_cell(addr: str) -> bool:
            try:
                sh, cell_a1 = parse_address(addr)
            except ValueError:
                return False
            if sh not in valid_sheets:
                return False
            col_s, row_i = fastpyxl.utils.cell.coordinate_from_string(cell_a1)
            coord = (int(row_i), fastpyxl.utils.cell.column_index_from_string(col_s))
            return coord in _get_index(sh).by_coord

        resolved_lookup_resolver = LookupIndexResolver(
            get_cell_ast=_get_cell_ast,
            is_formula_cell=_is_formula_cell,
            normalizer=normalizer,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            max_range_cells=max_range_cells,
            blank_rects=blank_rects or None,
        )
    else:
        resolved_lookup_resolver = lookup_index_resolver

    def _run_pass(*, with_diagnostics: bool) -> EdgeBudgetReport:
        visited_formulas: set[tuple[str, int, int]] = set()
        scanned_rects: set[tuple[str, int, int, int, int]] = set()
        queue: deque[tuple[str, int, int, int]] = deque()
        reached_points_by_sheet: dict[str, set[tuple[int, int]]] = {}
        reached_points_total = 0
        reached_rects_by_sheet: dict[str, list[_Rect]] = {}
        reached_rects_seen: set[tuple[str, int, int, int, int]] = set()

        def _record_reached_point(sh: str, pt: tuple[int, int]) -> None:
            nonlocal reached_points_total
            if reached_points_total >= _MAX_REACHED_POINTS:
                return
            pts_set = reached_points_by_sheet.setdefault(sh, set())
            if pt not in pts_set:
                pts_set.add(pt)
                reached_points_total += 1

        def _record_reached_rect(sh: str, rect: _Rect) -> None:
            if len(reached_rects_seen) >= _MAX_TRACKED_BUCKETS:
                return
            rkey = (sh, rect[0], rect[1], rect[2], rect[3])
            if rkey not in reached_rects_seen:
                reached_rects_seen.add(rkey)
                reached_rects_by_sheet.setdefault(sh, []).append(rect)

        if max_depth >= 0:
            for sh, a1 in target_roots:
                if sh not in valid_sheets:
                    continue
                col_s, row_i = fastpyxl.utils.cell.coordinate_from_string(a1)
                col_i = fastpyxl.utils.cell.column_index_from_string(col_s)
                row_num = int(row_i)
                if blank_rects and cell_in_blank_ranges(sh, row_num, col_i, blank_rects):
                    continue
                _record_reached_point(sh, (row_num, col_i))
                idx = _get_index(sh)
                if (row_num, col_i) not in idx.by_coord:
                    continue
                coord = (sh, row_num, col_i)
                if coord in visited_formulas:
                    continue
                visited_formulas.add(coord)
                queue.append((sh, row_num, col_i, 0))

        estimated_direct_edges = 0
        estimated_range_edges = 0
        estimated_expanded_edges = 0
        scanned_formulas = 0
        exceeded = False
        truncated = False
        acc = _DiagnosticAccumulator() if with_diagnostics else None
        analysis_cache: dict[
            tuple[str, str, bool] | tuple[str, str, int, int, bool],
            _StaticFormulaAnalysis,
        ] = {}

        while queue:
            sheet, row_num, col_num, depth = queue.popleft()
            if depth > max_depth:
                continue
            sheet_idx = _get_index(sheet)
            formula_str = sheet_idx.by_coord[(row_num, col_num)]
            is_array_formula = (row_num, col_num) in sheet_idx.array_coords
            is_pos_sensitive = "LOOKUP(" in formula_str.upper() and bool(
                _POS_SENSITIVE_LOOKUP_RE.search(formula_str)
            )
            cache_key: tuple[str, str, bool] | tuple[str, str, int, int, bool] = (
                (formula_str, sheet, row_num, col_num, is_array_formula)
                if is_pos_sensitive
                else (formula_str, sheet, is_array_formula)
            )
            analysis = analysis_cache.get(cache_key)
            if analysis is None:
                current_a1 = f"{fastpyxl.utils.cell.get_column_letter(col_num)}{row_num}"
                analysis = _analyze_formula_static(
                    formula_str,
                    sheet,
                    current_a1=current_a1,
                    is_array_formula=is_array_formula,
                    normalizer=normalizer,
                    named_ranges=named_ranges,
                    named_range_ranges=named_range_ranges,
                    sheet_bounds=sheet_bounds,
                    ensure_sheet_bounds=ensure_sheet_bounds,
                    expand_ranges=expand_ranges,
                    max_range_cells=max_range_cells,
                    valid_sheets=valid_sheets,
                    blanks_by_sheet=blanks_by_sheet,
                    collect_ranges=with_diagnostics,
                    lookup_index_resolver=resolved_lookup_resolver,
                )
                if len(analysis_cache) < _MAX_ANALYSIS_CACHE:
                    analysis_cache[cache_key] = analysis

            if depth < max_depth:
                n_direct = analysis.direct_edge_count
                n_range = analysis.range_edge_count
                n_expanded = analysis.expanded_edge_count
                formula_range_contribs: Iterable[tuple[str, int]] = analysis.range_contribs
            else:
                # Frontier formula (`depth == max_depth`): only edges to nodes
                # materialized at `<= max_depth` survive `rebuild_adjacency()`.
                n_direct = 0
                n_range = 0
                n_expanded = 0
                frontier_contribs: list[tuple[str, int]] = []
                for dep_sh in analysis.rects_by_sheet.keys() | analysis.points_by_sheet.keys():
                    if dep_sh not in valid_sheets:
                        continue
                    src_rects = analysis.rects_by_sheet.get(dep_sh, [])
                    src_pts = analysis.points_by_sheet.get(dep_sh, set())
                    r_rects = reached_rects_by_sheet.get(dep_sh, [])
                    r_pts = reached_points_by_sheet.get(dep_sh, set())
                    sh_blanks = blanks_by_sheet.get(dep_sh)
                    d_cnt, r_cnt, e_cnt = _sheet_frontier_edge_counts(
                        src_rects, src_pts, r_rects, r_pts, sh_blanks
                    )
                    if analysis.uses_fallback:
                        n_direct += e_cnt
                        n_expanded += e_cnt
                    else:
                        n_direct += d_cnt
                        n_range += r_cnt
                        n_expanded += e_cnt
                        if acc is not None and r_cnt > 0:
                            for rect in src_rects:
                                eff = _sheet_frontier_cell_count(
                                    [rect], set(), r_rects, r_pts, sh_blanks
                                )
                                if eff > 0:
                                    r1, c1, r2, c2 = rect
                                    label = format_range_key(
                                        dep_sh,
                                        f"{fastpyxl.utils.cell.get_column_letter(c1)}{r1}",
                                        f"{fastpyxl.utils.cell.get_column_letter(c2)}{r2}",
                                    )
                                    frontier_contribs.append((label, eff))
                formula_range_contribs = frontier_contribs

            n_edges = n_direct + n_range
            estimated_direct_edges += n_direct
            estimated_range_edges += n_range
            estimated_expanded_edges += n_expanded
            estimated_edges = estimated_direct_edges + estimated_range_edges
            scanned_formulas += 1
            if acc is not None and n_edges > 0:
                a1 = f"{fastpyxl.utils.cell.get_column_letter(col_num)}{row_num}"
                cell_key = format_key(sheet, a1)
                acc.record(
                    sheet=sheet,
                    cell_key=cell_key,
                    formula=formula_str,
                    n_edges=n_edges,
                    n_expanded_edges=n_expanded,
                    largest_range_ref=analysis.largest_range_ref,
                    largest_range_cells=analysis.largest_range_cells,
                    largest_range_shape=analysis.largest_range_shape,
                    range_contribs=formula_range_contribs,
                )

            if max_edges is not None and estimated_edges > max_edges:
                exceeded = True
                has_more = bool(queue)
                if not has_more and depth < max_depth:
                    for dep_sh, pts in analysis.points_by_sheet.items():
                        if dep_sh not in valid_sheets:
                            continue
                        dep_idx = _get_index(dep_sh)
                        if any(
                            pt in dep_idx.by_coord
                            and (dep_sh, pt[0], pt[1]) not in visited_formulas
                            for pt in pts
                        ):
                            has_more = True
                            break
                    if not has_more:
                        for dep_sh, rects in analysis.rects_by_sheet.items():
                            if dep_sh not in valid_sheets:
                                continue
                            dep_idx = _get_index(dep_sh)
                            for r1, c1, r2, c2 in rects:
                                if any(
                                    (dep_sh, r, c) not in visited_formulas
                                    for r, c in dep_idx.iter_formulas_in_rect(r1, c1, r2, c2)
                                ):
                                    has_more = True
                                    break
                            if has_more:
                                break
                truncated = has_more
                break

            next_depth = depth + 1
            if next_depth > max_depth:
                continue

            for dep_sh, pts in analysis.points_by_sheet.items():
                if dep_sh not in valid_sheets:
                    continue
                dep_blanks = blanks_by_sheet.get(dep_sh)
                dep_idx = _get_index(dep_sh)
                for r, c in pts:
                    if dep_blanks and any(
                        br1 <= r <= br2 and bc1 <= c <= bc2 for br1, bc1, br2, bc2 in dep_blanks
                    ):
                        continue
                    _record_reached_point(dep_sh, (r, c))
                    if (r, c) not in dep_idx.by_coord:
                        continue
                    coord = (dep_sh, r, c)
                    if coord not in visited_formulas:
                        visited_formulas.add(coord)
                        queue.append((dep_sh, r, c, next_depth))

            for dep_sh, rects in analysis.rects_by_sheet.items():
                if dep_sh not in valid_sheets:
                    continue
                dep_idx = _get_index(dep_sh)
                for r1, c1, r2, c2 in rects:
                    _record_reached_rect(dep_sh, (r1, c1, r2, c2))
                    rkey = (dep_sh, r1, c1, r2, c2)
                    if rkey in scanned_rects:
                        continue
                    scanned_rects.add(rkey)
                    for r, c in dep_idx.iter_formulas_in_rect(r1, c1, r2, c2):
                        coord = (dep_sh, r, c)
                        if coord not in visited_formulas:
                            visited_formulas.add(coord)
                            queue.append((dep_sh, r, c, next_depth))

        estimated_edges = estimated_direct_edges + estimated_range_edges
        if acc is None:
            return EdgeBudgetReport(
                estimated_edges=estimated_edges,
                max_edges=max_edges,
                exceeded=exceeded,
                truncated=truncated,
                phase="precheck",
                scanned_formulas=scanned_formulas,
                queued_formulas=len(queue),
                top_sheets=(),
                top_patterns=(),
                top_ranges=(),
                estimated_direct_edges=estimated_direct_edges,
                estimated_range_edges=estimated_range_edges,
                estimated_expanded_edges=estimated_expanded_edges,
            )

        top_sheets, top_patterns, top_ranges = acc.finalize(top_n=top_n)
        return EdgeBudgetReport(
            estimated_edges=estimated_edges,
            max_edges=max_edges,
            exceeded=exceeded,
            truncated=truncated,
            phase="precheck",
            scanned_formulas=scanned_formulas,
            queued_formulas=len(queue),
            top_sheets=top_sheets,
            top_patterns=top_patterns,
            top_ranges=top_ranges,
            estimated_direct_edges=estimated_direct_edges,
            estimated_range_edges=estimated_range_edges,
            estimated_expanded_edges=estimated_expanded_edges,
        )

    result = _run_pass(with_diagnostics=collect_diagnostics)
    if result.exceeded and not collect_diagnostics:
        # Collect bounded diagnostics only on the abort path, reusing the same sheet indexes.
        return _run_pass(with_diagnostics=True)
    return result


def _ranges_in_formula_text(
    formula_str: str,
    current_sheet: str,
    *,
    normalizer: FormulaNormalizer,
    sheet_bounds: SheetBounds,
    ensure_sheet_bounds: Callable[[str], None],
    expand_ranges: bool,
    max_range_cells: int,
) -> tuple[str | None, int, list[tuple[str, int]]]:
    """Return `(largest_ref, largest_cells, range_contribs)` including ranges inside dynamic refs."""
    f = (
        normalizer._compute(formula_str, current_sheet)
        if _needs_normalization(formula_str, normalizer)
        else formula_str
    )
    upper = f.upper()
    masked = f
    if "ROW" in upper or "COL" in upper or "SHEET" in upper or "AREA" in upper:
        masked = mask_ref_only_function_calls(masked)
    if '"' in masked:
        masked = mask_string_literals(masked)

    best_ref: str | None = None
    best_cells = 0
    contribs: list[tuple[str, int]] = []

    if expand_ranges and ":" in masked:
        for start, end, _span in _scan_range_refs_with_spans(masked):
            sheet = start.sheet if start.sheet is not None else current_sheet
            ensure_sheet_bounds(sheet)
            if start.range_kind == "whole_column":
                rng = resolve_whole_column_span(sheet, start.column, end.column, sheet_bounds)
                r1, c1, r2, c2 = rng.start_row, rng.start_col, rng.end_row, rng.end_col
            elif start.range_kind == "whole_row":
                rng = resolve_whole_row_span(sheet, start.row, end.row, sheet_bounds)
                r1, c1, r2, c2 = rng.start_row, rng.start_col, rng.end_row, rng.end_col
            else:
                sc = fastpyxl.utils.cell.column_index_from_string(start.column)
                ec = fastpyxl.utils.cell.column_index_from_string(end.column)
                r1, r2 = min(start.row, end.row), max(start.row, end.row)
                c1, c2 = min(sc, ec), max(sc, ec)
            area = (r2 - r1 + 1) * (c2 - c1 + 1)
            if area > max_range_cells and start.range_kind == "cell":
                continue
            start_a1 = f"{fastpyxl.utils.cell.get_column_letter(c1)}{r1}"
            end_a1 = f"{fastpyxl.utils.cell.get_column_letter(c2)}{r2}"
            label = format_range_key(sheet, start_a1, end_a1)
            contribs.append((label, area))
            if area > best_cells:
                best_ref = label
                best_cells = area
    return best_ref, best_cells, contribs


@dataclass(slots=True)
class _StreamingGroup:
    sheet: str
    sample_cell: str
    sample_formula: str
    formula_count: int
    total_edges: int
    max_edges_per_formula: int
    total_expanded_edges: int


def _node_expanded_edge_count(
    direct_deps: Iterable[str] | None,
    range_deps: Iterable[RangeKey] | None,
    blanks_by_sheet: Mapping[str, list[_Rect]],
) -> int:
    """Compute unique expanded logical cell-to-cell edges for one staging node."""
    if not range_deps:
        return sum(1 for _ in direct_deps) if direct_deps else 0
    rects_by_sheet: dict[str, list[_Rect]] = {}
    for rk in range_deps:
        rect = range_key_to_rect(rk)
        rects_by_sheet.setdefault(rect.sheet, []).append(
            (rect.start_row, rect.start_col, rect.end_row, rect.end_col)
        )
    points_by_sheet: dict[str, set[tuple[int, int]]] = {}
    if direct_deps:
        for dk in direct_deps:
            d_sheet, d_a1 = parse_address(dk)
            d_col_s, d_row = fastpyxl.utils.cell.coordinate_from_string(d_a1)
            points_by_sheet.setdefault(d_sheet, set()).add(
                (int(d_row), fastpyxl.utils.cell.column_index_from_string(d_col_s))
            )
    total = 0
    for sh in rects_by_sheet.keys() | points_by_sheet.keys():
        total += _sheet_unique_cell_count(
            rects_by_sheet.get(sh, []),
            points_by_sheet.get(sh, set()),
            blanks_by_sheet.get(sh),
        )
    return total


def _rect_members_in_set(
    rect: ExcelRange,
    allowed: set[str] | frozenset[str],
) -> set[str]:
    """Return canonical cell keys inside `rect` that belong to `allowed`."""
    found: set[str] = set()
    rect_sheet = rect.sheet
    area = (rect.end_row - rect.start_row + 1) * (rect.end_col - rect.start_col + 1)
    if len(allowed) < area:
        for cand in allowed:
            c_sheet, c_a1 = parse_address(cand)
            if c_sheet != rect_sheet:
                continue
            c_col_s, c_row = fastpyxl.utils.cell.coordinate_from_string(c_a1)
            c_row_i = int(c_row)
            if not (rect.start_row <= c_row_i <= rect.end_row):
                continue
            c_col_i = fastpyxl.utils.cell.column_index_from_string(c_col_s)
            if rect.start_col <= c_col_i <= rect.end_col:
                found.add(cand)
    else:
        for rr in range(rect.start_row, rect.end_row + 1):
            for cc in range(rect.start_col, rect.end_col + 1):
                mk = format_key(
                    rect_sheet,
                    f"{fastpyxl.utils.cell.get_column_letter(cc)}{rr}",
                )
                if mk in allowed:
                    found.add(mk)
    return found


def build_streaming_budget_report(
    *,
    graph: DependencyGraph,
    overflow_sheet: str,
    overflow_a1: str,
    overflow_formula: str,
    overflow_direct_edges: int,
    overflow_range_edges: int,
    overflow_expanded_edges: int,
    total_direct_edges: int,
    total_range_edges: int,
    max_edges: int,
    queued_cells: int,
    normalizer: FormulaNormalizer,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    sheet_bounds: SheetBounds,
    ensure_sheet_bounds: Callable[[str], None],
    expand_ranges: bool,
    max_range_cells: int,
    overflow_formula_ast: AstNode | None = None,
    overflow_ranges: Iterable[tuple[RangeKey, ExcelRange]] = (),
    overflow_at_frontier: bool = False,
    frontier_range_nodes: set[str] | frozenset[str] = frozenset(),
    materialized_or_queued: set[str] | frozenset[str] | None = None,
    blank_rects: tuple[BlankRangeRect, ...] = (),
    top_n: int = 5,
) -> EdgeBudgetReport:
    """Build an `EdgeBudgetReport` when the streaming BFS guard trips.

    Groups formula nodes by their interned `formula_ast` when available so
    copied formulas remain grouped even when `store_raw_formula=False`, and
    only parses range diagnostics once per distinct group.
    """
    del named_ranges, named_range_ranges  # kept for call-site clarity / future use
    blanks_by_sheet = _group_blanks_by_sheet(blank_rects) if blank_rects else {}
    sheet_edges: dict[str, int] = {}
    sheet_expanded_edges: dict[str, int] = {}
    sheet_formulas: dict[str, int] = {}
    groups: dict[tuple[str, str, object], _StreamingGroup] = {}
    range_acc = _DiagnosticAccumulator()
    scanned_formulas = 0
    overflow_key = format_key(overflow_sheet, overflow_a1)

    def _add_node(
        *,
        sheet: str,
        cell_key: str,
        n_edges: int,
        n_expanded_edges: int,
        formula_ast: AstNode | None,
        get_formula: Callable[[], str],
    ) -> None:
        sheet_edges[sheet] = sheet_edges.get(sheet, 0) + n_edges
        sheet_expanded_edges[sheet] = sheet_expanded_edges.get(sheet, 0) + n_expanded_edges
        sheet_formulas[sheet] = sheet_formulas.get(sheet, 0) + 1

        if formula_ast is not None:
            gkey: tuple[str, str, object] = (sheet, "ast", id(formula_ast))
            grp = groups.get(gkey)
            if grp is None:
                groups[gkey] = _StreamingGroup(
                    sheet=sheet,
                    sample_cell=cell_key,
                    sample_formula=get_formula(),
                    formula_count=1,
                    total_edges=n_edges,
                    max_edges_per_formula=n_edges,
                    total_expanded_edges=n_expanded_edges,
                )
            else:
                grp.formula_count += 1
                grp.total_edges += n_edges
                grp.total_expanded_edges += n_expanded_edges
                if n_edges > grp.max_edges_per_formula:
                    grp.max_edges_per_formula = n_edges
                    grp.sample_cell = cell_key
                    grp.sample_formula = get_formula()
        else:
            formula_text = get_formula()
            gkey = (sheet, "sig", _formula_pattern_signature(formula_text))
            grp = groups.get(gkey)
            if grp is None:
                groups[gkey] = _StreamingGroup(
                    sheet=sheet,
                    sample_cell=cell_key,
                    sample_formula=formula_text,
                    formula_count=1,
                    total_edges=n_edges,
                    max_edges_per_formula=n_edges,
                    total_expanded_edges=n_expanded_edges,
                )
            else:
                grp.formula_count += 1
                grp.total_edges += n_edges
                grp.total_expanded_edges += n_expanded_edges
                if n_edges > grp.max_edges_per_formula:
                    grp.max_edges_per_formula = n_edges
                    grp.sample_cell = cell_key
                    grp.sample_formula = formula_text

        if len(groups) > _MAX_TRACKED_BUCKETS:
            keep = sorted(
                groups.items(),
                key=lambda kv: (
                    -kv[1].total_edges,
                    -kv[1].total_expanded_edges,
                    -kv[1].formula_count,
                ),
            )[:_PRUNE_TO_BUCKETS]
            groups.clear()
            groups.update(keep)

    def _record_stored_range(
        rk: RangeKey,
        rect: ExcelRange,
        sample_cell: str,
        *,
        eff_cells: int | None = None,
    ) -> None:
        if eff_cells is None:
            r_tuple = (rect.start_row, rect.start_col, rect.end_row, rect.end_col)
            sh_blanks = blanks_by_sheet.get(rect.sheet)
            eff_cells = (
                _sheet_unique_cell_count([r_tuple], set(), sh_blanks)
                if sh_blanks
                else (rect.end_row - rect.start_row + 1) * (rect.end_col - rect.start_col + 1)
            )
        range_acc.record_ranges([(str(rk), eff_cells)], sample_cell=sample_cell, occurrences=1)

    for key, node in graph._nodes.items():
        if key == overflow_key:
            continue
        direct_deps = graph._edges.get(key)
        range_deps = graph._range_edges.get(key)
        n_direct = len(direct_deps) if direct_deps else 0
        n_range = len(range_deps) if range_deps else 0
        n_node_edges = n_direct + n_range
        if n_node_edges <= 0:
            continue
        scanned_formulas += 1
        if range_deps and key in frontier_range_nodes and materialized_or_queued is not None:
            expanded_cells: set[str] = set(direct_deps) if direct_deps else set()
            for rk in range_deps:
                rect = range_key_to_rect(rk)
                members = _rect_members_in_set(rect, materialized_or_queued)
                expanded_cells.update(members)
                _record_stored_range(rk, rect, key, eff_cells=len(members))
            n_node_expanded = len(expanded_cells)
        else:
            n_node_expanded = _node_expanded_edge_count(direct_deps, range_deps, blanks_by_sheet)
            if range_deps:
                for rk in range_deps:
                    _record_stored_range(rk, range_key_to_rect(rk), key)
        node_sheet = node.sheet if node.sheet is not None else parse_address(key)[0]
        _add_node(
            sheet=node_sheet,
            cell_key=key,
            n_edges=n_node_edges,
            n_expanded_edges=n_node_expanded,
            formula_ast=node.formula_ast,
            get_formula=lambda n=node: n.formula or n.normalized_formula or "",
        )

    scanned_formulas += 1
    overflow_edge_count = overflow_direct_edges + overflow_range_edges
    for rk, rect in overflow_ranges:
        if overflow_at_frontier and materialized_or_queued is not None:
            eff_ov = len(_rect_members_in_set(rect, materialized_or_queued))
            _record_stored_range(rk, rect, overflow_key, eff_cells=eff_ov)
        else:
            _record_stored_range(rk, rect, overflow_key)
    _add_node(
        sheet=overflow_sheet,
        cell_key=overflow_key,
        n_edges=overflow_edge_count,
        n_expanded_edges=overflow_expanded_edges,
        formula_ast=overflow_formula_ast,
        get_formula=lambda: overflow_formula,
    )

    total_edges = total_direct_edges + total_range_edges
    total_expanded_edges = sum(sheet_expanded_edges.values())

    top_sheets = tuple(
        sorted(
            (
                SheetEdgeContribution(
                    sheet=sh,
                    estimated_edges=edges,
                    formula_cells=sheet_formulas[sh],
                    estimated_expanded_edges=sheet_expanded_edges.get(sh, 0),
                )
                for sh, edges in sheet_edges.items()
            ),
            key=lambda item: (
                -item.estimated_edges,
                -item.estimated_expanded_edges,
                -item.formula_cells,
                item.sheet,
            ),
        )[:top_n]
    )

    # Extract largest-range annotation once per distinct group (not once per node).
    pattern_items: list[FormulaPatternContribution] = []
    for grp in sorted(
        groups.values(),
        key=lambda g: (-g.total_edges, -g.total_expanded_edges, -g.formula_count, g.sample_cell),
    ):
        if grp.sample_formula.startswith("="):
            best_ref, best_cells, _contribs = _ranges_in_formula_text(
                grp.sample_formula,
                grp.sheet,
                normalizer=normalizer,
                sheet_bounds=sheet_bounds,
                ensure_sheet_bounds=ensure_sheet_bounds,
                expand_ranges=expand_ranges,
                max_range_cells=max_range_cells,
            )
        else:
            best_ref, best_cells = None, 0

        pattern_items.append(
            FormulaPatternContribution(
                sheet=grp.sheet,
                sample_cell=grp.sample_cell,
                sample_formula=_truncate_formula(grp.sample_formula),
                largest_range_ref=best_ref,
                largest_range_cells=best_cells,
                formula_count=grp.formula_count,
                total_edges=grp.total_edges,
                max_edges_per_formula=grp.max_edges_per_formula,
                total_expanded_edges=grp.total_expanded_edges,
            )
        )

    top_patterns = tuple(
        sorted(
            pattern_items,
            key=lambda item: (
                -item.total_edges,
                -item.total_expanded_edges,
                -item.largest_range_cells,
                -item.formula_count,
                item.sample_cell,
            ),
        )[:top_n]
    )
    _, _, top_ranges = range_acc.finalize(top_n=top_n)

    return EdgeBudgetReport(
        estimated_edges=total_edges,
        max_edges=max_edges,
        exceeded=True,
        truncated=queued_cells > 0,
        phase="build",
        scanned_formulas=scanned_formulas,
        queued_formulas=queued_cells,
        top_sheets=top_sheets,
        top_patterns=top_patterns,
        top_ranges=top_ranges,
        estimated_direct_edges=total_direct_edges,
        estimated_range_edges=total_range_edges,
        estimated_expanded_edges=total_expanded_edges,
    )


def estimate_dependency_graph_edges(
    workbook: Path | str | fastpyxl.Workbook,
    targets: Iterable[str],
    *,
    max_depth: int = 50,
    expand_ranges: bool = True,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
    max_edges: int | None = None,
    blank_ranges: Iterable[str] | None = None,
    formula_overrides: Mapping[str, str] | None = None,
    top_n: int = 5,
) -> EdgeBudgetReport:
    """Estimate static dependency edges reachable from `targets` without building a graph.

    Walks formula cells reachable from `targets` via static references and
    computes both **stored** compact edge counts (`estimated_edges ==
    estimated_direct_edges + estimated_range_edges`, matching
    `DependencyGraph.edge_count()`) and **expanded logical** cell-to-cell edge
    counts (`estimated_expanded_edges`, matching
    `DependencyGraph.expanded_edge_count()`) without expanding ranges into cell
    lists or allocating graph edges. Matches the rebuilt graph for static
    workbooks under `max_depth` and `blank_ranges`. Dynamic references
    (`OFFSET`, `INDIRECT`, `INDEX`, including literal-argument forms) are masked
    during static estimation so the returned counts are conservative static
    lower bounds on the materialized graph; those edges are enforced by the
    streaming guard during `create_dependency_graph`.

    Like `list_dynamic_ref_constraint_candidates`, this helper accepts either a
    workbook path or an already-loaded formula-mode `fastpyxl.Workbook` because
    it never needs Excel's cached formula values (`keep_formula_cache=True`).

    Args:
        workbook: Path to an `.xlsx`/`.xlsm` workbook, or an already-loaded
            `fastpyxl.Workbook`.
        targets: Target cells, ranges, or defined names (same grammar as
            `create_dependency_graph`).
        max_depth: Maximum traversal depth from `targets`.
        expand_ranges: Whether static range references are recorded as compact
            range edges.
        max_range_cells: Per-range expansion cap matching `create_dependency_graph`.
        max_edges: Optional early-stop stored-edge budget. When set, scanning
            stops as soon as `estimated_edges` exceeds `max_edges` and
            `report.exceeded` is True.
        blank_ranges: Optional blank-range rectangles matching
            `create_dependency_graph`.
        formula_overrides: Optional canonical-key -> formula text overrides.
        top_n: Maximum number of top sheets, formula patterns, and ranges to include.

    Returns:
        An `EdgeBudgetReport` summarizing the static stored and expanded edge
        estimates and the highest-contributing worksheets, formula/range
        patterns, and static range references.
    """
    validate_max_edges(max_edges)
    blank_rects = normalize_blank_range_specs(blank_ranges)
    formula_override_map = (
        {normalize_key(k): v for k, v in formula_overrides.items()} if formula_overrides else {}
    )

    if isinstance(workbook, fastpyxl.Workbook):
        wb_formulas = workbook
        owns_wb = False
    elif isinstance(workbook, (str, Path)):
        path = Path(workbook)
        keep_vba = path.suffix.lower() == ".xlsm"
        wb_formulas = fastpyxl.load_workbook(path, data_only=False, keep_vba=keep_vba)
        owns_wb = True
    else:
        raise TypeError(
            "estimate_dependency_graph_edges requires a path, path-like string, or "
            f"fastpyxl.Workbook; got {type(workbook).__name__}."
        )

    try:
        sheet_bounds = _sheet_bounds_from_workbook(wb_formulas)
        named_range_maps = build_named_range_map(wb_formulas)
        named_ranges = named_range_maps.cell_map
        named_range_ranges = named_range_maps.range_map
        normalizer = FormulaNormalizer(named_ranges, named_range_ranges)
        ws_cache: dict[str, Worksheet] = {}

        def _get_ws_f(sheet: str) -> Worksheet:
            ws = ws_cache.get(sheet)
            if ws is None:
                ws = wb_formulas[sheet]
                ws_cache[sheet] = ws
                max_row = getattr(ws, "max_row", None) or 1
                max_col = getattr(ws, "max_column", None) or 1
                sheet_bounds[sheet] = (max(1, max_row), max(1, max_col))
            return ws

        def _ensure_sheet_bounds(sheet: str) -> None:
            if sheet not in sheet_bounds:
                _get_ws_f(sheet)

        target_roots = expand_targets_to_roots(
            targets,
            sheetnames=list(wb_formulas.sheetnames),
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            max_range_cells=max_range_cells,
        )
        return estimate_static_edges_from_workbook(
            wb_formulas,
            target_roots,
            normalizer=normalizer,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            sheet_bounds=sheet_bounds,
            get_ws_f=_get_ws_f,
            ensure_sheet_bounds=_ensure_sheet_bounds,
            max_depth=max_depth,
            expand_ranges=expand_ranges,
            max_range_cells=max_range_cells,
            max_edges=max_edges,
            blank_rects=blank_rects,
            formula_override_map=formula_override_map,
            collect_diagnostics=True,
            top_n=top_n,
        )
    finally:
        if owns_wb:
            wb_formulas.close()
