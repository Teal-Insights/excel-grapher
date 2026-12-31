"""Lazy pure-Python geometric spatial index for compact range edges.

Maps between static `ExcelRange` rectangles and materialized `CellKey` nodes
without materializing `range -> cell` edges. Forward (`range -> member cells`)
and reverse (`cell -> containing ranges`) sub-indices are constructed
independently on first use so forward-only traversals (`cycle_report`,
`evaluation_order`) never pay to build the reverse containment index.
"""

from __future__ import annotations

import array
from bisect import bisect_left, bisect_right
from collections.abc import Callable, Iterator, Mapping, Sequence
from functools import lru_cache
from typing import TYPE_CHECKING

from fastpyxl.utils.cell import column_index_from_string, get_column_letter

from excel_grapher.core.address_keys import (
    CellKey,
    RangeKey,
    a1_row_col,
    format_key,
    parse_address,
    parse_node_key,
    split_address_on_colon,
)
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.blank_ranges import BlankRangeRect, cell_in_blank_ranges
from excel_grapher.grapher.node import NodeKey

if TYPE_CHECKING:
    from excel_grapher.grapher.node import Node

_AxisBucket = tuple[array.array[int], array.array[int]]
_Interval1DBucket = tuple[array.array[int], array.array[int], array.array[int], array.array[int]]
_Interval2DBucket = tuple[
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
]


def parse_cell_key_coords(key: str) -> tuple[str, int, int] | None:
    """Parse a canonical cell key into `(sheet, row, col)` (1-based), or `None`."""
    if "'" not in key:
        bang = key.find("!")
        if bang == -1:
            return None
        coords = a1_row_col(key[bang + 1 :])
        if coords is None:
            return None
        return key[:bang], coords[0], coords[1]
    try:
        sheet, cell = parse_address(key)
    except ValueError:
        return None
    coords = a1_row_col(cell)
    if coords is None:
        return None
    return sheet, coords[0], coords[1]


def range_key_to_rect(range_key: RangeKey) -> ExcelRange:
    """Convert a canonical `RangeKey` into an `ExcelRange`."""
    parts = split_address_on_colon(range_key)
    if parts is None:
        raise ValueError(f"RangeKey requires a colon range: {range_key!r}")
    start_raw, end_raw = parts
    sheet, start_coord = parse_address(start_raw)
    if "!" in end_raw or end_raw.startswith("'"):
        end_sheet, end_coord = parse_address(end_raw)
        if end_sheet != sheet:
            raise ValueError(f"Range endpoints must share the same sheet: {range_key!r}")
    else:
        end_coord = end_raw
    start_rc = a1_row_col(start_coord)
    end_rc = a1_row_col(end_coord)
    if start_rc is None or end_rc is None:
        raise ValueError(f"Invalid A1 range coordinates: {range_key!r}")
    r1, c1 = start_rc
    r2, c2 = end_rc
    return ExcelRange(
        sheet=sheet,
        start_row=r1 if r1 <= r2 else r2,
        start_col=c1 if c1 <= c2 else c2,
        end_row=r2 if r1 <= r2 else r1,
        end_col=c2 if c1 <= c2 else c1,
    )


def parse_range_key_rect(range_key: str | RangeKey) -> tuple[CellKey | RangeKey, ExcelRange]:
    """Parse a cell or range address into `(canonical_key, ExcelRange)`.

    Raises:
        ValueError: If `range_key` is a union or not a valid cell/range address.
    """
    parsed = parse_node_key(range_key)
    if isinstance(parsed, CellKey):
        coords = parse_cell_key_coords(parsed)
        if coords is None:
            raise ValueError(f"Invalid cell key: {range_key!r}")
        sheet, row, col = coords
        return parsed, ExcelRange(
            sheet=sheet, start_row=row, start_col=col, end_row=row, end_col=col
        )
    if isinstance(parsed, RangeKey):
        return parsed, range_key_to_rect(parsed)
    raise ValueError(f"Expected single cell or rectangular range, got {range_key!r}")


def rects_and_cells_disjoint(
    rects: Sequence[ExcelRange],
    cell_coords: Sequence[tuple[str, int, int]],
    *,
    max_comparisons: int = 4096,
) -> bool:
    """Return whether `rects` are pairwise disjoint and contain none of `cell_coords`.

    Returns `False` conservatively when the pairwise/point comparison budget
    `max_comparisons` would be exceeded so callers can fall back to exact
    target-set union without quadratic blow-up on unusually large range lists.
    """
    kr = len(rects)
    if kr == 0:
        return True
    kd = len(cell_coords)
    if kr * (kr - 1) // 2 + kr * kd > max_comparisons:
        return False
    for i in range(kr):
        a = rects[i]
        a_sheet = a.sheet
        a_r1, a_r2 = a.start_row, a.end_row
        a_c1, a_c2 = a.start_col, a.end_col
        for j in range(i + 1, kr):
            b = rects[j]
            if (
                a_sheet == b.sheet
                and a_r1 <= b.end_row
                and b.start_row <= a_r2
                and a_c1 <= b.end_col
                and b.start_col <= a_c2
            ):
                return False
    for sheet, row, col in cell_coords:
        for rect in rects:
            if (
                rect.sheet == sheet
                and rect.start_row <= row <= rect.end_row
                and rect.start_col <= col <= rect.end_col
            ):
                return False
    return True


def _build_1d_interval_bucket(
    entries: list[tuple[int, int, int]],
) -> _Interval1DBucket:
    """Pack `(start, end, range_id)` entries sorted by `start` with prefix-max `end`."""
    entries.sort(key=lambda item: (item[0], item[1], item[2]))
    starts = array.array("I")
    ends = array.array("I")
    prefix_max = array.array("I")
    range_ids = array.array("I")
    running_max = 0
    for start, end, rid in entries:
        starts.append(start)
        ends.append(end)
        if end > running_max:
            running_max = end
        prefix_max.append(running_max)
        range_ids.append(rid)
    return starts, ends, prefix_max, range_ids


def _build_2d_interval_bucket(
    entries: list[tuple[int, int, int, int, int]],
) -> _Interval2DBucket:
    """Pack `(r1, r2, c1, c2, range_id)` entries sorted by `r1` with prefix-max `r2`."""
    entries.sort(key=lambda item: (item[0], item[1], item[2], item[3], item[4]))
    start_rows = array.array("I")
    end_rows = array.array("I")
    prefix_max_row = array.array("I")
    start_cols = array.array("I")
    end_cols = array.array("I")
    range_ids = array.array("I")
    running_max = 0
    for r1, r2, c1, c2, rid in entries:
        start_rows.append(r1)
        end_rows.append(r2)
        if r2 > running_max:
            running_max = r2
        prefix_max_row.append(running_max)
        start_cols.append(c1)
        end_cols.append(c2)
        range_ids.append(rid)
    return start_rows, end_rows, prefix_max_row, start_cols, end_cols, range_ids


class RangeSpatialIndex:
    """Independently lazy forward and reverse spatial index over cells and ranges.

    Forward lookups (`iter_member_cell_ids`, `member_cell_ids`, `member_keys`)
    build only the cell-grid sub-index (`by_col` / `by_row`). Reverse lookups
    (`containing_range_ids`, `containing_range_keys`, `has_containing_range`)
    build only the interval-containment sub-index (`col_intervals`,
    `row_intervals`, `rect_intervals`).
    """

    __slots__ = (
        "_cell_keys",
        "_cell_keys_supplier",
        "_cell_keys_stale",
        "_range_keys",
        "_range_rects",
        "_forward_built",
        "_reverse_built",
        "_by_col",
        "_by_row",
        "_sorted_cols",
        "_sorted_rows",
        "_col_intervals",
        "_row_intervals",
        "_rect_intervals",
    )

    def __init__(
        self,
        cell_keys: Sequence[NodeKey],
        range_keys: Sequence[RangeKey],
        range_rects: Sequence[ExcelRange],
        *,
        cell_keys_supplier: Callable[[], Sequence[NodeKey]] | None = None,
        defer_cell_keys: bool = False,
    ) -> None:
        self._cell_keys: Sequence[NodeKey] = cell_keys
        self._cell_keys_supplier: Callable[[], Sequence[NodeKey]] | None = cell_keys_supplier
        self._cell_keys_stale: bool = defer_cell_keys
        self._range_keys: Sequence[RangeKey] = range_keys
        self._range_rects: Sequence[ExcelRange] = range_rects
        self._forward_built: bool = False
        self._reverse_built: bool = False
        self._by_col: dict[str, dict[int, _AxisBucket]] = {}
        self._by_row: dict[str, dict[int, _AxisBucket]] = {}
        self._sorted_cols: dict[str, array.array[int]] = {}
        self._sorted_rows: dict[str, array.array[int]] = {}
        self._col_intervals: dict[str, dict[int, _Interval1DBucket]] = {}
        self._row_intervals: dict[str, dict[int, _Interval1DBucket]] = {}
        self._rect_intervals: dict[str, _Interval2DBucket] = {}

    @property
    def forward_built(self) -> bool:
        """Return whether the forward `range -> cells` sub-index has been built."""
        return self._forward_built

    @property
    def reverse_built(self) -> bool:
        """Return whether the reverse `cell -> ranges` sub-index has been built."""
        return self._reverse_built

    def build_forward(self) -> None:
        """Construct the forward cell-grid sub-index if not already built."""
        if self._forward_built:
            return
        if self._cell_keys_stale:
            if self._cell_keys_supplier is not None:
                self._cell_keys = self._cell_keys_supplier()
            self._cell_keys_stale = False
        raw_by_col: dict[str, dict[int, list[tuple[int, int]]]] = {}
        raw_by_row: dict[str, dict[int, list[tuple[int, int]]]] = {}
        for cid, key in enumerate(self._cell_keys):
            coords = parse_cell_key_coords(key)
            if coords is None:
                continue
            sheet, row, col = coords
            sheet_cols = raw_by_col.get(sheet)
            if sheet_cols is None:
                sheet_cols = {}
                raw_by_col[sheet] = sheet_cols
            col_entries = sheet_cols.get(col)
            if col_entries is None:
                sheet_cols[col] = [(row, cid)]
            else:
                col_entries.append((row, cid))

            sheet_rows = raw_by_row.get(sheet)
            if sheet_rows is None:
                sheet_rows = {}
                raw_by_row[sheet] = sheet_rows
            row_entries = sheet_rows.get(row)
            if row_entries is None:
                sheet_rows[row] = [(col, cid)]
            else:
                row_entries.append((col, cid))

        by_col: dict[str, dict[int, _AxisBucket]] = {}
        sorted_cols: dict[str, array.array[int]] = {}
        for sheet, cols_map in raw_by_col.items():
            packed_cols: dict[int, _AxisBucket] = {}
            for col, pairs in cols_map.items():
                pairs.sort()
                rows_arr = array.array("I", (r for r, _ in pairs))
                ids_arr = array.array("I", (cid for _, cid in pairs))
                packed_cols[col] = (rows_arr, ids_arr)
            by_col[sheet] = packed_cols
            sorted_cols[sheet] = array.array("I", sorted(cols_map))

        by_row: dict[str, dict[int, _AxisBucket]] = {}
        sorted_rows: dict[str, array.array[int]] = {}
        for sheet, rows_map in raw_by_row.items():
            packed_rows: dict[int, _AxisBucket] = {}
            for row, pairs in rows_map.items():
                pairs.sort()
                cols_arr = array.array("I", (c for c, _ in pairs))
                ids_arr = array.array("I", (cid for _, cid in pairs))
                packed_rows[row] = (cols_arr, ids_arr)
            by_row[sheet] = packed_rows
            sorted_rows[sheet] = array.array("I", sorted(rows_map))

        self._by_col = by_col
        self._by_row = by_row
        self._sorted_cols = sorted_cols
        self._sorted_rows = sorted_rows
        self._forward_built = True

    def build_reverse(self) -> None:
        """Construct the reverse containment sub-index if not already built."""
        if self._reverse_built:
            return
        raw_col: dict[str, dict[int, list[tuple[int, int, int]]]] = {}
        raw_row: dict[str, dict[int, list[tuple[int, int, int]]]] = {}
        raw_rect: dict[str, list[tuple[int, int, int, int, int]]] = {}

        for rid, rect in enumerate(self._range_rects):
            sheet = rect.sheet
            r1 = rect.start_row
            r2 = rect.end_row
            c1 = rect.start_col
            c2 = rect.end_col
            if c1 == c2:
                raw_col.setdefault(sheet, {}).setdefault(c1, []).append((r1, r2, rid))
            elif r1 == r2:
                raw_row.setdefault(sheet, {}).setdefault(r1, []).append((c1, c2, rid))
            else:
                raw_rect.setdefault(sheet, []).append((r1, r2, c1, c2, rid))

        self._col_intervals = {
            sheet: {col: _build_1d_interval_bucket(entries) for col, entries in cols.items()}
            for sheet, cols in raw_col.items()
        }
        self._row_intervals = {
            sheet: {row: _build_1d_interval_bucket(entries) for row, entries in rows.items()}
            for sheet, rows in raw_row.items()
        }
        self._rect_intervals = {
            sheet: _build_2d_interval_bucket(entries) for sheet, entries in raw_rect.items()
        }
        self._reverse_built = True

    def invalidate_forward(self, cell_keys: Sequence[NodeKey] | None = None) -> None:
        """Drop the forward sub-index while preserving the reverse sub-index.

        When `cell_keys` is omitted and a `cell_keys_supplier` was provided,
        refreshing the cell-key snapshot is deferred until the next forward
        lookup so repeated node removals stay `O(1)`.
        """
        if cell_keys is not None:
            self._cell_keys = cell_keys
            self._cell_keys_stale = False
        elif self._cell_keys_supplier is not None:
            self._cell_keys = ()
            self._cell_keys_stale = True
        self._by_col = {}
        self._by_row = {}
        self._sorted_cols = {}
        self._sorted_rows = {}
        self._forward_built = False

    def iter_member_cell_ids(self, rect: ExcelRange) -> Iterator[int]:
        """Yield materialized cell ids inside `rect`."""
        if not self._forward_built:
            self.build_forward()
        sheet = rect.sheet
        r1 = rect.start_row
        r2 = rect.end_row
        c1 = rect.start_col
        c2 = rect.end_col

        if c1 == c2:
            sheet_cols = self._by_col.get(sheet)
            if sheet_cols is None:
                return
            bucket = sheet_cols.get(c1)
            if bucket is None:
                return
            rows_arr, ids_arr = bucket
            lo = bisect_left(rows_arr, r1)
            hi = bisect_right(rows_arr, r2, lo)
            for idx in range(lo, hi):
                yield ids_arr[idx]
            return

        if r1 == r2:
            sheet_rows = self._by_row.get(sheet)
            if sheet_rows is None:
                return
            bucket = sheet_rows.get(r1)
            if bucket is None:
                return
            cols_arr, ids_arr = bucket
            lo = bisect_left(cols_arr, c1)
            hi = bisect_right(cols_arr, c2, lo)
            for idx in range(lo, hi):
                yield ids_arr[idx]
            return

        n_rows = r2 - r1 + 1
        n_cols = c2 - c1 + 1
        if n_cols <= n_rows:
            sheet_cols = self._by_col.get(sheet)
            if sheet_cols is None:
                return
            if n_cols <= len(sheet_cols):
                for col in range(c1, c2 + 1):
                    bucket = sheet_cols.get(col)
                    if bucket is None:
                        continue
                    rows_arr, ids_arr = bucket
                    lo = bisect_left(rows_arr, r1)
                    hi = bisect_right(rows_arr, r2, lo)
                    for idx in range(lo, hi):
                        yield ids_arr[idx]
            else:
                pop_cols = self._sorted_cols[sheet]
                clo = bisect_left(pop_cols, c1)
                chi = bisect_right(pop_cols, c2, clo)
                for c_idx in range(clo, chi):
                    rows_arr, ids_arr = sheet_cols[pop_cols[c_idx]]
                    lo = bisect_left(rows_arr, r1)
                    hi = bisect_right(rows_arr, r2, lo)
                    for idx in range(lo, hi):
                        yield ids_arr[idx]
            return

        sheet_rows = self._by_row.get(sheet)
        if sheet_rows is None:
            return
        if n_rows <= len(sheet_rows):
            for row in range(r1, r2 + 1):
                bucket = sheet_rows.get(row)
                if bucket is None:
                    continue
                cols_arr, ids_arr = bucket
                lo = bisect_left(cols_arr, c1)
                hi = bisect_right(cols_arr, c2, lo)
                for idx in range(lo, hi):
                    yield ids_arr[idx]
        else:
            pop_rows = self._sorted_rows[sheet]
            rlo = bisect_left(pop_rows, r1)
            rhi = bisect_right(pop_rows, r2, rlo)
            for r_idx in range(rlo, rhi):
                cols_arr, ids_arr = sheet_rows[pop_rows[r_idx]]
                lo = bisect_left(cols_arr, c1)
                hi = bisect_right(cols_arr, c2, lo)
                for idx in range(lo, hi):
                    yield ids_arr[idx]

    def member_cell_ids(self, rect: ExcelRange) -> list[int]:
        """Return materialized cell ids inside `rect`."""
        return list(self.iter_member_cell_ids(rect))

    def iter_member_keys(self, rect: ExcelRange) -> Iterator[NodeKey]:
        """Yield materialized cell keys inside `rect`."""
        if not self._forward_built:
            self.build_forward()
        keys = self._cell_keys
        for cid in self.iter_member_cell_ids(rect):
            yield keys[cid]

    def member_keys(self, rect: ExcelRange) -> list[NodeKey]:
        """Return materialized cell keys inside `rect`."""
        if not self._forward_built:
            self.build_forward()
        keys = self._cell_keys
        return [keys[cid] for cid in self.iter_member_cell_ids(rect)]

    def containing_range_ids(self, sheet: str, row: int, col: int) -> list[int]:
        """Return range ids whose rectangle contains `(sheet, row, col)`."""
        if not self._reverse_built:
            self.build_reverse()
        out: list[int] = []

        sheet_cols = self._col_intervals.get(sheet)
        if sheet_cols is not None:
            bucket = sheet_cols.get(col)
            if bucket is not None:
                starts, ends, prefix_max, range_ids = bucket
                i = bisect_right(starts, row) - 1
                while i >= 0 and prefix_max[i] >= row:
                    if ends[i] >= row:
                        out.append(range_ids[i])
                    i -= 1

        sheet_rows = self._row_intervals.get(sheet)
        if sheet_rows is not None:
            bucket = sheet_rows.get(row)
            if bucket is not None:
                starts, ends, prefix_max, range_ids = bucket
                i = bisect_right(starts, col) - 1
                while i >= 0 and prefix_max[i] >= col:
                    if ends[i] >= col:
                        out.append(range_ids[i])
                    i -= 1

        rect_bucket = self._rect_intervals.get(sheet)
        if rect_bucket is not None:
            start_rows, end_rows, prefix_max_row, start_cols, end_cols, range_ids = rect_bucket
            i = bisect_right(start_rows, row) - 1
            while i >= 0 and prefix_max_row[i] >= row:
                if end_rows[i] >= row and start_cols[i] <= col <= end_cols[i]:
                    out.append(range_ids[i])
                i -= 1

        return out

    def has_containing_range(self, sheet: str, row: int, col: int) -> bool:
        """Return whether any indexed range contains `(sheet, row, col)`."""
        if not self._reverse_built:
            self.build_reverse()

        sheet_cols = self._col_intervals.get(sheet)
        if sheet_cols is not None:
            bucket = sheet_cols.get(col)
            if bucket is not None:
                starts, ends, prefix_max, _range_ids = bucket
                i = bisect_right(starts, row) - 1
                while i >= 0 and prefix_max[i] >= row:
                    if ends[i] >= row:
                        return True
                    i -= 1

        sheet_rows = self._row_intervals.get(sheet)
        if sheet_rows is not None:
            bucket = sheet_rows.get(row)
            if bucket is not None:
                starts, ends, prefix_max, _range_ids = bucket
                i = bisect_right(starts, col) - 1
                while i >= 0 and prefix_max[i] >= col:
                    if ends[i] >= col:
                        return True
                    i -= 1

        rect_bucket = self._rect_intervals.get(sheet)
        if rect_bucket is not None:
            start_rows, end_rows, prefix_max_row, start_cols, end_cols, _range_ids = rect_bucket
            i = bisect_right(start_rows, row) - 1
            while i >= 0 and prefix_max_row[i] >= row:
                if end_rows[i] >= row and start_cols[i] <= col <= end_cols[i]:
                    return True
                i -= 1

        return False

    def containing_range_keys(self, sheet: str, row: int, col: int) -> list[RangeKey]:
        """Return canonical `RangeKey`s containing `(sheet, row, col)`."""
        rkeys = self._range_keys
        return [rkeys[rid] for rid in self.containing_range_ids(sheet, row, col)]

    def containing_range_ids_for_key(self, key: NodeKey) -> list[int]:
        """Return range ids containing canonical cell `key`."""
        coords = parse_cell_key_coords(key)
        if coords is None:
            return []
        return self.containing_range_ids(coords[0], coords[1], coords[2])

    def containing_range_keys_for_key(self, key: NodeKey) -> list[RangeKey]:
        """Return `RangeKey`s containing canonical cell `key`."""
        coords = parse_cell_key_coords(key)
        if coords is None:
            return []
        return self.containing_range_keys(coords[0], coords[1], coords[2])

    def _forward_memory_roots(self) -> tuple[object, ...]:
        """Return memory-measurement roots for the forward sub-index."""
        if not self._forward_built:
            return ()
        return (self._by_col, self._by_row, self._sorted_cols, self._sorted_rows)

    def _reverse_memory_roots(self) -> tuple[object, ...]:
        """Return memory-measurement roots for the reverse sub-index."""
        if not self._reverse_built:
            return ()
        return (self._col_intervals, self._row_intervals, self._rect_intervals)


_MAX_PREFIX2D_CELLS = 250_000


@lru_cache(maxsize=2048)
def _col_index_cached(col_str: str) -> int:
    return int(column_index_from_string(col_str))


@lru_cache(maxsize=2048)
def _col_letter_cached(col_idx: int) -> str:
    return str(get_column_letter(col_idx))


def _rect_union_area_exact(rects: list[tuple[int, int, int, int]]) -> int:
    """Exact integer grid area of the union of inclusive `(r1, c1, r2, c2)` rects."""
    if not rects:
        return 0
    if len(rects) == 1:
        r1, c1, r2, c2 = rects[0]
        return (r2 - r1 + 1) * (c2 - c1 + 1)
    ys = sorted({coord for r1, _, r2, _ in rects for coord in (r1, r2 + 1)})
    area = 0
    for i in range(len(ys) - 1):
        y_lo = ys[i]
        y_hi = ys[i + 1]
        height = y_hi - y_lo
        if height <= 0:
            continue
        xs: list[tuple[int, int]] = []
        for r1, c1, r2, c2 in rects:
            if r1 <= y_lo and y_hi - 1 <= r2:
                xs.append((c1, c2))
        if not xs:
            continue
        xs.sort()
        cur_lo, cur_hi = xs[0]
        width = 0
        for lo, hi in xs[1:]:
            if lo <= cur_hi + 1:
                if hi > cur_hi:
                    cur_hi = hi
            else:
                width += cur_hi - cur_lo + 1
                cur_lo, cur_hi = lo, hi
        width += cur_hi - cur_lo + 1
        area += height * width
    return area


class NodeCoverageIndex:
    """Indexed O(log V) coverage and missing-node checker for rectangular ranges.

    Indexes materialized non-blank nodes once in O(V log V) using pure integer
    `(row, col)` coordinates with zero cell-address string formatting.
    Complete ranges are verified in O(log V) time (via binary search for 1-D
    ranges and a lazy coordinate-compressed 2-D prefix sum for 2-D ranges),
    without enumerating or formatting member coordinates. Missing cell keys are
    pinpointed and formatted only on the error path when `present < expected`.
    """

    __slots__ = (
        "_blank_rects",
        "_blank_rects_by_sheet",
        "_col_rows",
        "_prefix2d",
        "_row_cols",
    )

    def __init__(
        self,
        nodes: Mapping[NodeKey, Node],
        *,
        blank_rects: Sequence[BlankRangeRect] = (),
    ) -> None:
        self._blank_rects: tuple[BlankRangeRect, ...] = tuple(blank_rects)
        blanks_by_sheet: dict[str, list[tuple[int, int, int, int]]] = {}
        for sh, r1, c1, r2, c2 in self._blank_rects:
            blanks_by_sheet.setdefault(sh, []).append((r1, c1, r2, c2))
        self._blank_rects_by_sheet = blanks_by_sheet

        col_rows: dict[str, dict[int, list[int]]] = {}
        row_cols: dict[str, dict[int, list[int]]] = {}
        has_blanks = bool(self._blank_rects)

        for key, node in nodes.items():
            if node.sheet is not None and node.row is not None and node.column is not None:
                sh = node.sheet
                row_i = int(node.row)
                col_i = _col_index_cached(node.column)
            else:
                coords = parse_cell_key_coords(key)
                if coords is None:
                    continue
                sh, row_i, col_i = coords
            if has_blanks and cell_in_blank_ranges(sh, row_i, col_i, self._blank_rects):
                continue
            col_rows.setdefault(sh, {}).setdefault(col_i, []).append(row_i)
            row_cols.setdefault(sh, {}).setdefault(row_i, []).append(col_i)

        for cols_map in col_rows.values():
            for rows_list in cols_map.values():
                rows_list.sort()
        for rows_map in row_cols.values():
            for cols_list in rows_map.values():
                cols_list.sort()

        self._col_rows = col_rows
        self._row_cols = row_cols
        self._prefix2d: dict[str, tuple[list[int], list[int], array.array[int]] | None] = {}

    def _get_prefix2d(self, sheet: str) -> tuple[list[int], list[int], array.array[int]] | None:
        if sheet in self._prefix2d:
            return self._prefix2d[sheet]
        cols_map = self._col_rows.get(sheet)
        rows_map = self._row_cols.get(sheet)
        if not cols_map or not rows_map:
            self._prefix2d[sheet] = None
            return None
        sorted_rows = sorted(rows_map)
        sorted_cols = sorted(cols_map)
        n_rows = len(sorted_rows)
        n_cols = len(sorted_cols)
        if n_rows * n_cols > _MAX_PREFIX2D_CELLS:
            self._prefix2d[sheet] = None
            return None

        col_pos = {c: idx + 1 for idx, c in enumerate(sorted_cols)}
        stride = n_cols + 1
        psum = array.array("I", [0]) * ((n_rows + 1) * stride)
        for ri, r in enumerate(sorted_rows, start=1):
            row_base = ri * stride
            prev_base = (ri - 1) * stride
            for c in rows_map[r]:
                psum[row_base + col_pos[c]] = 1
            running = 0
            for ci in range(1, stride):
                running += psum[row_base + ci]
                psum[row_base + ci] = running + psum[prev_base + ci]

        entry = (sorted_rows, sorted_cols, psum)
        self._prefix2d[sheet] = entry
        return entry

    def _expected_non_blank(self, sheet: str, r1: int, c1: int, r2: int, c2: int) -> int:
        area = (r2 - r1 + 1) * (c2 - c1 + 1)
        sh_blanks = self._blank_rects_by_sheet.get(sheet)
        if not sh_blanks:
            return area
        clipped: list[tuple[int, int, int, int]] = []
        for br1, bc1, br2, bc2 in sh_blanks:
            ir1 = r1 if r1 >= br1 else br1
            ic1 = c1 if c1 >= bc1 else bc1
            ir2 = r2 if r2 <= br2 else br2
            ic2 = c2 if c2 <= bc2 else bc2
            if ir1 <= ir2 and ic1 <= ic2:
                clipped.append((ir1, ic1, ir2, ic2))
        if not clipped:
            return area
        return area - _rect_union_area_exact(clipped)

    def count_present(self, sheet: str, r1: int, c1: int, r2: int, c2: int) -> int:
        """Return count of materialized non-blank nodes inside inclusive `(r1, c1)..(r2, c2)`."""
        if c1 == c2:
            cols_map = self._col_rows.get(sheet)
            if not cols_map:
                return 0
            rows_list = cols_map.get(c1)
            if not rows_list:
                return 0
            return bisect_right(rows_list, r2) - bisect_left(rows_list, r1)
        if r1 == r2:
            rows_map = self._row_cols.get(sheet)
            if not rows_map:
                return 0
            cols_list = rows_map.get(r1)
            if not cols_list:
                return 0
            return bisect_right(cols_list, c2) - bisect_left(cols_list, c1)

        p2d = self._get_prefix2d(sheet)
        if p2d is not None:
            sorted_rows, sorted_cols, psum = p2d
            stride = len(sorted_cols) + 1
            ri1 = bisect_left(sorted_rows, r1)
            ri2 = bisect_right(sorted_rows, r2)
            if ri1 == ri2:
                return 0
            ci1 = bisect_left(sorted_cols, c1)
            ci2 = bisect_right(sorted_cols, c2)
            if ci1 == ci2:
                return 0
            return int(
                psum[ri2 * stride + ci2]
                - psum[ri1 * stride + ci2]
                - psum[ri2 * stride + ci1]
                + psum[ri1 * stride + ci1]
            )

        # Fallback for huge sparse sheets (> 250k occupied row x col cross-product):
        # sum O(log V) counts along the shorter dimension.
        total = 0
        if (c2 - c1) <= (r2 - r1):
            cols_map = self._col_rows.get(sheet)
            if not cols_map:
                return 0
            for c in range(c1, c2 + 1):
                rows_list = cols_map.get(c)
                if rows_list:
                    total += bisect_right(rows_list, r2) - bisect_left(rows_list, r1)
        else:
            rows_map = self._row_cols.get(sheet)
            if not rows_map:
                return 0
            for r in range(r1, r2 + 1):
                cols_list = rows_map.get(r)
                if cols_list:
                    total += bisect_right(cols_list, c2) - bisect_left(cols_list, c1)
        return total

    def missing_members(self, rect: ExcelRange) -> tuple[str, ...]:
        """Return canonical keys of non-blank cells in `rect` absent from the graph.

        Fast path returns `()` in O(log V) without touching or formatting any
        member coordinates when all non-blank cells are present.
        """
        sh = rect.sheet
        r1, c1, r2, c2 = rect.start_row, rect.start_col, rect.end_row, rect.end_col
        expected = self._expected_non_blank(sh, r1, c1, r2, c2)
        if expected <= 0:
            return ()
        if self.count_present(sh, r1, c1, r2, c2) >= expected:
            return ()

        # Error path: pinpoint only incomplete columns/rows and format missing cells.
        missing: list[str] = []
        has_blanks = bool(self._blank_rects_by_sheet.get(sh))
        rows_map = self._row_cols.get(sh)
        for r in range(r1, r2 + 1):
            row_expected = self._expected_non_blank(sh, r, c1, r, c2)
            if row_expected <= 0:
                continue
            cols_list = rows_map.get(r) if rows_map else None
            if cols_list:
                lo = bisect_left(cols_list, c1)
                hi = bisect_right(cols_list, c2)
                if hi - lo >= row_expected:
                    continue
                pos = lo
                for c in range(c1, c2 + 1):
                    if pos < hi and cols_list[pos] == c:
                        pos += 1
                        continue
                    if has_blanks and cell_in_blank_ranges(sh, r, c, self._blank_rects):
                        continue
                    missing.append(format_key(sh, f"{_col_letter_cached(c)}{r}"))
            else:
                for c in range(c1, c2 + 1):
                    if has_blanks and cell_in_blank_ranges(sh, r, c, self._blank_rects):
                        continue
                    missing.append(format_key(sh, f"{_col_letter_cached(c)}{r}"))
        return tuple(missing)
