"""Shared lookup/reference algorithms over lazy `Grid` values.

Implementations return `XlError` sentinels. Runtime wrappers expose them to the
evaluator; export_runtime wrappers raise `XlErrorException` at the boundary.

Evaluator and export value vocabularies differ slightly (export `CellValue`
also includes lazy `Range`); shared traversal accepts opaque objects and
narrows at use sites.
"""

from __future__ import annotations

from typing import cast

from excel_grapher.core.coercions import (
    as_scalar,
    excel_compare_key,
    to_number,
    wildcard_regex,
)
from excel_grapher.core.grid import Grid, Range, Scalar
from excel_grapher.core.types import CellValue, XlError

__all__ = [
    "hlookup_cells",
    "index_cells",
    "lookup_cells",
    "match_cells",
    "vlookup_cells",
    "xlookup_cells",
]


def _whole_grid_value(grid: Grid) -> object:
    """Return the single cell of a 1x1 grid, else the full grid array."""
    if grid.nrows == 1 and grid.ncols == 1:
        return grid.at(0, 0)
    return grid.as_array()


def index_cells(
    array: object,
    row_num: object = None,
    col_num: object = None,
) -> object:
    """Excel INDEX over a lazy grid or nested-list array.

    Returns a scalar cell value, or a row/column slice (`Range` or nested list)
    when only one of `row_num` / `col_num` selects a multi-cell vector.

    A `row_num` or `col_num` of `0` selects the entire column or row (Excel
    whole-vector form). Both `0` returns the full array (or the single cell
    when 1x1). `col_num is None` is the two-argument form: a vector index, or
    `#REF!` when `array` has more than one row and column. Callers pass `0` for
    an empty third argument (`INDEX(array, row,)`).
    """
    if isinstance(array, XlError):
        return array
    grid = Grid.wrap(array)
    if grid is None:
        return XlError.VALUE
    nrows, ncols = grid.nrows, grid.ncols
    row_omitted = row_num is None
    col_omitted = col_num is None

    if row_omitted and col_omitted:
        if nrows == 1 and ncols == 1:
            return grid.at(0, 0)
        if nrows == 1:
            return grid.at(0, ncols - 1)
        if ncols == 1:
            return grid.at(nrows - 1, 0)
        return XlError.VALUE

    if row_omitted:
        col_s = as_scalar(col_num)
        if isinstance(col_s, XlError):
            return col_s
        cn = to_number(cast(CellValue, col_s))
        if isinstance(cn, XlError):
            return cn
        col = int(cn)
        if col == 0:
            return _whole_grid_value(grid)
        if col < 1 or col > ncols:
            return XlError.REF
        if nrows == 1:
            return grid.at(0, col - 1)
        return grid.col_slice(col - 1)

    row_s = as_scalar(row_num)
    if isinstance(row_s, XlError):
        return row_s
    rn = to_number(cast(CellValue, row_s))
    if isinstance(rn, XlError):
        return rn
    row = int(rn)

    if col_omitted:
        if row == 0:
            return _whole_grid_value(grid)
        if nrows == 1:
            if row < 1 or row > ncols:
                return XlError.REF
            return grid.at(0, row - 1)
        if ncols == 1:
            if row < 1 or row > nrows:
                return XlError.REF
            return grid.at(row - 1, 0)
        return XlError.REF

    col_s = as_scalar(col_num)
    if isinstance(col_s, XlError):
        return col_s
    cn = to_number(cast(CellValue, col_s))
    if isinstance(cn, XlError):
        return cn
    col = int(cn)
    if row == 0 and col == 0:
        return _whole_grid_value(grid)
    if row == 0:
        if col < 1 or col > ncols:
            return XlError.REF
        if nrows == 1:
            return grid.at(0, col - 1)
        return grid.col_slice(col - 1)
    if col == 0:
        if row < 1 or row > nrows:
            return XlError.REF
        if ncols == 1:
            return grid.at(row - 1, 0)
        return grid.row_slice(row - 1)
    if nrows == 1:
        if row < 1 or row > ncols:
            return XlError.REF
        return grid.at(0, row - 1)
    if ncols == 1:
        if row < 1 or row > nrows:
            return XlError.REF
        return grid.at(row - 1, 0)
    if row < 1 or row > nrows:
        return XlError.REF
    if col < 1 or col > ncols:
        return XlError.REF
    return grid.at(row - 1, col - 1)


def _as_scalar(value: object) -> Scalar:
    if isinstance(value, (Range, list, tuple)):
        return XlError.VALUE
    if Grid.wrap(value) is not None:
        return XlError.VALUE
    return cast(Scalar, value)


def _exact_match(lookup: object, cell: object, *, wildcards: bool) -> bool:
    """Excel exact-match equality for lookups.

    Values match only within one type (`1` never matches `"1"` or `TRUE`); text
    compares case-insensitively and, when `wildcards` is set, honours `*`, `?`
    and `~`. Blank and error cells never match; a blank lookup value is `0`.
    """
    lookup = _as_scalar(lookup)
    cell = _as_scalar(cell)
    if cell is None or isinstance(cell, XlError) or isinstance(lookup, XlError):
        return False
    if isinstance(lookup, str) and wildcards and any(ch in lookup for ch in "*?~"):
        return (
            isinstance(cell, str) and wildcard_regex(lookup, anchored=True).match(cell) is not None
        )
    return excel_compare_key(lookup) == excel_compare_key(cell)


def _values_match(a: object, b: object) -> bool:
    """Exact `MATCH` equality of lookup value `a` against cell `b` (see `_exact_match`)."""
    return _exact_match(a, b, wildcards=True)


def _key_before(
    left: tuple[int, float | str | bool], right: tuple[int, float | str | bool]
) -> bool:
    """Whether `left` sorts before `right` in Excel's number < text < logical order."""
    if left[0] != right[0]:
        return left[0] < right[0]
    return cast(float, left[1]) < cast(float, right[1])


def _compare_values(cell: object, lookup: object) -> int | None:
    """Compare a lookup cell against `lookup` when both share an Excel type.

    Returns `-1`, `0`, or `1` when `cell` and `lookup` belong to the same
    Excel value type (number, text, or logical), or `None` when `cell` is
    blank, either side is an error, or their types differ. A blank `lookup`
    value compares as numeric `0` (matching `_exact_match`).
    """
    cell = _as_scalar(cell)
    lookup = _as_scalar(lookup)
    if cell is None or isinstance(cell, XlError) or isinstance(lookup, XlError):
        return None
    cell_key = excel_compare_key(cast(CellValue, cell))
    lookup_key = excel_compare_key(cast(CellValue, lookup))
    if cell_key[0] != lookup_key[0]:
        return None
    if cell_key == lookup_key:
        return 0
    return -1 if _key_before(cell_key, lookup_key) else 1


def _vector_of(grid: Grid) -> Grid | None:
    if grid.nrows == 1 or grid.ncols == 1:
        return grid
    return None


def _coerce_grid(value: object) -> Grid | XlError | None:
    """Wrap array-like values; return `None` for scalars, errors as-is."""
    if isinstance(value, XlError):
        return value
    return Grid.wrap(value)


def lookup_cells(
    lookup_value: object,
    lookup_vector_or_array: object,
    result_vector: object = None,
) -> Scalar:
    """Excel LOOKUP over a lazy grid or nested-list array.

    Error values and mismatched-type cells in the lookup vector are skipped
    (Excel), so idioms such as `LOOKUP(2, 1/(rng<>0), rng)` return the last
    matching numeric entry.
    """
    if isinstance(lookup_value, XlError):
        return lookup_value
    grid = _coerce_grid(lookup_vector_or_array)
    if grid is None:
        return XlError.VALUE
    if isinstance(grid, XlError):
        return grid
    result_grid = _coerce_grid(result_vector) if result_vector is not None else None
    if result_vector is not None and result_grid is None:
        return XlError.VALUE
    if isinstance(result_grid, XlError):
        return result_grid

    if result_grid is None:
        vector = _vector_of(grid)
        if vector is not None:
            lookup_flat = vector
            result_flat = vector
        elif grid.nrows >= grid.ncols:
            lookup_flat = Grid.wrap(grid.col_slice(0))
            result_flat = Grid.wrap(grid.col_slice(grid.ncols - 1))
            assert lookup_flat is not None and result_flat is not None
        else:
            lookup_flat = Grid.wrap(grid.row_slice(0))
            result_flat = Grid.wrap(grid.row_slice(grid.nrows - 1))
            assert lookup_flat is not None and result_flat is not None
    else:
        if _vector_of(grid) is None or _vector_of(result_grid) is None:
            return XlError.NA
        if grid.size != result_grid.size:
            return XlError.NA
        lookup_flat = grid
        result_flat = result_grid

    # Excel LOOKUP skips error values and mismatched types in the lookup vector
    # (the LOOKUP(2, 1/(rng<>0), rng) idiom depends on this).
    last_match_idx = None
    for i in range(lookup_flat.size):
        cmp = _compare_values(lookup_flat.at_flat(i), lookup_value)
        if cmp is None:
            continue
        if cmp <= 0:
            last_match_idx = i
        else:
            break
    if last_match_idx is None:
        return XlError.NA
    return result_flat.at_flat(last_match_idx)


def match_cells(
    lookup_value: object,
    lookup_array: object,
    match_type: object = 1,
) -> int | XlError:
    """Excel MATCH over a lazy grid or nested-list array."""
    if isinstance(lookup_value, XlError):
        return lookup_value
    if isinstance(lookup_array, XlError):
        return lookup_array
    mt = to_number(cast(CellValue, match_type))
    if isinstance(mt, XlError):
        return mt
    match_type_int = int(mt)
    grid = Grid.wrap(lookup_array)
    if grid is None:
        grid_wrapped = Grid.wrap([[lookup_array]])
        assert grid_wrapped is not None
        grid = grid_wrapped
    if grid.nrows > 1 and grid.ncols > 1:
        return XlError.NA
    if match_type_int == 0:
        for i in range(grid.size):
            if _exact_match(lookup_value, grid.at_flat(i), wildcards=True):
                return i + 1
        return XlError.NA
    if match_type_int > 0:
        last_match = None
        for i in range(grid.size):
            cmp = _compare_values(grid.at_flat(i), lookup_value)
            if cmp is None:
                continue
            if cmp <= 0:
                last_match = i + 1
            else:
                break
        return XlError.NA if last_match is None else last_match
    last_match = None
    for i in range(grid.size):
        cmp = _compare_values(grid.at_flat(i), lookup_value)
        if cmp is None:
            continue
        if cmp >= 0:
            last_match = i + 1
        else:
            break
    return XlError.NA if last_match is None else last_match


def vlookup_cells(
    lookup_value: object,
    table_array: object,
    col_index_num: object,
    range_lookup: object = True,
) -> Scalar:
    """Excel VLOOKUP over a lazy grid or nested-list array."""
    if isinstance(lookup_value, XlError):
        return lookup_value
    cn = to_number(cast(CellValue, col_index_num))
    if isinstance(cn, XlError):
        return cn
    col_index = int(cn)
    if col_index < 1:
        return XlError.VALUE
    grid = Grid.wrap(table_array)
    if grid is None:
        return XlError.VALUE
    if col_index > grid.ncols:
        return XlError.REF
    exact_match = not bool(range_lookup)
    if exact_match:
        for i in range(grid.nrows):
            if _exact_match(lookup_value, grid.at(i, 0), wildcards=True):
                return grid.at(i, col_index - 1)
        return XlError.NA
    last_match_idx = None
    for i in range(grid.nrows):
        cmp = _compare_values(grid.at(i, 0), lookup_value)
        if cmp is None:
            continue
        if cmp <= 0:
            last_match_idx = i
        else:
            break
    if last_match_idx is None:
        return XlError.NA
    return grid.at(last_match_idx, col_index - 1)


def hlookup_cells(
    lookup_value: object,
    table_array: object,
    row_index_num: object,
    range_lookup: object = True,
) -> Scalar:
    """Excel HLOOKUP over a lazy grid or nested-list array."""
    if isinstance(lookup_value, XlError):
        return lookup_value
    rn = to_number(cast(CellValue, row_index_num))
    if isinstance(rn, XlError):
        return rn
    row_index = int(rn)
    if row_index < 1:
        return XlError.VALUE
    grid = Grid.wrap(table_array)
    if grid is None:
        return XlError.VALUE
    if row_index > grid.nrows:
        return XlError.REF
    exact_match = not bool(range_lookup)
    if exact_match:
        for i in range(grid.ncols):
            if _exact_match(lookup_value, grid.at(0, i), wildcards=True):
                return grid.at(row_index - 1, i)
        return XlError.NA
    last_match_idx = None
    for i in range(grid.ncols):
        cmp = _compare_values(grid.at(0, i), lookup_value)
        if cmp is None:
            continue
        if cmp <= 0:
            last_match_idx = i
        else:
            break
    if last_match_idx is None:
        return XlError.NA
    return grid.at(row_index - 1, last_match_idx)


def xlookup_cells(
    lookup_value: object,
    lookup_array: object,
    return_array: object,
    if_not_found: object = None,
    match_mode: object = 0,
    search_mode: object = 1,
) -> object:
    """Excel XLOOKUP.

    `match_mode` is `0` (exact), `-1` / `1` (exact, else the next smaller /
    larger value in Excel's number < text < logical order) or `2` (wildcard).
    `search_mode` `-1` scans last-to-first; the binary modes `2` / `-2` assume
    sorted keys, where a forward scan finds the same match.
    """
    if isinstance(lookup_value, XlError):
        return lookup_value
    mm = to_number(cast(CellValue, match_mode))
    if isinstance(mm, XlError):
        return mm
    sm = to_number(cast(CellValue, search_mode))
    if isinstance(sm, XlError):
        return sm

    mm_i = int(mm)
    sm_i = int(sm)

    if mm_i not in (-1, 0, 1, 2):
        return XlError.VALUE
    if sm_i not in (1, -1, 2, -2):
        return XlError.VALUE

    keys = Grid.wrap(lookup_array)
    vals = Grid.wrap(return_array)
    if keys is None or vals is None:
        return XlError.VALUE
    if keys.size != vals.size:
        return XlError.VALUE

    idxs = range(keys.size - 1, -1, -1) if sm_i == -1 else range(keys.size)
    for i in idxs:
        if _exact_match(lookup_value, keys.at_flat(i), wildcards=mm_i == 2):
            return vals.at_flat(i)

    if mm_i in (-1, 1):
        target = excel_compare_key(cast(CellValue, _as_scalar(lookup_value)))
        best: int | None = None
        best_key: tuple[int, float | str | bool] | None = None
        for i in idxs:
            cell = _as_scalar(keys.at_flat(i))
            if cell is None or isinstance(cell, XlError):
                continue
            key = excel_compare_key(cast(CellValue, cell))
            smaller = _key_before(key, target) and (best_key is None or _key_before(best_key, key))
            larger = _key_before(target, key) and (best_key is None or _key_before(key, best_key))
            if (mm_i == -1 and smaller) or (mm_i == 1 and larger):
                best, best_key = i, key
        if best is not None:
            return vals.at_flat(best)

    return XlError.NA if if_not_found is None else if_not_found
