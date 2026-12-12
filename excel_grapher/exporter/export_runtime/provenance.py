"""Coordinate-to-cell provenance for generated named-coordinate modules.

A regular series occupies a worksheet rectangle whose rows and columns
enumerate its axes. `row_cells`, `column_cells`, `block_cells`, and `grid_cells`
describe that layout once; every coordinate resolves to its authored cell on
demand, so provenance stays inspectable without listing each cell.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping, Sequence
from typing import Any

from .tensor import Axis, Coordinate, CoordinateError, Domain, SchemaError

AxisGroup = tuple[tuple[str, ...], Mapping[Any, Any]]
LayoutKeys = Axis | Sequence[str | int]


def _layout_keys(axis: LayoutKeys | None) -> tuple[str | int, ...] | None:
    if axis is None:
        return None
    return axis.keys if isinstance(axis, Axis) else tuple(axis)


def _quote_sheet(sheet: str) -> str:
    if " " in sheet or "-" in sheet or "'" in sheet:
        return "'" + sheet.replace("'", "''") + "'"
    return sheet


def column_letter(index: int) -> str:
    """Return the worksheet column letters for a 1-based column index."""
    letters = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def column_index(letters: str) -> int:
    """Return the 1-based column index for worksheet column letters."""
    index = 0
    for char in letters.upper():
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index


def _axis_key_maps(old_domain: Domain, new_domain: Domain) -> list[dict[Any, Any]]:
    if len(old_domain.axes) != len(new_domain.axes):
        raise SchemaError(
            f"cannot relabel provenance from rank {len(old_domain.axes)} to {len(new_domain.axes)}"
        )
    maps: list[dict[Any, Any]] = []
    for old_axis, new_axis in zip(old_domain.axes, new_domain.axes, strict=True):
        if old_axis.name != new_axis.name or len(old_axis.keys) != len(new_axis.keys):
            raise SchemaError(
                f"axis {old_axis.name!r}: cannot relabel provenance from "
                f"{old_axis.keys!r} to {new_axis.keys!r}"
            )
        maps.append(dict(zip(old_axis.keys, new_axis.keys, strict=True)))
    return maps


def _remap_coordinate(coord: Coordinate, key_maps: Sequence[Mapping[Any, Any]]) -> Coordinate:
    return tuple(mapping[key] for mapping, key in zip(key_maps, coord, strict=True))


class RectangleCells(Mapping[Coordinate, str]):
    """Authored cells of one series laid out as a worksheet rectangle.

    Coordinates are the row key followed by the column key, or the reverse
    when `cols_first` is set; an absent axis contributes no key. Explicit
    `exceptions` override individual coordinates.
    """

    __slots__ = (
        "_col_axis",
        "_cols_first",
        "_exceptions",
        "_first_col",
        "_first_row",
        "_row_axis",
        "_sheet",
    )

    def __init__(
        self,
        sheet: str,
        first_row: int,
        first_col: int,
        row_axis: LayoutKeys | None,
        col_axis: LayoutKeys | None,
        *,
        cols_first: bool = False,
        exceptions: Mapping[Coordinate, str] | None = None,
    ) -> None:
        self._sheet = _quote_sheet(sheet)
        self._first_row = first_row
        self._first_col = first_col
        self._row_axis = _layout_keys(row_axis)
        self._col_axis = _layout_keys(col_axis)
        self._cols_first = cols_first
        self._exceptions = dict(exceptions or {})

    def _split(self, coordinate: Coordinate) -> tuple[Any, Any]:
        keys = list(coordinate)
        if self._cols_first:
            keys.reverse()
        row_key = keys.pop(0) if self._row_axis is not None else None
        col_key = keys.pop(0) if self._col_axis is not None else None
        if keys:
            raise KeyError(coordinate)
        return row_key, col_key

    def __getitem__(self, coordinate: Coordinate) -> str:
        if coordinate in self._exceptions:
            return self._exceptions[coordinate]
        row_key, col_key = self._split(coordinate)
        row = self._first_row
        col = self._first_col
        try:
            if self._row_axis is not None:
                row += self._row_axis.index(row_key)
            if self._col_axis is not None:
                col += self._col_axis.index(col_key)
        except ValueError:
            raise KeyError(coordinate) from None
        return f"{self._sheet}!{column_letter(col)}{row}"

    def __iter__(self) -> Iterator[Coordinate]:
        rows: tuple[Any, ...] = (None,) if self._row_axis is None else self._row_axis
        cols: tuple[Any, ...] = (None,) if self._col_axis is None else self._col_axis
        if self._cols_first:
            for col_key in cols:
                for row_key in rows:
                    yield self._coordinate(row_key, col_key)
            return
        for row_key in rows:
            for col_key in cols:
                yield self._coordinate(row_key, col_key)

    def _coordinate(self, row_key: Any, col_key: Any) -> Coordinate:
        parts = [
            key for axis, key in ((self._row_axis, row_key), (self._col_axis, col_key)) if axis
        ]
        if self._cols_first:
            parts.reverse()
        return tuple(parts)

    def __len__(self) -> int:
        rows = 1 if self._row_axis is None else len(self._row_axis)
        cols = 1 if self._col_axis is None else len(self._col_axis)
        return rows * cols

    def relabel(self, old_domain: Domain, new_domain: Domain) -> RectangleCells:
        """Return a rectangle provenance bound to `new_domain`'s axes by position."""
        key_maps = _axis_key_maps(old_domain, new_domain)
        if self._row_axis is not None and self._col_axis is not None:
            new_row_axis: LayoutKeys | None = new_domain.axes[1 if self._cols_first else 0]
            new_col_axis: LayoutKeys | None = new_domain.axes[0 if self._cols_first else 1]
        elif self._row_axis is not None:
            new_row_axis = new_domain.axes[0]
            new_col_axis = None
        else:
            new_row_axis = None
            new_col_axis = new_domain.axes[0]
        exceptions = (
            {_remap_coordinate(coord, key_maps): addr for coord, addr in self._exceptions.items()}
            if self._exceptions
            else None
        )
        relabelled = object.__new__(RectangleCells)
        relabelled._sheet = self._sheet
        relabelled._first_row = self._first_row
        relabelled._first_col = self._first_col
        relabelled._row_axis = _layout_keys(new_row_axis)
        relabelled._col_axis = _layout_keys(new_col_axis)
        relabelled._cols_first = self._cols_first
        relabelled._exceptions = dict(exceptions or {})
        return relabelled

    def __repr__(self) -> str:
        return f"RectangleCells({self._sheet}, {dict(self)!r})"


def row_cells(sheet: str, row: int, first_column: str, axis: LayoutKeys) -> RectangleCells:
    """Cells of a one-row series whose columns enumerate `axis`."""
    return RectangleCells(sheet, row, column_index(first_column), None, axis)


def column_cells(sheet: str, column: str, first_row: int, axis: LayoutKeys) -> RectangleCells:
    """Cells of a one-column series whose rows enumerate `axis`."""
    return RectangleCells(sheet, first_row, column_index(column), axis, None)


def block_cells(
    sheet: str,
    first_row: int,
    first_column: str,
    row_axis: LayoutKeys,
    col_axis: LayoutKeys,
    *,
    cols_first: bool = False,
    exceptions: Mapping[Coordinate, str] | None = None,
) -> RectangleCells:
    """Cells of a matrix series whose rows and columns enumerate two axes."""
    return RectangleCells(
        sheet,
        first_row,
        column_index(first_column),
        row_axis,
        col_axis,
        cols_first=cols_first,
        exceptions=exceptions,
    )


class GridCells(Mapping[Coordinate, str]):
    """Authored cells of a series whose sheet, row, and column each follow a key group.

    Each worksheet position is either fixed or a mapping from the keys of a
    group of fields to that position. A group with one field maps bare keys;
    wider groups map key tuples. Coordinates enumerate `domain`, so a sparse
    domain lists only its authored cells.
    """

    __slots__ = ("_cols", "_domain", "_exceptions", "_rows", "_sheet")

    def __init__(
        self,
        sheet: str | AxisGroup,
        domain: Domain,
        *,
        rows: int | AxisGroup,
        cols: str | AxisGroup,
        exceptions: Mapping[Coordinate, str] | None = None,
    ) -> None:
        names = tuple(axis.name for axis in domain.axes)
        self._domain = domain
        self._sheet = self._group(sheet, names)
        self._rows = self._group(rows, names)
        self._cols = self._group(cols, names)
        self._exceptions = dict(exceptions or {})

    @staticmethod
    def _group(
        spec: str | int | AxisGroup, names: tuple[str, ...]
    ) -> tuple[tuple[int, ...], Mapping[Any, Any]]:
        if isinstance(spec, tuple):
            fields, mapping = spec
            return tuple(names.index(field) for field in fields), mapping
        return (), {(): spec}

    @staticmethod
    def _lookup(group: tuple[tuple[int, ...], Mapping[Any, Any]], coordinate: Coordinate) -> Any:
        positions, mapping = group
        if len(positions) == 1:
            return mapping[coordinate[positions[0]]]
        return mapping[tuple(coordinate[position] for position in positions)]

    @staticmethod
    def _relabel_group(
        group: tuple[tuple[int, ...], Mapping[Any, Any]],
        key_maps: Sequence[Mapping[Any, Any]],
    ) -> tuple[tuple[int, ...], Mapping[Any, Any]]:
        positions, mapping = group
        if not positions:
            return group
        if len(positions) == 1:
            pos = positions[0]
            axis_map = key_maps[pos]
            return positions, {axis_map.get(k, k): v for k, v in mapping.items()}
        remapped = {
            tuple(
                key_maps[pos].get(part, part) for pos, part in zip(positions, key, strict=True)
            ): v
            for key, v in mapping.items()
        }
        return positions, remapped

    def relabel(self, old_domain: Domain, new_domain: Domain) -> GridCells:
        """Return a grid provenance bound to `new_domain`'s axes by position."""
        key_maps = _axis_key_maps(old_domain, new_domain)
        relabelled = object.__new__(GridCells)
        relabelled._domain = new_domain
        relabelled._sheet = self._relabel_group(self._sheet, key_maps)
        relabelled._rows = self._relabel_group(self._rows, key_maps)
        relabelled._cols = self._relabel_group(self._cols, key_maps)
        relabelled._exceptions = (
            {_remap_coordinate(coord, key_maps): addr for coord, addr in self._exceptions.items()}
            if self._exceptions
            else {}
        )
        return relabelled

    def __getitem__(self, coordinate: Coordinate) -> str:
        if coordinate in self._exceptions:
            return self._exceptions[coordinate]
        try:
            self._domain.position(coordinate)
            sheet = self._lookup(self._sheet, coordinate)
            row = self._lookup(self._rows, coordinate)
            col = self._lookup(self._cols, coordinate)
        except (CoordinateError, KeyError):
            raise KeyError(coordinate) from None
        return f"{_quote_sheet(sheet)}!{col}{row}"

    def __iter__(self) -> Iterator[Coordinate]:
        return iter(self._domain)

    def __len__(self) -> int:
        return len(self._domain)

    def __repr__(self) -> str:
        return f"GridCells({dict(self)!r})"


def grid_cells(
    sheet: str | AxisGroup,
    domain: Domain,
    *,
    rows: int | AxisGroup,
    cols: str | AxisGroup,
    exceptions: Mapping[Coordinate, str] | None = None,
) -> GridCells:
    """Cells of a series whose worksheet positions follow groups of its key fields."""
    return GridCells(sheet, domain, rows=rows, cols=cols, exceptions=exceptions)


def relabel_cells(
    cells: Mapping[Coordinate, str],
    old_domain: Domain,
    new_domain: Domain,
) -> Mapping[Coordinate, str]:
    """Rebind concrete coordinate provenance from `old_domain` onto `new_domain` by position."""
    if old_domain == new_domain:
        return cells
    if isinstance(cells, RectangleCells | GridCells):
        return cells.relabel(old_domain, new_domain)
    key_maps = _axis_key_maps(old_domain, new_domain)
    return {_remap_coordinate(coord, key_maps): addr for coord, addr in cells.items()}
