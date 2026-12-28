"""Unit tests for shared lazy Range/Grid and lookup_funcs (#336)."""

from __future__ import annotations

from excel_grapher.core import CellValue, XlError
from excel_grapher.core.grid import Grid, Range
from excel_grapher.core.lookup_funcs import (
    hlookup_cells,
    lookup_cells,
    match_cells,
    vlookup_cells,
    xlookup_cells,
)
from excel_grapher.core.types import XlErrorException


def test_core_range_value_at_keeps_error_sentinels() -> None:
    def resolve(address: str) -> CellValue:
        return {"S!A1": 1, "S!A2": XlError.DIV}[address]

    rng = Range("S", 1, 1, 2, 1, resolve)
    assert rng.value_at(1, 1) == 1
    assert rng.value_at(2, 1) == XlError.DIV


def test_core_range_cell_raises_on_error_sentinel() -> None:
    def resolve(address: str) -> CellValue:
        return XlError.NA

    rng = Range("S", 1, 1, 1, 1, resolve)
    try:
        rng.cell(1, 1)
    except XlErrorException as exc:
        assert exc.code == XlError.NA
    else:
        raise AssertionError("expected XlErrorException")


def test_grid_wrap_range_and_nested_lists() -> None:
    def resolve(address: str) -> CellValue:
        return {"S!A1": 1, "S!B1": 2}[address]

    rng = Range("S", 1, 1, 1, 2, resolve)
    grid = Grid.wrap(rng)
    assert grid is not None
    assert grid.at(0, 1) == 2

    list_grid = Grid.wrap([[10, 20], [30, 40]])
    assert list_grid is not None
    assert list_grid.at_flat(2) == 30
    assert Grid.wrap(5) is None


def test_match_vlookup_lazy_range_agrees_with_materialized_list() -> None:
    """Lazy Range and fully materialized nested lists agree when all cells are read."""
    values = {
        "S!A1": "k1",
        "S!A2": "k2",
        "S!A3": "k3",
        "S!B1": 10,
        "S!B2": 20,
        "S!B3": 30,
    }
    calls: list[str] = []

    def resolve(address: str) -> CellValue:
        calls.append(address)
        return values[address]

    lazy = Range("S", 1, 1, 3, 2, resolve)
    eager = [
        [values["S!A1"], values["S!B1"]],
        [values["S!A2"], values["S!B2"]],
        [values["S!A3"], values["S!B3"]],
    ]

    assert match_cells("k2", lazy.column(1), 0) == match_cells("k2", [[row[0]] for row in eager], 0)
    assert vlookup_cells("k3", lazy, 2, False) == vlookup_cells("k3", eager, 2, False)
    assert set(calls) == {"S!A1", "S!A2", "S!A3", "S!B3"}


def test_hlookup_lookup_xlookup_lazy_agrees_with_materialized_list() -> None:
    values = {
        "S!A1": "k1",
        "S!B1": "k2",
        "S!C1": "k3",
        "S!A2": 1,
        "S!B2": 2,
        "S!C2": 3,
    }

    def resolve(address: str) -> CellValue:
        return values[address]

    lazy = Range("S", 1, 1, 2, 3, resolve)
    eager = [
        [values["S!A1"], values["S!B1"], values["S!C1"]],
        [values["S!A2"], values["S!B2"], values["S!C2"]],
    ]
    keys = lazy.row(1)
    vals = lazy.row(2)
    eager_keys = [eager[0]]
    eager_vals = [eager[1]]

    assert hlookup_cells("k2", lazy, 2, False) == hlookup_cells("k2", eager, 2, False)
    assert lookup_cells(20, [[10], [20], [30]], [["a"], ["b"], ["c"]]) == "b"
    assert xlookup_cells("k3", keys, vals) == xlookup_cells("k3", eager_keys, eager_vals)


def test_exact_match_on_lazy_range_stops_before_trailing_cells() -> None:
    calls: list[str] = []
    values: dict[str, CellValue] = {
        "S!A1": "x",
        "S!A2": "y",
        "S!A3": XlError.DIV,
    }

    def resolve(address: str) -> CellValue:
        calls.append(address)
        return values[address]

    rng = Range("S", 1, 1, 3, 1, resolve)
    assert match_cells("y", rng, 0) == 2
    assert calls == ["S!A1", "S!A2"]


def test_lookup_skips_error_values_in_lookup_vector() -> None:
    """Excel LOOKUP ignores errors in the lookup vector (#504).

    The ``LOOKUP(2, 1/(rng<>0), rng)`` idiom relies on this: ``1/FALSE`` is
    ``#DIV/0!``, and LOOKUP must return the result for the last non-error
    entry ``<=`` the lookup value rather than falling through to the last cell.
    """
    div = XlError.DIV
    assert lookup_cells(2, [1.0, 1.0, div, 1.0, div, div], ["a", "b", "c", "d", "e", "f"]) == "d"
    assert lookup_cells(2, [[1.0], [1.0], [div], [1.0]], [["a"], ["b"], ["c"], ["d"]]) == "d"
    assert lookup_cells(2, [div, div], ["a", "b"]) == XlError.NA


def test_lookup_functions_accept_1x1_grid_and_range_operands() -> None:
    """Lookup helpers work over 1x1 lazy ranges and 1x1 computed arrays (issue #1135)."""
    n39 = Range("S", 39, 14, 39, 14, lambda _addr: 0.0436)
    m39 = Range("S", 39, 13, 39, 13, lambda _addr: 30)

    assert lookup_cells(2, [[1.0]], n39) == 0.0436
    assert lookup_cells(2, [[XlError.DIV]], n39) == XlError.NA
    assert lookup_cells(0, [[1.0]], n39) == XlError.NA
    assert lookup_cells(2, [[1.0]]) == 1.0

    assert xlookup_cells(0.0436, n39, m39) == 30
    assert xlookup_cells(0.0, n39, m39) == XlError.NA
    assert xlookup_cells(0.0, n39, m39, "miss") == "miss"
    assert xlookup_cells(0.0436, n39, [30, 31]) == XlError.VALUE

    assert vlookup_cells(0.0436, n39, 1, False) == 0.0436
    assert vlookup_cells(0.0436, n39, 2, False) == XlError.REF
    assert vlookup_cells(0.0, n39, 1, False) == XlError.NA

    assert hlookup_cells(0.0436, n39, 1, False) == 0.0436
    assert hlookup_cells(0.0436, n39, 2, False) == XlError.REF
    assert hlookup_cells(0.0, n39, 1, False) == XlError.NA
