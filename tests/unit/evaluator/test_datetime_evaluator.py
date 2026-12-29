"""YEAR, MONTH, and DAY through `FormulaEvaluator` (#1160)."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

import fastpyxl
import pytest

from excel_grapher import DependencyGraph, FormulaEvaluator, Node, create_dependency_graph
from excel_grapher.core.address_keys import parse_address
from excel_grapher.core.types import XlError
from excel_grapher.grapher.formula_shapes import warm_formula_shapes


def _make_node(address: str, formula: str | None, value: object = None) -> Node:
    sheet, coord = parse_address(address)
    col = "".join(c for c in coord if c.isalpha())
    row = int("".join(c for c in coord if c.isdigit()))
    return Node(
        sheet=sheet,
        column=col,
        row=row,
        formula=formula,
        normalized_formula=formula,
        value=value,
        is_leaf=formula is None,
    )


def _eval(formula: str, cell_value: object, *, shaped: bool) -> object:
    """`cell_value` in `S!A1`, `formula` in `S!B1`."""
    graph = DependencyGraph()
    graph.add_node(_make_node("S!B1", formula))
    graph.add_node(_make_node("S!A1", None, cell_value))
    graph.add_edge("S!B1", "S!A1")
    if shaped:
        graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev:
        return ev.evaluate(["S!B1"])["S!B1"]


def test_year_month_day_workbook_end_to_end(tmp_path: Path) -> None:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = datetime(2028, 8, 15)
    ws["B1"] = "=YEAR(A1)-2017"
    ws["B2"] = "=MONTH(A1)"
    ws["B3"] = "=DAY(A1)"
    ws["B4"] = "=YEAR(TODAY())"
    path = tmp_path / "year.xlsx"
    wb.save(path)

    graph = create_dependency_graph(path, ["S!B1", "S!B2", "S!B3", "S!B4"], load_values=True)
    with FormulaEvaluator(graph) as ev:
        results = ev.evaluate(["S!B1", "S!B2", "S!B3", "S!B4"])
        assert results["S!B1"] == 11
        assert results["S!B2"] == 8
        assert results["S!B3"] == 15
        assert results["S!B4"] == date.today().year
        # Overrides with both datetime and Excel serial numbers
        assert ev.evaluate("S!B1", overrides={"S!A1": datetime(2030, 1, 1)}) == 13
        assert ev.evaluate("S!B1", overrides={"S!A1": 46980}) == 11


shaped_ids = pytest.mark.parametrize("shaped", [False, True], ids=["ast", "shape_eval"])


@shaped_ids
@pytest.mark.parametrize(
    "formula, cell_value, expected",
    [
        ("=YEAR(S!A1)-2017", datetime(2028, 8, 15), 11),
        ("=YEAR(S!A1)", date(2024, 2, 29), 2024),
        ("=MONTH(S!A1)", datetime(2028, 8, 15), 8),
        ("=DAY(S!A1)", datetime(2028, 8, 15), 15),
        ("=YEAR(S!A1)", 46980, 2028),
        ("=MONTH(S!A1)", 46980.75, 8),
        ("=DAY(S!A1)", 46980.75, 15),
        ("=YEAR(S!A1)", 0, 1900),
        ("=MONTH(S!A1)", 0, 1),
        ("=DAY(S!A1)", 0, 0),
        ("=YEAR(S!A1)", 60, 1900),
        ("=MONTH(S!A1)", 60, 2),
        ("=DAY(S!A1)", 60, 29),
        ("=YEAR(S!A1)", None, 1900),
        ("=DAY(S!A1)", None, 0),
        ("=YEAR(S!A1)", "2028-08-15", 2028),
        ("=YEAR(S!A1)", -1, XlError.NUM),
        ("=MONTH(S!A1)", 2958466, XlError.NUM),
        ("=DAY(S!A1)", "not-a-date", XlError.VALUE),
        ("=YEAR(S!A1)", XlError.NA, XlError.NA),
        ("=IFERROR(YEAR(S!A1),0)", -1, 0),
        ("=YEAR(S!A1+0)", datetime(2028, 8, 15), 2028),
        ("=S!A1+1", datetime(2028, 8, 15), 46981.0),
        ("=YEAR(S!A1)+S!A1", datetime(2028, 8, 15), 49008.0),
        ("=MONTH(S!A1+30)", datetime(2028, 8, 15), 9),
        ("=DAY(S!A1+1)", datetime(2028, 8, 15), 16),
        ("=S!A1=46980", datetime(2028, 8, 15), True),
        ("=S!A1>46979", datetime(2028, 8, 15), True),
        ("=YEAR()", datetime(2028, 8, 15), XlError.VALUE),
        ("=YEAR(S!A1,S!A1)", datetime(2028, 8, 15), XlError.VALUE),
        ("=MONTH()", datetime(2028, 8, 15), XlError.VALUE),
        ("=MONTH(S!A1,S!A1)", datetime(2028, 8, 15), XlError.VALUE),
        ("=DAY()", datetime(2028, 8, 15), XlError.VALUE),
        ("=DAY(S!A1,S!A1)", datetime(2028, 8, 15), XlError.VALUE),
    ],
)
def test_year_month_day(shaped: bool, formula: str, cell_value: object, expected: object) -> None:
    assert _eval(formula, cell_value, shaped=shaped) == expected
