"""SEARCH through `FormulaEvaluator` (#1111)."""

from __future__ import annotations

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


def _eval(formula: str, within: object, *, shaped: bool) -> object:
    """`within` in `S!A1`, `formula` in `S!B1`."""
    graph = DependencyGraph()
    graph.add_node(_make_node("S!B1", formula))
    graph.add_node(_make_node("S!A1", None, within))
    graph.add_edge("S!B1", "S!A1")
    if shaped:
        graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev:
        return ev.evaluate(["S!B1"])["S!B1"]


def test_search_workbook_end_to_end(tmp_path: Path) -> None:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = "Total Revenue"
    ws["B1"] = '=SEARCH("rev",A1)'
    ws["B2"] = '=ISNUMBER(SEARCH("cost",A1))'
    ws["B3"] = '=IFERROR(SEARCH("t*l",A1,2),0)'
    path = tmp_path / "search.xlsx"
    wb.save(path)

    graph = create_dependency_graph(path, ["S!B1", "S!B2", "S!B3"], load_values=False)
    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate(["S!B1", "S!B2", "S!B3"]) == {"S!B1": 7, "S!B2": False, "S!B3": 3}


shaped_ids = pytest.mark.parametrize("shaped", [False, True], ids=["ast", "shape_eval"])


@shaped_ids
@pytest.mark.parametrize(
    "formula, within, expected",
    [
        ('=SEARCH("B",S!A1)', "abc", 2),
        ('=SEARCH("?c",S!A1)', "abc", 2),
        ('=SEARCH("a",S!A1,2)', "banana", 2),
        ('=SEARCH("z",S!A1)', "abc", XlError.VALUE),
        ('=SEARCH("a",S!A1,0)', "abc", XlError.VALUE),
        ("=SEARCH(1,S!A1)", 2010, 3),
        ('=SEARCH("a",S!A1)', XlError.NA, XlError.NA),
        ('=ISNUMBER(SEARCH("x",S!A1))', "abc", False),
    ],
)
def test_search(shaped: bool, formula: str, within: object, expected: object) -> None:
    assert _eval(formula, within, shaped=shaped) == expected
