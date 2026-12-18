"""SUMIFS through `FormulaEvaluator` (#1110)."""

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


def _graph(columns: dict[str, list[object]], formula: str, *, shaped: bool) -> DependencyGraph:
    """Leaf values in the given `S` columns, `formula` in `S!Z1`."""
    graph = DependencyGraph()
    graph.add_node(_make_node("S!Z1", formula))
    for col, values in columns.items():
        for row, value in enumerate(values, start=1):
            graph.add_node(_make_node(f"S!{col}{row}", None, value))
            graph.add_edge("S!Z1", f"S!{col}{row}")
    if shaped:
        graph.formula_shapes = warm_formula_shapes(graph)
    return graph


def _eval(graph: DependencyGraph) -> object:
    with FormulaEvaluator(graph) as ev:
        return ev.evaluate(["S!Z1"])["S!Z1"]


def test_sumifs_workbook_end_to_end(tmp_path: Path) -> None:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    rows = [("a", 1, 10), ("a", 2, 20), ("b", 2, 5), ("a", 3, 7)]
    for i, (key, num, val) in enumerate(rows, start=1):
        ws[f"A{i}"], ws[f"B{i}"], ws[f"C{i}"] = key, num, val
    ws["D1"] = '=SUMIFS(C1:C4,A1:A4,"a",B1:B4,">1")'
    ws["D2"] = "=SUMIFS(C1:C4,B1:B4,2)"
    path = tmp_path / "sumifs.xlsx"
    wb.save(path)

    graph = create_dependency_graph(path, ["S!D1", "S!D2"], load_values=False)
    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate(["S!D1", "S!D2"]) == {"S!D1": 27.0, "S!D2": 25.0}


shaped_ids = pytest.mark.parametrize("shaped", [False, True], ids=["ast", "shape_eval"])

_DATA: dict[str, list[object]] = {
    "A": ["a", "a", "b", "a"],
    "B": [1, 2, 2, 3],
    "C": [10, 20, 5, 7],
}


@shaped_ids
def test_two_pairs(shaped: bool) -> None:
    graph = _graph(_DATA, '=SUMIFS(S!C1:C4,S!A1:A4,"a",S!B1:B4,">1")', shaped=shaped)
    assert _eval(graph) == 27.0


@shaped_ids
def test_single_pair(shaped: bool) -> None:
    graph = _graph(_DATA, "=SUMIFS(S!C1:C4,S!B1:B4,2)", shaped=shaped)
    assert _eval(graph) == 25.0


@shaped_ids
def test_errors_in_unmatched_rows_do_not_propagate(shaped: bool) -> None:
    graph = _graph(
        {"A": [1, XlError.DIV, 2], "B": [1, 1, XlError.NA], "C": [10, XlError.NA, 5]},
        "=SUMIFS(S!C1:C3,S!A1:A3,1,S!B1:B3,1)",
        shaped=shaped,
    )
    assert _eval(graph) == 10.0


@shaped_ids
def test_error_in_matched_sum_cell_propagates(shaped: bool) -> None:
    graph = _graph(
        {"A": [1, 2], "C": [10, XlError.REF]}, "=SUMIFS(S!C1:C2,S!A1:A2,2)", shaped=shaped
    )
    assert _eval(graph) == XlError.REF


@shaped_ids
def test_mismatched_shape_is_value_error(shaped: bool) -> None:
    graph = _graph(_DATA, '=SUMIFS(S!C1:C4,S!A1:A4,"a",S!B1:B3,1)', shaped=shaped)
    assert _eval(graph) == XlError.VALUE


@shaped_ids
def test_error_criteria_matches_error_cells_and_yields_value_on_mismatch(shaped: bool) -> None:
    cols: dict[str, list[object]] = {
        "A": [1, XlError.NA, 2, XlError.DIV],
        "C": [10, 20, 5, 7],
        "E": [XlError.NA],
    }
    assert _eval(_graph(cols, "=SUMIFS(S!C1:C4,S!A1:A4,S!E1)", shaped=shaped)) == 20.0
    assert _eval(_graph(cols, "=SUMIFS(S!C1:C4,S!A1:A4,NA())", shaped=shaped)) == 20.0
    assert _eval(_graph(cols, "=SUMIFS(S!C1:C3,S!A1:A4,S!E1)", shaped=shaped)) == XlError.VALUE


@shaped_ids
def test_single_cell_range_ignores_unmatched_error(shaped: bool) -> None:
    cols: dict[str, list[object]] = {"A": ["b"], "C": [XlError.NA]}
    assert _eval(_graph(cols, '=SUMIFS(S!C1,S!A1,"a")', shaped=shaped)) == 0.0
