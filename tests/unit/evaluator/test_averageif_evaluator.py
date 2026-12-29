"""AVERAGEIF through `FormulaEvaluator` including top-left-anchor resizing (#1113)."""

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


def _graph(
    keys: list[object], values: list[object], formula: str, *, shaped: bool
) -> DependencyGraph:
    """Keys in `S!A`, values in `S!B`, `formula` in `S!C1`."""
    graph = DependencyGraph()
    graph.add_node(_make_node("S!C1", formula))
    for row, (key, value) in enumerate(zip(keys, values, strict=True), start=1):
        graph.add_node(_make_node(f"S!A{row}", None, key))
        graph.add_node(_make_node(f"S!B{row}", None, value))
        graph.add_edge("S!C1", f"S!A{row}")
        graph.add_edge("S!C1", f"S!B{row}")
    if shaped:
        graph.formula_shapes = warm_formula_shapes(graph)
    return graph


def _eval(graph: DependencyGraph) -> object:
    with FormulaEvaluator(graph) as ev:
        return ev.evaluate(["S!C1"])["S!C1"]


shaped_ids = pytest.mark.parametrize("shaped", [False, True], ids=["ast", "shape_eval"])


def test_end_to_end_workbook_resizing_for_sumif_and_averageif(tmp_path: Path) -> None:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    for i, (key, val) in enumerate([(1, 10), (2, 20), (2, 5)], start=1):
        ws[f"A{i}"], ws[f"B{i}"] = key, val
    ws["B4"] = "=1/0"
    ws["C1"] = "=SUMIF(A1:A3,2,B1)"
    ws["C2"] = "=AVERAGEIF(A1:A3,2,B1:B2)"
    ws["C3"] = "=AVERAGEIF(A1:A2,2,B1:B4)"
    path = tmp_path / "averageif_resize.xlsx"
    wb.save(path)

    graph = create_dependency_graph(path, ["S!C1", "S!C2", "S!C3"], load_values=False)
    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate(["S!C1", "S!C2", "S!C3"]) == {
            "S!C1": 25.0,
            "S!C2": 12.5,
            "S!C3": 20.0,
        }


@shaped_ids
@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=AVERAGEIF(S!A1:A3,2,S!B1)", 12.5),
        ("=AVERAGEIF(S!A1:A3,2,S!B1:B2)", 12.5),
        ("=AVERAGEIF(S!A1:A3,2,S!B1:D1)", 12.5),
        ("=AVERAGEIF(S!A1:A2,2,S!B1:B3)", 20.0),
    ],
    ids=["anchor_only", "truncated", "transposed", "oversized"],
)
def test_mismatched_static_average_range_resizes_from_top_left(
    shaped: bool, formula: str, expected: float
) -> None:
    graph = _graph([1, 2, 2], [10, 20, 5], formula, shaped=shaped)
    assert _eval(graph) == expected


@shaped_ids
def test_mismatched_dynamic_average_range_fails_closed(shaped: bool) -> None:
    graph = _graph([1, 2, 2], [10, 20, 5], "=AVERAGEIF(S!A1:A3,2,OFFSET(S!B1,0,0))", shaped=shaped)
    with pytest.raises(NotImplementedError, match="AVERAGEIF average_range shape"):
        _eval(graph)


@shaped_ids
def test_boundary_overflow_clips_in_evaluator(shaped: bool) -> None:
    graph = DependencyGraph()
    graph.add_node(_make_node("S!C1", '=AVERAGEIF(S!A1:A4,">0",S!B1048575)'))
    for row in range(1, 5):
        graph.add_node(_make_node(f"S!A{row}", None, row))
        graph.add_edge("S!C1", f"S!A{row}")
    graph.add_node(_make_node("S!B1048575", None, 100))
    graph.add_node(_make_node("S!B1048576", None, 200))
    graph.add_edge("S!C1", "S!B1048575")
    graph.add_edge("S!C1", "S!B1048576")
    if shaped:
        graph.formula_shapes = warm_formula_shapes(graph)
    assert _eval(graph) == 150.0


@shaped_ids
def test_error_in_matched_average_cell_propagates(shaped: bool) -> None:
    graph = _graph([1, 2], [10, XlError.REF], "=AVERAGEIF(S!A1:A2,2,S!B1)", shaped=shaped)
    assert _eval(graph) == XlError.REF
