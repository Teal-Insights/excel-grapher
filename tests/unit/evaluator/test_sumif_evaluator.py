"""SUMIF through `FormulaEvaluator` (#1103)."""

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


def test_issue_1103_reproduction(tmp_path: Path) -> None:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    for i, (key, val) in enumerate([(1, 10), (2, 20), (2, 5)], start=1):
        ws[f"A{i}"], ws[f"B{i}"] = key, val
    ws["C1"] = "=SUMIF(A1:A3,2,B1:B3)"
    ws["C2"] = "=SUM(B1:B3)"
    path = tmp_path / "sumif.xlsx"
    wb.save(path)

    graph = create_dependency_graph(path, ["S!C1", "S!C2"], load_values=False)
    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate(["S!C1", "S!C2"]) == {"S!C1": 25.0, "S!C2": 35.0}


shaped_ids = pytest.mark.parametrize("shaped", [False, True], ids=["ast", "shape_eval"])


@shaped_ids
def test_sum_range(shaped: bool) -> None:
    graph = _graph([1, 2, 2], [10, 20, 5], '=SUMIF(S!A1:A3,">1",S!B1:B3)', shaped=shaped)
    assert _eval(graph) == 25.0


@shaped_ids
def test_omitted_sum_range(shaped: bool) -> None:
    graph = _graph([1, 2, 3], [0, 0, 0], '=SUMIF(S!A1:A3,">1")', shaped=shaped)
    assert _eval(graph) == 5.0


@shaped_ids
def test_errors_in_unmatched_rows_do_not_propagate(shaped: bool) -> None:
    graph = _graph(
        [1, XlError.DIV, 2],
        [10, XlError.NA, 5],
        "=SUMIF(S!A1:A3,2,S!B1:B3)",
        shaped=shaped,
    )
    assert _eval(graph) == 5.0


@shaped_ids
def test_error_in_matched_sum_cell_propagates(shaped: bool) -> None:
    graph = _graph([1, 2], [10, XlError.REF], "=SUMIF(S!A1:A2,2,S!B1:B2)", shaped=shaped)
    assert _eval(graph) == XlError.REF


@shaped_ids
@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=SUMIF(S!A1:A3,2,S!B1)", 25.0),
        ("=SUMIF(S!A1:A3,2,S!B1:B2)", 25.0),
        ("=SUMIF(S!A1:A3,2,S!B1:D1)", 25.0),
        ("=SUMIF(S!A1:A2,2,S!B1:B3)", 20.0),
    ],
    ids=["anchor_only", "truncated", "transposed", "oversized"],
)
def test_mismatched_static_sum_range_resizes_from_top_left(
    shaped: bool, formula: str, expected: float
) -> None:
    graph = _graph([1, 2, 2], [10, 20, 5], formula, shaped=shaped)
    assert _eval(graph) == expected


@shaped_ids
def test_mismatched_dynamic_sum_range_fails_closed(shaped: bool) -> None:
    """Dynamic 3rd arg whose shape differs from criteria range still fails closed."""
    graph = _graph([1, 2, 2], [10, 20, 5], "=SUMIF(S!A1:A3,2,OFFSET(S!B1,0,0))", shaped=shaped)
    with pytest.raises(NotImplementedError, match="SUMIF sum_range shape"):
        _eval(graph)


@shaped_ids
def test_same_shape_dynamic_sum_range_works(shaped: bool) -> None:
    graph = _graph([1, 2, 2], [10, 20, 5], "=SUMIF(S!A1:A3,2,OFFSET(S!B1:B3,0,0))", shaped=shaped)
    assert _eval(graph) == 25.0
