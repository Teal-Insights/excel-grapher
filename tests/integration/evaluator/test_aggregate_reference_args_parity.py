"""Aggregates treat single-cell references like ranges: evaluator ↔ export parity.

Excel coerces numeric text and booleans typed directly as arguments (`SUM("2", TRUE)`)
but ignores them inside references (`SUM(A2)` where A2 holds `"2"`). A bare cell
reference or a 1x1 range is a reference. Live Excel parity for these cases lives in
`test_aggregates_excel_parity.py` (slow, run-if-available).
"""

from __future__ import annotations

from excel_grapher import DependencyGraph, Node
from excel_grapher.core.address_keys import parse_address
from excel_grapher.evaluator.types import XlError
from tests.integration.utils.parity_harness import evaluate_targets


def _make_node(address: str, formula: str | None, value: object) -> Node:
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


def _make_graph(*nodes: Node) -> DependencyGraph:
    graph = DependencyGraph()
    for node in nodes:
        graph.add_node(node)
    return graph


def _mixed_leaves() -> tuple[Node, ...]:
    # Numeric text and booleans come from formulas: typed export inputs would
    # coerce literal `"100"` / `TRUE` leaves to numbers before `SUM` sees them.
    return (
        _make_node("S!A1", None, 4.0),
        _make_node("S!A2", '="1"&"00"', None),
        _make_node("S!A3", "=1=1", None),
        _make_node("S!A4", None, "text"),
    )


def test_sum_ignores_text_and_bool_in_single_cell_refs() -> None:
    graph = _make_graph(
        *_mixed_leaves(),
        _make_node("S!C1", "=SUM(S!A2,S!A3)", None),
        _make_node("S!C2", "=SUM(S!A1,S!A2)", None),
        _make_node("S!C3", "=SUM(S!A4:S!A4)", None),
        _make_node("S!C4", '=SUM(4,"100",TRUE)', None),
    )
    results = evaluate_targets(graph, ["S!C1", "S!C2", "S!C3", "S!C4"])
    assert results["S!C1"] == 0.0
    assert results["S!C2"] == 4.0
    assert results["S!C3"] == 0.0
    assert results["S!C4"] == 105.0


def test_average_min_max_over_non_numeric_single_cell_refs() -> None:
    graph = _make_graph(
        *_mixed_leaves(),
        _make_node("S!C1", "=AVERAGE(S!A2,S!A3)", None),
        _make_node("S!C2", "=MIN(S!A2,S!A3)", None),
        _make_node("S!C3", "=MAX(S!A2,S!A3)", None),
        _make_node("S!C4", "=MAX(S!A4:S!A4)", None),
        _make_node("S!C5", "=AVERAGE(S!A1,S!A3)", None),
    )
    results = evaluate_targets(graph, ["S!C1", "S!C2", "S!C3", "S!C4", "S!C5"])
    assert results["S!C1"] == XlError.DIV
    assert results["S!C2"] == 0.0
    assert results["S!C3"] == 0.0
    assert results["S!C4"] == 0.0
    assert results["S!C5"] == 4.0
