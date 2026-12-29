"""YEAR, MONTH, and DAY: evaluator and generated export agree on synthetic graphs (integration)."""

from __future__ import annotations

from datetime import datetime

from excel_grapher import DependencyGraph, Node, XlError
from excel_grapher.core.address_keys import parse_address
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


def test_year_month_day_parity() -> None:
    """YEAR, MONTH, DAY match across FormulaEvaluator and inverted-tree export."""
    graph = _make_graph(
        _make_node("S!D1", None, datetime(2028, 8, 15)),
        _make_node("S!A2", None, 46980.75),
        _make_node("S!A3", None, 60),
        _make_node("S!A4", None, 0),
        _make_node("S!A5", None, -1),
        _make_node("S!A6", None, "bad"),
        _make_node("S!B1", "=YEAR(S!D1)-2017", None),
        _make_node("S!B2", "=MONTH(S!D1)", None),
        _make_node("S!B3", "=DAY(S!D1)", None),
        _make_node("S!B4", "=YEAR(S!A2)", None),
        _make_node("S!B5", "=MONTH(S!A2)", None),
        _make_node("S!B6", "=DAY(S!A2)", None),
        _make_node("S!B7", "=YEAR(S!A3)", None),
        _make_node("S!B8", "=MONTH(S!A3)", None),
        _make_node("S!B9", "=DAY(S!A3)", None),
        _make_node("S!B10", "=YEAR(S!A4)", None),
        _make_node("S!B11", "=MONTH(S!A4)", None),
        _make_node("S!B12", "=DAY(S!A4)", None),
        _make_node("S!B13", "=YEAR(S!A5)", None),
        _make_node("S!B14", "=MONTH(S!A6)", None),
        _make_node("S!B15", "=DAY(#REF!)", None),
        _make_node("S!B16", "=YEAR(S!D1+0)", None),
        _make_node("S!B17", "=S!D1+1", None),
        _make_node("S!B18", "=YEAR(S!D1)+S!D1", None),
        _make_node("S!B19", "=YEAR()", None),
        _make_node("S!B20", "=YEAR(S!D1,S!D1)", None),
    )
    for row, src in (
        (1, "S!D1"),
        (2, "S!D1"),
        (3, "S!D1"),
        (4, "S!A2"),
        (5, "S!A2"),
        (6, "S!A2"),
        (7, "S!A3"),
        (8, "S!A3"),
        (9, "S!A3"),
        (10, "S!A4"),
        (11, "S!A4"),
        (12, "S!A4"),
        (13, "S!A5"),
        (14, "S!A6"),
        (16, "S!D1"),
        (17, "S!D1"),
        (18, "S!D1"),
        (20, "S!D1"),
    ):
        graph.add_edge(f"S!B{row}", src)

    targets = [f"S!B{i}" for i in range(1, 21)]
    results = evaluate_targets(graph, targets)
    assert results["S!B1"] == 11
    assert results["S!B2"] == 8
    assert results["S!B3"] == 15
    assert results["S!B4"] == 2028
    assert results["S!B5"] == 8
    assert results["S!B6"] == 15
    assert results["S!B7"] == 1900
    assert results["S!B8"] == 2
    assert results["S!B9"] == 29
    assert results["S!B10"] == 1900
    assert results["S!B11"] == 1
    assert results["S!B12"] == 0
    assert results["S!B13"] == XlError.NUM
    assert results["S!B14"] == XlError.VALUE
    assert results["S!B15"] == XlError.REF
    assert results["S!B16"] == 2028
    assert results["S!B17"] == 46981.0
    assert results["S!B18"] == 49008.0
    assert results["S!B19"] == XlError.VALUE
    assert results["S!B20"] == XlError.VALUE
