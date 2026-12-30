"""NPV: evaluator and generated export runtime agree on synthetic graphs (integration).

Live Excel parity for `NPV` lives in `test_statistics_excel_parity.py` (slow, run-if-available).
"""

from __future__ import annotations

import pytest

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


def test_npv_parity_blank_and_non_numeric_ranges_return_zero() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 0.05),
        # Blank range B1:B3
        _make_node("S!B1", None, None),
        _make_node("S!B2", None, None),
        _make_node("S!B3", None, None),
        # Non-numeric cells (text, empty text, booleans via formulas so export keeps types)
        _make_node("S!D1", None, "text"),
        _make_node("S!D2", '=""', None),
        _make_node("S!D3", "=1=1", None),
        _make_node("S!D4", "=1=2", None),
        # Targets
        _make_node("S!C1", "=NPV(S!A1,S!B1:B3)", None),
        _make_node("S!C2", "=NPV(S!A1,S!D1:D4)", None),
        _make_node("S!C3", "=NPV(S!A1,S!B1)", None),
        _make_node("S!C4", "=NPV(S!A1,S!D1)", None),
        _make_node("S!C5", '=NPV(S!A1,"text")', None),
        _make_node("S!C6", '=NPV(S!A1,"")', None),
        _make_node("S!C7", "=NPV(S!A1,S!B1:B3,100)", None),
    )

    results = evaluate_targets(
        graph,
        ["S!C1", "S!C2", "S!C3", "S!C4", "S!C5", "S!C6", "S!C7"],
    )
    assert results["S!C1"] == 0.0
    assert results["S!C2"] == 0.0
    assert results["S!C3"] == 0.0
    assert results["S!C4"] == 0.0
    assert results["S!C5"] == XlError.VALUE
    assert results["S!C6"] == XlError.VALUE
    assert results["S!C7"] == pytest.approx(100.0 / 1.05)


def test_npv_parity_minus_one_rate_and_error_precedence() -> None:
    graph = _make_graph(
        _make_node("S!B1", None, None),
        _make_node("S!B2", None, None),
        _make_node("S!E1", None, 100.0),
        _make_node("S!E2", "=NA()", None),
        _make_node("S!C1", "=NPV(-1,S!B1:B2)", None),
        _make_node("S!C2", "=NPV(-1,0)", None),
        _make_node("S!C3", "=NPV(-1,NA())", None),
        _make_node("S!C4", "=NPV(-1,S!B1:B2,NA())", None),
        _make_node("S!C5", "=NPV(-1,S!E1:E2)", None),
        _make_node("S!C6", '=NPV(-1,"text")', None),
        _make_node("S!C7", "=NPV(NA(),S!B1:B2)", None),
        _make_node("S!C8", "=NPV(1/0,NA())", None),
    )

    results = evaluate_targets(
        graph,
        ["S!C1", "S!C2", "S!C3", "S!C4", "S!C5", "S!C6", "S!C7", "S!C8"],
    )
    assert results["S!C1"] == XlError.DIV
    assert results["S!C2"] == XlError.DIV
    assert results["S!C3"] == XlError.NA
    assert results["S!C4"] == XlError.NA
    assert results["S!C5"] == XlError.NA
    assert results["S!C6"] == XlError.VALUE
    assert results["S!C7"] == XlError.NA
    assert results["S!C8"] == XlError.DIV
