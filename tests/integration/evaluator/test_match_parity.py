"""MATCH: evaluator and generated export runtime agree on synthetic graphs (integration).

Covers lookup-style MATCH behavior via `evaluate_targets` so
evaluator↔codegen semantics do not drift.
"""

from excel_grapher import DependencyGraph, Node
from excel_grapher.core.address_keys import parse_address
from excel_grapher.evaluator.types import XlError
from tests.integration.utils.parity_harness import evaluate_targets


def _make_node(address: str, formula: str | None, value: object) -> Node:
    """Helper to create a Node from a sheet-qualified address."""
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
    """Helper to create a DependencyGraph from nodes."""
    graph = DependencyGraph()
    for node in nodes:
        graph.add_node(node)
    return graph


def test_match_parity_with_single_cell() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 1.0),
        _make_node("S!B1", "=MATCH(1, S!A1, 0)", None),
    )

    results = evaluate_targets(graph, ["S!B1"])
    assert results["S!B1"] == 1


def test_match_parity_with_error_single_cell() -> None:
    """A one-cell lookup array is a reference: Excel skips its error cell (`#N/A`)."""
    graph = _make_graph(
        _make_node("S!A1", None, XlError.VALUE),
        _make_node("S!B1", "=MATCH(TRUE, S!A1, 0)", None),
    )

    results = evaluate_targets(graph, ["S!B1"])
    assert results["S!B1"] == XlError.NA


def test_match_parity_propagates_lookup_value_error() -> None:
    """Errors in lookup_value propagate while error cells inside lookup_array are skipped."""
    graph = _make_graph(
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, 2.0),
        _make_node("S!C1", None, XlError.VALUE),
        _make_node("S!C2", None, XlError.REF),
        _make_node("S!E1", None, XlError.DIV),
        _make_node("S!E2", None, 2.0),
        _make_node("S!B1", "=MATCH(1/0, S!A1:S!A2, 0)", None),
        _make_node("S!B2", "=MATCH(S!C1, S!A1:S!A2, 0)", None),
        _make_node("S!B3", "=MATCH(S!C2, S!A1:S!A2, 1)", None),
        _make_node("S!B4", "=MATCH(2, S!E1:S!E2, 0)", None),
    )

    results = evaluate_targets(graph, ["S!B1", "S!B2", "S!B3", "S!B4"])
    assert results["S!B1"] == XlError.DIV
    assert results["S!B2"] == XlError.VALUE
    assert results["S!B3"] == XlError.REF
    assert results["S!B4"] == 2


def test_match_parity_error_precedence_over_match_type() -> None:
    """lookup_value and lookup_array errors take precedence over match_type errors."""
    graph = _make_graph(
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, 2.0),
        _make_node("S!C1", None, XlError.DIV),
        _make_node("S!D1", None, XlError.REF),
        _make_node("S!B1", '=MATCH(1/0, S!A1:S!A2, "bad")', None),
        _make_node("S!B2", "=MATCH(S!C1, S!A1:S!A2, S!D1)", None),
        _make_node("S!B3", "=MATCH(1, S!A1:S!A2, S!D1)", None),
        _make_node("S!B4", '=MATCH(1, 1/0, "bad")', None),
    )

    results = evaluate_targets(graph, ["S!B1", "S!B2", "S!B3", "S!B4"])
    assert results["S!B1"] == XlError.DIV
    assert results["S!B2"] == XlError.DIV
    assert results["S!B3"] == XlError.REF
    assert results["S!B4"] == XlError.DIV


def test_match_parity_approximate_ignores_mismatched_types() -> None:
    """Approximate MATCH compares only cells of the same Excel type (issue #1158)."""
    graph = _make_graph(
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, "x"),
        _make_node("S!A3", None, 2.0),
        _make_node("S!D1", None, 2.0),
        _make_node("S!D2", None, "x"),
        _make_node("S!D3", None, 1.0),
        _make_node("S!B1", "=MATCH(1, S!A1:S!A3, 1)", None),
        _make_node("S!B2", "=MATCH(1.5, S!A1:S!A3, 1)", None),
        _make_node("S!B3", "=MATCH(2, S!A1:S!A3, 1)", None),
        _make_node("S!B4", '=MATCH("z", S!A1:S!A3, 1)', None),
        _make_node("S!B5", "=MATCH(1.5, S!D1:S!D3, -1)", None),
        _make_node("S!B6", "=MATCH(1, S!D1:S!D3, -1)", None),
    )

    results = evaluate_targets(graph, ["S!B1", "S!B2", "S!B3", "S!B4", "S!B5", "S!B6"])
    assert results["S!B1"] == 1
    assert results["S!B2"] == 1
    assert results["S!B3"] == 3
    assert results["S!B4"] == 2
    assert results["S!B5"] == 1
    assert results["S!B6"] == 3


def test_match_parity_approximate_kb_blanks_bools_and_errors() -> None:
    """Approximate MATCH isolates KB 213476 mixed types, blanks, bools, and errors."""
    graph = _make_graph(
        # KB 213476 layout: {1, 2, 3, "b", "c"}
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, 2.0),
        _make_node("S!A3", None, 3.0),
        _make_node("S!A4", None, "b"),
        _make_node("S!A5", None, "c"),
        # Numeric strings: {"1", "2"}
        _make_node("S!C1", None, "1"),
        _make_node("S!C2", None, "2"),
        # Boolean + numbers: {1, TRUE, 2}
        _make_node("S!D1", None, 1.0),
        _make_node("S!D2", None, True),
        _make_node("S!D3", None, 2.0),
        # Interior / trailing blanks: ascending {1, None, 2, None}, descending {2, None, 1}
        _make_node("S!E1", None, 1.0),
        _make_node("S!E2", None, None),
        _make_node("S!E3", None, 2.0),
        _make_node("S!E4", None, None),
        _make_node("S!F1", None, 2.0),
        _make_node("S!F2", None, None),
        _make_node("S!F3", None, 1.0),
        # Error cell in lookup array: {1, #DIV/0!, 2}
        _make_node("S!G1", None, 1.0),
        _make_node("S!G2", None, XlError.DIV),
        _make_node("S!G3", None, 2.0),
        # Targets
        _make_node("S!B1", '=MATCH("a", S!A1:S!A5, 1)', None),
        _make_node("S!B2", "=MATCH(99999, S!A1:S!A5, 1)", None),
        _make_node("S!B3", "=MATCH(1, S!C1:S!C2, 1)", None),
        _make_node("S!B4", "=MATCH(1, S!D2, 1)", None),
        _make_node("S!B5", "=MATCH(1.5, S!D1:S!D3, 1)", None),
        _make_node("S!B6", "=MATCH(1.5, S!E1:S!E4, 1)", None),
        _make_node("S!B7", "=MATCH(5, S!E1:S!E4, 1)", None),
        _make_node("S!B8", "=MATCH(1, S!F1:S!F3, -1)", None),
        _make_node("S!B9", "=MATCH(1.5, S!G1:S!G3, 1)", None),
        _make_node("S!B10", '=MATCH("z", S!G1:S!G3, 1)', None),
    )

    targets = [f"S!B{i}" for i in range(1, 11)]
    results = evaluate_targets(graph, targets)
    assert results["S!B1"] == XlError.NA
    assert results["S!B2"] == 3
    assert results["S!B3"] == XlError.NA
    assert results["S!B4"] == XlError.NA
    assert results["S!B5"] == 1
    assert results["S!B6"] == 1
    assert results["S!B7"] == 3
    assert results["S!B8"] == 3
    assert results["S!B9"] == 1
    assert results["S!B10"] == XlError.NA


def test_match_parity_approximate_skips_error_cells() -> None:
    """Approximate MATCH (1, default, -1) skips error cells in lookup_array (#1157)."""
    graph = _make_graph(
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, XlError.DIV),
        _make_node("S!A3", None, 2.0),
        _make_node("S!C1", None, 2.0),
        _make_node("S!C2", "=1/0", None),
        _make_node("S!C3", None, 1.0),
        _make_node("S!D1", None, 1.0),
        _make_node("S!D2", None, 2.0),
        _make_node("S!D3", "=1/0", None),
        _make_node("S!E1", None, XlError.DIV),
        _make_node("S!E2", None, XlError.NA),
        _make_node("S!F1", None, 5.0),
        _make_node("S!F2", None, 0.0),
        _make_node("S!F3", None, 0.0),
        _make_node("S!B1", "=MATCH(1, S!A1:S!A3, 1)", None),
        _make_node("S!B2", "=MATCH(2, S!A1:S!A3, 1)", None),
        _make_node("S!B3", "=MATCH(1, S!A1:S!A3)", None),
        _make_node("S!B4", "=MATCH(2, S!C1:S!C3, -1)", None),
        _make_node("S!B5", "=MATCH(1, S!C1:S!C3, -1)", None),
        _make_node("S!B6", "=MATCH(5, S!D1:S!D3, 1)", None),
        _make_node("S!B7", "=MATCH(1, S!E1:S!E2, 1)", None),
        _make_node("S!B8", "=MATCH(1, S!E1:S!E2, -1)", None),
        _make_node("S!B9", "=MATCH(2, 1/(S!F1:S!F3<>0), 1)", None),
        _make_node("S!B10", "=MATCH(1.5, S!A1:S!A3)", None),
        _make_node("S!B11", "=MATCH(2, S!A1:S!A3, 0)", None),
        _make_node("S!B12", "=MATCH(1, S!C1:S!C3, 0)", None),
    )

    targets = [f"S!B{i}" for i in range(1, 13)]
    results = evaluate_targets(graph, targets)
    assert results["S!B1"] == 1
    assert results["S!B2"] == 3
    assert results["S!B3"] == 1
    assert results["S!B4"] == 1
    assert results["S!B5"] == 3
    assert results["S!B6"] == 2
    assert results["S!B7"] == XlError.NA
    assert results["S!B8"] == XlError.NA
    assert results["S!B9"] == 1
    assert results["S!B10"] == 1
    assert results["S!B11"] == 3
    assert results["S!B12"] == 3
