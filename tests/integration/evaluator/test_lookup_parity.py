"""LOOKUP: evaluator and generated export runtime agree on synthetic graphs (integration).

Exercises vector lookup parity with `evaluate_targets` across
representative formulas and error paths.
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


def test_vlookup_parity_exact_and_approximate() -> None:
    graph = _make_graph(
        # Table: A1:B5
        _make_node("S!A1", None, 10),
        _make_node("S!A2", None, 20),
        _make_node("S!A3", None, 30),
        _make_node("S!A4", None, 40),
        _make_node("S!A5", None, 50),
        _make_node("S!B1", None, "ten"),
        _make_node("S!B2", None, "twenty"),
        _make_node("S!B3", None, "thirty"),
        _make_node("S!B4", None, "forty"),
        _make_node("S!B5", None, "fifty"),
        # Exact match
        _make_node("S!C1", "=VLOOKUP(20, S!A1:B5, 2, FALSE)", None),
        _make_node("S!C2", "=VLOOKUP(25, S!A1:B5, 2, FALSE)", None),
        # Approximate match (range_lookup=TRUE)
        _make_node("S!C3", "=VLOOKUP(25, S!A1:B5, 2, TRUE)", None),
        _make_node("S!C4", "=VLOOKUP(5, S!A1:B5, 2, TRUE)", None),
        _make_node("S!C5", "=VLOOKUP(100, S!A1:B5, 2, TRUE)", None),
        # Return column 1
        _make_node("S!C6", "=VLOOKUP(30, S!A1:B5, 1, FALSE)", None),
        # Case-insensitive string lookup
        _make_node("S!D1", None, "Alpha"),
        _make_node("S!D2", None, "Beta"),
        _make_node("S!D3", None, "Gamma"),
        _make_node("S!E1", None, 1),
        _make_node("S!E2", None, 2),
        _make_node("S!E3", None, 3),
        _make_node("S!F1", '=VLOOKUP("alpha", S!D1:E3, 2, FALSE)', None),
    )

    results = evaluate_targets(graph, ["S!C1", "S!C2", "S!C3", "S!C4", "S!C5", "S!C6", "S!F1"])
    assert results["S!C1"] == "twenty"
    assert results["S!C2"] == XlError.NA
    assert results["S!C3"] == "twenty"
    assert results["S!C4"] == XlError.NA
    assert results["S!C5"] == "fifty"
    assert results["S!C6"] == 30
    assert results["S!F1"] == 1


def test_lookup_parity_vector_and_array_forms() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 1),
        _make_node("S!A2", None, 2),
        _make_node("S!A3", None, 3),
        _make_node("S!B1", None, 10),
        _make_node("S!B2", None, 20),
        _make_node("S!B3", None, 30),
        _make_node("S!C1", "=LOOKUP(2.5, S!A1:A3, S!B1:B3)", None),
        _make_node("S!C2", "=LOOKUP(0.5, S!A1:A3, S!B1:B3)", None),
        _make_node("S!C3", "=LOOKUP(5, S!A1:A3, S!B1:B3)", None),
        _make_node("S!C4", "=LOOKUP(2, S!A1:A3)", None),
        _make_node("S!D1", None, 1),
        _make_node("S!D2", None, 2),
        _make_node("S!D3", None, 3),
        _make_node("S!E1", None, 10),
        _make_node("S!E2", None, 20),
        _make_node("S!E3", None, 30),
        _make_node("S!F1", "=LOOKUP(2.5, S!D1:E3)", None),
        _make_node("S!G1", None, 1),
        _make_node("S!H1", None, 2),
        _make_node("S!I1", None, 3),
        _make_node("S!G2", None, 10),
        _make_node("S!H2", None, 20),
        _make_node("S!I2", None, 30),
        _make_node("S!J1", "=LOOKUP(2.5, S!G1:I2)", None),
    )

    results = evaluate_targets(graph, ["S!C1", "S!C2", "S!C3", "S!C4", "S!F1", "S!J1"])
    assert results["S!C1"] == 20
    assert results["S!C2"] == XlError.NA
    assert results["S!C3"] == 30
    assert results["S!C4"] == 2
    assert results["S!F1"] == 20
    assert results["S!J1"] == 20


def test_lookup_last_nonzero_idiom_parity() -> None:
    """``LOOKUP(2, 1/(rng<>0), rng)`` skips ``#DIV/0!`` in the lookup vector (#504)."""
    graph = _make_graph(
        _make_node("S!A1", None, 5),
        _make_node("S!A2", None, 0),
        _make_node("S!A3", None, 7),
        _make_node("S!B1", "=LOOKUP(2,1/(S!A1:S!A3<>0),S!A1:S!A3)", None),
    )
    results = evaluate_targets(graph, ["S!B1"])
    assert results["S!B1"] == 7


def test_approximate_vlookup_hlookup_lookup_ignore_mismatched_types_parity() -> None:
    """Approximate VLOOKUP, HLOOKUP, and LOOKUP isolate types (issue #1158)."""
    graph = _make_graph(
        # Vertical mixed table: A1:C3
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, "x"),
        _make_node("S!A3", None, 2.0),
        _make_node("S!C1", None, "a"),
        _make_node("S!C2", None, "text"),
        _make_node("S!C3", None, "b"),
        # Horizontal mixed table: E1:G2
        _make_node("S!E1", None, 1.0),
        _make_node("S!F1", None, "x"),
        _make_node("S!G1", None, 2.0),
        _make_node("S!E2", None, "a"),
        _make_node("S!F2", None, "text"),
        _make_node("S!G2", None, "b"),
        # Targets
        _make_node("S!D1", "=VLOOKUP(1, S!A1:S!C3, 3, TRUE)", None),
        _make_node("S!D2", "=VLOOKUP(1.5, S!A1:S!C3, 3, TRUE)", None),
        _make_node("S!D3", "=VLOOKUP(2, S!A1:S!C3, 3, TRUE)", None),
        _make_node("S!D4", '=VLOOKUP("z", S!A1:S!C3, 3, TRUE)', None),
        _make_node("S!D5", "=HLOOKUP(1, S!E1:S!G2, 2, TRUE)", None),
        _make_node("S!D6", "=HLOOKUP(1.5, S!E1:S!G2, 2, TRUE)", None),
        _make_node("S!D7", "=HLOOKUP(2, S!E1:S!G2, 2, TRUE)", None),
        _make_node("S!D8", '=HLOOKUP("z", S!E1:S!G2, 2, TRUE)', None),
        _make_node("S!D9", "=LOOKUP(1.5, S!A1:S!A3, S!C1:S!C3)", None),
        _make_node("S!D10", '=LOOKUP("z", S!A1:S!A3, S!C1:S!C3)', None),
    )

    results = evaluate_targets(
        graph,
        ["S!D1", "S!D2", "S!D3", "S!D4", "S!D5", "S!D6", "S!D7", "S!D8", "S!D9", "S!D10"],
    )
    assert results["S!D1"] == "a"
    assert results["S!D2"] == "a"
    assert results["S!D3"] == "b"
    assert results["S!D4"] == "text"
    assert results["S!D5"] == "a"
    assert results["S!D6"] == "a"
    assert results["S!D7"] == "b"
    assert results["S!D8"] == "text"
    assert results["S!D9"] == "a"
    assert results["S!D10"] == "text"


def test_approximate_lookups_blanks_and_errors_parity() -> None:
    """Trailing blanks, error keys, and LOOKUP lookup_value errors stay in parity."""
    graph = _make_graph(
        # Trailing blank vertical table: A1:B4
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, 2.0),
        _make_node("S!A3", None, 3.0),
        _make_node("S!A4", None, None),
        _make_node("S!B1", None, 10.0),
        _make_node("S!B2", None, 20.0),
        _make_node("S!B3", None, 30.0),
        _make_node("S!B4", None, 40.0),
        # Error-key vertical table: C1:D3
        _make_node("S!C1", None, 1.0),
        _make_node("S!C2", None, XlError.DIV),
        _make_node("S!C3", None, 2.0),
        _make_node("S!D1", None, "a"),
        _make_node("S!D2", None, "err"),
        _make_node("S!D3", None, "b"),
        # Error-key horizontal table: E1:G2
        _make_node("S!E1", None, 1.0),
        _make_node("S!F1", None, XlError.DIV),
        _make_node("S!G1", None, 2.0),
        _make_node("S!E2", None, "a"),
        _make_node("S!F2", None, "err"),
        _make_node("S!G2", None, "b"),
        # Targets
        _make_node("S!H1", "=VLOOKUP(5, S!A1:S!B4, 2, TRUE)", None),
        _make_node("S!H2", "=VLOOKUP(1.5, S!C1:S!D3, 2, TRUE)", None),
        _make_node("S!H3", '=VLOOKUP("z", S!C1:S!D3, 2, TRUE)', None),
        _make_node("S!H4", "=HLOOKUP(1.5, S!E1:S!G2, 2, TRUE)", None),
        _make_node("S!H5", '=HLOOKUP("z", S!E1:S!G2, 2, TRUE)', None),
        _make_node("S!H6", "=LOOKUP(1/0, S!A1:S!A3, S!B1:S!B3)", None),
    )

    results = evaluate_targets(graph, ["S!H1", "S!H2", "S!H3", "S!H4", "S!H5", "S!H6"])
    assert results["S!H1"] == 30.0
    assert results["S!H2"] == "a"
    assert results["S!H3"] == XlError.NA
    assert results["S!H4"] == "a"
    assert results["S!H5"] == XlError.NA
    assert results["S!H6"] == XlError.DIV


def test_vlookup_and_hlookup_approximate_skip_error_cells_parity() -> None:
    """Approximate VLOOKUP and HLOOKUP skip error cells in the lookup vector (#1157)."""
    graph = _make_graph(
        # Vertical table: A1:C3
        _make_node("S!A1", None, 1.0),
        _make_node("S!A2", None, XlError.DIV),
        _make_node("S!A3", None, 2.0),
        _make_node("S!C1", None, "a"),
        _make_node("S!C2", None, "err"),
        _make_node("S!C3", None, "b"),
        # Trailing formula error in vertical table: E1:F3
        _make_node("S!E1", None, 1.0),
        _make_node("S!E2", None, 2.0),
        _make_node("S!E3", "=1/0", None),
        _make_node("S!F1", None, "first"),
        _make_node("S!F2", None, "second"),
        _make_node("S!F3", None, "bad"),
        # Horizontal table: A5:C6
        _make_node("S!A5", None, 1.0),
        _make_node("S!B5", "=1/0", None),
        _make_node("S!C5", None, 2.0),
        _make_node("S!A6", None, "a"),
        _make_node("S!B6", None, "err"),
        _make_node("S!C6", None, "b"),
        # Vertical table with middle formula error: G1:H3
        _make_node("S!G1", None, 1.0),
        _make_node("S!G2", "=1/0", None),
        _make_node("S!G3", None, 2.0),
        _make_node("S!H1", None, "a"),
        _make_node("S!H2", None, "err"),
        _make_node("S!H3", None, "b"),
        # Queries
        _make_node("S!D1", "=VLOOKUP(1, S!A1:S!C3, 3, TRUE)", None),
        _make_node("S!D2", "=VLOOKUP(2, S!A1:S!C3, 3, TRUE)", None),
        _make_node("S!D3", "=VLOOKUP(1, S!A1:S!C3, 3, FALSE)", None),
        _make_node("S!D4", "=VLOOKUP(5, S!E1:S!F3, 2, TRUE)", None),
        _make_node("S!D5", "=HLOOKUP(1, S!A5:S!C6, 2, TRUE)", None),
        _make_node("S!D6", "=HLOOKUP(2, S!A5:S!C6, 2, TRUE)", None),
        _make_node("S!D7", "=HLOOKUP(1, S!A5:S!C6, 2, FALSE)", None),
        _make_node("S!D8", "=VLOOKUP(2, S!G1:S!H3, 2, FALSE)", None),
        _make_node("S!D9", "=HLOOKUP(2, S!A5:S!C6, 2, FALSE)", None),
    )

    targets = [f"S!D{i}" for i in range(1, 10)]
    results = evaluate_targets(graph, targets)
    assert results["S!D1"] == "a"
    assert results["S!D2"] == "b"
    assert results["S!D3"] == "a"
    assert results["S!D4"] == "second"
    assert results["S!D5"] == "a"
    assert results["S!D6"] == "b"
    assert results["S!D7"] == "a"
    assert results["S!D8"] == "b"
    assert results["S!D9"] == "b"
