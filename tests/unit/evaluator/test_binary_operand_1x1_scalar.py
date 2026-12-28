"""1x1 range operands of binary ops must resolve to scalars (issue #421).

Excel collapses a single-cell reference (including INDEX returning one cell)
to its value in scalar context. Materializing 1x1 ranges as arrays makes
`IF(INDEX(...)="Yes", ...)` return `#VALUE!`, and `IFERROR` then silently
substitutes the fallback.
"""

from __future__ import annotations

import pytest
import xlsxwriter

from excel_grapher import DependencyGraph, FormulaEvaluator, Node, create_dependency_graph
from excel_grapher.core.address_keys import parse_address
from excel_grapher.core.types import XlError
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


def test_literal_1x1_range_unary_and_broadcast_parity() -> None:
    """Evaluator and export agree on literal 1x1 range operator formulas."""
    graph = _make_graph(
        _make_node("S!A1", None, "Yes"),
        _make_node("S!A2", None, "x"),
        _make_node("S!A3", None, "y"),
        _make_node("S!A4", None, 5),
        _make_node("S!B1", None, 10),
        _make_node("S!B2", None, 20),
        _make_node("S!B3", None, 30),
        _make_node("S!C1", '=IF(S!A1:S!A1="Yes",1,2)', None),
        _make_node("S!C2", '=SUM((S!A1:S!A1="x")*S!B1:S!B3)', None),
        _make_node("S!C3", "=-(S!A4:S!A4)", None),
        _make_node("S!C4", '=SUM((S!A1:S!A1="Yes")*S!B1:S!B3)', None),
    )
    results = evaluate_targets(graph, ["S!C1", "S!C2", "S!C3", "S!C4"])
    assert results == {
        "S!C1": 1,
        "S!C2": 0.0,
        "S!C3": -5.0,
        "S!C4": 60.0,
    }


def test_index_binary_ops_eval_codegen_parity(tmp_path) -> None:
    """Evaluator and export agree on INDEX 1x1 binary-op formulas from issue #421."""
    workbook = tmp_path / "mcve_1x1_ranges.xlsx"
    writer = xlsxwriter.Workbook(workbook)
    worksheet = writer.add_worksheet("S")
    worksheet.write_string(0, 0, "Yes")
    worksheet.write_string(1, 0, "No")
    worksheet.write_formula(0, 1, '=IF(INDEX(A1:A2,1,1)="Yes",1,2)', None, 1)
    worksheet.write_formula(
        1,
        1,
        '=IFERROR(IF(INDEX(A1:A2,1,1)="Yes","Yes",""),"")',
        None,
        "Yes",
    )
    worksheet.write_formula(2, 1, "=INDEX(A1:A2,2,1)&INDEX(A1:A2,1,1)", None, "NoYes")
    writer.close()

    cells = ["S!B1", "S!B2", "S!B3"]
    graph = create_dependency_graph(workbook, cells, load_values=True)
    results = evaluate_targets(graph, cells)
    assert results == {
        "S!B1": 1,
        "S!B2": "Yes",
        "S!B3": "NoYes",
    }


def test_1x1_range_index_match_and_lookups_parity(tmp_path) -> None:
    """Evaluator and export agree on 1x1 ranges in INDEX/MATCH/XLOOKUP/LOOKUP/VLOOKUP/HLOOKUP (#1135)."""
    workbook = tmp_path / "blend_o38_1x1.xlsx"
    writer = xlsxwriter.Workbook(workbook)
    ws = writer.add_worksheet("S")
    # Row indices are 0-based in xlsxwriter: M=12, N=13, O=14; row 10 -> 9, 37 -> 36, 38 -> 37, 39 -> 38
    ws.write_number(9, 12, 1)
    ws.write_number(9, 13, 0.01)
    ws.write_number(9, 14, 0.01)
    ws.write_number(36, 12, 28)
    ws.write_number(36, 13, 0.04)
    ws.write_number(36, 14, 0.04)
    ws.write_number(37, 12, 29)
    ws.write_formula(37, 13, '=""', None, "")
    ws.write_number(38, 12, 30)
    ws.write_number(38, 13, 0.0436)
    ws.write_number(38, 15, 0.0)  # P39 = 0 for non-matching case

    ws.write_formula(0, 0, "=INDEX(N39:N$39,MATCH(TRUE,INDEX((N39:N$39<>0),0),0))", None, 0.0436)
    ws.write_formula(1, 0, "=INDEX(N39:N39,MATCH(TRUE,INDEX((N39:N39<>0),0),0))", None, 0.0436)
    ws.write_formula(2, 0, "=INDEX(P39:P$39,MATCH(TRUE,INDEX((P39:P$39<>0),0),0))")
    ws.write_formula(3, 0, "=_xlfn.XLOOKUP(0.0436,N39:$N$39,M39:$M$39)", None, 30)
    ws.write_formula(4, 0, "=_xlfn.XLOOKUP(0.0436,N39:N39,M39:M39)", None, 30)
    ws.write_formula(5, 0, "=LOOKUP(2,1/(N39:N$39<>0),N39:N$39)", None, 0.0436)
    ws.write_formula(6, 0, "=LOOKUP(2,1/(N39:N39<>0),N39:N39)", None, 0.0436)
    ws.write_formula(7, 0, "=VLOOKUP(0.0436,N39:$N$39,1,FALSE)", None, 0.0436)
    ws.write_formula(8, 0, "=HLOOKUP(0.0436,N39:$N$39,1,FALSE)", None, 0.0436)
    ws.write_formula(9, 0, "=INDEX(N39:N$39,0)", None, 0.0436)
    ws.write_formula(10, 0, "=INDEX((N39:N$39<>0),0)", None, True)
    ws.write_formula(11, 0, "=LOOKUP(2,1/(P39:P$39<>0),P39:P$39)")
    ws.write_formula(12, 0, "=_xlfn.XLOOKUP(TRUE,(N39:N$39<>0),M39:$M$39)", None, 30)
    ws.write_formula(13, 0, "=MATCH(TRUE,(N39:N$39<>0),0)", None, 1)
    ws.write_formula(
        37,
        14,
        '=IF(N38="",O37+(INDEX(N39:N$39,MATCH(TRUE,INDEX((N39:N$39<>0),0),0))-LOOKUP(2,1/(N$10:N37<>0),N$10:N37))/(_xlfn.XLOOKUP(INDEX(N39:N$39,MATCH(TRUE,INDEX((N39:N$39<>0),0),0)),N39:$N$39,M39:$M$39)-_xlfn.XLOOKUP(LOOKUP(2,1/(N$10:N37<>0),N$10:N37),$N$10:N37,$M$10:M37)),N38)',
        None,
        0.0418,
    )
    writer.close()

    targets = [
        "S!A1",
        "S!A2",
        "S!A3",
        "S!A4",
        "S!A5",
        "S!A6",
        "S!A7",
        "S!A8",
        "S!A9",
        "S!A10",
        "S!A11",
        "S!A12",
        "S!A13",
        "S!A14",
        "S!O38",
    ]
    graph = create_dependency_graph(
        workbook, targets, load_values=True, use_cached_dynamic_refs=True
    )
    results = evaluate_targets(graph, targets)
    assert results["S!A1"] == pytest.approx(0.0436)
    assert results["S!A2"] == pytest.approx(0.0436)
    assert results["S!A3"] == XlError.NA
    assert results["S!A4"] == 30
    assert results["S!A5"] == 30
    assert results["S!A6"] == pytest.approx(0.0436)
    assert results["S!A7"] == pytest.approx(0.0436)
    assert results["S!A8"] == pytest.approx(0.0436)
    assert results["S!A9"] == pytest.approx(0.0436)
    assert results["S!A10"] == pytest.approx(0.0436)
    assert results["S!A11"] is True
    assert results["S!A12"] == XlError.NA
    assert results["S!A13"] == 30
    assert results["S!A14"] == 1
    assert results["S!O38"] == pytest.approx(0.0418)

    shaped_graph = create_dependency_graph(
        workbook,
        targets,
        load_values=True,
        use_cached_dynamic_refs=True,
        warm_formula_shapes=True,
    )
    with FormulaEvaluator(shaped_graph) as ev:
        assert ev.evaluate(targets) == results


def test_mixed_anchor_1x1_range_scalar_and_broadcast_parity(tmp_path) -> None:
    """Mixed relative/absolute 1x1 ranges (e.g. A1:A$1) behave as scalars in IF/unary/broadcast."""
    workbook = tmp_path / "mixed_anchor_1x1.xlsx"
    writer = xlsxwriter.Workbook(workbook)
    ws = writer.add_worksheet("S")
    ws.write_string(0, 0, "Yes")
    ws.write_number(3, 0, 5)
    ws.write_number(0, 1, 10)
    ws.write_number(1, 1, 20)
    ws.write_number(2, 1, 30)
    ws.write_formula(0, 2, '=IF(A1:A$1="Yes",1,2)', None, 1)
    ws.write_formula(1, 2, '=SUM((A1:A$1="Yes")*B1:B3)', None, 60)
    ws.write_formula(2, 2, "=-(A4:A$4)", None, -5)
    writer.close()

    targets = ["S!C1", "S!C2", "S!C3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    results = evaluate_targets(graph, targets)
    assert results == {
        "S!C1": 1,
        "S!C2": 60.0,
        "S!C3": -5.0,
    }


def test_1x1_lookup_range_preserves_lazy_error_skip_parity(tmp_path) -> None:
    """1x1 ranges in XLOOKUP/MATCH skip errors and stay lazy in both evaluator and export."""
    workbook = tmp_path / "lazy_1x1_lookup.xlsx"
    writer = xlsxwriter.Workbook(workbook)
    ws = writer.add_worksheet("S")
    ws.write_number(0, 0, 5)  # A1
    ws.write_formula(0, 4, "=1/0")  # E1 (#DIV/0!)
    ws.write_number(0, 5, 10)  # F1
    ws.write_formula(0, 1, "=_xlfn.XLOOKUP(5,E1:E1,F1:F1)")
    ws.write_formula(1, 1, "=_xlfn.XLOOKUP(99,A1:A1,E1:E1)")
    ws.write_formula(2, 1, "=MATCH(5,E1:E1,0)")
    writer.close()

    targets = ["S!B1", "S!B2", "S!B3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    results = evaluate_targets(graph, targets)
    assert results == {
        "S!B1": XlError.NA,
        "S!B2": XlError.NA,
        "S!B3": XlError.NA,
    }
