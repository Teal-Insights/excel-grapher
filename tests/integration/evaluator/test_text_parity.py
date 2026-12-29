"""TEXT: evaluator and generated export runtime agree on synthetic graphs (integration).

Live Excel parity for `TEXT` lives in `test_text_excel_parity.py` (slow, run-if-available).
"""

from __future__ import annotations

from pathlib import Path

from fastpyxl import Workbook

from excel_grapher import DependencyGraph, Node, XlError
from excel_grapher.core.address_keys import parse_address
from excel_grapher.grapher import create_dependency_graph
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


def test_text_hash_format_parity() -> None:
    """TEXT(value, '#') rounds halves away from zero and suppresses zero/blank."""
    graph = _make_graph(
        _make_node("S!A1", None, None),
        _make_node("S!A3", None, "abc"),
        _make_node("S!A4", None, "3.7"),
        _make_node("S!A5", None, "0"),
        _make_node("S!A7", None, True),
        _make_node("S!B1", '=TEXT(0, "#")', None),
        _make_node("S!B2", '=TEXT(3.7, "#")', None),
        _make_node("S!B3", '=TEXT(S!A1, "#")', None),
        _make_node("S!B4", '=TEXT(0.4, "#")', None),
        _make_node("S!B5", '=TEXT(-0.4, "#")', None),
        _make_node("S!B6", '=TEXT(0.5, "#")', None),
        _make_node("S!B7", '=TEXT(-0.5, "#")', None),
        _make_node("S!B8", '=TEXT(2.5, "#")', None),
        _make_node("S!B9", '=TEXT(-2.5, "#")', None),
        _make_node("S!B10", '=TEXT(-3.7, "#")', None),
        _make_node("S!B11", '=TEXT(1234.5, "#")', None),
        _make_node("S!B12", '=TEXT(S!A3, "#")', None),
        _make_node("S!B13", '=TEXT(S!A4, "#")', None),
        _make_node("S!B14", '=TEXT(S!A5, "#")', None),
        _make_node("S!B15", '=TEXT(S!A7, "#")', None),
        _make_node("S!B16", '=TEXT(1/0, "#")', None),
    )

    targets = [f"S!B{i}" for i in range(1, 17)]
    results = evaluate_targets(graph, targets)
    assert results == {
        "S!B1": "",
        "S!B2": "4",
        "S!B3": "",
        "S!B4": "",
        "S!B5": "",
        "S!B6": "1",
        "S!B7": "-1",
        "S!B8": "3",
        "S!B9": "-3",
        "S!B10": "-4",
        "S!B11": "1235",
        "S!B12": "abc",
        "S!B13": "4",
        "S!B14": "",
        "S!B15": "TRUE",
        "S!B16": XlError.DIV,
    }


def test_text_hash_format_workbook_repro(tmp_path: Path) -> None:
    """Issue #1149 workbook reproduction matches Excel across evaluator and export."""
    path = tmp_path / "text_hash.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["B1"] = '=TEXT(0, "#")'
    ws["B2"] = '=TEXT(3.7, "#")'
    ws["B3"] = '=TEXT(A1, "#")'
    wb.save(path)

    graph = create_dependency_graph(path, ["S!B1", "S!B2", "S!B3"])
    results = evaluate_targets(graph, ["S!B1", "S!B2", "S!B3"])
    assert results == {"S!B1": "", "S!B2": "4", "S!B3": ""}


def test_text_format_codes_parity() -> None:
    """Evaluator and generated export agree across custom Excel format codes (#1155)."""
    graph = _make_graph(
        _make_node("S!A1", None, 0),
        _make_node("S!A2", None, 3.7),
        _make_node("S!A3", None, 1234.5),
        _make_node("S!A4", None, -1234.5),
        _make_node("S!A5", None, 45306),
        _make_node("S!A6", None, "abc"),
        _make_node("S!A7", None, 45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400),
        _make_node("S!B1", '=TEXT(S!A1, "##")', None),
        _make_node("S!B2", '=TEXT(S!A2, "##")', None),
        _make_node("S!B3", '=TEXT(S!A3, "##")', None),
        _make_node("S!B4", '=TEXT(S!A1, "#,###")', None),
        _make_node("S!B5", '=TEXT(S!A3, "#,###")', None),
        _make_node("S!B6", '=TEXT(S!A1, "#.##")', None),
        _make_node("S!B7", '=TEXT(S!A2, "#.##")', None),
        _make_node("S!B8", '=TEXT(S!A2, "00")', None),
        _make_node("S!B9", '=TEXT(S!A3, "$#,##0.00")', None),
        _make_node("S!B10", '=TEXT(S!A4, "$#,##0.00")', None),
        _make_node("S!B11", '=TEXT(S!A3, "0.00E+00")', None),
        _make_node("S!B12", '=TEXT(S!A5, "yyyy-mm-dd")', None),
        _make_node("S!B13", '=TEXT(S!A4, "#,##0;(#,##0);""-""")', None),
        _make_node("S!B14", '=TEXT(S!A1, "#%")', None),
        _make_node("S!B15", '=TEXT(S!A6, "0;0;0;""hi ""@")', None),
        _make_node("S!B16", '=TEXT(-1, "yyyy-mm-dd")', None),
        _make_node("S!B17", '=TEXT(S!A7, "yyyy-mm-dd")', None),
        _make_node("S!B18", '=TEXT(S!A7, "hh:mm")', None),
        _make_node("S!B19", '=TEXT(-0.25, "h:mm;@")', None),
        _make_node("S!B20", '=TEXT(50, "[>100]0")', None),
        _make_node("S!B21", '=TEXT(-5, "[<0]0")', None),
        _make_node("S!B22", '=TEXT(S!A5, "[$-F800]")', None),
    )

    targets = [f"S!B{i}" for i in range(1, 23)]
    results = evaluate_targets(graph, targets)
    assert results == {
        "S!B1": "",
        "S!B2": "4",
        "S!B3": "1235",
        "S!B4": "",
        "S!B5": "1,235",
        "S!B6": ".",
        "S!B7": "3.7",
        "S!B8": "04",
        "S!B9": "$1,234.50",
        "S!B10": "-$1,234.50",
        "S!B11": "1.23E+03",
        "S!B12": "2024-01-15",
        "S!B13": "(1,235)",
        "S!B14": "%",
        "S!B15": "hi abc",
        "S!B16": XlError.VALUE,
        "S!B17": "2024-01-16",
        "S!B18": "00:00",
        "S!B19": XlError.VALUE,
        "S!B20": XlError.VALUE,
        "S!B21": "5",
        "S!B22": "Monday, January 15, 2024",
    }
