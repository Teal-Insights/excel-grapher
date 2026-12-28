"""Blank cell comparisons: evaluator ↔ export parity (GitHub #1137)."""

from __future__ import annotations

from pathlib import Path

from fastpyxl import Workbook

from excel_grapher import create_dependency_graph
from tests.integration.utils.parity_harness import evaluate_targets


def test_blank_cell_scalar_and_array_comparisons_parity(tmp_path: Path) -> None:
    """Evaluator and inverted-tree export agree with Excel on blank comparisons."""
    workbook = tmp_path / "blank_compare.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"

    # A1 is blank (None), A2 is a number, A3 is an empty string formula.
    ws["A2"] = 5
    ws["A3"] = '=""'

    ws["B1"] = '=A1=""'
    ws["B2"] = '=A1<>""'
    ws["B3"] = "=A1=FALSE"
    ws["B4"] = '=SUMPRODUCT((A1:A3="")*1)'
    ws["B5"] = '=IF(A1="","blank","filled")'
    ws["B6"] = "=A1=0"
    ws["B7"] = "=A1=TRUE"
    ws["B8"] = "=A1<TRUE"
    ws["B9"] = '=A1<"a"'
    ws["B10"] = '=A1>=""'
    ws["B11"] = "=A1<=FALSE"
    ws["B12"] = "=SUMPRODUCT((A1:A3=FALSE)*1)"
    ws["B13"] = "=SUMPRODUCT((A1:A3=0)*1)"
    wb.save(workbook)

    targets = [f"S!B{row}" for row in range(1, 14)]
    graph = create_dependency_graph(workbook, targets)
    results = evaluate_targets(graph, targets)

    assert results["S!B1"] is True
    assert results["S!B2"] is False
    assert results["S!B3"] is True
    assert results["S!B4"] == 2.0
    assert results["S!B5"] == "blank"
    assert results["S!B6"] is True
    assert results["S!B7"] is False
    assert results["S!B8"] is True
    assert results["S!B9"] is True
    assert results["S!B10"] is True
    assert results["S!B11"] is True
    assert results["S!B12"] == 1.0
    assert results["S!B13"] == 1.0


def test_blank_cell_large_range_sumproduct_parity(tmp_path: Path) -> None:
    """Large range (>= fastpath threshold) blank comparisons match Excel in evaluator and export."""
    workbook = tmp_path / "blank_compare_large.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"

    # 80 rows: 30 blanks, 20 empty strings, 15 numbers, 15 non-empty strings.
    for row in range(1, 81):
        if row <= 30:
            pass  # leave blank (None)
        elif row <= 50:
            ws[f"A{row}"] = '=""'
        elif row <= 65:
            ws[f"A{row}"] = row
        else:
            ws[f"A{row}"] = f"item-{row}"

    ws["B1"] = '=SUMPRODUCT((A1:A80="")*1)'
    ws["B2"] = "=SUMPRODUCT((A1:A80=FALSE)*1)"
    ws["B3"] = '=SUMPRODUCT((A1:A80<>"")*1)'
    wb.save(workbook)

    targets = ["S!B1", "S!B2", "S!B3"]
    graph = create_dependency_graph(workbook, targets)
    results = evaluate_targets(graph, targets)

    assert results["S!B1"] == 50.0  # 30 blanks + 20 empty strings
    assert results["S!B2"] == 30.0  # 30 blanks only
    assert results["S!B3"] == 30.0  # 15 numbers + 15 non-empty strings
