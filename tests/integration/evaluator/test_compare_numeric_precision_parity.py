"""Numeric 15-significant-digit comparisons: evaluator ↔ export parity (GitHub #1148)."""

from __future__ import annotations

from pathlib import Path

from fastpyxl import Workbook

from excel_grapher import create_dependency_graph
from tests.integration.utils.parity_harness import evaluate_targets


def test_numeric_comparison_15_sig_digits_scalar_parity(tmp_path: Path) -> None:
    """Evaluator and inverted-tree export agree with Excel on 15-digit float comparisons."""
    workbook = tmp_path / "cmp15_scalar.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"

    ws["A1"] = 0.1
    ws["A2"] = 0.2
    ws["A3"] = 0.3
    ws["A5"] = 16.50744738261089
    # Formula yields exact binary64 16.507447382610895 (fastpyxl truncates 17-digit literals on save).
    ws["A4"] = "=A5+2^-48"
    ws["A6"] = 7.2
    ws["A7"] = 7
    ws["A8"] = 8.2
    ws["A9"] = 8
    ws["A10"] = 1e-300
    ws["A11"] = 0.0

    ws["B1"] = "=(A1+A2)=A3"
    ws["B2"] = "=(A1+A2)>A3"
    ws["B3"] = "=(A1+A2)<A3"
    ws["B4"] = "=(A1+A2)<>A3"
    ws["B5"] = "=(A1+A2)<=A3"
    ws["B6"] = "=(A1+A2)>=A3"
    ws["B7"] = "=A4=A5"
    ws["B8"] = "=A4>A5"
    ws["B9"] = "=(A6-A7)=A2"
    ws["B10"] = "=(A8-A9)=A2"
    ws["B11"] = "=(A8-A9)<A2"
    ws["B12"] = "=A10=A11"
    ws["B13"] = '=IF((A1+A2)=A3,"eq","ne")'
    wb.save(workbook)

    targets = [f"S!B{row}" for row in range(1, 14)]
    graph = create_dependency_graph(workbook, targets)
    results = evaluate_targets(graph, targets)

    assert results["S!B1"] is True
    assert results["S!B2"] is False
    assert results["S!B3"] is False
    assert results["S!B4"] is False
    assert results["S!B5"] is True
    assert results["S!B6"] is True
    assert results["S!B7"] is True
    assert results["S!B8"] is False
    assert results["S!B9"] is True
    assert results["S!B10"] is False
    assert results["S!B11"] is True
    assert results["S!B12"] is False
    assert results["S!B13"] == "eq"


def test_numeric_comparison_15_sig_digits_criteria_parity(tmp_path: Path) -> None:
    """COUNTIF/SUMIF/SUMIFS/AVERAGEIF agree on 15-digit criteria in evaluator and export."""
    workbook = tmp_path / "cmp15_criteria.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"

    ws["A1"] = "=0.1+0.2"
    ws["A2"] = "=16.50744738261089+2^-48"
    ws["A3"] = "=8.2-8"
    ws["B1"] = 10
    ws["B2"] = 20
    ws["B3"] = 30

    ws["C1"] = "=COUNTIF(A1:A3,0.3)"
    ws["C2"] = '=COUNTIF(A1:A3,">0.3")'
    ws["C3"] = '=COUNTIF(A1:A3,">=0.3")'
    ws["C4"] = "=COUNTIF(A1:A3,16.50744738261089)"
    ws["C5"] = "=COUNTIF(A1:A3,0.2)"
    ws["C6"] = "=SUMIF(A1:A3,0.3,B1:B3)"
    ws["C7"] = '=SUMIF(A1:A3,">0.3",B1:B3)'
    ws["C8"] = "=AVERAGEIF(A1:A3,0.3,B1:B3)"
    ws["C9"] = '=SUMIFS(B1:B3,A1:A3,">=0.3",A1:A3,"<=0.3")'
    wb.save(workbook)

    targets = [f"S!C{row}" for row in range(1, 10)]
    graph = create_dependency_graph(workbook, targets)
    results = evaluate_targets(graph, targets)

    assert results["S!C1"] == 1
    assert results["S!C2"] == 1
    assert results["S!C3"] == 2
    assert results["S!C4"] == 1
    assert results["S!C5"] == 0
    assert results["S!C6"] == 10.0
    assert results["S!C7"] == 20.0
    assert results["S!C8"] == 10.0
    assert results["S!C9"] == 10.0


def test_numeric_comparison_15_sig_digits_large_range_sumproduct_parity(tmp_path: Path) -> None:
    """Large range (>= fastpath threshold) float comparisons agree in evaluator and export."""
    workbook = tmp_path / "cmp15_large.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"

    # 80 rows using formulas so binary64 rounding residue is preserved at runtime:
    # 40 rows of (0.1 + 0.2) vs 0.3, 20 rows of IDA21 pair, 20 rows of (8.2 - 8) vs 0.2.
    for row in range(1, 81):
        if row <= 40:
            ws[f"A{row}"] = "=0.1+0.2"
            ws[f"B{row}"] = 0.3
        elif row <= 60:
            ws[f"A{row}"] = "=16.50744738261089+2^-48"
            ws[f"B{row}"] = 16.50744738261089
        else:
            ws[f"A{row}"] = "=8.2-8"
            ws[f"B{row}"] = 0.2

    ws["C1"] = "=SUMPRODUCT((A1:A80=B1:B80)*1)"
    ws["C2"] = "=SUMPRODUCT((A1:A80>B1:B80)*1)"
    ws["C3"] = "=SUMPRODUCT((A1:A80<B1:B80)*1)"
    ws["C4"] = "=SUMPRODUCT((A1:A80>=B1:B80)*1)"
    ws["C5"] = "=SUMPRODUCT((A1:A80<=B1:B80)*1)"
    ws["C6"] = "=SUMPRODUCT((A1:A80<>B1:B80)*1)"
    wb.save(workbook)

    targets = [f"S!C{row}" for row in range(1, 7)]
    graph = create_dependency_graph(workbook, targets)
    results = evaluate_targets(graph, targets)

    assert results["S!C1"] == 60.0  # 40 + 20 equal to 15 sig digits
    assert results["S!C2"] == 0.0  # none strictly greater to 15 sig digits
    assert results["S!C3"] == 20.0  # 20 rows of (8.2 - 8) < 0.2
    assert results["S!C4"] == 60.0
    assert results["S!C5"] == 80.0
    assert results["S!C6"] == 20.0
