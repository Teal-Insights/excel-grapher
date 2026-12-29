"""AVERAGEIF: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_averageif_excel_parity_criteria_and_average_range(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("A2", value=2),
            LiveExcelCell("A3", value=2),
            LiveExcelCell("A4", value="b"),
            LiveExcelCell("B1", value=10),
            LiveExcelCell("B2", value=20),
            LiveExcelCell("B3", value=5),
            LiveExcelCell("B4", value=7),
            LiveExcelCell("C1", formula="=AVERAGEIF(A1:A4,2,B1:B4)"),
            LiveExcelCell("C2", formula='=AVERAGEIF(A1:A4,">1")'),
            LiveExcelCell("C3", formula='=AVERAGEIF(A1:A4,"B",B1:B4)'),
            LiveExcelCell("C4", formula='=AVERAGEIF(A1:A4,"<>2",B1:B4)'),
            LiveExcelCell("C5", formula='=AVERAGEIF(A1:A4,"z",B1:B4)'),
        ),
        targets=("S!C1", "S!C2", "S!C3", "S!C4", "S!C5"),
        workbook_stem="averageif_criteria",
    )


@pytest.mark.slow
def test_averageif_excel_parity_errors_and_non_numbers(tmp_path: Path) -> None:
    """Errors in unmatched rows are ignored; matched text/booleans/blanks are skipped."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("A2", formula="=1/0"),
            LiveExcelCell("A3", value=1),
            LiveExcelCell("A4", value=1),
            LiveExcelCell("A5", value=1),
            LiveExcelCell("A6", value=2),
            LiveExcelCell("A7", value=3),
            LiveExcelCell("B1", value=10),
            LiveExcelCell("B2", value=20),
            LiveExcelCell("B3", value="3"),
            LiveExcelCell("B4", value=True),
            LiveExcelCell("B5", value=None),
            LiveExcelCell("B6", formula="=NA()"),
            LiveExcelCell("B7", value="text"),
            LiveExcelCell("C1", formula="=AVERAGEIF(A1:A7,1,B1:B7)"),
            LiveExcelCell("C2", formula="=AVERAGEIF(A1:A7,2,B1:B7)"),
            LiveExcelCell("C3", formula="=AVERAGEIF(A1:A7,3,B1:B7)"),
            LiveExcelCell("C4", formula='=AVERAGEIF(A1:A5,"<>1",B1:B5)'),
            LiveExcelCell("C5", formula='=AVERAGEIF(A1:A5,"#*",B1:B5)'),
            LiveExcelCell("C6", formula='=AVERAGEIF(A1:A5,"#DIV/0!",B1:B5)'),
            LiveExcelCell("C7", formula='=AVERAGEIF(A1:A5,"<>#DIV/0!",B1:B5)'),
        ),
        targets=("S!C1", "S!C2", "S!C3", "S!C4", "S!C5", "S!C6", "S!C7"),
        workbook_stem="averageif_errors",
    )


@pytest.mark.slow
def test_averageif_excel_parity_top_left_anchor_resizing(tmp_path: Path) -> None:
    """AVERAGEIF resizes mismatched average_range from top-left and clips at sheet edges (#1113)."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("A2", value=2),
            LiveExcelCell("A3", value=3),
            LiveExcelCell("A4", value=4),
            LiveExcelCell("B1", value=10),
            LiveExcelCell("B2", value=20),
            LiveExcelCell("B3", value=30),
            LiveExcelCell("B4", value=40),
            LiveExcelCell("B5", formula="=1/0"),
            LiveExcelCell("C1", formula="=1/0"),
            LiveExcelCell("B1048575", value=100),
            LiveExcelCell("B1048576", value=200),
            LiveExcelCell("E1", value=1),
            LiveExcelCell("F1", value=2),
            LiveExcelCell("G1", value=3),
            LiveExcelCell("H1", value=4),
            LiveExcelCell("XFC1", value=50),
            LiveExcelCell("XFD1", value=60),
            LiveExcelCell("J1", formula='=AVERAGEIF(A1:A4,">1",B1)'),
            LiveExcelCell("J2", formula='=AVERAGEIF(A1:A4,">1",B1:B2)'),
            LiveExcelCell("J3", formula='=AVERAGEIF(A1:A2,">0",B1:B5)'),
            LiveExcelCell("J4", formula='=AVERAGEIF(A1:A4,">0",B1:C1)'),
            LiveExcelCell("J5", formula='=AVERAGEIF(A1:A4,">0",B1048575)'),
            LiveExcelCell("J6", formula='=AVERAGEIF(A1:A4,">2",B1048575)'),
            LiveExcelCell("J7", formula='=AVERAGEIF(E1:H1,">0",XFC1)'),
            LiveExcelCell("J8", formula='=AVERAGEIF(A1:A4,">1",B:B)'),
        ),
        targets=("S!J1", "S!J2", "S!J3", "S!J4", "S!J5", "S!J6", "S!J7", "S!J8"),
        workbook_stem="averageif_resize",
    )


@pytest.mark.slow
def test_averageif_excel_parity_extended_criteria_forms(tmp_path: Path) -> None:
    """AVERAGEIF handles wildcards, blank criterion '=', and case-insensitive text."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("A2", value=5),
            LiveExcelCell("A3", value="apple"),
            LiveExcelCell("A4", value=10),
            LiveExcelCell("A6", value="avocado"),
            LiveExcelCell("B1", value=100),
            LiveExcelCell("B2", value=200),
            LiveExcelCell("B3", value=300),
            LiveExcelCell("B4", value=400),
            LiveExcelCell("B5", value=500),
            LiveExcelCell("B6", value=600),
            LiveExcelCell("D1", formula='=AVERAGEIF(A1:A6,">2")'),
            LiveExcelCell("D2", formula='=AVERAGEIF(A1:A6,">2",B1:B6)'),
            LiveExcelCell("D3", formula='=AVERAGEIF(A1:A6,"a*",B1:B6)'),
            LiveExcelCell("D4", formula='=AVERAGEIF(A1:A6,"apple",B1:B6)'),
            LiveExcelCell("D5", formula="=AVERAGEIF(A1:A6,5,B1:B6)"),
            LiveExcelCell("D6", formula='=AVERAGEIF(A1:A6,"<>5",B1:B6)'),
            LiveExcelCell("D7", formula='=AVERAGEIF(A1:A6,">100")'),
            LiveExcelCell("D8", formula='=AVERAGEIF(A1:A6,"=",B1:B6)'),
            LiveExcelCell("D9", formula='=AVERAGEIF(A1:A6,"APPLE",B1:B6)'),
        ),
        workbook_stem="averageif_criteria_forms",
        fail_fast=False,
    )
