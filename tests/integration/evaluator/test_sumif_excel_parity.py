"""SUMIF: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_sumif_excel_parity_criteria_and_sum_range(tmp_path: Path) -> None:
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
            LiveExcelCell("C1", formula="=SUMIF(A1:A4,2,B1:B4)"),
            LiveExcelCell("C2", formula='=SUMIF(A1:A4,">1")'),
            LiveExcelCell("C3", formula='=SUMIF(A1:A4,"B",B1:B4)'),
            LiveExcelCell("C4", formula='=SUMIF(A1:A4,"<>2",B1:B4)'),
        ),
        targets=("S!C1", "S!C2", "S!C3", "S!C4"),
        workbook_stem="sumif_criteria",
    )


@pytest.mark.slow
def test_sumif_excel_parity_errors_and_non_numbers(tmp_path: Path) -> None:
    """Errors in unmatched rows are ignored; matched text/booleans are skipped."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("A2", formula="=1/0"),
            LiveExcelCell("A3", value=1),
            LiveExcelCell("A4", value=1),
            LiveExcelCell("A5", value=2),
            LiveExcelCell("B1", value=10),
            LiveExcelCell("B2", value=20),
            LiveExcelCell("B3", value="3"),
            LiveExcelCell("B4", value=True),
            LiveExcelCell("B5", formula="=NA()"),
            LiveExcelCell("C1", formula="=SUMIF(A1:A5,1,B1:B5)"),
            LiveExcelCell("C2", formula="=SUMIF(A1:A5,2,B1:B5)"),
            LiveExcelCell("C3", formula='=SUMIF(A1:A4,"<>1",B1:B4)'),
            LiveExcelCell("C4", formula='=SUMIF(A1:A4,"#*",B1:B4)'),
            LiveExcelCell("C5", formula='=SUMIF(A1:A4,"#DIV/0!",B1:B4)'),
            LiveExcelCell("C6", formula='=SUMIF(A1:A4,"<>#DIV/0!",B1:B4)'),
        ),
        targets=("S!C1", "S!C2", "S!C3", "S!C4", "S!C5", "S!C6"),
        workbook_stem="sumif_errors",
    )
