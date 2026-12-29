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
