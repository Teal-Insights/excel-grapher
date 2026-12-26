from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_selected_and_unused_errors(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("B1", formula="=1/0"),
            LiveExcelCell("C1", formula="=CHOOSE(2,A1,B1)"),
            LiveExcelCell("C2", formula="=CHOOSE(1,A1,B1)"),
            LiveExcelCell("C3", formula="=INDEX(A1:B1,2)"),
            LiveExcelCell("C4", formula="=VLOOKUP(1,A1:B1,2,FALSE())"),
            LiveExcelCell("C5", formula="=IF(TRUE(),B1,A1)"),
        ),
        targets=("S!C1", "S!C2", "S!C3", "S!C4", "S!C5"),
        workbook_stem="selected_errors",
    )
