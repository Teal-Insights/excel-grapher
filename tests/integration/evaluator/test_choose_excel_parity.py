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


@pytest.mark.slow
def test_choose_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=1),
            LiveExcelCell("A2", value=2),
            LiveExcelCell("A3", value=3),
            LiveExcelCell("B1", value=10),
            LiveExcelCell("B2", value=20),
            LiveExcelCell("B3", value=30),
            LiveExcelCell("D1", formula='=CHOOSE(2,"a","b","c")'),
            LiveExcelCell("D2", formula="=CHOOSE(1.9,10,20)"),
            LiveExcelCell("D3", formula="=CHOOSE(0,10,20)"),
            LiveExcelCell("D4", formula="=CHOOSE(3,10,20)"),
            LiveExcelCell("D5", formula='=CHOOSE("2",10,20)'),
            LiveExcelCell("D6", formula="=CHOOSE(2,1/0,5)"),
            LiveExcelCell("D7", formula="=CHOOSE(1,1/0,5)"),
            LiveExcelCell("D8", formula="=SUM(CHOOSE(2,A1:A3,B1:B3))"),
            LiveExcelCell("D9", formula="=CHOOSE(A2,A1,B1)"),
            LiveExcelCell("D10", formula="=CHOOSE(TRUE,10,20)"),
            LiveExcelCell("D11", formula='=CHOOSE("x",10,20)'),
        ),
        workbook_stem="choose",
        fail_fast=False,
    )
