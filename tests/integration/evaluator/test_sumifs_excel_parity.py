"""SUMIFS: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel

_DATA = (
    LiveExcelCell("A1", value="a"),
    LiveExcelCell("A2", value="a"),
    LiveExcelCell("A3", value="b"),
    LiveExcelCell("A4", value="a"),
    LiveExcelCell("B1", value=1),
    LiveExcelCell("B2", value=2),
    LiveExcelCell("B3", value=2),
    LiveExcelCell("B4", value="x"),
    LiveExcelCell("C1", value=10),
    LiveExcelCell("C2", value=20),
    LiveExcelCell("C3", value=5),
    LiveExcelCell("C4", value=7),
)


@pytest.mark.slow
def test_sumifs_excel_parity_multi_criteria(tmp_path: Path) -> None:
    """AND matching across pairs, operators, wildcards and a shared criteria range."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            LiveExcelCell("D1", formula='=SUMIFS(C1:C4,A1:A4,"a",B1:B4,">1")'),
            LiveExcelCell("D2", formula="=SUMIFS(C1:C4,B1:B4,2)"),
            LiveExcelCell("D3", formula='=SUMIFS(C1:C4,A1:A4,"A",B1:B4,"<>2")'),
            LiveExcelCell("D4", formula='=SUMIFS(C1:C4,A1:A4,"?",C1:C4,">5",C1:C4,"<20")'),
            LiveExcelCell("D5", formula='=SUMIFS(C1:C4,A1:A4,"z*")'),
            LiveExcelCell("D6", formula="=SUMIFS(C1,B1,1)"),
        ),
        targets=("S!D1", "S!D2", "S!D3", "S!D4", "S!D5", "S!D6"),
        workbook_stem="sumifs_criteria",
    )


@pytest.mark.slow
def test_sumifs_excel_parity_errors_and_non_numbers(tmp_path: Path) -> None:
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
            LiveExcelCell("B1", value="x"),
            LiveExcelCell("B2", value="x"),
            LiveExcelCell("B3", value="x"),
            LiveExcelCell("B4", formula="=NA()"),
            LiveExcelCell("B5", value="x"),
            LiveExcelCell("C1", value=10),
            LiveExcelCell("C2", value=20),
            LiveExcelCell("C3", value="3"),
            LiveExcelCell("C4", value=True),
            LiveExcelCell("C5", formula="=NA()"),
            LiveExcelCell("D1", formula='=SUMIFS(C1:C5,A1:A5,1,B1:B5,"x")'),
            LiveExcelCell("D2", formula='=SUMIFS(C1:C5,A1:A5,2,B1:B5,"x")'),
            LiveExcelCell("D3", formula='=SUMIFS(C1:C4,A1:A4,"<>1",B1:B4,"x")'),
            LiveExcelCell("D4", formula='=SUMIFS(C1:C4,A1:A4,"#DIV/0!")'),
            LiveExcelCell("D5", formula='=SUMIFS(C1:C4,B1:B4,"<>x")'),
            LiveExcelCell("D6", formula='=SUMIFS(C1:C4,A1:A4,"#*")'),
        ),
        targets=("S!D1", "S!D2", "S!D3", "S!D4", "S!D5", "S!D6"),
        workbook_stem="sumifs_errors",
    )


@pytest.mark.slow
def test_sumifs_excel_parity_shape_mismatch_and_error_criteria(tmp_path: Path) -> None:
    """Mismatched shapes give #VALUE! (no resizing); error criteria match same-error cells."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            LiveExcelCell("E1", formula="=NA()"),
            LiveExcelCell("E2", formula="=1/0"),
            LiveExcelCell("F1", value=1),
            LiveExcelCell("F2", formula="=NA()"),
            LiveExcelCell("F3", value=2),
            LiveExcelCell("F4", formula="=1/0"),
            LiveExcelCell("J1", formula="=NA()"),
            LiveExcelCell("K1", value="b"),
            LiveExcelCell("D1", formula='=SUMIFS(C1:C3,A1:A4,"a")'),
            LiveExcelCell("D2", formula='=SUMIFS(C1:C4,A1:A4,"a",B1:E1,1)'),
            LiveExcelCell("D3", formula='=SUMIFS(C1,A1:A4,"a")'),
            LiveExcelCell("D4", formula="=SUMIFS(C1:C4,A1:A4,E1)"),
            LiveExcelCell("D5", formula="=SUMIFS(C1:C3,A1:A4,E1)"),
            LiveExcelCell("D6", formula="=SUMIFS(C1:C4,F1:F4,E1)"),
            LiveExcelCell("D7", formula="=SUMIFS(C1:C4,F1:F4,NA())"),
            LiveExcelCell("D8", formula="=SUMIFS(C1:C4,F1:F4,E2)"),
            LiveExcelCell("D9", formula='=SUMIFS(J1,K1,"a")'),
        ),
        targets=(
            "S!D1",
            "S!D2",
            "S!D3",
            "S!D4",
            "S!D5",
            "S!D6",
            "S!D7",
            "S!D8",
            "S!D9",
        ),
        workbook_stem="sumifs_shapes",
    )
