"""Excel 15-significant-digit numeric comparison: evaluator matches live Excel (#1148).

Requires xlwings or WSL/COM; skips when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_compare_numeric_precision_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=0.1),
            LiveExcelCell("A2", value=0.2),
            LiveExcelCell("A3", value=0.3),
            LiveExcelCell("A4", formula="=A5+2^-48"),
            LiveExcelCell("A5", value=16.50744738261089),
            LiveExcelCell("A6", value=7.2),
            LiveExcelCell("A7", value=7),
            LiveExcelCell("A8", value=8.2),
            LiveExcelCell("A9", value=8),
            LiveExcelCell("A10", value=1e-300),
            LiveExcelCell("A11", value=0.0),
            LiveExcelCell("B1", formula="=(A1+A2)=A3"),
            LiveExcelCell("B2", formula="=(A1+A2)>A3"),
            LiveExcelCell("B3", formula="=(A1+A2)<A3"),
            LiveExcelCell("B4", formula="=(A1+A2)<>A3"),
            LiveExcelCell("B5", formula="=(A1+A2)<=A3"),
            LiveExcelCell("B6", formula="=(A1+A2)>=A3"),
            LiveExcelCell("B7", formula="=A4=A5"),
            LiveExcelCell("B8", formula="=A4>A5"),
            LiveExcelCell("B9", formula="=(A6-A7)=A2"),
            LiveExcelCell("B10", formula="=(A8-A9)=A2"),
            LiveExcelCell("B11", formula="=(A8-A9)<A2"),
            LiveExcelCell("B12", formula="=A10=A11"),
            LiveExcelCell("B13", formula="=SUMPRODUCT(((A1:A1+A2:A2)=A3:A3)*1)"),
            LiveExcelCell("A12", formula="=A1+A2"),
            LiveExcelCell("B14", formula="=COUNTIF(A12:A12,A3)"),
            LiveExcelCell("B15", formula='=COUNTIF(A12:A12,">0.3")'),
            LiveExcelCell("B16", formula="=SUMIF(A12:A12,A3,A12:A12)"),
            LiveExcelCell("B17", formula="=MATCH(A3,A12:A12,0)"),
        ),
        targets=tuple(f"S!B{row}" for row in range(1, 18)),
        workbook_stem="compare_numeric_precision",
    )
