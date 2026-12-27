from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_ifna_and_iferror_propagate_unhandled_errors(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", formula="=NA()"),
            LiveExcelCell("A2", formula="=1/0"),
            LiveExcelCell("B1", formula="=_xlfn.IFNA(A1,7)"),
            LiveExcelCell("B2", formula="=_xlfn.IFNA(A2,7)"),
            LiveExcelCell("B3", formula="=_xlfn.IFNA(A1,A2)"),
            LiveExcelCell("B4", formula="=IFERROR(A2,A1)"),
            LiveExcelCell("B5", formula="=IFERROR(7,A2)"),
        ),
        targets=("S!B1", "S!B2", "S!B3", "S!B4", "S!B5"),
        workbook_stem="error_fallbacks",
    )
