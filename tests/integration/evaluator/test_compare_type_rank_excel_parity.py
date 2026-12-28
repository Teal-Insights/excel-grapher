"""Excel type-rank comparison and blank coercion: evaluator matches live Excel (#651, #1137).

Non-blank comparison never coerces across types: number < text < logical. A
blank cell coerces to match the other operand's type (`0` against numbers,
`""` against text, `FALSE` against booleans). Requires xlwings or WSL/COM;
skips when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_compare_type_rank_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value=True),
            LiveExcelCell("B1", value=100),
            LiveExcelCell("C1", formula="=A1>B1"),
            LiveExcelCell("A2", value="10"),
            LiveExcelCell("B2", value=10),
            LiveExcelCell("C2", formula="=A2=B2"),
            LiveExcelCell("A3", value=""),
            LiveExcelCell("B3", value=0),
            LiveExcelCell("C3", formula="=A3=B3"),
            LiveExcelCell("A4", value="abc"),
            LiveExcelCell("B4", value="ABC"),
            LiveExcelCell("C4", formula="=A4=B4"),
            LiveExcelCell("A5", value="a"),
            LiveExcelCell("B5", value=1),
            LiveExcelCell("C5", formula="=A5<B5"),
            LiveExcelCell("A6", value="10"),
            LiveExcelCell("B6", value=2),
            LiveExcelCell("C6", formula="=A6+B6"),
            LiveExcelCell("A7", value=True),
            LiveExcelCell("B7", value=1),
            LiveExcelCell("C7", formula="=A7=B7"),
            # Blank cell (A8 left empty) vs "", text, FALSE, TRUE, 0, and array SUMPRODUCT.
            LiveExcelCell("A9", value=5),
            LiveExcelCell("A10", formula='=""'),
            LiveExcelCell("C8", formula='=A8=""'),
            LiveExcelCell("C9", formula='=A8<>""'),
            LiveExcelCell("C10", formula="=A8=FALSE"),
            LiveExcelCell("C11", formula="=A8=TRUE"),
            LiveExcelCell("C12", formula="=A8<TRUE"),
            LiveExcelCell("C13", formula='=A8<"a"'),
            LiveExcelCell("C14", formula="=A8=0"),
            LiveExcelCell("C15", formula='=SUMPRODUCT((A8:A10="")*1)'),
            LiveExcelCell("C16", formula="=SUMPRODUCT((A8:A10=FALSE)*1)"),
        ),
        targets=tuple(f"S!C{row}" for row in range(1, 17)),
        workbook_stem="compare_type_rank",
    )
