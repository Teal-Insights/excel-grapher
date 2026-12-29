"""SUMPRODUCT: evaluator matches live Excel on synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_sumproduct_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=1),
            C("A2", value=2),
            C("A3", value="3"),
            C("A4", value=True),
            C("B1", value=10),
            C("B2", value=20),
            C("B3", value=30),
            C("B4", value=40),
            C("C1", value=1),
            C("C2", formula="=1/0"),
            C("D1", formula="=SUMPRODUCT(A1:A4,B1:B4)"),
            C("D2", formula="=SUMPRODUCT(B1:B4)"),
            C("D3", formula="=SUMPRODUCT(A1:A2,B1:B3)"),
            C("D4", formula="=SUMPRODUCT((A1:A4>1)*B1:B4)"),
            C("D5", formula="=SUMPRODUCT(--(B1:B4>15),B1:B4)"),
            C("D6", formula="=SUMPRODUCT(C1:C2,B1:B2)"),
            C("D7", formula="=SUMPRODUCT(A1:B2,B1:C2)"),
            C("D8", formula="=SUMPRODUCT(B1:B4,B1:B4,B1:B4)"),
            C("D9", formula="=SUMPRODUCT(A5:A6,B1:B2)"),
            C("D10", formula="=SUMPRODUCT(5)"),
        ),
        workbook_stem="sumproduct",
        fail_fast=False,
    )
