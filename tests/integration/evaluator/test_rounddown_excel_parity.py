"""ROUNDDOWN: evaluator matches live Excel on small synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_rounddown_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value="3.789"),
            C("B1", formula="=ROUNDDOWN(3.789,2)"),
            C("B2", formula="=ROUNDDOWN(-3.789,1)"),
            C("B3", formula="=ROUNDDOWN(1234.5,-2)"),
            C("B4", formula="=ROUNDDOWN(2.5,0)"),
            C("B5", formula="=ROUNDDOWN(-2.5,0)"),
            C("B6", formula="=ROUNDDOWN(0.3*3,1)"),
            C("B7", formula="=ROUNDDOWN(1.005,2)"),
            C("B8", formula="=ROUNDDOWN(A1,1)"),
            C("B9", formula="=ROUNDDOWN(3.789,1.9)"),
            C("B10", formula='=ROUNDDOWN("x",1)'),
            C("B11", formula="=ROUNDDOWN(4.35,1)"),
            C("B12", formula="=ROUNDDOWN(99999,-5)"),
        ),
        workbook_stem="rounddown",
        rtol=0,
        atol=0,
        fail_fast=False,
    )
