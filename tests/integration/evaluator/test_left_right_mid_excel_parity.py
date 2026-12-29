"""LEFT, RIGHT and MID: evaluator matches live Excel on synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_left_right_mid_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value="abcdef"),
            C("A2", value=12345),
            C("A3", value=True),
            C("A4", value=1.5),
            C("B1", formula="=LEFT(A1)"),
            C("B2", formula="=LEFT(A1,3)"),
            C("B3", formula="=LEFT(A1,10)"),
            C("B4", formula="=LEFT(A1,0)"),
            C("B5", formula="=LEFT(A1,-1)"),
            C("B6", formula="=LEFT(A2,2)"),
            C("B7", formula="=LEFT(A3,1)"),
            C("B8", formula="=LEFT(A4,3)"),
            C("B9", formula="=LEFT(A1,2.9)"),
            C("B10", formula="=LEFT(A5,2)"),
            C("C1", formula="=RIGHT(A1)"),
            C("C2", formula="=RIGHT(A1,3)"),
            C("C3", formula="=RIGHT(A1,10)"),
            C("C4", formula="=RIGHT(A1,0)"),
            C("C5", formula="=RIGHT(A1,-1)"),
            C("C6", formula="=RIGHT(A2,2)"),
            C("C7", formula="=RIGHT(A3,2)"),
            C("C8", formula="=RIGHT(1/0,2)"),
            C("D1", formula="=MID(A1,2,3)"),
            C("D2", formula="=MID(A1,5,10)"),
            C("D3", formula="=MID(A1,10,2)"),
            C("D4", formula="=MID(A1,0,2)"),
            C("D5", formula="=MID(A1,1,-1)"),
            C("D6", formula="=MID(A2,2,2)"),
            C("D7", formula="=MID(A1,2.7,2.7)"),
            C("D8", formula='=MID(A1,"2",2)'),
        ),
        workbook_stem="left_right_mid",
        fail_fast=False,
    )
