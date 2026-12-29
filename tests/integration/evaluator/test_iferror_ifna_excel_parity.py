"""IFERROR, IFNA and NA: evaluator matches live Excel on synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_iferror_ifna_na_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=1),
            C("A2", value=2),
            C("A3", formula="=NA()"),
            C("A4", formula="=1/0"),
            C("B1", formula="=NA()"),
            C("B2", formula='=IFERROR(1/0,"x")'),
            C("B3", formula='=IFERROR(NA(),"x")'),
            C("B4", formula="=IFERROR(5,0)"),
            C("B5", formula='=IFERROR(A4,"div")'),
            C("B6", formula="=IFERROR(MATCH(9,A1:A2,0),-1)"),
            C("B7", formula='=IFNA(NA(),"x")'),
            C("B8", formula='=IFNA(1/0,"x")'),
            C("B9", formula='=IFNA(5,"x")'),
            C("B10", formula="=IFNA(MATCH(9,A1:A2,0),0)"),
            C("B11", formula='=IFNA(A3,"na")'),
            C("B12", formula="=IFERROR(A5,1)"),
            C("B13", formula="=IFERROR(1/0,1/0)"),
            C("B14", formula="=SUM(IFERROR(A1,0),IFNA(A3,10))"),
        ),
        workbook_stem="iferror_ifna_na",
        fail_fast=False,
    )
