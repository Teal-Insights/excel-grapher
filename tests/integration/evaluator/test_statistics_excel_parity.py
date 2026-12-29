"""NORMDIST, STDEV and NPV: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_normdist_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("B1", formula="=NORMDIST(1,0,1,TRUE)"),
            C("B2", formula="=NORMDIST(1,0,1,FALSE)"),
            C("B3", formula="=NORMDIST(42,40,1.5,TRUE)"),
            C("B4", formula="=NORMDIST(42,40,1.5,FALSE)"),
            C("B5", formula="=NORMDIST(-8,0,1,TRUE)"),
            C("B6", formula="=NORMDIST(8,0,1,TRUE)"),
            C("B7", formula="=NORMDIST(1,0,0,TRUE)"),
            C("B8", formula="=NORMDIST(1,0,-1,TRUE)"),
            C("B9", formula='=NORMDIST("x",0,1,TRUE)'),
            C("B10", formula="=NORMDIST(1,0,1,0)"),
            C("B11", formula='=NORMDIST("1",0,1,1)'),
        ),
        workbook_stem="normdist",
        rtol=1e-12,
        atol=1e-15,
        fail_fast=False,
    )


@pytest.mark.slow
def test_stdev_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=2),
            C("A2", value=4),
            C("A3", value=4),
            C("A4", value="x"),
            C("A5", value=True),
            C("A6", value=5),
            C("A8", value=7),
            C("C1", formula="=STDEV(A1:A8)"),
            C("C2", formula="=STDEV(2,4,4,5,7)"),
            C("C3", formula="=STDEV(A1)"),
            C("C4", formula='=STDEV(2,4,"4",TRUE)'),
            C("C5", formula="=STDEV(A1:A8,1/0)"),
            C("C6", formula="=STDEV(1E9+1,1E9+2,1E9+3)"),
        ),
        workbook_stem="stdev",
        rtol=1e-12,
        atol=1e-15,
        fail_fast=False,
    )


@pytest.mark.slow
def test_npv_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=-1000),
            C("A2", value=300),
            C("A3", value="x"),
            C("A4", value=400),
            C("A6", value=500),
            C("A7", value=True),
            C("C1", formula="=NPV(0.1,A1:A7)"),
            C("C2", formula="=NPV(0.1,-1000,300,400,500)"),
            C("C3", formula="=NPV(0.1,A1,A2,A5,A4)"),
            C("C4", formula="=NPV(-1,100)"),
            C("C5", formula="=NPV(0,1,2,3)"),
            C("C6", formula='=NPV(0.1,100,"200",TRUE)'),
            C("C7", formula="=NPV(0.1,A1:A2,A4:A6)"),
            C("C8", formula="=NPV(1/0,100)"),
        ),
        workbook_stem="npv",
        rtol=1e-12,
        atol=1e-12,
        fail_fast=False,
    )
