"""YEAR, MONTH, and DAY: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_year_month_day_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=datetime(2028, 8, 15)),
            C("A2", value=0),
            C("A3", value=59),
            C("A4", value=60),
            C("A5", value=61),
            C("A6", value=-1),
            C("A7", value="bad"),
            C("B1", formula="=YEAR(A1)-2017"),
            C("B2", formula="=MONTH(A1)"),
            C("B3", formula="=DAY(A1)"),
            C("B4", formula="=YEAR(A2)"),
            C("B5", formula="=MONTH(A2)"),
            C("B6", formula="=DAY(A2)"),
            C("B7", formula="=YEAR(A3)"),
            C("B8", formula="=MONTH(A3)"),
            C("B9", formula="=DAY(A3)"),
            C("B10", formula="=YEAR(A4)"),
            C("B11", formula="=MONTH(A4)"),
            C("B12", formula="=DAY(A4)"),
            C("B13", formula="=YEAR(A5)"),
            C("B14", formula="=MONTH(A5)"),
            C("B15", formula="=DAY(A5)"),
            C("B16", formula="=YEAR(A6)"),
            C("B17", formula="=MONTH(A6)"),
            C("B18", formula="=DAY(A6)"),
            C("B19", formula="=YEAR(A7)"),
            C("B20", formula="=MONTH(A7)"),
            C("B21", formula="=DAY(A7)"),
            C("B22", formula="=YEAR(2958465)"),
            C("B23", formula="=YEAR(2958466)"),
            C("B24", formula="=YEAR(A1+0)"),
            C("B25", formula="=A1+1"),
            C("B26", formula="=YEAR(A1)+A1"),
            C("B27", formula="=MONTH(A1+30)"),
            C("B28", formula="=DAY(A1+1)"),
        ),
        workbook_stem="year_month_day",
        rtol=0,
        atol=0,
        fail_fast=False,
    )
