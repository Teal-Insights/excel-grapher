"""COUNT and COUNTA: evaluator matches live Excel on synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_count_and_counta_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=1),
            C("A2", value="2"),
            C("A3", value=True),
            C("A4", formula="=1/0"),
            C("A6", formula='=""'),
            C("A7", value=3.5),
            C("C1", formula="=COUNT(A1:A7)"),
            C("C2", formula='=COUNT(1,"2",TRUE,"x")'),
            C("C3", formula="=COUNT(1/0,1)"),
            C("C4", formula="=COUNT(A5)"),
            C("C5", formula="=COUNT(A1:A7,10)"),
            C("C6", formula="=COUNTA(A1:A7)"),
            C("C7", formula='=COUNTA(1,"",TRUE)'),
            C("C8", formula="=COUNTA(A5)"),
            C("C9", formula="=COUNTA(A6)"),
            C("C10", formula="=COUNTA(1/0)"),
        ),
        workbook_stem="count_counta",
        fail_fast=False,
    )
