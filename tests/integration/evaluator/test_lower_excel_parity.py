"""LOWER: evaluator matches live Excel on small synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_lower_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value="MiXeD Case 123"),
            C("A2", value=True),
            C("A3", value=1.25),
            C("B1", formula="=LOWER(A1)"),
            C("B2", formula="=LOWER(A2)"),
            C("B3", formula="=LOWER(A3)"),
            C("B4", formula="=LOWER(A4)"),
            C("B5", formula='=LOWER("ÄÖÜ")'),
            C("B6", formula="=LOWER(NA())"),
            C("B7", formula='=LOWER("x")&LOWER(FALSE)'),
        ),
        workbook_stem="lower",
        fail_fast=False,
    )
