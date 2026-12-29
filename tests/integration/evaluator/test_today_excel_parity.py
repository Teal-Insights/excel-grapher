"""TODAY: evaluator matches live Excel's serial date (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_today_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("B1", formula="=TODAY()"),
            C("B2", formula="=TODAY()-1"),
        ),
        workbook_stem="today",
        rtol=0,
        atol=0,
        fail_fast=False,
    )
