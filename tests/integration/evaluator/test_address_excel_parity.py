"""ADDRESS: evaluator matches live Excel on small synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_address_excel_parity_abs_modes_and_styles(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=2),
            C("A2", value=3),
            C("B1", formula="=ADDRESS(2,3)"),
            C("B2", formula="=ADDRESS(2,3,2)"),
            C("B3", formula="=ADDRESS(2,3,3)"),
            C("B4", formula="=ADDRESS(2,3,4)"),
            C("B5", formula="=ADDRESS(2,3,1,FALSE)"),
            C("B6", formula="=ADDRESS(2,3,4,FALSE)"),
            C("B7", formula='=ADDRESS(2,3,1,TRUE,"Sheet 2")'),
            C("B8", formula='=ADDRESS(2,3,1,TRUE,"Data")'),
            C("B9", formula="=ADDRESS(1,27,4)"),
            C("B10", formula="=ADDRESS(1,16384,4)"),
            C("B11", formula="=ADDRESS(A1,A2)"),
            C("B12", formula="=ADDRESS(2.9,3.9)"),
        ),
        workbook_stem="address_modes",
        fail_fast=False,
    )


@pytest.mark.slow
def test_address_excel_parity_invalid_arguments(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("B1", formula="=ADDRESS(0,1)"),
            C("B2", formula="=ADDRESS(1,0)"),
            C("B3", formula="=ADDRESS(1,16385)"),
            C("B4", formula="=ADDRESS(1048577,1)"),
            C("B5", formula="=ADDRESS(1,1,5)"),
            C("B6", formula='=ADDRESS("x",1)'),
            C("B7", formula="=ADDRESS(1/0,1)"),
        ),
        workbook_stem="address_invalid",
        fail_fast=False,
    )
