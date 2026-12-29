"""NOT, TRUE and FALSE: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_not_true_false_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=0),
            C("A2", value=2.5),
            C("A3", value="TRUE"),
            C("A4", value="x"),
            C("B1", formula="=NOT(TRUE)"),
            C("B2", formula="=NOT(A1)"),
            C("B3", formula="=NOT(A2)"),
            C("B4", formula="=NOT(A3)"),
            C("B5", formula="=NOT(A4)"),
            C("B6", formula="=NOT(A5)"),
            C("B7", formula='=NOT("false")'),
            C("B8", formula="=NOT(1/0)"),
            C("B9", formula="=TRUE()"),
            C("B10", formula="=FALSE()"),
            C("B11", formula="=TRUE()+1"),
            C("B12", formula="=NOT(FALSE())"),
        ),
        workbook_stem="not_true_false",
        fail_fast=False,
    )
