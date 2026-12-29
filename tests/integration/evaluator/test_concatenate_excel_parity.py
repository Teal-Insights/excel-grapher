"""CONCATENATE: evaluator matches live Excel on small synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_concatenate_excel_parity_value_coercion(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value="x"),
            C("A2", value=1.5),
            C("A3", value=True),
            C("B1", formula='=CONCATENATE("a",1,TRUE)'),
            C("B2", formula="=CONCATENATE(A1,A2,A3,A4)"),
            C("B3", formula="=CONCATENATE(0.1+0.2)"),
            C("B4", formula="=CONCATENATE(1E+20)"),
            C("B5", formula="=CONCATENATE(123456789012)"),
            C("B6", formula="=CONCATENATE(1/3)"),
            C("B7", formula="=CONCATENATE(-0.5,FALSE)"),
            C("B8", formula='=CONCATENATE("z",A4)'),
            C("B9", formula="=CONCATENATE(1E-7)"),
            C("B10", formula="=CONCATENATE(2/3*1000000)"),
        ),
        workbook_stem="concatenate_values",
        fail_fast=False,
    )


@pytest.mark.slow
def test_concatenate_excel_parity_errors(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", formula="=NA()"),
            C("B1", formula='=CONCATENATE("a",A1)'),
            C("B2", formula='=CONCATENATE(1/0,"a")'),
        ),
        workbook_stem="concatenate_errors",
        fail_fast=False,
    )
