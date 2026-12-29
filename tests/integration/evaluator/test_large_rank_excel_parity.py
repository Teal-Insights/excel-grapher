"""LARGE and RANK: evaluator matches live Excel on synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

_DATA = (
    C("A1", value=3),
    C("A2", value=7),
    C("A3", value="x"),
    C("A4", value=7),
    C("A5", value=True),
    # A6 left blank.
    C("A7", value=-1),
)


@pytest.mark.slow
def test_large_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            C("B10", value=5),
            C("B11", formula="=1/0"),
            C("C1", formula="=LARGE(A1:A7,1)"),
            C("C2", formula="=LARGE(A1:A7,2)"),
            C("C3", formula="=LARGE(A1:A7,3)"),
            C("C4", formula="=LARGE(A1:A7,4)"),
            C("C5", formula="=LARGE(A1:A7,5)"),
            C("C6", formula="=LARGE(A1:A7,0)"),
            C("C7", formula="=LARGE(A1:A7,1.5)"),
            C("C8", formula='=LARGE(A1:A7,"2")'),
            C("C9", formula="=LARGE(B10:B11,1)"),
            C("C10", formula="=LARGE(B10,1)"),
        ),
        workbook_stem="large",
        fail_fast=False,
    )


@pytest.mark.slow
def test_rank_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            C("C1", formula="=RANK(3,A1:A7)"),
            C("C2", formula="=RANK(7,A1:A7)"),
            C("C3", formula="=RANK(-1,A1:A7)"),
            C("C4", formula="=RANK(3,A1:A7,1)"),
            C("C5", formula="=RANK(7,A1:A7,1)"),
            C("C6", formula="=RANK(4,A1:A7)"),
            C("C7", formula="=RANK(A2,A1:A7)"),
            C("C8", formula='=RANK("3",A1:A7)'),
            C("C9", formula="=RANK(3,A1:A7,-1)"),
        ),
        workbook_stem="rank",
        fail_fast=False,
    )
