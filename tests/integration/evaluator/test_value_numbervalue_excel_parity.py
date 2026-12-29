"""VALUE and NUMBERVALUE: evaluator matches live Excel (integration, slow).

VALUE follows the machine locale; the cases below use en-US separators. Requires
xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_value_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=" 42 "),
            C("B1", formula='=VALUE("123")'),
            C("B2", formula='=VALUE("1,234.5")'),
            C("B3", formula='=VALUE("12%")'),
            C("B4", formula='=VALUE("$1,000")'),
            C("B5", formula='=VALUE("abc")'),
            C("B6", formula="=VALUE(A1)"),
            C("B7", formula='=VALUE("1e3")'),
            C("B8", formula='=VALUE("-5")'),
            C("B9", formula='=VALUE("(5)")'),
            C("B10", formula="=VALUE(7)"),
            C("B11", formula='=VALUE("")'),
            C("B12", formula="=VALUE(A2)"),
            C("B13", formula='=VALUE(".5")'),
        ),
        workbook_stem="value",
        fail_fast=False,
    )


@pytest.mark.slow
def test_numbervalue_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("B1", formula='=NUMBERVALUE("1,234.5")'),
            C("B2", formula='=NUMBERVALUE("1.234,5",",",".")'),
            C("B3", formula='=NUMBERVALUE("12%")'),
            C("B4", formula='=NUMBERVALUE("12%%")'),
            C("B5", formula='=NUMBERVALUE(" 1 2 ")'),
            C("B6", formula='=NUMBERVALUE("")'),
            C("B7", formula='=NUMBERVALUE("abc")'),
            C("B8", formula='=NUMBERVALUE("1.2.3")'),
            C("B9", formula='=NUMBERVALUE("3,5",",")'),
            C("B10", formula="=NUMBERVALUE(5)"),
            C("B11", formula='=NUMBERVALUE("1e2")'),
        ),
        workbook_stem="numbervalue",
        fail_fast=False,
    )
