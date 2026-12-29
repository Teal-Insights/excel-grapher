"""HLOOKUP: evaluator matches live Excel on small synthetic workbooks (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_hlookup_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=10),
            C("B1", value=20),
            C("C1", value=30),
            C("A2", value="alpha"),
            C("B2", value="beta"),
            C("C2", value="gamma"),
            C("A3", value=1),
            C("B3", value=2),
            C("C3", value=3),
            C("A5", value="Apple"),
            C("B5", value="Banana"),
            C("C5", value="Cherry"),
            C("A6", value=100),
            C("B6", value=200),
            C("C6", value=300),
            C("A8", value=1),
            C("B8", value="x"),
            C("C8", value=2),
            C("A9", value="a"),
            C("B9", value="text"),
            C("C9", value="b"),
            # Error key in lookup row (A11:C12).
            C("A11", value=1),
            C("B11", formula="=1/0"),
            C("C11", value=2),
            C("A12", value="a"),
            C("B12", value="err"),
            C("C12", value="b"),
            # Trailing blank in lookup row (A14:D15; D14 intentionally blank).
            C("A14", value=1),
            C("B14", value=2),
            C("C14", value=3),
            C("A15", value=10),
            C("B15", value=20),
            C("C15", value=30),
            C("D15", value=40),
            C("E1", formula="=HLOOKUP(20,A1:C3,2,FALSE)"),
            C("E2", formula="=HLOOKUP(25,A1:C3,3)"),
            C("E3", formula="=HLOOKUP(25,A1:C3,3,TRUE)"),
            C("E4", formula="=HLOOKUP(5,A1:C3,2)"),
            C("E5", formula="=HLOOKUP(99,A1:C3,2,FALSE)"),
            C("E6", formula="=HLOOKUP(20,A1:C3,4,FALSE)"),
            C("E7", formula="=HLOOKUP(20,A1:C3,0,FALSE)"),
            C("E8", formula='=HLOOKUP("b*",A5:C6,2,FALSE)'),
            C("E9", formula='=HLOOKUP("cherry",A5:C6,2,FALSE)'),
            C("E10", formula="=HLOOKUP(99,A1:C3,3)"),
            C("E11", formula='=HLOOKUP("20",A1:C3,2,FALSE)'),
            C("E12", formula="=HLOOKUP(1,A8:C9,2,TRUE)"),
            C("E13", formula="=HLOOKUP(1.5,A8:C9,2,TRUE)"),
            C("E14", formula="=HLOOKUP(2,A8:C9,2,TRUE)"),
            C("E15", formula='=HLOOKUP("z",A8:C9,2,TRUE)'),
            C("E16", formula="=HLOOKUP(1.5,A11:C12,2,TRUE)"),
            C("E17", formula='=HLOOKUP("z",A11:C12,2,TRUE)'),
            C("E18", formula="=HLOOKUP(5,A14:D15,2,TRUE)"),
        ),
        workbook_stem="hlookup",
        fail_fast=False,
    )
