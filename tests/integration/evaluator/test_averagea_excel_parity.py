"""AVERAGEA: evaluator matches live Excel (integration, slow).

Probes Excel's AVERAGEA range/reference rules (numbers, TRUE=1, FALSE=0, text
including "" = 0, blank skipped, errors propagated), direct scalar coercion,
and KB 78113 close-to-zero snapping. Requires xlwings or WSL/COM; skips cleanly
when Excel automation is unavailable.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_averagea_excel_parity_range_and_direct_args(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=4),
            C("A2", value="100"),
            C("A3", value=True),
            C("A4", value=False),
            C("A5", value=-2),
            # A6 left blank intentionally.
            C("A7", value="text"),
            C("A8", formula='=""'),
            C("A9", value=10),
            C("A10", formula="=NA()"),
            C("A11", formula="=1/0"),
            C("A12", value=date(2028, 8, 15)),
            C("A13", value=1),
            # Range and single-cell reference semantics
            C("C1", formula="=AVERAGEA(A1:A9)"),
            C("C2", formula="=AVERAGEA(A1)"),
            C("C3", formula="=AVERAGEA(A2)"),
            C("C4", formula="=AVERAGEA(A3)"),
            C("C5", formula="=AVERAGEA(A4)"),
            C("C6", formula="=AVERAGEA(A6)"),
            C("C7", formula="=AVERAGEA(A7)"),
            C("C8", formula="=AVERAGEA(A8)"),
            C("C9", formula="=AVERAGEA(A2,A3)"),
            C("C10", formula="=AVERAGEA(A6,A1)"),
            C("C11", formula="=AVERAGEA(A6:A6)"),
            C("C12", formula="=AVERAGEA(A1:A10)"),
            C("C13", formula="=AVERAGEA(A1,A11,A10)"),
            # Direct scalar arguments
            C("C14", formula='=AVERAGEA(4,"100",TRUE)'),
            C("C15", formula="=AVERAGEA(4,FALSE)"),
            C("C16", formula='=AVERAGEA(1,"x")'),
            C("C17", formula='=AVERAGEA(1,"")'),
            C("C18", formula='=AVERAGEA("x")'),
            C("C19", formula='=AVERAGEA("")'),
            C("C20", formula="=AVERAGEA(TRUE)"),
            C("C21", formula="=AVERAGEA(FALSE)"),
            C("C22", formula='=AVERAGEA("100")'),
            C("C23", formula="=AVERAGEA(1,,3)"),
            C("C24", formula="=AVERAGEA(1,3,)"),
            C("C25", formula="=AVERAGEA(A1:A9,1/0)"),
            # Date cells in ranges and single-cell references
            C("C26", formula="=AVERAGEA(A12:A13)"),
            C("C27", formula="=AVERAGEA(A12)"),
            C("C28", formula="=AVERAGEA(A12,1)"),
            C("C29", formula="=AVERAGEA(A12:A13,A7)"),
        ),
        workbook_stem="averagea_mixed",
        fail_fast=False,
    )


@pytest.mark.slow
def test_averagea_excel_parity_zero_snap(tmp_path: Path) -> None:
    """AVERAGEA close-to-zero snapping (KB 78113) matches live Excel."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=0.1),
            C("A2", value=0.2),
            C("A3", value=-0.3),
            # A4 left blank intentionally.
            C("A5", value=0.0),
            C("A6", value="note"),
            C("A7", value=False),
            C("A8", formula='=""'),
            C("A9", value=True),
            C("A10", value=-1.3),
            C("A11", value=1.0),
            C("A12", value=2.0**-49),
            C("A13", value=-1.0),
            C("A14", value=2.0**-50),
            # Contiguous ranges ending in text / FALSE / ""
            C("D1", value=0.1),
            C("D2", value=0.2),
            C("D3", value=-0.3),
            C("D4", value="text"),
            C("E1", value=0.1),
            C("E2", value=0.2),
            C("E3", value=-0.3),
            C("E4", value=False),
            C("F1", value=0.1),
            C("F2", value=0.2),
            C("F3", value=-0.3),
            C("F4", formula='=""'),
            # Snaps to exact 0.0
            C("B1", formula="=AVERAGEA(0.1,0.2,-0.3)"),
            C("B2", formula="=AVERAGEA(A1:A3)"),
            C("B3", formula="=AVERAGEA(A1,A2,A3)"),
            C("B4", formula="=AVERAGEA(A1:A4)"),
            C("B5", formula="=AVERAGEA(A1:A3,A6)"),
            C("B6", formula="=AVERAGEA(A1:A3,A7)"),
            C("B7", formula="=AVERAGEA(A1:A3,A8)"),
            C("B8", formula="=AVERAGEA(D1:D4)"),
            C("B9", formula="=AVERAGEA(E1:E4)"),
            C("B10", formula="=AVERAGEA(F1:F4)"),
            C("B11", formula="=AVERAGEA(0.1,0.2,TRUE,-1.3)"),
            C("B12", formula="=AVERAGEA(A1,A2,A9,A10)"),
            C("B13", formula="=AVERAGEA(A1,A2,A10,A9)"),
            C("B14", formula="=AVERAGEA(A11,A14,A13)"),
            C("B15", formula="=AVERAGEA(A1,A2,-0.3)"),
            C("B16", formula="=AVERAGEA((A1:A3))"),
            C("B17", formula="=IF(AVERAGEA(A1:A3)=0,0,0.31)"),
            # Preserves raw IEEE-754 residue
            C("C1", formula="=AVERAGEA(A1:A3,A5)"),
            C("C2", formula="=AVERAGEA(A1:A3,0)"),
            C("C3", formula="=AVERAGEA(A1:A3,FALSE)"),
            C("C4", formula='=AVERAGEA(A1:A3,"0")'),
            C("C5", formula="=AVERAGEA(0.1,0.2,-0.3,)"),
            C("C6", formula="=AVERAGEA(A1+A2+A3)"),
            C("C7", formula="=AVERAGEA(A11:A13)"),
        ),
        workbook_stem="averagea_zero_snap",
        rtol=0,
        atol=0,
        fail_fast=False,
    )
