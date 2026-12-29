"""Top-level +/- close-to-zero snapping (KB 78113): evaluator matches live Excel (slow).

Complements ``test_top_level_zero_snap_parity.py`` (evaluator ↔ codegen). Requires
xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel

C = LiveExcelCell


@pytest.mark.slow
def test_top_level_zero_snap_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=0.1),
            C("A2", value=0.2),
            C("A3", value=0.3),
            C("A4", value=33.33333333333332),
            C("A5", value=33.333333333333336),
            # Top-level +/- snaps to exact 0.0
            C("B1", formula="=A1+A2-A3"),
            C("B2", formula="=(A1+A2)-A3"),
            C("B3", formula="=A1+(A2-A3)"),
            C("B4", formula="=+A1+A2-A3"),
            C("B5", formula="=A4-A5"),
            C("B6", formula="=-A4+A5"),
            C("B7", formula="=1.333+1.225-1.333-1.225"),
            C("B8", formula="=0.5-0.4-0.1"),
            C("B9", formula="=IF(B5=0,0,0.31)"),
            C("B10", formula="=1+2^-50-1"),
            C("B11", formula="=140737488355328+0.1-140737488355328"),
            # Parenthesized or non-outermost +/- keeps raw IEEE-754 residue
            C("C1", formula="=(A1+A2-A3)"),
            C("C2", formula="=((A1+A2-A3))"),
            C("C3", formula="=+(A1+A2-A3)"),
            C("C4", formula="=-(A1+A2-A3)"),
            C("C5", formula="=1*(A1+A2-A3)"),
            C("C6", formula="=A1+A2-A3+0"),
            C("C7", formula="=IF(TRUE,A1+A2-A3,0)"),
            C("C8", formula="=A1+A2-A3=0"),
            C("C9", formula="=1+2^-49-1"),
            C("C10", formula="=70368744177664-0.1-70368744177664"),
        ),
        workbook_stem="top_level_zero_snap",
        rtol=0,
        atol=0,
        fail_fast=False,
    )
