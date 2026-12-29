"""OFFSET, INDIRECT, ROW, COLUMN and COLUMNS: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

_GRID = (
    C("A1", value=1),
    C("A2", value=2),
    C("A3", value=3),
    C("B1", value=10),
    C("B2", value=20),
    C("B3", value=30),
    C("C1", value=100),
    C("C2", value=200),
    C("C3", value=300),
)


@pytest.mark.slow
def test_offset_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_GRID,
            C("E1", value=2),
            C("F1", formula="=OFFSET(A1,1,1)"),
            C("F2", formula="=OFFSET(A1,E1,0)"),
            C("F3", formula="=SUM(OFFSET(A1,0,0,2,2))"),
            C("F4", formula="=SUM(OFFSET(A1,1,1,2,2))"),
            C("F5", formula="=OFFSET(B2,-1,-1)"),
            C("F7", formula="=SUM(OFFSET(A1:B2,1,1))"),
            C("F8", formula="=OFFSET(C3,0,0)"),
            C("F9", formula="=SUM(OFFSET(A1,0,1,3))"),
        ),
        workbook_stem="offset",
        fail_fast=False,
    )


@pytest.mark.slow
def test_indirect_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_GRID,
            C("E1", value="B2"),
            C("E2", value="A1:A3"),
            C("F1", formula='=INDIRECT("A2")'),
            C("F4", formula='=INDIRECT("S!C3")'),
            C("F8", formula='=SUM(INDIRECT("B1:C2"))'),
        ),
        workbook_stem="indirect",
        fail_fast=False,
    )


@pytest.mark.slow
def test_row_column_columns_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_GRID,
            C("F1", formula="=ROW()"),
            C("F2", formula="=ROW(C5)"),
            C("F3", formula="=COLUMN()"),
            C("F4", formula="=COLUMN(D1)"),
            C("F5", formula="=COLUMNS(A1:C5)"),
            C("F6", formula="=COLUMNS(B2)"),
            C("F7", formula="=ROW(B2:C9)"),
            C("F8", formula="=COLUMN(B2:D2)"),
            C("F9", formula="=SUM(ROW(A1:A3))"),
            C("F10", formula="=COLUMNS(OFFSET(A1,0,0,1,4))"),
            C("F11", formula="=ROW(INDEX(A1:A3,2))"),
        ),
        workbook_stem="row_column",
        fail_fast=False,
    )


# Known gaps: the grapher resolves OFFSET/INDIRECT targets statically while building
# the graph and raises `ValueError` where Excel evaluates to a value or `#REF!`.
_STATIC_REF_GAP = pytest.mark.xfail(
    raises=ValueError,
    strict=True,
    reason="grapher static OFFSET/INDIRECT resolution rejects this reference form",
)


@pytest.mark.slow
@_STATIC_REF_GAP
@pytest.mark.parametrize(
    "formula",
    [
        pytest.param("=OFFSET(A1,-1,0)", id="offset-before-sheet-start"),
        pytest.param("=INDIRECT(E1)", id="indirect-cell-text"),
        pytest.param("=SUM(INDIRECT(E2))", id="indirect-cell-range-text"),
        pytest.param('=INDIRECT("B"&3)', id="indirect-concatenated-text"),
        pytest.param('=INDIRECT("R2C3",FALSE)', id="indirect-r1c1"),
        pytest.param('=INDIRECT("not a ref")', id="indirect-invalid-text"),
    ],
)
def test_reference_funcs_excel_parity_static_resolution_gaps(tmp_path: Path, formula: str) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_GRID,
            C("E1", value="B2"),
            C("E2", value="A1:A3"),
            C("F1", formula=formula),
        ),
        workbook_stem="reference_gap",
    )
