"""SUM, AVERAGE, MIN and MAX: evaluator matches live Excel (integration, slow).

Probes Excel's split between direct arguments (numeric text and booleans are coerced)
and range arguments (text and booleans are ignored), plus error propagation. Requires
xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

_FUNCTIONS = ("SUM", "AVERAGE", "MIN", "MAX")

_MIXED_RANGE = (
    C("A1", value=4),
    C("A2", value="100"),
    C("A3", value=True),
    C("A4", value=-2),
    # A5 left blank.
    C("A6", value="text"),
    C("A7", value=10),
)


@pytest.mark.slow
def test_aggregates_excel_parity_range_and_direct_args(tmp_path: Path) -> None:
    formulas = []
    for col, fn in zip("CDEF", _FUNCTIONS, strict=True):
        formulas.extend(
            [
                C(f"{col}1", formula=f"={fn}(A1:A7)"),
                C(f"{col}2", formula=f'={fn}(4,"100",TRUE)'),
                C(f"{col}3", formula=f"={fn}(A1:A7,-50,50)"),
                C(f"{col}4", formula=f"={fn}(A2,A3)"),
                C(f"{col}5", formula=f"={fn}(A5)"),
                C(f"{col}6", formula=f'={fn}(1,"x")'),
                C(f"{col}7", formula=f"={fn}(A1:A7,1/0)"),
                C(f"{col}8", formula=f"={fn}(A6:A6)"),
            ]
        )
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(*_MIXED_RANGE, *formulas),
        workbook_stem="aggregates_mixed",
        fail_fast=False,
    )


@pytest.mark.slow
def test_aggregates_excel_parity_error_cells_in_range(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=1),
            C("A2", formula="=NA()"),
            C("A3", formula="=1/0"),
            C("C1", formula="=SUM(A1:A3)"),
            C("D1", formula="=AVERAGE(A1:A3)"),
            C("E1", formula="=MIN(A1:A3)"),
            C("F1", formula="=MAX(A1:A3)"),
            C("C2", formula="=SUM(A1,A3,A2)"),
        ),
        workbook_stem="aggregates_errors",
        fail_fast=False,
    )


@pytest.mark.slow
def test_aggregates_excel_parity_floating_point_sum(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=0.1),
            C("A2", value=0.2),
            C("A4", value=1e15),
            C("A5", value=1),
            C("C3", formula="=SUM(A4:A5)"),
            C("C4", formula="=AVERAGE(A1:A2)"),
        ),
        workbook_stem="aggregates_float",
        rtol=0,
        atol=0,
        fail_fast=False,
    )


@pytest.mark.slow
@pytest.mark.xfail(
    raises=AssertionError,
    strict=True,
    reason="Excel snaps near-zero sums to 0 and compares at ~15 digits; IEEE arithmetic does not",
)
@pytest.mark.parametrize(
    "formula",
    [
        pytest.param("=SUM(A1:A3)", id="near-zero-sum"),
        pytest.param("=SUM(A1:A2)=0.3", id="fifteen-digit-equality"),
    ],
)
def test_aggregates_excel_parity_float_heuristics_gap(tmp_path: Path, formula: str) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value=0.1),
            C("A2", value=0.2),
            C("A3", value=-0.3),
            C("C1", formula=formula),
        ),
        workbook_stem="aggregates_float_gap",
        rtol=0,
        atol=0,
    )
