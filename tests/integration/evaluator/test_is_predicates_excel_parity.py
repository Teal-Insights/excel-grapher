"""ISBLANK/ISERROR/ISNA/ISNUMBER/ISTEXT: evaluator matches live Excel (integration, slow).

Each predicate probes the same column of value kinds (number, numeric text, bool,
errors, empty-string formula, true blank). Requires xlwings or WSL/COM; skips cleanly
when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

_PREDICATES = ("ISBLANK", "ISERROR", "ISNA", "ISNUMBER", "ISTEXT")


@pytest.mark.slow
def test_is_predicates_excel_parity_cell_kinds(tmp_path: Path) -> None:
    probes = (
        C("A1", value=1),
        C("A2", value="1"),
        C("A3", value=True),
        C("A4", formula="=1/0"),
        C("A5", formula="=NA()"),
        C("A6", formula='=""'),
        # A7 left blank.
        C("A8", value=0),
    )
    predicates = tuple(
        C(f"{col}{row}", formula=f"={fn}(A{row})")
        for col, fn in zip("CDEFG", _PREDICATES, strict=True)
        for row in range(1, 9)
    )
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(*probes, *predicates),
        targets=tuple(f"S!{cell.address}" for cell in predicates),
        workbook_stem="is_predicates_cells",
        fail_fast=False,
    )


@pytest.mark.slow
def test_is_predicates_excel_parity_inline_arguments(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("B1", formula='=ISBLANK("")'),
            C("B2", formula="=ISERROR(1/0)"),
            C("B3", formula='=ISERROR("x"+1)'),
            C("B4", formula="=ISNA(NA())"),
            C("B5", formula="=ISNA(1/0)"),
            C("B6", formula='=ISNUMBER("1")'),
            C("B7", formula="=ISNUMBER(1+1)"),
            C("B8", formula='=ISTEXT("")'),
            C("B9", formula="=ISTEXT(TRUE)"),
            C("B10", formula="=IF(ISNUMBER(1/0),1,2)"),
        ),
        workbook_stem="is_predicates_inline",
        fail_fast=False,
    )
