"""SEARCH: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_search_excel_parity_matching(tmp_path: Path) -> None:
    """Case-insensitive matching, wildcards, escapes, newlines, start_num and coercion."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value="Total Revenue"),
            LiveExcelCell("A2", value="a*b?c~d"),
            LiveExcelCell("A3", value=2010),
            LiveExcelCell("A4", value="a\nb"),
            LiveExcelCell("A5", value="ßa"),
            LiveExcelCell("B1", formula='=SEARCH("REV",A1)'),
            LiveExcelCell("B2", formula='=SEARCH("t*l",A1,2)'),
            LiveExcelCell("B3", formula='=SEARCH("?e",A1)'),
            LiveExcelCell("B4", formula='=SEARCH("~*",A2)'),
            LiveExcelCell("B5", formula='=SEARCH("~?",A2)'),
            LiveExcelCell("B6", formula='=SEARCH("~~",A2)'),
            LiveExcelCell("B7", formula="=SEARCH(1,A3)"),
            LiveExcelCell("B8", formula='=SEARCH("e",A1,9.9)'),
            LiveExcelCell("B9", formula='=SEARCH("",A1,5)'),
            LiveExcelCell("B10", formula='=SEARCH("e",A1,"10")'),
            LiveExcelCell("B11", formula='=SEARCH("~",A1)'),
            LiveExcelCell("B12", formula='=SEARCH("~",A2)'),
            LiveExcelCell("B13", formula='=SEARCH("t~",A1)'),
            LiveExcelCell("B14", formula='=SEARCH("~~~",A2)'),
            LiveExcelCell("B15", formula='=SEARCH("~r",A1)'),
            LiveExcelCell("B16", formula='=SEARCH("a*b",A4)'),
            LiveExcelCell("B17", formula='=SEARCH("a?b",A4)'),
            LiveExcelCell("B18", formula='=SEARCH("a",A5)'),
            LiveExcelCell("B19", formula='=SEARCH("t",A1,TRUE)'),
        ),
        targets=tuple(f"S!B{row}" for row in range(1, 20)),
        workbook_stem="search_matching",
    )


@pytest.mark.slow
def test_search_excel_parity_value_errors(tmp_path: Path) -> None:
    """No match, start_num bounds, empty text, and error propagation."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value="abc"),
            LiveExcelCell("A2", formula="=NA()"),
            LiveExcelCell("A3", value="SS"),
            LiveExcelCell("B1", formula='=SEARCH("z",A1)'),
            LiveExcelCell("B2", formula='=SEARCH("a",A1,0)'),
            LiveExcelCell("B3", formula='=SEARCH("c",A1,4)'),
            LiveExcelCell("B4", formula='=SEARCH("",A1,4)'),
            LiveExcelCell("B5", formula='=SEARCH("","")'),
            LiveExcelCell("B6", formula='=SEARCH("a",A2)'),
            LiveExcelCell("B7", formula="=SEARCH(A2,A1,1/0)"),
            LiveExcelCell("B8", formula='=SEARCH("c?",A1)'),
            LiveExcelCell("B9", formula='=ISNUMBER(SEARCH("B",A1))'),
            LiveExcelCell("B10", formula='=ISNUMBER(SEARCH("z",A1))'),
            LiveExcelCell("B11", formula='=IFERROR(SEARCH("z",A1),-1)'),
            LiveExcelCell("B12", formula='=SEARCH("a",A1,FALSE)'),
            LiveExcelCell("B13", formula='=SEARCH("a",A1,0.9)'),
            LiveExcelCell("B14", formula='=SEARCH("a",A1,A4)'),
            LiveExcelCell("B15", formula='=SEARCH("ß",A3)'),
            LiveExcelCell("B16", formula='=SEARCH("~~~",A1)'),
        ),
        targets=tuple(f"S!B{row}" for row in range(1, 17)),
        workbook_stem="search_errors",
    )
