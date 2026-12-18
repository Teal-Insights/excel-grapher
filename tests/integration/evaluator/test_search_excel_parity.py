"""SEARCH: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell, assert_evaluator_matches_live_excel


@pytest.mark.slow
def test_search_excel_parity_matching(tmp_path: Path) -> None:
    """Case-insensitive matching, wildcards, escapes, start_num and number coercion."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            LiveExcelCell("A1", value="Total Revenue"),
            LiveExcelCell("A2", value="a*b?c~d"),
            LiveExcelCell("A3", value=2010),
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
        ),
        targets=tuple(f"S!B{row}" for row in range(1, 11)),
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
            LiveExcelCell("B1", formula='=SEARCH("z",A1)'),
            LiveExcelCell("B2", formula='=SEARCH("a",A1,0)'),
            LiveExcelCell("B3", formula='=SEARCH("c",A1,4)'),
            LiveExcelCell("B4", formula='=SEARCH("",A1,4)'),
            LiveExcelCell("B5", formula='=SEARCH("","")'),
            LiveExcelCell("B6", formula='=SEARCH("a",A2)'),
            LiveExcelCell("B7", formula="=SEARCH(A2,A1,1/0)"),
            LiveExcelCell("B8", formula='=SEARCH("a?",A1)'),
            LiveExcelCell("B9", formula='=ISNUMBER(SEARCH("B",A1))'),
        ),
        targets=tuple(f"S!B{row}" for row in range(1, 10)),
        workbook_stem="search_errors",
    )
