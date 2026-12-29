"""TEXT: evaluator matches live Excel on the supported number formats (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from fastpyxl.utils import get_column_letter

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

_FORMATS = (
    "#",
    "##",
    "#,###",
    "#.##",
    "0",
    "00",
    "#0",
    "0.0",
    "0.00",
    "0.000",
    "#,##0",
    "#,##0.0",
    "#,##0.00",
    "0%",
    "#%",
    "#0%",
    "0.0%",
    "0.00%",
    "$#,##0.00",
    "0.00E+00",
    "0.00e+00",
    '#,##0;(#,##0);"-"',
    "[>100]0",
    "[<0]0",
    "[<0](0);0",
)
_VALUES = (1234.5678, 2.5, -2.5, 0.125, -0.0001, 1234567.125, 0.0055, 0, 0.4, -0.4, 3.7)


@pytest.mark.slow
def test_text_excel_parity_number_formats(tmp_path: Path) -> None:
    values = tuple(C(f"A{row}", value=v) for row, v in enumerate(_VALUES, start=1))
    formats = tuple(C(f"{get_column_letter(i + 2)}1", value=f) for i, f in enumerate(_FORMATS))
    formulas = tuple(
        C(
            f"{get_column_letter(i + 2)}{row + 1}",
            formula=f"=TEXT($A{row},{get_column_letter(i + 2)}$1)",
        )
        for i in range(len(_FORMATS))
        for row in range(1, len(_VALUES) + 1)
    )
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(*values, *formats, *formulas),
        workbook_stem="text_formats",
        fail_fast=False,
    )


@pytest.mark.slow
def test_text_excel_parity_non_numeric_inputs(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            C("A1", value="abc"),
            C("A2", value="12.5"),
            C("A3", value=True),
            C("B1", formula='=TEXT(A1,"0.00")'),
            C("B2", formula='=TEXT(A2,"0.00")'),
            C("B3", formula='=TEXT(A3,"0")'),
            C("B4", formula='=TEXT(A4,"0.00")'),
            C("B5", formula='=TEXT(1/0,"0")'),
            C("B6", formula='=TEXT(1.5,"General")'),
            C("B7", formula='=TEXT(A4,"#")'),
            C("B8", formula='=TEXT(A1,"#")'),
            C("B9", formula='=TEXT(A2,"#")'),
            C("B10", formula='=TEXT(A3,"#")'),
            C("B11", formula='=TEXT(A3,"0;0;0;""is ""@")'),
            C("B12", formula='=TEXT(-0.25,"h:mm;@")'),
        ),
        workbook_stem="text_non_numeric",
        fail_fast=False,
    )


@pytest.mark.slow
def test_text_excel_parity_date_time_formats(tmp_path: Path) -> None:
    date_values = (
        0,
        1,
        59,
        60,
        61,
        3.7,
        1234.5,
        45306,
        45306.5,
        45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400,
        (12 * 3600 + 30 * 60 + 59.5) / 86400,
        (12 * 3600 + 30 * 60 + 45) / 86400,
        0.75,
        1.5,
        -0.25,
    )
    date_formats = (
        "yyyy-mm-dd",
        "m/d/yy",
        "mmm d, yyyy",
        "dddd",
        "hh:mm",
        "hh:mm:ss",
        "yyyy-mm-dd hh:mm",
        "yyyy-mm-dd hh:mm:ss",
        "h:mm AM/PM",
        "[h]:mm:ss",
        "h:mm;@",
        "[$-F800]",
        "[$-F400]",
    )
    values = tuple(C(f"A{row}", value=v) for row, v in enumerate(date_values, start=1))
    formats = tuple(C(f"{get_column_letter(i + 2)}1", value=f) for i, f in enumerate(date_formats))
    formulas = tuple(
        C(
            f"{get_column_letter(i + 2)}{row + 1}",
            formula=f"=TEXT($A{row},{get_column_letter(i + 2)}$1)",
        )
        for i in range(len(date_formats))
        for row in range(1, len(date_values) + 1)
    )
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(*values, *formats, *formulas),
        workbook_stem="text_date_formats",
        fail_fast=False,
    )
