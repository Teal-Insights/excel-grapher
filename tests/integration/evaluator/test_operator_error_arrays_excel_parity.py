"""Element-wise operator per-cell error arrays: evaluator matches live Excel (#285).

Validates live Excel behavior for embedded errors in element-wise compare
(`=`, `<>`, `<`, `>`, `<=`, `>=`), unary (`-`, `+`, `%`), and concat (`&`)
array expressions, plus their interaction with downstream `INDEX`, `LOOKUP`,
`MATCH`, and `SUMPRODUCT`.

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

# Source columns containing embedded errors and mixed types:
#   A1:A5 -> "alpha", #DIV/0!, "beta", #N/A, "alpha"
#   B1:B5 -> 10, 20, 30, 40, 50
#   C1:C5 -> 10, #DIV/0!, "abc", 40, -5
#   D1:D5 -> "x", "y", "z", "w", "v"
#   E1:E2 -> #REF!, #N/A
#   F1:F2 -> #N/A, #DIV/0!
#   G1    -> #DIV/0! (scalar error for broadcast checks)
_DATA = (
    C("A1", value="alpha"),
    C("A2", formula="=1/0"),
    C("A3", value="beta"),
    C("A4", formula="=NA()"),
    C("A5", value="alpha"),
    C("B1", value=10),
    C("B2", value=20),
    C("B3", value=30),
    C("B4", value=40),
    C("B5", value=50),
    C("C1", value=10),
    C("C2", formula="=1/0"),
    C("C3", value="abc"),
    C("C4", value=40),
    C("C5", value=-5),
    C("D1", value="x"),
    C("D2", value="y"),
    C("D3", value="z"),
    C("D4", value="w"),
    C("D5", value="v"),
    C("E1", formula="=INDEX(A1:A2,5)"),
    C("E2", formula="=NA()"),
    C("F1", formula="=NA()"),
    C("F2", formula="=1/0"),
    C("G1", formula="=1/0"),
    C("K1", value="#N"),
    C("K2", value="ok"),
    C("L1", value="/A"),
    C("L2", value="!"),
)


@pytest.mark.slow
def test_compare_per_cell_error_arrays_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            C("H1", formula='=INDEX(A1:A5="alpha",1)', array=True),
            C("H2", formula='=INDEX(A1:A5="alpha",2)', array=True),
            C("H3", formula='=INDEX(A1:A5="alpha",3)', array=True),
            C("H4", formula='=INDEX(A1:A5="alpha",4)', array=True),
            C("H5", formula='=INDEX(A1:A5="alpha",5)', array=True),
            C("H6", formula='=INDEX(A1:A5<>"alpha",3)', array=True),
            C("H7", formula="=INDEX(C1:C5>5,1)", array=True),
            C("H8", formula="=INDEX(C1:C5>5,2)", array=True),
            C("H9", formula="=INDEX(C1:C5>5,5)", array=True),
            C("H10", formula="=INDEX(C1:C5>=10,1)", array=True),
            C("H11", formula="=INDEX(C1:C5<0,5)", array=True),
            C("H12", formula="=INDEX(C1:C5<=10,1)", array=True),
            # Left error wins over right error per element.
            C("H13", formula="=INDEX(E1:E2=F1:F2,1)", array=True),
            C("H14", formula="=INDEX(E1:E2=F1:F2,2)", array=True),
            # Downstream consumers: LOOKUP, MATCH, SUMPRODUCT.
            C("H15", formula='=LOOKUP(2,1/(A1:A5="alpha"),B1:B5)', array=True),
            C("H16", formula='=MATCH(TRUE,A1:A5="beta",0)', array=True),
            C("H17", formula='=SUMPRODUCT(--(A1:A5="alpha"),B1:B5)'),
            C("H18", formula='=SUMPRODUCT(--(D1:D5="z"),B1:B5)'),
            # Scalar error broadcast with an array.
            C("H19", formula="=INDEX(A1:A5=G1,1)", array=True),
            C("H20", formula="=INDEX(E1:E2=G1,1)", array=True),
        ),
        workbook_stem="compare_error_arrays",
        fail_fast=False,
    )


@pytest.mark.slow
def test_unary_per_cell_error_arrays_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            # Unary minus: embedded error and non-numeric text stay per-cell.
            C("H1", formula="=INDEX(-C1:C5,1)", array=True),
            C("H2", formula="=INDEX(-C1:C5,2)", array=True),
            C("H3", formula="=INDEX(-C1:C5,3)", array=True),
            C("H4", formula="=INDEX(-C1:C5,4)", array=True),
            C("H5", formula="=INDEX(-C1:C5,5)", array=True),
            # Unary plus on numeric/error elements (avoiding text coercion edge).
            C("H6", formula="=INDEX(+C1:C2,1)", array=True),
            C("H7", formula="=INDEX(+C1:C2,2)", array=True),
            # Postfix percent.
            C("H8", formula="=INDEX(C1:C5%,1)", array=True),
            C("H9", formula="=INDEX(C1:C5%,2)", array=True),
            C("H10", formula="=INDEX(C1:C5%,3)", array=True),
            C("H11", formula="=INDEX(C1:C5%,4)", array=True),
            # Double unary negation on compare array with embedded errors.
            C("H12", formula='=INDEX(--(A1:A5="alpha"),1)', array=True),
            C("H13", formula='=INDEX(--(A1:A5="alpha"),2)', array=True),
            C("H14", formula='=INDEX(--(A1:A5="alpha"),3)', array=True),
            C("H15", formula='=INDEX(--(A1:A5="alpha"),5)', array=True),
            # Downstream LOOKUP skipping unary errors.
            C("H16", formula="=LOOKUP(2,1/((-C1:C5)>0),B1:B5)", array=True),
            # Unary plus preserves text elements rather than coercing to #VALUE!.
            C("H17", formula="=INDEX(+C1:C5,3)", array=True),
        ),
        workbook_stem="unary_error_arrays",
        fail_fast=False,
    )


@pytest.mark.slow
def test_concat_per_cell_error_arrays_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_DATA,
            # Embedded error stays an error per cell, not stringified.
            C("H1", formula='=INDEX(A1:A5&"!",1)', array=True),
            C("H2", formula='=INDEX(A1:A5&"!",2)', array=True),
            C("H3", formula='=INDEX(A1:A5&"!",3)', array=True),
            C("H4", formula='=INDEX(A1:A5&"!",4)', array=True),
            C("H5", formula="=INDEX(D1:D5&A1:A5,1)", array=True),
            C("H6", formula="=INDEX(D1:D5&A1:A5,2)", array=True),
            # Left error wins over right error per cell.
            C("H7", formula="=INDEX(E1:E2&F1:F2,1)", array=True),
            C("H8", formula="=INDEX(E1:E2&F1:F2,2)", array=True),
            # Downstream composite-key MATCH skips embedded error and does not
            # falsely match stringified error text.
            C("H9", formula='=MATCH("betaz",A1:A5&D1:D5,0)', array=True),
            C("H10", formula='=MATCH("#DIV/0!y",A1:A5&D1:D5,0)', array=True),
            # Scalar error broadcast with an array.
            C("H11", formula="=INDEX(A1:A5&G1,1)", array=True),
            C("H12", formula="=INDEX(G1&A1:A5,1)", array=True),
            C("H13", formula="=INDEX(E1:E2&G1,1)", array=True),
            # Computed intermediate text "#N/A" is not an error.
            C("H14", formula='=INDEX((K1:K2&L1:L2)&"!",1)', array=True),
            C("H15", formula="=ISERROR(INDEX(K1:K2&L1:L2,1))", array=True),
        ),
        workbook_stem="concat_error_arrays",
        fail_fast=False,
    )
