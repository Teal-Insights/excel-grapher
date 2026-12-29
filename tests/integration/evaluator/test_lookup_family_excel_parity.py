"""VLOOKUP, LOOKUP, XLOOKUP and MATCH: evaluator matches live Excel (integration, slow).

Requires xlwings or WSL/COM; skips cleanly when Excel automation is unavailable.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.utils.excel_live_parity import LiveExcelCell as C
from tests.utils.excel_live_parity import assert_evaluator_matches_live_excel

# Ascending numeric keys in A, labels in B, amounts in C; unsorted text keys in E:F.
_TABLE = (
    C("A1", value=10),
    C("A2", value=20),
    C("A3", value=30),
    C("A4", value=40),
    C("B1", value="alpha"),
    C("B2", value="beta"),
    C("B3", value="gamma"),
    C("B4", value="delta"),
    C("C1", value=1),
    C("C2", value=2),
    C("C3", value=3),
    C("C4", value=4),
    C("E1", value="Pear"),
    C("E2", value="Apple"),
    C("E3", value="Banana"),
    C("E4", value="apple"),
    C("F1", value=100),
    C("F2", value=200),
    C("F3", value=300),
    C("F4", value=400),
)


@pytest.mark.slow
def test_vlookup_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_TABLE,
            C("A6", value=1),
            C("A7", value="x"),
            C("A8", value=2),
            C("B6", value="a"),
            C("B7", value="text"),
            C("B8", value="b"),
            # Trailing blank in lookup column (J1:K4; J4 intentionally blank).
            C("J1", value=1),
            C("J2", value=2),
            C("J3", value=3),
            C("K1", value=10),
            C("K2", value=20),
            C("K3", value=30),
            C("K4", value=40),
            # Error key in lookup column (L1:M3).
            C("L1", value=1),
            C("L2", formula="=1/0"),
            C("L3", value=2),
            C("M1", value="a"),
            C("M2", value="err"),
            C("M3", value="b"),
            # Numeric-string keys (N1:O2).
            C("N1", value="1"),
            C("N2", value="2"),
            C("O1", value="s1"),
            C("O2", value="s2"),
            C("H1", formula="=VLOOKUP(20,A1:C4,2,FALSE)"),
            C("H2", formula="=VLOOKUP(25,A1:C4,3)"),
            C("H3", formula="=VLOOKUP(5,A1:C4,2)"),
            C("H4", formula="=VLOOKUP(99,A1:C4,2)"),
            C("H5", formula="=VLOOKUP(99,A1:C4,2,FALSE)"),
            C("H6", formula="=VLOOKUP(20,A1:C4,4,FALSE)"),
            C("H7", formula="=VLOOKUP(20,A1:C4,0,FALSE)"),
            C("H8", formula='=VLOOKUP("b*",E1:F4,2,FALSE)'),
            C("H9", formula='=VLOOKUP("APPLE",E1:F4,2,FALSE)'),
            C("H10", formula='=VLOOKUP("?ear",E1:F4,2,FALSE)'),
            C("H11", formula='=VLOOKUP("20",A1:C4,2,FALSE)'),
            C("H12", formula="=VLOOKUP(20,A1:C4,2.9,FALSE)"),
            C("H13", formula="=VLOOKUP(20,A1:C4,2,0)"),
            C("H14", formula="=VLOOKUP(1,A6:B8,2,TRUE)"),
            C("H15", formula="=VLOOKUP(1.5,A6:B8,2,TRUE)"),
            C("H16", formula="=VLOOKUP(2,A6:B8,2,TRUE)"),
            C("H17", formula='=VLOOKUP("z",A6:B8,2,TRUE)'),
            C("H18", formula="=VLOOKUP(5,J1:K4,2,TRUE)"),
            C("H19", formula="=VLOOKUP(1.5,L1:M3,2,TRUE)"),
            C("H20", formula='=VLOOKUP("z",L1:M3,2,TRUE)'),
            C("H21", formula="=VLOOKUP(1,N1:O2,2,TRUE)"),
        ),
        workbook_stem="vlookup",
        fail_fast=False,
    )


@pytest.mark.slow
def test_lookup_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_TABLE,
            C("A6", value=1),
            C("A7", value="x"),
            C("A8", value=2),
            C("B6", value="a"),
            C("B7", value="text"),
            C("B8", value="b"),
            # KB 213476 mixed layout: {1, 2, 3, "b", "c"}.
            C("J1", value=1),
            C("J2", value=2),
            C("J3", value=3),
            C("J4", value="b"),
            C("J5", value="c"),
            C("H1", formula="=LOOKUP(25,A1:A4,B1:B4)"),
            C("H2", formula="=LOOKUP(30,A1:A4,C1:C4)"),
            C("H3", formula="=LOOKUP(5,A1:A4,B1:B4)"),
            C("H4", formula="=LOOKUP(99,A1:A4,B1:B4)"),
            C("H5", formula="=LOOKUP(25,A1:C4)"),
            C("H6", formula="=LOOKUP(35,A1:A4)"),
            C("H7", formula='=LOOKUP("c",B1:B2,C1:C2)'),
            C("H8", formula="=LOOKUP(1.5,A6:A8,B6:B8)"),
            C("H9", formula='=LOOKUP("z",A6:A8,B6:B8)'),
            C("H10", formula="=LOOKUP(1/0,A1:A4,B1:B4)"),
            C("H11", formula='=LOOKUP("a",J1:J5)'),
            C("H12", formula="=LOOKUP(99999,J1:J5)"),
        ),
        workbook_stem="lookup",
        fail_fast=False,
    )


@pytest.mark.slow
def test_xlookup_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_TABLE,
            C("H1", formula="=XLOOKUP(30,A1:A4,B1:B4)"),
            C("H2", formula="=XLOOKUP(35,A1:A4,B1:B4)"),
            C("H3", formula='=XLOOKUP(35,A1:A4,B1:B4,"none")'),
            C("H4", formula="=XLOOKUP(35,A1:A4,B1:B4,,-1)"),
            C("H5", formula="=XLOOKUP(35,A1:A4,B1:B4,,1)"),
            C("H6", formula='=XLOOKUP("apple",E1:E4,F1:F4)'),
            C("H7", formula='=XLOOKUP("apple",E1:E4,F1:F4,,0,-1)'),
            C("H8", formula='=XLOOKUP("b*",E1:E4,F1:F4,,2)'),
            C("H9", formula='=XLOOKUP("b*",E1:E4,F1:F4)'),
            C("H10", formula="=XLOOKUP(99,A1:A4,B1:B4,,1)"),
            C("H11", formula="=XLOOKUP(5,A1:A4,B1:B4,,-1)"),
            C("H12", formula="=XLOOKUP(30,A1:A4,B1:B4,,0,2)"),
        ),
        workbook_stem="xlookup",
        fail_fast=False,
    )


@pytest.mark.slow
def test_match_excel_parity(tmp_path: Path) -> None:
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            *_TABLE,
            C("G1", value=40),
            C("G2", value=30),
            C("G3", value=20),
            C("G4", value=10),
            C("A6", value=1),
            C("A7", value="x"),
            C("A8", value=2),
            C("G6", value=2),
            C("G7", value="x"),
            C("G8", value=1),
            # KB 213476 mixed layout: {1, 2, 3, "b", "c"}.
            C("J1", value=1),
            C("J2", value=2),
            C("J3", value=3),
            C("J4", value="b"),
            C("J5", value="c"),
            # Numeric strings: {"1", "2"}.
            C("K1", value="1"),
            C("K2", value="2"),
            # Boolean isolation: {1, TRUE, 2}.
            C("L1", value=1),
            C("L2", value=True),
            C("L3", value=2),
            # Interior and trailing blanks (M2 and M5 intentionally blank; N2 blank).
            C("M1", value=1),
            C("M3", value=2),
            C("M4", value=3),
            C("N1", value=2),
            C("N3", value=1),
            # Error cell in lookup array: {1, #DIV/0!, 2}.
            C("O1", value=1),
            C("O2", formula="=1/0"),
            C("O3", value=2),
            C("H1", formula="=MATCH(30,A1:A4,0)"),
            C("H2", formula="=MATCH(25,A1:A4)"),
            C("H3", formula="=MATCH(25,A1:A4,1)"),
            C("H4", formula="=MATCH(5,A1:A4,1)"),
            C("H5", formula="=MATCH(25,G1:G4,-1)"),
            C("H6", formula="=MATCH(50,G1:G4,-1)"),
            C("H7", formula='=MATCH("apple",E1:E4,0)'),
            C("H8", formula='=MATCH("b?n*",E1:E4,0)'),
            C("H9", formula='=MATCH("30",A1:A4,0)'),
            C("H10", formula="=MATCH(30,A1:C1,0)"),
            C("H11", formula="=MATCH(30,A1:B4,0)"),
            C("H12", formula="=MATCH(TRUE,A1:A4>15,0)", array=True),
            C("H13", formula='=MATCH("~*",E1:E4,0)'),
            C("H14", formula="=MATCH(1/0,A1:A4,0)"),
            C("H15", formula='=MATCH(1/0,A1:A4,"bad")'),
            C("H16", formula="=MATCH(#VALUE!,A1:A4,0)"),
            C("H17", formula="=MATCH(#REF!,A1:A4,1)"),
            C("H18", formula="=MATCH(1,A6:A8,1)"),
            C("H19", formula="=MATCH(1.5,A6:A8,1)"),
            C("H20", formula="=MATCH(2,A6:A8,1)"),
            C("H21", formula='=MATCH("z",A6:A8,1)'),
            C("H22", formula="=MATCH(1.5,G6:G8,-1)"),
            C("H23", formula='=MATCH("a",J1:J5,1)'),
            C("H24", formula="=MATCH(99999,J1:J5,1)"),
            C("H25", formula="=MATCH(1,K1:K2,1)"),
            C("H26", formula="=MATCH(1,L2:L2,1)"),
            C("H27", formula="=MATCH(1.5,L1:L3,1)"),
            C("H28", formula="=MATCH(1.5,M1:M3,1)"),
            C("H29", formula="=MATCH(5,M1:M5,1)"),
            C("H30", formula="=MATCH(1,N1:N3,-1)"),
            C("H31", formula="=MATCH(1.5,O1:O3,1)"),
            C("H32", formula='=MATCH("z",O1:O3,1)'),
        ),
        workbook_stem="match",
        fail_fast=False,
    )


@pytest.mark.slow
def test_approximate_lookup_error_cells_excel_parity(tmp_path: Path) -> None:
    """Approximate MATCH, VLOOKUP, and HLOOKUP skip error cells in the lookup vector (#1157)."""
    assert_evaluator_matches_live_excel(
        tmp_path=tmp_path,
        sheet="S",
        cells=(
            # Ascending column with error in middle (A1:C3)
            C("A1", value=1),
            C("A2", formula="=1/0"),
            C("A3", value=2),
            C("C1", value="a"),
            C("C2", value="err"),
            C("C3", value="b"),
            # Descending column with error in middle (D1:D3)
            C("D1", value=2),
            C("D2", formula="=1/0"),
            C("D3", value=1),
            # Horizontal table with error in middle (A5:C6)
            C("A5", value=1),
            C("B5", formula="=1/0"),
            C("C5", value=2),
            C("A6", value="a"),
            C("B6", value="err"),
            C("C6", value="b"),
            # Trailing error column (E1:F3)
            C("E1", value=1),
            C("E2", value=2),
            C("E3", formula="=1/0"),
            C("F1", value="first"),
            C("F2", value="second"),
            C("F3", value="bad"),
            # All-error column (G1:G2)
            C("G1", formula="=1/0"),
            C("G2", formula="=NA()"),
            # Approximate and exact lookup formulas
            C("H1", formula="=MATCH(1,A1:A3,1)"),
            C("H2", formula="=MATCH(2,A1:A3,1)"),
            C("H3", formula="=MATCH(1,A1:A3)"),
            C("H4", formula="=MATCH(2,D1:D3,-1)"),
            C("H5", formula="=MATCH(1,D1:D3,-1)"),
            C("H6", formula="=MATCH(5,E1:E3,1)"),
            C("H7", formula="=VLOOKUP(1,A1:C3,3,TRUE)"),
            C("H8", formula="=VLOOKUP(2,A1:C3,3,TRUE)"),
            C("H9", formula="=VLOOKUP(5,E1:F3,2,TRUE)"),
            C("H10", formula="=HLOOKUP(1,A5:C6,2,TRUE)"),
            C("H11", formula="=HLOOKUP(2,A5:C6,2,TRUE)"),
            C("H12", formula="=MATCH(2,A1:A3,0)"),
            C("H13", formula="=VLOOKUP(2,A1:C3,3,FALSE)"),
            C("H14", formula="=HLOOKUP(2,A5:C6,2,FALSE)"),
            C("H15", formula="=MATCH(1,G1:G2,1)"),
            C("H16", formula="=MATCH(1,G1:G2,-1)"),
        ),
        workbook_stem="lookup_approx_errors",
        fail_fast=False,
    )
