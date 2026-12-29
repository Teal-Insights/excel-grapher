"""ADDRESS: absolute modes, R1C1 style and sheet bounds (probed against live Excel)."""

from __future__ import annotations

import pytest

from excel_grapher.core import XlError
from excel_grapher.core.reference_funcs import address_string
from excel_grapher.core.types import CellValue


@pytest.mark.parametrize(
    ("abs_num", "a1", "expected"),
    [
        (1, True, "$C$2"),
        (2, True, "C$2"),
        (3, True, "$C2"),
        (4, True, "C2"),
        (1, False, "R2C3"),
        (2, False, "R2C[3]"),
        (3, False, "R[2]C3"),
        (4, False, "R[2]C[3]"),
    ],
)
def test_address_absolute_modes(abs_num: int, a1: bool, expected: str) -> None:
    assert address_string(2, 3, abs_num, a1) == expected


@pytest.mark.parametrize(
    ("row", "col"),
    [(0, 1), (1, 0), (1, 16385), (1048577, 1)],
)
def test_address_outside_sheet_is_value_error(row: CellValue, col: CellValue) -> None:
    assert address_string(row, col) == XlError.VALUE


def test_address_last_cell_of_sheet() -> None:
    assert address_string(1048576, 16384, 4) == "XFD1048576"
