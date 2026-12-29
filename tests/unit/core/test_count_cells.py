"""COUNT / COUNTA: Excel's split between direct arguments and references.

Direct arguments count when they are numbers, booleans, or numeric text
(`COUNT(1, "2", TRUE)` is 3); inside references only real numbers count.
COUNTA counts every non-blank value, including errors and empty text.
"""

from __future__ import annotations

from typing import cast

from excel_grapher.core import XlError
from excel_grapher.core.grid import Range
from excel_grapher.core.math_funcs import count_cells, counta_cells
from excel_grapher.core.types import CellValue

_CELLS: dict[tuple[int, int], CellValue] = {
    (1, 1): 1.0,
    (2, 1): "2",
    (3, 1): True,
    (4, 1): XlError.DIV,
    (5, 1): None,
    (6, 1): "",
    (7, 1): 3.5,
}


def _column() -> CellValue:
    rng = Range("S", 1, 1, 7, 1, lambda key: _CELLS[_coords(key)])
    return cast(CellValue, rng)


def _coords(key: str) -> tuple[int, int]:
    row = int("".join(ch for ch in key.split("!")[-1] if ch.isdigit()))
    return (row, 1)


def test_count_direct_args_coerce_numeric_text_and_booleans() -> None:
    assert count_cells(1.0, "2", True, "x") == 3


def test_count_direct_error_args_are_not_counted() -> None:
    assert count_cells(XlError.DIV, 1.0) == 1


def test_count_range_counts_only_numbers() -> None:
    assert count_cells(_column()) == 2
    assert count_cells(_column(), 10.0) == 3


def test_count_omitted_argument_is_not_counted() -> None:
    assert count_cells(None, 1.0) == 1


def test_counta_range_counts_errors_and_empty_text() -> None:
    assert counta_cells(_column()) == 6


def test_counta_direct_args_count_empty_text() -> None:
    assert counta_cells(1.0, "", True) == 3
    assert counta_cells(XlError.DIV) == 1
