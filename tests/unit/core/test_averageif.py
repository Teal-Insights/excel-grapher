"""Excel AVERAGEIF semantics for the shared `averageif_cells` reduction."""

from __future__ import annotations

from typing import cast

import pytest

from excel_grapher.core import CellValue, XlError
from excel_grapher.core.grid import Range
from excel_grapher.core.math_funcs import averageif_cells


def _col(values: list[object], *, col: int = 1, sheet: str = "S") -> CellValue:
    """A lazy single-column range starting at row 1 holding `values`."""
    letter = chr(ord("A") + col - 1)
    by_address = {f"{sheet}!{letter}{row}": value for row, value in enumerate(values, start=1)}
    return cast(CellValue, Range(sheet, 1, col, len(values), col, lambda a: by_address[a]))


def test_averages_matching_rows() -> None:
    assert averageif_cells(_col([1, 2, 2]), 2, _col([10, 20, 5], col=2)) == 12.5


def test_omitted_average_range_averages_criteria_range() -> None:
    assert averageif_cells(_col([1, 5, 10]), ">2") == 7.5


def test_omitted_average_range_resolves_each_cell_once() -> None:
    """Omitted `average_range` must not evaluate matching lazy cells twice."""
    calls: list[str] = []
    values = {"S!A1": 1, "S!A2": 5, "S!A3": 10}

    def resolve(address: str) -> CellValue:
        calls.append(address)
        return values[address]

    rng = cast(CellValue, Range("S", 1, 1, 3, 1, resolve))
    assert averageif_cells(rng, ">2") == 7.5
    assert calls == ["S!A1", "S!A2", "S!A3"]


def test_no_match_returns_div_error() -> None:
    assert averageif_cells(_col([1, 2, 3]), ">10", _col([1, 2, 3], col=2)) == XlError.DIV


def test_matched_text_bool_and_blank_cells_are_skipped() -> None:
    """Excel AVERAGEIF averages only numbers; text, booleans, and blanks are skipped."""
    crit = _col([1, 1, 1, 1, 1, 1])
    values = _col([10, "3", "abc", True, None, 20], col=2)
    assert averageif_cells(crit, 1, values) == 15.0


def test_all_matched_non_numeric_cells_return_div_error() -> None:
    """When matched `average_range` cells contain no numbers, Excel returns `#DIV/0!`."""
    crit = _col([1, 1, 1, 1])
    values = _col(["3", "abc", True, None], col=2)
    assert averageif_cells(crit, 1, values) == XlError.DIV


def test_errors_in_unmatched_rows_are_ignored() -> None:
    crit = _col([1, XlError.DIV, 2])
    values = _col([10, XlError.NA, 5], col=2)
    assert averageif_cells(crit, 1, values) == 10.0
    assert averageif_cells(crit, 2, values) == 5.0


def test_error_in_matched_average_cell_propagates() -> None:
    assert averageif_cells(_col([1, 2]), 2, _col([10, XlError.REF], col=2)) == XlError.REF


def test_error_criteria_propagates() -> None:
    assert averageif_cells(_col([1, 2]), XlError.NA, _col([10, 20], col=2)) == XlError.NA


def test_scalar_arguments_from_single_cells() -> None:
    assert averageif_cells(2, 2, 7) == 7.0
    assert averageif_cells(1, 2, 7) == XlError.DIV


def test_flat_tuples_from_exports() -> None:
    assert averageif_cells(cast(CellValue, (1, 2, 2)), 2, cast(CellValue, (10, 20, 5))) == 12.5


@pytest.mark.parametrize(
    "average_range",
    [
        _col([10, 20], col=2),
        cast(CellValue, Range("S", 1, 2, 1, 4, lambda _a: 1)),
        10,
    ],
    ids=["shorter", "transposed_same_size", "scalar_anchor"],
)
def test_average_range_shape_mismatch_fails_closed(average_range: CellValue) -> None:
    """Excel resizes a mismatched `average_range`; fail closed instead of misaligning."""
    with pytest.raises(NotImplementedError, match="AVERAGEIF average_range shape"):
        averageif_cells(_col([1, 2, 3]), 1, average_range)
