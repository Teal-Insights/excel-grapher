"""Excel SUMIFS semantics for the shared `sumifs_cells` reduction (#1110)."""

from __future__ import annotations

from typing import cast

import pytest

from excel_grapher.core import CellValue, XlError
from excel_grapher.core.grid import Range
from excel_grapher.core.math_funcs import sumif_cells, sumifs_cells


def _col(values: list[object], *, col: int = 1, sheet: str = "S") -> CellValue:
    """A lazy single-column range starting at row 1 holding `values`."""
    letter = chr(ord("A") + col - 1)
    by_address = {f"{sheet}!{letter}{row}": value for row, value in enumerate(values, start=1)}
    return cast(CellValue, Range(sheet, 1, col, len(values), col, lambda a: by_address[a]))


def test_two_pairs_sum_rows_matching_every_criterion() -> None:
    sums = _col([10, 20, 5, 7], col=3)
    keys = _col(["a", "a", "b", "a"])
    nums = _col([1, 2, 2, 3], col=2)
    assert sumifs_cells(sums, keys, "a", nums, ">1") == 27.0
    assert sumifs_cells(sums, keys, "a", nums, 2) == 20.0
    assert sumifs_cells(sums, keys, "b", nums, 1) == 0.0


@pytest.mark.parametrize(
    "criteria",
    [2, ">1", "<>2", "A", "a*", "*", "?", "#DIV/0!", "<>#DIV/0!", "", "<>"],
)
def test_single_pair_equals_sumif(criteria: object) -> None:
    crit = cast(CellValue, (1, 2, 2, "b", "A", XlError.DIV, None))
    values = cast(CellValue, (10, 20, 5, 7, 3, 11, 13))
    expected = sumif_cells(crit, cast(CellValue, criteria), values)
    assert sumifs_cells(values, crit, cast(CellValue, criteria)) == expected


def test_no_match_is_zero() -> None:
    assert sumifs_cells(_col([1, 2, 3], col=2), _col([1, 2, 3]), ">10") == 0.0


def test_errors_in_unmatched_rows_are_ignored_in_every_range() -> None:
    sums = _col([10, XlError.NA, 5, XlError.REF], col=3)
    keys = _col([1, XlError.DIV, 2, 2])
    nums = _col([1, 1, 1, XlError.VALUE], col=2)
    assert sumifs_cells(sums, keys, 2, nums, 1) == 5.0
    assert sumifs_cells(sums, keys, 1, nums, 1) == 10.0


def test_error_in_matched_sum_cell_propagates() -> None:
    sums = _col([10, XlError.REF], col=3)
    assert sumifs_cells(sums, _col([1, 2]), 2, _col([1, 1], col=2), 1) == XlError.REF


def test_error_criteria_matches_same_error_cells() -> None:
    sums = _col([10, 20, 5, 7], col=3)
    keys = _col([1, XlError.NA, 2, XlError.DIV])
    assert sumifs_cells(sums, keys, XlError.NA) == 20.0
    assert sumifs_cells(sums, keys, XlError.DIV) == 7.0
    assert sumifs_cells(sums, keys, XlError.REF) == 0.0
    assert sumifs_cells(sums, _col(["a", "a", "b", "a"], col=2), "a", keys, XlError.NA) == 20.0


def test_shape_mismatch_with_error_criteria_is_value_error() -> None:
    assert (
        sumifs_cells(_col([10, 20], col=3), _col([1, XlError.NA, 2]), XlError.NA) == XlError.VALUE
    )


def test_matched_text_bool_and_blank_sum_cells_are_skipped() -> None:
    sums = _col([10, "3", True, None, 2.5], col=2)
    assert sumifs_cells(sums, _col([1, 1, 1, 1, 1]), 1) == 12.5


def test_blank_criteria_cells_match_empty_criteria() -> None:
    assert sumifs_cells(_col([1, 2, 4], col=2), _col([None, "x", None]), "") == 5.0


def test_scalar_arguments_from_single_cells() -> None:
    assert sumifs_cells(7, 2, 2, "a", "a") == 7.0
    assert sumifs_cells(7, 2, 2, "a", "b") == 0.0


def test_flat_tuples_from_exports() -> None:
    sums = cast(CellValue, (10, 20, 5))
    assert sumifs_cells(sums, cast(CellValue, (1, 2, 2)), 2) == 25.0


def test_same_range_in_two_pairs() -> None:
    nums = _col([1, 2, 3, 4, 5])
    assert sumifs_cells(nums, nums, ">1", nums, "<5") == 9.0


@pytest.mark.parametrize("bad_pair", [0, 1])
@pytest.mark.parametrize(
    "bad_range",
    [
        _col([1, 1], col=5),
        _col([1, 1, 1, 1], col=5),
        cast(CellValue, Range("S", 1, 5, 1, 7, lambda _a: 1)),
    ],
    ids=["shorter", "longer", "transposed_same_size"],
)
def test_shape_mismatch_is_value_error(bad_pair: int, bad_range: CellValue) -> None:
    """Excel SUMIFS returns #VALUE! for mismatched ranges; it never resizes."""
    ranges = [_col([1, 1, 1]), _col([1, 1, 1], col=2)]
    ranges[bad_pair] = bad_range
    sums = _col([10, 20, 30], col=3)
    assert sumifs_cells(sums, ranges[0], 1, ranges[1], 1) == XlError.VALUE


def test_mismatched_sum_range_is_value_error() -> None:
    assert sumifs_cells(_col([10, 20], col=3), _col([1, 1, 1]), 1) == XlError.VALUE


def test_reads_only_cells_it_needs() -> None:
    """Sum cells of unmatched rows and later criteria of rejected rows stay unread."""
    calls: list[str] = []
    values = {
        **{f"S!A{r}": v for r, v in enumerate([1, 2, 1], start=1)},
        **{f"S!B{r}": v for r, v in enumerate([5, 5, 6], start=1)},
        **{f"S!C{r}": v for r, v in enumerate([10, 20, 30], start=1)},
    }

    def resolve(address: str) -> CellValue:
        calls.append(address)
        return values[address]

    sums = cast(CellValue, Range("S", 1, 3, 3, 3, resolve))
    keys = cast(CellValue, Range("S", 1, 1, 3, 1, resolve))
    nums = cast(CellValue, Range("S", 1, 2, 3, 2, resolve))
    assert sumifs_cells(sums, keys, 1, nums, 5) == 10.0
    assert sorted(calls) == ["S!A1", "S!A2", "S!A3", "S!B1", "S!B3", "S!C1"]


@pytest.mark.parametrize("pairs", [(), (_col([1]),), (_col([1]), 1, _col([1]))])
def test_bad_arity_is_value_error(pairs: tuple[CellValue, ...]) -> None:
    assert sumifs_cells(_col([1], col=2), *pairs) == XlError.VALUE
