"""Excel SUMIF semantics for the shared `sumif_cells` reduction (#1103)."""

from __future__ import annotations

from typing import cast

import pytest

from excel_grapher.core import CellValue, XlError
from excel_grapher.core.grid import Range
from excel_grapher.core.math_funcs import sumif_cells


def _col(values: list[object], *, col: int = 1, sheet: str = "S") -> CellValue:
    """A lazy single-column range starting at row 1 holding `values`."""
    letter = chr(ord("A") + col - 1)
    by_address = {f"{sheet}!{letter}{row}": value for row, value in enumerate(values, start=1)}
    return cast(CellValue, Range(sheet, 1, col, len(values), col, lambda a: by_address[a]))


def test_issue_reproduction_sums_matching_rows() -> None:
    assert sumif_cells(_col([1, 2, 2]), 2, _col([10, 20, 5], col=2)) == 25.0


def test_omitted_sum_range_sums_criteria_range() -> None:
    assert sumif_cells(_col([1, 5, 10]), ">2") == 15.0


def test_omitted_sum_range_resolves_each_cell_once() -> None:
    """Omitted `sum_range` must not evaluate matching lazy cells twice."""
    calls: list[str] = []
    values = {"S!A1": 1, "S!A2": 5, "S!A3": 10}

    def resolve(address: str) -> CellValue:
        calls.append(address)
        return values[address]

    rng = cast(CellValue, Range("S", 1, 1, 3, 1, resolve))
    assert sumif_cells(rng, ">2") == 15.0
    assert calls == ["S!A1", "S!A2", "S!A3"]


def test_no_match_is_zero() -> None:
    assert sumif_cells(_col([1, 2, 3]), ">10", _col([1, 2, 3], col=2)) == 0.0


@pytest.mark.parametrize(
    "criteria, expected",
    [
        ("A", 40.0),
        ("a", 40.0),
        ("<>A", 20.0),
        ("A*", 40.0),
        ("*", 60.0),
        ("?", 60.0),
    ],
)
def test_text_and_wildcard_criteria(criteria: str, expected: float) -> None:
    crit = _col(["A", "B", "A"])
    assert sumif_cells(crit, criteria, _col([10, 20, 30], col=2)) == expected


def test_errors_in_unmatched_rows_are_ignored() -> None:
    crit = _col([1, XlError.DIV, 2])
    values = _col([10, XlError.NA, 5], col=2)
    assert sumif_cells(crit, 1, values) == 10.0
    assert sumif_cells(crit, 2, values) == 5.0


def test_error_criteria_matching_follows_excel() -> None:
    """Error cells match `"<>..."` and their own error text, not wildcards or `>`."""
    crit = _col([1, XlError.DIV, 2, "b"])
    values = _col([10, 20, 30, 40], col=2)
    assert sumif_cells(crit, "<>1", values) == 90.0
    assert sumif_cells(crit, "<>b", values) == 60.0
    assert sumif_cells(crit, "#*", values) == 0.0
    assert sumif_cells(crit, "*", values) == 40.0
    assert sumif_cells(crit, "#DIV/0!", values) == 20.0
    assert sumif_cells(crit, "<>#DIV/0!", values) == 80.0
    assert sumif_cells(crit, ">0", values) == 40.0


def test_error_in_matched_sum_cell_propagates() -> None:
    assert sumif_cells(_col([1, 2]), 2, _col([10, XlError.REF], col=2)) == XlError.REF


def test_error_criteria_propagates() -> None:
    assert sumif_cells(_col([1, 2]), XlError.NA, _col([10, 20], col=2)) == XlError.NA


def test_matched_text_bool_and_blank_sum_cells_are_skipped() -> None:
    """Excel SUMIF adds only numbers; numeric text is not converted."""
    crit = _col([1, 1, 1, 1, 1])
    values = _col([10, "3", True, None, 2.5], col=2)
    assert sumif_cells(crit, 1, values) == 12.5


def test_blank_criteria_cells_match_empty_criteria() -> None:
    assert sumif_cells(_col([None, "x", None]), "", _col([1, 2, 4], col=2)) == 5.0


def test_scalar_arguments_from_single_cells() -> None:
    assert sumif_cells(2, 2, 7) == 7.0
    assert sumif_cells(1, 2, 7) == 0.0


def test_flat_tuples_from_exports() -> None:
    assert sumif_cells(cast(CellValue, (1, 2, 2)), 2, cast(CellValue, (10, 20, 5))) == 25.0


@pytest.mark.parametrize(
    "sum_range",
    [
        _col([10, 20], col=2),
        cast(CellValue, Range("S", 1, 2, 1, 4, lambda _a: 1)),
    ],
    ids=["shorter", "transposed_same_size"],
)
def test_sum_range_shape_mismatch_fails_closed(sum_range: CellValue) -> None:
    """Excel resizes a mismatched `sum_range`; we raise instead of guessing."""
    with pytest.raises(NotImplementedError, match="SUMIF sum_range shape"):
        sumif_cells(_col([1, 2, 3]), 1, sum_range)


def test_not_equal_numeric_criteria_matches_text_cells() -> None:
    """Excel `"<>2"` matches every cell not equal to 2, text included."""
    from excel_grapher.core.math_funcs import countif_cells

    keys = cast(CellValue, (1, 2, 2, "b"))
    assert countif_cells(keys, "<>2") == 2
    assert sumif_cells(keys, "<>2", cast(CellValue, (10, 20, 5, 7))) == 17.0
    assert countif_cells(keys, ">1") == 2
