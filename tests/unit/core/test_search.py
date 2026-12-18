"""Excel SEARCH semantics for the shared `search_text` function (#1111)."""

from __future__ import annotations

import pytest

from excel_grapher.core import CellValue, XlError
from excel_grapher.core.math_funcs import countif_cells
from excel_grapher.core.text_funcs import search_text


@pytest.mark.parametrize(
    "find, within, expected",
    [
        ("n", "printer", 4),
        ("base", "database", 5),
        ("BASE", "database", 5),
        ("é", "CAFÉ", 4),
        ("p*r", "Doppler", 3),
        ("?r", "printer", 1),
        ("e?", "printer", 6),
        ("*", "abc", 1),
        ("~*", "a*b", 2),
        ("~?", "what?", 5),
        ("a~~b", "xa~b", 2),
        ("", "abc", 1),
    ],
)
def test_finds_first_match_case_insensitively_with_wildcards(
    find: str, within: str, expected: int
) -> None:
    assert search_text(find, within) == expected


@pytest.mark.parametrize(
    "find, within, start, expected",
    [
        ("a", "banana", 3, 4),
        ("a", "banana", 6, 6),
        ("a", "banana", 2.9, 2),
        ("", "abc", 3, 3),
        ("n", "banana", "4", 5),
    ],
)
def test_start_num(find: str, within: str, start: CellValue, expected: int) -> None:
    assert search_text(find, within, start) == expected


@pytest.mark.parametrize(
    "find, within, start",
    [
        ("z", "abc", 1),
        ("a", "banana", 7),
        ("a", "banana", 0),
        ("a", "banana", -1),
        ("", "abc", 4),
        ("", "", 1),
        ("a", "banana", "x"),
        ("c", "abc", 4),
        ("a?", "xa", 1),
    ],
)
def test_value_error(find: str, within: str, start: CellValue) -> None:
    assert search_text(find, within, start) == XlError.VALUE


def test_non_text_arguments_coerce_to_text() -> None:
    assert search_text(1, 2010) == 3
    assert search_text(2.5, "x2.5") == 2
    assert search_text(True, "isTRUE") == 3
    assert search_text("a", None) == XlError.VALUE
    assert search_text(None, "abc") == 1


def test_errors_propagate_in_argument_order() -> None:
    assert search_text(XlError.NA, XlError.REF, XlError.DIV) == XlError.NA
    assert search_text("a", XlError.REF, XlError.DIV) == XlError.REF
    assert search_text("a", "abc", XlError.DIV) == XlError.DIV


def test_multi_cell_argument_is_value_error() -> None:
    assert search_text(("a", "b"), "abc") == XlError.VALUE


def test_shared_wildcards_keep_countif_semantics() -> None:
    """Moving the wildcard translator to `coercions` must not change criteria matching."""
    values = ("apple", "a*b", "APRICOT", "banana")
    assert countif_cells(values, "a*") == 3
    assert countif_cells(values, "a~*b") == 1
    assert countif_cells(values, "?????") == 1
