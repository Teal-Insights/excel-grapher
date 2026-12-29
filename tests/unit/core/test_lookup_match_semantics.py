"""Exact, approximate, and nearest matching in lookups follow Excel's type-aware rules.

Expectations reflect Excel's type isolation (exact-match rules were probed
against live Excel; approximate rules follow KB 213476 and live-Excel parity
cases): exact and approximate `MATCH`/`VLOOKUP`/`HLOOKUP`/`LOOKUP` never cross
types (`1` never matches `"1"` or `TRUE`), blank and error cells in lookup
ranges are skipped while a blank lookup value acts as `0`, exact text lookups
honour `*` / `?` / `~` wildcards, and `XLOOKUP`'s next-smaller / next-larger
modes order values as number < text < logical.
"""

from __future__ import annotations

from excel_grapher.core import XlError
from excel_grapher.core.lookup_funcs import (
    hlookup_cells,
    lookup_cells,
    match_cells,
    vlookup_cells,
    xlookup_cells,
)
from excel_grapher.core.math_funcs import rank_number

_MIXED = [[0.0], [None], [True], ["1"], [1.0], ["abc"], [2.0]]


def test_exact_match_does_not_cross_types() -> None:
    assert match_cells(1.0, _MIXED, 0) == 5
    assert match_cells("1", _MIXED, 0) == 4
    assert match_cells(True, _MIXED, 0) == 3
    assert match_cells(False, _MIXED, 0) == XlError.NA


def test_blank_cells_never_match_but_blank_lookup_is_zero() -> None:
    assert match_cells(0.0, _MIXED[1:], 0) == XlError.NA
    assert match_cells(None, _MIXED, 0) == 1
    assert match_cells("", _MIXED, 0) == XlError.NA


def test_exact_match_text_wildcards_and_case() -> None:
    assert match_cells("a*", _MIXED, 0) == 6
    assert match_cells("ABC", _MIXED, 0) == 6
    assert match_cells("b?n*", [["Pear"], ["Banana"]], 0) == 2
    assert match_cells("~*", [["a"], ["*"]], 0) == 2
    assert match_cells("~*", [["a"], ["b"]], 0) == XlError.NA


def test_match_type_uses_only_its_sign() -> None:
    assert match_cells(1.0, _MIXED, 2) == match_cells(1.0, _MIXED, 1)


def test_match_on_two_dimensional_array_is_na() -> None:
    assert match_cells(30.0, [[10.0, "a"], [30.0, "b"]], 0) == XlError.NA


def test_match_propagates_lookup_value_error() -> None:
    assert match_cells(XlError.DIV, [[1.0], [2.0]], 0) == XlError.DIV
    assert match_cells(XlError.VALUE, [[1.0], [2.0]], 1) == XlError.VALUE
    assert match_cells(XlError.REF, [[2.0], [1.0]], -1) == XlError.REF
    assert match_cells(XlError.NA, [[1.0], [2.0]], 0) == XlError.NA
    # Left-to-right argument error precedence (Excel / export parity).
    assert match_cells(XlError.DIV, [[1.0], [2.0]], "bad") == XlError.DIV
    assert match_cells(XlError.DIV, [[1.0], [2.0]], XlError.REF) == XlError.DIV
    assert match_cells(1.0, XlError.DIV, "bad") == XlError.DIV
    # Error cells inside lookup_array are still skipped.
    assert match_cells(2.0, [[XlError.DIV], [2.0]], 0) == 2
    assert match_cells(3.0, [[XlError.DIV], [2.0]], 0) == XlError.NA


def test_approximate_match_isolates_types() -> None:
    """Approximate MATCH only compares cells of the same Excel type (issue #1158)."""
    # Numeric lookup ignores text (both non-numeric and numeric strings), bools, and blanks.
    assert match_cells(1.0, [[1.0], ["x"], [2.0]], 1) == 1
    assert match_cells(1.5, [[1.0], ["x"], [2.0]], 1) == 1
    assert match_cells(2.0, [[1.0], ["x"], [2.0]], 1) == 3
    assert match_cells(1.0, [[1.0], ["1"], [2.0]], 1) == 1
    assert match_cells(1.0, [["1"], ["2"]], 1) == XlError.NA
    assert match_cells(1.5, [[1.0], [None], [True], [False], [2.0]], 1) == 1
    assert match_cells(0.0, [[None], [1.0]], 1) == XlError.NA
    assert match_cells(None, [[0.0], [None], [""], [False], [1.0]], 1) == 1
    assert match_cells(1.0, _MIXED, 1) == 5

    # Text lookup ignores numbers, bools, and blanks; numeric strings compare lexicographically.
    assert match_cells("b", [[1.0], ["a"], [2.0], ["c"]], 1) == 2
    assert match_cells("B", [[1.0], ["a"], [2.0], ["b"], ["c"]], 1) == 4
    assert match_cells("10", [["1"], ["10"], ["2"]], 1) == 2
    assert match_cells("a", [[1.0], [2.0]], 1) == XlError.NA

    # Logical lookup ignores numbers, text, and blanks; False < True.
    assert match_cells(True, [[1.0], ["x"], [False], [2.0]], 1) == 3
    assert match_cells(False, [[0.0], [1.0]], 1) == XlError.NA
    assert match_cells(False, [[True]], 1) == XlError.NA

    # Descending approximate MATCH (-1) also skips mismatched types.
    assert match_cells(2.0, [[2.0], ["x"], [1.0]], -1) == 1
    assert match_cells(1.5, [[2.0], ["x"], [1.0]], -1) == 1
    assert match_cells(1.0, [[2.0], ["x"], [1.0]], -1) == 3
    assert match_cells("m", [[99.0], ["z"], [1.0], ["a"]], -1) == 2
    assert match_cells(False, [[True], ["x"], [False]], -1) == 3


def test_match_approximate_skips_error_cells() -> None:
    # Ascending (match_type = 1 and omitted default)
    ascending = [[1.0], [XlError.DIV], [2.0]]
    assert match_cells(1.0, ascending, 1) == 1
    assert match_cells(1.0, ascending) == 1
    assert match_cells(1.5, ascending, 1) == 1
    assert match_cells(2.0, ascending, 1) == 3
    assert match_cells(0.5, ascending, 1) == XlError.NA
    assert match_cells("z", ascending, 1) == XlError.NA
    # Leading, trailing, and all-error vectors
    assert match_cells(1.0, [[XlError.DIV], [1.0], [2.0]], 1) == 2
    assert match_cells(0.5, [[XlError.DIV], [1.0], [2.0]], 1) == XlError.NA
    assert match_cells(2.0, [[1.0], [2.0], [XlError.DIV]], 1) == 2
    assert match_cells(5.0, [[1.0], [2.0], [XlError.DIV]], 1) == 2
    assert match_cells(2.0, [[XlError.DIV], [1.0], [XlError.DIV], [1.0], [XlError.DIV]], 1) == 4
    assert match_cells(1.0, [[XlError.DIV], [XlError.NA]], 1) == XlError.NA
    # Descending (match_type = -1)
    descending = [[2.0], [XlError.DIV], [1.0]]
    assert match_cells(2.0, descending, -1) == 1
    assert match_cells(1.5, descending, -1) == 1
    assert match_cells(1.0, descending, -1) == 3
    assert match_cells(3.0, descending, -1) == XlError.NA
    assert match_cells(2.0, [[XlError.DIV], [2.0], [1.0]], -1) == 2
    assert match_cells(1.0, [[2.0], [1.0], [XlError.DIV]], -1) == 2
    assert match_cells(0.5, [[2.0], [1.0], [XlError.DIV]], -1) == 2
    assert match_cells(1.0, [[XlError.DIV], [XlError.NA]], -1) == XlError.NA


def test_vlookup_and_hlookup_exact_use_wildcards_and_types() -> None:
    table = [["Pear", 100.0], ["Banana", 300.0]]
    assert vlookup_cells("b*", table, 2, False) == 300.0
    assert vlookup_cells("?ear", table, 2, False) == 100.0
    numbers = [[10.0, 20.0], ["alpha", "beta"]]
    assert hlookup_cells("20", numbers, 2, False) == XlError.NA
    assert hlookup_cells(20.0, numbers, 2, False) == "beta"


def test_approximate_vlookup_hlookup_and_lookup_isolate_types() -> None:
    """Approximate VLOOKUP, HLOOKUP, and LOOKUP ignore cells of other types (issue #1158)."""
    vtable = [[1.0, "a"], ["x", "text"], [2.0, "b"]]
    assert vlookup_cells(1.0, vtable, 2, True) == "a"
    assert vlookup_cells(1.5, vtable, 2, True) == "a"
    assert vlookup_cells(2.0, vtable, 2, True) == "b"
    assert vlookup_cells("z", vtable, 2, True) == "text"
    assert vlookup_cells("a", vtable, 2, True) == XlError.NA
    assert vlookup_cells(1.0, [["1", "str1"], ["2", "str2"]], 2, True) == XlError.NA

    htable = [[1.0, "x", None, True, 2.0], ["a", "text", "blank", "bool", "b"]]
    assert hlookup_cells(1.0, htable, 2, True) == "a"
    assert hlookup_cells(1.5, htable, 2, True) == "a"
    assert hlookup_cells(2.0, htable, 2, True) == "b"
    assert hlookup_cells("z", htable, 2, True) == "text"
    assert hlookup_cells(True, htable, 2, True) == "bool"
    assert hlookup_cells("1", [[1.0, 2.0], ["a", "b"]], 2, True) == XlError.NA

    assert lookup_cells(1.0, [[1.0], ["x"], [2.0]], [["a"], ["text"], ["b"]]) == "a"
    assert lookup_cells(1.5, [[1.0], ["x"], [2.0]], [["a"], ["text"], ["b"]]) == "a"
    assert lookup_cells(2.0, [[1.0], ["x"], [2.0]], [["a"], ["text"], ["b"]]) == "b"
    assert lookup_cells("z", [[1.0], ["a"], [2.0], ["c"]], [[10], [20], [30], [40]]) == 40
    assert lookup_cells(1.0, [["1"], ["2"]], [["a"], ["b"]]) == XlError.NA
    assert lookup_cells(XlError.DIV, [[1.0], [2.0]], [["a"], ["b"]]) == XlError.DIV


def test_vlookup_and_hlookup_approximate_skip_error_cells() -> None:
    vtable = [[1.0, "a"], [XlError.DIV, "err"], [2.0, "b"]]
    assert vlookup_cells(1.0, vtable, 2, True) == "a"
    assert vlookup_cells(1.0, vtable, 2) == "a"
    assert vlookup_cells(1.5, vtable, 2, True) == "a"
    assert vlookup_cells(2.0, vtable, 2, True) == "b"
    assert vlookup_cells(0.5, vtable, 2, True) == XlError.NA
    assert vlookup_cells("z", vtable, 2, True) == XlError.NA
    assert vlookup_cells(1.0, [[XlError.DIV, "err"], [1.0, "a"], [2.0, "b"]], 2, True) == "a"
    assert vlookup_cells(5.0, [[1.0, "a"], [2.0, "b"], [XlError.DIV, "err"]], 2, True) == "b"
    assert vlookup_cells(1.0, [[XlError.DIV, "a"], [XlError.NA, "b"]], 2, True) == XlError.NA
    # An error in the matched return column still propagates.
    assert vlookup_cells(1.0, [[1.0, XlError.REF], [2.0, "b"]], 2, True) == XlError.REF

    htable = [[1.0, XlError.DIV, 2.0], ["a", "err", "b"]]
    assert hlookup_cells(1.0, htable, 2, True) == "a"
    assert hlookup_cells(1.0, htable, 2) == "a"
    assert hlookup_cells(1.5, htable, 2, True) == "a"
    assert hlookup_cells(2.0, htable, 2, True) == "b"
    assert hlookup_cells(0.5, htable, 2, True) == XlError.NA
    assert hlookup_cells("z", htable, 2, True) == XlError.NA
    assert hlookup_cells(1.0, [[XlError.DIV, 1.0, 2.0], ["err", "a", "b"]], 2, True) == "a"
    assert hlookup_cells(5.0, [[1.0, 2.0, XlError.DIV], ["a", "b", "err"]], 2, True) == "b"
    assert hlookup_cells(1.0, [[XlError.DIV, XlError.NA], ["a", "b"]], 2, True) == XlError.NA
    # An error in the matched return row still propagates.
    assert hlookup_cells(1.0, [[1.0, 2.0], [XlError.REF, "b"]], 2, True) == XlError.REF

    assert lookup_cells(1.5, [[1.0], [XlError.DIV], [2.0]], [["a"], ["err"], ["b"]]) == "a"
    assert lookup_cells("z", [[1.0], [XlError.DIV], [2.0]], [["a"], ["err"], ["b"]]) == XlError.NA


def test_xlookup_next_smaller_and_larger_order_across_types() -> None:
    keys = [["1"], [1.0], ["abc"], [2.0]]
    assert xlookup_cells(1.5, keys, keys, None, -1) == 1.0
    assert xlookup_cells(1.5, keys, keys, None, 1) == 2.0
    assert xlookup_cells(5.0, [[1.0], ["abc"], [2.0]], [[1.0], ["abc"], [2.0]], "nf", 1) == "abc"
    assert xlookup_cells(0.5, [[1.0], [2.0]], [["a"], ["b"]], None, -1) == XlError.NA


def test_xlookup_wildcard_mode_and_search_modes() -> None:
    keys = [["Pear"], ["Apple"], ["Banana"], ["apple"]]
    vals = [[100.0], [200.0], [300.0], [400.0]]
    assert xlookup_cells("b*", keys, vals, None, 2) == 300.0
    assert xlookup_cells("b*", keys, vals) == XlError.NA
    assert xlookup_cells("apple", keys, vals, None, 0, -1) == 400.0
    sorted_keys = [[10.0], [20.0], [30.0]]
    assert xlookup_cells(20.0, sorted_keys, vals[:3], None, 0, 2) == 200.0
    assert xlookup_cells(20.0, sorted_keys, vals[:3], None, 0, 3) == XlError.VALUE


def test_rank_of_number_missing_from_ref_is_na() -> None:
    assert rank_number(4.0, [[3.0], [7.0]]) == XlError.NA
    assert rank_number(3.0, [[3.0], [7.0]]) == 2
