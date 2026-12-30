from __future__ import annotations

import re

import pytest

from excel_grapher.core.address_keys import (
    a1_row_col,
    canonical_address,
    canonical_cell_coord,
    format_key,
    make_node_key_sort_key,
    make_sheet_a1_pair_sort_key,
    normalize_key,
    parse_address,
    parse_cell_coords,
    quoted_sheet_prefix_regex,
    sort_node_keys,
    sort_sheet_a1_pairs,
    split_address_on_colon,
    unescape_formula_sheet_name,
)
from excel_grapher.grapher.target_expansion import split_range_target_on_colon


def test_canonical_address_strips_dollars_and_quotes() -> None:
    assert canonical_address("'Sheet1'!$a$1") == "Sheet1!A1"
    assert canonical_address("Sheet1!A1") == "Sheet1!A1"


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("Sheet1!$A$1", "Sheet1!A1"),
        ("Sheet1!a1", "Sheet1!A1"),
        ("Sheet1!A1:$A$3", "Sheet1!A1:A3"),
        ("Sheet1!$A$1:$B$2", "Sheet1!A1:B2"),
        ("Sheet1!A1:Sheet1!$A$3", "Sheet1!A1:A3"),
        ("Sheet1!a1:b2", "Sheet1!A1:B2"),
        ("Sheet1!$A:$A", "Sheet1!A:A"),
        ("Sheet1!$A:$C", "Sheet1!A:C"),
        ("Sheet1!$5:$10", "Sheet1!5:10"),
        ("Sheet1!$1:$1", "Sheet1!1:1"),
        ("Sheet1!$A$1:Sheet2!$B$2", "Sheet1!A1:Sheet2!B2"),
        ("'Sheet1'!A1", "Sheet1!A1"),
    ],
)
def test_normalize_key_canonicalizes_cell_coords(raw: str, expected: str) -> None:
    assert normalize_key(raw) == expected


@pytest.mark.parametrize(
    ("cell", "expected"),
    [
        ("A1", "A1"),
        ("$A$1", "A1"),
        ("a1", "A1"),
        ("$b$10", "B10"),
        ("A", "A"),
        ("$A", "A"),
        ("a", "A"),
        ("1", "1"),
        ("$1", "1"),
        ("01", "1"),
    ],
)
def test_canonical_cell_coord(cell: str, expected: str) -> None:
    assert canonical_cell_coord(cell) == expected


@pytest.mark.parametrize(
    "address",
    [
        "Sheet1!A1:A3",
        "Sheet1!A1:Sheet1!A3",
        "'My Sheet'!A1:B2",
        "'A:B'!A1",
        "'O''Neil'!A1:B2",
        "Sheet1!A1",
    ],
)
def test_split_range_target_on_colon_delegates_to_split_address_on_colon(
    address: str,
) -> None:
    assert split_range_target_on_colon(address) == split_address_on_colon(address)


def test_split_address_on_colon_ignores_colon_inside_quoted_sheet() -> None:
    assert split_address_on_colon("'A:B'!C1") is None
    assert split_address_on_colon("'A:B'!C1:D2") == ("'A:B'!C1", "D2")
    assert split_address_on_colon("'O''Neil'!A1:B2") == ("'O''Neil'!A1", "B2")


def test_sort_node_keys_respects_workbook_sheet_order_then_row_then_column() -> None:
    sheet_order = ["Inputs", "Calc", "Summary"]
    keys = [
        "Calc!B2",
        "Inputs!C1",
        "Inputs!A1",
        "Calc!A2",
        "Summary!A1",
        "Calc!A1",
    ]

    assert sort_node_keys(keys, sheet_order=sheet_order) == [
        "Inputs!A1",
        "Inputs!C1",
        "Calc!A1",
        "Calc!A2",
        "Calc!B2",
        "Summary!A1",
    ]


def test_sort_node_keys_handles_quoted_sheet_names_in_workbook_order() -> None:
    sheet_order = ["Main", "Data Set", "O'Neil"]
    keys = [
        "'Data Set'!A1",
        "'O''Neil'!A1",
        "Main!A1",
    ]

    assert sort_node_keys(keys, sheet_order=sheet_order) == [
        "Main!A1",
        "'Data Set'!A1",
        "'O''Neil'!A1",
    ]


def test_make_node_key_sort_key_places_unknown_sheets_after_known() -> None:
    key_fn = make_node_key_sort_key(sheet_order=["Known"])
    keys = ["Known!A1", "Other!A1", "Another!A1"]

    assert sorted(keys, key=key_fn) == ["Known!A1", "Another!A1", "Other!A1"]


def test_quoted_sheet_prefix_regex_matches_doubled_apostrophe_escape() -> None:
    pattern = quoted_sheet_prefix_regex()
    match = re.match(pattern + r"A1", "'O''Neil'!A1")
    assert match is not None
    assert unescape_formula_sheet_name(match.group("sheet")) == "O'Neil"


def test_normalize_key_canonicalizes_one_row_ranges() -> None:
    assert normalize_key("Sheet1!Y63:D63") == "Sheet1!D63:Y63"
    assert normalize_key("Sheet1!D63:Sheet1!Y63") == "Sheet1!D63:Y63"
    assert normalize_key("Sheet1!$D$63:$Y$63") == "Sheet1!D63:Y63"
    assert normalize_key("'Sheet1'!D63:Y63") == "Sheet1!D63:Y63"


@pytest.mark.parametrize(
    ("address", "expected"),
    [
        ("Sheet1!A1", ("Sheet1", 1, 1)),
        ("Sheet1!B2", ("Sheet1", 2, 2)),
        ("Sheet1!$C$10", ("Sheet1", 10, 3)),
        ("'My Sheet'!AA3", ("My Sheet", 3, 27)),
        ("'O''Neil'!Z1", ("O'Neil", 1, 26)),
    ],
)
def test_parse_cell_coords_returns_sheet_row_col(
    address: str, expected: tuple[str, int, int]
) -> None:
    assert parse_cell_coords(address) == expected


@pytest.mark.parametrize("address", ["A1", "Sheet1!A1:B2", "Sheet1!A:A"])
def test_parse_cell_coords_rejects_non_cells(address: str) -> None:
    with pytest.raises(ValueError):
        parse_cell_coords(address)


def test_sort_node_keys_orders_row_keys_by_min_col() -> None:
    sheet_order = ["Sheet1"]
    keys = [
        "Sheet1!B64",
        "Sheet1!D63:Y63",
        "Sheet1!A63",
    ]
    assert sort_node_keys(keys, sheet_order=sheet_order) == [
        "Sheet1!A63",
        "Sheet1!D63:Y63",
        "Sheet1!B64",
    ]


@pytest.mark.parametrize(
    ("a1", "expected"),
    [
        ("A1", (1, 1)),
        ("B2", (2, 2)),
        ("$C$10", (10, 3)),
        ("AA3", (3, 27)),
        ("Z1", (1, 26)),
        ("a1", (1, 1)),
    ],
)
def test_a1_row_col_parses_cell_coordinates(a1: str, expected: tuple[int, int]) -> None:
    assert a1_row_col(a1) == expected


@pytest.mark.parametrize("a1", ["A", "1", "A1:B2", "A1B", ""])
def test_a1_row_col_rejects_non_cells(a1: str) -> None:
    assert a1_row_col(a1) is None


def test_sort_sheet_a1_pairs_respects_workbook_sheet_order_then_row_then_column() -> None:
    sheet_order = ["Inputs", "Calc", "Summary"]
    pairs = [
        ("Calc", "B2"),
        ("Inputs", "C1"),
        ("Inputs", "A1"),
        ("Calc", "A2"),
        ("Summary", "A1"),
        ("Calc", "A1"),
    ]

    assert sort_sheet_a1_pairs(pairs, sheet_order=sheet_order) == [
        ("Inputs", "A1"),
        ("Inputs", "C1"),
        ("Calc", "A1"),
        ("Calc", "A2"),
        ("Calc", "B2"),
        ("Summary", "A1"),
    ]


def test_sort_sheet_a1_pairs_places_unknown_sheets_after_known() -> None:
    key_fn = make_sheet_a1_pair_sort_key(["Known"])
    pairs = [("Known", "A1"), ("Other", "A1"), ("Another", "A1")]

    assert sorted(pairs, key=key_fn) == [
        ("Known", "A1"),
        ("Another", "A1"),
        ("Other", "A1"),
    ]


def test_sort_sheet_a1_pairs_orders_range_fragments_by_min_row_col() -> None:
    sheet_order = ["Sheet1"]
    pairs = [
        ("Sheet1", "B64"),
        ("Sheet1", "D63:Y63"),
        ("Sheet1", "A63"),
    ]
    assert sort_sheet_a1_pairs(pairs, sheet_order=sheet_order) == [
        ("Sheet1", "A63"),
        ("Sheet1", "D63:Y63"),
        ("Sheet1", "B64"),
    ]


def test_sort_sheet_a1_pairs_matches_node_key_round_trip_for_cells() -> None:
    sheet_order = ["Main", "Data Set", "O'Neil"]
    pairs = [
        ("Data Set", "A1"),
        ("O'Neil", "A1"),
        ("Main", "A1"),
        ("Main", "C2"),
        ("Main", "B1"),
    ]
    via_pairs = sort_sheet_a1_pairs(pairs, sheet_order=sheet_order)
    via_keys = [
        parse_address(key)
        for key in sort_node_keys(
            [format_key(sh, a1) for sh, a1 in pairs],
            sheet_order=sheet_order,
        )
    ]
    assert via_pairs == via_keys


def test_sort_sheet_a1_pairs_does_not_reuse_stale_identity_cache() -> None:
    pairs = [("B", "A1"), ("A", "A1")]
    assert sort_sheet_a1_pairs(pairs, sheet_order=["A", "B"]) == [("A", "A1"), ("B", "A1")]
    assert sort_sheet_a1_pairs(pairs, sheet_order=["B", "A"]) == [("B", "A1"), ("A", "A1")]


@pytest.mark.parametrize(
    "key",
    [
        "'New_Debt (Original Currency)'!F24",
        "'New_Debt (Domestic Currency)'!F24",
        "'Macro and Market Data'!D158",
        "'My-Sheet'!A1",
        "'It''s Data'!A1",
        "'O''Neil'!Z99",
        "''''!A1",
        "'a'''!A1",
        "'a b'''!A1",
        "'A:B C'!XFD1048576",
        "'A,B C'!AA10",
        "'A!B C'!B2",
    ],
)
def test_normalize_key_quoted_canonical_hits_fast_path(
    key: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Already-canonical quoted single cells must return via fast path without full parse."""
    from excel_grapher.core import address_keys as address_keys_mod

    def _fail(*_args: object, **_kwargs: object) -> object:
        raise AssertionError(f"Expected fast path for {key!r}, but slow path was called")

    monkeypatch.setattr(address_keys_mod, "parse_node_key", _fail)
    monkeypatch.setattr(address_keys_mod, "split_address_on_colon", _fail)
    monkeypatch.setattr(address_keys_mod, "_split_top_level_comma", _fail)
    monkeypatch.setattr(address_keys_mod, "parse_address", _fail)

    assert normalize_key(key) == key


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        # Over-quoted sheets that do not need quoting must still drop quotes
        ("'Sheet1'!A1", "Sheet1!A1"),
        ("'Sheet_1'!B2", "Sheet_1!B2"),
        ("'Sheet(1)'!C3", "Sheet(1)!C3"),
        ("'A:B'!C1", "A:B!C1"),
        # Escaped quotes preserved
        ("'It''s Data'!A1", "'It''s Data'!A1"),
        ("'O''Neil'!$b$02", "'O''Neil'!B2"),
        # Dollar markers, lowercase columns, leading-zero rows, surrounding whitespace
        ("'My Sheet'!$F$24", "'My Sheet'!F24"),
        ("'My Sheet'!$F24", "'My Sheet'!F24"),
        ("'My Sheet'!F$24", "'My Sheet'!F24"),
        ("'My Sheet'!f24", "'My Sheet'!F24"),
        ("'My Sheet'!F024", "'My Sheet'!F24"),
        (" 'My Sheet'!F24 ", "'My Sheet'!F24"),
        ("'My Sheet'!F24\n", "'My Sheet'!F24"),
        # Ranges and 1x1 range collapse
        ("'My Sheet'!A1:B2", "'My Sheet'!A1:B2"),
        ("'My Sheet'!B2:A1", "'My Sheet'!A1:B2"),
        ("'My Sheet'!A1:A1", "'My Sheet'!A1"),
        ("'My Sheet'!A1:'My Sheet'!B2", "'My Sheet'!A1:B2"),
        ("'It''s Data'!$B$2:$A$1", "'It''s Data'!A1:B2"),
        ("'My Sheet'!$A:$C", "'My Sheet'!A:C"),
        ("'My Sheet'!$1:$5", "'My Sheet'!1:5"),
        # Unions
        ("'My Sheet'!B2,A1", "'My Sheet'!A1,B2"),
        ("'My Sheet'!A1,'Other Sheet'!B2", "'My Sheet'!A1,'Other Sheet'!B2"),
        ("'O''Neil'!C3,'O''Neil'!A1", "'O''Neil'!A1,C3"),
        # Degenerate row-0 / empty quoted sheet fall through to slow path
        ("'My Sheet'!A0", "'My Sheet'!A0"),
        ("''!A1", "!A1"),
    ],
)
def test_normalize_key_quoted_preserves_exact_canonicalization(raw: str, expected: str) -> None:
    assert normalize_key(raw) == expected


@pytest.mark.parametrize("raw", ["'It's Data'!A1", "'a''''!A1"])
def test_normalize_key_rejects_malformed_quotes_in_quoted_sheet(raw: str) -> None:
    with pytest.raises(ValueError, match="Invalid address format"):
        normalize_key(raw)


@pytest.mark.slow
def test_normalize_key_quoted_performance_matches_unquoted() -> None:
    """Quoted canonical single-cell keys must be in the same performance tier as unquoted keys."""
    import time

    unquoted = "Debt!F24"
    quoted = "'New_Debt (Original Currency)'!F24"
    iterations = 20_000

    # Warm up
    for _ in range(200):
        normalize_key(unquoted)
        normalize_key(quoted)

    t0 = time.perf_counter()
    for _ in range(iterations):
        normalize_key(unquoted)
    unquoted_s = time.perf_counter() - t0

    t1 = time.perf_counter()
    for _ in range(iterations):
        normalize_key(quoted)
    quoted_s = time.perf_counter() - t1

    # Before the quoted fast path, quoted is ~50x slower than unquoted.
    # Allow a generous 5x ceiling to avoid CI noise while catching regressions.
    assert quoted_s <= max(unquoted_s * 5.0, unquoted_s + 0.02), (
        f"Expected quoted normalize_key ({quoted_s:.4f}s) to be comparable to "
        f"unquoted ({unquoted_s:.4f}s); ratio={quoted_s / max(unquoted_s, 1e-9):.1f}x"
    )
