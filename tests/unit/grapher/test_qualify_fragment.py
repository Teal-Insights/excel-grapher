"""Tests for `_qualify_fragment` named-range substitution (issue #527)."""

from __future__ import annotations

import re
from collections.abc import Mapping

import pytest

from excel_grapher.grapher import dynamic_refs as dynamic_refs_mod
from excel_grapher.grapher.dynamic_refs import _qualify_fragment


def _qualify(
    expr: str,
    named_ranges: Mapping[str, tuple[str, str]] | None = None,
    named_range_ranges: Mapping[str, tuple[str, str, str]] | None = None,
) -> str:
    return _qualify_fragment(expr, named_ranges or {}, named_range_ranges)


class TestQualifyFragmentBehavior:
    """Substitution must stay equivalent to the original per-name `re.sub` loop."""

    def test_empty_and_whitespace_unchanged(self) -> None:
        named = {"Lang": ("Sheet1", "C1")}
        assert _qualify("", named) == ""
        assert _qualify("   ", named) == "   "

    def test_single_cell_name_becomes_sheet_qualified_ref(self) -> None:
        named = {"Lang": ("Sheet1", "C1")}
        assert _qualify("OFFSET(B1,0,Lang)", named) == "OFFSET(B1,0,Sheet1!C1)"

    def test_range_name_dual_qualifies_both_endpoints(self) -> None:
        ranges = {"Country_list": ("lookup", "C4", "C6")}
        assert _qualify("INDEX(Country_list,1,1)", named_range_ranges=ranges) == (
            "INDEX(lookup!C4:lookup!C6,1,1)"
        )

    def test_quoted_sheet_name_in_replacement(self) -> None:
        named = {"Input": ("My Sheet", "A1")}
        assert _qualify("Input*2", named) == "'My Sheet'!A1*2"

    def test_name_used_as_sheet_qualifier_is_not_replaced(self) -> None:
        named = {"Foo": ("Other", "C5")}
        assert _qualify("Foo!A1+Foo", named) == "Foo!A1+Other!C5"

    def test_longer_name_wins_over_dotted_prefix(self) -> None:
        """`.` is a non-word character, so longest-first ordering is load-bearing."""
        named = {
            "Sales": ("Sheet1", "A1"),
            "Sales.Total": ("Sheet1", "B2"),
        }
        assert _qualify("Sales.Total+Sales", named) == "Sheet1!B2+Sheet1!A1"

    def test_cell_map_wins_when_name_is_in_both_maps(self) -> None:
        named = {"X": ("Sheet1", "A1")}
        ranges = {"X": ("Sheet1", "B1", "B3")}
        assert _qualify("X", named, ranges) == "Sheet1!A1"

    def test_absent_names_do_not_change_fragment(self) -> None:
        named = {f"Name{i}": ("Sheet1", f"A{i + 1}") for i in range(50)}
        assert _qualify("1+2", named) == "1+2"

    def test_trailing_dot_name_substituted_in_dynamic_fragment(self) -> None:
        """Defined names ending in `.` must substitute before `,`, `)`, and EOF (#1136)."""
        named = {"n.a.": ("lookup", "AB4")}
        ranges = {"tbl.": ("Data", "A1", "B2")}
        assert _qualify("OFFSET(n.a.,0,0)", named) == "OFFSET(lookup!AB4,0,0)"
        assert _qualify("INDEX(tbl.,1,1)", named, ranges) == "INDEX(Data!A1:Data!B2,1,1)"
        assert _qualify("n.a.", named) == "lookup!AB4"

    def test_partial_dotted_quoted_sheet_and_string_not_corrupted(self) -> None:
        named = {"Sales": ("Sheet1", "A1"), "n.a.": ("lookup", "AB4")}
        assert _qualify("Sales.Total+Sales", named) == "Sales.Total+Sheet1!A1"
        assert _qualify("'n.a.'!A1+n.a.", named) == "'n.a.'!A1+lookup!AB4"
        assert _qualify('IF(A1="n.a.",0,n.a.)', named) == 'IF(A1="n.a.",0,lookup!AB4)'


class TestQualifyFragmentRegexCache:
    """Issue #527: do not recompile a string pattern per defined name per call."""

    def test_does_not_pass_string_patterns_into_re_sub_per_name(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        string_pattern_subs: list[str] = []
        real_sub = dynamic_refs_mod.re.sub

        def counting_sub(
            pattern: str | re.Pattern[str],
            repl: str,
            string: str,
            count: int = 0,
            flags: int = 0,
        ) -> str:
            if isinstance(pattern, str):
                string_pattern_subs.append(pattern)
            return real_sub(pattern, repl, string, count=count, flags=flags)

        monkeypatch.setattr(dynamic_refs_mod.re, "sub", counting_sub)

        named = {f"Name{i}": ("Sheet1", f"A{i + 1}") for i in range(300)}
        result = _qualify("Name42+1", named)
        assert result == "Sheet1!A43+1"
        # One present name at most; compiling a string per catalog entry is the bug.
        assert len(string_pattern_subs) <= 1, (
            f"re.sub received {len(string_pattern_subs)} string patterns; "
            "patterns must be precompiled and absent names skipped"
        )

    def test_large_catalog_only_subs_names_present_in_fragment(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Absent catalog names must not reach the token regex (issue #527)."""
        named = {f"Name{i}": ("Sheet1", f"A{i + 1}") for i in range(600)}
        expr = "Name5+Name9"
        pattern_ops = {"n": 0}
        pair_ops = {"n": 0}
        original_pattern = dynamic_refs_mod._defined_name_token_pattern
        original_pairs = dynamic_refs_mod._qualify_replacement_pairs

        def counting_pattern(name: str) -> re.Pattern[str]:
            pattern_ops["n"] += 1
            return original_pattern(name)

        def counting_pairs(
            named_ranges: Mapping[str, tuple[str, str]],
            named_range_ranges: Mapping[str, tuple[str, str, str]] | None,
        ) -> object:
            pair_ops["n"] += 1
            return original_pairs(named_ranges, named_range_ranges)

        monkeypatch.setattr(dynamic_refs_mod, "_defined_name_token_pattern", counting_pattern)
        monkeypatch.setattr(dynamic_refs_mod, "_qualify_replacement_pairs", counting_pairs)

        assert _qualify(expr, named) == "Sheet1!A6+Sheet1!A10"
        assert pair_ops["n"] == 1
        assert pattern_ops["n"] == 2
        pattern_ops["n"] = 0
        for _ in range(20):
            assert _qualify(expr, named) == "Sheet1!A6+Sheet1!A10"
        assert pair_ops["n"] == 1
        assert pattern_ops["n"] == 40

    def test_freed_dict_id_reuse_does_not_return_stale_cache(self) -> None:
        """Short-lived dicts whose `id()` is reused must not hit a stale cache entry."""
        dynamic_refs_mod._qualify_pairs_cache.clear()
        for i in range(32):
            named = {f"Key{i}": ("Sheet1", f"A{i + 1}")}
            ranges = {f"Range{i}": ("Sheet1", f"B{i + 1}", f"B{i + 3}")}
            assert _qualify(f"Key{i}", named, ranges) == f"Sheet1!A{i + 1}"
            assert _qualify(f"Range{i}", named, ranges) == f"Sheet1!B{i + 1}:Sheet1!B{i + 3}"
