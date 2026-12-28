"""Tests for :mod:`excel_grapher.core.formula_normalization` (canonical normalization)."""

from __future__ import annotations

from excel_grapher.core.formula_normalization import (
    expand_defined_names,
    normalize_excel_formula,
)
from excel_grapher.grapher.parser import FormulaNormalizer


def test_formula_normalizer_uses_same_pipeline_as_core() -> None:
    n = FormulaNormalizer()
    f = "=SUM(A1:B2)+'Other'!C3"
    assert n.normalize(f, "Here") == normalize_excel_formula(f, "Here")


def test_normalize_excel_formula_preserves_cell_like_text_in_string_literals() -> None:
    """Bare refs inside quoted strings must not be sheet-qualified."""
    cases = [
        ('=IF(B5>0,"C13 is large",D5)', '=IF(Sheet1!B5>0,"C13 is large",Sheet1!D5)'),
        ('="value at C14 is "&B6', '="value at C14 is "&Sheet1!B6'),
        ('=B7&" says ""C15"""', '=Sheet1!B7&" says ""C15"""'),
        ('="C17 has data "&B9', '="C17 has data "&Sheet1!B9'),
    ]
    for formula, expected in cases:
        assert normalize_excel_formula(formula, "Sheet1") == expected


def test_normalize_excel_formula_preserves_quoted_apostrophe_sheet_refs() -> None:
    """Quoted sheet names with escaped apostrophes must not be corrupted."""
    sheet = "O'Neil"
    cases = [
        ("='O''Neil'!A1*2", "='O''Neil'!A1*2"),
        ("='O''Neil'!A1:'O''Neil'!B2", "='O''Neil'!A1:B2"),
        ("=SUM('O''Neil'!A:A)", "=SUM('O''Neil'!A:A)"),
        ("=SUM('O''Neil'!A:C)", "=SUM('O''Neil'!A:C)"),
        ("=SUM('O''Neil'!1:1)", "=SUM('O''Neil'!1:1)"),
        ("=SUM('O''Neil'!5:10)", "=SUM('O''Neil'!5:10)"),
    ]
    for formula, expected in cases:
        assert normalize_excel_formula(formula, sheet) == expected


def test_formula_normalizer_preserves_quoted_apostrophe_sheet_refs() -> None:
    n = FormulaNormalizer({}, {})
    assert n.normalize("='O''Neil'!A1*2", "O'Neil") == "='O''Neil'!A1*2"


def test_expand_defined_names_trailing_dot_and_punctuation() -> None:
    r"""Defined names ending in `.` (e.g. `n.a.`) or using `\`/`?` must expand (#1136)."""
    named = {
        "n.a.": ("lookup", "AB4"),
        r"\flag": ("lookup", "A1"),
        "ok?": ("lookup", "A2"),
    }
    assert expand_defined_names("=IF(FALSE, 1, n.a.)", named_ranges=named) == (
        "=IF(FALSE, 1, lookup!$AB$4)"
    )
    assert expand_defined_names("=IF(A1, n.a., B1)", named_ranges=named) == (
        "=IF(A1, lookup!$AB$4, B1)"
    )
    assert expand_defined_names("=n.a.", named_ranges=named) == "=lookup!$AB$4"
    assert expand_defined_names('=n.a.&"x"', named_ranges=named) == '=lookup!$AB$4&"x"'
    assert expand_defined_names(r"=IF(\flag, ok?, n.a.)", named_ranges=named) == (
        "=IF(lookup!$A$1, lookup!$A$2, lookup!$AB$4)"
    )


def test_expand_defined_names_respects_identifier_boundaries_and_quotes() -> None:
    """Dotted/partial identifiers, sheet qualifiers, `$` refs, and strings stay untouched."""
    named = {
        "n.a.": ("lookup", "AB4"),
        "Sales": ("Data", "C1"),
        "A": ("Data", "Z9"),
    }
    # Longer dotted identifiers must not be partially substituted.
    assert expand_defined_names("=Sales.Total+Sales", named_ranges=named) == (
        "=Sales.Total+Data!$C$1"
    )
    assert expand_defined_names("=foo.n.a.+n.a.b+n.a..+n.a.", named_ranges=named) == (
        "=foo.n.a.+n.a.b+n.a..+lookup!$AB$4"
    )
    # String literals and both unquoted and quoted sheet prefixes stay intact.
    assert expand_defined_names('="n.a."&n.a.', named_ranges=named) == '="n.a."&lookup!$AB$4'
    assert expand_defined_names("=n.a.!A1+n.a.", named_ranges=named) == "=n.a.!A1+lookup!$AB$4"
    assert expand_defined_names("='n.a.'!A1+n.a.", named_ranges=named) == (
        "='n.a.'!A1+lookup!$AB$4"
    )
    assert expand_defined_names("='My n.a. Sheet'!A1+n.a.", named_ranges=named) == (
        "='My n.a. Sheet'!A1+lookup!$AB$4"
    )
    # Absolute/mixed cell refs must not match single-letter defined names.
    assert expand_defined_names("=$A$1+A$1+A", named_ranges=named) == "=$A$1+A$1+Data!$Z$9"


def test_normalize_excel_formula_handles_trailing_dot_and_cell_like_dotted_names() -> None:
    """Regex normalization expands `n.a.` and cell-like dotted names like `Rate.A1` and `A1.`."""
    named = {
        "n.a.": ("lookup", "AB4"),
        "Rate.A1": ("Inputs", "B2"),
        "A1.": ("Inputs", "C3"),
    }
    assert normalize_excel_formula("=IF(FALSE, 1, n.a.)", "S", named_ranges=named) == (
        "=IF(FALSE, 1, lookup!AB4)"
    )
    assert normalize_excel_formula("=Rate.A1+A1.", "S", named_ranges=named) == (
        "=Inputs!B2+Inputs!C3"
    )
