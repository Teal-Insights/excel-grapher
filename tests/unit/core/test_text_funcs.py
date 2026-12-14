"""Tests for shared text worksheet function semantics."""

from excel_grapher.core import XlError
from excel_grapher.core.text_funcs import (
    len_text,
    substitute_text,
    text_format,
    trim_text,
    upper_text,
)


def test_text_format_propagates_format_argument_error() -> None:
    """TEXT returns an error passed as its format argument."""
    assert text_format(123.0, XlError.REF) is XlError.REF


def test_trim_upper_len_excel_semantics() -> None:
    """TRIM, UPPER, and LEN coerce scalars like Excel and propagate errors."""
    assert trim_text("  foo   bar  ") == "foo bar"
    assert trim_text(" a\tb\u00a0c ") == "a\tb\u00a0c"
    assert trim_text(0) == "0"
    assert trim_text(False) == "FALSE"
    assert trim_text(None) == ""
    assert trim_text(XlError.DIV) is XlError.DIV

    assert upper_text("abc") == "ABC"
    assert upper_text(0) == "0"
    assert upper_text(True) == "TRUE"
    assert upper_text(False) == "FALSE"
    assert upper_text(2025.0) == "2025"
    assert upper_text(None) == ""
    assert upper_text(XlError.NA) is XlError.NA

    assert len_text(0) == 1
    assert len_text(False) == 5
    assert len_text(True) == 4
    assert len_text(2025.0) == 4
    assert len_text(None) == 0
    assert len_text(XlError.VALUE) is XlError.VALUE


def test_substitute_excel_semantics() -> None:
    """SUBSTITUTE handles falsy scalars, empty old_text, instance_num, and errors."""
    assert substitute_text("2025", 0, "X") == "2X25"
    assert substitute_text("abc", "", "X") == "abc"
    assert substitute_text("a-b-c", "-", "/") == "a/b/c"
    assert substitute_text("a-b-c", "-", "/", 2) == "a-b/c"
    assert substitute_text("a-b-c", "-", "/", 2.9) == "a-b/c"
    assert substitute_text("a-b-c", "-", "/", 5) == "a-b-c"
    assert substitute_text("a-b-c", "-", "/", 0) is XlError.VALUE
    assert substitute_text("a-b-c", "-", "/", -1) is XlError.VALUE
    assert substitute_text("a-b-c", "-", "/", None) is XlError.VALUE
    assert substitute_text(XlError.REF, "a", "b") is XlError.REF
    assert substitute_text("a", XlError.NA, "b") is XlError.NA
    assert substitute_text("a", "a", XlError.NUM) is XlError.NUM
    assert substitute_text("a", "a", "b", XlError.DIV) is XlError.DIV
