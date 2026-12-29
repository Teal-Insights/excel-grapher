"""Unit tests for Excel custom number format parsing and `TEXT` formatting.

Covers all format classes cited in issue #1155 plus broader ECMA-376 / Excel
`TEXT()` semantics: all-`#` suppression, `0`/`#`/`?` placeholders, thousands
grouping and scaling, percentages, currency/accounting/literals, scientific and
engineering notation, dates/times (including Excel's 1900 leap-year bug and
elapsed durations), multi-section and conditional formats, fractions, text
sections, and error cases.
"""

from __future__ import annotations

import pytest

from excel_grapher.core import XlError
from excel_grapher.core.text_funcs import text_format


class TestIssue1155ReproAndSiblingGaps:
    """Exact reproduction and sibling gaps from issue #1155."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            # Immediate sibling all-# formats
            (0, "##", ""),
            (3.7, "##", "4"),
            (1234.5, "##", "1235"),
            (0.4, "##", ""),
            (-0.4, "##", ""),
            (-3.7, "##", "-4"),
            (0, "#,###", ""),
            (3.7, "#,###", "4"),
            (1234.5, "#,###", "1,235"),
            (-1234.5, "#,###", "-1,235"),
            (0.4, "#,###", ""),
            (-0.4, "#,###", ""),
            # Issue #1155 reproduction matrix
            (0, "#.##", "."),
            (3.7, "#.##", "3.7"),
            (1234.5, "#.##", "1234.5"),
            (0, "00", "00"),
            (3.7, "00", "04"),
            (1234.5, "00", "1235"),
            (0, "$#,##0.00", "$0.00"),
            (3.7, "$#,##0.00", "$3.70"),
            (1234.5, "$#,##0.00", "$1,234.50"),
            (0, "yyyy-mm-dd", "1900-01-00"),
            (3.7, "yyyy-mm-dd", "1900-01-03"),
            (1234.5, "yyyy-mm-dd", "1903-05-18"),
        ],
    )
    def test_issue_1155_matrix(self, value: float, fmt: str, expected: str) -> None:
        assert text_format(value, fmt) == expected


class TestIntegerAndDecimalPlaceholders:
    """`0`, `#`, `?` placeholder rules, decimal points, grouping, and scaling."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            # Mixed 0 and # integer placeholders
            (0, "#0", "0"),
            (3.7, "#0", "4"),
            (1234.5, "#0", "1235"),
            (0, "0#", "00"),
            (5, "0#", "05"),
            (12, "0#", "12"),
            (0, "000", "000"),
            (5, "000", "005"),
            (0, "#,##0.0", "0.0"),
            (1234.5, "#,##0.0", "1,234.5"),
            (5, "0,000", "0,005"),
            (0, "0,000", "0,000"),
            # Decimal point and fractional placeholders
            (3, "#.##", "3."),
            (0.5, "#.##", ".5"),
            (-0.5, "#.##", "-.5"),
            (0.001, "#.##", "."),
            (-0.001, "#.##", "."),
            (3.756, "#.##", "3.76"),
            (0, "0.##", "0."),
            (3, "0.##", "3."),
            (3.7, "0.##", "3.7"),
            (0, "#.0#", ".0"),
            (0.5, "#.0#", ".5"),
            (0.55, "#.0#", ".55"),
            (0.555, "#.0#", ".56"),
            (0, "#.#0", ".00"),
            (0.5, "#.#0", ".50"),
            (3.7, "0.", "4."),
            (0, "#.", "."),
            # Space alignment placeholder `?`
            (0, "?", " "),
            (0, "??", "  "),
            (3.7, "??", " 4"),
            (0.5, "0.??", "0.5 "),
            (3, "0.??", "3.  "),
            (0, "?.?", " . "),
            # Thousands scaling commas
            (1234567, "#,##0,", "1,235"),
            (1234567, '#,##0,,"M"', "1M"),
            (1500000, '$#,##0.0,,"M"', "$1.5M"),
            (1500, '0.0,"K"', "1.5K"),
            (500, "0,", "1"),
            (499, "0,", "0"),
            (499, "#,", ""),
            (1234567, "#,", "1235"),
            (1234567, "#,###,", "1,235"),
            (0, "#,###,", ""),
            # Embedded literals (SSN, phone)
            (123456789, "000-00-0000", "123-45-6789"),
            (1234, "000-00-0000", "000-00-1234"),
            (5551234567, "(###) ###-####", "(555) 123-4567"),
            # Very large numbers (must not overflow Decimal precision)
            (1e30, "0.00", "1000000000000000000000000000000.00"),
        ],
    )
    def test_placeholders_and_scaling(self, value: float, fmt: str, expected: str) -> None:
        assert text_format(value, fmt) == expected


class TestPercentAndCurrencyFormats:
    """Percent variants, currency symbols, locale tags, escapes, and accounting."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            (0, "#%", "%"),
            (0.004, "#%", "%"),
            (-0.004, "#%", "%"),
            (0.005, "#%", "1%"),
            (-0.005, "#%", "-1%"),
            (0.125, "#%", "13%"),
            (0, "#0%", "0%"),
            (0.125, "#0%", "13%"),
            (1.5, "#,##0%", "150%"),
            (12.345, "#,##0.0%", "1,234.5%"),
            (0.125, "0%%", "1250%%"),
            # Currency and negative sign placement
            (-1234.5, "$#,##0.00", "-$1,234.50"),
            (-0.001, "$#,##0.00", "$0.00"),
            (1234.5, "[$€-407]#,##0.00", "€1,234.50"),
            (1234.5, "[$-409]#,##0.00", "1,234.50"),
            (1234.5, "[$USD] #,##0.00", "USD 1,234.50"),
            (1234.5, '#,##0.00 "USD"', "1,234.50 USD"),
            (5, r"0\k", "5k"),
            # Accounting: _x -> space, *x -> empty
            (1234.5, "_($* #,##0.00_)", " $1,234.50 "),
            (
                1234.5,
                '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
                " $1,234.50 ",
            ),
            (
                -1234.5,
                '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
                " $(1,234.50)",
            ),
            (
                0,
                '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
                " $-   ",
            ),
            # Color tags ignored in TEXT output
            (-5, "[Red]0", "-5"),
            (-5, "[Green]0;[Red](0)", "(5)"),
        ],
    )
    def test_percent_currency_and_accounting(self, value: float, fmt: str, expected: str) -> None:
        assert text_format(value, fmt) == expected


class TestScientificNotation:
    """Scientific and engineering formats (`E+`, `E-`)."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            (0, "0.00E+00", "0.00E+00"),
            (-0.0, "0.00E+00", "0.00E+00"),
            (3.7, "0.00E+00", "3.70E+00"),
            (1234.5, "0.00E+00", "1.23E+03"),
            (-1234.5, "0.00E+00", "-1.23E+03"),
            (0.001234, "0.00E+00", "1.23E-03"),
            (-0.0001, "0.00E+00", "-1.00E-04"),
            (1234.5, "0.00E-00", "1.23E03"),
            (0.001234, "0.00E-00", "1.23E-03"),
            (9.999, "0.00E+00", "1.00E+01"),
            (1234.5, "00.0E+00", "12.3E+02"),
            (1234.5, "0E+0", "1E+3"),
            (1234.5, "0.00E+000", "1.23E+003"),
            # Engineering notation (exponent multiple of integer placeholder width)
            (1234.5, "##0.0E+00", "1.2E+03"),
            (12345.6, "##0.0E+00", "12.3E+03"),
            (123456.7, "##0.0E+00", "123.5E+03"),
            (0.0123, "##0.0E+00", "12.3E-03"),
            (999.96, "##0.0E+00", "1.0E+03"),
            (0, "##0.0E+00", "0.0E+00"),
            # Trailing # in mantissa
            (1000, "0.##E+00", "1.E+03"),
            (1200, "0.##E+00", "1.2E+03"),
            # No integer placeholders
            (1234.5, ".00E+00", ".12E+04"),
            (9999, ".00E+00", ".10E+05"),
        ],
    )
    def test_scientific_and_engineering(self, value: float, fmt: str, expected: str) -> None:
        assert text_format(value, fmt) == expected


class TestDateAndTimeFormats:
    """Date/time serial formatting, 1900 leap bug, m/mm context, and elapsed time."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            # Excel 1900 date system boundaries (serial 0, 1, 59, 60, 61)
            (0, "yyyy-mm-dd", "1900-01-00"),
            (0, "dddd", "Saturday"),
            (1, "yyyy-mm-dd", "1900-01-01"),
            (1, "ddd", "Sun"),
            (59, "yyyy-mm-dd", "1900-02-28"),
            (59, "ddd", "Tue"),
            (60, "yyyy-mm-dd", "1900-02-29"),
            (60, "dddd", "Wednesday"),
            (61, "yyyy-mm-dd", "1900-03-01"),
            (61, "dddd", "Thursday"),
            # Modern date (2024-01-15 = serial 45306, Monday)
            (45306, "yyyy-mm-dd", "2024-01-15"),
            (45306, "YYYY-MM-DD", "2024-01-15"),
            (45306, "m/d/yy", "1/15/24"),
            (45306, "mm/dd/yyyy", "01/15/2024"),
            (45306, "mmm d, yyyy", "Jan 15, 2024"),
            (45306, "mmmm d, yyyy", "January 15, 2024"),
            (45306, "mmmmm", "J"),
            (45306, "ddd, mmm d, yyyy", "Mon, Jan 15, 2024"),
            (45306, "dddd", "Monday"),
            ("2024-01-15", "mmmm d, yyyy", "January 15, 2024"),
            # System long date and long time tokens ([$-F800], [$-F400])
            (45306, "[$-F800]", "Monday, January 15, 2024"),
            (45306, "[$-F800]dddd, mmmm dd, yyyy", "Monday, January 15, 2024"),
            (0.5, "[$-F400]", "12:00:00 PM"),
            (0.5, "[$-F400]h:mm:ss AM/PM", "12:00:00 PM"),
            # Quoted/escaped digits in date formats are literals
            (45306, 'yy"3"', "243"),
            (45306, r"yy\3", "243"),
            # Unified clock: 45306.999 is 23:58:33.6 -> 2024-01-15 23:58:34
            (45306.999, "yyyy-mm-dd", "2024-01-15"),
            (45306.999, "hh:mm", "23:58"),
            (45306.999, "hh:mm:ss", "23:58:34"),
            # Unified clock at near-midnight 2024-01-15 23:59:59.6 -> carries to 2024-01-16 00:00:00
            (45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400, "yyyy-mm-dd", "2024-01-16"),
            (45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400, "hh:mm", "00:00"),
            (45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400, "hh:mm:ss", "00:00:00"),
            (45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400, "yyyy-mm-dd hh:mm", "2024-01-16 00:00"),
            (
                45306 + (23 * 3600 + 59 * 60 + 59.6) / 86400,
                "yyyy-mm-dd hh:mm:ss",
                "2024-01-16 00:00:00",
            ),
            # Unified clock at 12:30:59.5 -> rounds to nearest second (12:31:00) unless fsec shown
            ((12 * 3600 + 30 * 60 + 59.5) / 86400, "hh:mm", "12:31"),
            ((12 * 3600 + 30 * 60 + 59.5) / 86400, "hh:mm:ss", "12:31:00"),
            ((12 * 3600 + 30 * 60 + 59.5) / 86400, "hh:mm:ss.0", "12:30:59.5"),
            ((12 * 3600 + 30 * 60 + 59.4) / 86400, "hh:mm", "12:30"),
            ((12 * 3600 + 30 * 60 + 59.4) / 86400, "hh:mm:ss", "12:30:59"),
            # Time formats and 12/24-hour clock
            (0.0, "hh:mm:ss", "00:00:00"),
            (0.5, "hh:mm:ss", "12:00:00"),
            (0.0, "h:mm AM/PM", "12:00 AM"),
            (0.5, "h:mm AM/PM", "12:00 PM"),
            (0.75, "h:mm AM/PM", "6:00 PM"),
            (0.25, "hh:mm a/p", "06:00 a"),
            (0.75, "hh:mm A/P", "06:00 P"),
            (45306.5, "yyyy-mm-dd hh:mm:ss", "2024-01-15 12:00:00"),
            # Month vs minute disambiguation
            (125 / 86400, "m:ss", "2:05"),
            (125 / 86400, "mm:ss", "02:05"),
            (
                45306 + (14 * 3600 + 5 * 60 + 9) / 86400,
                "yyyy-mm-dd hh:mm:ss",
                "2024-01-15 14:05:09",
            ),
            # Fractional seconds
            (0.5 + 1.25 / 86400, "hh:mm:ss.00", "12:00:01.25"),
            (0.5 + 1.256 / 86400, "hh:mm:ss.00", "12:00:01.26"),
            # Elapsed durations
            (1.5, "[h]:mm:ss", "36:00:00"),
            (0.1, "[hh]:mm", "02:24"),
            (1.5, "[m]:ss", "2160:00"),
            (1.5, "[s]", "129600"),
            # Whole seconds below 59.5 do not round the minute up
            ((12 * 3600 + 30 * 60 + 45) / 86400, "hh:mm", "12:30"),
            ((12 * 3600 + 30 * 60) / 86400, "hh:mm", "12:30"),
            # Built-in time format with trailing `;@` text section
            (0.5, "h:mm;@", "12:00"),
            ("abc", 'h:mm;"txt:" @', "txt: abc"),
        ],
    )
    def test_date_and_time(self, value: float | str, fmt: str, expected: str) -> None:
        assert text_format(value, fmt) == expected

    def test_negative_and_overflow_dates_return_value_error(self) -> None:
        assert text_format(-1, "yyyy-mm-dd") is XlError.VALUE
        assert text_format(-0.25, "h:mm;@") is XlError.VALUE
        assert text_format(-1, "[$-F800]") is XlError.VALUE
        assert text_format(2958466, "yyyy-mm-dd") is XlError.VALUE
        assert text_format(2958465 + 86399.6 / 86400, "yyyy-mm-dd") is XlError.VALUE


class TestMultiSectionConditionalAndTextFormats:
    """Multi-section formats, conditions, `@` text placeholders, and empty formats."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            # 2 sections: pos/zero ; neg
            (1234.5, "#,##0.00;(#,##0.00)", "1,234.50"),
            (-1234.5, "#,##0.00;(#,##0.00)", "(1,234.50)"),
            (0, "#,##0.00;(#,##0.00)", "0.00"),
            (-0.001, "#,##0.00;(#,##0.00)", "(0.00)"),
            # Trailing `;@` text section in 2- and 3-section formats
            (-5, "0.00;@", "-5.00"),
            ("abc", '0.00;"txt:" @', "txt: abc"),
            (0, "0.00;(0.00);@", "0.00"),
            (-5, "0.00;(0.00);@", "(5.00)"),
            ("abc", '0.00;(0.00);"txt:" @', "txt: abc"),
            # 3 sections: pos ; neg ; zero
            (1234.5, '$#,##0;($#,##0);"-"', "$1,235"),
            (-1234.5, '$#,##0;($#,##0);"-"', "($1,235)"),
            (0, '$#,##0;($#,##0);"-"', "-"),
            (0, "0;-0;", ""),
            # 4 sections: pos ; neg ; zero ; text
            ("abc", '0;-0;0;"txt:" @', "txt: abc"),
            ("", '0;-0;0;"empty"', "empty"),
            ("abc", "0;-0;0;", ""),
            # 1 section with `@`
            ("abc", "@", "abc"),
            ("abc", '"["@"]"', "[abc]"),
            ("abc", "@@", "abcabc"),
            (123.5, '"val="@', "val=123.5"),
            # Text passes through when no text section / no `@`
            ("abc", "0;-0;0", "abc"),
            # Booleans always pass through for valid formats
            (True, '0;0;0;"text:" @', "TRUE"),
            (True, '0;0;0;"is "@', "TRUE"),
            (False, "@", "FALSE"),
            # Empty format string
            (123, "", ""),
            (-123, "", ""),
            (0, "", ""),
            ("abc", "", "abc"),
            # General with literals and case insensitivity
            (1.5, "general", "1.5"),
            (1.5, '"Val: "General', "Val: 1.5"),
            (-5, "$General", "-$5"),
            (-5, "General;(General)", "(5)"),
            # Leading dot with no integer placeholders
            (12.5, ".00", "12.50"),
            (0.5, ".00", ".50"),
            (0, ".00", ".00"),
            # Scientific extremes and trailing literals
            (1e-20, "0.00E+00", "1.00E-20"),
            (1e100, "0.00E+00", "1.00E+100"),
            (1234.5, '0.00E+00 "m"', "1.23E+03 m"),
            # Conditional sections
            (1500, '[>=1000]0.0,"K";0', "1.5K"),
            (500, '[>=1000]0.0,"K";0', "500"),
            (-5, '[>=1000]0.0,"K";0', "-5"),
            (200, '[>100]"high";[>50]"med";"low"', "high"),
            (75, '[>100]"high";[>50]"med";"low"', "med"),
            (10, '[>100]"high";[>50]"med";"low"', "low"),
            (-5, "[>0]0;[<0](0);0", "(5)"),
            (-5, "[<0]0", "5"),
            (-5, "[<0](0);0", "(5)"),
            (-5, "[<=-5](0);0", "(5)"),
            (-5, "[=-5](0);0", "(5)"),
            (-5, "[<10]0;0", "-5"),
        ],
    )
    def test_sections_conditions_and_text(
        self, value: float | str | bool, fmt: str, expected: str
    ) -> None:
        assert text_format(value, fmt) == expected

    def test_unmatched_conditional_sections_return_value_error(self) -> None:
        assert text_format(50, "[>100]0") is XlError.VALUE
        assert text_format(50, "[>100]0;[>75]0") is XlError.VALUE


class TestFractionsAndErrors:
    """Fraction formats and invalid format syntax error handling."""

    @pytest.mark.parametrize(
        ("value", "fmt", "expected"),
        [
            (1.5, "# ?/?", "1 1/2"),
            (0.25, "# ?/?", " 1/4"),
            (-1.5, "# ?/?", "-1 1/2"),
            (2.0, "# ?/?", "2    "),
            (1.5, "?/?", "3/2"),
            (0.375, "# ?/8", " 3/8"),
            (1.25, "0 ?/4", "1 1/4"),
            (1 / 3, "# ?/?", " 1/3"),
            (0.1, "# ??/??", "  1/10"),
            (10**12 + 0.5, "# ?/?", "1000000000000 1/2"),
        ],
    )
    def test_fractions(self, value: float, fmt: str, expected: str) -> None:
        assert text_format(value, fmt) == expected

    @pytest.mark.parametrize(
        "bad_fmt",
        [
            '"unclosed',
            "[Red",
            "[unknown]0",
            "0;0;0;0;0",
            "0.0.0",
            "foo",
            "0 k",
            "0.00e+00",
            "0.00e-00",
            "yyyy-00",
            "yy3",
            "hh:mm:ss.0000",
            "0\\",
            "0_",
            "0*",
        ],
    )
    def test_invalid_formats_return_value_error(self, bad_fmt: str) -> None:
        assert text_format(123, bad_fmt) is XlError.VALUE
        assert text_format(True, bad_fmt) is XlError.VALUE

    @pytest.mark.parametrize("non_finite", [float("inf"), float("-inf"), float("nan")])
    @pytest.mark.parametrize("fmt", ["0.00", "General", "0.00E+00", "# ?/?"])
    def test_non_finite_numbers_fail_closed_with_num_error(
        self, non_finite: float, fmt: str
    ) -> None:
        assert text_format(non_finite, fmt) is XlError.NUM
