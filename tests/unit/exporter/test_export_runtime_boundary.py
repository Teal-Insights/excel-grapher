"""Tests for export-runtime core delegation in ``emit_runtime``."""

from __future__ import annotations

from typing import Any, cast

import pytest

from tests.unit.exporter.embed_helpers import emit_export_runtime


def test_emit_runtime_includes_core_math_helpers() -> None:
    code = emit_export_runtime({"xl_averageif", "xl_sum"})
    assert "def sum_cells(" in code
    assert "def averageif_cells(" in code
    assert "def xl_averageif(" in code
    assert code.count("def xl_sum(") == 1
    assert "sum_cells(*args)" in code
    assert "raise_if_sentinel_float(" in code
    assert "averageif_cells(" in code


def test_emit_runtime_includes_core_abs_helper() -> None:
    code = emit_export_runtime({"xl_abs"})
    assert "def abs_number(" in code
    assert "def xl_abs(" in code
    assert "abs_number(*args)" in code
    assert "raise_if_sentinel_float(" in code


def test_emit_runtime_includes_core_text_value_fallback() -> None:
    code = emit_export_runtime({"xl_value", "xl_numbervalue"})
    assert "def numbervalue_parse(" in code
    assert "def value_from_text(" in code
    assert "def xl_value(" in code
    assert "raise_if_sentinel_float(value_from_text(text))" in code


def test_core_averageif_returns_error_sentinel_without_raising() -> None:
    """Core helpers keep sentinel semantics for evaluator parity."""
    code = emit_export_runtime({"xl_averageif"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    core_impl = ns["averageif_cells"]
    result = core_impl([1, 2], ">5", [10, 20])
    assert result == ns["XlError"].DIV


def test_export_averageif_wrapper_raises_for_same_input() -> None:
    code = emit_export_runtime({"xl_averageif"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    wrapper = ns["xl_averageif"]
    xl_error_exception = cast("type[BaseException]", ns["XlErrorException"])
    with pytest.raises(xl_error_exception) as exc_info:
        wrapper([1, 2], ">5", [10, 20])
    assert cast(Any, exc_info.value).code == ns["XlError"].DIV


def test_export_search_runtime_finds_and_raises_on_no_match() -> None:
    """Embedded `xl_search` carries its core helpers and raises Excel errors."""
    code = emit_export_runtime({"xl_search"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    wrapper = ns["xl_search"]
    assert wrapper("B?", "xabc") == 3
    assert wrapper("a", "banana", 3) == 4
    xl_error_exception = cast("type[BaseException]", ns["XlErrorException"])
    with pytest.raises(xl_error_exception) as exc_info:
        wrapper("z", "abc")
    assert cast(Any, exc_info.value).code == ns["XlError"].VALUE


def test_export_sumifs_runtime_sums_and_raises_on_matched_error() -> None:
    """Embedded `xl_sumifs` carries its core helpers and raises Excel errors."""
    code = emit_export_runtime({"xl_sumifs"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    wrapper = ns["xl_sumifs"]
    assert wrapper((10, 20, 5), (1, 2, 2), 2, ("a", "a", "b"), "a") == 20.0
    assert wrapper((10, ns["XlError"].NA, 5), (1, ns["XlError"].DIV, 2), 2) == 5.0
    assert wrapper((10, 20, 5), (1, ns["XlError"].NA, 2), ns["XlError"].NA) == 20.0
    xl_error_exception = cast("type[BaseException]", ns["XlErrorException"])
    with pytest.raises(xl_error_exception) as exc_info:
        wrapper((10, ns["XlError"].REF), (1, 2), 2)
    assert cast(Any, exc_info.value).code == ns["XlError"].REF
    with pytest.raises(xl_error_exception) as exc_info:
        wrapper((10, 20), (1, 2, 2), 2)
    assert cast(Any, exc_info.value).code == ns["XlError"].VALUE


def test_export_text_runtime_formats_and_raises_on_invalid_format() -> None:
    """Embedded `xl_text` carries its format parser and raises on Excel errors."""
    code = emit_export_runtime({"xl_text"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    wrapper = ns["xl_text"]
    assert wrapper(0, "#,###") == ""
    assert wrapper(1234.5, "$#,##0.00") == "$1,234.50"
    assert wrapper(1234.5, "0.00E+00") == "1.23E+03"
    assert wrapper(45306, "yyyy-mm-dd") == "2024-01-15"
    xl_error_exception = cast("type[BaseException]", ns["XlErrorException"])
    with pytest.raises(xl_error_exception) as exc_info:
        wrapper(-1, "yyyy-mm-dd")
    assert cast(Any, exc_info.value).code == ns["XlError"].VALUE


def test_emit_runtime_prunes_number_format_helpers_when_text_unused() -> None:
    """Number-format parser helpers are not emitted unless `xl_text` is required."""
    code = emit_export_runtime({"xl_sum"})
    assert "format_excel_text" not in code


def test_export_sumif_runtime_sums_and_raises_on_matched_error() -> None:
    """Embedded `xl_sumif` carries its core helpers and raises Excel errors."""
    code = emit_export_runtime({"xl_sumif"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    wrapper = ns["xl_sumif"]
    assert wrapper((1, 2, 2), 2, (10, 20, 5)) == 25.0
    assert wrapper((1, ns["XlError"].DIV, 2), 2, (10, ns["XlError"].NA, 5)) == 5.0
    xl_error_exception = cast("type[BaseException]", ns["XlErrorException"])
    with pytest.raises(xl_error_exception) as exc_info:
        wrapper((1, 2), 2, (10, ns["XlError"].REF))
    assert cast(Any, exc_info.value).code == ns["XlError"].REF


def test_export_year_month_day_runtime_handles_dates_serials_and_errors() -> None:
    """Embedded `xl_year`/`xl_month`/`xl_day` carry core helpers and raise Excel errors."""
    from datetime import datetime

    code = emit_export_runtime({"xl_year", "xl_month", "xl_day"})
    ns: dict[str, Any] = {}
    exec(code, ns)
    assert ns["xl_year"](datetime(2028, 8, 15)) == 2028
    assert ns["xl_month"](46980) == 8
    assert ns["xl_day"](60) == 29
    xl_error_exception = cast("type[BaseException]", ns["XlErrorException"])
    with pytest.raises(xl_error_exception) as exc_info:
        ns["xl_year"](-1)
    assert cast(Any, exc_info.value).code == ns["XlError"].NUM
    with pytest.raises(xl_error_exception) as exc_info:
        ns["xl_month"]("bad")
    assert cast(Any, exc_info.value).code == ns["XlError"].VALUE
    with pytest.raises(xl_error_exception) as exc_info:
        ns["xl_year"]()
    assert cast(Any, exc_info.value).code == ns["XlError"].VALUE
    with pytest.raises(xl_error_exception) as exc_info:
        ns["xl_day"](46980, 46980)
    assert cast(Any, exc_info.value).code == ns["XlError"].VALUE
