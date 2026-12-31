"""Raise-based export-runtime helpers and evaluator error-code coverage (#315, #326).

The evaluator keeps `XlError` sentinels. Export-runtime wrappers raise
`XlErrorException` with the same codes. Address-keyed `generate()` was removed
(#764); package export uses inverted-tree with series bindings.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any, cast

import pytest

from excel_grapher import DependencyGraph, Node
from excel_grapher.core.address_keys import parse_address
from excel_grapher.core.types import XlErrorException
from excel_grapher.evaluator.types import XlError
from excel_grapher.exporter.export_runtime import Range, xl_iferror, xl_ifna, xl_raise
from excel_grapher.exporter.export_runtime.error_funcs import xl_isna
from excel_grapher.exporter.export_runtime.offset import xl_index_ref
from excel_grapher.exporter.export_runtime.operators import xl_bool, xl_int
from tests.integration.utils.parity_harness import evaluate_targets
from tests.unit.exporter.embed_helpers import emit_export_runtime


def _make_node(address: str, formula: str | None, value: object) -> Node:
    sheet, coord = parse_address(address)
    col = "".join(c for c in coord if c.isalpha())
    row = int("".join(c for c in coord if c.isdigit()))
    return Node(
        sheet=sheet,
        column=col,
        row=row,
        formula=formula,
        normalized_formula=formula,
        value=value,
        is_leaf=formula is None,
    )


def _make_graph(*nodes: Node) -> DependencyGraph:
    graph = DependencyGraph()
    for node in nodes:
        graph.add_node(node)
    return graph


class TestExportRuntimeBoundaryHelpers:
    """Export-owned coercion and reference helpers raise at the wrapper boundary."""

    @pytest.mark.parametrize(
        ("helper", "bad_value"),
        [
            (xl_bool, "nope"),
            (xl_int, "nope"),
        ],
    )
    def test_scalar_coercion_wrappers_raise_errors(self, helper: Any, bad_value: object) -> None:
        with pytest.raises(XlErrorException) as exc_info:
            helper(bad_value)
        assert exc_info.value.code == XlError.VALUE

    def test_index_ref_raises_reference_errors(self) -> None:
        with pytest.raises(XlErrorException) as exc_info:
            xl_index_ref(("Sheet1", 1, 1, 3, 1), 99, None)
        assert exc_info.value.code == XlError.REF

    def test_offset_ref_raises_reference_errors(self) -> None:
        code = emit_export_runtime({"xl_offset_ref"})
        ns: dict[str, Any] = {}
        exec(code, ns)
        with pytest.raises(cast("type[BaseException]", ns["XlErrorException"])) as exc_info:
            ns["xl_offset_ref"](("Sheet1", 1, 1, 3, 1), -5, 0)
        assert cast(Any, exc_info.value).code == XlError.REF

    def test_value_preserves_iso_date_fallback(self) -> None:
        code = emit_export_runtime({"xl_value"})
        ns: dict[str, Any] = {}
        exec(code, ns)
        assert ns["xl_value"]("2018-03-15") == 43174.0


class TestErrorConsumers:
    """IFERROR/IFNA/IS* consume error arguments with Excel IS semantics."""

    def test_ifna_propagates_non_na_sentinel_without_evaluating_fallback(self) -> None:
        with pytest.raises(XlErrorException) as exc_info:
            xl_ifna(lambda: XlError.DIV, lambda: pytest.fail("unexpected fallback"))
        assert exc_info.value.code is XlError.DIV

    @pytest.mark.parametrize("helper", [xl_iferror, xl_ifna])
    @pytest.mark.parametrize("raised", [False, True])
    def test_fallback_sentinel_propagates(
        self, helper: Callable[[Callable[[], XlError], Callable[[], XlError]], object], raised: bool
    ) -> None:
        def primary() -> XlError:
            if raised:
                xl_raise(XlError.NA)
            return XlError.NA

        with pytest.raises(XlErrorException) as exc_info:
            helper(primary, lambda: XlError.REF)
        assert exc_info.value.code is XlError.REF

    def test_iferror_catches_raised_division_error(self) -> None:
        graph = _make_graph(_make_node("S!A1", "=IFERROR(1/0, 99)", None))
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == 99

    def test_iferror_passes_through_success_value(self) -> None:
        graph = _make_graph(_make_node("S!A1", "=IFERROR(1+1, 99)", None))
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == 2

    def test_iferror_fallback_is_lazy(self) -> None:
        graph = _make_graph(
            _make_node("S!A1", None, 5),
            _make_node("S!B1", "=IFERROR(S!A1, 1/0)", None),
        )
        results = evaluate_targets(graph, ["S!B1"])
        assert results["S!B1"] == 5

    def test_ifna_catches_na_only(self) -> None:
        graph = _make_graph(
            _make_node("S!A1", "=IFNA(NA(), 7)", None),
            _make_node("S!A2", '=IFNA(MATCH(9, S!B1:S!B2, 0), "missing")', None),
            _make_node("S!B1", None, 1),
            _make_node("S!B2", None, 2),
        )
        results = evaluate_targets(graph, ["S!A1", "S!A2"])
        assert results["S!A1"] == 7
        assert results["S!A2"] == "missing"

    def test_ifna_reraises_other_errors(self) -> None:
        graph = _make_graph(_make_node("S!A1", "=IFNA(1/0, 7)", None))
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == XlError.DIV

    def test_iserror_true_for_raised_error(self) -> None:
        graph = _make_graph(
            _make_node("S!A1", "=ISERROR(1/0)", None),
            _make_node("S!A2", "=ISERROR(1+1)", None),
        )
        results = evaluate_targets(graph, ["S!A1", "S!A2"])
        assert results["S!A1"] is True
        assert results["S!A2"] is False

    def test_isna_distinguishes_error_codes(self) -> None:
        graph = _make_graph(
            _make_node("S!A1", "=ISNA(NA())", None),
            _make_node("S!A2", "=ISNA(1/0)", None),
        )
        results = evaluate_targets(graph, ["S!A1", "S!A2"])
        assert results["S!A1"] is True
        assert results["S!A2"] is False

    def test_isnumber_error_args_return_false(self) -> None:
        graph = _make_graph(
            _make_node("S!A1", "=ISNUMBER(1/0)", None),
            _make_node("S!A2", "=ISNUMBER(2)", None),
        )
        results = evaluate_targets(graph, ["S!A1", "S!A2"])
        assert results["S!A1"] is False
        assert results["S!A2"] is True

    def test_is_family_error_args_return_false(self) -> None:
        graph = _make_graph(
            _make_node("S!A1", "=ISNUMBER(NA())", None),
            _make_node("S!A2", "=ISTEXT(NA())", None),
            _make_node("S!A3", "=ISTEXT(1/0)", None),
            _make_node("S!A4", "=IF(ISNUMBER(1/0), 1, 0)", None),
        )
        results = evaluate_targets(graph, ["S!A1", "S!A2", "S!A3", "S!A4"])
        assert results["S!A1"] is False
        assert results["S!A2"] is False
        assert results["S!A3"] is False
        assert results["S!A4"] == 0

    def test_if_with_erroring_condition_propagates(self) -> None:
        graph = _make_graph(_make_node("S!A1", "=IF(1/0, 1, 2)", None))
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == XlError.DIV

    def test_ifna_keeps_literal_na_text(self) -> None:
        assert xl_ifna(lambda: "#N/A", lambda: 7) == "#N/A"

    def test_isna_false_for_literal_na_text(self) -> None:
        assert xl_isna(lambda: "#N/A") is False
        assert xl_isna(lambda: XlError.NA) is True

    def _one_cell_error(self, code: XlError) -> Range:
        return Range(
            "S",
            1,
            1,
            1,
            1,
            lambda _address: code,
        )

    @pytest.mark.parametrize("helper", [xl_iferror, xl_ifna])
    def test_fallback_one_by_one_range_error_raises(
        self, helper: Callable[[Callable[[], XlError], Callable[[], Range]], object]
    ) -> None:
        with pytest.raises(XlErrorException) as exc_info:
            helper(lambda: XlError.NA, lambda: self._one_cell_error(XlError.REF))
        assert exc_info.value.code is XlError.REF


_ERROR_CASES = [
    ("=1/0", XlError.DIV),
    ("=#N/A", XlError.NA),
    ("=NA()", XlError.NA),
    ('=NA()+"x"', XlError.NA),
    ('="abc"+1', XlError.VALUE),
    ("=INDEX(S!B1:S!B2, 5)", XlError.REF),
    ("=MATCH(9, S!B1:S!B2, 0)", XlError.NA),
    ("=SUM(S!B1:S!B3)", XlError.DIV),
    ("=CHOOSE(9, 1, 2)", XlError.VALUE),
    ('=IF("nope", 1, 2)', XlError.VALUE),
    ("=IFERROR(1/0, NA())", XlError.NA),
    ("=IFNA(NA(), 1/0)", XlError.DIV),
    ("=CHOOSE(2, S!B2, S!B3)", XlError.DIV),
    ("=IF(TRUE(), S!B3, S!B2)", XlError.DIV),
    ("=INDEX(S!B1:S!B3, 3)", XlError.DIV),
    ("=INDEX(S!B1:S!B2, S!B3)", XlError.DIV),
    ("=IF(S!B3, 1, 2)", XlError.DIV),
    ("=VLOOKUP(1, S!A3:S!B3, 2, FALSE())", XlError.DIV),
]


@pytest.fixture(scope="module")
def error_results() -> dict[str, object]:
    outputs = {f"S!D{i}": formula for i, (formula, _) in enumerate(_ERROR_CASES, 1)}
    graph = _make_graph(
        _make_node("S!A3", None, 1),
        _make_node("S!B1", None, 1),
        _make_node("S!B2", None, 2),
        _make_node("S!B3", "=1/0", None),
        *(_make_node(address, formula, None) for address, formula in outputs.items()),
    )
    results = evaluate_targets(graph, list(outputs))
    return {formula: results[address] for address, formula in outputs.items()}


class TestErrorCodeParity:
    """Evaluator returns Excel error sentinels for these formulas."""

    @pytest.mark.parametrize(("formula", "expected"), _ERROR_CASES)
    def test_error_code_parity(
        self, error_results: dict[str, object], formula: str, expected: XlError
    ) -> None:
        assert error_results[formula] == expected

    def test_match_skips_error_cells_before_match(self) -> None:
        graph = _make_graph(
            _make_node("S!B1", None, 1),
            _make_node("S!B2", "=1/0", None),
            _make_node("S!B3", None, 5),
            _make_node("S!A1", "=MATCH(5, S!B1:S!B3, 0)", None),
        )
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == 3

    def test_countif_over_error_range_skips_error_cells(self) -> None:
        graph = _make_graph(
            _make_node("S!B1", None, 10),
            _make_node("S!B2", "=1/0", None),
            _make_node("S!B3", None, 20),
            _make_node("S!A1", '=COUNTIF(S!B1:S!B3, ">5")', None),
        )
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == 2

    def test_countif_text_cells_do_not_raise_on_numeric_criteria(self) -> None:
        graph = _make_graph(
            _make_node("S!B1", None, 10),
            _make_node("S!B2", None, "text"),
            _make_node("S!B3", None, 20),
            _make_node("S!A1", '=COUNTIF(S!B1:S!B3, ">5")', None),
        )
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == 2

    def test_index_still_ignores_unused_error_cells(self) -> None:
        """INDEX does not evaluate unused cells in the lookup range."""
        graph = _make_graph(
            _make_node("S!B1", None, 10),
            _make_node("S!B2", "=1/0", None),
            _make_node("S!B3", None, 30),
            _make_node("S!A1", "=INDEX(S!B1:S!B3, 3)", None),
        )
        results = evaluate_targets(graph, ["S!A1"])
        assert results["S!A1"] == 30
