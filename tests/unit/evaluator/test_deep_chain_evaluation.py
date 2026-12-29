from __future__ import annotations

import warnings
from pathlib import Path
from typing import Any, cast

import fastpyxl
import pytest

from excel_grapher import DependencyGraph, Node, create_dependency_graph
from excel_grapher.core.address_keys import parse_address
from excel_grapher.evaluator.evaluator import FormulaEvaluator
from excel_grapher.evaluator.types import XlError
from excel_grapher.grapher.formula_shapes import warm_formula_shapes
from excel_grapher.runtime.cache import CircularReferenceWarning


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


def _make_chain_graph(length: int) -> DependencyGraph:
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", None, 1))
    for i in range(2, length + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=S!A{i - 1}+1", None))
    return graph


def test_deep_chain_workbook_reproduction(tmp_path: Path) -> None:
    workbook_path = tmp_path / "deep.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = 1
    for i in range(2, 252):
        ws[f"A{i}"] = f"=A{i - 1}+1"
    wb.save(workbook_path)

    graph = create_dependency_graph(workbook_path, ["S!A251"], max_depth=300)
    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate("S!A251") == 251


def test_nested_if_chain_leaves_room_for_formula_frames() -> None:
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", None, 1))
    for i in range(2, 101):
        expr = "IF(TRUE," * 9 + f"S!A{i - 1}" + ",0)" * 9
        graph.add_node(_make_node(f"S!A{i}", "=" + expr, None))

    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate("S!A100") == 1


@pytest.mark.parametrize("trigger", ["S!A1", "S!A2"])
def test_callback_can_evaluate_another_chain_at_depth_limit(trigger: str) -> None:
    graph = _make_chain_graph(3)
    graph.add_node(_make_node("S!B1", "=2", None))
    graph.add_node(_make_node("S!B2", "=S!B1+1", None))
    graph.add_node(_make_node("S!B3", "=S!B2+1", None))
    results = []

    def callback(address: str, _value: object) -> None:
        assert ev._call_stack_set == set(ev._call_stack)
        if address == trigger:
            results.append(ev.evaluate("S!B3"))

    with FormulaEvaluator(graph, max_call_depth=2, on_cell_evaluated=callback) as ev:
        assert ev.evaluate("S!A3") == 3
        assert results == [4]


def test_nested_callback_trampoline_isolates_warning_index() -> None:
    graph = DependencyGraph()
    graph.add_node(_make_node("S!C1", "=S!C1", None))
    graph.add_node(_make_node("S!L1", None, 5))
    graph.add_node(_make_node("S!L2", None, 9))
    graph.add_node(_make_node("S!A1", "=S!C1+S!L1+S!C1", None))
    observed_inner_index: list[int] = []

    def callback(address: str, _value: object) -> None:
        assert ev._call_stack_set == set(ev._call_stack)
        if address == "S!L1":
            assert ev.evaluate("S!L2") == 9
        elif address == "S!L2":
            observed_inner_index.append(ev._warning_index)

    with FormulaEvaluator(graph, on_cell_evaluated=callback) as ev:
        with pytest.warns(CircularReferenceWarning):
            assert ev.evaluate("S!C1") == 0
        with pytest.warns(CircularReferenceWarning) as caught:
            assert ev.evaluate("S!A1") == 5
        assert len(caught) == 2
        assert observed_inner_index == [0]


def test_failed_callback_evaluation_can_retry_while_outer_chain_is_suspended() -> None:
    graph = _make_chain_graph(7)
    graph.add_node(_make_node("S!B3", "=S!B3+S!B2", None))
    graph.add_node(_make_node("S!B2", "=S!B1", None))
    graph.add_node(_make_node("S!B1", "=S!Z1", None))
    attempts = []

    def callback(address: str, _value: object) -> None:
        if address == "S!A2":
            for _ in range(2):
                with pytest.warns(CircularReferenceWarning), pytest.raises(KeyError, match="S!Z1"):
                    ev.evaluate("S!B3")
                attempts.append(address)

    with FormulaEvaluator(graph, max_call_depth=2, on_cell_evaluated=callback) as ev:
        assert ev.evaluate("S!A7") == 7
        assert attempts == ["S!A2", "S!A2"]


@pytest.mark.parametrize("cached", [False, True])
def test_replay_preserves_warning_count_for_distinct_reads(cached: bool) -> None:
    graph = _make_chain_graph(10)
    graph.add_node(_make_node("S!B1", "=S!B1", None))
    ref = "S!B1" if cached else "S!C1"
    graph.add_node(_make_node("S!C1", f"={ref}+S!A10+{ref}", None))

    with FormulaEvaluator(graph, max_call_depth=2) as ev:
        if cached:
            with pytest.warns(CircularReferenceWarning):
                assert ev.evaluate("S!B1") == 0
        with pytest.warns(CircularReferenceWarning) as caught:
            assert ev.evaluate("S!C1") == 10
        assert len(caught) == 2
        if not cached:
            with pytest.warns(CircularReferenceWarning) as repeated:
                assert ev.evaluate("S!C1") == 10
            assert len(repeated) == 1


def test_very_deep_chain_evaluates_with_bounded_call_stack() -> None:
    length = 2000
    graph = _make_chain_graph(length)
    max_observed_depth = 0
    evaluated: list[str] = []

    def track(address: str, _value: object) -> None:
        nonlocal max_observed_depth
        max_observed_depth = max(max_observed_depth, len(ev._call_stack))
        evaluated.append(address)

    with FormulaEvaluator(graph, on_cell_evaluated=track) as ev:
        result = ev.evaluate(f"S!A{length}")

    assert result == length
    assert max_observed_depth <= ev.max_call_depth
    assert evaluated == [f"S!A{i}" for i in range(1, length + 1)]


def test_deep_chain_with_warm_formula_shapes() -> None:
    length = 400
    graph = _make_chain_graph(length)
    graph.formula_shapes = warm_formula_shapes(graph)

    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate(f"S!A{length}") == length


def test_deep_chain_with_iferror_does_not_swallow_unwind() -> None:
    length = 300
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", None, 1))
    for i in range(2, length + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=IFERROR(S!A{i - 1}+1, -999)", None))

    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate(f"S!A{length}") == length


def test_deep_chain_with_iferror_fallback_still_handles_xl_error() -> None:
    length = 120
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", "=1/0", None))
    graph.add_node(_make_node("S!A2", "=IFERROR(S!A1, 10)", None))
    for i in range(3, length + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=IFERROR(S!A{i - 1}+1, -999)", None))

    with FormulaEvaluator(graph, max_call_depth=10) as ev:
        assert ev.evaluate(f"S!A{length}") == 10 + (length - 2)


def test_deep_chain_through_lazy_sum_range() -> None:
    length = 300
    graph = DependencyGraph()
    graph.add_node(_make_node(f"S!A{length}", None, 1))
    for i in range(length - 1, 1, -1):
        graph.add_node(_make_node(f"S!A{i}", f"=S!A{i + 1}+1", None))
    graph.add_node(_make_node("S!A1", f"=SUM(S!A2:S!A{length})", None))

    with FormulaEvaluator(graph) as ev:
        expected = (length - 1) * length // 2
        assert ev.evaluate("S!A1") == expected


def test_deep_chain_direct_evaluate_cell_entry() -> None:
    length = 300
    graph = _make_chain_graph(length)
    with FormulaEvaluator(graph) as ev:
        assert ev._evaluate_cell(f"S!A{length}") == length


def test_deep_cycle_matches_unbounded_cycle_semantics_and_warns_on_re_eval() -> None:
    """Cycle back to an intermediate suspended ancestor matches recursive parity."""
    graph = DependencyGraph()
    # A20 -> A19 -> ... -> A10 -> ... -> A1 -> A10
    graph.add_node(_make_node("S!A1", "=S!A10+1", None))
    for i in range(2, 21):
        graph.add_node(_make_node(f"S!A{i}", f"=S!A{i - 1}+1", None))

    with warnings.catch_warnings(record=True) as baseline_warnings:
        warnings.simplefilter("always")
        with FormulaEvaluator(graph, max_call_depth=100) as baseline:
            expected_first = baseline.evaluate("S!A20")
            expected_second = baseline.evaluate("S!A20")

    with warnings.catch_warnings(record=True) as bounded_warnings:
        warnings.simplefilter("always")
        with FormulaEvaluator(graph, max_call_depth=4) as bounded:
            actual_first = bounded.evaluate("S!A20")
            actual_second = bounded.evaluate("S!A20")

    assert actual_first == expected_first == 20
    assert actual_second == expected_second == 20
    assert len(bounded_warnings) == len(baseline_warnings) == 2
    assert all(w.category is CircularReferenceWarning for w in bounded_warnings)


def test_deep_iterative_cycle_converges_across_unwinds() -> None:
    length = 60
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", f"=(S!A{length}+1)/2", None))
    for i in range(2, length + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=(S!A{i - 1}+1)/2", None))

    with FormulaEvaluator(
        graph,
        iterate_enabled=True,
        iterate_count=100,
        iterate_delta=1e-6,
        max_call_depth=8,
    ) as ev:
        result = ev.evaluate(f"S!A{length}")

    assert abs(float(cast(Any, result)) - 1.0) <= 1e-4


@pytest.mark.parametrize("eager", [True, False])
def test_deep_chain_incremental_invalidation_and_overrides(eager: bool) -> None:
    length = 300
    graph = _make_chain_graph(length)

    with FormulaEvaluator(graph, eager_invalidation=eager, max_call_depth=16) as ev:
        assert ev.evaluate(f"S!A{length}") == length
        assert ev.evaluate(f"S!A{length}", overrides={"S!A1": 10}) == length + 9
        assert ev.evaluate(f"S!A{length}") == length

        graph.set_node_value("S!A1", 5)
        assert ev.evaluate(f"S!A{length}") == length + 4


def test_deep_chain_error_cleanup_leaves_evaluator_usable() -> None:
    length = 60
    graph = DependencyGraph()
    graph.add_node(_make_node("S!B1", None, 42))
    graph.add_node(_make_node("S!A1", "=S!Z999+1", None))
    for i in range(2, length + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=S!A{i - 1}+1", None))

    with FormulaEvaluator(graph, max_call_depth=8) as ev:
        with pytest.raises(KeyError, match="S!Z999"):
            ev.evaluate(f"S!A{length}")
        assert ev._call_stack == []
        assert ev._call_stack_set == set()
        assert ev._suspended_stack == []
        assert ev._suspended_set == set()
        assert not ev._trampoline_active
        assert ev.evaluate("S!B1") == 42


def test_max_call_depth_validation_and_depth_one() -> None:
    graph = _make_chain_graph(25)
    with pytest.raises(ValueError, match="max_call_depth"):
        FormulaEvaluator(graph, max_call_depth=0)

    with FormulaEvaluator(graph, max_call_depth=1) as ev:
        assert ev.evaluate("S!A25") == 25


def test_deep_chain_propagates_xl_error_sentinel() -> None:
    length = 80
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", "=1/0", None))
    for i in range(2, length + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=S!A{i - 1}+1", None))

    with FormulaEvaluator(graph, max_call_depth=10) as ev:
        assert ev.evaluate(f"S!A{length}") == XlError.DIV


def test_deep_branching_dag_evaluates_each_cell_once() -> None:
    fib_len = 70
    lin_len = 200
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", None, 1))
    graph.add_node(_make_node("S!A2", None, 1))
    for i in range(3, fib_len + 1):
        graph.add_node(_make_node(f"S!A{i}", f"=S!A{i - 1}+S!A{i - 2}", None))
    graph.add_node(_make_node("S!B1", None, 1))
    for i in range(2, lin_len + 1):
        graph.add_node(_make_node(f"S!B{i}", f"=S!B{i - 1}+1", None))
    graph.add_node(_make_node("S!C1", f"=S!A{fib_len}+S!B{lin_len}", None))

    evaluated: list[str] = []
    with FormulaEvaluator(
        graph,
        max_call_depth=12,
        on_cell_evaluated=lambda addr, _val: evaluated.append(addr),
    ) as ev:
        result = ev.evaluate("S!C1")

    a, b = 1, 1
    for _ in range(3, fib_len + 1):
        a, b = b, a + b
    assert result == b + lin_len
    assert len(evaluated) == len(set(evaluated)) == fib_len + lin_len + 1


def test_deep_chain_preserves_1x1_range_and_offset_semantics_across_unwind() -> None:
    length = 60
    graph = _make_chain_graph(length)
    graph.add_node(_make_node("S!B1", None, 100))
    graph.add_node(_make_node(f"S!B{length + 1}", None, 777))
    graph.add_node(_make_node("S!C1", f"=OFFSET(S!B1, S!A{length}, 0)", None))
    graph.add_node(_make_node("S!C2", f"=INDEX((S!A{length}:S!A{length}<>0), 1)", None))

    with FormulaEvaluator(graph, max_call_depth=8) as ev:
        assert ev.evaluate("S!C1") == 777
        assert ev.evaluate("S!C2") is True
        assert not ev._preserve_1x1_ranges


def test_python_frame_depth_does_not_grow_with_chain_length() -> None:
    import sys

    def _frame_depth() -> int:
        depth = 0
        frame = sys._getframe(1)
        while frame is not None:
            depth += 1
            frame = frame.f_back
        return depth

    def _peak_frames(length: int) -> int:
        graph = _make_chain_graph(length)
        peak = 0

        def track(_addr: str, _val: object) -> None:
            nonlocal peak
            peak = max(peak, _frame_depth())

        with FormulaEvaluator(graph, max_call_depth=16, on_cell_evaluated=track) as ev:
            assert ev.evaluate(f"S!A{length}") == length
        return peak

    peak_short = _peak_frames(64)
    peak_long = _peak_frames(640)
    assert peak_long == peak_short
