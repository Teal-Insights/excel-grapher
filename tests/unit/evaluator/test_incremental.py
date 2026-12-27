"""Tests for incremental computation and cache invalidation."""

from collections.abc import Iterator
from datetime import date, datetime
from unittest.mock import patch

import pytest

import excel_grapher.evaluator.evaluator as evaluator_module
from excel_grapher import DependencyGraph, Node
from excel_grapher.core.address_keys import parse_address
from excel_grapher.core.types import ExcelRange
from excel_grapher.evaluator.evaluator import FormulaEvaluator
from excel_grapher.grapher.formula_shapes import warm_formula_shapes
from excel_grapher.grapher.node import NodeKey


def _make_node(address: str, formula: str | None, value: object) -> Node:
    """Helper to create a Node from a sheet-qualified address."""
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
    """Helper to create a DependencyGraph from nodes."""
    graph = DependencyGraph()
    for node in nodes:
        graph.add_node(node)
    return graph


# --- durable leaf update via graph.set_node_value ---


def test_graph_set_node_value_updates_node() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
    )
    graph.set_node_value("S!A1", 20)
    node = graph.get_node("S!A1")
    assert node is not None
    assert node.value == 20


def test_reevaluation_after_graph_set_node_value_uses_new_value() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
    )
    graph.add_edge("S!B1", "S!A1")

    with FormulaEvaluator(graph) as ev:
        result1 = ev.evaluate(["S!B1"])
        assert result1["S!B1"] == 20.0

        graph.set_node_value("S!A1", 5)
        result2 = ev.evaluate(["S!B1"])
        assert result2["S!B1"] == 10.0


def test_graph_set_node_value_dependents_re_evaluate() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
        _make_node("S!C1", "=S!B1+1", None),
    )
    graph.add_edge("S!B1", "S!A1")
    graph.add_edge("S!C1", "S!B1")

    with FormulaEvaluator(graph) as ev:
        first = ev.evaluate(["S!C1"])
        assert first["S!C1"] == 21.0

        graph.set_node_value("S!A1", 20)
        second = ev.evaluate(["S!C1"])
        assert second["S!C1"] == 41.0


def test_graph_set_node_value_does_not_affect_unrelated_cells() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!A2", None, 5),
        _make_node("S!B1", "=S!A1*2", None),
        _make_node("S!B2", "=S!A2*3", None),
    )
    graph.add_edge("S!B1", "S!A1")
    graph.add_edge("S!B2", "S!A2")

    with FormulaEvaluator(graph) as ev:
        first = ev.evaluate(["S!B1", "S!B2"])
        assert first == {"S!B1": 20.0, "S!B2": 15.0}

        graph.set_node_value("S!A1", 20)
        second = ev.evaluate(["S!B1", "S!B2"])
        assert second == {"S!B1": 40.0, "S!B2": 15.0}


@pytest.mark.parametrize("eager", [True, False])
def test_overrides_shadow_durable_values_without_replacing_cached_results(eager: bool) -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!A2", None, 3),
        _make_node("S!B1", "=SUM(S!A1:A2)", None),
        _make_node("S!C1", "=S!B1*2", None),
    )
    graph.set_node_value("S!A1", 5)
    seen: list[tuple[str, object]] = []

    def record(key: str, value: object) -> None:
        node = graph.get_node("S!A1")
        assert node is not None and node.value == 5
        seen.append((key, value))

    ev = FormulaEvaluator(graph, eager_invalidation=eager, on_cell_evaluated=record)
    assert ev.evaluate("S!C1") == 16
    seen.clear()
    assert ev.evaluate(["S!C1", "S!A1"], overrides={"'S'!$a$1": 7, "S!A2": None}) == {
        "S!C1": 14,
        "S!A1": 7,
    }
    assert seen == [("S!A1", 7), ("S!A2", None), ("S!B1", 7), ("S!C1", 14)]
    node = graph.get_node("S!A1")
    assert node is not None and node.value == 5
    seen.clear()
    assert ev.evaluate("S!C1") == 16
    assert not seen
    ev.on_cell_evaluated = None
    graph.set_node_value("S!A1", 9)
    assert ev.evaluate("S!C1") == 24


def test_overrides_isolate_branch_dependencies_with_warm_shapes() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, True),
        _make_node("S!A2", None, 10),
        _make_node("S!A3", None, 20),
        _make_node("S!B1", "=IF(S!A1,S!A2,S!A3)", None),
    )
    graph.formula_shapes = warm_formula_shapes(graph)
    ev = FormulaEvaluator(graph)
    assert ev.evaluate("S!B1") == 10
    assert ev.evaluate("S!B1", overrides={"S!A1": False}) == 20
    graph.set_node_value("S!A2", 11)
    assert ev.evaluate("S!B1") == 11


def test_overrides_do_not_leak_after_failed_evaluation() -> None:
    graph = _make_graph(_make_node("S!A1", None, 10), _make_node("S!B1", "=S!A1*2", None))
    ev = FormulaEvaluator(graph, auto_detect_changes=False)
    with pytest.raises(KeyError, match="S!Z1"):
        ev.evaluate(["S!B1", "S!Z1"], overrides={"S!A1": 4})
    assert ev.evaluate("S!B1") == 20
    assert ev.evaluate("S!B1", overrides={"S!A1": 0}) == 0
    assert ev.evaluate("S!B1") == 20


def test_iterative_evaluation_keeps_overrides_across_cache_clears() -> None:
    graph = _make_graph(_make_node("S!A1", None, 2), _make_node("S!B1", "=S!B1+S!A1", None))
    ev = FormulaEvaluator(graph, iterate_enabled=True, iterate_count=2)
    assert ev.evaluate("S!B1", overrides={"S!A1": 5}) == 10
    assert ev.evaluate("S!B1") == 4


def test_overrides_validate_all_inputs_before_evaluation() -> None:
    literal = _make_node("S!B1", "=1+1", None)
    literal.is_leaf = True
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!A2", None, None),
        literal,
        _make_node("S!C1", "=S!A1*2", None),
    )
    seen: list[str] = []
    ev = FormulaEvaluator(
        graph, blank_ranges=("S!A2",), on_cell_evaluated=lambda key, _: seen.append(key)
    )
    with pytest.raises(KeyError, match="S!Z1"):
        ev.evaluate("S!A1", overrides={"S!A1": 3, "S!Z1": 4})
    for key in ("S!B1", "S!C1", "S!A2"):
        with pytest.raises(ValueError, match=key):
            ev.evaluate("S!A1", overrides={key: 4})
    with pytest.raises(ValueError, match="S!A1"):
        ev.evaluate("S!A1", overrides={"S!A1": 3, "S!$A$1": 4})
    with pytest.raises(TypeError, match="S!A1"):
        invalid = {"S!A1": ExcelRange("S", 1, 2, 1, 2)}
        ev.evaluate("S!A1", overrides=invalid)  # ty: ignore[no-matching-overload]
    assert not seen


def test_overrides_reuse_compiled_shapes() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
        _make_node("S!B2", "=S!A1*3", None),
    )
    graph.formula_shapes = warm_formula_shapes(graph)
    ev = FormulaEvaluator(graph)
    walked: list[str] = []
    original = FormulaEvaluator._evaluate_ast

    def tracking(self: FormulaEvaluator, node: object) -> object:
        walked.append(type(node).__name__)
        return original(self, node)

    with patch.object(FormulaEvaluator, "_evaluate_ast", tracking):
        assert ev.evaluate("S!B1") == 20
        assert "BinaryOpNode" not in walked
        walked.clear()
        assert ev.evaluate("S!B1", overrides={"S!A1": 4}) == 8
        assert "BinaryOpNode" not in walked
        walked.clear()
        assert ev.evaluate("S!B2", overrides={"S!A1": 4}) == 12
        assert "BinaryOpNode" not in walked


def test_overrides_reuse_unaffected_cached_cells() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!A2", None, 5),
        _make_node("S!B1", "=S!A1*2", None),
        _make_node("S!B2", "=S!A2*3", None),
    )
    seen: list[str] = []
    ev = FormulaEvaluator(graph, on_cell_evaluated=lambda key, _: seen.append(key))
    assert ev.evaluate(["S!B1", "S!B2"]) == {"S!B1": 20, "S!B2": 15}
    seen.clear()
    assert ev.evaluate(["S!B1", "S!B2"], overrides={"S!A1": 4}) == {"S!B1": 8, "S!B2": 15}
    assert "S!B1" in seen
    assert "S!A1" in seen
    assert "S!B2" not in seen
    assert "S!A2" not in seen
    seen.clear()
    assert ev.evaluate(["S!B1", "S!B2"]) == {"S!B1": 20, "S!B2": 15}
    assert not seen


def test_overrides_see_durable_leaf_updates_for_unshadowed_inputs() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!A2", None, 5),
        _make_node("S!B1", "=S!A1+S!A2", None),
    )
    ev = FormulaEvaluator(graph)
    assert ev.evaluate("S!B1") == 15
    graph.set_node_value("S!A2", 7)
    assert ev.evaluate("S!B1", overrides={"S!A1": 1}) == 8
    assert ev.evaluate("S!B1") == 17


def test_overrides_do_not_mutate_baseline_ast_cache_stats() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
    )
    formula = graph._get_internal_node("S!B1")
    assert formula is not None
    nf = formula.normalized_formula
    assert isinstance(nf, str) and nf.strip()
    formula.formula_ast = None
    formula._unparseable_formula = nf
    ev = FormulaEvaluator(graph)
    parse_calls = {"count": 0}
    original_parse = evaluator_module.parse

    def counting_parse(text: str):
        parse_calls["count"] += 1
        return original_parse(text)

    with patch.object(evaluator_module, "parse", counting_parse):
        assert ev.evaluate("S!B1") == 20
        misses_after_baseline = ev.ast_cache_info()
        assert parse_calls["count"] == 1
        assert ev.evaluate("S!B1", overrides={"S!A1": 3}) == 6
        assert ev.ast_cache_info() == misses_after_baseline
        assert parse_calls["count"] == 1


def test_overrides_accept_date_and_datetime_leaves() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, datetime(2020, 1, 2)),
        _make_node("S!B1", "=S!A1", None),
    )
    ev = FormulaEvaluator(graph)
    stamp = datetime(2021, 6, 7, 8, 9, 10)
    assert ev.evaluate("S!A1", overrides={"S!A1": stamp}) == stamp
    day = date(2022, 3, 4)
    assert ev.evaluate("S!A1", overrides={"S!A1": day}) == day
    node = graph.get_node("S!A1")
    assert node is not None and node.value == datetime(2020, 1, 2)
    assert ev.evaluate("S!B1") == datetime(2020, 1, 2)


def test_overrides_accept_numpy_scalars() -> None:
    np = pytest.importorskip("numpy")
    graph = _make_graph(
        _make_node("S!A1", None, 3),
        _make_node("S!B1", "=S!A1*2", None),
        _make_node("S!C1", "=IF(S!A1,1,0)", None),
    )
    ev = FormulaEvaluator(graph)
    assert ev.evaluate("S!B1", overrides={"S!A1": np.int64(4)}) == 8
    assert ev.evaluate("S!C1", overrides={"S!A1": np.bool_(False)}) == 0
    with pytest.raises(TypeError, match="S!A1"):
        ev.evaluate("S!B1", overrides={"S!A1": np.array([1, 2])})


# --- auto_detect_changes tests ---


def test_auto_detect_changes_false_ignores_durable_leaf_update() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
    )
    graph.add_edge("S!B1", "S!A1")

    with FormulaEvaluator(graph, auto_detect_changes=False) as ev:
        result1 = ev.evaluate(["S!B1"])
        assert result1["S!B1"] == 20.0

        graph.set_node_value("S!A1", 5)

        result2 = ev.evaluate(["S!B1"])
        assert result2["S!B1"] == 20.0


# --- eager_invalidation tests ---


def test_lazy_invalidation_detects_changes_in_evaluation_path() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 10),
        _make_node("S!B1", "=S!A1*2", None),
    )
    graph.add_edge("S!B1", "S!A1")

    with FormulaEvaluator(graph, auto_detect_changes=True, eager_invalidation=False) as ev:
        result1 = ev.evaluate(["S!B1"])
        assert result1["S!B1"] == 20.0

        graph.set_node_value("S!A1", 5)

        result2 = ev.evaluate(["S!B1"])
        assert result2["S!B1"] == 10.0


# --- eager leaf-scan skipping (GitHub #816) ---


def _graph_with_unused_leaves(
    *, n_unused_leaves: int, n_targets: int
) -> tuple[DependencyGraph, list[str]]:
    """Formulas in column B depend only on S!A1; unused leaves live in column C."""
    graph = DependencyGraph()
    graph.add_node(_make_node("S!A1", None, 1))
    for i in range(n_unused_leaves):
        graph.add_node(_make_node(f"S!C{i + 1}", None, i))
    targets: list[str] = []
    for i in range(n_targets):
        row = i + 1
        addr = f"S!B{row}"
        graph.add_node(_make_node(addr, "=S!A1", None))
        graph.add_edge(addr, "S!A1")
        targets.append(addr)
    return graph, targets


def test_eager_evaluate_does_not_lookup_unused_leaves(monkeypatch: pytest.MonkeyPatch) -> None:
    graph, targets = _graph_with_unused_leaves(n_unused_leaves=200, n_targets=10)
    unused = {f"S!C{i + 1}" for i in range(200)}
    looked_up: list[str] = []
    original = graph.get_node

    def counting_get_node(key: NodeKey):
        looked_up.append(str(key))
        return original(key)

    monkeypatch.setattr(graph, "get_node", counting_get_node)

    with FormulaEvaluator(graph, auto_detect_changes=True, eager_invalidation=True) as ev:
        for addr in targets:
            assert ev.evaluate(addr) == 1

    assert unused.isdisjoint(looked_up)


def test_repeated_eager_evaluate_does_not_rescan_leaves_until_set_node_value(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph, targets = _graph_with_unused_leaves(n_unused_leaves=50, n_targets=5)
    scans = {"leaf_keys": 0, "leaf_node_items": 0}
    original_leaf_keys = graph.leaf_keys
    original_items = graph.leaf_node_items

    def counting_leaf_keys() -> list[NodeKey]:
        scans["leaf_keys"] += 1
        return original_leaf_keys()

    def counting_items() -> Iterator[tuple[NodeKey, Node]]:
        scans["leaf_node_items"] += 1
        yield from original_items()

    monkeypatch.setattr(graph, "leaf_keys", counting_leaf_keys)
    monkeypatch.setattr(graph, "leaf_node_items", counting_items)

    with FormulaEvaluator(graph, auto_detect_changes=True, eager_invalidation=True) as ev:
        for addr in targets:
            ev.evaluate(addr)
        assert scans["leaf_keys"] == 0
        assert scans["leaf_node_items"] == 0

        graph.set_node_value("S!A1", 9)
        assert ev.evaluate(targets[0]) == 9
        assert scans["leaf_keys"] + scans["leaf_node_items"] == 1

        ev.evaluate(targets[1])
        assert scans["leaf_keys"] + scans["leaf_node_items"] == 1


def test_lazy_evaluate_still_sees_set_node_value_without_full_leaf_scan(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph, targets = _graph_with_unused_leaves(n_unused_leaves=50, n_targets=2)
    scans = {"leaf_keys": 0, "leaf_node_items": 0}
    original_leaf_keys = graph.leaf_keys
    original_items = graph.leaf_node_items

    def counting_leaf_keys() -> list[NodeKey]:
        scans["leaf_keys"] += 1
        return original_leaf_keys()

    def counting_items() -> Iterator[tuple[NodeKey, Node]]:
        scans["leaf_node_items"] += 1
        yield from original_items()

    monkeypatch.setattr(graph, "leaf_keys", counting_leaf_keys)
    monkeypatch.setattr(graph, "leaf_node_items", counting_items)

    with FormulaEvaluator(graph, auto_detect_changes=True, eager_invalidation=False) as ev:
        assert ev.evaluate(targets[0]) == 1
        graph.set_node_value("S!A1", 4)
        assert ev.evaluate(targets[0]) == 4
        assert scans["leaf_keys"] == 0
        assert scans["leaf_node_items"] == 0


def test_set_node_value_triggers_eager_rescan_even_for_unchanged_value(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph, targets = _graph_with_unused_leaves(n_unused_leaves=20, n_targets=2)
    scans = {"leaf_node_items": 0}
    original_items = graph.leaf_node_items

    def counting_items() -> Iterator[tuple[NodeKey, Node]]:
        scans["leaf_node_items"] += 1
        yield from original_items()

    monkeypatch.setattr(graph, "leaf_node_items", counting_items)

    with FormulaEvaluator(graph, auto_detect_changes=True, eager_invalidation=True) as ev:
        assert ev.evaluate(targets[0]) == 1
        assert scans["leaf_node_items"] == 0
        graph.set_node_value("S!A1", 1)
        assert ev.evaluate(targets[0]) == 1
        assert scans["leaf_node_items"] == 1
        graph.set_node_value("S!A1", 1)
        assert ev.evaluate(targets[0]) == 1
        assert scans["leaf_node_items"] == 2
