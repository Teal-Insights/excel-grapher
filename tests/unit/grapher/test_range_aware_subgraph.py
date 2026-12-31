"""Parity, regression, and op-count tests for range-aware subgraph slicing (#1181)."""

from __future__ import annotations

import pytest

from excel_grapher.core.address_keys import RangeKey
from excel_grapher.grapher import (
    select_path_induced_subgraph,
    select_shortest_path_subgraph,
)
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.grapher.guard import CellRef as GuardCellRef
from excel_grapher.grapher.guard import Compare, Literal
from excel_grapher.grapher.node import Node, copy_node
from excel_grapher.grapher.subgraph import _induced_dependency_subgraph


def _leaf(key: str, value: object = 0) -> Node:
    sheet, addr = key.split("!")
    col = "".join(ch for ch in addr if ch.isalpha())
    row = int("".join(ch for ch in addr if ch.isdigit()))
    return Node(sheet=sheet, column=col, row=row, value=value, is_leaf=True)


def _formula(key: str, formula: str) -> Node:
    sheet, addr = key.split("!")
    col = "".join(ch for ch in addr if ch.isalpha())
    row = int("".join(ch for ch in addr if ch.isdigit()))
    return Node(
        sheet=sheet,
        column=col,
        row=row,
        formula=formula,
        normalized_formula=formula,
        is_leaf=False,
    )


def _materialize_expanded_baseline(graph: DependencyGraph) -> DependencyGraph:
    """Build a pure direct-edge copy with identical logical edges and attributes."""
    expanded = DependencyGraph(sheet_order=list(graph.sheet_order) if graph.sheet_order else None)
    for key in graph:
        node = graph._get_internal_node(key)
        if node is not None:
            expanded.add_node(copy_node(node))
    for src in graph:
        for dep in graph.get_dependencies(src):
            attrs = graph.get_edge_attrs(src, dep)
            expanded.add_edge(src, dep, guard=attrs.guard, provenance=attrs.provenance)
    expanded.rebuild_adjacency()
    return expanded


def _assert_logical_graph_parity(actual: DependencyGraph, expected: DependencyGraph) -> None:
    """Assert identical node sets, logical dependencies, and merged edge attributes."""
    assert set(actual) == set(expected)
    for key in sorted(expected):
        assert actual.get_dependencies(key) == expected.get_dependencies(key)
        assert actual.get_dependents(key) == expected.get_dependents(key)
        for dep in sorted(expected.get_dependencies(key)):
            assert actual.get_edge_attrs(key, dep) == expected.get_edge_attrs(key, dep)


def _build_four_case_regression_graph(*, rebuild: bool) -> DependencyGraph:
    """B1 = C1 + D1; C1 = SUM(A1:A3); D1 = SUM(A1:A3)."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_formula("S!B1", "=C1+D1"))
    g.add_node(_formula("S!C1", "=SUM(A1:A3)"))
    g.add_node(_formula("S!D1", "=SUM(A1:A3)"))
    for r in range(1, 4):
        g.add_node(_leaf(f"S!A{r}", r))
    g.add_edge("S!B1", "S!C1")
    g.add_edge("S!B1", "S!D1")
    g.add_range_edge("S!C1", "S!A1:A3")
    g.add_range_edge("S!D1", "S!A1:A3")
    if rebuild:
        g.rebuild_adjacency()
    return g


@pytest.mark.parametrize("rebuild", [False, True])
@pytest.mark.parametrize(
    ("source_key", "target_key", "directed", "expected_nodes"),
    [
        ("S!B1", "S!A1", True, {"S!B1", "S!C1", "S!D1", "S!A1"}),
        ("S!A1", "S!A2", False, {"S!A1", "S!A2", "S!C1", "S!D1"}),
        ("S!C1", "S!D1", False, {"S!C1", "S!D1", "S!B1", "S!A1", "S!A2", "S!A3"}),
        ("S!A1", "S!B1", False, {"S!A1", "S!C1", "S!D1", "S!B1"}),
    ],
)
def test_shortest_path_four_regression_cases_and_baseline_parity(
    rebuild: bool,
    source_key: str,
    target_key: str,
    directed: bool,
    expected_nodes: set[str],
) -> None:
    g = _build_four_case_regression_graph(rebuild=rebuild)
    baseline = _materialize_expanded_baseline(g)

    actual = select_shortest_path_subgraph(
        g, source_key=source_key, target_key=target_key, directed=directed
    )
    expected = select_shortest_path_subgraph(
        baseline, source_key=source_key, target_key=target_key, directed=directed
    )

    assert set(actual) == expected_nodes
    _assert_logical_graph_parity(actual, expected)


@pytest.mark.parametrize("rebuild", [False, True])
def test_shortest_path_shorter_direct_path_isolates_range_parent(rebuild: bool) -> None:
    """When dist[m] < d + 1 via a direct path, range-parent must NOT attach to m."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_formula("S!S1", "=A1+C1"))
    g.add_node(_formula("S!C1", "=SUM(A1:A3)"))
    g.add_node(_formula("S!D1", "=SUM(A1:A3)"))
    g.add_node(_formula("S!A1", "=T1"))
    g.add_node(_formula("S!A2", "=T1"))
    g.add_node(_leaf("S!A3", 3))
    g.add_node(_leaf("S!T1", 99))

    g.add_edge("S!S1", "S!A1")
    g.add_edge("S!S1", "S!C1")
    g.add_range_edge("S!C1", "S!A1:A3")
    g.add_range_edge("S!D1", "S!A1:A3")
    g.add_edge("S!A1", "S!T1")
    g.add_edge("S!A2", "S!T1")
    if rebuild:
        g.rebuild_adjacency()
    baseline = _materialize_expanded_baseline(g)

    # Forward directed: S1 -> A1 is 1 hop; C1 -> A1:A3 is 2 hops so C1 must be excluded.
    sub_a1 = select_shortest_path_subgraph(g, source_key="S!S1", target_key="S!A1", directed=True)
    assert set(sub_a1) == {"S!S1", "S!A1"}
    _assert_logical_graph_parity(
        sub_a1,
        select_shortest_path_subgraph(
            baseline, source_key="S!S1", target_key="S!A1", directed=True
        ),
    )

    # Forward directed: S1 -> T1 is 2 hops (S1 -> A1 -> T1); C1 -> A2 -> T1 is 3 hops.
    sub_t1 = select_shortest_path_subgraph(g, source_key="S!S1", target_key="S!T1", directed=True)
    assert set(sub_t1) == {"S!S1", "S!A1", "S!T1"}
    _assert_logical_graph_parity(
        sub_t1,
        select_shortest_path_subgraph(
            baseline, source_key="S!S1", target_key="S!T1", directed=True
        ),
    )

    # Forward directed: S1 -> A2 is 2 hops via C1 -> A1:A3.
    sub_a2 = select_shortest_path_subgraph(g, source_key="S!S1", target_key="S!A2", directed=True)
    assert set(sub_a2) == {"S!S1", "S!C1", "S!A2"}
    _assert_logical_graph_parity(
        sub_a2,
        select_shortest_path_subgraph(
            baseline, source_key="S!S1", target_key="S!A2", directed=True
        ),
    )

    # Reverse undirected: S1 -> C1 is 1 hop; A1 -> A1:A3 <- C1 is 2 hops so A1 must be excluded.
    sub_c1 = select_shortest_path_subgraph(g, source_key="S!S1", target_key="S!C1", directed=False)
    assert set(sub_c1) == {"S!S1", "S!C1"}
    _assert_logical_graph_parity(
        sub_c1,
        select_shortest_path_subgraph(
            baseline, source_key="S!S1", target_key="S!C1", directed=False
        ),
    )

    # Reverse undirected: S1 -> D1 is 2 hops via A1 -> A1:A3 <- D1 (C1 cannot reach D1 in 1 hop).
    sub_d1 = select_shortest_path_subgraph(g, source_key="S!S1", target_key="S!D1", directed=False)
    assert set(sub_d1) == {"S!S1", "S!A1", "S!D1"}
    _assert_logical_graph_parity(
        sub_d1,
        select_shortest_path_subgraph(
            baseline, source_key="S!S1", target_key="S!D1", directed=False
        ),
    )


def test_shortest_path_avoids_repeated_range_scans_for_equal_distance_consumers(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """50 equal-distance consumers sharing A1:A200 scan range_members once in BFS."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_formula("S!R1", "=SUM(...)"))
    g.add_node(_leaf("S!T1", 1))
    for r in range(1, 201):
        if r == 1:
            g.add_node(_formula("S!A1", "=T1"))
            g.add_edge("S!A1", "S!T1")
        else:
            g.add_node(_leaf(f"S!A{r}", r))
    for r in range(1, 51):
        g.add_node(_formula(f"S!C{r}", "=SUM(A1:A200)"))
        g.add_edge("S!R1", f"S!C{r}")
        g.add_range_edge(f"S!C{r}", "S!A1:A200")
    g.rebuild_adjacency()

    dep_calls = 0
    rdep_calls = 0
    member_calls = 0
    orig_get_deps = DependencyGraph.get_dependencies
    orig_get_dependents = DependencyGraph.get_dependents
    orig_range_members = DependencyGraph.range_members

    def spy_get_deps(self, key):
        nonlocal dep_calls
        dep_calls += 1
        return orig_get_deps(self, key)

    def spy_get_dependents(self, key):
        nonlocal rdep_calls
        rdep_calls += 1
        return orig_get_dependents(self, key)

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "get_dependencies", spy_get_deps)
    monkeypatch.setattr(DependencyGraph, "get_dependents", spy_get_dependents)
    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sub = select_shortest_path_subgraph(g, source_key="S!R1", target_key="S!T1", directed=True)

    assert dep_calls == 0
    assert rdep_calls == 0
    # Once in BFS + once in _induced_dependency_subgraph (not 50+ times!).
    assert member_calls <= 2
    expected_nodes = {"S!R1", "S!A1", "S!T1"} | {f"S!C{r}" for r in range(1, 51)}
    assert set(sub) == expected_nodes


def test_shortest_path_undirected_reverse_avoids_repeated_range_dependent_scans(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """50 equal-distance members of A1:A50 scan get_range_dependents once."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_formula("S!S1", "=..."))
    g.add_node(_formula("S!D1", "=..."))
    for r in range(1, 51):
        g.add_node(_leaf(f"S!A{r}", r))
        g.add_edge("S!S1", f"S!A{r}")
    for r in range(1, 31):
        g.add_node(_formula(f"S!C{r}", "=SUM(A1:A50)"))
        g.add_range_edge(f"S!C{r}", "S!A1:A50")
        g.add_edge("S!D1", f"S!C{r}")
    g.rebuild_adjacency()

    range_dep_calls = 0
    orig_get_range_dependents = DependencyGraph.get_range_dependents

    def spy_get_range_dependents(self, rk):
        nonlocal range_dep_calls
        range_dep_calls += 1
        return orig_get_range_dependents(self, rk)

    monkeypatch.setattr(DependencyGraph, "get_range_dependents", spy_get_range_dependents)

    sub = select_shortest_path_subgraph(g, source_key="S!S1", target_key="S!D1", directed=False)
    assert range_dep_calls == 1
    assert "S!S1" in sub and "S!D1" in sub
    assert all(f"S!C{r}" in sub for r in range(1, 31))
    assert all(f"S!A{r}" in sub for r in range(1, 51))


@pytest.mark.parametrize("rebuild", [False, True])
@pytest.mark.parametrize("include_endpoints", [True, False])
def test_path_induced_subgraph_range_overlap_and_limits_parity(
    rebuild: bool,
    include_endpoints: bool,
) -> None:
    """Overlapping direct+range and range+range edges match baseline and don't double-count paths."""
    g = DependencyGraph(sheet_order=["S", "Dead"])
    g.add_node(_formula("S!P1", "=M1+M2+SUM(Dead!A1:A20)"))
    g.add_node(_formula("S!M1", "=SUM(A1:A4)+SUM(A2:A5)+A3"))
    g.add_node(_formula("S!M2", "=SUM(A3:A5)"))
    for r in range(1, 6):
        if r == 3:
            g.add_node(_formula("S!A3", "=T1"))
            g.add_edge("S!A3", "S!T1")
        else:
            g.add_node(_leaf(f"S!A{r}", r))
    g.add_node(_leaf("S!T1", 7))
    for r in range(1, 21):
        g.add_node(_leaf(f"Dead!A{r}", r))

    g.add_edge("S!P1", "S!M1")
    g.add_edge("S!P1", "S!M2")
    g.add_range_edge("S!P1", "Dead!A1:A20")
    g.add_range_edge("S!M1", "S!A1:A4")
    g.add_range_edge("S!M1", "S!A2:A5")
    g.add_edge("S!M1", "S!A3")  # overlaps both ranges!
    g.add_range_edge("S!M2", "S!A3:A5")
    if rebuild:
        g.rebuild_adjacency()
    baseline = _materialize_expanded_baseline(g)

    # Exactly 2 simple paths: P1->M1->A3->T1 and P1->M2->A3->T1.
    # max_paths=2 MUST succeed (would fail if overlapping direct+range double-counted M1->A3!).
    actual = select_path_induced_subgraph(
        g,
        source_keys=["S!P1"],
        target_keys=["S!T1"],
        max_paths=2,
        max_path_length=3,
        include_endpoints=include_endpoints,
    )
    expected = select_path_induced_subgraph(
        baseline,
        source_keys=["S!P1"],
        target_keys=["S!T1"],
        max_paths=2,
        max_path_length=3,
        include_endpoints=include_endpoints,
    )
    _assert_logical_graph_parity(actual, expected)

    # max_paths=1 must raise, max_path_length=2 must raise.
    with pytest.raises(ValueError, match="max_paths"):
        select_path_induced_subgraph(g, source_keys=["S!P1"], target_keys=["S!T1"], max_paths=1)
    with pytest.raises(ValueError, match="max_path_length"):
        select_path_induced_subgraph(
            g, source_keys=["S!P1"], target_keys=["S!T1"], max_path_length=2
        )


def test_path_induced_subgraph_skips_disjoint_ranges_and_dedups_reverse_ranges(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Disjoint ranges are skipped without range_members; reverse BFS visits each range once."""
    g = DependencyGraph(sheet_order=["S", "Dead"])
    g.add_node(_formula("S!S1", "=M1+SUM(Dead!A1:A500)"))
    g.add_node(_formula("S!M1", "=SUM(A1:A100)"))
    g.add_node(_leaf("S!T1", 1))
    for r in range(1, 101):
        g.add_node(_formula(f"S!A{r}", "=T1"))
        g.add_edge(f"S!A{r}", "S!T1")
    for r in range(1, 501):
        g.add_node(_leaf(f"Dead!A{r}", r))

    g.add_edge("S!S1", "S!M1")
    g.add_range_edge("S!S1", "Dead!A1:A500")
    g.add_range_edge("S!M1", "S!A1:A100")
    g.rebuild_adjacency()

    dep_calls = 0
    rdep_calls = 0
    range_dep_calls = 0
    scanned_ranges: list[RangeKey | str] = []

    orig_get_deps = DependencyGraph.get_dependencies
    orig_get_dependents = DependencyGraph.get_dependents
    orig_get_range_dependents = DependencyGraph.get_range_dependents
    orig_range_members = DependencyGraph.range_members

    def spy_get_deps(self, key):
        nonlocal dep_calls
        dep_calls += 1
        return orig_get_deps(self, key)

    def spy_get_dependents(self, key):
        nonlocal rdep_calls
        rdep_calls += 1
        return orig_get_dependents(self, key)

    def spy_get_range_dependents(self, rk):
        nonlocal range_dep_calls
        range_dep_calls += 1
        return orig_get_range_dependents(self, rk)

    def spy_range_members(self, rk):
        scanned_ranges.append(rk)
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "get_dependencies", spy_get_deps)
    monkeypatch.setattr(DependencyGraph, "get_dependents", spy_get_dependents)
    monkeypatch.setattr(DependencyGraph, "get_range_dependents", spy_get_range_dependents)
    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sub = select_path_induced_subgraph(g, source_keys=["S!S1"], target_keys=["S!T1"])

    assert dep_calls == 0
    assert rdep_calls == 0
    # 100 cells A1..A100 all lie in S!A1:A100 -> reverse reachability queries range dependents ONCE!
    assert range_dep_calls == 1
    assert "Dead!A1" not in sub
    assert set(sub) == {"S!S1", "S!M1", "S!T1"} | {f"S!A{r}" for r in range(1, 101)}
    # S!A1:A100 is fully kept -> compact range edge preserved!
    assert sub.range_edge_count() == 1
    assert sub.get_range_dependencies("S!M1") == frozenset({RangeKey("S!A1:A100")})
    assert scanned_ranges.count(RangeKey("Dead!A1:A500")) == 0


@pytest.mark.parametrize("rebuild", [False, True])
def test_induced_dependency_subgraph_range_preservation_and_direct_metadata_isolation(
    rebuild: bool,
) -> None:
    """Verify full-range preservation, partial materialization, 1-member collapse, and clean direct attrs."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_formula("S!U1", "=SUM(A1:A5)+A1+SUM(B1:B3)+SUM(Z1:Z3)"))
    for r in range(1, 6):
        g.add_node(_leaf(f"S!A{r}", r))
    # B1:B3 has only 1 materialized member (B1).
    g.add_node(_leaf("S!B1", 10))
    # Z1:Z3 has 0 materialized members.

    guard_direct = Compare(left=GuardCellRef(key="S!A5"), op="=", right=Literal(1))
    guard_range = Compare(left=GuardCellRef(key="S!A4"), op="=", right=Literal(1))
    prov_direct = EdgeProvenance(causes=DependencyCause.direct_ref)
    prov_range = EdgeProvenance(causes=DependencyCause.static_range)

    g.add_edge("S!U1", "S!A1", guard=guard_direct, provenance=prov_direct)
    g.add_range_edge("S!U1", "S!A1:A5", guard=None, provenance=prov_range)
    g.add_range_edge("S!U1", "S!B1:B3", guard=guard_range, provenance=prov_range)
    g.add_range_edge("S!U1", "S!Z1:Z3", guard=guard_range, provenance=prov_range)
    if rebuild:
        g.rebuild_adjacency()
    baseline = _materialize_expanded_baseline(g)

    # 1. Full slice: keeps U1, A1..A5, B1.
    full_keep = {"S!U1", "S!A1", "S!A2", "S!A3", "S!A4", "S!A5", "S!B1"}
    sub_full = _induced_dependency_subgraph(g, full_keep)
    _assert_logical_graph_parity(sub_full, _induced_dependency_subgraph(baseline, full_keep))

    # A1:A5 (5 materialized members >= 2) stays compact; B1:B3 (1 materialized member) materializes;
    # Z1:Z3 (0 materialized members) dropped.
    assert sub_full.get_range_dependencies("S!U1") == frozenset({RangeKey("S!A1:A5")})
    assert sub_full.get_range_edge_attrs("S!U1", "S!A1:A5").guard is None
    assert sub_full.get_range_edge_attrs("S!U1", "S!A1:A5").provenance == prov_range

    # Stored direct edge (U1, A1) MUST remain uncontaminated by the overlapping range edge!
    direct_a1 = sub_full.get_direct_edge_attrs("S!U1", "S!A1")
    assert direct_a1.guard == guard_direct
    assert direct_a1.provenance == prov_direct
    # Merged logical edge (U1, A1) merges both!
    merged_a1 = sub_full.get_edge_attrs("S!U1", "S!A1")
    assert merged_a1.guard is None
    assert merged_a1.provenance == EdgeProvenance(
        causes=DependencyCause.direct_ref | DependencyCause.static_range
    )
    # Single-member range B1:B3 materialized as direct edge (U1, B1) with range attrs.
    direct_b1 = sub_full.get_direct_edge_attrs("S!U1", "S!B1")
    assert direct_b1.guard == guard_range
    assert direct_b1.provenance == prov_range

    # 2. Partial slice: keeps U1, A1, A2 (only 2 of 5 materialized members of A1:A5).
    partial_keep = {"S!U1", "S!A1", "S!A2"}
    sub_partial = _induced_dependency_subgraph(g, partial_keep)
    _assert_logical_graph_parity(sub_partial, _induced_dependency_subgraph(baseline, partial_keep))
    assert sub_partial.range_edge_count() == 0
    assert sub_partial.get_direct_dependencies("S!U1") == frozenset({"S!A1", "S!A2"})
    assert sub_partial.get_edge_attrs("S!U1", "S!A1").guard is None
    assert sub_partial.get_edge_attrs("S!U1", "S!A1").provenance == EdgeProvenance(
        causes=DependencyCause.direct_ref | DependencyCause.static_range
    )
    assert sub_partial.get_edge_attrs("S!U1", "S!A2").provenance == prov_range


def test_subgraph_shared_range_scale_benchmark(monkeypatch: pytest.MonkeyPatch) -> None:
    """200 consumers sharing a 500-cell range (100k logical edges) scans range_members O(1) times."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_formula("S!R1", "=SUM(C1:C200)"))
    g.add_node(_leaf("S!T1", 1))
    for r in range(1, 501):
        if r == 1:
            g.add_node(_formula("S!A1", "=T1"))
            g.add_edge("S!A1", "S!T1")
        else:
            g.add_node(_leaf(f"S!A{r}", r))
    for r in range(1, 201):
        g.add_node(_formula(f"S!C{r}", "=SUM(A1:A500)"))
        g.add_range_edge(f"S!C{r}", "S!A1:A500")
    g.add_range_edge("S!R1", "S!C1:C200")
    g.rebuild_adjacency()

    member_calls = 0
    orig_range_members = DependencyGraph.range_members

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sub = select_shortest_path_subgraph(g, source_key="S!R1", target_key="S!T1", directed=True)
    # 2 distinct ranges (C1:C200 and A1:A500): at most 1 BFS scan + 1 induced-slice scan each.
    assert member_calls <= 4
    assert len(sub) == 203  # R1, C1..C200, A1, T1
    # C1:C200 is fully kept -> compact range edge preserved; A1:A500 is partial (only A1 kept).
    assert sub.get_range_dependencies("S!R1") == frozenset({RangeKey("S!C1:C200")})
    assert sub.get_range_dependencies("S!C1") == frozenset()
    assert sub.get_direct_dependencies("S!C1") == frozenset({"S!A1"})


@pytest.mark.parametrize("rebuild", [False, True])
def test_overlapping_compact_and_partial_guarded_ranges_preserve_exact_guard_order(
    rebuild: bool,
) -> None:
    """Mixed compact + partial overlapping guarded ranges keep exact structural guard parity."""
    g = DependencyGraph(sheet_order=["S"])
    g.add_node(_leaf("S!X1", 1))
    g.add_node(_leaf("S!Y1", 1))
    g.add_node(_leaf("S!Z1", 1))
    g.add_node(_leaf("S!W1", 1))
    g.add_node(_formula("S!U1", "=SUM(A1:A2)+SUM(A1:A3)"))
    for r in range(1, 5):
        g.add_node(_leaf(f"S!A{r}", r))
    # Add target T1 fed by A1 and A2 so public slicing APIs retain {U1, A1, A2, T1}
    # (making A1:A2 a full slice and A1:A3 a partial slice).
    g.add_node(_leaf("S!T1", 0))
    g.add_node(_formula("S!A1", "=T1"))
    g.add_node(_formula("S!A2", "=T1"))
    g.add_edge("S!A1", "S!T1")
    g.add_edge("S!A2", "S!T1")

    gx = Compare(left=GuardCellRef(key="S!X1"), op="=", right=Literal(1))
    gy = Compare(left=GuardCellRef(key="S!Y1"), op="=", right=Literal(1))
    gz = Compare(left=GuardCellRef(key="S!Z1"), op="=", right=Literal(1))
    gw = Compare(left=GuardCellRef(key="S!W1"), op="=", right=Literal(1))

    g.add_range_edge("S!U1", "S!A1:A2", guard=gx)
    g.add_range_edge("S!U1", "S!A1:A3", guard=gy)
    if rebuild:
        g.rebuild_adjacency()
    baseline = _materialize_expanded_baseline(g)

    # 1. Both public slicing APIs must match baseline structural guard OR(X1, Y1).
    sp_actual = select_shortest_path_subgraph(g, source_key="S!U1", target_key="S!T1")
    sp_expected = select_shortest_path_subgraph(baseline, source_key="S!U1", target_key="S!T1")
    assert set(sp_actual) == {"S!U1", "S!A1", "S!A2", "S!T1"}
    _assert_logical_graph_parity(sp_actual, sp_expected)
    assert sp_actual.get_edge_attrs("S!U1", "S!A1").guard == g.get_edge_attrs("S!U1", "S!A1").guard

    pi_actual = select_path_induced_subgraph(g, source_keys=["S!U1"], target_keys=["S!T1"])
    pi_expected = select_path_induced_subgraph(baseline, source_keys=["S!U1"], target_keys=["S!T1"])
    _assert_logical_graph_parity(pi_actual, pi_expected)
    assert pi_actual.get_edge_attrs("S!U1", "S!A1").guard == g.get_edge_attrs("S!U1", "S!A1").guard

    # 2. Full slice keeping A1..A3 preserves BOTH compact ranges and exact OR(X1, Y1).
    full_keep = {"S!U1", "S!A1", "S!A2", "S!A3"}
    sub_full = _induced_dependency_subgraph(g, full_keep)
    _assert_logical_graph_parity(sub_full, _induced_dependency_subgraph(baseline, full_keep))
    assert sub_full.get_range_dependencies("S!U1") == frozenset(
        {RangeKey("S!A1:A2"), RangeKey("S!A1:A3")}
    )

    # 3. Direct guard + mixed compact/partial + transitive overlap:
    # R1 = A1:A2 (gx, full), R2 = A2:A3 (gy, full), R3 = A3:A4 (gz, partial keeping A3),
    # plus direct edge (U2, A2) with gw.
    g2 = DependencyGraph(sheet_order=["S"])
    g2.add_node(_formula("S!U2", "=A2+SUM(A1:A2)+SUM(A2:A3)+SUM(A3:A4)"))
    for r in range(1, 5):
        g2.add_node(_leaf(f"S!A{r}", r))
    g2.add_edge("S!U2", "S!A2", guard=gw)
    g2.add_range_edge("S!U2", "S!A1:A2", guard=gx)
    g2.add_range_edge("S!U2", "S!A2:A3", guard=gy)
    g2.add_range_edge("S!U2", "S!A3:A4", guard=gz)
    if rebuild:
        g2.rebuild_adjacency()
    b2 = _materialize_expanded_baseline(g2)
    keep_trans = {"S!U2", "S!A1", "S!A2", "S!A3"}
    sub_trans = _induced_dependency_subgraph(g2, keep_trans)
    _assert_logical_graph_parity(sub_trans, _induced_dependency_subgraph(b2, keep_trans))


def test_collect_path_nodes_does_not_cache_quadratic_per_consumer_neighbors() -> None:
    """Path enumeration over shared ranges keeps retained memory linear, not O(consumers * |R|)."""
    import tracemalloc

    def _run_case(n: int) -> tuple[set[str], int]:
        # Cyclic graph: C1..Cn form a cycle and every Ci reads shared range A1:An;
        # each Aj feeds back into C1 (so A1..An are all in can_reach_target!),
        # while only C1 -> T1 is a valid simple path to T1 (max_paths=1).
        g = DependencyGraph(sheet_order=["S"])
        g.add_node(_leaf("S!T1", 1))
        for i in range(1, n + 1):
            g.add_node(_formula(f"S!A{i}", "=C1"))
            g.add_edge(f"S!A{i}", "S!C1")
        for i in range(1, n + 1):
            nxt = (i % n) + 1
            g.add_node(_formula(f"S!C{i}", f"=C{nxt}+SUM(A1:A{n})"))
            g.add_edge(f"S!C{i}", f"S!C{nxt}")
            g.add_range_edge(f"S!C{i}", f"S!A1:A{n}")
        g.add_edge("S!C1", "S!T1")
        g.rebuild_adjacency()
        # Warm spatial index before measuring path enumeration memory.
        _ = g.range_members(f"S!A1:A{n}")
        _ = g.ranges_containing("S!A1")

        tracemalloc.start()
        try:
            sub = select_path_induced_subgraph(
                g,
                source_keys=["S!C1"],
                target_keys=["S!T1"],
                max_paths=1,
            )
            _cur, peak = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()
        return set(sub), peak

    nodes_small, peak_small = _run_case(100)
    nodes_large, peak_large = _run_case(400)

    assert nodes_small == {"S!C1", "S!T1"}
    assert nodes_large == {"S!C1", "S!T1"}
    # A quadratic per-consumer cache grows ~16x from n=100 to n=400 (>1.5MB peak at n=400);
    # lazy shared-range iteration stays linear (~4x, well under 6x).
    assert peak_large < peak_small * 6, (
        f"path enumeration memory scaled super-linearly: "
        f"peak(100)={peak_small}, peak(400)={peak_large}"
    )
