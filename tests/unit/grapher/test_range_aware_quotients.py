"""Parity, edge-case, and op-count tests for range-aware sheet/series quotients (#1181)."""

from __future__ import annotations

from dataclasses import dataclass

import pytest

from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.grapher.guard import CellRef as GuardCellRef
from excel_grapher.grapher.guard import Compare, Literal
from excel_grapher.grapher.node import Node, copy_node
from excel_grapher.grapher.series_graph import to_series_graph
from excel_grapher.grapher.sheet_graph import to_sheet_graph


@dataclass(frozen=True, slots=True)
class _FakeSeries:
    series_id: str
    direction: str = "internal"
    layout: str = "series"
    cells: tuple[str, ...] = ()


@dataclass
class _FakeOccupancy:
    order: tuple[str, ...]
    address_to_id: dict[str, str]
    series: dict[str, _FakeSeries]

    def series_id_for(self, address: str) -> str | None:
        return self.address_to_id.get(address)

    def get(self, series_id: str) -> _FakeSeries:
        return self.series[series_id]


def _leaf(sheet: str, col: str, row: int, value: object = 0) -> Node:
    return Node(sheet=sheet, column=col, row=row, value=value, is_leaf=True)


def _formula(sheet: str, col: str, row: int, formula: str) -> Node:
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


def _build_overlap_and_disjoint_graph() -> tuple[DependencyGraph, _FakeOccupancy]:
    """Graph covering disjoint ranges, sparse/empty ranges, overlaps, and guard merges."""
    g = DependencyGraph(sheet_order=["Data", "Other", "Calc"])
    addr_to_series: dict[str, str] = {}
    series_cells: dict[str, list[str]] = {
        "data_low": [],
        "data_high": [],
        "other_s": [],
        "calc_disjoint": [],
        "calc_overlap": [],
    }

    # Data!A1:A10 — omit A6 (sparse hole inside range), leave A10 unbound.
    for row in range(1, 11):
        if row == 6:
            continue
        g.add_node(_leaf("Data", "A", row, row))
        key = f"Data!A{row}"
        if row <= 5:
            addr_to_series[key] = "data_low"
            series_cells["data_low"].append(key)
        elif row <= 9:
            addr_to_series[key] = "data_high"
            series_cells["data_high"].append(key)

    # Data!B1:B5 — all materialized, split across data_low and data_high.
    for row in range(1, 6):
        g.add_node(_leaf("Data", "B", row, row * 10))
        key = f"Data!B{row}"
        sid = "data_low" if row <= 2 else "data_high"
        addr_to_series[key] = sid
        series_cells[sid].append(key)

    # Other!A1:A4
    for row in range(1, 5):
        g.add_node(_leaf("Other", "A", row, row))
        key = f"Other!A{row}"
        addr_to_series[key] = "other_s"
        series_cells["other_s"].append(key)

    g1 = Compare(left=GuardCellRef(key="Other!A1"), op="=", right=Literal(1))
    g2 = Compare(left=GuardCellRef(key="Other!A2"), op="=", right=Literal(1))

    # Calc!A1: disjoint ranges (one unguarded, one guarded, one empty Data!Z1:Z5) + direct + dangling
    g.add_node(_formula("Calc", "A", 1, "=SUM(Data!A1:A5)+IF(Other!A1=1,SUM(Data!B1:B5),0)"))
    g.add_range_edge("Calc!A1", "Data!A1:A5")
    g.add_range_edge("Calc!A1", "Data!B1:B5", guard=g1)
    g.add_range_edge("Calc!A1", "Data!Z1:Z5")  # 0 materialized members -> no 0-count edge
    g.add_edge("Calc!A1", "Other!A1")
    g.add_edge("Calc!A1", "Missing!A1")  # dangling endpoint
    addr_to_series["Calc!A1"] = "calc_disjoint"
    series_cells["calc_disjoint"].append("Calc!A1")

    # Calc!A2: overlapping ranges — guarded A1:A5 + unguarded A3:A8 (A6 absent -> 7 unique cells)
    g.add_node(_formula("Calc", "A", 2, "=IF(Other!A1=1,SUM(Data!A1:A5),0)+SUM(Data!A3:A8)"))
    g.add_range_edge("Calc!A2", "Data!A1:A5", guard=g1)
    g.add_range_edge("Calc!A2", "Data!A3:A8")
    addr_to_series["Calc!A2"] = "calc_overlap"
    series_cells["calc_overlap"].append("Calc!A2")

    # Calc!A3: overlapping ranges — both guarded (g1 + g2 -> merged guard stays guarded)
    g.add_node(
        _formula(
            "Calc", "A", 3, "=IF(Other!A1=1,SUM(Data!A1:A4),0)+IF(Other!A2=1,SUM(Data!A3:A7),0)"
        )
    )
    g.add_range_edge("Calc!A3", "Data!A1:A4", guard=g1)
    g.add_range_edge("Calc!A3", "Data!A3:A7", guard=g2)
    addr_to_series["Calc!A3"] = "calc_overlap"
    series_cells["calc_overlap"].append("Calc!A3")

    # Calc!A4: direct unguarded A3 inside guarded range A1:A5 -> A3 becomes unguarded
    g.add_node(_formula("Calc", "A", 4, "=IF(Other!A1=1,SUM(Data!A1:A5),0)+Data!A3"))
    g.add_range_edge("Calc!A4", "Data!A1:A5", guard=g1)
    g.add_edge("Calc!A4", "Data!A3")
    addr_to_series["Calc!A4"] = "calc_overlap"
    series_cells["calc_overlap"].append("Calc!A4")

    # Calc!A5: direct guarded A3 inside unguarded range A1:A5 -> all 5 unguarded
    g.add_node(_formula("Calc", "A", 5, "=SUM(Data!A1:A5)+IF(Other!A1=1,Data!A3,0)"))
    g.add_range_edge("Calc!A5", "Data!A1:A5")
    g.add_edge("Calc!A5", "Data!A3", guard=g1)
    addr_to_series["Calc!A5"] = "calc_overlap"
    series_cells["calc_overlap"].append("Calc!A5")

    # Calc!A6: intra-sheet range referencing Calc!A1:A5 (tests include_self_loops)
    g.add_node(_formula("Calc", "A", 6, "=SUM(A1:A5)"))
    g.add_range_edge("Calc!A6", "Calc!A1:A5", guard=g2)
    addr_to_series["Calc!A6"] = "calc_disjoint"
    series_cells["calc_disjoint"].append("Calc!A6")

    occupancy = _FakeOccupancy(
        order=("data_low", "data_high", "other_s", "calc_disjoint", "calc_overlap"),
        address_to_id=addr_to_series,
        series={
            sid: _FakeSeries(
                sid,
                direction="input" if sid.startswith(("data_", "other_")) else "internal",
                cells=tuple(cells),
            )
            for sid, cells in series_cells.items()
        },
    )
    return g, occupancy


@pytest.mark.parametrize("rebuild", [False, True])
@pytest.mark.parametrize("include_self_loops", [False, True])
def test_to_sheet_graph_range_parity_with_expanded_baseline(
    rebuild: bool,
    include_self_loops: bool,
) -> None:
    graph, _occupancy = _build_overlap_and_disjoint_graph()
    if rebuild:
        graph.rebuild_adjacency()
    baseline = _materialize_expanded_baseline(graph)

    actual = to_sheet_graph(graph, include_self_loops=include_self_loops)
    expected = to_sheet_graph(baseline, include_self_loops=include_self_loops)

    assert actual == expected


@pytest.mark.parametrize("rebuild", [False, True])
@pytest.mark.parametrize("include_self_loops", [False, True])
def test_to_series_graph_range_parity_with_expanded_baseline(
    rebuild: bool,
    include_self_loops: bool,
) -> None:
    graph, occupancy = _build_overlap_and_disjoint_graph()
    if rebuild:
        graph.rebuild_adjacency()
    baseline = _materialize_expanded_baseline(graph)

    actual = to_series_graph(graph, occupancy, include_self_loops=include_self_loops)
    expected = to_series_graph(baseline, occupancy, include_self_loops=include_self_loops)

    assert actual == expected


def test_to_sheet_graph_skips_empty_range_without_zero_count_edge() -> None:
    g = DependencyGraph(sheet_order=["EmptySheet", "Calc"])
    g.add_node(_leaf("EmptySheet", "Z", 99, 1))
    g.add_node(_formula("Calc", "A", 1, "=SUM(EmptySheet!A1:A10)"))
    g.add_range_edge("Calc!A1", "EmptySheet!A1:A10")
    g.rebuild_adjacency()

    sg = to_sheet_graph(g)
    assert sg.edges == ()


def test_to_sheet_graph_avoids_repeated_range_scans_and_get_dependencies(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    for r in range(1, 101):
        g.add_node(_leaf("Data", "A", r, r))
        g.add_node(_leaf("Data", "B", r, r * 2))
    g.add_node(_leaf("Calc", "Z", 1, 1))
    guard = Compare(left=GuardCellRef(key="Calc!Z1"), op="=", right=Literal(1))

    for r in range(1, 201):
        g.add_node(
            _formula("Calc", "A", r, "=SUMIF(Data!$A$1:$A$100, Calc!$Z$1, Data!$B$1:$B$100)")
        )
        g.add_range_edge(f"Calc!A{r}", "Data!A1:A100")
        g.add_range_edge(f"Calc!A{r}", "Data!B1:B100", guard=guard)
        g.add_edge(f"Calc!A{r}", "Calc!Z1")
    g.rebuild_adjacency()

    dep_calls = 0
    member_calls = 0
    orig_get_deps = DependencyGraph.get_dependencies
    orig_range_members = DependencyGraph.range_members

    def spy_get_deps(self, key):
        nonlocal dep_calls
        dep_calls += 1
        return orig_get_deps(self, key)

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "get_dependencies", spy_get_deps)
    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sg = to_sheet_graph(g)
    assert dep_calls == 0
    assert member_calls == 2  # Once per distinct Data range, not 200 * 2 = 400!
    assert len(sg.edges) == 1
    assert sg.edges[0].source == "Calc"
    assert sg.edges[0].target == "Data"
    assert sg.edges[0].edge_count == 200 * 200
    assert sg.edges[0].guarded_count == 200 * 100


def test_to_sheet_graph_skips_intra_sheet_range_members_when_no_self_loops(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    g = DependencyGraph(sheet_order=["Calc"])
    for r in range(1, 51):
        g.add_node(_leaf("Calc", "A", r, r))
    for r in range(1, 51):
        g.add_node(_formula("Calc", "B", r, "=SUM(A1:A50)"))
        g.add_range_edge(f"Calc!B{r}", "Calc!A1:A50")
    g.rebuild_adjacency()

    member_calls = 0
    orig_range_members = DependencyGraph.range_members

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sg = to_sheet_graph(g, include_self_loops=False)
    assert sg.edges == ()
    assert member_calls == 0


def test_to_series_graph_avoids_repeated_range_scans_and_get_dependencies(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    addr_to_series: dict[str, str] = {}
    s_cells: dict[str, list[str]] = {"s1": [], "s2": [], "s3": [], "calc": []}

    for r in range(1, 101):
        g.add_node(_leaf("Data", "A", r, r))
        g.add_node(_leaf("Data", "B", r, r * 2))
        if r <= 40:
            addr_to_series[f"Data!A{r}"] = "s1"
            s_cells["s1"].append(f"Data!A{r}")
        elif r <= 80:
            addr_to_series[f"Data!A{r}"] = "s2"
            s_cells["s2"].append(f"Data!A{r}")
        # Rows 81..100 in col A intentionally unbound.
        addr_to_series[f"Data!B{r}"] = "s3"
        s_cells["s3"].append(f"Data!B{r}")

    guard = Compare(left=GuardCellRef(key="Data!A1"), op=">", right=Literal(0))
    for r in range(1, 201):
        g.add_node(
            _formula("Calc", "A", r, "=SUM(Data!$A$1:$A$100)+IF(Data!A1>0,SUM(Data!$B$1:$B$100),0)")
        )
        g.add_range_edge(f"Calc!A{r}", "Data!A1:A100")
        g.add_range_edge(f"Calc!A{r}", "Data!B1:B100", guard=guard)
        addr_to_series[f"Calc!A{r}"] = "calc"
        s_cells["calc"].append(f"Calc!A{r}")
    g.rebuild_adjacency()

    occupancy = _FakeOccupancy(
        order=("s1", "s2", "s3", "calc"),
        address_to_id=addr_to_series,
        series={sid: _FakeSeries(sid, cells=tuple(cells)) for sid, cells in s_cells.items()},
    )

    dep_calls = 0
    member_calls = 0
    orig_get_deps = DependencyGraph.get_dependencies
    orig_range_members = DependencyGraph.range_members

    def spy_get_deps(self, key):
        nonlocal dep_calls
        dep_calls += 1
        return orig_get_deps(self, key)

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "get_dependencies", spy_get_deps)
    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sg = to_series_graph(g, occupancy)
    assert dep_calls == 0
    assert member_calls == 2
    by_pair = {(e.source, e.target): (e.edge_count, e.guarded_count) for e in sg.edges}
    assert by_pair == {
        ("calc", "s1"): (200 * 40, 0),
        ("calc", "s2"): (200 * 40, 0),
        ("calc", "s3"): (200 * 100, 200 * 100),
    }


def test_quotients_parity_when_many_ranges_trigger_disjoint_check_cap() -> None:
    """Cells exceeding the pairwise disjointness comparison cap still match baseline."""
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    addr_to_series: dict[str, str] = {}
    data_cells: list[str] = []
    # 100 disjoint 2-cell ranges -> 100*99/2 = 4950 > 4096 cap.
    for i in range(100):
        r1 = i * 2 + 1
        r2 = r1 + 1
        g.add_node(_leaf("Data", "A", r1, r1))
        g.add_node(_leaf("Data", "A", r2, r2))
        addr_to_series[f"Data!A{r1}"] = "data"
        addr_to_series[f"Data!A{r2}"] = "data"
        data_cells.extend([f"Data!A{r1}", f"Data!A{r2}"])

    g.add_node(_formula("Calc", "A", 1, "=SUM(...)"))
    addr_to_series["Calc!A1"] = "calc"
    for i in range(100):
        r1 = i * 2 + 1
        r2 = r1 + 1
        g.add_range_edge("Calc!A1", f"Data!A{r1}:A{r2}")
    g.rebuild_adjacency()

    occupancy = _FakeOccupancy(
        order=("data", "calc"),
        address_to_id=addr_to_series,
        series={
            "data": _FakeSeries("data", direction="input", cells=tuple(data_cells)),
            "calc": _FakeSeries("calc", cells=("Calc!A1",)),
        },
    )
    baseline = _materialize_expanded_baseline(g)
    assert to_sheet_graph(g) == to_sheet_graph(baseline)
    assert to_series_graph(g, occupancy) == to_series_graph(baseline, occupancy)


def test_quotients_shared_range_scale_benchmark(monkeypatch: pytest.MonkeyPatch) -> None:
    """500 consumers x two 500-cell shared ranges (500k logical edges) scans each range once."""
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    addr_to_series: dict[str, str] = {}
    s_cells: dict[str, list[str]] = {"keys": [], "vals": [], "calc": []}
    for r in range(1, 501):
        g.add_node(_leaf("Data", "A", r, r))
        g.add_node(_leaf("Data", "B", r, r * 10))
        addr_to_series[f"Data!A{r}"] = "keys"
        addr_to_series[f"Data!B{r}"] = "vals"
        s_cells["keys"].append(f"Data!A{r}")
        s_cells["vals"].append(f"Data!B{r}")
    for r in range(1, 501):
        g.add_node(_formula("Calc", "A", r, "=SUMIF(Data!$A$1:$A$500, 1, Data!$B$1:$B$500)"))
        g.add_range_edge(f"Calc!A{r}", "Data!A1:A500")
        g.add_range_edge(f"Calc!A{r}", "Data!B1:B500")
        addr_to_series[f"Calc!A{r}"] = "calc"
        s_cells["calc"].append(f"Calc!A{r}")
    g.rebuild_adjacency()

    occupancy = _FakeOccupancy(
        order=("keys", "vals", "calc"),
        address_to_id=addr_to_series,
        series={sid: _FakeSeries(sid, cells=tuple(cells)) for sid, cells in s_cells.items()},
    )

    member_calls = 0
    orig_range_members = DependencyGraph.range_members

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    sheet_g = to_sheet_graph(g)
    assert sheet_g.edges[0].edge_count == 500_000
    assert member_calls == 2

    member_calls = 0
    series_g = to_series_graph(g, occupancy)
    by_pair = {(e.source, e.target): e.edge_count for e in series_g.edges}
    assert by_pair == {("calc", "keys"): 250_000, ("calc", "vals"): 250_000}
    assert member_calls == 2


def test_quotients_measure_disjoint_fast_path_eligibility_on_mixed_graph(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """In a 100-formula graph with 98 disjoint and 2 overlapping cells, only 2 hit fallback."""
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    addr_to_series: dict[str, str] = {}
    s_cells: dict[str, list[str]] = {"a": [], "b": [], "calc": []}
    for r in range(1, 51):
        g.add_node(_leaf("Data", "A", r, r))
        g.add_node(_leaf("Data", "B", r, r))
        addr_to_series[f"Data!A{r}"] = "a"
        addr_to_series[f"Data!B{r}"] = "b"
        s_cells["a"].append(f"Data!A{r}")
        s_cells["b"].append(f"Data!B{r}")

    for r in range(1, 101):
        g.add_node(_formula("Calc", "A", r, "=SUM(Data!$A$1:$A$50)+SUM(Data!$B$1:$B$50)"))
        g.add_range_edge(f"Calc!A{r}", "Data!A1:A50")
        g.add_range_edge(f"Calc!A{r}", "Data!B1:B50")
        if r == 1:
            # Direct edge inside Data!A1:A50 -> triggers overlap fallback for Calc!A1 only.
            g.add_edge("Calc!A1", "Data!A10")
        elif r == 2:
            # Overlapping range Data!A25:A50 -> triggers overlap fallback for Calc!A2 only.
            g.add_range_edge("Calc!A2", "Data!A25:A50")
        addr_to_series[f"Calc!A{r}"] = "calc"
        s_cells["calc"].append(f"Calc!A{r}")
    g.rebuild_adjacency()

    occupancy = _FakeOccupancy(
        order=("a", "b", "calc"),
        address_to_id=addr_to_series,
        series={sid: _FakeSeries(sid, cells=tuple(cells)) for sid, cells in s_cells.items()},
    )
    baseline = _materialize_expanded_baseline(g)

    fallback_cells: list[str] = []
    orig_get_deps = DependencyGraph.get_dependencies

    def spy_get_deps(self, key):
        fallback_cells.append(key)
        return orig_get_deps(self, key)

    monkeypatch.setattr(DependencyGraph, "get_dependencies", spy_get_deps)

    sheet_actual = to_sheet_graph(g)
    assert sorted(fallback_cells) == ["Calc!A1", "Calc!A2"]

    fallback_cells.clear()
    series_actual = to_series_graph(g, occupancy)
    assert sorted(fallback_cells) == ["Calc!A1", "Calc!A2"]

    # Disable spy before computing expanded baseline (which uses direct edges).
    monkeypatch.undo()
    assert sheet_actual == to_sheet_graph(baseline)
    assert series_actual == to_series_graph(baseline, occupancy)
