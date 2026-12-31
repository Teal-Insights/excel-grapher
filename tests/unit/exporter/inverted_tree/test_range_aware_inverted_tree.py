"""Parity, regression, and op-count tests for range-aware inverted-tree helpers (#1181)."""

from __future__ import annotations

from typing import Literal

import pytest

from excel_grapher.core.address_keys import CanonicalAddress, RangeKey, as_canonical
from excel_grapher.exporter.inverted_tree.access import (
    indirect_target_addresses,
    offset_target_addresses,
)
from excel_grapher.exporter.inverted_tree.catalog import BoundSeries, KeyPoint, Statement
from excel_grapher.exporter.inverted_tree.deps import (
    _offset_provenance_captured,
    assert_subgraph_bound,
)
from excel_grapher.exporter.inverted_tree.errors import InvertedTreeExportError
from excel_grapher.exporter.inverted_tree.labels import _cell_is_closed_in_graph
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.grapher.node import Node
from tests.unit.exporter.inverted_tree.helpers import make_catalog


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


def _series(
    series_id: str,
    cells: tuple[str, ...],
    *,
    direction: Literal["input", "internal", "output", "constant"] = "internal",
    raw: dict[str, object] | None = None,
) -> BoundSeries:
    cell_tuple = tuple(as_canonical(cell) for cell in cells)
    domain = tuple(KeyPoint((("TIME_PERIOD", 2020 + idx),)) for idx in range(len(cell_tuple)))
    return BoundSeries(
        series_id=series_id,
        layout="series",
        direction=direction,
        cells=cell_tuple,
        key_fields=("TIME_PERIOD",),
        dtype="float",
        compute_name=None,
        raw=raw or {},
        domain=domain,
        statements=(Statement(series_id, series_id, None, 0, len(cell_tuple), cell_tuple, domain),),
    )


def _catalog_of(*items: BoundSeries):
    return make_catalog(
        series={item.series_id: item for item in items},
        order=tuple(item.series_id for item in items),
        address_to_id={cell: item.series_id for item in items for cell in item.cells},
    )


# ---------------------------------------------------------------------------
# 1. access.py: indirect_target_addresses & offset_target_addresses
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("rebuild", [False, True])
def test_indirect_and_offset_target_addresses_skip_range_expansion(
    rebuild: bool,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Dynamic target queries inspect only direct edges and never expand static ranges."""
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    for r in range(1, 201):
        g.add_node(_leaf("Data", "A", r, r))
    g.add_node(_leaf("Calc", "Z", 1, "Data!A5"))
    g.add_node(_leaf("Calc", "Z", 2, 3))
    g.add_node(_formula("Calc", "A", 1, "=INDIRECT(Z1)+SUM(Data!A1:A200)"))
    g.add_node(_formula("Calc", "A", 2, "=OFFSET(Data!A1,Z2,0)+SUM(Data!A1:A200)"))

    prov_range = EdgeProvenance(causes=DependencyCause.static_range)
    prov_ind = EdgeProvenance(causes=DependencyCause.dynamic_indirect)
    prov_off = EdgeProvenance(causes=DependencyCause.dynamic_offset)

    # Dynamic targets overlap static range Data!A1:A200 to prove direct attrs still match.
    g.add_range_edge("Calc!A1", "Data!A1:A200", provenance=prov_range)
    g.add_edge("Calc!A1", "Calc!Z1", provenance=prov_ind)
    g.add_edge("Calc!A1", "Data!A5", provenance=prov_ind)

    g.add_range_edge("Calc!A2", "Data!A1:A200", provenance=prov_range)
    g.add_edge("Calc!A2", "Calc!Z2", provenance=prov_off)
    g.add_edge("Calc!A2", "Data!A4", provenance=prov_off)
    if rebuild:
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

    ind = indirect_target_addresses(g, as_canonical("Calc!A1"), exclude=(as_canonical("Calc!Z1"),))
    off = offset_target_addresses(g, as_canonical("Calc!A2"), exclude=(as_canonical("Calc!Z2"),))

    assert ind == [as_canonical("Data!A5")]
    assert off == [as_canonical("Data!A4")]
    assert dep_calls == 0
    assert member_calls == 0
    assert g._spatial_index is None


# ---------------------------------------------------------------------------
# 2. deps.py: _offset_provenance_captured
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("rebuild", [False, True])
def test_offset_provenance_captured_handles_direct_and_range_only_without_expansion(
    rebuild: bool,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Returns True on range-only provenance graphs without expanding range cells."""
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    for r in range(1, 51):
        g.add_node(_leaf("Data", "A", r, r))
    # Calc!A1: range-only with provenance (no direct edges!)
    g.add_node(_formula("Calc", "A", 1, "=SUM(Data!A1:A50)"))
    g.add_range_edge(
        "Calc!A1",
        "Data!A1:A50",
        provenance=EdgeProvenance(causes=DependencyCause.static_range),
    )
    # Calc!A2: direct edge with provenance + range edge without provenance
    g.add_node(_formula("Calc", "A", 2, "=Data!A1+SUM(Data!A1:A50)"))
    g.add_edge(
        "Calc!A2",
        "Data!A1",
        provenance=EdgeProvenance(causes=DependencyCause.direct_ref),
    )
    g.add_range_edge("Calc!A2", "Data!A1:A50")
    # Calc!A3: direct + range edges, neither with provenance
    g.add_node(_formula("Calc", "A", 3, "=Data!A1+SUM(Data!A1:A50)"))
    g.add_edge("Calc!A3", "Data!A1")
    g.add_range_edge("Calc!A3", "Data!A1:A50")
    if rebuild:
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

    assert _offset_provenance_captured(g, as_canonical("Calc!A1")) is True
    assert _offset_provenance_captured(g, as_canonical("Calc!A2")) is True
    assert _offset_provenance_captured(g, as_canonical("Calc!A3")) is False
    assert dep_calls == 0
    assert member_calls == 0
    assert g._spatial_index is None


# ---------------------------------------------------------------------------
# 3. deps.py: assert_subgraph_bound
# ---------------------------------------------------------------------------


def test_assert_subgraph_bound_scans_shared_range_once_and_catches_unbound_members(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Shared ranges are checked once across roots; unbound/plain-input formulas still fail closed."""
    g = DependencyGraph(sheet_order=["Data", "Calc"])
    data_cells = tuple(f"Data!A{r}" for r in range(1, 101))
    calc_cells = tuple(f"Calc!A{r}" for r in range(1, 51))
    for r in range(1, 101):
        g.add_node(_formula("Data", "A", r, f"={r}"))
    for r in range(1, 51):
        g.add_node(_formula("Calc", "A", r, "=SUM(Data!$A$1:$A$100)"))
        g.add_range_edge(f"Calc!A{r}", "Data!A1:A100")
    g.rebuild_adjacency()

    # All bound as internal/output -> succeeds and scans Data!A1:A100 once!
    ok_catalog = _catalog_of(
        _series("data", data_cells, direction="internal"),
        _series("calc", calc_cells, direction="output"),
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

    assert_subgraph_bound(catalog=ok_catalog, graph=g, roots=calc_cells)
    assert dep_calls == 0
    assert member_calls == 1

    # Unbound formula inside range fails closed.
    missing_one_catalog = _catalog_of(
        _series("data", data_cells[:-1], direction="internal"),
        _series("calc", calc_cells, direction="output"),
    )
    with pytest.raises(InvertedTreeExportError, match="unbound formula cell Data!A100"):
        assert_subgraph_bound(catalog=missing_one_catalog, graph=g, roots=calc_cells)

    # Plain-input formula inside range fails closed.
    plain_input_catalog = _catalog_of(
        _series("data", data_cells, direction="input"),
        _series("calc", calc_cells, direction="output"),
    )
    with pytest.raises(InvertedTreeExportError, match="not an internal or output series"):
        assert_subgraph_bound(catalog=plain_input_catalog, graph=g, roots=calc_cells)


# ---------------------------------------------------------------------------
# 4. labels.py: _cell_is_closed_in_graph
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("mode", ["staging_dangling", "csr_false_cache"])
def test_cell_is_closed_in_graph_never_caches_failed_range_closures(mode: str) -> None:
    """A failed closure check must never mark a range closed for a subsequent root."""
    g = DependencyGraph(sheet_order=["S"])
    # S!A1:A5 has formula S!A3 depending on missing node S!Z99 (in staging mode)
    # or pre-marked unclosed in closed_cache (in CSR mode).
    for r in range(1, 6):
        if r == 3:
            g.add_node(_formula("S", "A", 3, "=Z99"))
            if mode == "staging_dangling":
                g.add_edge("S!A3", "S!Z99")  # S!Z99 is NOT a node in g!
        else:
            g.add_node(_leaf("S", "A", r, r))
    # Root1 depends on S!A1:A5 and also on missing S!Z88.
    g.add_node(_formula("S", "B", 1, "=SUM(A1:A5)+Z88"))
    g.add_range_edge("S!B1", "S!A1:A5")
    if mode == "staging_dangling":
        g.add_edge("S!B1", "S!Z88")
    # Root2 depends ONLY on S!A1:A5.
    g.add_node(_formula("S", "B", 2, "=SUM(A1:A5)"))
    g.add_range_edge("S!B2", "S!A1:A5")
    if mode == "csr_false_cache":
        g.rebuild_adjacency()

    catalog = _catalog_of(_series("other", ("S!C1",), direction="input"))
    closed_cache: dict[CanonicalAddress, bool] = (
        {as_canonical("S!A3"): False} if mode == "csr_false_cache" else {}
    )
    closed_ranges: set[RangeKey] = set()

    assert (
        _cell_is_closed_in_graph(as_canonical("S!B1"), g, catalog, closed_cache, closed_ranges)
        is False
    )
    assert RangeKey("S!A1:A5") not in closed_ranges
    # Root2 MUST STILL fail because S!A3 is unresolved!
    assert (
        _cell_is_closed_in_graph(as_canonical("S!B2"), g, catalog, closed_cache, closed_ranges)
        is False
    )
    assert RangeKey("S!A1:A5") not in closed_ranges


@pytest.mark.parametrize("rebuild", [False, True])
def test_cell_is_closed_in_graph_caches_successful_range_closure_across_roots(
    rebuild: bool,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """50 label roots sharing a closed 100-cell range scan range_members once."""
    g = DependencyGraph(sheet_order=["Lookup", "Labels"])
    for r in range(1, 101):
        g.add_node(_leaf("Lookup", "A", r, f"lbl_{r}"))
    # Failed root referencing Lookup!A1:A100 + an unclosed direct dep BEFORE the 50 valid roots:
    # Lookup!A1:A100 is not cached on failure, then cached on first success.
    g.add_node(_formula("Labels", "B", 1, "=INDEX(Lookup!A1:A100,1)&Labels!Z1"))
    g.add_range_edge("Labels!B1", "Lookup!A1:A100")
    if rebuild:
        g.add_node(_leaf("Labels", "Z", 1, 0))
        g.add_edge("Labels!B1", "Labels!Z1")
    else:
        g.add_edge("Labels!B1", "Missing!A1")
    for r in range(1, 51):
        g.add_node(_formula("Labels", "A", r, f"=INDEX(Lookup!A1:A100,{r})"))
        g.add_range_edge(f"Labels!A{r}", "Lookup!A1:A100")
    if rebuild:
        g.rebuild_adjacency()

    catalog = _catalog_of(_series("other", ("Lookup!Z1",), direction="input"))
    closed_cache: dict[CanonicalAddress, bool] = (
        {as_canonical("Labels!Z1"): False} if rebuild else {}
    )
    closed_ranges: set[RangeKey] = set()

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

    # Failed root does not cache Lookup!A1:A100.
    assert (
        _cell_is_closed_in_graph(as_canonical("Labels!B1"), g, catalog, closed_cache, closed_ranges)
        is False
    )
    assert RangeKey("Lookup!A1:A100") not in closed_ranges

    member_calls_before_valid = member_calls
    for r in range(1, 51):
        assert (
            _cell_is_closed_in_graph(
                as_canonical(f"Labels!A{r}"), g, catalog, closed_cache, closed_ranges
            )
            is True
        )

    assert dep_calls == 0
    assert RangeKey("Lookup!A1:A100") in closed_ranges
    # Across all 50 valid roots, Lookup!A1:A100 is scanned only ONCE!
    assert member_calls - member_calls_before_valid == 1


def test_cell_is_closed_in_graph_four_arg_signature_still_dedups_within_root(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Omitting optional `closed_ranges` remains supported and still avoids intra-root rescans."""
    g = DependencyGraph(sheet_order=["S"])
    for r in range(1, 21):
        g.add_node(_leaf("S", "A", r, r))
    g.add_node(_formula("S", "B", 1, "=SUM(A1:A20)"))
    g.add_node(_formula("S", "B", 2, "=SUM(A1:A20)"))
    g.add_node(_formula("S", "C", 1, "=B1+B2"))
    g.add_range_edge("S!B1", "S!A1:A20")
    g.add_range_edge("S!B2", "S!A1:A20")
    g.add_edge("S!C1", "S!B1")
    g.add_edge("S!C1", "S!B2")
    g.rebuild_adjacency()

    catalog = _catalog_of(_series("other", ("S!Z1",), direction="input"))
    closed_cache: dict[CanonicalAddress, bool] = {}
    member_calls = 0
    orig_range_members = DependencyGraph.range_members

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    assert _cell_is_closed_in_graph(as_canonical("S!C1"), g, catalog, closed_cache) is True
    assert member_calls == 1


def test_cell_is_closed_in_graph_avoids_range_edge_count_scan_on_staging_graph(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Repeated closure checks on a staging graph must not scan _range_edges via range_edge_count."""
    g = DependencyGraph(sheet_order=["Lookup", "Labels"])
    for r in range(1, 51):
        g.add_node(_leaf("Lookup", "A", r, f"lbl_{r}"))
    for r in range(1, 201):
        g.add_node(_formula("Labels", "A", r, f"=INDEX(Lookup!A1:A50,{((r - 1) % 50) + 1})"))
        g.add_range_edge(f"Labels!A{r}", "Lookup!A1:A50")
    # Intentionally leave `g` in staging mode (no rebuild_adjacency).
    assert g._staging is True

    catalog = _catalog_of(_series("other", ("Lookup!Z1",), direction="input"))
    closed_cache: dict[CanonicalAddress, bool] = {}
    closed_ranges: set[RangeKey] = set()

    count_calls = 0
    member_calls = 0
    orig_range_edge_count = DependencyGraph.range_edge_count
    orig_range_members = DependencyGraph.range_members

    def spy_range_edge_count(self):
        nonlocal count_calls
        count_calls += 1
        return orig_range_edge_count(self)

    def spy_range_members(self, rk):
        nonlocal member_calls
        member_calls += 1
        return orig_range_members(self, rk)

    monkeypatch.setattr(DependencyGraph, "range_edge_count", spy_range_edge_count)
    monkeypatch.setattr(DependencyGraph, "range_members", spy_range_members)

    for r in range(1, 201):
        assert (
            _cell_is_closed_in_graph(
                as_canonical(f"Labels!A{r}"), g, catalog, closed_cache, closed_ranges
            )
            is True
        )

    assert count_calls == 0
    assert member_calls == 1
