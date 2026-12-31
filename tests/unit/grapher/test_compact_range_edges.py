"""Comprehensive tests for compact range-edge storage and spatial index (#1179).

Covers:
1. Oracle parity vs expanded cell-edge graphs (queries, guards, provenance,
   roots, must/may cycles, example paths, evaluation order, sparse occupancy,
   blank_ranges, self-membership, missing-cell symmetry).
2. Pickle v10 (and legacy v5-v9) & JSON v15 (and legacy v13-v14/edge-less) lossless
   round-trips preserving separate direct vs range metadata.
3. 1x1 normalization (`str` and typed `RangeKey`) and stored vs expanded edge counts.
4. Mutations (`remove_node`, `move_node` across all cases including split rectangles,
   `_copy_for_projection`).
5. Compression regression protection (identity transit guard rewriting & optimal inlining).
6. Memory measurement (`measure_graph_memory`, cold/warm reporting, and traversal peak bounds).
7. Scale, long guarded cycles, edge-less contract, and deterministic op-count tests.
"""

from __future__ import annotations

import array
import pickle
import tracemalloc
from collections.abc import Callable
from pathlib import Path
from typing import Any
from typing import Literal as TypingLiteral

import pytest

from excel_grapher.core.address_keys import CellKey, RangeKey, parse_node_key
from excel_grapher.core.cell_types import constraints_to_cell_type_env
from excel_grapher.core.formula_ast import (
    AstNode,
    BinaryOpNode,
    CellRefNode,
    FunctionCallNode,
    RangeNode,
    UnaryOpNode,
    parse_preserving_axes,
    resolve_cell_ref,
)
from excel_grapher.exporter.projection import IdentityTransitCompression, OptimalCompression
from excel_grapher.grapher.cache import (
    GRAPH_CACHE_SCHEMA_VERSION,
    dependency_graph_from_json,
    dependency_graph_to_json,
)
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.graph import (
    CycleError,
    DependencyGraph,
    EdgeAttrs,
    GraphReadView,
    MaterializedEdgesRequiredError,
)
from excel_grapher.grapher.graph_pickle import (
    _GRAPH_BLOB_MAGIC,
    _GRAPH_BLOB_VERSION,
    dump_graph,
    dumps_graph_blob,
    load_graph,
    loads_graph_blob,
)
from excel_grapher.grapher.guard import (
    CellRef,
    Compare,
    GuardExpr,
    Literal,
    Not,
    RangeRef,
    intern_guard,
    or_guard,
)
from excel_grapher.grapher.node import make_cell_node
from excel_grapher.grapher.range_index import RangeSpatialIndex, parse_range_key_rect
from scripts.measure_graph_memory import (
    measure_graph_memory,
    measure_graph_memory_cold_and_warm,
)


def _add_leaf(g: DependencyGraph, sheet: str, col: str, row: int, value: Any = 1.0) -> str:
    node = make_cell_node(sheet, col, row, value=value, is_leaf=True)
    g.add_node(node)
    return node.key


def _add_formula(
    g: DependencyGraph,
    sheet: str,
    col: str,
    row: int,
    formula: str,
    *,
    is_target: bool = False,
) -> str:
    anchor = f"{sheet}!{col}{row}"
    ast = parse_preserving_axes(formula, anchor=anchor)
    node = make_cell_node(
        sheet,
        col,
        row,
        formula=formula,
        formula_ast=ast,
        is_leaf=False,
        is_target=is_target,
    )
    g.add_node(node)
    return node.key


def _direct_prov(formula: str, target: str) -> EdgeProvenance:
    idx = formula.find(target)
    sites = ((idx, idx + len(target)),) if idx >= 0 else ()
    return EdgeProvenance(causes=DependencyCause.direct_ref, direct_sites_normalized=sites)


def _range_prov() -> EdgeProvenance:
    return EdgeProvenance(causes=DependencyCause.static_range)


def _expand_oracle(compact: DependencyGraph) -> DependencyGraph:
    """Build an equivalent expanded cell-edge oracle from a compact range graph."""
    oracle = DependencyGraph()
    for key in compact:
        view = compact.get_node(key)
        assert view is not None
        oracle.add_node(
            make_cell_node(
                view.sheet or "Sheet1",
                view.column or "A",
                view.row or 1,
                formula=view.formula,
                formula_ast=view.formula_ast,
                value=view.value,
                is_leaf=view.is_leaf,
                is_target=view.is_target,
                metadata=dict(view.metadata),
            )
        )
    for src, dst, attrs in compact.iter_direct_edges():
        oracle.add_edge(src, dst, guard=attrs.guard, provenance=attrs.provenance)
    for src, rk, attrs in compact.iter_range_edges():
        _, rect = parse_range_key_rect(rk)
        for addr in rect.cell_addresses():
            if addr in oracle:
                oracle.add_edge(src, addr, guard=attrs.guard, provenance=attrs.provenance)
    oracle.rebuild_adjacency()
    return oracle


def _assert_valid_eval_order(graph: DependencyGraph, order: list[str]) -> None:
    pos = {k: i for i, k in enumerate(order)}
    assert len(pos) == len(order)
    for cell in order:
        for dep in graph.get_dependencies(cell):
            if dep in pos and not graph.is_guarded(cell, dep):
                assert pos[dep] < pos[cell], f"{dep} must precede {cell}"


def _assert_oracle_parity(
    compact: DependencyGraph,
    oracle: DependencyGraph,
    *,
    extra_probe_keys: tuple[str, ...] = (),
    cell_type_env: Any = None,
) -> None:
    all_keys = sorted(set(compact) | set(oracle) | set(extra_probe_keys))
    assert set(compact.roots()) == set(oracle.roots())
    assert compact.expanded_edge_count() == oracle.edge_count()

    for k in all_keys:
        assert compact.get_dependencies(k) == oracle.get_dependencies(k), f"deps mismatch for {k}"
        assert compact.get_dependency_nodes(k) == oracle.get_dependency_nodes(k), (
            f"dep_nodes mismatch for {k}"
        )
        assert compact.get_dependents(k) == oracle.get_dependents(k), f"dependents mismatch for {k}"

    # Verify missing-cell symmetry: b in get_dependencies(a) iff a in get_dependents(b)
    for a in all_keys:
        for b in all_keys:
            in_deps = b in compact.get_dependencies(a)
            in_rev = a in compact.get_dependents(b)
            assert in_deps == in_rev, f"asymmetry between {a} and {b}"
            assert compact.get_edge_attrs(a, b) == oracle.get_edge_attrs(a, b), (
                f"attrs mismatch for ({a}, {b})"
            )
            assert compact.get_edge_guard(a, b) == oracle.get_edge_guard(a, b), (
                f"guard mismatch for ({a}, {b})"
            )
            assert compact.is_guarded(a, b) == oracle.is_guarded(a, b), (
                f"is_guarded mismatch for ({a}, {b})"
            )

    c_rep = compact.cycle_report(cell_type_env=cell_type_env)
    o_rep = oracle.cycle_report(cell_type_env=cell_type_env)
    assert c_rep.has_must_cycles == o_rep.has_must_cycles
    assert c_rep.has_may_cycles == o_rep.has_may_cycles
    assert {frozenset(s) for s in c_rep.must_cycles} == {frozenset(s) for s in o_rep.must_cycles}
    assert {frozenset(s) for s in c_rep.may_cycles} == {frozenset(s) for s in o_rep.may_cycles}

    if c_rep.has_must_cycles:
        assert c_rep.example_must_cycle_path is not None
        path = c_rep.example_must_cycle_path
        assert len(path) >= 2 and path[0] == path[-1]
        for u, v in zip(path, path[1:], strict=False):
            assert v in compact.get_dependencies(u)
            assert not compact.is_guarded(u, v)
    else:
        assert c_rep.example_must_cycle_path is None

    if c_rep.has_may_cycles:
        assert c_rep.example_may_cycle_path is not None
        path = c_rep.example_may_cycle_path
        assert len(path) >= 2 and path[0] == path[-1]
        for u, v in zip(path, path[1:], strict=False):
            assert v in compact.get_dependencies(u)
    else:
        assert c_rep.example_may_cycle_path is None

    if not c_rep.has_must_cycles and not c_rep.has_may_cycles:
        order = compact.evaluation_order(cell_type_env=cell_type_env)
        assert set(order) == set(compact)
        _assert_valid_eval_order(compact, order)
    elif not c_rep.has_must_cycles and c_rep.has_may_cycles:
        with pytest.raises(CycleError):
            compact.evaluation_order(strict=True, cell_type_env=cell_type_env)
        with pytest.warns(UserWarning, match="May-cycles"):
            order = compact.evaluation_order(strict=False, cell_type_env=cell_type_env)
        excluded = {n for s in c_rep.may_cycles for n in s}
        assert set(order) == set(compact) - excluded
        _assert_valid_eval_order(compact, order)
    else:
        with pytest.raises(CycleError):
            compact.evaluation_order(strict=False, cell_type_env=cell_type_env)


# ---- 1. Oracle parity tests ------------------------------------------------


def test_oracle_parity_overlapping_direct_range_sparse_and_blank_cells() -> None:
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "A", 1, 10.0)
    # A2 is intentionally omitted (blank_ranges / unmaterialized)
    _add_leaf(g, "Sheet1", "A", 3, 30.0)
    _add_leaf(g, "Sheet1", "A", 4, 40.0)
    _add_leaf(g, "Sheet1", "C", 1, 1.0)
    _add_leaf(g, "Sheet1", "C", 2, 1.0)

    g_c1 = intern_guard(Compare(CellRef("Sheet1!C1"), ">", Literal(0)))
    g_c2 = intern_guard(Compare(CellRef("Sheet1!C2"), ">", Literal(0)))

    # B1: unguarded direct to A3 + guarded range to A1:A4 -> A3 becomes unguarded logically!
    _add_formula(g, "Sheet1", "B", 1, "=IF(C1>0,SUM(A1:A4),0)+A3")
    g.add_edge(
        "Sheet1!B1",
        "Sheet1!C1",
        provenance=_direct_prov("=IF(Sheet1!C1>0,SUM(Sheet1!A1:A4),0)+Sheet1!A3", "Sheet1!C1"),
    )
    g.add_edge(
        "Sheet1!B1",
        "Sheet1!A3",
        guard=None,
        provenance=_direct_prov("=IF(Sheet1!C1>0,SUM(Sheet1!A1:A4),0)+Sheet1!A3", "Sheet1!A3"),
    )
    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A4", guard=g_c1, provenance=_range_prov())

    # B2: guarded direct (g_c1) to A3 + guarded range (g_c2) to A1:A4 -> OR-merged guard on A3!
    _add_formula(g, "Sheet1", "B", 2, "=IF(C1>0,A3,0)+IF(C2>0,SUM(A1:A4),0)")
    g.add_edge("Sheet1!B2", "Sheet1!C1")
    g.add_edge("Sheet1!B2", "Sheet1!C2")
    g.add_edge(
        "Sheet1!B2",
        "Sheet1!A3",
        guard=g_c1,
        provenance=EdgeProvenance(causes=DependencyCause.direct_ref),
    )
    g.add_range_edge("Sheet1!B2", "Sheet1!A1:A4", guard=g_c2, provenance=_range_prov())

    # B3: guarded direct (g_c1) to A1 + unguarded range to A1:A3 -> A1 becomes unguarded logically!
    _add_formula(g, "Sheet1", "B", 3, "=IF(C1>0,A1,0)+SUM(A1:A3)")
    g.add_edge("Sheet1!B3", "Sheet1!C1")
    g.add_edge("Sheet1!B3", "Sheet1!A1", guard=g_c1)
    g.add_range_edge("Sheet1!B3", "Sheet1!A1:A3", guard=None, provenance=_range_prov())

    # Check staging mode first
    oracle = _expand_oracle(g)
    _assert_oracle_parity(g, oracle, extra_probe_keys=("Sheet1!A2", "Sheet1!Z99"))

    # Check compact CSR mode
    g.rebuild_adjacency()
    _assert_oracle_parity(g, oracle, extra_probe_keys=("Sheet1!A2", "Sheet1!Z99"))

    # Stored direct vs range metadata remain separate
    direct_b1_a3 = g.get_direct_edge_attrs("Sheet1!B1", "Sheet1!A3")
    assert direct_b1_a3.guard is None
    assert direct_b1_a3.provenance is not None
    assert direct_b1_a3.provenance.causes == DependencyCause.direct_ref
    assert g.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A4") == EdgeAttrs(
        guard=g_c1, provenance=_range_prov()
    )
    logical_b1_a3 = g.get_edge_attrs("Sheet1!B1", "Sheet1!A3")
    assert logical_b1_a3.guard is None
    assert logical_b1_a3.provenance is not None
    assert logical_b1_a3.provenance.causes == (
        DependencyCause.direct_ref | DependencyCause.static_range
    )
    assert g.get_edge_guard("Sheet1!B2", "Sheet1!A3") == intern_guard(or_guard(g_c1, g_c2))
    assert g.is_guarded("Sheet1!B2", "Sheet1!A3") is True
    assert g.is_guarded("Sheet1!B3", "Sheet1!A1") is False


def test_oracle_parity_self_membership_must_and_may_cycles() -> None:
    # Unguarded self-membership: A2 = SUM(A1:A3) -> must-cycle {A2}, path [A2, A2]
    g_must = DependencyGraph()
    _add_leaf(g_must, "Sheet1", "A", 1, 1.0)
    _add_formula(g_must, "Sheet1", "A", 2, "=SUM(A1:A3)")
    _add_leaf(g_must, "Sheet1", "A", 3, 3.0)
    g_must.add_range_edge("Sheet1!A2", "Sheet1!A1:A3", provenance=_range_prov())
    g_must.rebuild_adjacency()
    _assert_oracle_parity(g_must, _expand_oracle(g_must))
    rep_must = g_must.cycle_report()
    assert rep_must.must_cycles == [{"Sheet1!A2"}]
    assert rep_must.example_must_cycle_path == ["Sheet1!A2", "Sheet1!A2"]

    # Guarded self-membership: feasible vs refuted by cell_type_env
    g_may = DependencyGraph()
    _add_leaf(g_may, "Sheet1", "C", 1, 0.0)
    _add_leaf(g_may, "Sheet1", "A", 1, 1.0)
    _add_formula(g_may, "Sheet1", "A", 2, "=IF(C1=1,SUM(A1:A3),0)")
    _add_leaf(g_may, "Sheet1", "A", 3, 3.0)
    cond = intern_guard(Compare(CellRef("Sheet1!C1"), "=", Literal(1)))
    g_may.add_edge("Sheet1!A2", "Sheet1!C1")
    g_may.add_range_edge("Sheet1!A2", "Sheet1!A1:A3", guard=cond, provenance=_range_prov())
    g_may.rebuild_adjacency()

    # Unconstrained: feasible may-cycle {A2}
    _assert_oracle_parity(g_may, _expand_oracle(g_may))
    assert g_may.cycle_report().may_cycles == [{"Sheet1!A2"}]

    # Pinned C1=0: refuted -> no cycle!
    env_refuted = constraints_to_cell_type_env({"Sheet1!C1": TypingLiteral[0]}, {})
    _assert_oracle_parity(g_may, _expand_oracle(g_may), cell_type_env=env_refuted)
    assert g_may.cycle_report(cell_type_env=env_refuted).has_may_cycles is False


def test_oracle_parity_mutually_exclusive_range_guards_in_cycle() -> None:
    """Two cells referencing ranges with mutually exclusive guards -> infeasible cycle."""
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "C", 1, 0)
    _add_leaf(g, "Sheet1", "A", 1, 1)
    _add_formula(g, "Sheet1", "A", 2, "=IF(C1=1,SUM(B1:B3),0)")
    _add_leaf(g, "Sheet1", "B", 1, 2)
    _add_formula(g, "Sheet1", "B", 2, "=IF(C1=2,SUM(A1:A3),0)")
    _add_leaf(g, "Sheet1", "B", 3, 3)
    _add_leaf(g, "Sheet1", "A", 3, 4)

    g1 = intern_guard(Compare(CellRef("Sheet1!C1"), "=", Literal(1)))
    g2 = intern_guard(Compare(CellRef("Sheet1!C1"), "=", Literal(2)))
    g.add_edge("Sheet1!A2", "Sheet1!C1")
    g.add_edge("Sheet1!B2", "Sheet1!C1")
    g.add_range_edge("Sheet1!A2", "Sheet1!B1:B3", guard=g1, provenance=_range_prov())
    g.add_range_edge("Sheet1!B2", "Sheet1!A1:A3", guard=g2, provenance=_range_prov())
    g.rebuild_adjacency()

    _assert_oracle_parity(g, _expand_oracle(g))
    assert g.cycle_report().has_may_cycles is False
    assert g.cycle_report().has_must_cycles is False

    # Now make guards jointly consistent (C1=1 and C1>0) -> feasible may-cycle {A2, B2}
    g_feas = DependencyGraph()
    _add_leaf(g_feas, "Sheet1", "C", 1, 1)
    _add_leaf(g_feas, "Sheet1", "A", 1, 1)
    _add_formula(g_feas, "Sheet1", "A", 2, "=IF(C1=1,SUM(B1:B3),0)")
    _add_leaf(g_feas, "Sheet1", "B", 1, 2)
    _add_formula(g_feas, "Sheet1", "B", 2, "=IF(C1>0,SUM(A1:A3),0)")
    g_pos = intern_guard(Compare(CellRef("Sheet1!C1"), ">", Literal(0)))
    g_feas.add_edge("Sheet1!A2", "Sheet1!C1")
    g_feas.add_edge("Sheet1!B2", "Sheet1!C1")
    g_feas.add_range_edge("Sheet1!A2", "Sheet1!B1:B3", guard=g1, provenance=_range_prov())
    g_feas.add_range_edge("Sheet1!B2", "Sheet1!A1:A3", guard=g_pos, provenance=_range_prov())
    g_feas.rebuild_adjacency()

    _assert_oracle_parity(g_feas, _expand_oracle(g_feas))
    rep = g_feas.cycle_report()
    assert rep.has_may_cycles is True
    assert rep.may_cycles == [{"Sheet1!A2", "Sheet1!B2"}]


# ---- 2. Serialization round-trip tests (pickle v10 & JSON v15) -------------


def _build_overlapping_graph() -> tuple[DependencyGraph, GuardExpr, EdgeProvenance]:
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "C", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 1, 10.0)
    _add_leaf(g, "Sheet1", "A", 2, 20.0)
    _add_leaf(g, "Sheet1", "A", 3, 30.0)
    _add_formula(g, "Sheet1", "B", 1, "=IF(C1,SUM(A1:A3),0)+A2", is_target=True)
    guard_c1 = intern_guard(CellRef("Sheet1!C1"))
    direct_p = EdgeProvenance(
        causes=DependencyCause.direct_ref,
        direct_sites_normalized=((37, 46),),
    )
    g.add_edge(
        "Sheet1!B1", "Sheet1!C1", provenance=EdgeProvenance(causes=DependencyCause.direct_ref)
    )
    g.add_edge("Sheet1!B1", "Sheet1!A2", guard=None, provenance=direct_p)
    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A3", guard=guard_c1, provenance=_range_prov())
    return g, guard_c1, direct_p


def _assert_overlapping_preserved(
    loaded: DependencyGraph, guard_c1: GuardExpr, direct_p: EdgeProvenance
) -> None:
    assert loaded.direct_edge_count() == 2
    assert loaded.range_edge_count() == 1
    assert loaded.range_count() == 1
    assert loaded.edge_count() == 3
    assert loaded.expanded_edge_count() == 4
    # Stored direct metadata is NOT contaminated with static_range or guard_c1
    assert loaded.get_direct_edge_attrs("Sheet1!B1", "Sheet1!A2") == EdgeAttrs(
        guard=None, provenance=direct_p
    )
    # Stored range metadata is preserved
    assert loaded.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A3") == EdgeAttrs(
        guard=guard_c1, provenance=_range_prov()
    )
    # Logical merged metadata merges direct + range on read
    logical = loaded.get_edge_attrs("Sheet1!B1", "Sheet1!A2")
    assert logical.guard is None
    assert logical.provenance == EdgeProvenance(
        causes=DependencyCause.direct_ref | DependencyCause.static_range,
        direct_sites_normalized=direct_p.direct_sites_normalized,
    )
    assert loaded.get_edge_attrs("Sheet1!B1", "Sheet1!A1") == EdgeAttrs(
        guard=guard_c1, provenance=_range_prov()
    )


def test_pickle_v10_and_json_v15_lossless_overlapping_round_trip(tmp_path: Path) -> None:
    assert _GRAPH_BLOB_VERSION == 10
    assert GRAPH_CACHE_SCHEMA_VERSION >= 15

    g, guard_c1, direct_p = _build_overlapping_graph()
    # Pickle directly from staging mode (must not mutate staging state)
    blob_staging = dumps_graph_blob(g)
    assert g._staging is True
    assert g._spatial_index is None
    _assert_overlapping_preserved(loads_graph_blob(blob_staging), guard_c1, direct_p)

    # Compact CSR mode round-trip via dumps/loads, dump_graph/load_graph, and pickle
    g.rebuild_adjacency()
    assert g._spatial_index is None
    blob_compact = dumps_graph_blob(g)
    assert g._spatial_index is None  # pickling stays cold!
    _assert_overlapping_preserved(loads_graph_blob(blob_compact), guard_c1, direct_p)

    pkl_path = tmp_path / "graph_v10.pkl.gz"
    dump_graph(g, pkl_path)
    _assert_overlapping_preserved(load_graph(pkl_path), guard_c1, direct_p)
    _assert_overlapping_preserved(pickle.loads(pickle.dumps(g)), guard_c1, direct_p)

    # JSON v15 round-trip
    payload = dependency_graph_to_json(g)
    assert len(payload["edges"]) == 2
    assert len(payload["range_edges"]) == 1
    reloaded_json = dependency_graph_from_json(payload)
    _assert_overlapping_preserved(reloaded_json, guard_c1, direct_p)


def test_legacy_pickle_v5_through_v9_and_json_v13_v14_cross_version_load(tmp_path: Path) -> None:
    base = DependencyGraph()
    base.sheet_order = ["Sheet1"]
    base.sheet_bounds = {"Sheet1": (1, 2)}
    _add_leaf(base, "Sheet1", "A", 1, 5.0)
    _add_formula(base, "Sheet1", "B", 1, "=A1")
    cond = intern_guard(Compare(CellRef("Sheet1!A1"), ">", Literal(0)))
    prov = EdgeProvenance(causes=DependencyCause.direct_ref, direct_sites_normalized=((1, 10),))
    base.add_edge("Sheet1!B1", "Sheet1!A1", guard=cond, provenance=prov)
    base.rebuild_adjacency()

    from excel_grapher.grapher.graph import _collect_graph_keys

    keys_sorted = _collect_graph_keys(base)
    key_idx = {k: i for i, k in enumerate(keys_sorted)}
    node_keys = list(base._csr_keys)
    nodes = [base._nodes[k] for k in node_keys]

    def _frame1(ver: int, *, edges_materialized: bool = True) -> dict[str, Any]:
        d: dict[str, Any] = {
            "keys": keys_sorted,
            "node_keys": node_keys,
            "nodes": nodes,
            "_hooks": [],
            "leaf_classification": None,
            "sheet_order": ["Sheet1"],
            "named_ranges": None,
            "named_range_ranges": None,
            "extracted_keys": None,
            "data_validations": None,
            "domains_handle": None,
        }
        if ver < 8:
            d["validations_extracted"] = False
        if ver >= 9:
            d["edges_materialized"] = edges_materialized
            d["sheet_bounds"] = {"Sheet1": (1, 2)}
        return d

    for ver in (5, 6, 7, 8, 9):
        path = tmp_path / f"legacy_v{ver}.pkl"
        with path.open("wb") as fh:
            fh.write(_GRAPH_BLOB_MAGIC + ver.to_bytes(4, "little"))
            pickle.dump(_frame1(ver), fh, protocol=pickle.HIGHEST_PROTOCOL)
            if ver == 5:
                part2: dict[str, Any] = {
                    "edge_src": array.array("I", [key_idx["Sheet1!B1"]]),
                    "edge_dst": array.array("I", [key_idx["Sheet1!A1"]]),
                    "_guards": [(key_idx["Sheet1!B1"], key_idx["Sheet1!A1"], cond)],
                    "_edge_provenance": [(key_idx["Sheet1!B1"], key_idx["Sheet1!A1"], prov)],
                }
            elif ver == 6:
                part2 = {
                    "row_ptr": base._row_ptr,
                    "col_idx": base._col_idx,
                    "col_ptr": base._col_ptr,
                    "row_idx": base._row_idx,
                    "_guards": [(key_idx["Sheet1!B1"], key_idx["Sheet1!A1"], cond)],
                    "_edge_provenance": [(key_idx["Sheet1!B1"], key_idx["Sheet1!A1"], prov)],
                }
            else:
                part2 = {
                    "row_ptr": base._row_ptr,
                    "col_idx": base._col_idx,
                    "col_ptr": base._col_ptr,
                    "row_idx": base._row_idx,
                    "guard_id": base._guard_id,
                    "prov_id": base._prov_id,
                    "guard_exprs": base._guard_exprs[1:],
                    "provenances": base._provenances[1:],
                }
            pickle.dump(part2, fh, protocol=pickle.HIGHEST_PROTOCOL)

        loaded = load_graph(path)
        assert loaded.edges_materialized is True
        assert loaded.get_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1"})
        assert loaded.get_edge_attrs("Sheet1!B1", "Sheet1!A1") == EdgeAttrs(
            guard=cond, provenance=prov
        )
        assert loaded.range_edge_count() == 0
        assert loaded.range_count() == 0
        if ver >= 9:
            assert loaded.sheet_bounds == {"Sheet1": (1, 2)}

    # Legacy v9 edge-less payload (from #1177) preserves edges_materialized=False and sheet_bounds
    v9_edgeless_path = tmp_path / "legacy_v9_edgeless.pkl"
    with v9_edgeless_path.open("wb") as fh:
        fh.write(_GRAPH_BLOB_MAGIC + (9).to_bytes(4, "little"))
        pickle.dump(_frame1(9, edges_materialized=False), fh, protocol=pickle.HIGHEST_PROTOCOL)
        pickle.dump(
            {
                "row_ptr": array.array("I"),
                "col_idx": array.array("I"),
                "col_ptr": array.array("I"),
                "row_idx": array.array("I"),
                "guard_id": array.array("I"),
                "prov_id": array.array("I"),
                "guard_exprs": [],
                "provenances": [],
            },
            fh,
            protocol=pickle.HIGHEST_PROTOCOL,
        )
    loaded_v9_edgeless = load_graph(v9_edgeless_path)
    assert loaded_v9_edgeless.edges_materialized is False
    assert loaded_v9_edgeless.sheet_bounds == {"Sheet1": (1, 2)}
    assert loaded_v9_edgeless.edge_count() == 0
    assert loaded_v9_edgeless.range_edge_count() == 0

    # Legacy JSON v13/v14 direct-only payload (no `range_edges` key)
    payload_v14 = dependency_graph_to_json(base)
    payload_v14.pop("range_edges")
    loaded_v14 = dependency_graph_from_json(payload_v14)
    assert loaded_v14.edges_materialized is True
    assert loaded_v14.sheet_bounds == {"Sheet1": (1, 2)}
    assert loaded_v14.get_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1"})
    assert loaded_v14.range_edge_count() == 0

    # Legacy JSON v14 edge-less payload (no `range_edges` key, edges_materialized=False)
    edgeless = DependencyGraph(edges_materialized=False)
    edgeless.sheet_order = ["Sheet1"]
    edgeless.sheet_bounds = {"Sheet1": (1, 2)}
    _add_leaf(edgeless, "Sheet1", "A", 1, 5.0)
    _add_formula(edgeless, "Sheet1", "B", 1, "=A1")
    payload_v14_edgeless = dependency_graph_to_json(edgeless)
    assert payload_v14_edgeless["edges"] == []
    assert payload_v14_edgeless["range_edges"] == []
    payload_v14_edgeless.pop("range_edges")
    loaded_v14_edgeless = dependency_graph_from_json(payload_v14_edgeless)
    assert loaded_v14_edgeless.edges_materialized is False
    assert loaded_v14_edgeless.sheet_bounds == {"Sheet1": (1, 2)}
    assert loaded_v14_edgeless.edge_count() == 0


def test_edgeless_graph_range_topology_guards_and_zero_counts(tmp_path: Path) -> None:
    """New stored/range topology APIs respect #1177's edge-less graph contract."""
    g = DependencyGraph(edges_materialized=False)
    g.sheet_order = ["Sheet1"]
    g.sheet_bounds = {"Sheet1": (3, 2)}
    for r in range(1, 4):
        _add_leaf(g, "Sheet1", "A", r, float(r))
    _add_formula(g, "Sheet1", "B", 1, "=SUM(A1:A3)")

    # Counts return 0
    assert g.direct_edge_count() == 0
    assert g.range_edge_count() == 0
    assert g.range_count() == 0
    assert g.edge_count() == 0
    assert g.expanded_edge_count() == 0

    # Pure node-geometry query works on edge-less graphs and stays fresh after remove_node
    assert g.range_members("Sheet1!A1:A3") == frozenset({"Sheet1!A1", "Sheet1!A2", "Sheet1!A3"})
    g.remove_node("Sheet1!A2")
    assert g.range_members("Sheet1!A1:A3") == frozenset({"Sheet1!A1", "Sheet1!A3"})

    # Every topology read/write API fails fast (including generator methods before iteration)
    for op in (
        lambda: g.add_range_edge("Sheet1!B1", "Sheet1!A1:A3"),
        lambda: g.get_direct_dependencies("Sheet1!B1"),
        lambda: g.get_direct_dependents("Sheet1!A1"),
        lambda: g.get_direct_edge_attrs("Sheet1!B1", "Sheet1!A1"),
        lambda: g.get_range_dependencies("Sheet1!B1"),
        lambda: g.get_range_dependents("Sheet1!A1:A3"),
        lambda: g.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A3"),
        lambda: g.iter_direct_edges(),
        lambda: g.iter_range_edges(),
        lambda: g.iter_ranges(),
        lambda: g.ranges_containing("Sheet1!A1"),
        lambda: g.roots(),
    ):
        with pytest.raises(MaterializedEdgesRequiredError):
            op()

    # Pickle v10 and JSON v15 preserve edges_materialized=False and sheet_bounds
    pkl_path = tmp_path / "edgeless_v10.pkl.gz"
    dump_graph(g, pkl_path)
    for reloaded in (load_graph(pkl_path), dependency_graph_from_json(dependency_graph_to_json(g))):
        assert reloaded.edges_materialized is False
        assert reloaded.sheet_bounds == {"Sheet1": (3, 2)}
        assert reloaded.direct_edge_count() == 0
        assert reloaded.range_edge_count() == 0
        assert reloaded.range_count() == 0
        assert reloaded.expanded_edge_count() == 0
        with pytest.raises(MaterializedEdgesRequiredError):
            reloaded.get_range_dependencies("Sheet1!B1")


# ---- 3. 1x1 normalization & counts -----------------------------------------


@pytest.mark.parametrize("wrap", [str, RangeKey], ids=["str", "RangeKey"])
def test_1x1_normalization_and_edge_counts(wrap: Callable[[str], Any]) -> None:
    g = DependencyGraph()
    for r in range(1, 5):
        _add_leaf(g, "Sheet1", "A", r, float(r))
    _add_formula(g, "Sheet1", "B", 1, "=SUM(A1:A1)+SUM(A1:A3)+SUM(A2:A4)")

    # 1x1 collapses to direct cell edge for both raw str and typed RangeKey
    g.add_range_edge("Sheet1!B1", wrap("Sheet1!$A$1:$A$1"), provenance=_range_prov())
    assert g.direct_edge_count() == 1
    assert g.range_edge_count() == 0
    assert g.range_count() == 0
    assert g.edge_count() == 1
    assert g.expanded_edge_count() == 1
    assert g.get_direct_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1"})
    assert g.range_members(wrap("Sheet1!$A$1:$A$1")) == frozenset({"Sheet1!A1"})

    # Add two overlapping ranges with reversed / anchored corners (unique expanded cells = 4)
    g.add_range_edge("Sheet1!B1", wrap("Sheet1!$A$3:$A$1"), provenance=_range_prov())
    g.add_range_edge("Sheet1!B1", wrap("Sheet1!A4:A2"), provenance=_range_prov())
    assert g.direct_edge_count() == 1
    assert g.range_edge_count() == 2
    assert g.range_count() == 2
    assert g.edge_count() == 3
    assert g.expanded_edge_count() == 4

    # Non-canonical RangeKey / str queries resolve cleanly in staging and CSR
    for stage in ("staging", "csr"):
        if stage == "csr":
            g.rebuild_adjacency()
        assert g.direct_edge_count() == 1
        assert g.range_edge_count() == 2
        assert g.range_count() == 2
        assert g.edge_count() == 3
        assert g.expanded_edge_count() == 4
        assert set(g.iter_ranges()) == {RangeKey("Sheet1!A1:A3"), RangeKey("Sheet1!A2:A4")}
        assert g.get_range_dependents(wrap("Sheet1!$A$3:$A$1")) == frozenset({"Sheet1!B1"})
        assert g.get_range_edge_attrs("Sheet1!B1", wrap("Sheet1!$A$3:$A$1")) == EdgeAttrs(
            guard=None, provenance=_range_prov()
        )
        assert g.range_members(wrap("Sheet1!$A$3:$A$1")) == frozenset(
            {"Sheet1!A1", "Sheet1!A2", "Sheet1!A3"}
        )

    # JSON round-trip preserves exact direct vs range counts and canonical RangeKeys
    reloaded = dependency_graph_from_json(dependency_graph_to_json(g))
    assert reloaded.direct_edge_count() == 1
    assert reloaded.range_edge_count() == 2
    assert set(reloaded.iter_ranges()) == {RangeKey("Sheet1!A1:A3"), RangeKey("Sheet1!A2:A4")}

    parsed_1x1, rect_1x1 = parse_range_key_rect(wrap("Sheet1!$A$1:$A$1"))
    assert isinstance(parsed_1x1, CellKey)
    assert parsed_1x1 == "Sheet1!A1"
    assert (rect_1x1.start_row, rect_1x1.end_row) == (1, 1)

    with pytest.raises(ValueError, match="rectangular range"):
        g.add_range_edge("Sheet1!B1", "Sheet1!A1:A2,A3:A4")


# ---- 4. Mutations: remove_node, move_node, _copy_for_projection ------------


def test_remove_node_and_reinsert_on_range_graph() -> None:
    g = DependencyGraph()
    for r in range(1, 4):
        _add_leaf(g, "Sheet1", "A", r, float(r))
    _add_formula(g, "Sheet1", "B", 1, "=SUM(A1:A3)")
    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A3", provenance=_range_prov())
    g.rebuild_adjacency()

    # Remove interior cell A2 -> automatically disappears from B1's dependencies
    g.remove_node("Sheet1!A2")
    assert g.get_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1", "Sheet1!A3"})
    assert g.get_dependents("Sheet1!A2") == frozenset()
    assert g.range_members("Sheet1!A1:A3") == frozenset({"Sheet1!A1", "Sheet1!A3"})

    # Reinsert A2 -> automatically reappears in B1's dependencies
    _add_leaf(g, "Sheet1", "A", 2, 20.0)
    assert g.get_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1", "Sheet1!A2", "Sheet1!A3"})
    assert g.get_dependents("Sheet1!A2") == frozenset({"Sheet1!B1"})

    # Remove formula host B1 -> outgoing range edge and orphan range are dropped
    g.remove_node("Sheet1!B1")
    assert g.range_edge_count() == 0
    assert g.range_count() == 0
    assert g.get_dependents("Sheet1!A1") == frozenset()


def test_move_node_endpoint_interior_into_rect_and_cross_sheet() -> None:
    # 1. Endpoint move rederives static range edge (fixes stale A2 membership!)
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 2, 2.0)
    _add_leaf(g, "Sheet1", "A", 3, 3.0)
    _add_leaf(g, "Sheet1", "B", 3, 30.0)
    _add_leaf(g, "Sheet1", "C", 1, 1.0)
    guard = intern_guard(Compare(CellRef("Sheet1!A1"), ">", Literal(0)))
    _add_formula(g, "Sheet1", "D", 1, "=IF(A1>0,SUM(A1:A3),0)")
    g.add_edge("Sheet1!D1", "Sheet1!A1")
    g.add_range_edge("Sheet1!D1", "Sheet1!A1:A3", guard=guard, provenance=_range_prov())
    g.rebuild_adjacency()

    g.move_node("Sheet1!A1", "Sheet1!B5")
    d1 = g.get_node("Sheet1!D1")
    assert d1 is not None
    assert d1.normalized_formula == "=IF(Sheet1!B5>0,SUM(Sheet1!B5:A3),0)"
    assert g.get_range_dependencies("Sheet1!D1") == frozenset({RangeKey("Sheet1!A3:B5")})
    # A2 is outside A3:B5 so stale membership is GONE; B3 is inside A3:B5 so it is NOW included!
    assert g.get_dependencies("Sheet1!D1") == frozenset({"Sheet1!A3", "Sheet1!B3", "Sheet1!B5"})
    assert g.get_dependents("Sheet1!A2") == frozenset()
    assert g.get_dependents("Sheet1!B3") == frozenset({"Sheet1!D1"})
    rewritten_guard = intern_guard(Compare(CellRef("Sheet1!B5"), ">", Literal(0)))
    assert g.get_range_edge_attrs("Sheet1!D1", "Sheet1!A3:B5") == EdgeAttrs(
        guard=rewritten_guard, provenance=_range_prov()
    )

    # 2. Interior move: move B3 out of A3:B5 to Z9 -> vacated interior drops automatically
    g.move_node("Sheet1!B3", "Sheet1!Z9")
    assert g.get_range_dependencies("Sheet1!D1") == frozenset({RangeKey("Sheet1!A3:B5")})
    assert g.get_dependencies("Sheet1!D1") == frozenset({"Sheet1!A3", "Sheet1!B5"})
    assert g.get_dependents("Sheet1!Z9") == frozenset()

    # 3. Move cell INTO an existing rectangle: move Z9 to A4 (inside A3:B5)
    g.move_node("Sheet1!Z9", "Sheet1!A4")
    assert g.get_dependencies("Sheet1!D1") == frozenset({"Sheet1!A3", "Sheet1!A4", "Sheet1!B5"})
    assert g.get_dependents("Sheet1!A4") == frozenset({"Sheet1!D1"})

    # 4. Cross-sheet host move: move Sheet1!D1 to Sheet2!E2 -> outgoing range relocates cleanly
    g.move_node("Sheet1!D1", "Sheet2!E2")
    assert "Sheet1!D1" not in g
    assert g.get_range_dependencies("Sheet2!E2") == frozenset({RangeKey("Sheet1!A3:B5")})
    assert g.get_dependencies("Sheet2!E2") == frozenset({"Sheet1!A3", "Sheet1!A4", "Sheet1!B5"})

    # 5. Cross-sheet interior move: Sheet1!A4 -> Sheet2!Z1 drops cleanly from Sheet1!A3:B5
    g.move_node("Sheet1!A4", "Sheet2!Z1")
    assert g.get_dependencies("Sheet2!E2") == frozenset({"Sheet1!A3", "Sheet1!B5"})

    # 6. Cross-sheet endpoint move splitting a range raises ValueError without mutating graph
    with pytest.raises(ValueError, match="split range"):
        g.move_node("Sheet1!B5", "Sheet2!F5")
    assert "Sheet1!B5" in g
    assert "Sheet2!F5" not in g
    assert g.get_range_dependencies("Sheet2!E2") == frozenset({RangeKey("Sheet1!A3:B5")})


def test_copy_for_projection_and_graph_read_view_isolation() -> None:
    g, guard_c1, direct_p = _build_overlapping_graph()
    g.rebuild_adjacency()

    cloned = g._copy_for_projection()
    assert cloned._spatial_index is None
    _assert_overlapping_preserved(cloned, guard_c1, direct_p)

    # Mutating clone does not affect original
    cloned.remove_node("Sheet1!A1")
    assert "Sheet1!A1" in g
    assert "Sheet1!A1" in g.get_dependencies("Sheet1!B1")
    assert "Sheet1!A1" not in cloned.get_dependencies("Sheet1!B1")

    # GraphReadView protocol satisfied by both DependencyGraph and ProjectionResult
    proj = IdentityTransitCompression().project(g)
    assert isinstance(g, GraphReadView)
    assert isinstance(proj, GraphReadView)
    assert proj.range_edge_count() == 1
    assert proj.direct_edge_count() == 2
    assert proj.range_count() == 1
    assert proj.expanded_edge_count() == 4
    assert proj.get_range_dependencies("Sheet1!B1") == frozenset({RangeKey("Sheet1!A1:A3")})
    assert proj.get_range_dependents("Sheet1!A1:A3") == frozenset({"Sheet1!B1"})
    assert proj.get_direct_edge_attrs("Sheet1!B1", "Sheet1!A2") == EdgeAttrs(
        guard=None, provenance=direct_p
    )
    assert proj.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A3") == EdgeAttrs(
        guard=guard_c1, provenance=_range_prov()
    )
    assert proj.range_members("Sheet1!A1:A3") == frozenset({"Sheet1!A1", "Sheet1!A2", "Sheet1!A3"})
    assert proj.ranges_containing("Sheet1!A2") == frozenset({RangeKey("Sheet1!A1:A3")})


# ---- 5. Compression regression tests ---------------------------------------


def _build_compression_regression_graph(a2_formula: str) -> DependencyGraph:
    """Build A2 = <a2_formula>; C1 = A2+1; C2 = SUM(A1:A3); B1 = C1+C2."""
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "D", 1, 10.0)
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_formula(g, "Sheet1", "A", 2, a2_formula)
    _add_leaf(g, "Sheet1", "A", 3, 3.0)
    _add_formula(g, "Sheet1", "C", 1, "=A2+1")
    _add_formula(g, "Sheet1", "C", 2, "=SUM(A1:A3)")
    _add_formula(g, "Sheet1", "B", 1, "=C1+C2", is_target=True)

    # Also add an unrelated identity transit E1 = D1; F1 = E1 + 2; B2 = F1 (target)
    _add_formula(g, "Sheet1", "E", 1, "=D1")
    _add_formula(g, "Sheet1", "F", 1, "=E1+2")
    _add_formula(g, "Sheet1", "B", 2, "=F1", is_target=True)

    a2_node = g.get_node("Sheet1!A2")
    assert a2_node is not None
    g.add_edge(
        "Sheet1!A2",
        "Sheet1!D1",
        provenance=_direct_prov(a2_node.normalized_formula or "", "Sheet1!D1"),
    )
    g.add_edge(
        "Sheet1!C1",
        "Sheet1!A2",
        provenance=_direct_prov("=Sheet1!A2+1", "Sheet1!A2"),
    )
    g.add_range_edge("Sheet1!C2", "Sheet1!A1:A3", provenance=_range_prov())
    g.add_edge(
        "Sheet1!B1", "Sheet1!C1", provenance=_direct_prov("=Sheet1!C1+Sheet1!C2", "Sheet1!C1")
    )
    g.add_edge(
        "Sheet1!B1", "Sheet1!C2", provenance=_direct_prov("=Sheet1!C1+Sheet1!C2", "Sheet1!C2")
    )

    g.add_edge("Sheet1!E1", "Sheet1!D1", provenance=_direct_prov("=Sheet1!D1", "Sheet1!D1"))
    g.add_edge("Sheet1!F1", "Sheet1!E1", provenance=_direct_prov("=Sheet1!E1+2", "Sheet1!E1"))
    g.add_edge("Sheet1!B2", "Sheet1!F1", provenance=_direct_prov("=Sheet1!F1", "Sheet1!F1"))
    g.rebuild_adjacency()
    return g


@pytest.mark.parametrize("a2_formula", ["=D1", "=D1+1"])
def test_compression_protects_range_members_and_outgoing_range_bodies(a2_formula: str) -> None:
    g_id = _build_compression_regression_graph(a2_formula)
    removed_id = g_id.compress_identity_transits()
    assert "Sheet1!A2" in g_id
    assert "Sheet1!A2" not in removed_id
    assert "Sheet1!C2" in g_id
    assert "Sheet1!E1" in removed_id  # unrelated transit still collapses!

    g_opt = _build_compression_regression_graph(a2_formula)
    removed_opt = g_opt.compress_optimal()
    assert "Sheet1!A2" in g_opt
    assert "Sheet1!A2" not in removed_opt
    # C2 has an outgoing static range edge, so it must stay conservatively excluded from inlining!
    assert "Sheet1!C2" in g_opt
    assert "Sheet1!C2" not in removed_opt
    # Unrelated nodes E1 and F1 still compress!
    assert "Sheet1!E1" in removed_opt
    assert "Sheet1!F1" in removed_opt

    # OptimalCompression projection matches in-place behavior
    g_proj = _build_compression_regression_graph(a2_formula)
    proj = OptimalCompression().project(g_proj)
    assert "Sheet1!A2" in proj
    assert "Sheet1!C2" in proj


def test_require_compression_provenance_short_circuits_on_ranges_containing(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from excel_grapher.grapher.compression import require_compression_provenance

    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "D", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_formula(g, "Sheet1", "A", 2, "=D1")
    _add_leaf(g, "Sheet1", "A", 3, 3.0)
    _add_formula(g, "Sheet1", "C", 2, "=SUM(A1:A3)", is_target=True)
    # Intentionally omit provenance on A2 -> D1 and C2 -> A1:A3: since A2 is in A1:A3,
    # preflight must skip A2 without ever calling get_dependents!
    g.add_edge("Sheet1!A2", "Sheet1!D1")
    g.add_range_edge("Sheet1!C2", "Sheet1!A1:A3")
    g.rebuild_adjacency()

    def boom(*_args: Any, **_kwargs: Any) -> Any:
        raise AssertionError("get_dependents must not be called for range-covered candidates")

    monkeypatch.setattr(g, "get_dependents", boom)
    require_compression_provenance(g)


# ---- 6. Memory measurement tooling -----------------------------------------


def test_measure_graph_memory_accounts_for_range_arrays_and_cold_warm() -> None:
    g, _guard_c1, _direct_p = _build_overlapping_graph()
    # Staging mode includes staging range maps & guarded range edge count
    staging_report = measure_graph_memory(g)
    staging_names = {c.name for c in staging_report.components}
    assert "range_edges_forward" in staging_names
    assert "range_edges_reverse" in staging_names
    assert staging_report.guarded_range_edge_count == 1
    assert staging_report.range_edge_count == 1
    assert staging_report.range_count == 1
    assert staging_report.direct_edge_count == 2
    assert staging_report.edge_count == 3

    # Compact cold vs warm measurement
    g.rebuild_adjacency()
    cw = measure_graph_memory_cold_and_warm(g)
    assert g._spatial_index is None  # did not mutate caller's graph!

    cold_names = {c.name for c in cw.cold.components}
    assert "range_adjacency_csr" in cold_names
    assert "range_index" in cold_names
    assert "spatial_index_forward" not in cold_names
    assert "spatial_index_reverse" not in cold_names
    assert cw.cold.spatial_index_forward_built is False
    assert cw.cold.spatial_index_reverse_built is False

    wf_names = {c.name for c in cw.warm_forward.components}
    assert "spatial_index_forward" in wf_names
    assert "spatial_index_reverse" not in wf_names
    assert cw.warm_forward.spatial_index_forward_built is True
    assert cw.warm_forward.spatial_index_reverse_built is False
    assert cw.forward_index_delta_bytes > 0

    warm_names = {c.name for c in cw.warm.components}
    assert "spatial_index_forward" in warm_names
    assert "spatial_index_reverse" in warm_names
    assert cw.warm.spatial_index_forward_built is True
    assert cw.warm.spatial_index_reverse_built is True
    assert cw.reverse_index_delta_bytes > 0

    # Component totals reconcile cleanly for all three snapshots
    for snap in (cw.cold, cw.warm_forward, cw.warm):
        exclusive = sum(c.exclusive_bytes for c in snap.components)
        assert exclusive + snap.shared_bytes == snap.total_bytes
    assert "spatial index memory delta" in cw.render()
    assert cw.to_dict()["warm"]["guarded_range_edge_count"] == 1


# ---- 7. Scale & deterministic op-count tests -------------------------------


def test_scale_shared_range_scans_once_and_stays_forward_only(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    g = DependencyGraph()
    n_data = 400
    n_consumers = 400
    for r in range(1, n_data + 1):
        _add_leaf(g, "Sheet1", "A", r, float(r))
    for r in range(1, n_consumers + 1):
        _add_formula(g, "Sheet1", "B", r, f"=SUM($A$1:$A${n_data})")
        g.add_range_edge(f"Sheet1!B{r}", f"Sheet1!A1:A{n_data}", provenance=_range_prov())
    g.rebuild_adjacency()

    assert g.range_count() == 1
    assert g.range_edge_count() == n_consumers
    assert g.edge_count() == n_consumers
    assert g.expanded_edge_count() == n_data * n_consumers

    # Reset spatial index and count forward member scans during cycle_report & evaluation_order
    g._spatial_index = None
    scan_calls = 0
    orig_iter = RangeSpatialIndex.iter_member_cell_ids

    def counting_iter(self_idx: RangeSpatialIndex, rect: Any) -> Any:
        nonlocal scan_calls
        scan_calls += 1
        return orig_iter(self_idx, rect)

    monkeypatch.setattr(RangeSpatialIndex, "iter_member_cell_ids", counting_iter)

    report = g.cycle_report()
    assert report.has_must_cycles is False
    assert report.has_may_cycles is False
    assert scan_calls == 1  # single shared range scanned ONCE across 400 consumers!
    assert g._spatial_index is not None
    assert g._spatial_index.forward_built is True
    assert g._spatial_index.reverse_built is False

    scan_calls = 0
    order = g.evaluation_order()
    assert len(order) == n_data + n_consumers
    # 1 scan in cycle_report + 1 scan in evaluation_order (virtual hub memoized in perm!)
    assert scan_calls == 2
    assert g._spatial_index.forward_built is True
    assert g._spatial_index.reverse_built is False


def test_scale_nested_prefix_sums_and_bounded_memory() -> None:
    """SUM($B$2:B2) .. SUM($B$2:B1600) stays O(V + R) in storage and avoids recursion errors."""
    g = DependencyGraph()
    n = 1600
    for r in range(2, n + 1):
        _add_leaf(g, "Sheet1", "B", r, float(r))
    for r in range(2, n + 1):
        _add_formula(g, "Sheet1", "C", r, f"=SUM($B$2:B{r})")
        g.add_range_edge(f"Sheet1!C{r}", f"Sheet1!B2:B{r}", provenance=_range_prov())
    g.rebuild_adjacency()

    # B2:B2 collapsed to 1 direct edge; B2:B3..B2:B1600 are 1598 range edges
    assert g.direct_edge_count() == 1
    assert g.range_edge_count() == n - 2
    assert g.range_count() == n - 2
    assert g.edge_count() == n - 1

    # Cold memory stays linear (~1600 nodes + ~1600 stored edges, NOT ~1.28M edges)
    cw = measure_graph_memory_cold_and_warm(g)
    assert cw.cold.total_bytes < 5 * 1024 * 1024
    assert cw.warm.total_bytes < 10 * 1024 * 1024

    # Forward-only traversals do not build reverse index
    order = g.evaluation_order()
    assert len(order) == 2 * (n - 1)
    assert g._spatial_index is not None
    assert g._spatial_index.forward_built is True
    assert g._spatial_index.reverse_built is False

    # Reverse queries & roots() work accurately
    assert len(g.get_dependents("Sheet1!B2")) == n - 1
    assert len(g.get_dependents(f"Sheet1!B{n}")) == 1
    roots = set(g.roots())
    assert roots == {f"Sheet1!C{r}" for r in range(2, n + 1)}
    assert g._spatial_index.reverse_built is True


def test_scale_sliding_windows_and_adversarial_1d_2d_containment() -> None:
    g = DependencyGraph()
    n = 400
    win = 20
    for r in range(1, n + 1):
        _add_leaf(g, "Sheet1", "A", r, float(r))
        _add_leaf(g, "Sheet1", "B", r, float(r))
    # Sliding windows on column A
    for r in range(win, n + 1):
        lo = r - win + 1
        _add_formula(g, "Sheet1", "C", r, f"=SUM(A{lo}:A{r})")
        g.add_range_edge(f"Sheet1!C{r}", f"Sheet1!A{lo}:A{r}")

    # Adversarial 1D column: one huge span [1, 1_000_000] + many short disjoint spans
    _add_formula(g, "Sheet1", "D", 1, "=SUM(A1:A1000000)")
    g.add_range_edge("Sheet1!D1", "Sheet1!A1:A1000000")
    for k in range(2, 100):
        lo = k * 4
        hi = lo + 1
        _add_formula(g, "Sheet1", "D", k, f"=SUM(A{lo}:A{hi})")
        g.add_range_edge(f"Sheet1!D{k}", f"Sheet1!A{lo}:A{hi}")

    # Adversarial 2D rectangle: one huge vertical span A1:B1000000 + short disjoint 2D rects
    _add_formula(g, "Sheet1", "E", 1, "=SUM(A1:B1000000)")
    g.add_range_edge("Sheet1!E1", "Sheet1!A1:B1000000")
    for k in range(2, 50):
        lo = k * 6
        hi = lo + 2
        _add_formula(g, "Sheet1", "E", k, f"=SUM(A{lo}:B{hi})")
        g.add_range_edge(f"Sheet1!E{k}", f"Sheet1!A{lo}:B{hi}")

    g.rebuild_adjacency()

    # Exact membership checks on middle row 120 (covered by 20 sliding windows, D1, D30, E1, E20)
    deps_a120 = g.get_dependents("Sheet1!A120")
    expected_windows = {f"Sheet1!C{r}" for r in range(120, 120 + win)}
    assert expected_windows <= deps_a120
    assert "Sheet1!D1" in deps_a120
    assert "Sheet1!D30" in deps_a120  # 30*4=120..121
    assert "Sheet1!D29" not in deps_a120
    assert "Sheet1!E1" in deps_a120
    assert "Sheet1!E20" in deps_a120  # 20*6=120..122
    assert "Sheet1!E19" not in deps_a120

    # B120 is covered ONLY by 2D rects E1 and E20 (not column-A ranges!)
    assert g.get_dependents("Sheet1!B120") == frozenset({"Sheet1!E1", "Sheet1!E20"})

    # Evaluation order succeeds and respects all dependencies
    order = g.evaluation_order()
    assert len(order) == len(g)
    _assert_valid_eval_order(g, order)


def test_duplicate_range_edge_merges_guard_and_provenance() -> None:
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "C", 1, 1)
    _add_leaf(g, "Sheet1", "C", 2, 1)
    _add_leaf(g, "Sheet1", "A", 1, 1)
    _add_leaf(g, "Sheet1", "A", 2, 2)
    _add_formula(g, "Sheet1", "B", 1, "=SUM(A1:A2)")
    g1 = intern_guard(Compare(CellRef("Sheet1!C1"), ">", Literal(0)))
    g2 = intern_guard(Compare(CellRef("Sheet1!C2"), ">", Literal(0)))

    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A2", guard=g1, provenance=_range_prov())
    # Re-add with distinct guard and omitted provenance -> OR-guard, provenance kept
    g.add_range_edge("Sheet1!B1", "Sheet1!$A$2:$A$1", guard=g2)
    assert g.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A2") == EdgeAttrs(
        guard=intern_guard(or_guard(g1, g2)), provenance=_range_prov()
    )
    # Re-add unguarded -> unconditional wins, provenance kept
    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A2", guard=None)
    assert g.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A2") == EdgeAttrs(
        guard=None, provenance=_range_prov()
    )


def test_move_node_self_ref_range_and_1x1_collapse() -> None:
    # Self-referencing range host move: A1 = SUM(A1:A3), move A1 -> B5
    g = DependencyGraph()
    _add_formula(g, "Sheet1", "A", 1, "=SUM(A1:A3)")
    _add_leaf(g, "Sheet1", "A", 2, 2)
    _add_leaf(g, "Sheet1", "A", 3, 3)
    g.add_range_edge("Sheet1!A1", "Sheet1!A1:A3", provenance=_range_prov())
    g.rebuild_adjacency()

    g.move_node("Sheet1!A1", "Sheet1!B5")
    assert g.get_range_dependencies("Sheet1!B5") == frozenset({RangeKey("Sheet1!A3:B5")})
    assert g.get_dependencies("Sheet1!B5") == frozenset({"Sheet1!A3", "Sheet1!B5"})

    # 1x1 collapse on move_node: B1 = SUM(A1:A2) where A2 is absent; move A1 -> A2
    g2 = DependencyGraph()
    _add_leaf(g2, "Sheet1", "A", 1, 1)
    _add_formula(g2, "Sheet1", "B", 1, "=SUM(A1:A2)")
    g2.add_range_edge("Sheet1!B1", "Sheet1!A1:A2", provenance=_range_prov())
    g2.rebuild_adjacency()

    g2.move_node("Sheet1!A1", "Sheet1!A2")
    assert g2.range_edge_count() == 0
    assert g2.direct_edge_count() == 1
    assert g2.get_direct_dependencies("Sheet1!B1") == frozenset({"Sheet1!A2"})


def test_replace_node_formula_clears_outgoing_range_edges_and_consistency_validates() -> None:
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 2, 2.0)
    _add_leaf(g, "Sheet1", "A", 3, 3.0)
    _add_formula(g, "Sheet1", "B", 1, "=SUM(A1:A3)")
    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A3", provenance=_range_prov())
    g.rebuild_adjacency()

    # Compact range graph passes validate_consistency cleanly
    g.validate_consistency()

    # Replacing formula with =A1 drops the old range edge and wires the new direct edge
    g.replace_node_formula("Sheet1!B1", "=A1", None)
    assert g.range_edge_count() == 0
    assert g.get_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1"})
    g.validate_consistency()


def test_is_dependency_reachable_shared_range_seen_once(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 2, 2.0)
    _add_formula(g, "Sheet1", "B", 1, "=SUM(A1:A2)")
    _add_formula(g, "Sheet1", "B", 2, "=SUM(A1:A2)")
    _add_formula(g, "Sheet1", "C", 1, "=B1+B2")
    g.add_range_edge("Sheet1!B1", "Sheet1!A1:A2")
    g.add_range_edge("Sheet1!B2", "Sheet1!A1:A2")
    g.add_edge("Sheet1!C1", "Sheet1!B1")
    g.add_edge("Sheet1!C1", "Sheet1!B2")
    g.rebuild_adjacency()

    calls = 0
    orig = RangeSpatialIndex.iter_member_cell_ids

    def count_iter(self_idx: RangeSpatialIndex, rect: Any) -> Any:
        nonlocal calls
        calls += 1
        return orig(self_idx, rect)

    monkeypatch.setattr(RangeSpatialIndex, "iter_member_cell_ids", count_iter)
    assert g._is_dependency_reachable("Sheet1!C1", "Sheet1!Z9") is False
    assert calls == 1  # shared range A1:A2 expanded once even though reached via B1 and B2!
    assert g._is_dependency_reachable("Sheet1!C1", "Sheet1!A2") is True


# ---- 8. Review regression tests (PR #1182 findings 2-5) --------------------


def _collect_ast_logical_deps(
    cur: AstNode, anchor: str, g: DependencyGraph, deps: set[str]
) -> None:
    if isinstance(cur, CellRefNode):
        resolved = resolve_cell_ref(cur.ref, anchor)
        if resolved in g:
            deps.add(resolved)
        return
    if isinstance(cur, RangeNode):
        s = resolve_cell_ref(cur.start_ref, anchor)
        e = resolve_cell_ref(cur.end_ref, anchor)
        parsed = parse_node_key(f"{s}:{e}")
        if isinstance(parsed, CellKey):
            if parsed in g:
                deps.add(parsed)
        elif isinstance(parsed, RangeKey):
            deps.update(g.range_members(parsed))
        return
    if isinstance(cur, FunctionCallNode):
        for arg in cur.args:
            _collect_ast_logical_deps(arg, anchor, g, deps)
        return
    if isinstance(cur, BinaryOpNode):
        _collect_ast_logical_deps(cur.left, anchor, g, deps)
        _collect_ast_logical_deps(cur.right, anchor, g, deps)
        return
    if isinstance(cur, UnaryOpNode):
        _collect_ast_logical_deps(cur.operand, anchor, g, deps)


def _expected_logical_deps_from_formula_asts(g: DependencyGraph) -> dict[str, frozenset[str]]:
    """Independently derive expected logical cell dependencies from each node's `formula_ast`."""
    expected: dict[str, frozenset[str]] = {}
    for key in g:
        node = g.get_node(key)
        if node is None or node.formula_ast is None:
            expected[key] = frozenset()
            continue
        deps: set[str] = set()
        _collect_ast_logical_deps(node.formula_ast, node.address or key, g, deps)
        expected[key] = frozenset(deps)
    return expected


def _assert_matches_independent_ast_topology(g: DependencyGraph) -> None:
    expected_deps = _expected_logical_deps_from_formula_asts(g)
    expected_rev: dict[str, set[str]] = {k: set() for k in g}
    for src, deps in expected_deps.items():
        for dst in deps:
            expected_rev[dst].add(src)
    for k in g:
        assert g.get_dependencies(k) == expected_deps[k], f"deps mismatch at {k}"
        assert g.get_dependents(k) == frozenset(expected_rev[k]), f"dependents mismatch at {k}"


def test_traversal_peak_memory_stays_bounded_on_nested_prefix_sums() -> None:
    """cycle_report and evaluation_order stream hub members without quadratic peak allocation."""
    g = DependencyGraph()
    n = 1600
    _add_leaf(g, "Sheet1", "Z", 1, 1.0)
    for r in range(2, n + 1):
        _add_leaf(g, "Sheet1", "B", r, float(r))
    for r in range(2, n + 1):
        _add_formula(g, "Sheet1", "C", r, f"=SUM($B$2:B{r})")
        g.add_range_edge(f"Sheet1!C{r}", f"Sheet1!B2:B{r}", provenance=_range_prov())
    # Add one guarded direct edge so cycle_report exercises BOTH uncond and all-edges SCC passes
    _add_formula(g, "Sheet1", "D", 1, "=IF(Z1=1,B2,0)")
    g.add_edge("Sheet1!D1", "Sheet1!Z1")
    g.add_edge(
        "Sheet1!D1",
        "Sheet1!B2",
        guard=intern_guard(Compare(CellRef("Sheet1!Z1"), "=", Literal(1))),
    )
    g.rebuild_adjacency()

    # Warm forward index once, then verify both traversals allocate O(V + R), not O(N^2) (~40 MiB)
    g._get_spatial_index().build_forward()
    tracemalloc.start()
    try:
        tracemalloc.reset_peak()
        report = g.cycle_report()
        _, peak_cycle = tracemalloc.get_traced_memory()
        assert report.has_must_cycles is False
        assert report.has_may_cycles is False

        tracemalloc.reset_peak()
        order = g.evaluation_order()
        _, peak_order = tracemalloc.get_traced_memory()
        assert len(order) == len(g)
    finally:
        tracemalloc.stop()

    assert peak_cycle < 5 * 1024 * 1024, (
        f"cycle_report peak too high: {peak_cycle / 1024**2:.2f} MiB"
    )
    assert peak_order < 5 * 1024 * 1024, (
        f"evaluation_order peak too high: {peak_order / 1024**2:.2f} MiB"
    )

    # Also test a deep chain of simultaneously active nested range hubs on evaluation_order's stack
    g_chain = DependencyGraph()
    m = 500
    _add_leaf(g_chain, "Sheet1", "A", 1, 1.0)
    for r in range(2, m + 1):
        _add_formula(g_chain, "Sheet1", "A", r, f"=SUM($A$1:A{r - 1})")
        g_chain.add_range_edge(f"Sheet1!A{r}", f"Sheet1!A1:A{r - 1}", provenance=_range_prov())
    g_chain.rebuild_adjacency()
    g_chain._get_spatial_index().build_forward()
    tracemalloc.start()
    try:
        tracemalloc.reset_peak()
        chain_order = g_chain.evaluation_order()
        _, peak_chain = tracemalloc.get_traced_memory()
    finally:
        tracemalloc.stop()
    assert len(chain_order) == m
    assert peak_chain < 4 * 1024 * 1024, (
        f"nested-chain evaluation_order peak too high: {peak_chain / 1024**2:.2f} MiB"
    )


def test_identity_compression_rewrites_guards_preserving_cycle_report() -> None:
    """Identity forwarding rewrites direct and range guards referencing the removed transit."""

    def _build() -> DependencyGraph:
        g = DependencyGraph()
        _add_leaf(g, "Sheet1", "C", 1, 0.0)
        _add_formula(g, "Sheet1", "B", 1, "=C1")
        _add_leaf(g, "Sheet1", "A", 1, 1.0)
        _add_formula(g, "Sheet1", "A", 2, "=IF(B1=1,SUM(A1:A3),0)", is_target=True)
        _add_leaf(g, "Sheet1", "A", 3, 2.0)
        _add_formula(g, "Sheet1", "D", 2, "=IF(B1=1,D2,0)", is_target=True)

        cond = intern_guard(Compare(CellRef("Sheet1!B1"), "=", Literal(1)))
        g.add_edge("Sheet1!B1", "Sheet1!C1", provenance=_direct_prov("=Sheet1!C1", "Sheet1!C1"))
        g.add_edge(
            "Sheet1!A2",
            "Sheet1!B1",
            provenance=_direct_prov("=IF(Sheet1!B1=1,SUM(Sheet1!A1:A3),0)", "Sheet1!B1"),
        )
        g.add_range_edge("Sheet1!A2", "Sheet1!A1:A3", guard=cond, provenance=_range_prov())
        g.add_edge(
            "Sheet1!D2",
            "Sheet1!B1",
            provenance=_direct_prov("=IF(Sheet1!B1=1,Sheet1!D2,0)", "Sheet1!B1"),
        )
        g.add_edge(
            "Sheet1!D2",
            "Sheet1!D2",
            guard=cond,
            provenance=_direct_prov("=IF(Sheet1!B1=1,Sheet1!D2,0)", "Sheet1!D2"),
        )
        g.rebuild_adjacency()
        return g

    env_zero = constraints_to_cell_type_env({"Sheet1!C1": TypingLiteral[0]}, {})
    expected_guard = intern_guard(Compare(CellRef("Sheet1!C1"), "=", Literal(1)))

    baseline = _build()
    assert baseline.cycle_report(cell_type_env=env_zero).has_may_cycles is False
    assert baseline.cycle_report().has_may_cycles is True

    for method in ("compress_identity_transits", "compress_optimal"):
        g = _build()
        removed = getattr(g, method)()
        assert "Sheet1!B1" in removed
        assert "Sheet1!B1" not in g
        a2_node = g.get_node("Sheet1!A2")
        assert a2_node is not None
        assert a2_node.normalized_formula == "=IF(Sheet1!C1=1,SUM(Sheet1!A1:A3),0)"
        assert g.get_range_edge_attrs("Sheet1!A2", "Sheet1!A1:A3").guard == expected_guard
        assert g.get_direct_edge_attrs("Sheet1!D2", "Sheet1!D2").guard == expected_guard
        # Cycle classification matches baseline (refuted when C1=0, feasible when unconstrained)
        assert g.cycle_report(cell_type_env=env_zero).has_may_cycles is False
        assert g.cycle_report().has_may_cycles is True

    # Conservative fallback: if a guard holds a RangeRef covering the transit, skip compressing it
    g_rref = DependencyGraph()
    _add_leaf(g_rref, "Sheet1", "C", 1, 0.0)
    _add_formula(g_rref, "Sheet1", "B", 1, "=C1")
    _add_leaf(g_rref, "Sheet1", "A", 1, 1.0)
    _add_formula(g_rref, "Sheet1", "A", 2, "=IF(B1=1,SUM(A1:A3),0)", is_target=True)
    _add_leaf(g_rref, "Sheet1", "A", 3, 2.0)
    g_rref.add_edge("Sheet1!B1", "Sheet1!C1", provenance=_direct_prov("=Sheet1!C1", "Sheet1!C1"))
    g_rref.add_edge(
        "Sheet1!A2",
        "Sheet1!B1",
        provenance=_direct_prov("=IF(Sheet1!B1=1,SUM(Sheet1!A1:A3),0)", "Sheet1!B1"),
    )
    g_rref.add_range_edge(
        "Sheet1!A2",
        "Sheet1!A1:A3",
        guard=intern_guard(Compare(RangeRef("Sheet1!B1:B2"), "=", Literal(1))),
        provenance=_range_prov(),
    )
    g_rref.rebuild_adjacency()
    assert g_rref.compress_identity_transits() == []
    assert "Sheet1!B1" in g_rref


def test_move_node_splitting_interned_rectangle_preserves_all_references() -> None:
    """Moving one corner of differently oriented refs to the same rectangle keeps both targets."""
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 2, 2.0)
    _add_leaf(g, "Sheet1", "B", 1, 3.0)
    _add_leaf(g, "Sheet1", "B", 2, 4.0)
    _add_formula(g, "Sheet1", "E", 1, "=SUM(A1:B2)+SUM(B1:A2)")
    # Both A1:B2 and B1:A2 canonicalize to Sheet1!A1:B2
    g.add_range_edge("Sheet1!E1", "Sheet1!A1:B2", provenance=_range_prov())
    g.add_range_edge("Sheet1!E1", "Sheet1!B1:A2", provenance=_range_prov())
    g.rebuild_adjacency()
    assert g.range_count() == 1
    _assert_matches_independent_ast_topology(g)

    g.move_node("Sheet1!A1", "Sheet1!D1")
    e1 = g.get_node("Sheet1!E1")
    assert e1 is not None
    assert e1.normalized_formula == "=SUM(Sheet1!D1:B2)+SUM(Sheet1!B1:A2)"
    assert g.get_range_dependencies("Sheet1!E1") == frozenset(
        {RangeKey("Sheet1!A1:B2"), RangeKey("Sheet1!B1:D2")}
    )
    assert g.get_dependents("Sheet1!A2") == frozenset({"Sheet1!E1"})
    assert g.get_dependents("Sheet1!D1") == frozenset({"Sheet1!E1"})
    _assert_matches_independent_ast_topology(g)
    assert all(
        issue.to_key is not None and issue.to_key not in g for issue in g.consistency_issues()
    )

    # Split where one occurrence collapses to 1x1 while the other remains a range:
    # A1:B2 -> B2:B2 (direct edge to B2) while B1:A2 stays A1:B2
    g2 = DependencyGraph()
    _add_leaf(g2, "Sheet1", "A", 1, 1.0)
    _add_leaf(g2, "Sheet1", "A", 2, 2.0)
    _add_leaf(g2, "Sheet1", "B", 1, 3.0)
    _add_formula(g2, "Sheet1", "E", 1, "=SUM(A1:B2)+SUM(B1:A2)")
    g2.add_range_edge("Sheet1!E1", "Sheet1!A1:B2", provenance=_range_prov())
    g2.rebuild_adjacency()

    g2.move_node("Sheet1!A1", "Sheet1!B2")
    assert g2.get_direct_dependencies("Sheet1!E1") == frozenset({"Sheet1!B2"})
    assert g2.get_range_dependencies("Sheet1!E1") == frozenset({RangeKey("Sheet1!A1:B2")})
    _assert_matches_independent_ast_topology(g2)
    assert all(
        issue.to_key is not None and issue.to_key not in g2 for issue in g2.consistency_issues()
    )


def test_long_guarded_cycle_600_nodes_matches_expanded_oracle() -> None:
    """600-formula guarded cycle with virtual hubs (~1,200 depth) avoids RecursionError."""
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "Z", 1, 1.0)
    m = 600
    for r in range(1, m + 1):
        _add_leaf(g, "Sheet1", "B", r, 0.0)
        nxt = 1 if r == m else r + 1
        formula = f"=IF(Z1=1,SUM(A{nxt}:B{nxt}),0)" if r == 1 else f"=SUM(A{nxt}:B{nxt})"
        _add_formula(g, "Sheet1", "A", r, formula)
    guard = intern_guard(Compare(CellRef("Sheet1!Z1"), "=", Literal(1)))
    g.add_edge("Sheet1!A1", "Sheet1!Z1")
    for r in range(1, m + 1):
        nxt = 1 if r == m else r + 1
        g.add_range_edge(
            f"Sheet1!A{r}",
            f"Sheet1!A{nxt}:B{nxt}",
            guard=guard if r == 1 else None,
            provenance=_range_prov(),
        )
    g.rebuild_adjacency()

    oracle = _expand_oracle(g)
    rep_compact = g.cycle_report()
    rep_oracle = oracle.cycle_report()
    assert rep_compact.has_must_cycles is False
    assert rep_compact.has_may_cycles is True
    assert rep_compact.may_cycles == rep_oracle.may_cycles
    assert len(rep_compact.may_cycles) == 1
    assert len(rep_compact.may_cycles[0]) == m
    assert rep_compact.example_may_cycle_path is not None
    assert len(rep_compact.example_may_cycle_path) == m + 1
    assert rep_compact.example_may_cycle_path[0] == rep_compact.example_may_cycle_path[-1]

    # Refuting Z1=0 clears the 600-cell may-cycle on both compact and expanded graphs
    env_refuted = constraints_to_cell_type_env({"Sheet1!Z1": TypingLiteral[0]}, {})
    assert g.cycle_report(cell_type_env=env_refuted).has_may_cycles is False
    assert oracle.cycle_report(cell_type_env=env_refuted).has_may_cycles is False


def test_move_node_split_rectangle_recomputes_per_occurrence_guards() -> None:
    """Splitting an interned rectangle under IF preserves per-occurrence guards without false must-cycles."""
    # Exact repro: C1 = IF(Z1=1,SUM(A1:B2),0)+SUM(B1:A2). Moving A1->D1 puts C1 inside B1:D2,
    # which is guarded by Z1=1 (NOT unconditional!).
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "Z", 1, 0.0)
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 2, 2.0)
    _add_leaf(g, "Sheet1", "B", 1, 3.0)
    _add_leaf(g, "Sheet1", "B", 2, 4.0)
    _add_formula(g, "Sheet1", "C", 1, "=IF(Z1=1,SUM(A1:B2),0)+SUM(B1:A2)")
    cond_z1 = intern_guard(Compare(CellRef("Sheet1!Z1"), "=", Literal(1)))
    g.add_edge("Sheet1!C1", "Sheet1!Z1")
    g.add_range_edge("Sheet1!C1", "Sheet1!A1:B2", guard=cond_z1, provenance=_range_prov())
    g.add_range_edge("Sheet1!C1", "Sheet1!B1:A2", guard=None, provenance=_range_prov())
    g.rebuild_adjacency()

    # Before move: both canonicalized to A1:B2, merged guard is None, and C1 is outside A1:B2.
    assert g.get_range_edge_attrs("Sheet1!C1", "Sheet1!A1:B2").guard is None
    assert g.cycle_report().has_must_cycles is False
    assert g.cycle_report().has_may_cycles is False

    g.move_node("Sheet1!A1", "Sheet1!D1")
    assert g.get_range_dependencies("Sheet1!C1") == frozenset(
        {RangeKey("Sheet1!A1:B2"), RangeKey("Sheet1!B1:D2")}
    )
    assert g.get_range_edge_attrs("Sheet1!C1", "Sheet1!B1:D2").guard == cond_z1
    assert g.get_range_edge_attrs("Sheet1!C1", "Sheet1!A1:B2").guard is None

    # With Z1 constrained to 0, the guarded self-reference is refuted (no must- or may-cycle)
    env_zero = constraints_to_cell_type_env({"Sheet1!Z1": TypingLiteral[0]}, {})
    rep_zero = g.cycle_report(cell_type_env=env_zero)
    assert rep_zero.has_must_cycles is False
    assert rep_zero.has_may_cycles is False

    # Unconstrained Z1: guarded may-cycle {C1}, NOT an unconditional must-cycle
    rep_unconstrained = g.cycle_report()
    assert rep_unconstrained.has_must_cycles is False
    assert rep_unconstrained.has_may_cycles is True
    assert rep_unconstrained.may_cycles == [{"Sheet1!C1"}]

    # Also test THEN vs ELSE split: C1 = IF(Z1=1,SUM(A1:B2),SUM(B1:A2))
    g_else = DependencyGraph()
    _add_leaf(g_else, "Sheet1", "Z", 1, 0.0)
    _add_leaf(g_else, "Sheet1", "A", 1, 1.0)
    _add_leaf(g_else, "Sheet1", "A", 2, 2.0)
    _add_leaf(g_else, "Sheet1", "B", 1, 3.0)
    _add_leaf(g_else, "Sheet1", "B", 2, 4.0)
    _add_formula(g_else, "Sheet1", "C", 1, "=IF(Z1=1,SUM(A1:B2),SUM(B1:A2))")
    g_else.add_edge("Sheet1!C1", "Sheet1!Z1")
    g_else.add_range_edge("Sheet1!C1", "Sheet1!A1:B2", guard=cond_z1, provenance=_range_prov())
    g_else.add_range_edge(
        "Sheet1!C1", "Sheet1!B1:A2", guard=intern_guard(Not(cond_z1)), provenance=_range_prov()
    )
    g_else.rebuild_adjacency()

    g_else.move_node("Sheet1!A1", "Sheet1!D1")
    assert g_else.get_range_edge_attrs("Sheet1!C1", "Sheet1!B1:D2").guard == cond_z1
    assert g_else.get_range_edge_attrs("Sheet1!C1", "Sheet1!A1:B2").guard == intern_guard(
        Not(cond_z1)
    )
    assert g_else.cycle_report(cell_type_env=env_zero).has_may_cycles is False
    assert g_else.cycle_report(cell_type_env=env_zero).has_must_cycles is False


def test_compression_defers_forward_snapshot_avoiding_quadratic_node_copies(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Repeated transit/inline removals must not snapshot `tuple(self._nodes)` per removal."""
    g = DependencyGraph()
    # One unrelated range edge that activates the reverse containment index during compression
    _add_leaf(g, "Sheet1", "Z", 1, 1.0)
    _add_leaf(g, "Sheet1", "Z", 2, 2.0)
    _add_formula(g, "Sheet1", "Z", 3, "=SUM(Z1:Z2)", is_target=True)
    g.add_range_edge("Sheet1!Z3", "Sheet1!Z1:Z2", provenance=_range_prov())

    # 120 independent identity transits: A{r} -> B{r} (=A{r}) -> C{r} (=B{r}+1, target)
    n_transits = 120
    for r in range(1, n_transits + 1):
        _add_leaf(g, "Sheet1", "A", r, float(r))
        _add_formula(g, "Sheet1", "B", r, f"=A{r}")
        _add_formula(g, "Sheet1", "C", r, f"=B{r}+1", is_target=True)
        g.add_edge(
            f"Sheet1!B{r}", f"Sheet1!A{r}", provenance=_direct_prov(f"=Sheet1!A{r}", f"Sheet1!A{r}")
        )
        g.add_edge(
            f"Sheet1!C{r}",
            f"Sheet1!B{r}",
            provenance=_direct_prov(f"=Sheet1!B{r}+1", f"Sheet1!B{r}"),
        )
    g.rebuild_adjacency()

    forward_builds = 0
    eager_snapshots = 0
    orig_build_forward = RangeSpatialIndex.build_forward
    orig_invalidate = RangeSpatialIndex.invalidate_forward

    def counting_build_forward(self_idx: RangeSpatialIndex) -> None:
        nonlocal forward_builds
        forward_builds += 1
        orig_build_forward(self_idx)

    def counting_invalidate(self_idx: RangeSpatialIndex, cell_keys: Any = None) -> None:
        nonlocal eager_snapshots
        if cell_keys is not None:
            eager_snapshots += 1
        orig_invalidate(self_idx, cell_keys)

    monkeypatch.setattr(RangeSpatialIndex, "build_forward", counting_build_forward)
    monkeypatch.setattr(RangeSpatialIndex, "invalidate_forward", counting_invalidate)

    # Verify reverse-only compression never builds the forward index or eagerly snapshots _nodes
    g_id = g.copy()
    removed_id = g_id.compress_identity_transits()
    assert len(removed_id) == n_transits
    assert forward_builds == 0
    assert eager_snapshots == 0

    g_opt = g.copy()
    removed_opt = g_opt.compress_optimal()
    assert len(removed_opt) == n_transits
    assert forward_builds == 0
    assert eager_snapshots == 0

    # Verify deferred refresh still returns accurate members when a forward lookup DOES happen
    g_mid = g.copy()
    g_mid._ensure_staging()
    idx = g_mid._get_spatial_index()
    assert idx.has_containing_range("Sheet1", 1, 26) is True
    assert idx.forward_built is False
    idx.invalidate_forward()
    assert idx._cell_keys == ()
    assert g_mid.range_members("Sheet1!Z1:Z2") == frozenset({"Sheet1!Z1", "Sheet1!Z2"})


def test_evaluation_order_is_independent_of_range_and_formula_insertion_order() -> None:
    """Reversing insertion order of formulas and range edges yields identical evaluation_order."""

    def _build(*, reverse: bool, sheet_order: list[str] | None) -> DependencyGraph:
        g = DependencyGraph()
        g.sheet_order = sheet_order
        leaves = [
            ("Sheet2", "A", 1),
            ("Sheet2", "A", 2),
            ("Sheet1", "A", 1),
            ("Sheet1", "A", 2),
            ("Sheet1", "B", 1),
            ("Sheet1", "B", 2),
        ]
        if reverse:
            leaves = list(reversed(leaves))
        for sh, col, row in leaves:
            _add_leaf(g, sh, col, row, 1.0)

        formulas: list[tuple[str, str, int, str, list[str]]] = [
            ("Sheet1", "D", 1, "=SUM(A1:A2)", ["Sheet1!A1:A2"]),
            ("Sheet1", "D", 2, "=SUM(B1:B2)", ["Sheet1!B1:B2"]),
            ("Sheet1", "D", 3, "=SUM(Sheet2!A1:A2)", ["Sheet2!A1:A2"]),
        ]
        if reverse:
            formulas = list(reversed(formulas))
        formulas.append(
            (
                "Sheet1",
                "E",
                1,
                "=SUM(A1:A2)+SUM(B1:B2)+SUM(Sheet2!A1:A2)",
                ["Sheet1!A1:A2", "Sheet1!B1:B2", "Sheet2!A1:A2"],
            )
        )
        for sh, col, row, formula, ranges in formulas:
            _add_formula(g, sh, col, row, formula)
            for rk in reversed(ranges) if reverse else ranges:
                g.add_range_edge(f"{sh}!{col}{row}", rk, provenance=_range_prov())
        g.rebuild_adjacency()
        return g

    for sheet_order in (None, ["Sheet1", "Sheet2"], ["Sheet2", "Sheet1"]):
        g_fwd = _build(reverse=False, sheet_order=sheet_order)
        g_rev = _build(reverse=True, sheet_order=sheet_order)
        # Confirm internal range registration order actually differed
        assert g_fwd._range_keys != g_rev._range_keys
        order_fwd = g_fwd.evaluation_order()
        order_rev = g_rev.evaluation_order()
        assert order_fwd == order_rev
        _assert_valid_eval_order(g_fwd, order_fwd)


def test_range_ref_guard_round_trips_through_json_and_pickle() -> None:
    """Range edges carrying `RangeRef` guards round-trip cleanly across JSON and pickle."""
    g = DependencyGraph()
    _add_leaf(g, "Sheet1", "A", 1, 1.0)
    _add_leaf(g, "Sheet1", "A", 2, 2.0)
    _add_leaf(g, "Sheet1", "B", 1, 1.0)
    _add_leaf(g, "Sheet1", "B", 2, 0.0)
    _add_formula(g, "Sheet1", "C", 1, "=SUM(IF(B1:B2=1,A1:A2,0))")
    rguard = intern_guard(Compare(RangeRef("Sheet1!B1:B2"), "=", Literal(1)))
    g.add_range_edge("Sheet1!C1", "Sheet1!A1:A2", guard=rguard, provenance=_range_prov())
    g.rebuild_adjacency()

    from_json = dependency_graph_from_json(dependency_graph_to_json(g))
    assert from_json.get_range_edge_attrs("Sheet1!C1", "Sheet1!A1:A2").guard == rguard

    from_pickle = loads_graph_blob(dumps_graph_blob(g))
    assert from_pickle.get_range_edge_attrs("Sheet1!C1", "Sheet1!A1:A2").guard == rguard
