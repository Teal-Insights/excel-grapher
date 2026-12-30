"""Tests for issue #1170: quoted-key fast path and builder edge normalization."""

from __future__ import annotations

import time
from pathlib import Path

import pytest
import xlsxwriter

from excel_grapher.core import address_keys as address_keys_mod
from excel_grapher.grapher import builder as builder_mod
from excel_grapher.grapher import create_dependency_graph
from excel_grapher.grapher import graph as graph_mod
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.grapher.guard import CellRef, Compare, Literal, or_guard
from excel_grapher.grapher.node import Node


def _make_quoted_sheet_workbook(path: Path) -> None:
    wb = xlsxwriter.Workbook(path)
    ws_orig = wb.add_worksheet("New_Debt (Original Currency)")
    ws_dom = wb.add_worksheet("New_Debt (Domestic Currency)")
    ws_apost = wb.add_worksheet("It's Data")
    ws_plain = wb.add_worksheet("Debt")

    for r in range(1, 21):
        ws_plain.write_number(r - 1, 0, float(r))
    ws_apost.write_number(0, 0, 1.0)
    ws_apost.write_number(1, 0, 2.0)

    # Constant formula (0 deps) to exercise the post-edge leaf check without normalize_key
    ws_orig.write_formula(0, 0, "=1+1")
    # Range + cross-sheet direct refs + conditional guard across quoted/unquoted sheets
    ws_orig.write_formula(1, 0, "=SUM(Debt!A1:A20)+'It''s Data'!A1")
    ws_dom.write_formula(
        0,
        0,
        "=IF('It''s Data'!A2>0,'New_Debt (Original Currency)'!A2,'New_Debt (Original Currency)'!A1)",
    )
    wb.close()


@pytest.mark.parametrize("capture_provenance", [False, True])
def test_create_dependency_graph_does_not_renormalize_builder_edges(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capture_provenance: bool,
) -> None:
    """Builder edge insertion and leaf checks must not call `normalize_key`."""
    excel_path = tmp_path / f"quoted_edges_{capture_provenance}.xlsx"
    _make_quoted_sheet_workbook(excel_path)

    normalize_calls: list[str] = []
    original_normalize = address_keys_mod.normalize_key

    def counting_normalize(key: str) -> str:
        normalize_calls.append(key)
        return original_normalize(key)

    monkeypatch.setattr(address_keys_mod, "normalize_key", counting_normalize)
    monkeypatch.setattr(graph_mod, "normalize_key", counting_normalize)
    monkeypatch.setattr(builder_mod, "normalize_key", counting_normalize)

    graph = create_dependency_graph(
        excel_path,
        ["'New_Debt (Domestic Currency)'!A1"],
        load_values=False,
        capture_dependency_provenance=capture_provenance,
    )

    assert normalize_calls == [], (
        f"Expected 0 normalize_key calls during create_dependency_graph, "
        f"got {len(normalize_calls)}: {normalize_calls[:10]}"
    )

    # Sanity-check graph topology, guards, leaf classification, and provenance
    monkeypatch.undo()
    dom_a1 = "'New_Debt (Domestic Currency)'!A1"
    orig_a1 = "'New_Debt (Original Currency)'!A1"
    orig_a2 = "'New_Debt (Original Currency)'!A2"
    apost_a1 = "'It''s Data'!A1"
    apost_a2 = "'It''s Data'!A2"

    assert graph.get_dependencies(dom_a1) == frozenset({orig_a1, orig_a2, apost_a2})
    assert graph.get_edge_guard(dom_a1, orig_a2) is not None
    assert graph.get_edge_guard(dom_a1, apost_a2) is None
    assert graph.get_dependencies(orig_a2) == frozenset(
        {*(f"Debt!A{r}" for r in range(1, 21)), apost_a1}
    )
    orig_a1_node = graph.get_node(orig_a1)
    assert orig_a1_node is not None and orig_a1_node.is_leaf is True
    if capture_provenance:
        prov = graph.get_edge_attrs(orig_a2, "Debt!A5").provenance
        assert prov is not None
        assert DependencyCause.static_range in prov.causes


@pytest.mark.parametrize(
    ("sheet_name", "attr_text", "expected_a1", "expected_b1"),
    [
        ("Sheet1", "Sheet1!$A$01", "Sheet1!A1", "Sheet1!B1"),
        ("My Sheet", "'My Sheet'!$A$01", "'My Sheet'!A1", "'My Sheet'!B1"),
    ],
)
def test_defined_name_target_with_leading_zero_row_preserves_edges(
    tmp_path: Path,
    sheet_name: str,
    attr_text: str,
    expected_a1: str,
    expected_b1: str,
) -> None:
    """Defined-name targets like `$A$01` must canonicalize before builder edge insertion."""
    excel_path = tmp_path / "named_target_leading_zero.xlsx"
    wb = xlsxwriter.Workbook(excel_path)
    ws = wb.add_worksheet(sheet_name)
    ws.write_formula(0, 0, "=B1")
    ws.write_number(0, 1, 2.0)
    wb.define_name("MyCell", f"={attr_text}")
    wb.close()

    graph = create_dependency_graph(excel_path, ["MyCell"], load_values=False)

    assert expected_a1 in graph
    assert expected_b1 in graph
    assert graph.get_dependencies(expected_a1) == frozenset({expected_b1})
    assert graph.edge_count() == 1
    node_a1 = graph.get_node(expected_a1)
    assert node_a1 is not None and node_a1.is_leaf is False


def test_defined_name_formula_ref_with_leading_zero_row_preserves_edges(tmp_path: Path) -> None:
    """Defined names referenced in formulas with `$B$01` must canonicalize edge targets."""
    excel_path = tmp_path / "named_ref_leading_zero.xlsx"
    wb = xlsxwriter.Workbook(excel_path)
    ws = wb.add_worksheet("My Sheet")
    ws.write_formula(0, 0, "=MyInput+1")
    ws.write_number(0, 1, 5.0)
    wb.define_name("MyInput", "='My Sheet'!$B$01")
    wb.close()

    graph = create_dependency_graph(excel_path, ["'My Sheet'!A1"], load_values=False)

    assert graph.get_dependencies("'My Sheet'!A1") == frozenset({"'My Sheet'!B1"})
    assert graph.edge_count() == 1


def test_add_edge_normalized_matches_add_edge_semantics() -> None:
    """`_add_edge_normalized` must merge guards, merge provenance, and rehydrate CSR."""
    g = DependencyGraph()
    src = "'New_Debt (Original Currency)'!F24"
    dst = "'Macro and Market Data'!D158"
    g.add_node(Node(sheet="New_Debt (Original Currency)", column="F", row=24))
    g.add_node(Node(sheet="Macro and Market Data", column="D", row=158))

    g1 = Compare(CellRef("Debt!A1"), "=", Literal(1))
    g2 = Compare(CellRef("Debt!A1"), "=", Literal(2))
    p1 = EdgeProvenance(causes=DependencyCause.direct_ref)
    p2 = EdgeProvenance(causes=DependencyCause.static_range)

    g._add_edge_normalized(src, dst, guard=g1, provenance=p1)
    g._add_edge_normalized(src, dst, guard=g2, provenance=p2)
    assert g.get_edge_guard(src, dst) == or_guard(g1, g2)
    prov = g.get_edge_attrs(src, dst).provenance
    assert prov is not None
    assert prov.causes == (DependencyCause.direct_ref | DependencyCause.static_range)

    # Compact to CSR, then add an unconditional edge to verify staging rehydration
    g.rebuild_adjacency()
    g._add_edge_normalized(src, dst, guard=None)
    assert g.get_edge_guard(src, dst) is None
    prov_after = g.get_edge_attrs(src, dst).provenance
    assert prov_after is not None
    assert prov_after.causes == (DependencyCause.direct_ref | DependencyCause.static_range)


def test_add_edge_quoted_canonical_keys_avoid_slow_parse(monkeypatch: pytest.MonkeyPatch) -> None:
    """Public `add_edge` on quoted canonical keys must stay on the `normalize_key` fast path."""

    def _fail(*_args: object, **_kwargs: object) -> object:
        raise AssertionError("Expected quoted fast path in normalize_key, but slow path ran")

    monkeypatch.setattr(address_keys_mod, "parse_node_key", _fail)
    monkeypatch.setattr(address_keys_mod, "split_address_on_colon", _fail)
    monkeypatch.setattr(address_keys_mod, "_split_top_level_comma", _fail)
    monkeypatch.setattr(address_keys_mod, "parse_address", _fail)

    g = DependencyGraph()
    src = "'New_Debt (Original Currency)'!F24"
    dst = "'Macro and Market Data'!D158"
    g.add_edge(src, dst)
    assert g.get_dependencies(src) == frozenset({dst})


@pytest.mark.slow
def test_add_edge_quoted_sheet_performance_matches_unquoted() -> None:
    """`DependencyGraph.add_edge` on quoted canonical keys must match unquoted speed."""
    n = 5_000
    unquoted_pairs = [(f"Debt!F{i}", f"Debt!A{i}") for i in range(1, n + 1)]
    quoted_pairs = [
        (f"'New_Debt (Original Currency)'!F{i}", f"'Macro and Market Data'!D{i}")
        for i in range(1, n + 1)
    ]

    g_unquoted = DependencyGraph()
    t0 = time.perf_counter()
    for frm, to in unquoted_pairs:
        g_unquoted.add_edge(frm, to)
    unquoted_s = time.perf_counter() - t0

    g_quoted = DependencyGraph()
    t1 = time.perf_counter()
    for frm, to in quoted_pairs:
        g_quoted.add_edge(frm, to)
    quoted_s = time.perf_counter() - t1

    # Before the quoted fast path, quoted add_edge is ~22x slower than unquoted.
    # Allow a generous 4x ceiling to stay resilient to CI jitter while guarding parity.
    assert quoted_s <= max(unquoted_s * 4.0, unquoted_s + 0.02), (
        f"Expected quoted add_edge ({quoted_s:.4f}s) to be comparable to "
        f"unquoted ({unquoted_s:.4f}s); ratio={quoted_s / max(unquoted_s, 1e-9):.1f}x"
    )
