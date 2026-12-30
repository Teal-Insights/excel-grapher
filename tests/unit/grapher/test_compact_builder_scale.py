"""End-to-end regression, op-count, replace/consistency, and scale tests (#1180).

Covers all acceptance criteria for compact shape-level extraction:
1. Compact provenance with `capture_dependency_provenance=True` (no per-member
   static-range provenance dict expansion, interned `static_range`, independent
   direct-ref spans, bit-for-bit overlapping logical provenance).
2. Regression tests:
   (a) Two copies of the same `CHOOSE` R1C1 shape with different selector domains
       (integer vs fractional).
   (b) `=VLOOKUP(1, C1:E3, 3, FALSE)` rejected under `max_range_cells=6`
       (original table area checked before narrowing).
   (c) Ordinary empty cells inside a range are materialized while `blank_ranges`
       and `max_depth`-truncated cells are omitted.
   (d) BFS never constructs `_spatial_index` mid-build and deduplicates queued
       cells via `enqueued`.
3. `replace_node_formula` (graph-only and workbook-backed `_merge_extracted_subgraph`)
   preserves compact range edges and stored metadata without re-expanding;
   `validate_consistency` validates compact range edges without expanding.
4. Deterministic op-count & memory scale tests for shared absolute ranges,
   shifted relative ranges, nested prefix sums, sliding windows, provenance
   enabled vs disabled, and a quoted-sheet #1168 reproducer.
"""

from __future__ import annotations

import tracemalloc
from pathlib import Path
from typing import Annotated

import fastpyxl
import pytest
import xlsxwriter

import excel_grapher.grapher.builder as builder_mod
import excel_grapher.grapher.parser as parser_mod
import excel_grapher.grapher.provenance_collect as prov_collect_mod
from excel_grapher import create_dependency_graph
from excel_grapher.core.address_keys import RangeKey
from excel_grapher.core.cell_types import Between, RealBetween, constraints_to_cell_type_env
from excel_grapher.grapher.ast_precedents import STATIC_RANGE_PROVENANCE
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.dynamic_refs import DynamicRefConfig, DynamicRefLimits
from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.grapher.guard import And, CellRef, Compare, Literal
from excel_grapher.grapher.range_index import RangeSpatialIndex
from scripts.measure_graph_memory import measure_graph_memory_cold_and_warm

# ---------------------------------------------------------------------------
# 1. Compact provenance tests
# ---------------------------------------------------------------------------


def test_compact_provenance_skips_per_member_expansion_and_merges_overlaps(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """`capture_dependency_provenance=True` must not expand uniform static ranges."""
    path = tmp_path / "compact_prov.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(50):
        ws.write_number(r, 0, r + 1)  # A1:A50
    # B1: pure static range (no direct refs -> should not even render_formula)
    ws.write_formula(0, 1, "=SUM(A1:A50)")
    # B2: overlapping static range + direct ref A1
    ws.write_formula(1, 1, "=SUM(A1:A50)+A1")
    wb.close()

    collect_calls = 0
    expand_calls = 0
    orig_collect = prov_collect_mod.collect_provenance_for_formula
    orig_expand = parser_mod.expand_range

    def spy_collect(*args, **kwargs):
        nonlocal collect_calls
        collect_calls += 1
        return orig_collect(*args, **kwargs)

    def spy_expand(*args, **kwargs):
        nonlocal expand_calls
        expand_calls += 1
        return orig_expand(*args, **kwargs)

    monkeypatch.setattr(builder_mod, "collect_provenance_for_formula", spy_collect)
    monkeypatch.setattr(parser_mod, "expand_range", spy_expand)

    graph = create_dependency_graph(
        path,
        ["Sheet1!B1", "Sheet1!B2"],
        load_values=False,
        capture_dependency_provenance=True,
    )

    assert collect_calls == 0
    assert expand_calls == 0
    assert graph._spatial_index is None
    assert graph.range_edge_count() == 2
    assert graph.direct_edge_count() == 1
    assert graph.expanded_edge_count() == 100

    # Range edges carry interned static_range provenance.
    r_attrs = graph.get_range_edge_attrs("Sheet1!B1", "Sheet1!A1:A50")
    assert r_attrs.provenance == STATIC_RANGE_PROVENANCE

    # Direct edge B2 -> A1 carries direct_ref + exact span in rendered formula.
    d_attrs = graph.get_direct_edge_attrs("Sheet1!B2", "Sheet1!A1")
    assert d_attrs.provenance is not None
    assert d_attrs.provenance.causes == DependencyCause.direct_ref
    assert len(d_attrs.provenance.direct_sites_normalized) == 1
    b2_node = graph.get_node("Sheet1!B2")
    assert b2_node is not None and b2_node.normalized_formula is not None
    s0, s1 = d_attrs.provenance.direct_sites_normalized[0]
    assert b2_node.normalized_formula[s0:s1] == "Sheet1!A1"

    # Logical get_edge_attrs merges direct_ref | static_range + direct span.
    merged = graph.get_edge_attrs("Sheet1!B2", "Sheet1!A1")
    assert merged.provenance == EdgeProvenance(
        causes=DependencyCause.direct_ref | DependencyCause.static_range,
        direct_sites_normalized=((s0, s1),),
    )
    # Non-overlapping range member gets static_range only.
    member_attrs = graph.get_edge_attrs("Sheet1!B2", "Sheet1!A25")
    assert member_attrs.provenance == STATIC_RANGE_PROVENANCE


# ---------------------------------------------------------------------------
# 2. Explicit regression tests (a) – (d)
# ---------------------------------------------------------------------------


def test_regression_a_choose_shared_r1c1_shape_different_selector_domains(
    tmp_path: Path,
) -> None:
    """(a) Two rows sharing one R1C1 CHOOSE shape get exact vs window guards."""
    path = tmp_path / "choose_domains.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in (0, 1):
        ws.write_number(r, 0, 1)  # A1, A2 selectors
        ws.write_number(r, 1, 10)  # B1, B2 branch 1
        ws.write_number(r, 2, 20)  # C1, C2 branch 2
        ws.write_formula(r, 3, f"=CHOOSE(A{r + 1},B{r + 1},C{r + 1})")  # D1, D2
    wb.close()

    env = constraints_to_cell_type_env(
        {
            "Sheet1!A1": Annotated[int, Between(1, 2)],
            "Sheet1!A2": Annotated[float, RealBetween(1.0, 2.5)],
        },
        {},
    )
    config = DynamicRefConfig(cell_type_env=env, limits=DynamicRefLimits())
    graph = create_dependency_graph(
        path,
        ["Sheet1!D1", "Sheet1!D2"],
        load_values=False,
        dynamic_refs=config,
    )

    # Same interned R1C1 AST shared across both rows.
    n1 = graph.get_node("Sheet1!D1")
    n2 = graph.get_node("Sheet1!D2")
    assert n1 is not None and n2 is not None
    assert n1.formula_ast is n2.formula_ast

    # Row 1 (integer selector): exact equality.
    assert graph.get_edge_guard("Sheet1!D1", "Sheet1!B1") == Compare(
        CellRef("Sheet1!A1"), "=", Literal(1)
    )
    assert graph.get_edge_guard("Sheet1!D1", "Sheet1!C1") == Compare(
        CellRef("Sheet1!A1"), "=", Literal(2)
    )
    # Row 2 (fractional selector): truncation window [i, i+1).
    assert graph.get_edge_guard("Sheet1!D2", "Sheet1!B2") == And(
        (
            Compare(CellRef("Sheet1!A2"), ">=", Literal(1)),
            Compare(CellRef("Sheet1!A2"), "<", Literal(2)),
        )
    )
    assert graph.get_edge_guard("Sheet1!D2", "Sheet1!C2") == And(
        (
            Compare(CellRef("Sheet1!A2"), ">=", Literal(2)),
            Compare(CellRef("Sheet1!A2"), "<", Literal(3)),
        )
    )


def test_regression_b_vlookup_checks_narrowed_table_area_budget(
    tmp_path: Path,
) -> None:
    """(b) `=VLOOKUP(1, C1:E3, 3, FALSE)` narrows to 6 cells: passes at 6, fails at 5 (#1171)."""
    path = tmp_path / "vlookup_budget.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(3):
        ws.write_number(r, 2, r + 1)  # C1:C3
        ws.write_number(r, 4, (r + 1) * 10)  # E1:E3
    ws.write_formula(0, 0, "=VLOOKUP(1,C1:E3,3,FALSE)")
    wb.close()

    with pytest.raises(ValueError, match="exceeding max_cells=5"):
        create_dependency_graph(path, ["Sheet1!A1"], load_values=False, max_range_cells=5)

    # Full table is 3x3=9 (>6), but narrowed key+result lines are 6 cells -> succeeds at budget=6.
    graph = create_dependency_graph(path, ["Sheet1!A1"], load_values=False, max_range_cells=6)
    assert graph.get_range_dependencies("Sheet1!A1") == frozenset(
        {RangeKey("Sheet1!C1:C3"), RangeKey("Sheet1!E1:E3")}
    )
    assert "Sheet1!D2" not in graph


def test_regression_c_empty_cells_materialized_while_blank_and_maxdepth_omitted(
    tmp_path: Path,
) -> None:
    """(c) Ordinary empty cells materialize; `blank_ranges` and `max_depth` cells omit."""
    path = tmp_path / "empty_blank_depth.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    # A2 is deliberately ordinary empty (never written)
    # A3 will be declared in blank_ranges
    ws["A4"] = "=B1"  # at depth 1; B1 is at depth 2
    ws["B1"] = 99
    ws["C1"] = "=SUM(A1:A4)"  # target at depth 0
    wb.save(path)

    graph = create_dependency_graph(
        path,
        ["Sheet1!C1"],
        load_values=False,
        max_depth=1,
        blank_ranges=["Sheet1!A3:A3"],
    )

    # Ordinary empty cell A2 IS materialized as an empty leaf node.
    assert "Sheet1!A1" in graph
    assert "Sheet1!A2" in graph
    a2 = graph.get_node("Sheet1!A2")
    assert a2 is not None and a2.value is None and a2.is_leaf is True
    # blank_ranges cell A3 is omitted.
    assert "Sheet1!A3" not in graph
    # A4 (depth 1 <= max_depth) is materialized, while B1 (depth 2 > max_depth) is omitted.
    assert "Sheet1!A4" in graph
    assert "Sheet1!B1" not in graph
    # C1 is non-leaf (has range edge) and A4 is non-leaf (has direct edge to B1).
    c1 = graph.get_node("Sheet1!C1")
    a4 = graph.get_node("Sheet1!A4")
    assert c1 is not None and c1.is_leaf is False
    assert a4 is not None and a4.is_leaf is False


def test_regression_d_bfs_never_builds_spatial_index_and_deduplicates_queue(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """(d) BFS never builds `_spatial_index` mid-build and deduplicates overlapping ranges."""
    n = 60
    path = tmp_path / "prefix_bfs.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(n):
        ws.write_number(r, 0, r + 1)  # A1:A60
        ws.write_formula(r, 1, f"=SUM($A$1:A{r + 1})")  # B1:B60 prefix sums
    wb.close()

    spatial_calls = 0
    orig_get_spatial = DependencyGraph._get_spatial_index

    def spy_get_spatial(self: DependencyGraph) -> RangeSpatialIndex:
        nonlocal spatial_calls
        spatial_calls += 1
        return orig_get_spatial(self)

    # Track deque appends by intercepting Node construction count + queue ops via add_node.
    add_node_calls = 0
    orig_add_node = DependencyGraph.add_node

    def spy_add_node(self: DependencyGraph, node) -> None:
        nonlocal add_node_calls
        add_node_calls += 1
        return orig_add_node(self, node)

    monkeypatch.setattr(DependencyGraph, "_get_spatial_index", spy_get_spatial)
    monkeypatch.setattr(DependencyGraph, "add_node", spy_add_node)

    targets = [f"Sheet1!B{r}" for r in range(1, n + 1)]
    graph = create_dependency_graph(path, targets, load_values=False)

    assert spatial_calls == 0
    assert graph._spatial_index is None
    assert add_node_calls == 2 * n
    assert graph.range_edge_count() == n - 1  # B1 is 1x1 collapsed to direct edge
    assert graph.direct_edge_count() == 1
    assert graph.expanded_edge_count() == n * (n + 1) // 2
    # Leaf flags are exact without having queried get_dependencies() mid-BFS.
    for r in range(1, n + 1):
        b_node = graph.get_node(f"Sheet1!B{r}")
        a_node = graph.get_node(f"Sheet1!A{r}")
        assert b_node is not None and b_node.is_leaf is False
        assert a_node is not None and a_node.is_leaf is True


# ---------------------------------------------------------------------------
# 3. replace_node_formula & validate_consistency compact preservation
# ---------------------------------------------------------------------------


def test_replace_node_formula_with_workbook_preserves_compact_range_edges(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Workbook-backed `_merge_extracted_subgraph` keeps compact range edges and metadata."""
    path = tmp_path / "replace_compact.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(20):
        ws.write_number(r, 0, r + 1)  # A1:A20
        ws.write_number(r, 1, (r + 1) * 2)  # B1:B20
    ws.write_number(0, 2, 7)  # C1
    ws.write_formula(0, 3, "=SUM(B1:B20)")  # D1 (off-path initially)
    ws.write_formula(0, 4, "=SUM(A1:A20)")  # E1 (target)
    wb.close()

    graph = create_dependency_graph(
        path,
        ["Sheet1!E1"],
        load_values=False,
        capture_dependency_provenance=True,
    )
    assert graph.get_range_dependencies("Sheet1!E1") == frozenset({RangeKey("Sheet1!A1:A20")})
    assert graph.direct_edge_count() == 0

    # Replace E1 with =D1+C1+SUM(B1:B20) via workbook:
    # - old range edge A1:A20 must be dropped
    # - D1 (new node) must keep its compact range edge B1:B20 (not expanded into 20 direct edges!)
    # - E1 must keep compact range edge B1:B20 and direct edges D1, C1 with uncontaminated spans
    graph.replace_node_formula(
        "Sheet1!E1",
        "=D1+C1+SUM(B1:B20)",
        None,
        workbook=path,
        load_values=False,
        capture_dependency_provenance=True,
    )

    assert graph.get_range_dependencies("Sheet1!E1") == frozenset({RangeKey("Sheet1!B1:B20")})
    assert graph.get_range_dependencies("Sheet1!D1") == frozenset({RangeKey("Sheet1!B1:B20")})
    assert graph.get_direct_dependencies("Sheet1!E1") == frozenset({"Sheet1!C1", "Sheet1!D1"})
    assert graph.get_direct_dependencies("Sheet1!D1") == frozenset()
    assert graph.range_edge_count() == 2
    assert graph.direct_edge_count() == 2

    # Direct provenance on E1 -> C1 has direct_ref only (no static_range contamination)
    c1_direct = graph.get_direct_edge_attrs("Sheet1!E1", "Sheet1!C1")
    assert c1_direct.provenance is not None
    assert c1_direct.provenance.causes == DependencyCause.direct_ref
    assert len(c1_direct.provenance.direct_sites_normalized) == 1

    # Range provenance on E1 -> B1:B20 has static_range only
    b_range = graph.get_range_edge_attrs("Sheet1!E1", "Sheet1!B1:B20")
    assert b_range.provenance == STATIC_RANGE_PROVENANCE

    # validate_consistency must validate compact range edges WITHOUT expanding or building index!
    spatial_calls = 0
    expand_calls = 0
    orig_get_spatial = DependencyGraph._get_spatial_index
    orig_expand = parser_mod.expand_range

    def spy_spatial(self: DependencyGraph) -> RangeSpatialIndex:
        nonlocal spatial_calls
        spatial_calls += 1
        return orig_get_spatial(self)

    def spy_expand(*args, **kwargs):
        nonlocal expand_calls
        expand_calls += 1
        return orig_expand(*args, **kwargs)

    monkeypatch.setattr(DependencyGraph, "_get_spatial_index", spy_spatial)
    monkeypatch.setattr(parser_mod, "expand_range", spy_expand)

    graph.validate_consistency()
    assert spatial_calls == 0
    assert expand_calls == 0


def test_replace_node_formula_graph_only_preserves_compact_range_edges(tmp_path: Path) -> None:
    """Graph-only replace emits compact range edges when all range members exist."""
    path = tmp_path / "replace_graph_only.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(10):
        ws.write_number(r, 0, r + 1)  # A1:A10
    ws.write_formula(0, 1, "=SUM(A1:A10)")  # B1
    wb.close()

    graph = create_dependency_graph(path, ["Sheet1!B1"], load_values=False)
    graph.replace_node_formula("Sheet1!B1", "=SUM(A2:A8)+A1", None)

    assert graph.get_range_dependencies("Sheet1!B1") == frozenset({RangeKey("Sheet1!A2:A8")})
    assert graph.get_direct_dependencies("Sheet1!B1") == frozenset({"Sheet1!A1"})
    graph.validate_consistency()


# ---------------------------------------------------------------------------
# 4. Deterministic op-count & memory scale tests (including #1168 reproducer)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("with_provenance", [False, True], ids=["no_prov", "with_prov"])
def test_deterministic_op_counts_shared_shifted_prefix_sliding(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    with_provenance: bool,
) -> None:
    """Verify O(shapes) template compilation, zero render on range-only, and compact storage."""
    n = 120
    window = 20
    shifted_width = 5
    path = tmp_path / f"patterns_{with_provenance}.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Data")
    for r in range(n + window):
        for c in range(shifted_width):
            ws.write_number(r, c, r + c + 1)  # A1:E140
    for r in range(n):
        row = r + 1
        ws.write_formula(r, 5, "=SUM($A$1:$A$100)")  # F: shared absolute range (1 shape)
        ws.write_formula(r, 6, f"=SUM(A{row}:E{row})")  # G: shifted relative range (1 shape)
        ws.write_formula(r, 7, f"=SUM($A$1:A{row})")  # H: nested prefix sum (1 shape)
        ws.write_formula(r, 8, f"=SUM(A{row}:A{row + window - 1})")  # I: sliding window (1 shape)
    wb.close()

    compile_calls = 0
    render_calls = 0
    orig_compile = builder_mod.compile_shape_precedents
    orig_render = builder_mod.render_formula

    def spy_compile(*args, **kwargs):
        nonlocal compile_calls
        compile_calls += 1
        return orig_compile(*args, **kwargs)

    def spy_render(*args, **kwargs):
        nonlocal render_calls
        render_calls += 1
        return orig_render(*args, **kwargs)

    monkeypatch.setattr(builder_mod, "compile_shape_precedents", spy_compile)
    monkeypatch.setattr(builder_mod, "render_formula", spy_render)

    targets = [f"Data!F1:I{n}"]
    graph = create_dependency_graph(
        path,
        targets,
        load_values=False,
        capture_dependency_provenance=with_provenance,
    )

    # Exactly 4 distinct R1C1 shapes compiled (shared abs, shifted relative, prefix, sliding).
    assert compile_calls == 4
    # Pure static ranges with no direct refs never need render_formula — even with provenance!
    assert render_calls == 0
    assert graph._spatial_index is None

    # Compact stored edge counts vs huge logical expanded edge count.
    # Shared (120) + shifted (120) + prefix (119 ranges + 1 collapsed 1x1) + sliding (120) = 480!
    assert graph.edge_count() == 4 * n
    assert graph.direct_edge_count() == 1
    assert graph.range_edge_count() == 4 * n - 1
    expected_expanded = (n * 100) + (n * shifted_width) + (n * (n + 1) // 2) + (n * window)
    assert graph.expanded_edge_count() == expected_expanded

    # Memory stays compact in both cold and warm index states.
    cold_warm = measure_graph_memory_cold_and_warm(graph)
    assert cold_warm.cold.edge_count == 4 * n
    assert "spatial_index" not in {c.name for c in cold_warm.cold.components}
    assert cold_warm.warm.total_bytes < 5 * 1024 * 1024  # < 5 MB


def test_issue_1168_quoted_sheet_vlookup_sumif_scale_with_provenance(
    tmp_path: Path,
) -> None:
    """Synthetic #1168 reproducer: quoted sheets, VLOOKUP tables, SUMIF, provenance enabled."""
    n_rows = 800
    table_rows = 40
    table_cols = 20  # 800-cell VLOOKUP table -> 640k logical cells before narrowing
    path = tmp_path / "issue_1168_repro.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_data = wb.add_worksheet("Macro and Market Data")
    for r in range(table_rows):
        ws_data.write_number(r, 0, r + 1)
        for c in range(1, table_cols):
            ws_data.write_number(r, c, (r + 1) * (c + 1))

    ws_debt = wb.add_worksheet("New_Debt (Original Currency)")
    for r in range(n_rows):
        ws_debt.write_number(r, 0, (r % table_rows) + 1)  # A{r+1} key
        ws_debt.write_number(r, 1, r + 1)  # B{r+1} value
        # VLOOKUP over 40x20 table + SUMIF over 800-row range -> ~1,680 logical deps per row!
        ws_debt.write_formula(
            r,
            2,
            f"=VLOOKUP(A{r + 1},'Macro and Market Data'!$A$1:$T${table_rows},20,FALSE)"
            f"+SUMIF($A$1:$A${n_rows},A{r + 1},$B$1:$B${n_rows})",
        )
    wb.close()

    tracemalloc.start()
    try:
        graph = create_dependency_graph(
            path,
            [f"'New_Debt (Original Currency)'!C1:C{n_rows}"],
            load_values=False,
            capture_dependency_provenance=True,
        )
        _current, peak_bytes = tracemalloc.get_traced_memory()
    finally:
        tracemalloc.stop()

    assert graph._spatial_index is None
    # Each row has 1 direct ref (A{r}) + 4 compact ranges (VLOOKUP col A, col T, SUMIF A, SUMIF B)
    assert graph.direct_edge_count() == n_rows
    assert graph.range_edge_count() == 4 * n_rows
    assert graph.range_count() == 4
    # Logical expanded edges: 800 * (40 + 40 + 800 + 800) = 1,344,000!
    assert graph.expanded_edge_count() == n_rows * (2 * table_rows + 2 * n_rows)
    # Practical memory budget with provenance enabled (< 50 MB peak Python allocations).
    assert peak_bytes < 50 * 1024 * 1024

    cold_warm = measure_graph_memory_cold_and_warm(graph)
    assert cold_warm.cold.total_bytes < 10 * 1024 * 1024
    assert cold_warm.warm.total_bytes < 15 * 1024 * 1024
    graph.validate_consistency()
