from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import fastpyxl
import pytest
import xlsxwriter

import excel_grapher
from excel_grapher.core.cell_types import CellKind, CellType, IntervalDomain
from excel_grapher.grapher import (
    DEFAULT_MAX_EDGES,
    DependencyGraph,
    DynamicRefConfig,
    DynamicRefLimits,
    EdgeBudgetExceededError,
    EdgeBudgetReport,
    create_dependency_graph,
    estimate_dependency_graph_edges,
)
from excel_grapher.grapher import parser as parser_mod


def _write_simple_range_workbook(path: Path, *, rows: int = 10) -> None:
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(rows):
        ws.write_number(r, 0, r + 1)
    ws.write_formula(0, 1, f"=SUM(A1:A{rows})")
    wb.close()


def test_public_exports_available() -> None:
    assert DEFAULT_MAX_EDGES == 5_000_000
    assert excel_grapher.DEFAULT_MAX_EDGES == DEFAULT_MAX_EDGES
    assert excel_grapher.EdgeBudgetExceededError is EdgeBudgetExceededError
    assert excel_grapher.EdgeBudgetReport is EdgeBudgetReport
    assert excel_grapher.estimate_dependency_graph_edges is estimate_dependency_graph_edges
    assert issubclass(EdgeBudgetExceededError, ValueError)


def test_max_edges_validation(tmp_path: Path) -> None:
    path = tmp_path / "valid.xlsx"
    _write_simple_range_workbook(path, rows=3)

    with pytest.raises(ValueError, match="max_edges"):
        create_dependency_graph(path, ["Sheet1!B1"], max_edges=-1)

    with pytest.raises(TypeError, match="max_edges"):
        create_dependency_graph(path, ["Sheet1!B1"], max_edges=True)  # type: ignore[arg-type]

    with pytest.raises(ValueError, match="max_edges"):
        estimate_dependency_graph_edges(path, ["Sheet1!B1"], max_edges=-5)


def test_under_and_over_exact_boundary(tmp_path: Path) -> None:
    path = tmp_path / "boundary.xlsx"
    _write_simple_range_workbook(path, rows=10)

    # SUM(A1:A10) stores 1 compact range edge (10 expanded logical edges).
    graph = create_dependency_graph(path, ["Sheet1!B1"], max_edges=1)
    assert graph.edge_count() == 1
    assert graph.range_edge_count() == 1
    assert graph.expanded_edge_count() == 10

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, ["Sheet1!B1"], max_edges=0)

    err = exc_info.value
    assert err.max_edges == 0
    assert err.estimated_edges == 1
    assert err.estimated_expanded_edges == 10
    assert err.phase == "precheck"
    assert err.report.exceeded is True
    assert err.report.estimated_direct_edges == 0
    assert err.report.estimated_range_edges == 1
    assert err.report.estimated_expanded_edges == 10


def test_max_edges_zero_allows_leaf_only_and_rejects_formula(tmp_path: Path) -> None:
    path = tmp_path / "zero.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, 42)
    ws.write_formula(0, 1, "=A1+1")
    wb.close()

    leaf_graph = create_dependency_graph(path, ["Sheet1!A1"], max_edges=0)
    assert leaf_graph.expanded_edge_count() == 0

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, ["Sheet1!B1"], max_edges=0)
    assert exc_info.value.estimated_edges == 1
    assert exc_info.value.max_edges == 0


def test_max_edges_none_disables_guard(tmp_path: Path) -> None:
    path = tmp_path / "unbounded.xlsx"
    _write_simple_range_workbook(path, rows=25)

    graph = create_dependency_graph(path, ["Sheet1!B1"], max_edges=None)
    assert graph.expanded_edge_count() == 25


def test_overlapping_ranges_in_single_formula_exact_union(tmp_path: Path) -> None:
    path = tmp_path / "overlap.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(15):
        for c in range(6):
            ws.write_number(r, c, r + c)
    # 1D overlap: A1:A10 (10) U A5:A15 (11) = 15 unique cells
    ws.write_formula(0, 7, "=SUM(A1:A10)+SUM(A5:A15)")
    # 2D overlap: A1:D5 (20) U C3:F7 (20), overlap C3:D5 (6) => 34 unique cells
    ws.write_formula(1, 7, "=SUM(A1:D5)+SUM(C3:F7)")
    wb.close()

    # 1D overlap: 2 distinct range edges, 15 unique expanded cells.
    est1 = estimate_dependency_graph_edges(path, ["Sheet1!H1"])
    g1 = create_dependency_graph(path, ["Sheet1!H1"], max_edges=2)
    assert est1.estimated_edges == g1.edge_count() == 2
    assert est1.estimated_expanded_edges == g1.expanded_edge_count() == 15
    with pytest.raises(EdgeBudgetExceededError) as exc1:
        create_dependency_graph(path, ["Sheet1!H1"], max_edges=1)
    assert exc1.value.estimated_edges == 2
    assert exc1.value.estimated_expanded_edges == 15

    # 2D overlap: 2 distinct range edges, 34 unique expanded cells.
    est2 = estimate_dependency_graph_edges(path, ["Sheet1!H2"])
    g2 = create_dependency_graph(path, ["Sheet1!H2"], max_edges=2)
    assert est2.estimated_edges == g2.edge_count() == 2
    assert est2.estimated_expanded_edges == g2.expanded_edge_count() == 34
    with pytest.raises(EdgeBudgetExceededError) as exc2:
        create_dependency_graph(path, ["Sheet1!H2"], max_edges=1)
    assert exc2.value.estimated_edges == 2
    assert exc2.value.estimated_expanded_edges == 34


def test_literal_vlookup_narrowing_respected_by_precheck(tmp_path: Path) -> None:
    path = tmp_path / "vlookup.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, 2)
    for r in range(10):
        for c in range(1, 26):
            ws.write_number(r, c, r + c)
    # Literal index 3 narrows B1:Z10 to col B (1 range) + col D (1 range) + A1 (1 direct)
    # = 3 stored edges, 21 expanded logical edges.
    ws.write_formula(0, 26, "=VLOOKUP(A1,B1:Z10,3,FALSE)")
    # Tier-A static narrowing: COLUMN() in AA2 is 27 -> 27 - 24 = 3 -> 3 stored, 21 expanded.
    ws.write_formula(1, 26, "=VLOOKUP(A1,B1:K10,COLUMN()-24,FALSE)")
    # Unconstrained leaf index A1 keeps full table as 1 range edge + A1 (1 direct) = 2 stored, 101 expanded.
    ws.write_formula(2, 26, "=VLOOKUP(A1,B1:K10,A1,FALSE)")
    wb.close()

    g_lit = create_dependency_graph(path, ["Sheet1!AA1"], max_edges=3)
    assert g_lit.edge_count() == 3
    assert g_lit.expanded_edge_count() == 21
    with pytest.raises(EdgeBudgetExceededError) as exc_lit:
        create_dependency_graph(path, ["Sheet1!AA1"], max_edges=2)
    assert exc_lit.value.estimated_edges == 3
    assert exc_lit.value.estimated_expanded_edges == 21

    # Tier-A non-literal narrowing matches both estimator and builder.
    est_col = estimate_dependency_graph_edges(path, ["Sheet1!AA2"])
    g_col = create_dependency_graph(path, ["Sheet1!AA2"], max_edges=3)
    assert est_col.estimated_edges == g_col.edge_count() == 3
    assert est_col.estimated_expanded_edges == g_col.expanded_edge_count() == 21
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!AA2"], max_edges=2)

    # Unconstrained leaf index keeps the full table as 1 compact range edge + A1 = 2 stored edges.
    g_unconstrained = create_dependency_graph(path, ["Sheet1!AA3"], max_edges=2)
    assert g_unconstrained.edge_count() == 2
    assert g_unconstrained.expanded_edge_count() == 101
    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, ["Sheet1!AA3"], max_edges=1)
    assert exc_info.value.estimated_edges == 2
    assert exc_info.value.estimated_expanded_edges == 101

    # Tier-B dynamic_refs narrows A1 in [2, 3] -> cols B, C, D (3 range) + A1 (1 direct) = 4 stored, 31 expanded.
    narrow_cfg = DynamicRefConfig(
        cell_type_env={
            "Sheet1!A1": CellType(kind=CellKind.NUMBER, interval=IntervalDomain(min=2, max=3))
        },
        limits=DynamicRefLimits(),
    )
    g_tier_b = create_dependency_graph(
        path, ["Sheet1!AA3"], load_values=False, dynamic_refs=narrow_cfg, max_edges=4
    )
    assert g_tier_b.edge_count() == 4
    assert g_tier_b.expanded_edge_count() == 31
    with pytest.raises(EdgeBudgetExceededError) as exc_b:
        create_dependency_graph(
            path, ["Sheet1!AA3"], load_values=False, dynamic_refs=narrow_cfg, max_edges=3
        )
    assert exc_b.value.phase == "precheck"
    assert exc_b.value.estimated_edges == 4
    assert exc_b.value.estimated_expanded_edges == 31

    # Tier-C cached value (A1=2) narrows to cols B, C (2 range) + A1 (1 direct) = 3 stored, 21 expanded.
    g_tier_c = create_dependency_graph(
        path, ["Sheet1!AA3"], use_cached_dynamic_refs=True, max_edges=3
    )
    assert g_tier_c.edge_count() == 3
    assert g_tier_c.expanded_edge_count() == 21
    with pytest.raises(EdgeBudgetExceededError) as exc_c:
        create_dependency_graph(path, ["Sheet1!AA3"], use_cached_dynamic_refs=True, max_edges=2)
    assert exc_c.value.phase == "precheck"
    assert exc_c.value.estimated_edges == 3
    assert exc_c.value.estimated_expanded_edges == 21


def test_criteria_resized_ranges_and_ref_only_calls(tmp_path: Path) -> None:
    path = tmp_path / "criteria_refonly.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(20):
        ws.write_number(r, 0, r)
        ws.write_number(r, 1, r * 2)
    # SUMIF resizes B1 to B1:B20 => 2 stored range edges (40 expanded logical edges).
    ws.write_formula(0, 2, '=SUMIF(A1:A20,">0",B1)')
    # ROWS(A1:A1000) is ref-only => only A1 counts (1 direct edge).
    ws.write_formula(1, 2, "=ROWS(A1:A1000)+A1")
    wb.close()

    est_sumif = estimate_dependency_graph_edges(path, ["Sheet1!C1"])
    g_sumif = create_dependency_graph(path, ["Sheet1!C1"], max_edges=2)
    assert est_sumif.estimated_edges == g_sumif.edge_count() == 2
    assert est_sumif.estimated_expanded_edges == g_sumif.expanded_edge_count() == 40
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!C1"], max_edges=1)

    g_refonly = create_dependency_graph(path, ["Sheet1!C2"], max_edges=1)
    assert g_refonly.edge_count() == 1
    assert g_refonly.expanded_edge_count() == 1


def test_expand_ranges_false_respects_budget(tmp_path: Path) -> None:
    path = tmp_path / "no_expand.xlsx"
    _write_simple_range_workbook(path, rows=100)

    graph = create_dependency_graph(path, ["Sheet1!B1"], expand_ranges=False, max_edges=0)
    assert graph.edge_count() == 0
    assert graph.expanded_edge_count() == 0


def test_whole_column_and_named_ranges(tmp_path: Path) -> None:
    path = tmp_path / "named_wholecol.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(30):
        ws.write_number(r, 0, r + 1)
    wb.define_name("DataBlock", "=Sheet1!$A$1:$A$25")
    ws.write_formula(0, 1, "=SUM(DataBlock)")
    ws.write_formula(1, 1, "=SUM(A:A)")
    wb.close()

    est_named = estimate_dependency_graph_edges(path, ["Sheet1!B1"])
    g_named = create_dependency_graph(path, ["Sheet1!B1"], max_edges=1)
    assert est_named.estimated_edges == g_named.edge_count() == 1
    assert est_named.estimated_expanded_edges == g_named.expanded_edge_count() == 25
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!B1"], max_edges=0)

    est_col = estimate_dependency_graph_edges(path, ["Sheet1!B2"])
    g_col = create_dependency_graph(path, ["Sheet1!B2"], max_edges=1)
    assert est_col.estimated_edges == g_col.edge_count() == 1
    assert est_col.estimated_expanded_edges == g_col.expanded_edge_count() == 30
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!B2"], max_edges=0)


def test_unreachable_large_sheet_does_not_trip_budget(tmp_path: Path) -> None:
    path = tmp_path / "unreachable.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_small = wb.add_worksheet("Summary")
    ws_small.write_number(0, 0, 10)
    ws_small.write_formula(0, 1, "=A1*2")

    ws_big = wb.add_worksheet("UnusedBig")
    for r in range(200):
        ws_big.write_formula(r, 1, "=SUM(A1:A500)")
    wb.close()

    graph = create_dependency_graph(path, ["Summary!B1"], max_edges=5)
    assert graph.expanded_edge_count() == 1


def test_range_parsing_matrix_and_interior_formula_reachability(tmp_path: Path) -> None:
    path = tmp_path / "range_matrix.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws1 = wb.add_worksheet("Sheet1")
    ws_q = wb.add_worksheet("My Sheet")

    # Interior cell A2 is a formula with 10 deps; A1 and A3 are leaves.
    ws1.write_number(0, 0, 1)
    ws1.write_formula(1, 0, "=SUM(D1:D10)")
    ws1.write_number(2, 0, 3)

    ws_q.write_number(0, 0, 1)
    ws_q.write_formula(1, 0, "=SUM(D1:D10)")
    ws_q.write_number(2, 0, 3)

    # All four canonical/non-canonical range forms:
    ws1.write_formula(0, 1, "=SUM(A1:A3)")
    ws1.write_formula(1, 1, "=SUM(Sheet1!A1:A3)")
    ws1.write_formula(2, 1, "=SUM(Sheet1!A1:Sheet1!A3)")
    ws1.write_formula(3, 1, "=SUM('My Sheet'!A1:'My Sheet'!A3)")
    wb.close()

    for target in ["Sheet1!B1", "Sheet1!B2", "Sheet1!B3", "Sheet1!B4"]:
        # 1 range edge from B* + 1 range edge from interior A2 = 2 stored edges (13 expanded)
        report = estimate_dependency_graph_edges(path, [target])
        assert report.estimated_edges == 2
        assert report.estimated_expanded_edges == 13
        g = create_dependency_graph(path, [target], max_edges=2)
        assert g.edge_count() == 2
        assert g.expanded_edge_count() == 13
        with pytest.raises(EdgeBudgetExceededError):
            create_dependency_graph(path, [target], max_edges=1)


def test_blank_ranges_max_depth_and_formula_overrides(tmp_path: Path) -> None:
    path = tmp_path / "opts.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_formula(0, 0, "=B1")  # depth 0 -> 1 direct edge
    ws.write_formula(0, 1, "=SUM(C1:C20)")  # depth 1 -> 1 range edge (20 expanded)
    wb.close()

    # Blank range omits B1 as a node, so rebuild_adjacency() drops A1->B1 (0 edges).
    report_blank = estimate_dependency_graph_edges(
        path, ["Sheet1!A1"], blank_ranges=["Sheet1!B1:B1"]
    )
    g_blank = create_dependency_graph(
        path, ["Sheet1!A1"], blank_ranges=["Sheet1!B1:B1"], max_edges=None, load_values=False
    )
    assert report_blank.estimated_edges == g_blank.edge_count() == 0
    assert report_blank.estimated_expanded_edges == g_blank.expanded_edge_count() == 0

    # Partial blank range inside C1:C20 (C1:C5 blank) still stores C1:C20 as 1 range edge (2 stored, 16 expanded).
    report_partial_blank = estimate_dependency_graph_edges(
        path, ["Sheet1!A1"], blank_ranges=["Sheet1!C1:C5"]
    )
    g_partial_blank = create_dependency_graph(
        path, ["Sheet1!A1"], blank_ranges=["Sheet1!C1:C5"], max_edges=2, load_values=False
    )
    assert report_partial_blank.estimated_edges == g_partial_blank.edge_count() == 2
    assert (
        report_partial_blank.estimated_expanded_edges == g_partial_blank.expanded_edge_count() == 16
    )

    # Full blank range covering C1:C20 drops the range edge completely (1 stored direct edge).
    report_full_blank = estimate_dependency_graph_edges(
        path, ["Sheet1!A1"], blank_ranges=["Sheet1!C1:C20"]
    )
    g_full_blank = create_dependency_graph(
        path, ["Sheet1!A1"], blank_ranges=["Sheet1!C1:C20"], max_edges=1, load_values=False
    )
    assert report_full_blank.estimated_edges == g_full_blank.edge_count() == 1
    assert report_full_blank.estimated_expanded_edges == g_full_blank.expanded_edge_count() == 1

    # max_depth=0 visits only A1 (depth 0); B1 is not materialized, so 0 surviving edges.
    report_depth = estimate_dependency_graph_edges(path, ["Sheet1!A1"], max_depth=0)
    g_depth = create_dependency_graph(
        path, ["Sheet1!A1"], max_depth=0, max_edges=0, load_values=False
    )
    assert report_depth.estimated_edges == g_depth.edge_count() == 0
    assert report_depth.estimated_expanded_edges == g_depth.expanded_edge_count() == 0

    # formula_overrides replaces B1 with a 2-edge formula -> 1 + 2 = 3 direct edges.
    g_override = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        formula_overrides={"Sheet1!B1": "=C1+C2"},
        max_edges=3,
    )
    assert g_override.edge_count() == 3
    assert g_override.expanded_edge_count() == 3


def test_dynamic_refs_caught_by_streaming_guard_without_false_positive(tmp_path: Path) -> None:
    path = tmp_path / "dynamic_budget.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, 1)  # A1 selector
    for r in range(100):
        ws.write_number(r, 1, r)  # B1:B100 data
    # INDEX over B1:B100 using selector A1
    ws.write_formula(0, 2, "=INDEX(B1:B100,A1)")
    wb.close()

    # Tight constraint: A1 in [1, 1] -> only 2 edges (A1 + B1), must NOT falsely fail!
    tight_cfg = DynamicRefConfig(
        cell_type_env={
            "Sheet1!A1": CellType(kind=CellKind.NUMBER, interval=IntervalDomain(min=1, max=1))
        },
        limits=DynamicRefLimits(),
    )
    g_tight = create_dependency_graph(
        path, ["Sheet1!C1"], load_values=False, dynamic_refs=tight_cfg, max_edges=5
    )
    assert g_tight.expanded_edge_count() == 2

    # Wide constraint: A1 in [1, 100] -> 101 edges, caught by streaming build guard!
    wide_cfg = DynamicRefConfig(
        cell_type_env={
            "Sheet1!A1": CellType(kind=CellKind.NUMBER, interval=IntervalDomain(min=1, max=100))
        },
        limits=DynamicRefLimits(),
    )
    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(
            path, ["Sheet1!C1"], load_values=False, dynamic_refs=wide_cfg, max_edges=50
        )

    err = exc_info.value
    assert err.phase == "build"
    assert err.max_edges == 50
    assert err.estimated_edges == 101
    assert "Sheet1" in str(err)
    assert "INDEX" in str(err)


def test_cached_dynamic_refs_caught_by_streaming_guard(tmp_path: Path) -> None:
    path = tmp_path / "cached_dyn.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 50
    ws["C1"] = "=SUM(OFFSET(B1,0,0,A1,1))"
    wb.save(path)

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(
            path,
            ["Sheet1!C1"],
            use_cached_dynamic_refs=True,
            max_edges=20,
        )
    assert exc_info.value.phase == "build"
    assert exc_info.value.estimated_edges == 51


def test_mtds_style_range_blowup_fails_fast_with_actionable_diagnostics(tmp_path: Path) -> None:
    """Reproduces #1168 / #1172 / #1187 pattern: quoted sheet + repeated wide VLOOKUP fan-in.

    Compact storage keeps total stored edges at 901 (vs 372,900 expanded logical edges), so
    `max_edges=50_000` succeeds cleanly, while a tight stored-edge budget (`max_edges=200`)
    aborts in static pre-check before adding ANY edges or expanding ranges.
    """
    path = tmp_path / "mtds_pattern.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_debt = wb.add_worksheet("New_Debt (Original Currency)")
    ws_macro = wb.add_worksheet("Macro and Market Data")

    # Populate a 20x62 = 1,240-cell lookup table (D1:BM20) on Macro sheet.
    for r in range(20):
        for c in range(3, 65):
            ws_macro.write_number(r, c, r + c)

    # 300 VLOOKUP rows -> 300 * (2 direct + 1 range) + 1 root range = 901 stored edges
    # (372,900 expanded logical edges).
    ws_debt.write_number(0, 0, 3)
    n_rows = 300
    for r in range(1, n_rows + 1):
        ws_debt.write_string(r, 1, f"ID{r:03d}")
        ws_debt.write_formula(
            r,
            5,
            f"=VLOOKUP(LEFT($B{r + 1},5),'Macro and Market Data'!$D$1:$BM$20,$A$1,FALSE)",
        )
    # Single target cell summing column F -> fans out to all 300 VLOOKUP rows!
    ws_debt.write_formula(0, 5, f"=SUM(F2:F{n_rows + 1})")
    wb.close()

    # Compact stored edges (901) easily fit under max_edges=50_000 even though expanded edges are 372,900.
    compact_graph = create_dependency_graph(
        path,
        ["'New_Debt (Original Currency)'!F1"],
        load_values=False,
        max_edges=50_000,
    )
    assert compact_graph.edge_count() == 901
    assert compact_graph.expanded_edge_count() == 372_900

    with (
        patch.object(DependencyGraph, "add_edge", autospec=True) as spy_add_edge,
        patch.object(
            DependencyGraph, "_add_edge_normalized", autospec=True
        ) as spy_add_edge_normalized,
        patch.object(parser_mod, "expand_range", wraps=parser_mod.expand_range) as spy_expand_range,
        patch.object(
            parser_mod,
            "expand_lookup_table_range_ref",
            wraps=parser_mod.expand_lookup_table_range_ref,
        ) as spy_expand_lookup,
    ):
        with pytest.raises(EdgeBudgetExceededError) as exc_info:
            create_dependency_graph(
                path,
                ["'New_Debt (Original Currency)'!F1"],
                load_values=False,
                max_edges=200,
            )

        # Aborted in static pre-check: zero edges added to graph, zero range expansions!
        assert spy_add_edge.call_count == 0
        assert spy_add_edge_normalized.call_count == 0
        assert spy_expand_range.call_count == 0
        assert spy_expand_lookup.call_count == 0

    err = exc_info.value
    msg = str(err)
    assert err.phase == "precheck"
    assert err.max_edges == 200
    assert err.estimated_edges > 200
    assert err.estimated_expanded_edges > 50_000
    assert err.report.truncated is True

    # Structured report identifies offending sheet and collapsed VLOOKUP pattern.
    assert err.report.top_sheets[0].sheet == "New_Debt (Original Currency)"
    assert err.report.top_patterns
    top_pat = err.report.top_patterns[0]
    assert top_pat.sheet == "New_Debt (Original Currency)"
    assert top_pat.largest_range_cells == 1240
    assert top_pat.formula_count > 10
    assert "VLOOKUP" in top_pat.sample_formula

    # Error message is human-readable and reflects compact range storage.
    assert "200" in msg
    assert "stored edges" in msg
    assert "expanded logical" in msg
    assert "New_Debt (Original Currency)" in msg
    assert "Macro and Market Data" in msg
    assert "VLOOKUP" in msg
    assert "expand_ranges=False" in msg
    assert "skip expanding static range references into per-cell edges" not in msg
    assert "materialize_edges=False" in msg
    assert "max_edges" in msg


def test_estimate_dependency_graph_edges_full_and_workbook_object(tmp_path: Path) -> None:
    path = tmp_path / "estimate.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Calc")
    for r in range(5):
        ws.write_formula(r, 1, "=SUM(A1:A100)")
    ws.write_formula(5, 1, "=SUM(B1:B5)")
    wb.close()

    # Path input, unbounded -> 6 stored range edges (5 + 5*100 = 505 expanded logical edges).
    report = estimate_dependency_graph_edges(path, ["Calc!B6"])
    assert report.estimated_edges == 6
    assert report.estimated_direct_edges == 0
    assert report.estimated_range_edges == 6
    assert report.estimated_expanded_edges == 505
    assert report.max_edges is None
    assert report.exceeded is False
    assert report.truncated is False
    assert report.scanned_formulas == 6
    assert report.top_sheets[0].sheet == "Calc"
    assert report.top_sheets[0].estimated_edges == 6
    assert report.top_sheets[0].estimated_expanded_edges == 505
    assert report.top_patterns[0].formula_count == 5
    assert report.top_patterns[0].total_edges == 5
    assert report.top_patterns[0].total_expanded_edges == 500
    assert report.top_patterns[0].largest_range_cells == 100

    # Also accepts an already-loaded fastpyxl Workbook and early max_edges cutoff
    loaded = fastpyxl.load_workbook(path, data_only=False)
    try:
        bounded = estimate_dependency_graph_edges(loaded, ["Calc!B6"], max_edges=3)
    finally:
        loaded.close()
    assert bounded.exceeded is True
    assert bounded.truncated is True
    assert bounded.estimated_edges > 3
    assert bounded.scanned_formulas < 6


def test_max_range_cells_error_not_masked_when_under_edge_budget(tmp_path: Path) -> None:
    path = tmp_path / "range_cap.xlsx"
    _write_simple_range_workbook(path, rows=100)

    with pytest.raises(ValueError, match="exceeding max_cells") as exc_info:
        create_dependency_graph(path, ["Sheet1!B1"], max_range_cells=10, max_edges=1000)
    assert not isinstance(exc_info.value, EdgeBudgetExceededError)


def test_hlookup_and_vlookup_edge_index_narrowing(tmp_path: Path) -> None:
    path = tmp_path / "hlookup.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, 1)
    for r in range(1, 11):
        for c in range(26):
            ws.write_number(r, c, r + c)
    # HLOOKUP index=3 on A2:Z10 -> row 2 + row 4 (2 range) + A1 (1 direct) = 3 stored, 53 expanded.
    ws.write_formula(0, 1, "=HLOOKUP(A1,A2:Z10,3,FALSE)")
    # VLOOKUP index=1 on B2:K11 -> key col (1 range) + A1 (1 direct) = 2 stored, 11 expanded.
    ws.write_formula(0, 2, "=VLOOKUP(A1,B2:K11,1,FALSE)")
    # VLOOKUP index=99 (past width) -> key col (1 range) + A1 (1 direct) = 2 stored, 11 expanded.
    ws.write_formula(0, 3, "=VLOOKUP(A1,B2:K11,99,FALSE)")
    wb.close()

    g_b1 = create_dependency_graph(path, ["Sheet1!B1"], max_edges=3)
    assert g_b1.edge_count() == 3
    assert g_b1.expanded_edge_count() == 53
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!B1"], max_edges=2)

    g_c1 = create_dependency_graph(path, ["Sheet1!C1"], max_edges=2)
    assert g_c1.edge_count() == 2
    assert g_c1.expanded_edge_count() == 11
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!C1"], max_edges=1)

    g_d1 = create_dependency_graph(path, ["Sheet1!D1"], max_edges=2)
    assert g_d1.edge_count() == 2
    assert g_d1.expanded_edge_count() == 11
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(path, ["Sheet1!D1"], max_edges=1)


def test_array_formula_conditional_ranges_and_range_targets(tmp_path: Path) -> None:
    from fastpyxl.worksheet.formula import ArrayFormula

    path = tmp_path / "array_if_targets.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    for r in range(1, 11):
        ws[f"A{r}"] = r
        ws[f"B{r}"] = r * 2
    ws["C1"] = ArrayFormula(ref="C1", text="=SUM(A1:A10*B1:B10)")  # 2 range edges (20 expanded)
    ws["C2"] = "=IF(A1>0,SUM(A1:A10),SUM(B1:B10))"  # 1 direct + 2 range edges (20 expanded)
    wb.save(path)

    # Range target Sheet1!C1:C2 -> 5 stored edges (1 direct + 4 range), 40 expanded logical edges.
    g = create_dependency_graph(path, ["Sheet1!C1:C2"], max_edges=5)
    assert g.edge_count() == 5
    assert g.expanded_edge_count() == 40

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, ["Sheet1!C1:C2"], max_edges=4)
    assert exc_info.value.estimated_edges == 5
    assert exc_info.value.estimated_expanded_edges == 40


def test_edge_budget_emits_trace_events_for_precheck_and_build(tmp_path: Path) -> None:
    from excel_grapher.grapher import DynamicRefTraceEvent, trace_dynamic_refs

    path = tmp_path / "trace_budget.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, 1)
    for r in range(50):
        ws.write_number(r, 1, r)
    ws.write_formula(0, 2, "=SUM(B1:B50)")
    ws.write_formula(0, 3, "=INDEX(B1:B50,A1)")
    wb.close()

    precheck_events: list[DynamicRefTraceEvent] = []
    with (
        trace_dynamic_refs(precheck_events.append),
        pytest.raises(EdgeBudgetExceededError),
    ):
        create_dependency_graph(path, ["Sheet1!C1"], load_values=False, max_edges=0)
    exceeded_pre = [e for e in precheck_events if e.kind == "edge-budget-exceeded"]
    assert len(exceeded_pre) == 1
    assert exceeded_pre[0].detail["phase"] == "precheck"
    assert exceeded_pre[0].detail["max_edges"] == 0
    assert exceeded_pre[0].detail["estimated_edges"] == 1
    assert exceeded_pre[0].detail["estimated_expanded_edges"] == 50

    wide_cfg = DynamicRefConfig(
        cell_type_env={
            "Sheet1!A1": CellType(kind=CellKind.NUMBER, interval=IntervalDomain(min=1, max=50))
        },
        limits=DynamicRefLimits(),
    )
    build_events: list[DynamicRefTraceEvent] = []
    with (
        trace_dynamic_refs(build_events.append),
        pytest.raises(EdgeBudgetExceededError),
    ):
        create_dependency_graph(
            path, ["Sheet1!D1"], load_values=False, dynamic_refs=wide_cfg, max_edges=10
        )
    exceeded_build = [e for e in build_events if e.kind == "edge-budget-exceeded"]
    assert len(exceeded_build) == 1
    assert exceeded_build[0].detail["phase"] == "build"
    assert exceeded_build[0].detail["max_edges"] == 10


def test_multi_sheet_ranking_in_diagnostics(tmp_path: Path) -> None:
    path = tmp_path / "multisheet.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_root = wb.add_worksheet("Root")
    ws_heavy = wb.add_worksheet("Heavy Sheet")
    ws_light = wb.add_worksheet("Light")

    ws_light.write_formula(0, 1, "=SUM(A1:A5)")  # 1 stored range edge (5 expanded)
    for r in range(3):
        ws_heavy.write_formula(r, 1, "=SUM(A1:A40)")  # 3 stored range edges (120 expanded)
    ws_root.write_formula(0, 0, "=Light!B1+SUM('Heavy Sheet'!B1:B3)")  # 2 stored (4 expanded)
    wb.close()

    report = estimate_dependency_graph_edges(path, ["Root!A1"])
    assert report.estimated_edges == 6
    assert report.estimated_direct_edges == 1
    assert report.estimated_range_edges == 5
    assert report.estimated_expanded_edges == 129
    assert [s.sheet for s in report.top_sheets] == ["Heavy Sheet", "Root", "Light"]
    assert report.top_sheets[0].estimated_edges == 3
    assert report.top_sheets[0].estimated_expanded_edges == 120
    assert report.top_sheets[0].formula_cells == 3
    assert report.top_patterns[0].sheet == "Heavy Sheet"
    assert report.top_patterns[0].formula_count == 3
    assert report.top_patterns[0].total_edges == 3
    assert report.top_patterns[0].total_expanded_edges == 120


def test_streaming_guard_groups_copied_dynamic_formulas_without_raw_formula(
    tmp_path: Path,
) -> None:
    """Copied dynamic-ref rows must group into one pattern even when `store_raw_formula=False`."""
    path = tmp_path / "streaming_group.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(50):
        ws.write_number(r, 1, r + 1)  # B1:B50 lookup values
    for r in range(10):
        ws.write_number(r, 0, 1)  # A1:A10 per-row selector
        # Shifting relative row ref `$A{r + 1}` -> normalized_formula has `$A$1`, `$A$2`, ...
        ws.write_formula(r, 2, f"=INDEX($B$1:$B$50,$A{r + 1})")
    wb.close()

    env = {
        f"Sheet1!A{r}": CellType(kind=CellKind.NUMBER, interval=IntervalDomain(min=1, max=50))
        for r in range(1, 11)
    }
    cfg = DynamicRefConfig(cell_type_env=env, limits=DynamicRefLimits())
    targets = [f"Sheet1!C{r}" for r in range(1, 11)]

    # Each formula has 51 edges (A{r} + B1:B50); 3 formulas = 153 > 120.
    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(
            path,
            targets,
            load_values=False,
            store_raw_formula=False,
            dynamic_refs=cfg,
            max_edges=120,
        )

    err = exc_info.value
    assert err.phase == "build"
    assert err.estimated_edges == 153
    assert len(err.report.top_patterns) == 1
    assert err.report.top_patterns[0].formula_count == 3
    assert err.report.top_patterns[0].total_edges == 153


def test_cumulative_expanding_ranges_group_into_single_pattern(tmp_path: Path) -> None:
    """Running-sum formulas (`=SUM($A$1:A2)`, `=SUM($A$1:A3)`, ...) group into one pattern."""
    path = tmp_path / "cumulative_pattern.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Series")
    for r in range(40):
        ws.write_number(r, 0, r + 1)
    for r in range(1, 40):
        ws.write_formula(r, 1, f"=SUM($A$1:A{r + 1})")
    wb.close()

    targets = [f"Series!B{r}" for r in range(2, 41)]
    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, targets, load_values=False, max_edges=18)

    err = exc_info.value
    assert err.phase == "precheck"
    # 19 formulas -> 19 stored range edges (sum of 2 + 3 + ... + 20 = 209 expanded logical edges).
    assert len(err.report.top_patterns) == 1
    pat = err.report.top_patterns[0]
    assert pat.formula_count == 19
    assert pat.total_edges == 19
    assert pat.total_expanded_edges == 209
    assert pat.sample_cell == "Series!B20"
    assert pat.largest_range_ref == "Series!A1:A20"
    assert pat.largest_range_cells == 20


def test_top_ranges_aggregates_shared_ranges_across_patterns(tmp_path: Path) -> None:
    """`top_ranges` aggregates a range shared across multiple patterns and multi-range formulas."""
    path = tmp_path / "shared_ranges.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_data = wb.add_worksheet("Data")
    for r in range(30):
        ws_data.write_number(r, 0, r + 1)
        ws_data.write_number(r, 1, r * 2)
    ws_a = wb.add_worksheet("SheetA")
    ws_a.write_formula(0, 0, "=SUM(Data!$A$1:$A$30)")
    ws_a.write_formula(1, 0, '=SUMIF(Data!$A$1:$A$30,">0",Data!$B$1:$B$30)')
    ws_b = wb.add_worksheet("SheetB")
    ws_b.write_formula(0, 0, "=AVERAGE(Data!$A$1:$A$30)")
    wb.close()

    report = estimate_dependency_graph_edges(path, ["SheetA!A1:A2", "SheetB!A1"])
    assert report.estimated_edges == 4
    assert report.estimated_expanded_edges == 120
    assert report.top_ranges
    top_rng = report.top_ranges[0]
    assert top_rng.range_ref == "Data!A1:A30"
    assert top_rng.cell_count == 30
    assert top_rng.occurrences == 3
    assert top_rng.total_edges == 3
    assert top_rng.total_expanded_edges == 90
    assert "Data!A1:A30" in report.format_message()
    assert "Data!B1:B30" in report.format_message()


def test_precheck_avoids_unnecessary_normalize_and_double_range_scan(tmp_path: Path) -> None:
    """Pre-check skips `FormulaNormalizer.normalize`, double range scans, and under-budget diagnostics."""
    from excel_grapher.grapher import edge_budget as edge_budget_mod

    path = tmp_path / "fast_precheck.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_macro = wb.add_worksheet("Macro and Market Data")
    for r in range(10):
        for c in range(10):
            ws_macro.write_number(r, c, r + c)
    ws_debt = wb.add_worksheet("New_Debt (Original Currency)")
    ws_debt.write_number(0, 0, 3)
    for r in range(1, 26):
        ws_debt.write_string(r, 1, f"ID{r:02d}")
        ws_debt.write_formula(
            r,
            5,
            f"=VLOOKUP(LEFT($B{r + 1},5),'Macro and Market Data'!$A$1:$J$10,$A$1,FALSE)",
        )
    wb.close()

    targets = [f"'New_Debt (Original Currency)'!F{r}" for r in range(2, 27)]
    with (
        patch.object(
            parser_mod.FormulaNormalizer,
            "normalize",
            wraps=parser_mod.FormulaNormalizer.normalize,
        ) as spy_normalize,
        patch.object(
            parser_mod,
            "parse_standalone_cell_refs",
            wraps=parser_mod.parse_standalone_cell_refs,
        ) as spy_standalone,
        patch.object(
            edge_budget_mod,
            "_scan_range_refs_with_spans",
            wraps=edge_budget_mod._scan_range_refs_with_spans,
        ) as spy_scan_ranges,
        pytest.raises(EdgeBudgetExceededError) as exc_info,
    ):
        create_dependency_graph(path, targets, load_values=False, max_edges=30)

    assert spy_normalize.call_count == 0
    assert spy_standalone.call_count == 0
    # Pre-check fast pass + abort diagnostic pass scan each formula's ranges once per pass (<= 2x).
    assert spy_scan_ranges.call_count == 2 * exc_info.value.report.scanned_formulas

    # Under-budget pre-check skips diagnostic pattern signature computation completely.
    with patch.object(
        edge_budget_mod,
        "_formula_pattern_signature",
        wraps=edge_budget_mod._formula_pattern_signature,
    ) as spy_sig:
        graph = create_dependency_graph(path, [targets[0]], load_values=False, max_edges=30)
    assert graph.edge_count() == 3
    assert graph.expanded_edge_count() == 102
    assert spy_sig.call_count == 0


def test_reversed_vlookup_range_origin_and_lowercase_formulas(tmp_path: Path) -> None:
    """Reversed VLOOKUP origin and lowercase cell refs match builder extraction exactly."""
    path = tmp_path / "reversed_lower.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws_tbl = wb.add_worksheet("Table")
    for r in range(10):
        for c in range(10):
            ws_tbl.write_number(r, c, r + c)
    ws = wb.add_worksheet("Calc")
    ws.write_number(0, 0, 1)
    # Reversed range J10:A1 normalizes to canonical A1:J10; index=3 => cols A & C (2 range) + A1 (1 direct) = 3 stored, 21 expanded.
    ws.write_formula(0, 1, "=VLOOKUP(A1,Table!$J$10:$A$1,3,FALSE)")
    # Lowercase range ref: 1 stored range edge, 100 expanded cells.
    ws.write_formula(0, 2, "=sum(Table!a1:j10)")
    wb.close()

    est = estimate_dependency_graph_edges(path, ["Calc!B1"])
    graph = create_dependency_graph(path, ["Calc!B1"], load_values=False, max_edges=3)
    assert est.estimated_edges == graph.edge_count() == 3
    assert est.estimated_expanded_edges == graph.expanded_edge_count() == 21
    with pytest.raises(EdgeBudgetExceededError) as exc_rev:
        create_dependency_graph(path, ["Calc!B1"], load_values=False, max_edges=2)
    assert exc_rev.value.estimated_edges == 3
    assert exc_rev.value.estimated_expanded_edges == 21

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, ["Calc!C1"], load_values=False, max_edges=0)
    assert exc_info.value.estimated_edges == 1
    assert exc_info.value.estimated_expanded_edges == 100


def test_max_depth_frontier_parity_with_rebuilt_edge_count(tmp_path: Path) -> None:
    """Estimator, streaming guard, and rebuilt `edge_count()` match across `max_depth` frontiers."""
    # Case 1: frontier formula with wide range (A1=B1, B1=SUM(C1:C20)).
    frontier_path = tmp_path / "frontier.xlsx"
    wb = xlsxwriter.Workbook(frontier_path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_formula(0, 0, "=B1")
    ws.write_formula(0, 1, "=SUM(C1:C20)")
    for r in range(20):
        ws.write_number(r, 2, r + 1)
    wb.close()

    for depth, expected_stored, expected_expanded in (
        (0, 0, 0),
        (1, 1, 1),
        (2, 2, 21),
        (50, 2, 21),
    ):
        est = estimate_dependency_graph_edges(frontier_path, ["Sheet1!A1"], max_depth=depth)
        graph = create_dependency_graph(
            frontier_path, ["Sheet1!A1"], max_depth=depth, max_edges=None, load_values=False
        )
        assert est.estimated_edges == graph.edge_count() == expected_stored
        assert est.estimated_expanded_edges == graph.expanded_edge_count() == expected_expanded

    # Frontier formula at depth 1 must NOT trigger a false-positive abort under max_edges=1.
    g_frontier = create_dependency_graph(
        frontier_path, ["Sheet1!A1"], max_depth=1, max_edges=1, load_values=False
    )
    assert g_frontier.edge_count() == 1
    assert g_frontier.expanded_edge_count() == 1

    # Case 2: 60-cell chain exceeding default max_depth=50.
    chain_path = tmp_path / "chain60.xlsx"
    wb2 = xlsxwriter.Workbook(chain_path)
    ws2 = wb2.add_worksheet("Sheet1")
    for r in range(60):
        ws2.write_formula(r, 0, f"=A{r + 2}")
    ws2.write_number(60, 0, 1)
    wb2.close()

    for depth in (0, 1, 50):
        est = estimate_dependency_graph_edges(chain_path, ["Sheet1!A1"], max_depth=depth)
        graph = create_dependency_graph(
            chain_path, ["Sheet1!A1"], max_depth=depth, max_edges=None, load_values=False
        )
        assert est.estimated_edges == graph.edge_count() == depth
        assert est.estimated_expanded_edges == graph.expanded_edge_count() == depth

    g_exact = create_dependency_graph(
        chain_path, ["Sheet1!A1"], max_depth=50, max_edges=50, load_values=False
    )
    assert g_exact.edge_count() == 50
    with pytest.raises(EdgeBudgetExceededError):
        create_dependency_graph(
            chain_path, ["Sheet1!A1"], max_depth=50, max_edges=49, load_values=False
        )

    # Case 3: streaming guard also ignores dropped frontier edges (literal INDEX at depth=max_depth).
    dyn_frontier = tmp_path / "dyn_frontier.xlsx"
    wb3 = xlsxwriter.Workbook(dyn_frontier)
    ws3 = wb3.add_worksheet("Sheet1")
    ws3.write_formula(0, 0, "=B1")
    ws3.write_formula(0, 1, "=INDEX(C1:C20,3)")
    wb3.close()
    g_dyn_frontier = create_dependency_graph(
        dyn_frontier, ["Sheet1!A1"], max_depth=1, max_edges=1, load_values=False
    )
    assert g_dyn_frontier.edge_count() == 1
    assert g_dyn_frontier.expanded_edge_count() == 1


def test_static_fixture_estimate_matches_rebuilt_edge_count() -> None:
    """`estimate_dependency_graph_edges` matches stored and expanded edge counts on static fixtures."""
    repo_root = Path(__file__).resolve().parents[3]
    fixture_paths = [
        repo_root / "examples" / "micro_workbooks" / "if_guards.xlsx",
        repo_root / "examples" / "micro_workbooks" / "taco_patterns.xlsx",
        repo_root / "examples" / "micro_workbooks" / "ffv2.xlsx",
    ]
    for path in fixture_paths:
        wb = fastpyxl.load_workbook(path, data_only=False)
        targets: list[str] = []
        try:
            for sh in wb.sheetnames:
                ws = wb[sh]
                for (_r, _c), cell in ws._cells.items():
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        prefix = f"'{sh}'" if " " in sh else sh
                        targets.append(f"{prefix}!{cell.coordinate}")
        finally:
            wb.close()
        assert targets, f"expected formula targets in {path}"
        est = estimate_dependency_graph_edges(path, targets)
        graph = create_dependency_graph(path, targets, max_edges=None, load_values=False)
        assert est.estimated_edges == graph.edge_count(), f"stored mismatch on {path.name}"
        assert est.estimated_direct_edges == graph.direct_edge_count(), (
            f"direct mismatch on {path.name}"
        )
        assert est.estimated_range_edges == graph.range_edge_count(), (
            f"range mismatch on {path.name}"
        )
        assert est.estimated_expanded_edges == graph.expanded_edge_count(), (
            f"expanded mismatch on {path.name}"
        )


def test_dynamic_ref_lower_bound_enforced_by_streaming_guard(tmp_path: Path) -> None:
    """Static pre-check masks INDEX/OFFSET/INDIRECT (lower bound); streaming guard enforces budget."""
    path = tmp_path / "static_dyn_lower_bound.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(20):
        ws.write_number(r, 1, r + 1)
    # Literal INDEX with dynamic_refs=None emits 1 compact range edge (B1:B20; 20 expanded) in builder.
    ws.write_formula(0, 0, "=INDEX(B1:B20,3)")
    # Static OFFSET emits 5 direct edges (B1:B5) in builder.
    ws.write_formula(1, 0, "=SUM(OFFSET(B1,0,0,5,1))")
    wb.close()

    assert estimate_dependency_graph_edges(path, ["Sheet1!A1"]).estimated_edges == 0
    g_idx = create_dependency_graph(path, ["Sheet1!A1"], max_edges=1, load_values=False)
    assert g_idx.edge_count() == 1
    assert g_idx.expanded_edge_count() == 20
    with pytest.raises(EdgeBudgetExceededError) as exc_idx:
        create_dependency_graph(path, ["Sheet1!A1"], max_edges=0, load_values=False)
    assert exc_idx.value.phase == "build"
    assert exc_idx.value.estimated_edges == 1
    assert exc_idx.value.estimated_expanded_edges == 20

    assert estimate_dependency_graph_edges(path, ["Sheet1!A2"]).estimated_edges == 0
    with pytest.raises(EdgeBudgetExceededError) as exc_off:
        create_dependency_graph(path, ["Sheet1!A2"], max_edges=3, load_values=False)
    assert exc_off.value.phase == "build"
    assert exc_off.value.estimated_edges == 5

    # Repo fixture tiny-dsa with cached dynamic refs: pre-check masks dynamic call, streaming guard enforces.
    repo_root = Path(__file__).resolve().parents[3]
    tiny_dsa = repo_root / "tests" / "fixtures" / "inverted_tree" / "tiny_dsa" / "tiny-dsa.xlsx"
    assert estimate_dependency_graph_edges(tiny_dsa, ["Inputs!B6"]).estimated_edges == 0
    g_dsa = create_dependency_graph(
        tiny_dsa,
        ["Inputs!B6"],
        use_cached_dynamic_refs=True,
        max_edges=3,
    )
    assert g_dsa.edge_count() == 3
    assert g_dsa.expanded_edge_count() == 10
    with pytest.raises(EdgeBudgetExceededError) as exc_dsa:
        create_dependency_graph(
            tiny_dsa,
            ["Inputs!B6"],
            use_cached_dynamic_refs=True,
            max_edges=2,
        )
    assert exc_dsa.value.phase == "build"
    assert exc_dsa.value.estimated_edges == 3
    assert exc_dsa.value.estimated_expanded_edges == 10


def test_three_d_sheet_ref_does_not_invent_edges(tmp_path: Path) -> None:
    """Unsupported 3D sheet-range tokens (`Sheet1:Sheet2!A1`) are not misread as 1 edge."""
    path = tmp_path / "three_d.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws1 = wb.add_worksheet("Sheet1")
    wb.add_worksheet("Sheet2")
    ws1.write_formula(0, 1, "=SUM(Sheet1:Sheet2!A1)")
    wb.close()

    report = estimate_dependency_graph_edges(path, ["Sheet1!B1"])
    assert report.estimated_edges == 0


def test_max_depth_frontier_back_edges_cycles_and_overlaps(tmp_path: Path) -> None:
    """Frontier formulas at `depth == max_depth` count exact surviving stored and expanded edges."""
    path = tmp_path / "frontier_back_edges.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    # Shared node at depth=1: A1 -> B1, C1 (2 direct); B1 -> C1:C20 (1 surviving range -> 3 stored, 3 expanded)
    ws.write_formula(0, 0, "=B1+C1")
    ws.write_formula(0, 1, "=SUM(C1:C20)")
    ws.write_number(0, 2, 10)
    # Cycle: D1=D2, D2=D1
    ws.write_formula(0, 3, "=D2")
    ws.write_formula(1, 3, "=D1")
    # Overlapping frontier rect: E1=SUM(F1:F10), F5=SUM(F5:F20) -> 2 stored range edges, 16 expanded at max_depth=1
    ws.write_formula(0, 4, "=SUM(F1:F10)")
    ws.write_formula(4, 5, "=SUM(F5:F20)")
    wb.close()

    cases = [
        (["Sheet1!A1"], 1, 3, 3),
        (["Sheet1!D1", "Sheet1!D2"], 0, 2, 2),
        (["Sheet1!D1"], 1, 2, 2),
        (["Sheet1!E1"], 1, 2, 16),
    ]
    for targets, depth, expected_stored, expected_expanded in cases:
        est = estimate_dependency_graph_edges(path, targets, max_depth=depth)
        graph = create_dependency_graph(
            path, targets, max_depth=depth, max_edges=expected_stored, load_values=False
        )
        assert est.estimated_edges == graph.edge_count() == expected_stored
        assert est.estimated_expanded_edges == graph.expanded_edge_count() == expected_expanded
        with pytest.raises(EdgeBudgetExceededError):
            create_dependency_graph(
                path, targets, max_depth=depth, max_edges=expected_stored - 1, load_values=False
            )


def test_mcve_1187_sumif_compact_stored_edges_budget(tmp_path: Path) -> None:
    """Issue #1187 MCVE: `max_edges` budgets stored compact edges, not expanded logical edges."""
    wb = fastpyxl.Workbook()
    data = wb.active
    assert data is not None
    data.title = "Data"
    for r in range(1, 1001):
        data.cell(r, 1, f"K{r % 10}")
        data.cell(r, 2, r)

    summary = wb.create_sheet("Summary")
    for r in range(1, 101):
        summary.cell(
            r,
            1,
            f'=SUMIF(Data!$A$1:$A$1000,"K{r % 10}",Data!$B$1:$B$1000)',
        )

    path = tmp_path / "mcve_sumif.xlsx"
    wb.save(path)

    targets = ["Summary!A1:A100"]

    # 200 stored range edges (0 direct + 200 range) vs 200,000 expanded logical edges.
    est = estimate_dependency_graph_edges(path, targets)
    assert est.estimated_edges == 200
    assert est.estimated_direct_edges == 0
    assert est.estimated_range_edges == 200
    assert est.estimated_expanded_edges == 200_000
    assert est.exceeded is False
    est_msg = est.format_message()
    assert "200 stored edges" in est_msg
    assert "200,000 expanded logical" in est_msg

    # Budget well above 200 stored edges (but far below 200,000 expanded edges) succeeds.
    est_under = estimate_dependency_graph_edges(path, targets, max_edges=50_000)
    assert est_under.exceeded is False
    assert est_under.estimated_edges == 200
    assert est_under.estimated_expanded_edges == 200_000
    assert "exceeded" not in est_under.format_message().lower()
    assert "limit: 50,000" in est_under.format_message()

    g = create_dependency_graph(path, targets, max_edges=50_000, load_values=False)
    assert g.edge_count() == 200
    assert g.direct_edge_count() == 0
    assert g.range_edge_count() == 200
    assert g.expanded_edge_count() == 200_000

    # Exact stored-edge boundary succeeds.
    g_exact = create_dependency_graph(path, targets, max_edges=200, load_values=False)
    assert g_exact.edge_count() == 200

    # One below stored-edge boundary fails in pre-check with compact-storage messaging.
    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, targets, max_edges=199, load_values=False)
    err = exc_info.value
    assert err.phase == "precheck"
    assert err.max_edges == 199
    assert err.estimated_edges == 200
    assert err.estimated_expanded_edges == 200_000
    assert err.report.estimated_direct_edges == 0
    assert err.report.estimated_range_edges == 200
    assert err.report.estimated_expanded_edges == 200_000

    msg = str(err)
    assert "stored edges" in msg
    assert "expanded logical" in msg
    assert "skip expanding static range references into per-cell edges" not in msg
    assert "materialize_edges=False" in msg


def test_stored_edge_dedup_and_1x1_collapse_parity(tmp_path: Path) -> None:
    """1x1 ranges collapse to direct edges; duplicate ranges dedup; overlaps stay distinct."""
    path = tmp_path / "stored_dedup.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(15):
        ws.write_number(r, 0, r + 1)
    # 1x1 range + same direct cell -> 1 direct, 0 range, 1 expanded
    ws.write_formula(0, 1, "=SUM(A1:A1)+A1")
    # Duplicate identical range -> 0 direct, 1 range, 10 expanded
    ws.write_formula(1, 1, "=SUM(A1:A10)+AVERAGE(A10:A1)")
    # Overlapping distinct ranges -> 0 direct, 2 range, 15 expanded
    ws.write_formula(2, 1, "=SUM(A1:A10)+SUM(A5:A15)")
    # Direct ref overlapping a range -> 1 direct, 1 range, 10 expanded
    ws.write_formula(3, 1, "=SUM(A1:A10)+A1")
    wb.close()

    expected = [
        ("Sheet1!B1", 1, 0, 1),
        ("Sheet1!B2", 0, 1, 10),
        ("Sheet1!B3", 0, 2, 15),
        ("Sheet1!B4", 1, 1, 10),
    ]
    for target, exp_direct, exp_range, exp_expanded in expected:
        exp_stored = exp_direct + exp_range
        est = estimate_dependency_graph_edges(path, [target])
        g = create_dependency_graph(path, [target], max_edges=exp_stored, load_values=False)
        assert est.estimated_direct_edges == g.direct_edge_count() == exp_direct
        assert est.estimated_range_edges == g.range_edge_count() == exp_range
        assert est.estimated_edges == g.edge_count() == exp_stored
        assert est.estimated_expanded_edges == g.expanded_edge_count() == exp_expanded
        with pytest.raises(EdgeBudgetExceededError) as exc_info:
            create_dependency_graph(path, [target], max_edges=exp_stored - 1, load_values=False)
        assert exc_info.value.estimated_edges == exp_stored
        assert exc_info.value.estimated_expanded_edges == exp_expanded


def test_streaming_guard_budgets_stored_edges_with_static_range_and_dynamic_ref(
    tmp_path: Path,
) -> None:
    """Streaming guard counts compact range edges as 1 stored edge even alongside dynamic refs."""
    path = tmp_path / "streaming_mixed.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, 1)  # A1 selector
    for r in range(100):
        ws.write_number(r, 1, r + 1)  # B1:B100
    # 1 compact range edge (B1:B100) + 6 direct dynamic edges (A1, B1..B5) = 7 stored, 101 expanded.
    ws.write_formula(0, 2, "=SUM(B1:B100)+INDEX(B1:B100,A1)")
    wb.close()

    cfg = DynamicRefConfig(
        cell_type_env={
            "Sheet1!A1": CellType(kind=CellKind.NUMBER, interval=IntervalDomain(min=1, max=5))
        },
        limits=DynamicRefLimits(),
    )

    g = create_dependency_graph(
        path, ["Sheet1!C1"], load_values=False, dynamic_refs=cfg, max_edges=7
    )
    assert g.edge_count() == 7
    assert g.direct_edge_count() == 6
    assert g.range_edge_count() == 1
    assert g.expanded_edge_count() == 101

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(
            path, ["Sheet1!C1"], load_values=False, dynamic_refs=cfg, max_edges=6
        )
    err = exc_info.value
    assert err.phase == "build"
    assert err.estimated_edges == 7
    assert err.estimated_expanded_edges == 101
    assert err.report.estimated_direct_edges == 6
    assert err.report.estimated_range_edges == 1
    assert err.report.estimated_expanded_edges == 101
    assert "7 stored edges" in str(err)
    assert "101 expanded logical" in str(err)


def test_array_if_fallback_formula_does_not_false_positive_in_precheck(tmp_path: Path) -> None:
    """Array-context IF fallback expands & deduplicates edges; pre-check must not overcount."""
    from fastpyxl.worksheet.formula import ArrayFormula

    path = tmp_path / "array_if_fallback.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    for r in range(1, 11):
        ws[f"A{r}"] = r
        ws[f"B{r}"] = r * 2
    # Array-context IF where branch cells overlap condition range: fallback deduplicates to 2 direct edges.
    ws["C1"] = ArrayFormula(ref="C1", text="=SUM(IF(A1:A2>0,A1,A2))")
    ws["C2"] = "=SUM(IF(A1:A2>0,A1,A2))"
    ws["C3"] = ArrayFormula(ref="C3", text="=IF(A1:A2>0,A1,A2)")
    # Array-context IF with two 10-cell ranges: fallback expands to 20 direct edges, 0 range edges.
    ws["C4"] = ArrayFormula(ref="C4", text="=SUM(IF(A1:A10>0,B1:B10,0))")
    wb.save(path)

    for target, expected_direct in (
        ("Sheet1!C1", 2),
        ("Sheet1!C2", 2),
        ("Sheet1!C3", 2),
        ("Sheet1!C4", 20),
    ):
        est = estimate_dependency_graph_edges(path, [target])
        g = create_dependency_graph(path, [target], max_edges=expected_direct, load_values=False)
        assert est.estimated_edges == g.edge_count() == expected_direct
        assert est.estimated_direct_edges == g.direct_edge_count() == expected_direct
        assert est.estimated_range_edges == g.range_edge_count() == 0
        assert est.estimated_expanded_edges == g.expanded_edge_count() == expected_direct

        with pytest.raises(EdgeBudgetExceededError) as exc_info:
            create_dependency_graph(
                path, [target], max_edges=expected_direct - 1, load_values=False
            )
        assert exc_info.value.estimated_edges == expected_direct
        assert exc_info.value.estimated_expanded_edges == expected_direct


def test_streaming_guard_frontier_expanded_edge_diagnostics(tmp_path: Path) -> None:
    """Streaming diagnostics restrict frontier range nodes to materialized members at `max_depth`."""
    path = tmp_path / "streaming_frontier.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(100):
        ws.write_number(r, 0, r + 1)
    ws.write_formula(0, 1, "=SUM(A1:A100)")
    ws.write_formula(0, 2, "=INDEX(A1:A100,1)")
    wb.close()

    targets = ["Sheet1!A1", "Sheet1!B1", "Sheet1!C1"]
    g = create_dependency_graph(path, targets, max_depth=0, max_edges=None, load_values=False)
    assert g.edge_count() == 2
    assert g.range_edge_count() == 2
    assert g.expanded_edge_count() == 2

    with pytest.raises(EdgeBudgetExceededError) as exc_info:
        create_dependency_graph(path, targets, max_depth=0, max_edges=1, load_values=False)
    err = exc_info.value
    assert err.phase == "build"
    assert err.estimated_edges == 2
    assert err.report.estimated_direct_edges == 0
    assert err.report.estimated_range_edges == 2
    assert err.estimated_expanded_edges == 2
    assert err.report.estimated_expanded_edges == 2
    assert err.report.top_ranges
    assert err.report.top_ranges[0].range_ref == "Sheet1!A1:A100"
    assert err.report.top_ranges[0].cell_count == 1
    assert err.report.top_ranges[0].occurrences == 2
    assert err.report.top_ranges[0].total_edges == 2
    assert err.report.top_ranges[0].total_expanded_edges == 2


def test_many_disjoint_ranges_with_blanks_exact_expanded_count(tmp_path: Path) -> None:
    """Rectangle union stays exact beyond 64 distinct ranges and never goes negative with blanks."""
    path = tmp_path / "many_ranges.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(65):
        ws.write_number(r, 0, r + 1)
        ws.write_number(r, 1, r + 101)
    # 65 disjoint 2-cell ranges: 65 stored range edges, 130 cells total, minus 4 blanked (B1:B4) = 126.
    args = ",".join(f"A{r}:B{r}" for r in range(1, 66))
    ws.write_formula(0, 2, f"=SUM({args})")
    # Also test 65 blank ranges covering a single 65-cell range A1:A65.
    ws.write_formula(1, 2, "=SUM(A1:A65)")
    wb.close()

    est = estimate_dependency_graph_edges(path, ["Sheet1!C1"], blank_ranges=["Sheet1!B1:B4"])
    g = create_dependency_graph(
        path, ["Sheet1!C1"], blank_ranges=["Sheet1!B1:B4"], max_edges=65, load_values=False
    )
    assert est.estimated_edges == g.edge_count() == 65
    assert est.estimated_range_edges == g.range_edge_count() == 65
    assert est.estimated_expanded_edges == g.expanded_edge_count() == 126

    # 65 separate blank ranges completely covering A1:A65 -> 0 stored, 0 expanded.
    blanks_65 = [f"Sheet1!A{r}:A{r}" for r in range(1, 66)]
    est_all_blank = estimate_dependency_graph_edges(path, ["Sheet1!C2"], blank_ranges=blanks_65)
    g_all_blank = create_dependency_graph(
        path, ["Sheet1!C2"], blank_ranges=blanks_65, max_edges=0, load_values=False
    )
    assert est_all_blank.estimated_edges == g_all_blank.edge_count() == 0
    assert est_all_blank.estimated_expanded_edges == g_all_blank.expanded_edge_count() == 0
