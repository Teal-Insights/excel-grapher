"""Integration and parity tests for non-literal HLOOKUP/VLOOKUP narrowing (#1171)."""

from __future__ import annotations

from pathlib import Path
from typing import Annotated, Literal
from unittest.mock import patch

import pytest
import xlsxwriter

from excel_grapher import create_dependency_graph
from excel_grapher.core.cell_types import Between
from excel_grapher.grapher import builder as builder_mod
from excel_grapher.grapher.dynamic_refs import DynamicRefConfig
from excel_grapher.grapher.graph_consistency import (
    GraphConsistencyKind,
    collect_graph_consistency_issues,
)
from tests.integration.utils.parity_harness import evaluate_targets


def _mtds_affine_workbook(path: Path) -> None:
    """Workbook reproducing MTDS affine cancellation across quoted sheet names."""
    wb = xlsxwriter.Workbook(path)
    existing = wb.add_worksheet("Existing_Debt")
    macro = wb.add_worksheet("Macro and Market Data")
    new_debt = wb.add_worksheet("New_Debt (Original Currency)")

    # Base year leaf (unconstrained) and +1 offset on Existing_Debt.
    existing.write_number(6, 1, 2025)  # B7 = 2025
    existing.write_formula(7, 1, "=B7+1", None, 2026)  # B8 = 2026

    # Year header chain on New_Debt (Original Currency): D4..F4 = B7+1 .. B7+3.
    new_debt.write_formula(3, 3, "=Existing_Debt!$B$7+1", None, 2026)  # D4
    new_debt.write_formula(3, 4, "=D4+1", None, 2027)  # E4
    new_debt.write_formula(3, 5, "=E4+1", None, 2028)  # F4

    # Lookup table 'Macro and Market Data'!$B$1:$H$3 (7 columns, 3 rows).
    # Key col B has keys "USD", "EUR", "JPY"; col 6 (G) has results; cols C..F and H have errors.
    keys = ["USD", "EUR", "JPY"]
    for r, k in enumerate(keys):
        macro.write_string(r, 1, k)  # B1:B3 keys
        for c in (2, 3, 4, 5, 7):  # skipped cols C, D, E, F, H
            macro.write_formula(r, c, "=1/0")
        macro.write_number(r, 6, (r + 1) * 100)  # G1:G3 (col 6 of B:H)

    # Host formula: F$4 - Existing_Debt!$B$8 + 4 = (B7+3) - (B7+1) + 4 = 6 (col G).
    new_debt.write_string(5, 0, "EUR")  # A6
    new_debt.write_formula(
        5,
        5,
        "=VLOOKUP($A6,'Macro and Market Data'!$B$1:$H$3,F$4-Existing_Debt!$B$8+4,FALSE)",
        None,
        200,
    )
    wb.close()


@pytest.mark.parametrize("capture_provenance", [False, True])
def test_vlookup_affine_cancellation_narrows_and_evaluates(
    tmp_path: Path, capture_provenance: bool
) -> None:
    path = tmp_path / "mtds_affine.xlsx"
    _mtds_affine_workbook(path)
    target = "'New_Debt (Original Currency)'!F6"

    graph = create_dependency_graph(
        path,
        [target],
        load_values=True,
        capture_dependency_provenance=capture_provenance,
    )

    deps = graph.get_dependencies(target)
    # Key col B1:B3 and result col G1:G3 are included; skipped cols C..F, H are absent.
    for row in (1, 2, 3):
        assert f"'Macro and Market Data'!B{row}" in deps
        assert f"'Macro and Market Data'!G{row}" in deps
        for skipped_col in ("C", "D", "E", "F", "H"):
            assert f"'Macro and Market Data'!{skipped_col}{row}" not in deps
            assert f"'Macro and Market Data'!{skipped_col}{row}" not in graph

    assert collect_graph_consistency_issues(graph) == ()
    assert evaluate_targets(graph, [target]) == {target: 200}


def test_vlookup_embedded_if_branch_set_narrows_without_constraints(tmp_path: Path) -> None:
    path = tmp_path / "embedded_if.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")

    # Table B1:G3 (6 columns): col 1 (B) keys, col 2 (C) & col 5 (F) results,
    # cols D, E, G unread (D2 closes a spurious cycle if not skipped).
    for r in range(3):
        ws.write_number(r, 1, r + 1)  # B1:B3 keys
        ws.write_number(r, 2, (r + 1) * 10)  # C1:C3 col 2
        ws.write_number(r, 5, (r + 1) * 100)  # F1:F3 col 5
        ws.write_formula(r, 4, "=1/0")  # E1:E3 unread error
        ws.write_formula(r, 6, "=1/0")  # G1:G3 unread error
    ws.write_formula(1, 3, "=A1+1")  # D2 would form a cycle if col 3 were kept

    ws.write_number(4, 0, 2)  # A5 lookup key
    ws.write_boolean(0, 7, True)  # H1 toggle
    ws.write_formula(0, 0, "=VLOOKUP(A5,B1:G3,IF($H$1=TRUE,5,2),FALSE)", None, 200)
    wb.close()

    graph = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        capture_dependency_provenance=True,
    )

    deps = graph.get_dependencies("Sheet1!A1")
    assert deps == frozenset(
        {
            "Sheet1!A5",
            "Sheet1!H1",
            "Sheet1!B1",
            "Sheet1!B2",
            "Sheet1!B3",
            "Sheet1!C1",
            "Sheet1!C2",
            "Sheet1!C3",
            "Sheet1!F1",
            "Sheet1!F2",
            "Sheet1!F3",
        }
    )
    assert graph.cycle_report().has_may_cycles is False
    assert graph.cycle_report().has_must_cycles is False
    assert collect_graph_consistency_issues(graph) == ()
    assert evaluate_targets(graph, ["Sheet1!A1"]) == {"Sheet1!A1": 200}


def _leaf_chain_two_sheet_workbook(path: Path) -> None:
    """Table Data!A1:G3; Sheet1!E3=0 leaf feeds +1 chain to J3=5; Sheet1!A1 uses $J$3."""
    wb = xlsxwriter.Workbook(path)
    s1 = wb.add_worksheet("Sheet1")
    data = wb.add_worksheet("Data")

    for r in range(3):
        data.write_number(r, 0, r + 1)  # Data!A1:A3 keys
        for c in range(1, 7):
            data.write_number(r, c, (r + 1) * 10 + c + 1)  # 1-based col index encoded

    s1.write_number(2, 4, 0)  # E3 = 0
    s1.write_formula(2, 5, "=E3+1", None, 1)  # F3 = 1
    s1.write_formula(2, 6, "=F3+1", None, 2)  # G3 = 2
    s1.write_formula(2, 7, "=G3+1", None, 3)  # H3 = 3
    s1.write_formula(2, 8, "=H3+1", None, 4)  # I3 = 4
    s1.write_formula(2, 9, "=I3+1", None, 5)  # J3 = 5

    s1.write_number(0, 1, 2)  # B1 key = 2
    s1.write_formula(0, 0, "=VLOOKUP(B1,Data!A1:G3,$J$3,FALSE)", None, 25)
    wb.close()


def test_leaf_chain_index_fallback_dynamic_refs_and_cached(tmp_path: Path) -> None:
    path = tmp_path / "leaf_chain.xlsx"
    _leaf_chain_two_sheet_workbook(path)

    # 1) Default mode: E3 is unconstrained -> sound fallback keeps full 7-col table.
    g_default = create_dependency_graph(path, ["Sheet1!A1"], load_values=True)
    deps_default = g_default.get_dependencies("Sheet1!A1")
    assert "Data!B1" in deps_default
    assert "Data!G3" in deps_default
    assert collect_graph_consistency_issues(g_default) == ()

    # 2) Empty dynamic_refs constraints: must NOT raise DynamicRefError; falls back soundly.
    g_empty_dyn = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        dynamic_refs=DynamicRefConfig.from_constraints({}),
    )
    assert g_empty_dyn.get_dependencies("Sheet1!A1") == deps_default
    assert collect_graph_consistency_issues(g_empty_dyn) == ()

    # 3) Constrained leaf E3=0 via dynamic_refs: narrows to key col A + col 5 (E).
    g_dyn_lit = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        dynamic_refs=DynamicRefConfig.from_constraints({"Sheet1!E3": Literal[0]}),
        capture_dependency_provenance=True,
    )
    deps_lit = g_dyn_lit.get_dependencies("Sheet1!A1")
    assert deps_lit == frozenset(
        {
            "Sheet1!B1",
            "Sheet1!J3",
            "Data!A1",
            "Data!A2",
            "Data!A3",
            "Data!E1",
            "Data!E2",
            "Data!E3",
        }
    )
    assert collect_graph_consistency_issues(g_dyn_lit) == ()
    assert evaluate_targets(g_dyn_lit, ["Sheet1!A1"]) == {"Sheet1!A1": 25}

    # 4) Interval constraint E3 in [0, 1]: narrows to key col A + cols 5 (E) & 6 (F).
    g_dyn_interval = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        dynamic_refs=DynamicRefConfig.from_constraints(
            {"Sheet1!E3": Annotated[int, Between(0, 1)]}
        ),
    )
    deps_interval = g_dyn_interval.get_dependencies("Sheet1!A1")
    assert "Data!E2" in deps_interval
    assert "Data!F2" in deps_interval
    assert "Data!B2" not in deps_interval
    assert "Data!G2" not in deps_interval
    assert collect_graph_consistency_issues(g_dyn_interval) == ()

    # 5) use_cached_dynamic_refs=True: narrows to key col A + col 5 (E).
    g_cached = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        use_cached_dynamic_refs=True,
        capture_dependency_provenance=True,
    )
    assert g_cached.get_dependencies("Sheet1!A1") == deps_lit
    assert collect_graph_consistency_issues(g_cached) == ()
    assert evaluate_targets(g_cached, ["Sheet1!A1"]) == {"Sheet1!A1": 25}


def test_vlookup_match_index_narrows_with_dynamic_refs(tmp_path: Path) -> None:
    path = tmp_path / "vlookup_match.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")

    headers = ["Key", "Alpha", "Beta", "Gamma", "Delta"]
    for c, h in enumerate(headers):
        ws.write_string(0, c + 1, h)  # B1:F1
        ws.write_number(1, c + 1, (c + 1) * 10)  # B2:F2
        ws.write_number(2, c + 1, (c + 1) * 100)  # B3:F3
    ws.write_number(1, 1, 1)  # B2 key=1
    ws.write_number(2, 1, 2)  # B3 key=2
    ws.write_string(0, 7, "Gamma")  # H1 header needle (col 4 -> E)
    ws.write_formula(0, 0, "=VLOOKUP(2,B1:F3,MATCH($H$1,$B$1:$F$1,0),FALSE)", None, 400)
    wb.close()

    # Without constraints: falls back cleanly without DynamicRefError.
    g_unconstrained = create_dependency_graph(path, ["Sheet1!A1"], load_values=True)
    assert "Sheet1!C2" in g_unconstrained.get_dependencies("Sheet1!A1")
    assert collect_graph_consistency_issues(g_unconstrained) == ()

    # With constraints on H1 and header cells: exact MATCH narrows to col 4 (E).
    cfg = DynamicRefConfig.from_constraints(
        {
            "Sheet1!H1": Literal["Gamma"],
            "Sheet1!B1": Literal["Key"],
            "Sheet1!C1": Literal["Alpha"],
            "Sheet1!D1": Literal["Beta"],
            "Sheet1!E1": Literal["Gamma"],
            "Sheet1!F1": Literal["Delta"],
        }
    )
    g_narrowed = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        dynamic_refs=cfg,
    )
    deps = g_narrowed.get_dependencies("Sheet1!A1")
    # Key col B1:B3, result col E1:E3, plus MATCH header range B1:F1 and H1.
    assert "Sheet1!E2" in deps
    assert "Sheet1!E3" in deps
    assert "Sheet1!C2" not in deps
    assert "Sheet1!D2" not in deps
    assert "Sheet1!F2" not in deps
    assert collect_graph_consistency_issues(g_narrowed) == ()
    assert evaluate_targets(g_narrowed, ["Sheet1!A1"]) == {"Sheet1!A1": 400}


def test_geometry_first_skips_expand_range_ref_and_large_table_budget(tmp_path: Path) -> None:
    path = tmp_path / "wide_table.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    data = wb.add_worksheet("Data")

    # 100 rows x 100 cols = 10,000 cells (> max_range_cells=500),
    # narrowed key col A + result col 50 (AX) = 200 cells (<= 500).
    data.write_number(0, 0, 1)
    data.write_number(0, 49, 999)
    data.write_number(99, 99, 0)

    ws.write_number(0, 1, 2025)  # B1 base
    ws.write_formula(0, 2, "=B1+50", None, 2075)  # C1
    ws.write_formula(0, 0, "=VLOOKUP(1,Data!$A$1:$CV$100,C1-B1,FALSE)", None, 999)
    wb.close()

    with patch.object(
        builder_mod, "expand_range_ref", wraps=builder_mod.expand_range_ref
    ) as spy_expand:
        graph = create_dependency_graph(
            path,
            ["Sheet1!A1"],
            load_values=True,
            max_range_cells=500,
            capture_dependency_provenance=True,
        )

    assert spy_expand.call_count == 0
    deps = graph.get_dependencies("Sheet1!A1")
    assert len(deps) == 202  # 100 key cells + 100 col-50 cells + B1 + C1
    assert "Data!A1" in deps
    assert "Data!AX1" in deps
    assert "Data!B1" not in deps
    assert collect_graph_consistency_issues(graph) == ()
    assert evaluate_targets(graph, ["Sheet1!A1"]) == {"Sheet1!A1": 999}


def test_hlookup_column_intrinsic_and_consistency_catches_stale_rewrite(tmp_path: Path) -> None:
    path = tmp_path / "hlookup_intrinsic.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")

    for c in range(1, 4):
        ws.write_number(0, c, c)  # B1:D1 headers
        ws.write_formula(1, c, "=1/0")  # B2:D2 unread row 2
        ws.write_number(2, c, c * 10)  # B3:D3 row 3
        ws.write_number(3, c, c * 100)  # B4:D4 row 4
    ws.write_formula(0, 0, "=HLOOKUP(2,B1:D4,COLUMN(D1)-COLUMN(B1)+1,FALSE)", None, 20)
    wb.close()

    graph = create_dependency_graph(path, ["Sheet1!A1"], load_values=True)
    assert graph.get_dependencies("Sheet1!A1") == frozenset(
        {"Sheet1!B1", "Sheet1!C1", "Sheet1!D1", "Sheet1!B3", "Sheet1!C3", "Sheet1!D3"}
    )
    assert collect_graph_consistency_issues(graph) == ()
    assert evaluate_targets(graph, ["Sheet1!A1"]) == {"Sheet1!A1": 20}

    # Rewriting the formula to index row 4 without rewiring must be flagged.
    graph.set_node_formula(
        "Sheet1!A1",
        "=HLOOKUP(2,B1:D4,IF($E$1=TRUE,4,2),FALSE)",
        "=HLOOKUP(2,Sheet1!B1:D4,IF(Sheet1!E1=TRUE,4,2),FALSE)",
    )
    issues = collect_graph_consistency_issues(graph)
    kinds = {issue.kind for issue in issues}
    assert GraphConsistencyKind.missing_formula_edge in kinds
    assert GraphConsistencyKind.extra_formula_edge in kinds


def test_cached_lookup_rewrite_without_rewire_is_flagged_fail_closed(tmp_path: Path) -> None:
    """Rewriting a cached-narrowed VLOOKUP index without rewiring must fail consistency."""
    path = tmp_path / "cached_rewrite.xlsx"
    _leaf_chain_two_sheet_workbook(path)

    graph = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        use_cached_dynamic_refs=True,
    )
    assert collect_graph_consistency_issues(graph) == ()

    # Graph holds Data!A* (key) and Data!E* (col 5). Rewriting $J$3 -> $J$3+1
    # shifts the read to Data!F* (col 6) without updating edges.
    graph.set_node_formula(
        "Sheet1!A1",
        "=VLOOKUP(B1,Data!A1:G3,$J$3+1,FALSE)",
        "=VLOOKUP(Sheet1!B1,Data!A1:G3,Sheet1!J3+1,FALSE)",
    )
    issues = collect_graph_consistency_issues(graph)
    missing = {i.to_key for i in issues if i.kind is GraphConsistencyKind.missing_formula_edge}
    extra = {i.to_key for i in issues if i.kind is GraphConsistencyKind.extra_formula_edge}
    assert {"Data!F1", "Data!F2", "Data!F3"} <= missing
    assert {"Data!E1", "Data!E2", "Data!E3"} <= extra


def test_dynamic_refs_lookup_rewrite_without_rewire_is_flagged_fail_closed(
    tmp_path: Path,
) -> None:
    """Rewriting a dynamic_refs-narrowed VLOOKUP index without rewiring must fail consistency."""
    path = tmp_path / "dyn_rewrite.xlsx"
    _leaf_chain_two_sheet_workbook(path)

    graph = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        dynamic_refs=DynamicRefConfig.from_constraints({"Sheet1!E3": Literal[0]}),
    )
    assert collect_graph_consistency_issues(graph) == ()

    graph.set_node_formula(
        "Sheet1!A1",
        "=VLOOKUP(B1,Data!A1:G3,$J$3+1,FALSE)",
        "=VLOOKUP(Sheet1!B1,Data!A1:G3,Sheet1!J3+1,FALSE)",
    )
    issues = collect_graph_consistency_issues(graph)
    missing = {i.to_key for i in issues if i.kind is GraphConsistencyKind.missing_formula_edge}
    extra = {i.to_key for i in issues if i.kind is GraphConsistencyKind.extra_formula_edge}
    assert {"Data!F1", "Data!F2", "Data!F3"} <= missing
    assert {"Data!E1", "Data!E2", "Data!E3"} <= extra


def test_fallback_lookup_missing_interior_edge_is_flagged_fail_closed(tmp_path: Path) -> None:
    """Deleting an interior edge from an unnarrowed full-table lookup must fail consistency."""
    path = tmp_path / "fallback_missing.xlsx"
    _leaf_chain_two_sheet_workbook(path)

    graph = create_dependency_graph(path, ["Sheet1!A1"], load_values=True)
    assert collect_graph_consistency_issues(graph) == ()

    graph.remove_node("Data!C2")
    issues = collect_graph_consistency_issues(graph)
    missing = {i.to_key for i in issues if i.kind is GraphConsistencyKind.missing_formula_edge}
    assert "Data!C2" in missing


def test_vlookup_match_index_narrows_with_cached_dynamic_refs(tmp_path: Path) -> None:
    """Tier C cached evaluation handles MATCH in HLOOKUP/VLOOKUP index arguments."""
    path = tmp_path / "vlookup_match_cached.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")

    headers = ["Key", "Alpha", "Beta", "Gamma", "Delta"]
    for c, h in enumerate(headers):
        ws.write_string(0, c + 1, h)  # B1:F1
        ws.write_number(1, c + 1, (c + 1) * 10)  # B2:F2
        ws.write_number(2, c + 1, (c + 1) * 100)  # B3:F3
    ws.write_number(1, 1, 1)  # B2 key=1
    ws.write_number(2, 1, 2)  # B3 key=2
    ws.write_string(0, 7, "Gamma")  # H1 header needle -> col 4 (E)
    ws.write_formula(0, 0, "=VLOOKUP(2,B1:F3,MATCH($H$1,$B$1:$F$1,0),FALSE)", None, 400)
    wb.close()

    g_cached = create_dependency_graph(
        path,
        ["Sheet1!A1"],
        load_values=True,
        use_cached_dynamic_refs=True,
        capture_dependency_provenance=True,
    )
    deps = g_cached.get_dependencies("Sheet1!A1")
    assert "Sheet1!E2" in deps
    assert "Sheet1!E3" in deps
    assert "Sheet1!C2" not in deps
    assert "Sheet1!D2" not in deps
    assert "Sheet1!F2" not in deps
    assert collect_graph_consistency_issues(g_cached) == ()
    assert evaluate_targets(g_cached, ["Sheet1!A1"]) == {"Sheet1!A1": 400}

    # Rewriting MATCH(...) -> MATCH(...)+1 without rewiring must be flagged.
    g_cached.set_node_formula(
        "Sheet1!A1",
        "=VLOOKUP(2,B1:F3,MATCH($H$1,$B$1:$F$1,0)+1,FALSE)",
        "=VLOOKUP(2,Sheet1!B1:F3,MATCH(Sheet1!H1,Sheet1!B1:F1,0)+1,FALSE)",
    )
    issues = collect_graph_consistency_issues(g_cached)
    missing = {i.to_key for i in issues if i.kind is GraphConsistencyKind.missing_formula_edge}
    extra = {i.to_key for i in issues if i.kind is GraphConsistencyKind.extra_formula_edge}
    assert {"Sheet1!F2", "Sheet1!F3"} <= missing
    assert {"Sheet1!E2", "Sheet1!E3"} <= extra


def test_provenance_collector_fallback_does_not_treat_uncached_formula_as_zero(
    tmp_path: Path,
) -> None:
    """Direct collect_provenance_for_formula() must not coerce missing formula cache to 0."""
    import fastpyxl

    from excel_grapher.grapher.provenance_collect import collect_provenance_for_formula

    path = tmp_path / "uncached_non_affine_prov.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    for r in range(3):
        ws.write_number(r, 1, r + 1)
        for c in range(2, 6):
            ws.write_number(r, c, (r + 1) * 10 + c)
    ws.write_number(0, 6, 4)  # G1
    ws.write_formula(0, 7, "=SQRT(G1)")  # H1 non-affine formula, NO cached value!
    ws.write_formula(0, 0, "=VLOOKUP(1,B1:F3,H1+1,FALSE)")
    wb.close()

    wb_f = fastpyxl.load_workbook(path, data_only=False)
    try:
        prov = collect_provenance_for_formula(
            "=VLOOKUP(1,Sheet1!B1:F3,Sheet1!H1+1,FALSE)",
            normalized_formula="=VLOOKUP(1,Sheet1!B1:F3,Sheet1!H1+1,FALSE)",
            current_sheet="Sheet1",
            current_a1="A1",
            named_ranges={},
            named_range_ranges={},
            defined_names=set(),
            expand_ranges=True,
            max_range_cells=50_000,
            use_cached_dynamic_refs=True,
            dynamic_refs=None,
            wb_formulas=wb_f,
            resolve_cached_value=lambda _sh, _a1: None,
        )
    finally:
        wb_f.close()

    # Must fall back to full table B1:F3 (not narrow to col 1 as if H1=0 -> 0+1=1).
    assert "Sheet1!C1" in prov
    assert "Sheet1!F3" in prov
