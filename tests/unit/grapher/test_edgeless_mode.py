"""Tests for edge-less node collection mode (issue #1173)."""

from __future__ import annotations

import copy
import math
import pickle
from pathlib import Path
from typing import Any, Literal

import fastpyxl
import pytest
from fastpyxl.styles import Font
from fastpyxl.workbook.defined_name import DefinedName
from fastpyxl.worksheet.formula import ArrayFormula

import excel_grapher
from excel_grapher import (
    GRAPH_CACHE_SCHEMA_VERSION,
    CodeGenerator,
    DependencyGraph,
    DynamicRefConfig,
    FormulaEvaluator,
    MaterializedEdgesRequiredError,
    build_taco_index,
    create_dependency_graph,
    dump_graph,
    load_graph,
    select_path_induced_subgraph,
    select_shortest_path_subgraph,
    to_graphviz,
    to_mermaid,
    to_networkx,
    to_series_graph,
    to_sheet_graph,
    to_web_viz_payload,
    validate_graph,
    write_workbook,
)
from excel_grapher.exporter.projection import project_identity_transits, project_optimal
from excel_grapher.grapher.cache import dependency_graph_from_json, dependency_graph_to_json
from excel_grapher.grapher.graph import GraphReadView
from excel_grapher.grapher.graph_pickle import _GRAPH_BLOB_MAGIC, _GRAPH_BLOB_VERSION
from excel_grapher.grapher.lightweight_viz import build_lightweight_viz_core
from excel_grapher.grapher.node import make_cell_node
from excel_grapher.grapher.type_analysis_cache import TypeAnalysisCache
from excel_grapher.series_bindings import derive_input_series, load_series_bindings

REPO_ROOT = Path(__file__).resolve().parents[3]
TINY_DSA_XLSX = REPO_ROOT / "tests/fixtures/inverted_tree/tiny_dsa/tiny-dsa.xlsx"
TINY_DSA_BINDINGS = REPO_ROOT / "tests/fixtures/inverted_tree/tiny_dsa/bindings"
TINY_DSA_LABELLED_XLSX = (
    REPO_ROOT / "tests/fixtures/inverted_tree/tiny_dsa_labelled/tiny-dsa-labelled.xlsx"
)
TINY_DSA_LABELLED_BINDINGS = REPO_ROOT / "tests/fixtures/inverted_tree/tiny_dsa_labelled/bindings"
EXTRACTION_BASICS_XLSX = REPO_ROOT / "examples/micro_workbooks/extraction_basics.xlsx"
IF_GUARDS_XLSX = REPO_ROOT / "examples/micro_workbooks/if_guards.xlsx"


def _values_equal(a: Any, b: Any) -> bool:
    if isinstance(a, float) and isinstance(b, float):
        if math.isnan(a) and math.isnan(b):
            return True
        return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-12)
    return a == b


def _make_rich_workbook(path: Path) -> Path:
    """Create a workbook exercising ranges, sparse blanks, whole-col/row, 3-D, names, and dynamic refs."""
    wb = fastpyxl.Workbook()
    ws1 = wb.active
    assert ws1 is not None
    ws1.title = "Data Sheet (1)"
    ws1["A1"] = 10
    # A2 intentionally left blank (not in XML)
    ws1["A3"] = 20
    # A4 styled-only blank cell
    ws1["A4"].font = Font(bold=True)
    ws1["A5"] = 30
    ws1["B1"] = "alpha"
    ws1["B2"] = "beta"
    ws1["B3"] = "gamma"
    ws1["C1"] = 100
    ws1["C2"] = 200
    ws1["C3"] = 300
    ws1["D1"] = 2  # dynamic selector for OFFSET / INDEX / INDIRECT

    ws2 = wb.create_sheet("Mid")
    ws2["A1"] = 5

    ws3 = wb.create_sheet("Calc")
    ws3["A1"] = 7
    # Range sum spanning populated, XML-absent blank, and styled-only blank
    ws3["B1"] = "=SUM('Data Sheet (1)'!A1:A5)"
    # Explicit ISBLANK on XML-absent and styled-only blanks
    ws3["B2"] = "=ISBLANK('Data Sheet (1)'!A2)"
    ws3["B3"] = "=ISBLANK('Data Sheet (1)'!A4)"
    # Reference to blank cell beyond sheet max_row
    ws3["B4"] = "='Data Sheet (1)'!Z99 + 5"
    # Whole-column and whole-row references
    ws3["B5"] = "=SUM('Data Sheet (1)'!A:A)"
    ws3["B6"] = "=SUM('Data Sheet (1)'!1:1)"
    # Lookup over multi-column range
    ws3["B7"] = "=VLOOKUP(\"beta\", 'Data Sheet (1)'!B1:C3, 2, FALSE)"
    # SUMIF over range with blanks
    ws3["B8"] = "=SUMIF('Data Sheet (1)'!A1:A5, \">15\")"
    # Dynamic refs: OFFSET, INDEX, INDIRECT
    ws3["B9"] = "=OFFSET('Data Sheet (1)'!C1, 'Data Sheet (1)'!D1 - 1, 0)"
    ws3["B10"] = "=INDEX('Data Sheet (1)'!C1:C3, 'Data Sheet (1)'!D1)"
    ws3["B11"] = "=INDIRECT(\"'Data Sheet (1)'!C\" & 'Data Sheet (1)'!D1)"
    # Named cell and named range
    ws3["B12"] = "=MyVal + SUM(MyRange)"
    # 3-D cross-sheet sum
    ws3["B13"] = "=SUM('Data Sheet (1)'!A1:Calc!A1)"
    # Literal-only formula
    ws3["B14"] = "=1 + 2"
    # Array formula
    ws3["B15"] = ArrayFormula("B15:B15", "=SUM('Data Sheet (1)'!A1:A3*2)")

    wb.defined_names.add(DefinedName("MyVal", attr_text="'Data Sheet (1)'!$A$1"))
    wb.defined_names.add(DefinedName("MyRange", attr_text="'Data Sheet (1)'!$C$1:$C$3"))
    wb.save(path)
    return path


def _make_large_range_workbook(path: Path, *, rows: int = 400, formulas: int = 200) -> Path:
    """Create a workbook whose static range edges would be `rows * formulas` (80k+ edges)."""
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "New_Debt (Original Currency)"
    for r in range(1, rows + 1):
        ws.cell(row=r, column=1, value=r)
    for f in range(1, formulas + 1):
        ws.cell(row=f, column=2, value=f"=SUM($A$1:$A${rows}) + {f}")
    wb.save(path)
    return path


class TestEdgeLessBuildMode:
    def test_build_without_targets_loads_all_populated_nodes_with_zero_edges(
        self, tmp_path: Path
    ) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        graph = create_dependency_graph(wb_path, materialize_edges=False)

        assert graph.edges_materialized is False
        assert graph.edge_count() == 0
        assert isinstance(graph, GraphReadView)
        assert graph.sheet_order == ["Data Sheet (1)", "Mid", "Calc"]
        assert graph.sheet_bounds is not None
        assert graph.sheet_bounds["Data Sheet (1)"] == (5, 4)
        assert graph.target_keys() == []

        # Populated value and formula cells are present; styled-only empty cell A4 is skipped.
        assert "'Data Sheet (1)'!A1" in graph
        assert "'Data Sheet (1)'!A2" not in graph
        assert "'Data Sheet (1)'!A4" not in graph
        assert "Calc!B1" in graph

        val_node = graph.get_node("'Data Sheet (1)'!A1")
        assert val_node is not None
        assert val_node.is_leaf is True
        assert val_node.value == 10

        formula_node = graph.get_node("Calc!B1")
        assert formula_node is not None
        assert formula_node.is_leaf is False
        assert formula_node.has_formula is True
        assert formula_node.formula_ast is not None
        assert formula_node.formula is None  # store_raw_formula defaults to False

        # Literal-only formulas (e.g. `=1 + 2`) have no cell dependencies -> is_leaf is True.
        literal_formula_node = graph.get_node("Calc!B14")
        assert literal_formula_node is not None
        assert literal_formula_node.has_formula is True
        assert literal_formula_node.is_leaf is True

        arr_node = graph.get_node("Calc!B15")
        assert arr_node is not None
        assert arr_node.is_array_formula is True
        assert arr_node.array_formula_ref == "B15:B15"

    def test_literal_and_ref_only_formulas_match_standard_is_leaf_contract(
        self, tmp_path: Path
    ) -> None:
        wb_path = tmp_path / "leaves.xlsx"
        wb = fastpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "S"
        ws["A1"] = 10
        ws["A2"] = 1
        ws["B1"] = "=1 + 2"
        ws["B2"] = "=PI()"
        ws["B3"] = "=ROW()"
        ws["B4"] = "=ROW(A1)"
        ws["B5"] = "=COLUMNS(A1:C1)"
        ws["B6"] = "=A1 + 1"
        ws["B7"] = '=INDIRECT("A1")'
        ws["B8"] = "=SUM(A1:A2)"
        ws["B9"] = "=SUM(A:A)"
        wb.save(wb_path)

        targets = [f"S!B{r}" for r in range(1, 10)]
        standard = create_dependency_graph(wb_path, targets, use_cached_dynamic_refs=True)
        edgeless = create_dependency_graph(wb_path, targets, materialize_edges=False)

        for key in targets:
            std_node = standard.get_node(key)
            edg_node = edgeless.get_node(key)
            assert std_node is not None and edg_node is not None
            assert edg_node.is_leaf is std_node.is_leaf, f"is_leaf mismatch at {key}"

        assert set(edgeless.leaf_keys()) >= {"S!A1", "S!A2", "S!B1", "S!B2", "S!B3", "S!B4", "S!B5"}
        for dep_key in ("S!B6", "S!B7", "S!B8", "S!B9"):
            assert dep_key not in edgeless.leaf_keys()

    def test_build_with_targets_marks_targets_including_blank_target_cells(
        self, tmp_path: Path
    ) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        graph = create_dependency_graph(
            wb_path,
            ["Calc!B1:B2", "'Data Sheet (1)'!A2", "MyVal"],
            materialize_edges=False,
        )

        assert graph.edges_materialized is False
        assert graph.edge_count() == 0
        assert set(graph.target_keys()) == {
            "'Data Sheet (1)'!A1",
            "'Data Sheet (1)'!A2",
            "Calc!B1",
            "Calc!B2",
        }
        blank_target = graph.get_node("'Data Sheet (1)'!A2")
        assert blank_target is not None
        assert blank_target.is_target is True
        assert blank_target.is_leaf is True
        assert blank_target.value is None

    def test_build_options_raw_formula_hooks_overrides_blank_ranges_shapes(
        self, tmp_path: Path
    ) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        seen_hooks: list[str] = []

        graph = create_dependency_graph(
            wb_path,
            ["Calc!B1"],
            materialize_edges=False,
            store_raw_formula=True,
            load_values=False,
            blank_ranges=["'Data Sheet (1)'!A5:A5"],
            formula_overrides={
                "Calc!B1": "=SUM('Data Sheet (1)'!A1:A5) + 1",
                "Calc!Z10": "='Data Sheet (1)'!A1 * 3",
            },
            warm_ast_cache=True,
            warm_formula_shapes=True,
            hooks=[lambda k, _n: seen_hooks.append(k)],
        )

        assert graph.edges_materialized is False
        assert graph.edge_count() == 0
        assert "'Data Sheet (1)'!A5" not in graph
        assert "Calc!Z10" in graph
        assert len(seen_hooks) == len(graph)
        assert graph.preparsed_formulas is not None
        assert graph.formula_shapes is not None

        b1 = graph.get_node("Calc!B1")
        assert b1 is not None
        assert b1.formula == "=SUM('Data Sheet (1)'!A1:A5) + 1"
        assert b1.value is None

        ev = FormulaEvaluator(graph, blank_ranges=("'Data Sheet (1)'!A5:A5",))
        # A1=10, A3=20, A5 is blank_range -> 30 + 1 = 31
        assert ev.evaluate("Calc!B1") == 31
        assert ev.evaluate("Calc!Z10") == 30
        with pytest.raises(ValueError, match="blank_ranges"):
            ev.evaluate("Calc!B1", overrides={"'Data Sheet (1)'!A5": 99})

    def test_large_range_workbook_skips_range_expansion(self, tmp_path: Path) -> None:
        from excel_grapher.grapher import EdgeBudgetExceededError

        wb_path = _make_large_range_workbook(tmp_path / "large.xlsx", rows=400, formulas=200)
        with pytest.raises(EdgeBudgetExceededError):
            create_dependency_graph(
                wb_path,
                ["'New_Debt (Original Currency)'!B1:B200"],
                max_edges=1,
            )

        # Even with max_range_cells=5 and max_edges=1, edge-less mode never expands ranges.
        graph = create_dependency_graph(
            wb_path,
            ["'New_Debt (Original Currency)'!B200"],
            materialize_edges=False,
            max_range_cells=5,
            max_edges=1,
        )

        assert graph.edges_materialized is False
        assert graph.edge_count() == 0
        assert len(graph) == 600

        ev = FormulaEvaluator(graph)
        expected_sum = sum(range(1, 401))
        assert ev.evaluate("'New_Debt (Original Currency)'!B1") == expected_sum + 1
        assert ev.evaluate("'New_Debt (Original Currency)'!B200") == expected_sum + 200

    def test_invalid_argument_combinations_raise(self, tmp_path: Path) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")

        with pytest.raises(ValueError, match="targets"):
            create_dependency_graph(wb_path)

        with pytest.raises(ValueError, match="capture_dependency_provenance"):
            create_dependency_graph(
                wb_path,
                ["Calc!B1"],
                materialize_edges=False,
                capture_dependency_provenance=True,
            )

        with pytest.raises(ValueError, match="expand_ranges"):
            create_dependency_graph(
                wb_path,
                ["Calc!B1"],
                materialize_edges=False,
                expand_ranges=False,
            )

        with pytest.raises(ValueError, match="use_cached_dynamic_refs"):
            create_dependency_graph(
                wb_path,
                ["Calc!B1"],
                materialize_edges=False,
                use_cached_dynamic_refs=True,
            )

        with pytest.raises(ValueError, match="max_depth"):
            create_dependency_graph(
                wb_path,
                ["Calc!B1"],
                materialize_edges=False,
                max_depth=0,
            )

        with pytest.raises(ValueError, match="type_analysis_cache"):
            create_dependency_graph(
                wb_path,
                ["Calc!B1"],
                materialize_edges=False,
                type_analysis_cache=TypeAnalysisCache(tmp_path / "tac"),
            )

        with pytest.raises(ValueError, match="Sheet not found in formula_overrides"):
            create_dependency_graph(
                wb_path,
                materialize_edges=False,
                formula_overrides={"NoSuchSheet!A1": "=1+1"},
            )


class TestFormulaEvaluatorParity:
    def test_rich_workbook_exact_parity_with_expanded_graph(self, tmp_path: Path) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        targets = [f"Calc!B{row}" for row in range(1, 16)]

        standard = create_dependency_graph(
            wb_path,
            [*targets, "Mid!A1"],
            load_values=True,
            dynamic_refs=DynamicRefConfig.from_constraints(
                {
                    "'Data Sheet (1)'!C1": Literal[100],
                    "'Data Sheet (1)'!D1": Literal[1, 2, 3],
                }
            ),
        )
        edgeless = create_dependency_graph(
            wb_path,
            targets,
            load_values=True,
            materialize_edges=False,
        )
        edgeless_shapes = create_dependency_graph(
            wb_path,
            targets,
            load_values=True,
            materialize_edges=False,
            warm_formula_shapes=True,
        )

        ev_std = FormulaEvaluator(standard)
        ev_edgeless = FormulaEvaluator(edgeless)
        ev_shapes = FormulaEvaluator(edgeless_shapes)

        for target in targets:
            v_std = ev_std.evaluate(target)
            v_edgeless = ev_edgeless.evaluate(target)
            v_shapes = ev_shapes.evaluate(target)
            assert _values_equal(v_edgeless, v_std), (
                f"Parity mismatch at {target}: edgeless={v_edgeless!r}, std={v_std!r}"
            )
            assert _values_equal(v_shapes, v_std), (
                f"Shapes parity mismatch at {target}: shapes={v_shapes!r}, std={v_std!r}"
            )
            std_node = standard.get_node(target)
            edg_node = edgeless.get_node(target)
            assert std_node is not None and edg_node is not None
            assert edg_node.is_leaf is std_node.is_leaf, f"is_leaf mismatch at {target}"
        assert ev_edgeless.evaluate("Calc!B13") == 22

    def test_sparse_blanks_reject_invalid_coordinates_and_deleted_nodes(
        self, tmp_path: Path
    ) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        graph = create_dependency_graph(wb_path, materialize_edges=False)
        ev = FormulaEvaluator(graph)

        # Valid empty cell at the very end of Excel's grid evaluates as None
        assert ev.evaluate("Calc!XFD1048576") is None

        # Malformed and out-of-bounds A1 coordinates fail closed with KeyError
        for bad_addr in (
            "Calc!NOTACELL",
            "Calc!A0",
            "Calc!XFE1",
            "Calc!A1048577",
            "Calc!A1:A5",
            "NoSuchSheet!A1",
        ):
            with pytest.raises(KeyError, match="not found in graph"):
                ev.evaluate(bad_addr)
            with pytest.raises(KeyError, match="not found in graph"):
                ev.evaluate("Calc!B1", overrides={bad_addr: 1})

        # Deleting an originally extracted node via remove_node fails closed (matches standard graph)
        graph.remove_node("'Data Sheet (1)'!A1")
        ev_after_remove = FormulaEvaluator(graph)
        with pytest.raises(KeyError, match="not found in graph"):
            ev_after_remove.evaluate("'Data Sheet (1)'!A1")
        with pytest.raises(KeyError, match="not found in graph"):
            ev_after_remove.evaluate("Calc!B1")
        with pytest.raises(KeyError, match="not found in graph"):
            ev_after_remove.evaluate("Calc!B1", overrides={"'Data Sheet (1)'!A1": 10})

    def test_overrides_and_mutation_invalidation_on_edgeless_graph(self, tmp_path: Path) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        graph = create_dependency_graph(wb_path, materialize_edges=False)

        # Overrides on populated leaf, sparse blank cell, and dynamic-ref selector
        ev = FormulaEvaluator(graph)
        assert ev.evaluate("Calc!B1") == 60
        assert ev.evaluate("Calc!B1", overrides={"'Data Sheet (1)'!A1": 100}) == 150
        # Override a blank cell that was never materialized as a node
        assert ev.evaluate("Calc!B1", overrides={"'Data Sheet (1)'!A2": 7}) == 67
        assert ev.evaluate("Calc!B2", overrides={"'Data Sheet (1)'!A2": 7}) is False
        # Dynamic ref shifts cleanly under override without precomputed dynamic edges
        assert ev.evaluate("Calc!B9", overrides={"'Data Sheet (1)'!D1": 3}) == 300
        assert ev.evaluate("Calc!B10", overrides={"'Data Sheet (1)'!D1": 3}) == 300
        assert ev.evaluate("Calc!B11", overrides={"'Data Sheet (1)'!D1": 3}) == 300

        # Overriding a formula cell or missing sheet still fails closed
        with pytest.raises(ValueError, match="leaf cell"):
            ev.evaluate("Calc!B1", overrides={"Calc!B14": 99})
        with pytest.raises(KeyError, match="not found in graph"):
            ev.evaluate("Calc!B1", overrides={"NoSuchSheet!A1": 1})
        with pytest.raises(KeyError, match="not found in graph"):
            ev.evaluate("NoSuchSheet!A1")

        # Eager invalidation via set_node_value
        graph.set_node_value("'Data Sheet (1)'!A1", 25)
        assert ev.evaluate("Calc!B1") == 75

        # Lazy invalidation via set_node_value
        ev_lazy = FormulaEvaluator(graph, eager_invalidation=False)
        assert ev_lazy.evaluate("Calc!B1") == 75
        graph.set_node_value("'Data Sheet (1)'!A3", 50)
        assert ev_lazy.evaluate("Calc!B1") == 105

    @pytest.mark.parametrize(
        ("fixture_path", "bindings_dir"),
        [
            (TINY_DSA_XLSX, TINY_DSA_BINDINGS),
            (TINY_DSA_LABELLED_XLSX, TINY_DSA_LABELLED_BINDINGS),
            (EXTRACTION_BASICS_XLSX, None),
            (IF_GUARDS_XLSX, None),
        ],
    )
    def test_fixture_workbooks_exact_evaluator_parity(
        self, fixture_path: Path, bindings_dir: Path | None
    ) -> None:
        edgeless = create_dependency_graph(fixture_path, materialize_edges=False)
        formula_targets = edgeless.formula_keys()
        assert formula_targets, f"Expected formulas in {fixture_path}"

        if bindings_dir is not None:
            bindings = load_series_bindings(bindings_dir)
            standard = create_dependency_graph(
                fixture_path,
                formula_targets,
                dynamic_refs=DynamicRefConfig.from_bindings(bindings, workbook=fixture_path),
            )
        else:
            standard = create_dependency_graph(
                fixture_path,
                formula_targets,
                use_cached_dynamic_refs=True,
            )

        ev_std = FormulaEvaluator(standard)
        ev_edgeless = FormulaEvaluator(edgeless)

        for cell in formula_targets:
            assert _values_equal(ev_edgeless.evaluate(cell), ev_std.evaluate(cell)), (
                f"Parity mismatch in {fixture_path.name} at {cell}"
            )


class TestTopologyGuards:
    def test_graph_topology_methods_raise_materialized_edges_required(self, tmp_path: Path) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        graph = create_dependency_graph(wb_path, ["Calc!B1"], materialize_edges=False)

        assert issubclass(MaterializedEdgesRequiredError, RuntimeError)
        assert hasattr(excel_grapher, "MaterializedEdgesRequiredError")

        with pytest.raises(MaterializedEdgesRequiredError):
            graph.get_dependencies("Calc!B1")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.get_dependents("'Data Sheet (1)'!A1")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.get_dependency_nodes("Calc!B1")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.get_edge_attrs("Calc!B1", "'Data Sheet (1)'!A1")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.get_edge_guard("Calc!B1", "'Data Sheet (1)'!A1")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.is_guarded("Calc!B1", "'Data Sheet (1)'!A1")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.add_edge("Calc!B1", "'Data Sheet (1)'!A1")
        with pytest.raises(MaterializedEdgesRequiredError):
            list(graph.roots())
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.cycle_report()
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.evaluation_order()
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.compress_identity_transits()
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.compress_optimal()
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.move_node("Calc!B14", "Calc!Z99")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.replace_node_formula("Calc!B14", "=2+3", "=2+3")
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.consistency_issues()
        with pytest.raises(MaterializedEdgesRequiredError):
            graph.validate_consistency()

    def test_downstream_exporters_and_viz_raise_materialized_edges_required(
        self, tmp_path: Path
    ) -> None:
        # Test on both populated and empty edge-less graphs to guarantee fail-fast checks.
        populated = create_dependency_graph(
            TINY_DSA_XLSX,
            materialize_edges=False,
            store_raw_formula=True,
        )
        empty = DependencyGraph(edges_materialized=False)
        bindings = load_series_bindings(TINY_DSA_BINDINGS)

        for g in (populated, empty):
            with pytest.raises(MaterializedEdgesRequiredError):
                to_networkx(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                to_graphviz(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                to_mermaid(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                to_sheet_graph(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                to_series_graph(g, bindings, workbook=TINY_DSA_XLSX)
            with pytest.raises(MaterializedEdgesRequiredError):
                select_path_induced_subgraph(
                    g, source_keys=["Outputs!B2"], target_keys=["Inputs!B2"]
                )
            with pytest.raises(MaterializedEdgesRequiredError):
                select_shortest_path_subgraph(g, source_key="Outputs!B2", target_key="Inputs!B2")
            with pytest.raises(MaterializedEdgesRequiredError):
                build_taco_index(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                to_web_viz_payload(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                build_lightweight_viz_core(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                project_identity_transits(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                project_optimal(g)
            with pytest.raises(MaterializedEdgesRequiredError):
                derive_input_series(g, bindings, workbook=TINY_DSA_XLSX)
            with pytest.raises(MaterializedEdgesRequiredError):
                CodeGenerator(g).derive_input_series(bindings, workbook=TINY_DSA_XLSX)
            with pytest.raises(MaterializedEdgesRequiredError):
                CodeGenerator(g).generate_modules(
                    series_bindings=bindings,
                    bindings_workbook=TINY_DSA_XLSX,
                )

    def test_non_topology_apis_work_on_edgeless_graph(self, tmp_path: Path) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        graph = create_dependency_graph(wb_path, ["Calc!B1"], materialize_edges=False)

        graph.rebuild_adjacency()  # safe no-op
        assert graph.edge_count() == 0
        assert graph.edges_materialized is False

        graph.set_node_metadata("Calc!B1", {"note": "ok"})
        b1_node = graph.get_node("Calc!B1")
        assert b1_node is not None
        assert b1_node.metadata["note"] == "ok"

        graph.set_node_formula("Calc!B14", "=10+20", "=10+20")
        assert FormulaEvaluator(graph).evaluate("Calc!B14") == 30

        graph.add_node(make_cell_node("Calc", "Z", 1, value=42))
        assert "Calc!Z1" in graph
        graph.remove_node("Calc!Z1")
        assert "Calc!Z1" not in graph

        val_res = validate_graph(graph, wb_path)
        assert val_res.is_valid is True

        out_xlsx = tmp_path / "written.xlsx"
        write_workbook(graph, out_xlsx)
        assert out_xlsx.is_file()


class TestEdgeLessSerializationAndCopy:
    def test_cache_and_pickle_versions_bumped_and_reject_future_blobs(self, tmp_path: Path) -> None:
        assert GRAPH_CACHE_SCHEMA_VERSION >= 14
        assert _GRAPH_BLOB_VERSION >= 9

        future_path = tmp_path / "future.pkl"
        future_path.write_bytes(_GRAPH_BLOB_MAGIC + (_GRAPH_BLOB_VERSION + 1).to_bytes(4, "little"))
        with pytest.raises(TypeError, match="Unsupported or corrupted"):
            load_graph(future_path)

    def test_copy_pickle_dump_and_json_preserve_edgeless_contract(self, tmp_path: Path) -> None:
        wb_path = _make_rich_workbook(tmp_path / "rich.xlsx")
        original = create_dependency_graph(wb_path, ["Calc!B1", "Calc!B5"], materialize_edges=False)
        baseline_b1 = FormulaEvaluator(original).evaluate("Calc!B1")
        baseline_b5 = FormulaEvaluator(original).evaluate("Calc!B5")

        # copy / deepcopy
        copied = original.copy()
        deepcopied = copy.deepcopy(original)

        # pickle.dumps / loads
        unpickled: DependencyGraph = pickle.loads(pickle.dumps(original))

        # dump_graph / load_graph
        pkl_path = tmp_path / "edgeless.pkl.gz"
        dump_graph(original, pkl_path)
        loaded_file: DependencyGraph = load_graph(pkl_path)

        # JSON cache round-trip
        json_restored = dependency_graph_from_json(dependency_graph_to_json(original))

        for variant_name, g in [
            ("copy", copied),
            ("deepcopy", deepcopied),
            ("pickle", unpickled),
            ("dump_graph", loaded_file),
            ("json", json_restored),
        ]:
            assert g.edges_materialized is False, variant_name
            assert g.edge_count() == 0, variant_name
            assert g.sheet_bounds == original.sheet_bounds, variant_name
            assert g.sheet_order == original.sheet_order, variant_name
            assert len(g) == len(original), variant_name
            ev = FormulaEvaluator(g)
            assert _values_equal(ev.evaluate("Calc!B1"), baseline_b1), variant_name
            assert _values_equal(ev.evaluate("Calc!B5"), baseline_b5), variant_name
            with pytest.raises(MaterializedEdgesRequiredError):
                g.get_dependencies("Calc!B1")
