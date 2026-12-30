"""Graph-owned worksheet data validations (#1090) and unified write-back workflow."""

from __future__ import annotations

import pickle
from dataclasses import replace
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

import fastpyxl
import pytest
from fastpyxl.worksheet.datavalidation import DataValidation, expand_cell_ranges

from excel_grapher.core.cell_types import (
    CellKind,
    CellType,
    EnumDomain,
    RealIntervalDomain,
)
from excel_grapher.exporter.projection import IdentityTransitCompression, OptimalCompression
from excel_grapher.grapher import (
    DependencyGraph,
    create_dependency_graph,
    make_cell_node,
    select_path_induced_subgraph,
    select_shortest_path_subgraph,
    write_workbook,
)
from excel_grapher.grapher.cache import (
    build_graph_cache_meta,
    dependency_graph_from_json,
    dependency_graph_to_json,
    save_graph_cache,
    try_load_graph_cache,
)
from excel_grapher.grapher.graph_pickle import dump_graph, load_graph
from excel_grapher.series_bindings import validate_bindings_document
from excel_grapher.series_bindings.types import WorkbookSeriesBindings
from excel_grapher.series_bindings.validation_domains import (
    DataValidationRule,
    ValidationDomainSuggestion,
)


def _dv(sqref: str, **kwargs: Any) -> DataValidation:
    rule = DataValidation(**kwargs)
    for part in sqref.split():
        rule.add(part)
    return rule


def _book(path: Path) -> Path:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = "x"
    ws["B1"] = "=A1"
    ws["C1"] = 3
    ws["D1"] = "outside"
    ws.add_data_validation(_dv("A1", type="list", formula1='"x,y"', allow_blank=True))
    ws.add_data_validation(
        _dv("B1", type="custom", formula1="B1<>0", errorStyle="stop", error="no")
    )
    ws.add_data_validation(_dv("C1", type="whole", operator="between", formula1="1", formula2="9"))
    ws.add_data_validation(
        _dv(
            "A1:C1",
            type="decimal",
            operator="greaterThan",
            formula1="0",
            showErrorMessage=True,
            error="positive",
        )
    )
    ws.add_data_validation(_dv("D1", type="list", formula1='"keep"'))
    other = wb.create_sheet("Notes")
    other["A1"] = "note"
    wb.save(path)
    wb.close()
    return path


def _rows(path: Path, sheet: str = "Sheet1") -> list[dict[str, Any]]:
    wb = fastpyxl.load_workbook(path)
    try:
        found: list[dict[str, Any]] = []
        for rule in wb[sheet].data_validations.dataValidation:
            sqref = str(rule.sqref)
            found.append(
                {
                    "type": rule.type,
                    "operator": rule.operator,
                    "formula1": rule.formula1,
                    "formula2": rule.formula2,
                    "allow_blank": bool(rule.allowBlank),
                    "error_style": rule.errorStyle,
                    "error": rule.error,
                    "cells": expand_cell_ranges(sqref) if sqref else set(),
                }
            )
        return found
    finally:
        wb.close()


def _covers(rows: list[dict[str, Any]], coord: str) -> list[dict[str, Any]]:
    return [row for row in rows if coord in row["cells"]]


def _choice_bindings(*, with_domain: bool, include_output: bool = False) -> WorkbookSeriesBindings:
    choice: dict[str, Any] = {
        "id": "choice",
        "sheet": "Sheet1",
        "data_range": "Sheet1!A1",
        "layout": "scalar",
        "input": {},
        "structure": {
            "measure": {
                "concept": "OBS_VALUE",
                "dtype": "string",
                "bind": {"kind": "data_cell", "read": "string"},
            },
            "dimensions": [],
        },
        "key": [],
    }
    if with_domain:
        choice["domain"] = {"enum": ["c", "d"]}
    series: list[dict[str, Any]] = [choice]
    if include_output:
        series.append(
            {
                "id": "echo",
                "sheet": "Sheet1",
                "data_range": "Sheet1!B1",
                "layout": "scalar",
                "output": {"compute": {"name": "compute_echo"}},
                "structure": {
                    "measure": {
                        "concept": "OBS_VALUE",
                        "dtype": "string",
                        "bind": {"kind": "data_cell", "read": "string"},
                    },
                    "dimensions": [],
                },
                "key": [],
            }
        )
    return validate_bindings_document({"schema_version": "1.21.0", "series": series})


def test_extract_stores_compiled_and_original_rules_for_materialized_cells(
    tmp_path: Path,
) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    assert graph.data_validations is not None
    by_address: dict[str, list[Any]] = {}
    for suggestion in graph.data_validations:
        by_address.setdefault(suggestion.address, []).append(suggestion)

    assert set(by_address) == {"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"}
    listed = next(item for item in by_address["Sheet1!A1"] if item.validation.type == "list")
    assert listed.status == "domain"
    assert listed.domain == {"enum": ["x", "y"]}
    assert listed.allow_blank is True
    assert listed.validation.formula1 == '"x,y"'

    custom = next(item for item in by_address["Sheet1!B1"] if item.validation.type == "custom")
    assert custom.status == "unsupported"
    assert custom.reason == "unsupported_type"
    assert custom.domain is None
    assert custom.validation.formula1 == "B1<>0"
    assert custom.validation.error == "no"

    bounded = next(item for item in by_address["Sheet1!C1"] if item.validation.type == "whole")
    assert bounded.status == "domain"
    assert bounded.domain == {"between": {"min": 1, "max": 9}}

    one_sided = next(item for item in by_address["Sheet1!C1"] if item.validation.type == "decimal")
    assert one_sided.status == "unsupported"
    assert one_sided.reason == "unsupported_operator"
    assert one_sided.validation.operator == "greaterThan"
    assert one_sided.validation.formula1 == "0"


def test_data_validations_tristate_none_vs_empty_persists_across_copy_projection_and_caches(
    tmp_path: Path,
) -> None:
    # A manually constructed graph does not claim ownership of worksheet validations.
    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "A", 1, value=1))
    assert manual.data_validations is None
    assert manual.copy().data_validations is None
    assert dependency_graph_from_json(dependency_graph_to_json(manual)).data_validations is None
    manual_pkl = tmp_path / "manual.egdg"
    dump_graph(manual, manual_pkl)
    assert load_graph(manual_pkl).data_validations is None

    # Extracting a workbook with zero validations sets an authoritative empty tuple ().
    empty_wb_path = tmp_path / "no_dv.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 1
    ws["B1"] = "=A1"
    ws["C1"] = "=B1"
    wb.save(empty_wb_path)
    wb.close()

    extracted = create_dependency_graph(
        empty_wb_path, ["Sheet1!C1"], capture_dependency_provenance=True
    )
    assert extracted.data_validations == ()
    assert extracted.copy().data_validations == ()

    projection = IdentityTransitCompression().project(extracted)
    assert projection.data_validations == ()

    cache_path = tmp_path / "empty_dv.json"
    meta = build_graph_cache_meta(empty_wb_path, ["Sheet1!C1"], extraction_params={})
    save_graph_cache(cache_path, extracted, meta)
    from_cache = try_load_graph_cache(cache_path, expected_meta=meta)
    assert from_cache is not None
    assert from_cache.data_validations == ()

    pkl_path = tmp_path / "empty_dv.egdg"
    dump_graph(extracted, pkl_path)
    assert load_graph(pkl_path).data_validations == ()


def test_remove_node_drops_validation_and_clears_vacated_cell_after_cache_roundtrip(
    tmp_path: Path,
) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    graph.remove_node("Sheet1!C1")
    assert "Sheet1!C1" not in graph
    assert graph.data_validations is not None
    assert not any(item.address == "Sheet1!C1" for item in graph.data_validations)
    assert graph.extracted_keys is not None
    assert "Sheet1!C1" in graph.extracted_keys

    restored = dependency_graph_from_json(dependency_graph_to_json(graph))
    assert restored.data_validations == graph.data_validations
    assert restored.extracted_keys == graph.extracted_keys
    assert "Sheet1!C1" not in restored

    blob = tmp_path / "graph.egdg"
    dump_graph(graph, blob)
    pickled = load_graph(blob)
    assert pickled.data_validations == graph.data_validations
    assert pickled.extracted_keys == graph.extracted_keys

    cache = tmp_path / "graph.json"
    meta = build_graph_cache_meta(source, ["Sheet1!B1", "Sheet1!C1"], extraction_params={})
    save_graph_cache(cache, graph, meta)
    loaded = try_load_graph_cache(cache, expected_meta=meta)
    assert loaded is not None
    assert loaded.data_validations == graph.data_validations

    # Template write-back from the cached graph clears vacated C1 (both value and validations)
    # while preserving retained A1/B1 and off-closure D1.
    patched = tmp_path / "patched.xlsx"
    write_workbook(loaded, patched, template=source)
    rows = _rows(patched)
    assert _covers(rows, "C1") == []
    assert any(row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(rows, "A1"))
    assert any(
        row["type"] == "custom" and row["formula1"] == "B1<>0" for row in _covers(rows, "B1")
    )
    assert any(row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(rows, "D1"))


def test_move_node_relocates_stored_validations_in_clean_room_and_in_place(tmp_path: Path) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    graph.move_node("Sheet1!C1", "Sheet1!C3")
    assert graph.data_validations is not None
    assert not any(item.address == "Sheet1!C1" for item in graph.data_validations)
    assert any(
        item.address == "Sheet1!C3" and item.validation.type == "whole"
        for item in graph.data_validations
    )

    clean = tmp_path / "clean.xlsx"
    write_workbook(graph, clean)
    clean_rows = _rows(clean)
    assert _covers(clean_rows, "C1") == []
    assert any(
        row["type"] == "whole" and row["formula1"] == "1" and row["formula2"] == "9"
        for row in _covers(clean_rows, "C3")
    )

    write_workbook(graph, source, in_place=True)
    in_place_rows = _rows(source)
    assert _covers(in_place_rows, "C1") == []
    assert any(
        row["type"] == "whole" and row["formula1"] == "1" and row["formula2"] == "9"
        for row in _covers(in_place_rows, "C3")
    )
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"'
        for row in _covers(in_place_rows, "D1")
    )


def test_clean_room_write_emits_stored_rules_and_honors_removal(tmp_path: Path) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    dest = tmp_path / "out.xlsx"
    write_workbook(graph, dest)

    rows = _rows(dest)
    listed = _covers(rows, "A1")
    assert any(row["type"] == "list" and row["formula1"] == '"x,y"' for row in listed)
    assert any(
        row["type"] == "custom" and row["formula1"] == "B1<>0" and row["error"] == "no"
        for row in _covers(rows, "B1")
    )
    assert any(
        row["type"] == "whole" and row["formula1"] == "1" and row["formula2"] == "9"
        for row in _covers(rows, "C1")
    )
    assert any(row["type"] == "decimal" and row["operator"] == "greaterThan" for row in rows)
    assert _covers(rows, "D1") == []

    assert graph.data_validations is not None
    graph.data_validations = tuple(
        item
        for item in graph.data_validations
        if not (item.address == "Sheet1!C1" and item.validation.type == "whole")
    )
    dropped = tmp_path / "dropped.xlsx"
    write_workbook(graph, dropped)
    dropped_rows = _rows(dropped)
    assert not any(row["type"] == "whole" for row in _covers(dropped_rows, "C1"))
    assert any(row["type"] == "decimal" for row in _covers(dropped_rows, "C1"))

    edited_source = next(
        item for item in graph.data_validations if item.validation.type == "custom"
    )
    edited = replace(
        edited_source,
        validation=replace(edited_source.validation, formula1="B1>1", error="edited"),
    )
    graph.data_validations = tuple(
        edited if item.validation.type == "custom" else item for item in graph.data_validations
    )
    edited_path = tmp_path / "edited.xlsx"
    write_workbook(graph, edited_path)
    custom = next(row for row in _covers(_rows(edited_path), "B1") if row["type"] == "custom")
    assert custom["formula1"] == "B1>1"
    assert custom["error"] == "edited"


def test_in_place_roundtrip_edit_drop_and_clear_all(tmp_path: Path) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    assert graph.data_validations is not None

    # Round-trip in-place reproduces extracted rules (including unsupported) and keeps D1.
    write_workbook(graph, source, in_place=True)
    rt_rows = _rows(source)
    assert any(
        row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(rt_rows, "A1")
    )
    assert any(
        row["type"] == "custom" and row["formula1"] == "B1<>0" for row in _covers(rt_rows, "B1")
    )
    assert any(row["type"] == "whole" and row["formula1"] == "1" for row in _covers(rt_rows, "C1"))
    assert any(
        row["type"] == "decimal" and row["operator"] == "greaterThan"
        for row in _covers(rt_rows, "C1")
    )
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(rt_rows, "D1")
    )

    # Drop one rule and edit another, then save in place.
    edited_custom = next(
        item for item in graph.data_validations if item.validation.type == "custom"
    )
    updated_custom = replace(
        edited_custom,
        validation=replace(edited_custom.validation, formula1="B1>2", error="updated"),
    )
    graph.data_validations = tuple(
        updated_custom if item.validation.type == "custom" else item
        for item in graph.data_validations
        if not (item.address == "Sheet1!C1" and item.validation.type == "whole")
    )
    write_workbook(graph, source, in_place=True)
    after_edit = _rows(source)
    assert not any(row["type"] == "whole" for row in _covers(after_edit, "C1"))
    assert any(row["type"] == "decimal" for row in _covers(after_edit, "C1"))
    custom = next(row for row in _covers(after_edit, "B1") if row["type"] == "custom")
    assert custom["formula1"] == "B1>2"
    assert custom["error"] == "updated"
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(after_edit, "D1")
    )

    # Setting data_validations = () clears all on-graph validations while keeping off-closure D1.
    graph.data_validations = ()
    write_workbook(graph, source, in_place=True)
    cleared = _rows(source)
    assert _covers(cleared, "A1") == []
    assert _covers(cleared, "B1") == []
    assert _covers(cleared, "C1") == []
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(cleared, "D1")
    )


def test_manual_patch_graph_with_none_data_validations_preserves_template_rules(
    tmp_path: Path,
) -> None:
    source = _book(tmp_path / "source.xlsx")
    patch = DependencyGraph()
    patch.add_node(make_cell_node("Sheet1", "A", 1, value="y"))
    patch.add_node(make_cell_node("Sheet1", "C", 1, value=5))
    assert patch.data_validations is None

    # Poking values without extracting validations keeps template validations intact.
    patched = tmp_path / "patched.xlsx"
    write_workbook(patch, patched, template=source)
    rows = _rows(patched)
    assert any(row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(rows, "A1"))
    assert any(row["type"] == "whole" and row["formula1"] == "1" for row in _covers(rows, "C1"))
    assert any(row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(rows, "D1"))

    # Adding a constrained cell_type_env on C1 replaces only C1; A1 keeps its template list.
    patch.cell_type_env = {
        "Sheet1!C1": CellType(
            kind=CellKind.NUMBER,
            real_interval=RealIntervalDomain(min=10.0, max=20.0),
        ),
    }
    patched2 = tmp_path / "patched2.xlsx"
    write_workbook(patch, patched2, template=source)
    rows2 = _rows(patched2)
    assert any(row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(rows2, "A1"))
    c1_rules = _covers(rows2, "C1")
    assert len(c1_rules) == 1
    assert c1_rules[0]["type"] == "decimal"
    assert c1_rules[0]["formula1"] == "10"
    assert c1_rules[0]["formula2"] == "20"


def test_unconstrained_cell_type_env_does_not_delete_worksheet_validations(
    tmp_path: Path,
) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    # Normal type-analysis env: A1 constrained, C1 unconstrained NUMBER.
    graph.cell_type_env = {
        "Sheet1!A1": CellType(kind=CellKind.STRING),
        "Sheet1!C1": CellType(kind=CellKind.NUMBER),
    }

    clean = tmp_path / "clean.xlsx"
    write_workbook(graph, clean)
    assert any(
        row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(_rows(clean), "A1")
    )
    assert any(
        row["type"] == "whole" and row["formula1"] == "1" for row in _covers(_rows(clean), "C1")
    )

    patched = tmp_path / "patched.xlsx"
    write_workbook(graph, patched, template=source)
    assert any(
        row["type"] == "list" and row["formula1"] == '"x,y"'
        for row in _covers(_rows(patched), "A1")
    )
    assert any(
        row["type"] == "whole" and row["formula1"] == "1" for row in _covers(_rows(patched), "C1")
    )


def test_authored_domain_wins_over_stored_worksheet_rule(tmp_path: Path) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!A1"], load_values=True)
    bindings = _choice_bindings(with_domain=True)
    dest = tmp_path / "out.xlsx"
    write_workbook(graph, dest, series_bindings=bindings, bindings_workbook=source)
    listed = [row for row in _covers(_rows(dest), "A1") if row["type"] == "list"]
    assert len(listed) == 1
    assert listed[0]["formula1"] == '"c,d"'


def test_bindings_validation_mode_overlay_vs_authoritative_clean_and_in_place(
    tmp_path: Path,
) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    # Bind A1 (input with NO domain) and B1 (output, which has a custom Excel validation).
    # C1 is unbound in-closure; D1 is off-closure.
    bindings_no_domain = _choice_bindings(with_domain=False, include_output=True)

    # Model A (default "overlay"): undomained bound series preserve worksheet validations
    # in both clean-room and template/in-place modes.
    clean_overlay = tmp_path / "clean_overlay.xlsx"
    write_workbook(
        graph,
        clean_overlay,
        series_bindings=bindings_no_domain,
        bindings_workbook=source,
    )
    co_rows = _rows(clean_overlay)
    assert any(
        row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(co_rows, "A1")
    )
    assert any(
        row["type"] == "custom" and row["formula1"] == "B1<>0" for row in _covers(co_rows, "B1")
    )
    assert any(row["type"] == "whole" for row in _covers(co_rows, "C1"))

    patched_overlay = tmp_path / "patched_overlay.xlsx"
    write_workbook(
        graph,
        patched_overlay,
        template=source,
        series_bindings=bindings_no_domain,
    )
    po_rows = _rows(patched_overlay)
    assert any(
        row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(po_rows, "A1")
    )
    assert any(
        row["type"] == "custom" and row["formula1"] == "B1<>0" for row in _covers(po_rows, "B1")
    )
    assert any(row["type"] == "whole" for row in _covers(po_rows, "C1"))
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(po_rows, "D1")
    )

    # Model B (opt-in "authoritative"): bound series without a domain clear A1 and B1,
    # while unbound C1 and off-closure D1 keep their worksheet validations.
    clean_auth = tmp_path / "clean_auth.xlsx"
    write_workbook(
        graph,
        clean_auth,
        series_bindings=bindings_no_domain,
        bindings_workbook=source,
        bindings_validation_mode="authoritative",
    )
    ca_rows = _rows(clean_auth)
    assert _covers(ca_rows, "A1") == []
    assert _covers(ca_rows, "B1") == []
    assert any(row["type"] == "whole" for row in _covers(ca_rows, "C1"))

    patched_auth = tmp_path / "patched_auth.xlsx"
    write_workbook(
        graph,
        patched_auth,
        template=source,
        series_bindings=bindings_no_domain,
        bindings_validation_mode="authoritative",
    )
    pa_rows = _rows(patched_auth)
    assert _covers(pa_rows, "A1") == []
    assert _covers(pa_rows, "B1") == []
    assert any(row["type"] == "whole" for row in _covers(pa_rows, "C1"))
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(pa_rows, "D1")
    )

    # Also works on a manual patch graph (data_validations=None): authoritative clears
    # bound A1 while keeping unbound C1 and off-closure D1 intact.
    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "A", 1, value="y"))
    manual.add_node(make_cell_node("Sheet1", "C", 1, value=4))
    assert manual.data_validations is None
    manual_auth = tmp_path / "manual_auth.xlsx"
    write_workbook(
        manual,
        manual_auth,
        template=source,
        series_bindings=bindings_no_domain,
        bindings_validation_mode="authoritative",
    )
    ma_rows = _rows(manual_auth)
    assert _covers(ma_rows, "A1") == []
    assert any(row["type"] == "whole" for row in _covers(ma_rows, "C1"))
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(ma_rows, "D1")
    )


def test_bindings_validation_mode_authoritative_overrides_cell_type_env_on_bound_inputs(
    tmp_path: Path,
) -> None:
    """In authoritative mode, series_bindings owns bound input cells even if cell_type_env is set."""
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1", "Sheet1!C1"], load_values=True)
    # Simulate extract-time cell_type_env (e.g. from DynamicRefConfig or validation_cell_type_env)
    # covering both bound input A1 and unbound input C1.
    graph.cell_type_env = {
        "Sheet1!A1": CellType(
            kind=CellKind.STRING,
            enum=EnumDomain(values=frozenset({"x", "y"})),
        ),
        "Sheet1!C1": CellType(
            kind=CellKind.NUMBER,
            real_interval=RealIntervalDomain(min=10.0, max=20.0),
        ),
    }

    # 1. Bound input A1 with NO domain in series_bindings: authoritative clears A1 (must not
    #    resurrect the stale cell_type_env domain), while unbound C1 keeps its cell_type_env rule.
    bindings_no_domain = _choice_bindings(with_domain=False)
    clean_cleared = tmp_path / "clean_cleared.xlsx"
    write_workbook(
        graph,
        clean_cleared,
        series_bindings=bindings_no_domain,
        bindings_workbook=source,
        bindings_validation_mode="authoritative",
    )
    cc_rows = _rows(clean_cleared)
    assert _covers(cc_rows, "A1") == []
    c1_clean = _covers(cc_rows, "C1")
    assert len(c1_clean) == 1
    assert c1_clean[0]["type"] == "decimal"
    assert c1_clean[0]["formula1"] == "10"
    assert c1_clean[0]["formula2"] == "20"

    patched_cleared = tmp_path / "patched_cleared.xlsx"
    write_workbook(
        graph,
        patched_cleared,
        template=source,
        series_bindings=bindings_no_domain,
        bindings_validation_mode="authoritative",
    )
    pc_rows = _rows(patched_cleared)
    assert _covers(pc_rows, "A1") == []
    c1_patched = _covers(pc_rows, "C1")
    assert len(c1_patched) == 1
    assert c1_patched[0]["type"] == "decimal"
    assert c1_patched[0]["formula1"] == "10"
    assert c1_patched[0]["formula2"] == "20"
    assert any(
        row["type"] == "list" and row["formula1"] == '"keep"' for row in _covers(pc_rows, "D1")
    )

    # 2. Bound input A1 with an UPDATED domain that differs from stale cell_type_env:
    #    authoritative writes the new series_bindings domain without raising a conflict
    #    (both on extracted graphs and on manual data_validations=None patch graphs).
    bindings_updated = _choice_bindings(with_domain=True)
    clean_updated = tmp_path / "clean_updated.xlsx"
    write_workbook(
        graph,
        clean_updated,
        series_bindings=bindings_updated,
        bindings_workbook=source,
        bindings_validation_mode="authoritative",
    )
    cu_a1 = _covers(_rows(clean_updated), "A1")
    assert len(cu_a1) == 1
    assert cu_a1[0]["type"] == "list"
    assert cu_a1[0]["formula1"] == '"c,d"'

    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "A", 1, value="c"))
    manual.add_node(make_cell_node("Sheet1", "C", 1, value=15))
    manual.cell_type_env = dict(graph.cell_type_env)
    assert manual.data_validations is None
    manual_updated = tmp_path / "manual_updated.xlsx"
    write_workbook(
        manual,
        manual_updated,
        template=source,
        series_bindings=bindings_updated,
        bindings_validation_mode="authoritative",
    )
    mu_rows = _rows(manual_updated)
    mu_a1 = _covers(mu_rows, "A1")
    assert len(mu_a1) == 1
    assert mu_a1[0]["type"] == "list"
    assert mu_a1[0]["formula1"] == '"c,d"'
    mu_c1 = _covers(mu_rows, "C1")
    assert len(mu_c1) == 1
    assert mu_c1[0]["formula1"] == "10"
    assert mu_c1[0]["formula2"] == "20"

    # 3. Overlay mode continues to fail closed when cell_type_env and series_bindings conflict.
    with pytest.raises(ValueError, match="conflicting input constraints"):
        write_workbook(
            graph,
            tmp_path / "overlay_conflict.xlsx",
            series_bindings=bindings_updated,
            bindings_workbook=source,
            bindings_validation_mode="overlay",
        )


def test_bindings_validation_mode_invalid_options_fail_closed(tmp_path: Path) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!A1"], load_values=True)
    with pytest.raises(ValueError, match="series_bindings"):
        write_workbook(
            graph,
            tmp_path / "out.xlsx",
            bindings_validation_mode="authoritative",
        )
    with pytest.raises(ValueError, match="bindings_validation_mode"):
        write_workbook(
            graph,
            tmp_path / "out2.xlsx",
            bindings_validation_mode="unknown",  # type: ignore[arg-type]
        )


def test_replace_node_formula_records_validations_for_new_cells(tmp_path: Path) -> None:
    source = _book(tmp_path / "source.xlsx")
    graph = create_dependency_graph(source, ["Sheet1!B1"], load_values=True)
    assert graph.data_validations is not None
    before = {item.address for item in graph.data_validations}
    assert "Sheet1!C1" not in before
    graph.replace_node_formula("Sheet1!B1", "=C1", "=Sheet1!C1", workbook=source)
    assert any(
        item.address == "Sheet1!C1" and item.domain == {"between": {"min": 1, "max": 9}}
        for item in graph.data_validations
    )
    # A validation the caller already dropped is not restored for an existing cell.
    graph.data_validations = tuple(
        item for item in graph.data_validations if item.address != "Sheet1!A1"
    )
    graph.replace_node_formula("Sheet1!B1", "=A1", "=Sheet1!A1", workbook=source)
    assert not any(item.address == "Sheet1!A1" for item in graph.data_validations)

    # A previously extracted cell whose node was removed is not resurrected with a dropped rule.
    graph.remove_node("Sheet1!C1")
    graph.replace_node_formula("Sheet1!B1", "=C1", "=Sheet1!C1", workbook=source)
    assert not any(item.address == "Sheet1!C1" for item in graph.data_validations)

    # A manual graph with data_validations=None stays None on replace_node_formula.
    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "B", 1, formula="=1"))
    assert manual.data_validations is None
    manual.replace_node_formula("Sheet1!B1", "=C1", "=Sheet1!C1", workbook=source)
    assert manual.data_validations is None


def test_json_cache_roundtrips_date_enum_validation_domain(tmp_path: Path) -> None:
    source = tmp_path / "dates.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = datetime(2025, 1, 1)
    ws["B1"] = datetime(2025, 1, 1)
    ws["B2"] = datetime(2026, 1, 1)
    ws.add_data_validation(_dv("A1", type="list", formula1="=$B$1:$B$2"))
    wb.save(source)
    wb.close()

    graph = create_dependency_graph(source, ["Sheet1!A1"], load_values=True)
    assert graph.data_validations is not None
    assert len(graph.data_validations) == 1
    assert graph.data_validations[0].domain == {
        "enum": [datetime(2025, 1, 1), datetime(2026, 1, 1)]
    }

    cache = tmp_path / "dates.json"
    meta = build_graph_cache_meta(source, ["Sheet1!A1"], extraction_params={})
    save_graph_cache(cache, graph, meta)
    loaded = try_load_graph_cache(cache, expected_meta=meta)
    assert loaded is not None
    assert loaded.data_validations == graph.data_validations


def test_stored_validation_with_unnormalized_address_is_emitted(tmp_path: Path) -> None:
    graph = DependencyGraph()
    graph.add_node(make_cell_node("My Sheet", "A", 1, value="x"))
    graph.data_validations = (
        ValidationDomainSuggestion(
            address="'My Sheet'!$A$1",
            rule_id="My Sheet#0",
            status="domain",
            domain={"enum": ["x", "y"]},
            allow_blank=True,
            validation=DataValidationRule(
                type="list",
                operator=None,
                formula1='"x,y"',
                formula2=None,
                error_style="stop",
            ),
        ),
    )
    dest = tmp_path / "norm.xlsx"
    write_workbook(graph, dest)
    rows = _rows(dest, sheet="My Sheet")
    assert any(row["type"] == "list" and row["formula1"] == '"x,y"' for row in _covers(rows, "A1"))


def test_compression_projection_and_subgraph_prune_data_validations(tmp_path: Path) -> None:
    """Compression, projections, and path subgraphs drop validations for excluded nodes."""
    path = tmp_path / "compress_dv.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5
    ws["B1"] = "=A1"
    ws["C1"] = "=B1+1"
    ws["D1"] = "=C1*2"
    ws.add_data_validation(_dv("A1", type="whole", operator="between", formula1="1", formula2="10"))
    ws.add_data_validation(_dv("B1", type="custom", formula1="B1<>0"))
    ws.add_data_validation(_dv("C1", type="custom", formula1="C1>0"))
    ws.add_data_validation(_dv("D1", type="custom", formula1="D1>0"))
    wb.save(path)
    wb.close()

    graph = create_dependency_graph(
        path,
        ["Sheet1!D1"],
        load_values=True,
        capture_dependency_provenance=True,
    )
    assert graph.data_validations is not None
    assert {item.address for item in graph.data_validations} == {
        "Sheet1!A1",
        "Sheet1!B1",
        "Sheet1!C1",
        "Sheet1!D1",
    }

    # IdentityTransitCompression drops transit B1 and prunes its validation on the clone only.
    id_proj = IdentityTransitCompression().project(graph)
    assert "Sheet1!B1" not in id_proj
    assert id_proj.data_validations is not None
    assert {item.address for item in id_proj.data_validations} == {
        "Sheet1!A1",
        "Sheet1!C1",
        "Sheet1!D1",
    }
    assert {item.address for item in graph.data_validations} == {
        "Sheet1!A1",
        "Sheet1!B1",
        "Sheet1!C1",
        "Sheet1!D1",
    }

    # OptimalCompression drops both transit B1 and single-call-site C1.
    opt_proj = OptimalCompression().project(graph)
    assert "Sheet1!B1" not in opt_proj
    assert "Sheet1!C1" not in opt_proj
    assert opt_proj.data_validations is not None
    assert {item.address for item in opt_proj.data_validations} == {"Sheet1!A1", "Sheet1!D1"}

    # In-place compression methods also prune data_validations.
    g_id = graph.copy()
    g_id.compress_identity_transits()
    assert g_id.data_validations is not None
    assert {item.address for item in g_id.data_validations} == {
        "Sheet1!A1",
        "Sheet1!C1",
        "Sheet1!D1",
    }

    g_opt = graph.copy()
    g_opt.compress_optimal()
    assert g_opt.data_validations is not None
    assert {item.address for item in g_opt.data_validations} == {"Sheet1!A1", "Sheet1!D1"}

    # Path subgraphs slice extracted validations to kept nodes and keep None for manual graphs.
    short_sub = select_shortest_path_subgraph(graph, source_key="Sheet1!C1", target_key="Sheet1!A1")
    assert short_sub.data_validations is not None
    assert {item.address for item in short_sub.data_validations} == {
        "Sheet1!A1",
        "Sheet1!B1",
        "Sheet1!C1",
    }
    induced_sub = select_path_induced_subgraph(
        graph, source_keys=["Sheet1!D1"], target_keys=["Sheet1!B1"]
    )
    assert induced_sub.data_validations is not None
    assert {item.address for item in induced_sub.data_validations} == {
        "Sheet1!B1",
        "Sheet1!C1",
        "Sheet1!D1",
    }

    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "A", 1, value=1))
    manual.add_node(
        make_cell_node("Sheet1", "B", 1, formula="=A1", normalized_formula="=Sheet1!A1")
    )
    manual.add_edge("Sheet1!B1", "Sheet1!A1")
    assert (
        select_shortest_path_subgraph(
            manual, source_key="Sheet1!B1", target_key="Sheet1!A1"
        ).data_validations
        is None
    )


def test_patch_mode_preserves_bound_label_cell_validations(tmp_path: Path) -> None:
    """Preserved and extra bound-label cells keep their template validations in patch mode."""
    label_bindings = validate_bindings_document(
        {
            "schema_version": "1.21.0",
            "series": [
                {
                    "id": "val",
                    "sheet": "Sheet1",
                    "data_range": "Sheet1!A1",
                    "layout": "scalar",
                    "input": {},
                    "structure": {
                        "measure": {
                            "concept": "OBS_VALUE",
                            "dtype": "float",
                            "bind": {"kind": "data_cell", "read": "float"},
                        },
                        "dimensions": [
                            {
                                "concept": "METRIC",
                                "role": "key",
                                "scope": "series",
                                "dtype": "string",
                                "bind": {"kind": "cell", "address": "Sheet1!B1", "read": "string"},
                            }
                        ],
                    },
                    "key": ["METRIC"],
                },
                {
                    "id": "out",
                    "sheet": "Sheet1",
                    "data_range": "Sheet1!C1",
                    "layout": "scalar",
                    "output": {"compute": {"name": "compute_out"}},
                    "structure": {
                        "measure": {
                            "concept": "OBS_VALUE",
                            "dtype": "float",
                            "bind": {"kind": "data_cell", "read": "float"},
                        },
                        "dimensions": [],
                    },
                    "key": [],
                },
            ],
        }
    )

    # Case 1 (same_as_base=True): B1 is a bound label that was extracted and then removed
    # from the graph; its value AND data validation must be preserved in place.
    in_place_path = tmp_path / "label_in_place.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5.0
    ws["B1"] = "Revenue"
    ws["C1"] = '=IF(B1="Revenue",A1*2,0)'
    ws.add_data_validation(_dv("B1", type="list", formula1='"Revenue,Cost"'))
    wb.save(in_place_path)
    wb.close()

    g_in_place = create_dependency_graph(in_place_path, ["Sheet1!C1"], load_values=True)
    g_in_place.replace_node_formula("Sheet1!C1", "=A1*3", None)
    g_in_place.remove_node("Sheet1!B1")
    write_workbook(
        g_in_place,
        in_place_path,
        in_place=True,
        series_bindings=label_bindings,
        include_bound_labels=True,
    )
    assert any(
        row["type"] == "list" and row["formula1"] == '"Revenue,Cost"'
        for row in _covers(_rows(in_place_path), "B1")
    )

    # Case 2 (same_as_base=False): B1 is NOT in graph._nodes, so it is copied from
    # bindings_workbook via bound_label_planned_keys; template's validation on B1 stays intact.
    template_path = tmp_path / "label_template.xlsx"
    bindings_wb_path = tmp_path / "label_bindings_src.xlsx"
    for p, label_val in ((template_path, "OldLabel"), (bindings_wb_path, "Revenue")):
        wb2 = fastpyxl.Workbook()
        ws2 = wb2.active
        assert ws2 is not None
        ws2.title = "Sheet1"
        ws2["A1"] = 5.0
        ws2["B1"] = label_val
        ws2["C1"] = "=A1*2"
        if p == template_path:
            ws2.add_data_validation(_dv("B1", type="list", formula1='"OldLabel,Revenue"'))
        wb2.save(p)
        wb2.close()

    g_tpl = create_dependency_graph(template_path, ["Sheet1!C1"], load_values=True)
    assert "Sheet1!B1" not in g_tpl
    out_tpl = tmp_path / "label_out.xlsx"
    write_workbook(
        g_tpl,
        out_tpl,
        template=template_path,
        series_bindings=label_bindings,
        bindings_workbook=bindings_wb_path,
        include_bound_labels=True,
    )
    assert any(
        row["type"] == "list" and row["formula1"] == '"OldLabel,Revenue"'
        for row in _covers(_rows(out_tpl), "B1")
    )


def test_pickle_v8_and_legacy_v7_tri_state_data_validations(tmp_path: Path) -> None:
    """Pickle blobs are >= v8 and map legacy v7 unextracted empty tuples back to None."""
    from excel_grapher.grapher.graph import _collect_graph_keys
    from excel_grapher.grapher.graph_pickle import _GRAPH_BLOB_MAGIC, _GRAPH_BLOB_VERSION

    assert _GRAPH_BLOB_VERSION >= 8

    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "A", 1, value=1))
    manual.rebuild_adjacency()

    def _write_v7(
        path: Path, *, validations_extracted: bool, data_validations: tuple[Any, ...]
    ) -> None:
        keys_sorted = _collect_graph_keys(manual)
        node_keys = list(manual._csr_keys)
        nodes = [manual._nodes[k] for k in node_keys]
        with path.open("wb") as handle:
            handle.write(_GRAPH_BLOB_MAGIC)
            handle.write((7).to_bytes(4, "little"))
            pickle.dump(
                {
                    "keys": keys_sorted,
                    "node_keys": node_keys,
                    "nodes": nodes,
                    "_hooks": [],
                    "leaf_classification": None,
                    "sheet_order": None,
                    "named_ranges": None,
                    "named_range_ranges": None,
                    "extracted_keys": None,
                    "validations_extracted": validations_extracted,
                    "data_validations": data_validations,
                    "domains_handle": None,
                },
                handle,
                protocol=pickle.HIGHEST_PROTOCOL,
            )
            pickle.dump(
                {
                    "row_ptr": manual._row_ptr,
                    "col_idx": manual._col_idx,
                    "col_ptr": manual._col_ptr,
                    "row_idx": manual._row_idx,
                    "guard_id": manual._guard_id,
                    "prov_id": manual._prov_id,
                    "guard_exprs": manual._guard_exprs[1:],
                    "provenances": manual._provenances[1:],
                },
                handle,
                protocol=pickle.HIGHEST_PROTOCOL,
            )

    v7_manual_path = tmp_path / "v7_manual.egdg"
    _write_v7(v7_manual_path, validations_extracted=False, data_validations=())
    assert load_graph(v7_manual_path).data_validations is None

    v7_extracted_empty_path = tmp_path / "v7_extracted_empty.egdg"
    _write_v7(v7_extracted_empty_path, validations_extracted=True, data_validations=())
    assert load_graph(v7_extracted_empty_path).data_validations == ()


def test_json_cache_roundtrips_temporal_enums_and_rejects_inconsistent_status() -> None:
    """JSON cache roundtrips date/time/datetime/timedelta enums and rejects bad status/reason."""
    graph = DependencyGraph()
    graph.add_node(make_cell_node("Sheet1", "A", 1, value="x"))
    graph.data_validations = (
        ValidationDomainSuggestion(
            address="Sheet1!A1",
            rule_id="Sheet1#0",
            status="domain",
            domain={
                "enum": [
                    date(2025, 3, 15),
                    time(9, 30, 15),
                    datetime(2025, 3, 15, 9, 30),
                    timedelta(days=1, seconds=3661, microseconds=500),
                ]
            },
            allow_blank=True,
            validation=DataValidationRule(
                type="list",
                operator=None,
                formula1="=$B$1:$B$4",
                formula2=None,
                error_style="stop",
            ),
        ),
    )
    payload = dependency_graph_to_json(graph)
    restored = dependency_graph_from_json(payload)
    assert restored.data_validations == graph.data_validations

    # Reject inconsistent status/domain/reason combinations.
    bad_domain_none = dependency_graph_to_json(graph)
    bad_domain_none["data_validations"][0]["domain"] = None
    with pytest.raises(TypeError, match="status='domain'"):
        dependency_graph_from_json(bad_domain_none)

    bad_domain_with_reason = dependency_graph_to_json(graph)
    bad_domain_with_reason["data_validations"][0]["reason"] = "list_formula"
    with pytest.raises(TypeError, match="status='domain'"):
        dependency_graph_from_json(bad_domain_with_reason)

    bad_unsupported_with_domain = dependency_graph_to_json(graph)
    bad_unsupported_with_domain["data_validations"][0]["status"] = "unsupported"
    bad_unsupported_with_domain["data_validations"][0]["reason"] = "list_formula"
    with pytest.raises(TypeError, match="status='unsupported'"):
        dependency_graph_from_json(bad_unsupported_with_domain)

    bad_unsupported_no_reason = dependency_graph_to_json(graph)
    bad_unsupported_no_reason["data_validations"][0]["status"] = "unsupported"
    bad_unsupported_no_reason["data_validations"][0]["domain"] = None
    bad_unsupported_no_reason["data_validations"][0]["reason"] = None
    with pytest.raises(TypeError, match="status='unsupported'"):
        dependency_graph_from_json(bad_unsupported_no_reason)


def test_patch_write_with_none_data_validations_resolves_constraints_once(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Manual patch writes share a single constraint plan across strip and apply phases."""
    import excel_grapher.grapher.cell_validation as cv

    assert not hasattr(cv, "apply_constrained_input_validations")

    source = _book(tmp_path / "source.xlsx")
    manual = DependencyGraph()
    manual.add_node(make_cell_node("Sheet1", "A", 1, value="c"))
    manual.add_node(make_cell_node("Sheet1", "C", 1, value=4))
    assert manual.data_validations is None

    calls = 0
    original = cv._constraint_cells

    def counting(*args: Any, **kwargs: Any) -> Any:
        nonlocal calls
        calls += 1
        return original(*args, **kwargs)

    monkeypatch.setattr(cv, "_constraint_cells", counting)
    write_workbook(
        manual,
        tmp_path / "out.xlsx",
        template=source,
        series_bindings=_choice_bindings(with_domain=True),
        bindings_validation_mode="authoritative",
    )
    assert calls == 1
