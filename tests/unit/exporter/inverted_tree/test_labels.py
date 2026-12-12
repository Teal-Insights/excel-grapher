"""Unit tests for cell-level dynamic label planning, stratification, and emission."""

from __future__ import annotations

import importlib
import sys
from pathlib import Path
from typing import Any

import pytest

from excel_grapher.exporter.export_runtime.tensor import Axis, Domain, define_series
from excel_grapher.exporter.inverted_tree.catalog import build_catalog
from excel_grapher.exporter.inverted_tree.deps import collect_all_deps
from excel_grapher.exporter.inverted_tree.errors import InvertedTreeExportError
from excel_grapher.exporter.inverted_tree.labels import emit_labels_module, plan_labels
from excel_grapher.exporter.inverted_tree.standalone import build_runtime_modules
from excel_grapher.grapher import create_dependency_graph
from excel_grapher.grapher.dynamic_refs import DynamicRefConfig
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    series_entry,
    write_workbook,
)


def _build_plan(
    workbook: Path,
    bindings: dict[str, Any],
    *,
    targets: list[str],
    dynamic_refs: DynamicRefConfig | None = None,
):
    graph = create_dependency_graph(
        workbook,
        targets,
        load_values=True,
        dynamic_refs=dynamic_refs,
    )
    catalog = build_catalog(bindings, workbook=workbook, graph=graph)
    deps = collect_all_deps(catalog, graph)
    plan = plan_labels(
        catalog,
        deps,
        graph,
        series_bindings=bindings,
        workbook=workbook,
    )
    return catalog, deps, graph, plan


def _load_labels_pkg(
    tmp_path: Path,
    name: str,
    labels_source: str,
    *,
    data_source: str = "",
) -> Any:
    pkg_dir = tmp_path / name
    pkg_dir.mkdir(parents=True, exist_ok=True)
    export_runtime = (
        Path(__file__).resolve().parents[4] / "excel_grapher" / "exporter" / "export_runtime"
    )
    inverted_dir = (
        Path(__file__).resolve().parents[4] / "excel_grapher" / "exporter" / "inverted_tree"
    )
    runtime_modules = build_runtime_modules(
        (inverted_dir / "runtime.py").read_text(encoding="utf-8"),
        (inverted_dir / "excel.py").read_text(encoding="utf-8"),
    )
    (pkg_dir / "__init__.py").write_text("", encoding="utf-8")
    (pkg_dir / "tensor.py").write_text(
        (export_runtime / "tensor.py").read_text(encoding="utf-8"), encoding="utf-8"
    )
    (pkg_dir / "provenance.py").write_text(
        (export_runtime / "provenance.py").read_text(encoding="utf-8"), encoding="utf-8"
    )
    (pkg_dir / "excel.py").write_text(runtime_modules["excel.py"], encoding="utf-8")
    (pkg_dir / "runtime.py").write_text(runtime_modules["runtime.py"], encoding="utf-8")
    (pkg_dir / "data.py").write_text(data_source or "from .tensor import UNSET\n", encoding="utf-8")
    (pkg_dir / "labels.py").write_text(labels_source, encoding="utf-8")
    parent = str(tmp_path)
    if parent not in sys.path:
        sys.path.insert(0, parent)
    for mod in list(sys.modules):
        if mod == name or mod.startswith(f"{name}."):
            sys.modules.pop(mod, None)
    return importlib.import_module(f"{name}.labels")


def test_literal_and_constant_only_formula_headers_fold_to_static(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "static_headers.xlsx",
        {
            "Inputs": {
                "A1": "Million",
                "B1": 0,
                "C1": "=B1+1",
                "D1": "=C1+1",
                "C2": 10.0,
                "D2": 20.0,
                "A4": '=CONCATENATE("SDR (",A1,")")',
                "B4": 5.0,
            },
            "Outputs": {
                "C1": "=Inputs!C1",
                "D1": "=Inputs!D1",
                "C2": "=Inputs!C2+Inputs!B4",
                "D2": "=Inputs!D2+Inputs!B4",
            },
        },
        cached_values={
            "Inputs": {"C1": 1, "D1": 2, "A4": "SDR (Million)"},
            "Outputs": {"C1": 1, "D1": 2},
        },
    )
    bindings = bindings_document(
        series_entry("unit_label", "Inputs!A1", layout="scalar", direction="constant", dtype="str"),
        series_entry(
            "rates",
            "Inputs!C2:D2",
            layout="series",
            direction="input",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "sdr",
            "Inputs!B4:B4",
            layout="series",
            direction="input",
            label_column="A",
            key_concept="INDICATOR",
            key_read="string",
        ),
        series_entry(
            "out",
            "Outputs!C2:D2",
            layout="series",
            direction="output",
            header_row=1,
            key_read="int",
        ),
    )
    _catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!C2:D2"])
    assert not plan.has_dynamic_labels
    assert not plan.is_staged
    assert plan.stage1_inputs == ()


def test_input_driven_headers_outside_value_graph_are_staged_and_evaluated(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "staged.xlsx",
        {
            "Inputs": {
                "B3": 2024,
                "C15": "=$B$3",
                "D15": "=C15+1",
                "E15": "=D15+1",
                "C16": 3.5,
                "D16": 4.0,
                "E16": 4.5,
            },
            "Outputs": {
                "C15": "=Inputs!$B$3",
                "D15": "=C15+1",
                "E15": "=D15+1",
                "C16": "=Inputs!C16*2",
                "D16": "=Inputs!D16*2",
                "E16": "=Inputs!E16*2",
            },
        },
        cached_values={
            "Inputs": {"C15": 2024, "D15": 2025, "E15": 2026},
            "Outputs": {"C15": 2024, "D15": 2025, "E15": 2026},
        },
    )
    bindings = bindings_document(
        series_entry("first_year", "Inputs!B3", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "growth",
            "Inputs!C16:E16",
            layout="series",
            direction="input",
            header_row=15,
            key_read="int",
        ),
        series_entry(
            "out",
            "Outputs!C16:E16",
            layout="series",
            direction="output",
            header_row=15,
            key_read="int",
        ),
    )
    # Note: Outputs!C16:E16 does NOT reference Inputs!B3 or header rows in the value graph!
    catalog, deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!C16:E16"])
    assert plan.has_dynamic_labels
    assert plan.is_staged
    assert plan.stage1_inputs == ("first_year",)
    assert plan.all_inputs_for_output("out", catalog, deps) == ("first_year", "growth")
    assert plan.stage1_inputs_for_output("out", catalog, deps) == ("first_year",)

    labels_src = emit_labels_module(plan, catalog)
    labels_mod = _load_labels_pkg(tmp_path, "lbl_staged", labels_src)
    growth_axis_id = plan.series["growth"].dynamic_axes["TIME_PERIOD"]
    out_axis_id = plan.series["out"].dynamic_axes["TIME_PERIOD"]
    evaluated = labels_mod.evaluate_axes({"first_year": 2026}, (growth_axis_id, out_axis_id))
    assert evaluated[growth_axis_id] == labels_mod.Axis("TIME_PERIOD", (2026, 2027, 2028), int)
    assert evaluated[out_axis_id] == labels_mod.Axis("TIME_PERIOD", (2026, 2027, 2028), int)


def test_output_only_dynamic_headers_do_not_require_input_staging(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "output_only.xlsx",
        {
            "Inputs": {"A1": 2024, "B1": 10.0},
            "Outputs": {
                "B1": "=Inputs!A1",
                "C1": "=B1+1",
                "B2": "=Inputs!B1",
                "C2": "=Inputs!B1*2",
            },
        },
        cached_values={"Outputs": {"B1": 2024, "C1": 2025}},
    )
    bindings = bindings_document(
        series_entry("first_year", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry("scale", "Inputs!B1", layout="scalar", direction="input"),
        series_entry(
            "out",
            "Outputs!B2:C2",
            layout="series",
            direction="output",
            header_row=1,
            key_read="int",
        ),
    )
    catalog, deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!B2:C2"])
    assert plan.has_dynamic_labels
    assert not plan.is_staged
    assert plan.stage1_inputs == ()
    assert plan.stage1_inputs_for_output("out", catalog, deps) == ()
    assert plan.all_inputs_for_output("out", catalog, deps) == ("first_year", "scale")


def test_mixed_formula_and_literal_headers_with_strip_and_offset_translation(
    tmp_path: Path,
) -> None:
    wb = write_workbook(
        tmp_path / "mixed_lang.xlsx",
        {
            "START": {
                "K10": "English",
                "M10": '=IF(K10="English",0,1)',
            },
            "translation": {
                "C1": " Base metal ",
                "D1": " Métal de base ",
                "C2": " Energy ",
                "D2": " Énergie ",
            },
            "Inputs": {
                "A1": "=OFFSET(translation!C1,0,START!$M$10)",
                "A2": "=OFFSET(translation!C2,0,START!$M$10)",
                "A3": "Lower Band",
                "B1": 1.0,
                "B2": 2.0,
                "B3": 3.0,
            },
            "Outputs": {
                "A1": "=SUM(Inputs!B1:B3)",
            },
        },
        cached_values={
            "START": {"M10": 0},
            "Inputs": {"A1": " Base metal ", "A2": " Energy "},
        },
    )
    lang_entry = series_entry(
        "lang",
        "START!K10",
        layout="scalar",
        direction="input",
        dtype="str",
        domain={"enum": ["English", "French"]},
    )
    bindings = bindings_document(
        lang_entry,
        series_entry(
            "commodities",
            "Inputs!B1:B3",
            layout="series",
            direction="input",
            label_column="A",
            key_concept="COMMODITY",
            key_read="string",
        ),
        series_entry("total", "Outputs!A1", layout="scalar", direction="output"),
    )
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert plan.stage1_inputs == ("lang",)
    labels_src = emit_labels_module(plan, catalog)
    labels_mod = _load_labels_pkg(tmp_path, "lbl_mixed", labels_src)
    axis_id = plan.series["commodities"].dynamic_axes["COMMODITY"]
    assert labels_mod.evaluate_axes({"lang": "English"}, (axis_id,))[axis_id] == labels_mod.Axis(
        "COMMODITY", ("Base metal", "Energy", "Lower Band"), str
    )
    assert labels_mod.evaluate_axes({"lang": "French"}, (axis_id,))[axis_id] == labels_mod.Axis(
        "COMMODITY", ("Métal de base", "Énergie", "Lower Band"), str
    )


def test_duplicate_and_error_runtime_labels_raise_schema_error(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "dup.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B1": 2025,
                "C1": 1,
                "A3": "=A1",
                "B3": "=IF(C1=0,1/0,B1)",
                "A4": 1.0,
                "B4": 2.0,
            },
            "Outputs": {"A1": "=Inputs!A4+Inputs!B4"},
        },
        cached_values={"Inputs": {"A3": 2024, "B3": 2025}},
    )
    bindings = bindings_document(
        series_entry("y1", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry("y2", "Inputs!B1", layout="scalar", direction="input", dtype="int"),
        series_entry("flag", "Inputs!C1", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "vals",
            "Inputs!A4:B4",
            layout="series",
            direction="input",
            header_row=3,
            key_read="int",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_dup", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["TIME_PERIOD"]
    with pytest.raises(labels_mod.SchemaError, match="duplicate"):
        labels_mod.evaluate_axes({"y1": 2025, "y2": 2025, "flag": 1}, (axis_id,))
    with pytest.raises(labels_mod.SchemaError, match="DIV/0"):
        labels_mod.evaluate_axes({"y1": 2024, "y2": 2025, "flag": 0}, (axis_id,))


def test_static_keyed_stage1_input_drives_dynamic_headers(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "keyed_s1.xlsx",
        {
            "Inputs": {
                "A1": "inst_1",
                "A2": "inst_2",
                "B1": "IMF",
                "B2": "IDA",
                "D1": "=B1",
                "D2": "=B2",
                "E1": 100.0,
                "E2": 200.0,
            },
            "Outputs": {"A1": "=Inputs!E1+Inputs!E2"},
        },
        cached_values={"Inputs": {"D1": "IMF", "D2": "IDA"}},
    )
    bindings = bindings_document(
        series_entry(
            "inst_names",
            "Inputs!B1:B2",
            layout="series",
            direction="input",
            dtype="str",
            label_column="A",
            key_concept="CODE",
            key_read="string",
        ),
        series_entry(
            "amounts",
            "Inputs!E1:E2",
            layout="series",
            direction="input",
            label_column="D",
            key_concept="INSTRUMENT",
            key_read="string",
        ),
        series_entry("total", "Outputs!A1", layout="scalar", direction="output"),
    )
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert plan.stage1_inputs == ("inst_names",)
    labels_mod = _load_labels_pkg(tmp_path, "lbl_keyed_s1", emit_labels_module(plan, catalog))
    axis_id = plan.series["amounts"].dynamic_axes["INSTRUMENT"]
    names = define_series(
        "inst_names",
        Domain.product(Axis("CODE", ("inst_1", "inst_2"), str)),
        ("World Bank", "ADB"),
        cells=None,
        value_types=(str,),
    )
    assert labels_mod.evaluate_axes({"inst_names": names}, (axis_id,))[axis_id] == labels_mod.Axis(
        "INSTRUMENT", ("World Bank", "ADB"), str
    )


def test_stratification_fails_closed_on_three_stages_and_cycles(tmp_path: Path) -> None:
    wb_three = write_workbook(
        tmp_path / "three_stage.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B1": "=A1",
                "B2": 2030,
                "C1": "=B2",
                "C2": 5.0,
            },
            "Outputs": {"A1": "=Inputs!C2"},
        },
        cached_values={"Inputs": {"B1": 2024, "C1": 2030}},
    )
    bindings_three = bindings_document(
        series_entry("stage1_seed", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "stage2_mid",
            "Inputs!B2:B2",
            layout="series",
            direction="input",
            dtype="int",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "stage3_leaf",
            "Inputs!C2:C2",
            layout="series",
            direction="input",
            header_row=1,
            key_read="int",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    with pytest.raises(InvertedTreeExportError, match="3 input stages"):
        _build_plan(wb_three, bindings_three, targets=["Outputs!A1"])

    wb_cycle = write_workbook(
        tmp_path / "cycle.xlsx",
        {
            "Inputs": {
                "A1": "=B2",
                "A2": 2024,
                "B1": "=A2",
                "B2": 2025,
            },
            "Outputs": {"A1": "=Inputs!A2+Inputs!B2"},
        },
        cached_values={"Inputs": {"A1": 2025, "B1": 2024}},
    )
    bindings_cycle = bindings_document(
        series_entry(
            "a",
            "Inputs!A2:A2",
            layout="series",
            direction="input",
            dtype="int",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "b",
            "Inputs!B2:B2",
            layout="series",
            direction="input",
            dtype="int",
            header_row=1,
            key_read="int",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    with pytest.raises(InvertedTreeExportError, match="cycle"):
        _build_plan(wb_cycle, bindings_cycle, targets=["Outputs!A1"])
