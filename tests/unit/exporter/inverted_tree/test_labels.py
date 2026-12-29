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


def test_range_functions_anchored_away_from_a1(tmp_path: Path) -> None:
    """Range lookups in labels.py must not double-offset ranges starting past A1."""
    wb = write_workbook(
        tmp_path / "non_a1_ranges.xlsx",
        {
            "Lookup": {
                "C5": "en",
                "D5": "Revenue",
                "E5": "Cost",
                "C6": "fr",
                "D6": "Revenu",
                "E6": "Coût",
            },
            "Inputs": {
                "B1": "en",
                "C2": "=VLOOKUP($B$1, Lookup!$C$5:$E$6, 2, FALSE)",
                "D2": "=INDEX(Lookup!$D$5:$E$6, MATCH($B$1, Lookup!$C$5:$C$6, 0), 2)",
                "C3": 10.0,
                "D3": 20.0,
            },
            "Outputs": {"A1": "=Inputs!C3+Inputs!D3"},
        },
        cached_values={"Inputs": {"C2": "Revenue", "D2": "Cost"}},
    )
    bindings = bindings_document(
        series_entry(
            "lang",
            "Inputs!B1",
            layout="scalar",
            direction="input",
            dtype="string",
            domain={"enum": ["en", "fr"]},
        ),
        series_entry(
            "metrics",
            "Inputs!C3:D3",
            layout="series",
            direction="input",
            header_row=2,
            key_concept="METRIC",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "METRIC", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_non_a1", emit_labels_module(plan, catalog))
    axis_id = plan.series["metrics"].dynamic_axes["METRIC"]
    assert labels_mod.evaluate_axes({"lang": "en"}, (axis_id,))[axis_id] == labels_mod.Axis(
        "METRIC", ("Revenue", "Cost"), str
    )
    assert labels_mod.evaluate_axes({"lang": "fr"}, (axis_id,))[axis_id] == labels_mod.Axis(
        "METRIC", ("Revenu", "Coût"), str
    )


def test_override_input_accessed_via_range_and_offset(tmp_path: Path) -> None:
    """Range and OFFSET resolution in labels.py must honor override input values."""
    wb = write_workbook(
        tmp_path / "ovr_range_offset.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B5": "k1",
                "C5": "k2",
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": "=INDEX(B1:C1,1,1)",
                "C2": "=OFFSET(B1,0,1)",
                "B3": 10.0,
                "C3": 20.0,
            },
            "Outputs": {"A1": "=Inputs!B3+Inputs!C3"},
        },
        cached_values={"Inputs": {"B1": 2024, "C1": 2025, "B2": 2024, "C2": 2025}},
    )
    ovr = series_entry(
        "ovr_years",
        "Inputs!B1:C1",
        layout="series",
        direction="input",
        dtype="int",
        header_row=5,
        key_concept="K",
        key_read="string",
    )
    ovr["input"] = {"mode": "override"}
    bindings = bindings_document(
        series_entry("seed", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        ovr,
        series_entry(
            "vals",
            "Inputs!B3:C3",
            layout="series",
            direction="input",
            header_row=2,
            key_read="int",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "K", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_ovr_range", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["TIME_PERIOD"]

    # Both cells overridden: INDEX and OFFSET must read caller values, not template formulas.
    ovr_both = labels_mod.Series(
        labels_mod.Domain.product(labels_mod.Axis("K", ("k1", "k2"), str)),
        (2099, 2100),
        schema=labels_mod.TensorSchema(
            "ovr_years",
            labels_mod.Domain.product(labels_mod.Axis("K", ("k1", "k2"), str)),
            (int,),
        ),
    )
    assert labels_mod.evaluate_axes({"seed": 2024, "ovr_years": ovr_both}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("TIME_PERIOD", (2099, 2100), int)

    # Whole override UNSET: falls back to template formulas evaluated from seed.
    assert labels_mod.evaluate_axes({"seed": 2030, "ovr_years": labels_mod.UNSET}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("TIME_PERIOD", (2030, 2031), int)

    # Partial override (k1=2050, k2=UNSET): k1 overridden, k2 evaluates =B1+1 -> 2051.
    ovr_partial = labels_mod.Series(
        labels_mod.Domain.product(labels_mod.Axis("K", ("k1", "k2"), str)),
        (2050, labels_mod.UNSET),
        schema=labels_mod.TensorSchema(
            "ovr_years",
            labels_mod.Domain.product(labels_mod.Axis("K", ("k1", "k2"), str)),
            (int,),
        ),
    )
    assert labels_mod.evaluate_axes({"seed": 2024, "ovr_years": ovr_partial}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("TIME_PERIOD", (2050, 2051), int)


def test_text_functions_excel_parity_in_labels(tmp_path: Path) -> None:
    """TRIM, UPPER, LEN, and SUBSTITUTE follow Excel semantics on 0, bools, empty old_text, 4th arg, and errors."""
    from excel_grapher.evaluator import FormulaEvaluator

    wb = write_workbook(
        tmp_path / "text_parity.xlsx",
        {
            "Inputs": {
                "A1": 0,
                "A2": 1,
                "B1": '=SUBSTITUTE("2025", A1, "X")',
                "C1": '=LEN(A1)&"_"&TRIM(A1)&"_"&UPPER(A1)',
                "D1": '=SUBSTITUTE("a-b-c", "-", "/", 2)',
                "E1": '=SUBSTITUTE("abc", "", "X")&"_"&UPPER(A1=0)&"_"&LEN(A1=1)',
                "F1": '=IF(A2=0, LEN(1/0), TRIM("  foo   bar  "))',
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
                "E2": 4.0,
                "F2": 5.0,
            },
            "Outputs": {"A1": "=SUM(Inputs!B2:F2)"},
        },
        cached_values={
            "Inputs": {
                "B1": "2X25",
                "C1": "1_0_0",
                "D1": "a-b/c",
                "E1": "abc_TRUE_5",
                "F1": "foo bar",
            }
        },
    )
    bindings = bindings_document(
        series_entry("digit", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry("flag", "Inputs!A2", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "vals",
            "Inputs!B2:F2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="LBL",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "LBL", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_text_parity", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["LBL"]

    # Check compiled labels.py matches Excel and FormulaEvaluator
    eval_graph = create_dependency_graph(
        wb, ["Inputs!B1", "Inputs!C1", "Inputs!D1", "Inputs!E1", "Inputs!F1"], load_values=True
    )
    ev_res = FormulaEvaluator(eval_graph).evaluate(
        ["Inputs!B1", "Inputs!C1", "Inputs!D1", "Inputs!E1", "Inputs!F1"]
    )
    expected_keys = ("2X25", "1_0_0", "a-b/c", "abc_TRUE_5", "foo bar")
    assert (
        tuple(
            ev_res[addr]
            for addr in ("Inputs!B1", "Inputs!C1", "Inputs!D1", "Inputs!E1", "Inputs!F1")
        )
        == expected_keys
    )
    assert labels_mod.evaluate_axes({"digit": 0, "flag": 1}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", expected_keys, str)

    # Stored error passed into LEN must propagate as #DIV/0!, not become len("#DIV/0!") == 7.
    with pytest.raises(labels_mod.SchemaError, match="DIV/0"):
        labels_mod.evaluate_axes({"digit": 0, "flag": 0}, (axis_id,))


def test_direct_non_formula_input_cells_drive_other_series_labels(tmp_path: Path) -> None:
    """Non-formula cells owned by a different bound input series become dynamic labels."""
    wb = write_workbook(
        tmp_path / "direct_input_hdr.xlsx",
        {
            "Inputs": {
                "A1": "row_1",
                "A2": "row_2",
                "B1": "IMF",
                "B2": "IDA",
                "C1": 100.0,
                "C2": 200.0,
            },
            "Outputs": {"A1": "=Inputs!C1+Inputs!C2"},
        },
    )
    bindings = bindings_document(
        series_entry(
            "creditor_names",
            "Inputs!B1:B2",
            layout="series",
            direction="input",
            dtype="string",
            label_column="A",
            key_concept="CODE",
            key_read="string",
        ),
        series_entry(
            "amounts",
            "Inputs!C1:C2",
            layout="series",
            direction="input",
            label_column="B",
            key_concept="CREDITOR",
            key_read="string",
        ),
        series_entry("total", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].extend(
        [{"id": "CODE", "dtype": "string"}, {"id": "CREDITOR", "dtype": "string"}]
    )
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert plan.has_dynamic_labels
    assert plan.is_staged
    assert plan.stage1_inputs == ("creditor_names",)
    assert "creditor_names" not in plan.series
    assert "amounts" in plan.series

    labels_mod = _load_labels_pkg(tmp_path, "lbl_direct_input", emit_labels_module(plan, catalog))
    axis_id = plan.series["amounts"].dynamic_axes["CREDITOR"]
    renamed = define_series(
        "creditor_names",
        Domain.product(Axis("CODE", ("row_1", "row_2"), str)),
        ("World Bank", "ADB"),
        cells=None,
        value_types=(str,),
    )
    assert labels_mod.evaluate_axes({"creditor_names": renamed}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("CREDITOR", ("World Bank", "ADB"), str)


def test_self_keyed_literal_input_stays_static_while_other_series_referencing_it_is_dynamic(
    tmp_path: Path,
) -> None:
    """Self-keyed literal input stays static even when another series uses its cells as headers."""
    wb = write_workbook(
        tmp_path / "self_vs_other.xlsx",
        {
            "Inputs": {
                "B1": "ColA",
                "C1": "ColB",
                "B2": 1.0,
                "C2": 2.0,
            },
            "Outputs": {"A1": "=Inputs!B2+Inputs!C2"},
        },
    )
    bindings = bindings_document(
        series_entry(
            "headers",
            "Inputs!B1:C1",
            layout="series",
            direction="input",
            dtype="string",
            header_row=1,
            key_concept="COL",
            key_read="string",
        ),
        series_entry(
            "vals",
            "Inputs!B2:C2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="COL",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "COL", "dtype": "string"})
    _catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert plan.stage1_inputs == ("headers",)
    assert "headers" not in plan.series
    assert "vals" in plan.series


def test_pruned_constant_only_header_does_not_emit_unused_data_import(tmp_path: Path) -> None:
    """Constant refs from static-folded headers must be pruned from LabelPlan and labels.py."""
    import subprocess

    wb = write_workbook(
        tmp_path / "const_static_prune.xlsx",
        {
            "Inputs": {
                "A1": "USD",
                "A2": 2024,
                "B1": '=CONCATENATE("FX_", A1)',
                "B2": 1.0,
                "C1": "=A2",
                "D1": "=C1+1",
                "C2": 2.0,
                "D2": 3.0,
            },
            "Outputs": {"A1": "=Inputs!B2+Inputs!C2+Inputs!D2"},
        },
        cached_values={"Inputs": {"B1": "FX_USD", "C1": 2024, "D1": 2025}},
    )
    bindings = bindings_document(
        series_entry("ccy", "Inputs!A1", layout="scalar", direction="constant", dtype="string"),
        series_entry("fy", "Inputs!A2", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "fx",
            "Inputs!B2:B2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="FX",
            key_read="string",
        ),
        series_entry(
            "vals",
            "Inputs!C2:D2",
            layout="series",
            direction="input",
            header_row=1,
            key_read="int",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "FX", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert "Inputs!A1" not in plan.bound_refs
    assert "Inputs!B1" not in plan.unbound_literals

    labels_src = emit_labels_module(plan, catalog)
    assert "from . import data" not in labels_src
    out_file = tmp_path / "labels_pruned.py"
    out_file.write_text(labels_src, encoding="utf-8")
    res = subprocess.run(
        ["uv", "run", "--no-sync", "ruff", "check", "--no-fix", str(out_file)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert res.returncode == 0, res.stdout + res.stderr


def _data_cell_series_entry(
    series_id: str,
    data_range: str,
    *,
    direction: str = "output",
    dtype: str = "int",
    key_concept: str = "TIME_PERIOD",
    key_read: str = "int",
    input_mode: str | None = None,
) -> dict[str, Any]:
    entry = series_entry(
        series_id,
        data_range,
        layout="series",
        direction=direction,
        dtype=dtype,
    )
    entry["structure"]["dimensions"] = [
        {
            "id": key_concept,
            "concept": key_concept,
            "role": "key",
            "scope": "cell",
            "bind": {"kind": "data_cell", "read": key_read},
        }
    ]
    entry["key"] = [key_concept]
    if input_mode is not None:
        entry["input"] = {"mode": input_mode}
    return entry


def test_data_cell_formula_output_relabels_and_dedups_int_axis_with_column_header(
    tmp_path: Path,
) -> None:
    """Formula-driven `data_cell` output shares a dynamic int axis with `column_header`."""
    wb = write_workbook(
        tmp_path / "data_cell_years.xlsx",
        {
            "Sheet1": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "B2": "=B1*10",
                "C2": "=C1*10",
                "D2": "=D1*10",
            }
        },
        cached_values={
            "Sheet1": {
                "B1": 2024,
                "C1": 2025,
                "D1": 2026,
                "B2": 20240,
                "C2": 20250,
                "D2": 20260,
            }
        },
    )
    bindings = bindings_document(
        series_entry("base_year", "Sheet1!A1", layout="scalar", direction="input", dtype="int"),
        _data_cell_series_entry("year_headers", "Sheet1!B1:D1", direction="output", dtype="int"),
        series_entry(
            "values_by_year",
            "Sheet1!B2:D2",
            layout="series",
            direction="output",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        schema_version="1.22.0",
    )
    catalog, _deps, _graph, plan = _build_plan(
        wb, bindings, targets=["Sheet1!B1:D1", "Sheet1!B2:D2"]
    )
    assert plan.has_dynamic_labels
    assert not plan.is_staged
    assert "year_headers" in plan.series
    assert "values_by_year" in plan.series
    # Same int cells -> single deduplicated DynamicAxisPlan.
    assert (
        plan.series["year_headers"].dynamic_axes["TIME_PERIOD"]
        == plan.series["values_by_year"].dynamic_axes["TIME_PERIOD"]
    )
    assert len(plan.axes) == 1

    labels_mod = _load_labels_pkg(tmp_path, "lbl_data_cell_int", emit_labels_module(plan, catalog))
    axis_id = plan.series["year_headers"].dynamic_axes["TIME_PERIOD"]
    assert labels_mod.evaluate_axes({"base_year": 2025}, (axis_id,))[axis_id] == labels_mod.Axis(
        "TIME_PERIOD", (2025, 2026, 2027), int
    )


def test_data_cell_string_labels_preserve_whitespace_matching_resolve(tmp_path: Path) -> None:
    """`data_cell` string dimensions do not strip whitespace, matching `resolve.py`."""
    wb = write_workbook(
        tmp_path / "data_cell_str.xlsx",
        {
            "START": {"A1": "en"},
            "Out": {
                "A1": '=IF(START!$A$1="en", " Base metal ", " Métal de base ")',
                "A2": '=IF(START!$A$1="en", " Energy ", " Énergie ")',
                "B1": "=10",
                "B2": "=20",
            },
        },
        cached_values={
            "Out": {"A1": " Base metal ", "A2": " Energy ", "B1": 10, "B2": 20},
        },
    )
    bindings = bindings_document(
        series_entry(
            "lang",
            "START!A1",
            layout="scalar",
            direction="input",
            dtype="string",
            domain={"enum": ["en", "fr"]},
        ),
        _data_cell_series_entry(
            "labels_col",
            "Out!A1:A2",
            direction="output",
            dtype="string",
            key_concept="LABEL",
            key_read="string",
        ),
        series_entry(
            "vals_col",
            "Out!B1:B2",
            layout="series",
            direction="output",
            label_column="A",
            key_concept="LABEL",
            key_read="string",
        ),
        schema_version="1.22.0",
    )
    bindings["concept_scheme"]["concepts"].append({"id": "LABEL", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Out!A1:A2", "Out!B1:B2"])
    assert "labels_col" in plan.series
    assert "vals_col" in plan.series
    # `data_cell` uses normalize="none", while `row_label` defaults to normalize="strip".
    lbl_axis_id = plan.series["labels_col"].dynamic_axes["LABEL"]
    val_axis_id = plan.series["vals_col"].dynamic_axes["LABEL"]
    assert lbl_axis_id != val_axis_id

    labels_mod = _load_labels_pkg(tmp_path, "lbl_data_cell_str", emit_labels_module(plan, catalog))
    en = labels_mod.evaluate_axes({"lang": "en"}, (lbl_axis_id, val_axis_id))
    assert en[lbl_axis_id] == labels_mod.Axis("LABEL", (" Base metal ", " Energy "), str)
    assert en[val_axis_id] == labels_mod.Axis("LABEL", ("Base metal", "Energy"), str)
    fr = labels_mod.evaluate_axes({"lang": "fr"}, (lbl_axis_id, val_axis_id))
    assert fr[lbl_axis_id] == labels_mod.Axis("LABEL", (" Métal de base ", " Énergie "), str)
    assert fr[val_axis_id] == labels_mod.Axis("LABEL", ("Métal de base", "Énergie"), str)


def test_data_cell_constant_only_output_stays_static(tmp_path: Path) -> None:
    """`data_cell` formulas driven only by literals/constants fold to static."""
    wb = write_workbook(
        tmp_path / "data_cell_static.xlsx",
        {
            "Sheet1": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
            }
        },
        cached_values={"Sheet1": {"B1": 2024, "C1": 2025}},
    )
    bindings = bindings_document(
        series_entry("seed", "Sheet1!A1", layout="scalar", direction="constant", dtype="int"),
        _data_cell_series_entry("years", "Sheet1!B1:C1", direction="output", dtype="int"),
        schema_version="1.22.0",
    )
    _catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Sheet1!B1:C1"])
    assert not plan.has_dynamic_labels


def test_data_cell_self_keyed_literal_input_stays_static_and_drives_dependents(
    tmp_path: Path,
) -> None:
    """Self-keyed literal `data_cell` input stays static while other series referencing it relabel."""
    wb = write_workbook(
        tmp_path / "data_cell_self_input.xlsx",
        {
            "Inputs": {
                "B1": "ColA",
                "C1": "ColB",
                "B2": 1.0,
                "C2": 2.0,
            },
            "Outputs": {"A1": "=Inputs!B2+Inputs!C2"},
        },
    )
    bindings = bindings_document(
        _data_cell_series_entry(
            "headers",
            "Inputs!B1:C1",
            direction="input",
            dtype="string",
            key_concept="COL",
            key_read="string",
        ),
        series_entry(
            "vals",
            "Inputs!B2:C2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="COL",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
        schema_version="1.22.0",
    )
    bindings["concept_scheme"]["concepts"].append({"id": "COL", "dtype": "string"})
    _catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert plan.stage1_inputs == ("headers",)
    assert "headers" not in plan.series
    assert "vals" in plan.series


def test_data_cell_override_input_on_formulas_fails_closed_with_cycle(tmp_path: Path) -> None:
    """Self-keyed override input with `data_cell` formulas fails closed as a label cycle."""
    wb = write_workbook(
        tmp_path / "data_cell_ovr_cycle.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
            },
            "Outputs": {"A1": "=Inputs!B1+Inputs!C1"},
        },
        cached_values={"Inputs": {"B1": 2024, "C1": 2025}},
    )
    bindings = bindings_document(
        series_entry("seed", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        _data_cell_series_entry(
            "ovr_years",
            "Inputs!B1:C1",
            direction="input",
            dtype="int",
            input_mode="override",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
        schema_version="1.22.0",
    )
    with pytest.raises(InvertedTreeExportError, match="cycle"):
        _build_plan(wb, bindings, targets=["Outputs!A1"])


def test_data_cell_off_graph_plain_input_with_stored_formula_stays_static_for_self(
    tmp_path: Path,
) -> None:
    """Plain non-override `data_cell` input with stored formulas stays static for itself."""
    wb = write_workbook(
        tmp_path / "data_cell_plain_formula_input.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": 10.0,
                "C2": 20.0,
            },
            "Outputs": {"A1": "=Inputs!B2+Inputs!C2"},
        },
        cached_values={"Inputs": {"B1": 2024, "C1": 2025}},
    )
    bindings = bindings_document(
        _data_cell_series_entry("headers", "Inputs!B1:C1", direction="input", dtype="int"),
        series_entry(
            "vals",
            "Inputs!B2:C2",
            layout="series",
            direction="input",
            header_row=1,
            key_read="int",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
        schema_version="1.22.0",
    )
    _catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    assert plan.stage1_inputs == ("headers",)
    assert "headers" not in plan.series
    assert "vals" in plan.series


def test_data_cell_output_driven_by_stage2_input_includes_stage1_driver(tmp_path: Path) -> None:
    """`data_cell` output depending on a Stage-2 input surfaces the Stage-1 driver."""
    wb = write_workbook(
        tmp_path / "data_cell_stage2_drv.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": 10,
                "C2": 20,
            },
            "Outputs": {
                "B1": "=Inputs!B2*2",
                "C1": "=Inputs!C2*2",
            },
        },
        cached_values={
            "Inputs": {"B1": 2024, "C1": 2025},
            "Outputs": {"B1": 20, "C1": 40},
        },
    )
    bindings = bindings_document(
        series_entry("base_year", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "rates",
            "Inputs!B2:C2",
            layout="series",
            direction="input",
            dtype="int",
            header_row=1,
            key_read="int",
        ),
        _data_cell_series_entry(
            "buckets",
            "Outputs!B1:C1",
            direction="output",
            dtype="int",
            key_concept="BUCKET",
            key_read="int",
        ),
        schema_version="1.22.0",
    )
    bindings["concept_scheme"]["concepts"].append({"id": "BUCKET", "dtype": "int"})
    catalog, deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!B1:C1"])
    assert plan.stage1_inputs == ("base_year",)
    assert plan.stage1_inputs_for_output("buckets", catalog, deps) == ("base_year",)
    assert plan.all_inputs_for_output("buckets", catalog, deps) == ("base_year", "rates")
    assert "buckets" in plan.series


def test_search_in_labels_matches_evaluator(tmp_path: Path) -> None:
    """SEARCH in formula-driven labels: wildcards, start_num, and #VALUE! via IFERROR/ISNUMBER."""
    from excel_grapher.evaluator import FormulaEvaluator

    formulas = {
        "B1": '="k"&SEARCH("debt",A1)',
        "C1": '="s"&SEARCH("D?B",A1,3)',
        "D1": '=IF(ISNUMBER(SEARCH("ratio",A1)),"ratio","level")',
        "E1": '="k"&IFERROR(SEARCH("zzz",A1),0)',
    }
    wb = write_workbook(
        tmp_path / "search_labels.xlsx",
        {
            "Inputs": {
                "A1": "Gross debt",
                **formulas,
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
                "E2": 4.0,
            },
            "Outputs": {"A1": "=SUM(Inputs!B2:E2)"},
        },
        cached_values={"Inputs": {"B1": "k7", "C1": "s7", "D1": "level", "E1": "k0"}},
    )
    bindings = bindings_document(
        series_entry("name", "Inputs!A1", layout="scalar", direction="input", dtype="string"),
        series_entry(
            "vals",
            "Inputs!B2:E2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="LBL",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "LBL", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_search", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["LBL"]

    addresses = [f"Inputs!{cell}" for cell in formulas]
    eval_graph = create_dependency_graph(wb, addresses, load_values=True)
    ev_res = FormulaEvaluator(eval_graph).evaluate(addresses)
    expected_keys = ("k7", "s7", "level", "k0")
    assert tuple(ev_res[address] for address in addresses) == expected_keys
    assert labels_mod.evaluate_axes({"name": "Gross debt"}, (axis_id,))[axis_id] == labels_mod.Axis(
        "LBL", expected_keys, str
    )
    assert labels_mod.evaluate_axes({"name": "My debt ratio"}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", ("k4", "s4", "ratio", "k0"), str)


def test_year_month_day_in_labels_matches_evaluator(tmp_path: Path) -> None:
    """YEAR, MONTH, and DAY in formula-driven labels match the evaluator (#1160)."""
    from datetime import datetime

    from excel_grapher.evaluator import FormulaEvaluator

    formulas = {
        "B1": '="Y"&YEAR(A1)',
        "C1": '="M"&MONTH(A1)',
        "D1": '="D"&DAY(A1)',
    }
    wb = write_workbook(
        tmp_path / "ymd_labels.xlsx",
        {
            "Inputs": {
                "A1": datetime(2028, 8, 15),
                **formulas,
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
            },
            "Outputs": {"A1": "=SUM(Inputs!B2:D2)"},
        },
        cached_values={"Inputs": {"B1": "Y2028", "C1": "M8", "D1": "D15"}},
    )
    bindings = bindings_document(
        series_entry("as_of", "Inputs!A1", layout="scalar", direction="input", dtype="datetime"),
        series_entry(
            "vals",
            "Inputs!B2:D2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="LBL",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "LBL", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_ymd", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["LBL"]

    addresses = [f"Inputs!{cell}" for cell in formulas]
    eval_graph = create_dependency_graph(wb, addresses, load_values=True)
    ev_res = FormulaEvaluator(eval_graph).evaluate(addresses)
    expected_keys = ("Y2028", "M8", "D15")
    assert tuple(ev_res[address] for address in addresses) == expected_keys
    assert labels_mod.evaluate_axes({"as_of": datetime(2028, 8, 15)}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", expected_keys, str)
    assert labels_mod.evaluate_axes({"as_of": datetime(2031, 12, 5)}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", ("Y2031", "M12", "D5"), str)


def test_single_cell_range_args_match_evaluator_in_labels_module(tmp_path: Path) -> None:
    """Single-cell references in grid-range positions match evaluator in compiled labels.py."""
    from excel_grapher.evaluator import FormulaEvaluator

    formulas = {
        "C1": '="sum_txt_"&SUM(A1)',
        "D1": '="sum_bool_"&SUM(A2)',
        "E1": '="cnt_bool_"&COUNT(A2)',
        "F1": '="cnt_txt_"&COUNT(A1)',
        "G1": '="vlu_"&VLOOKUP(A1,B1,1,FALSE)',
        "H1": '="cif_"&COUNTIF(B1,"2")',
        "I1": '="rng1x1_"&SUM(A1:A1)',
    }
    wb = write_workbook(
        tmp_path / "single_cell_range_labels.xlsx",
        {
            "Inputs": {
                "A1": "2",
                "A2": True,
                "B1": "2",
                **formulas,
                "C2": 1.0,
                "D2": 2.0,
                "E2": 3.0,
                "F2": 4.0,
                "G2": 5.0,
                "H2": 6.0,
                "I2": 7.0,
            },
            "Outputs": {"A1": "=SUM(Inputs!C2:I2)"},
        },
        cached_values={
            "Inputs": {
                "C1": "sum_txt_0",
                "D1": "sum_bool_0",
                "E1": "cnt_bool_0",
                "F1": "cnt_txt_0",
                "G1": "vlu_2",
                "H1": "cif_1",
                "I1": "rng1x1_0",
            }
        },
    )
    bindings = bindings_document(
        series_entry("txt_in", "Inputs!A1", layout="scalar", direction="input", dtype="string"),
        series_entry("bool_in", "Inputs!A2", layout="scalar", direction="input", dtype="bool"),
        series_entry("tbl_in", "Inputs!B1", layout="scalar", direction="input", dtype="string"),
        series_entry(
            "vals",
            "Inputs!C2:I2",
            layout="series",
            direction="input",
            header_row=1,
            key_concept="LBL",
            key_read="string",
        ),
        series_entry("out", "Outputs!A1", layout="scalar", direction="output"),
    )
    bindings["concept_scheme"]["concepts"].append({"id": "LBL", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(wb, bindings, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(
        tmp_path, "lbl_single_cell_ref", emit_labels_module(plan, catalog)
    )
    axis_id = plan.series["vals"].dynamic_axes["LBL"]

    addresses = [f"Inputs!{cell}" for cell in formulas]
    eval_graph = create_dependency_graph(wb, addresses, load_values=True)
    ev_res = FormulaEvaluator(eval_graph).evaluate(addresses)
    expected_keys = (
        "sum_txt_0",
        "sum_bool_0",
        "cnt_bool_0",
        "cnt_txt_0",
        "vlu_2",
        "cif_1",
        "rng1x1_0",
    )
    assert tuple(ev_res[address] for address in addresses) == expected_keys
    assert labels_mod.evaluate_axes({"txt_in": "2", "bool_in": True, "tbl_in": "2"}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", expected_keys, str)
    assert labels_mod.evaluate_axes({"txt_in": "9", "bool_in": False, "tbl_in": "9"}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis(
        "LBL",
        (
            "sum_txt_0",
            "sum_bool_0",
            "cnt_bool_0",
            "cnt_txt_0",
            "vlu_9",
            "cif_0",
            "rng1x1_0",
        ),
        str,
    )
