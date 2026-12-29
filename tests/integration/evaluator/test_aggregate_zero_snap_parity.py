"""SUM and AVERAGE floating-point zero snapping (KB 78113): evaluator ↔ export parity.

Live Excel parity lives in ``test_aggregates_excel_parity.py`` (slow,
run-if-available).
"""

from __future__ import annotations

from pathlib import Path

import fastpyxl

from excel_grapher import FormulaEvaluator, create_dependency_graph
from excel_grapher.exporter.inverted_tree import generate_inverted_tree_modules
from excel_grapher.exporter.inverted_tree.labels import emit_labels_module
from excel_grapher.grapher.formula_shapes import warm_formula_shapes
from excel_grapher.series_bindings import validate_bindings_document
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    invoke_public_compute,
    load_package,
    series_entry,
    unload_package,
    write_workbook,
)
from tests.unit.exporter.inverted_tree.test_labels import _build_plan, _load_labels_pkg


def test_aggregate_zero_snap_evaluator_and_export_exact_parity(tmp_path: Path) -> None:
    """Assert exact 0.0 vs raw residue across evaluator, shapes, and inverted-tree export."""
    path = tmp_path / "aggregate_zero_snap.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = 0.1
    ws["A2"] = 0.2
    ws["A3"] = -0.3
    ws["A4"] = "note"
    ws["A5"] = 33.33333333333332
    ws["A6"] = -33.333333333333336
    ws["A7"] = 0.0
    ws["A8"] = 1.0
    ws["A9"] = 2.0**-49
    ws["A10"] = -1.0

    # Formulas that MUST snap to exact 0.0 (last numeric addition cancels)
    ws["B1"] = "=SUM(A1:A3)"
    ws["B2"] = "=SUM(A1,A2,A3)"
    ws["B3"] = "=(SUM(A1:A3))"
    ws["B4"] = "=SUM(A1:A3)+0"
    ws["B5"] = "=IF(SUM(A1:A3)=0,0,0.31)"
    ws["B6"] = "=SUM(0.1,0.2,-0.3)"
    ws["B7"] = "=SUM(A1:A4)"
    ws["B8"] = "=SUM(A5:A6)"
    ws["B9"] = "=AVERAGE(A1:A3)"
    ws["B10"] = "=AVERAGE(A1,A2,A3)"
    ws["B11"] = "=(AVERAGE(A1:A3))"
    ws["B12"] = "=IF(AVERAGE(A1:A3)=0,0,0.31)"
    ws["B13"] = "=AVERAGE(0.1,0.2,-0.3)"
    ws["B14"] = "=SUM(A1,A2,-0.3)"
    ws["B15"] = "=SUM((A1:A3))"

    # Formulas that MUST NOT snap (keep raw IEEE-754 residue)
    ws["C1"] = "=SUM(A1,A2,A3,0)"
    ws["C2"] = "=SUM(A1:A3,FALSE)"
    ws["C3"] = "=SUM(A1+A2+A3)"
    ws["C4"] = '=SUM(A1:A3,"0")'
    ws["C5"] = "=SUM(A1:A3,A7)"
    ws["C6"] = "=AVERAGE(A1:A3,A7)"
    ws["C7"] = "=SUM(A8:A10)"
    ws["C8"] = "=SUMPRODUCT(A1:A3)"
    ws["C9"] = '=SUMIF(A1:A3,"<>0")'
    ws["C10"] = '=SUMIFS(A1:A3,A1:A3,"<>0")'
    ws["C11"] = '=AVERAGEIF(A1:A3,"<>0")'
    ws["C12"] = "=SUM(0.1,0.2,-0.3,)"
    ws["C13"] = "=AVERAGE(A1:A3,FALSE)"
    ws["C14"] = '=AVERAGE(A1:A3,"0")'
    wb.save(path)

    snap_targets = [f"S!B{i}" for i in range(1, 16)]
    keep_targets = [f"S!C{i}" for i in range(1, 15)]
    all_targets = snap_targets + keep_targets

    residue = (0.1 + 0.2) - 0.3
    expected_exact: dict[str, object] = {
        "S!B1": 0.0,
        "S!B2": 0.0,
        "S!B3": 0.0,
        "S!B4": 0.0,
        "S!B5": 0,
        "S!B6": 0.0,
        "S!B7": 0.0,
        "S!B8": 0.0,
        "S!B9": 0.0,
        "S!B10": 0.0,
        "S!B11": 0.0,
        "S!B12": 0,
        "S!B13": 0.0,
        "S!B14": 0.0,
        "S!B15": 0.0,
        "S!C1": residue,
        "S!C2": residue,
        "S!C3": residue,
        "S!C4": residue,
        "S!C5": residue,
        "S!C6": residue / 4.0,
        "S!C7": 2.0**-49,
        "S!C8": residue,
        "S!C9": residue,
        "S!C10": residue,
        "S!C11": residue / 3.0,
        "S!C12": residue,
        "S!C13": residue / 4.0,
        "S!C14": residue / 4.0,
    }

    graph = create_dependency_graph(path, all_targets)
    with FormulaEvaluator(graph) as ev:
        eval_results = ev.evaluate(all_targets)
    for addr, want in expected_exact.items():
        assert eval_results[addr] == want, f"{addr}: evaluator {eval_results[addr]!r} != {want!r}"

    # Verify compiled-shape path agrees exactly
    graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev_shaped:
        shaped_results = ev_shaped.evaluate(all_targets)
    for addr, want in expected_exact.items():
        assert shaped_results[addr] == want, (
            f"{addr} (shaped): {shaped_results[addr]!r} != {want!r}"
        )

    # Verify inverted-tree export agrees EXACTLY
    doc = bindings_document(
        *(
            series_entry(
                f"in_{i}",
                f"S!A{i}",
                layout="scalar",
                direction="input",
                dtype="string" if i == 4 else "number",
            )
            for i in range(1, 11)
        ),
        *(
            series_entry(f"b{i}", f"S!B{i}", layout="scalar", direction="output")
            for i in range(1, 16)
        ),
        *(
            series_entry(f"c{i}", f"S!C{i}", layout="scalar", direction="output")
            for i in range(1, 15)
        ),
    )
    bindings = validate_bindings_document(doc)
    modules = generate_inverted_tree_modules(
        graph, series_bindings=bindings, bindings_workbook=path
    )
    pkg_name = "aggregate_zero_snap_parity_pkg"
    pkg = load_package(modules, tmp_path / "pkg", name=pkg_name)
    try:
        defaults = {
            "in_1": 0.1,
            "in_2": 0.2,
            "in_3": -0.3,
            "in_4": "note",
            "in_5": 33.33333333333332,
            "in_6": -33.333333333333336,
            "in_7": 0.0,
            "in_8": 1.0,
            "in_9": 2.0**-49,
            "in_10": -1.0,
        }
        for i in range(1, 16):
            got_b = invoke_public_compute(pkg, getattr(pkg, f"compute_b{i}"), defaults)
            assert got_b == expected_exact[f"S!B{i}"], f"export B{i}: {got_b!r}"
        for i in range(1, 15):
            got_c = invoke_public_compute(pkg, getattr(pkg, f"compute_c{i}"), defaults)
            assert got_c == expected_exact[f"S!C{i}"], f"export C{i}: {got_c!r}"
    finally:
        unload_package(pkg_name)


def test_aggregate_zero_snap_in_compiled_labels_module(tmp_path: Path) -> None:
    """Compiled labels.py matches evaluator on SUM/AVERAGE snapping and trailing-zero preservation."""
    formulas = {
        "B1": '=IF(SUM(A1:A3)=0,"r_sum_zero","r_sum_nz")',
        "C1": '=IF(SUM(A1,A2,A3)=0,"c_sum_zero","c_sum_nz")',
        "D1": '=IF(AVERAGE(A1,A2,A3)=0,"c_avg_zero","c_avg_nz")',
        "E1": '=IF(SUM(A1,A2,-0.3)=0,"mix_zero","mix_nz")',
        "F1": '=IF(SUM(A1,A2,A3,0)=0,"trail0_zero","trail0_nz")',
    }
    wb = write_workbook(
        tmp_path / "agg_snap_labels.xlsx",
        {
            "Inputs": {
                "A1": 0.1,
                "A2": 0.2,
                "A3": -0.3,
                **formulas,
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
                "B1": "r_sum_zero",
                "C1": "c_sum_zero",
                "D1": "c_avg_zero",
                "E1": "mix_zero",
                "F1": "trail0_nz",
            }
        },
    )
    bindings = bindings_document(
        series_entry("a1", "Inputs!A1", layout="scalar", direction="input"),
        series_entry("a2", "Inputs!A2", layout="scalar", direction="input"),
        series_entry("a3", "Inputs!A3", layout="scalar", direction="input"),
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
    labels_mod = _load_labels_pkg(tmp_path, "lbl_agg_snap", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["LBL"]

    addresses = [f"Inputs!{cell}" for cell in formulas]
    eval_graph = create_dependency_graph(wb, addresses, load_values=True)
    ev_res = FormulaEvaluator(eval_graph).evaluate(addresses)
    expected_keys = ("r_sum_zero", "c_sum_zero", "c_avg_zero", "mix_zero", "trail0_nz")
    assert tuple(ev_res[address] for address in addresses) == expected_keys
    assert labels_mod.evaluate_axes({"a1": 0.1, "a2": 0.2, "a3": -0.3}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", expected_keys, str)
