"""AVERAGEA semantics and KB 78113 zero snapping: evaluator ↔ export ↔ labels parity.

Live Excel parity lives in ``test_averagea_excel_parity.py`` (slow,
run-if-available).
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import fastpyxl

from excel_grapher import DependencyGraph, FormulaEvaluator, Node, create_dependency_graph
from excel_grapher.core.address_keys import parse_address
from excel_grapher.evaluator.types import XlError
from excel_grapher.exporter.inverted_tree import generate_inverted_tree_modules
from excel_grapher.exporter.inverted_tree.labels import emit_labels_module
from excel_grapher.grapher.formula_shapes import warm_formula_shapes
from excel_grapher.series_bindings import validate_bindings_document
from tests.integration.utils.parity_harness import evaluate_targets
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    invoke_public_compute,
    load_package,
    series_entry,
    unload_package,
    write_workbook,
)
from tests.unit.exporter.inverted_tree.test_labels import _build_plan, _load_labels_pkg


def _make_node(address: str, formula: str | None, value: object) -> Node:
    sheet, coord = parse_address(address)
    col = "".join(c for c in coord if c.isalpha())
    row = int("".join(c for c in coord if c.isdigit()))
    return Node(
        sheet=sheet,
        column=col,
        row=row,
        formula=formula,
        normalized_formula=formula,
        value=value,
        is_leaf=formula is None,
    )


def _make_graph(*nodes: Node) -> DependencyGraph:
    graph = DependencyGraph()
    for node in nodes:
        graph.add_node(node)
    return graph


def test_averagea_reference_and_direct_args_parity() -> None:
    """Evaluator and inverted-tree export agree on AVERAGEA ref vs direct semantics."""
    # Numeric text, empty text, and booleans come from formulas so typed export
    # inputs do not coerce literal leaves before AVERAGEA sees them.
    leaves = (
        _make_node("S!A1", None, 4.0),
        _make_node("S!A2", '="1"&"00"', None),
        _make_node("S!A3", "=1=1", None),
        _make_node("S!A4", "=1=2", None),
        _make_node("S!A5", None, -2.0),
        _make_node("S!A6", None, None),
        _make_node("S!A7", None, "text"),
        _make_node("S!A8", '=""', None),
        _make_node("S!A9", None, 10.0),
        _make_node("S!A10", "=NA()", None),
    )
    formulas = (
        _make_node("S!C1", "=AVERAGEA(S!A1:S!A9)", None),
        _make_node("S!C2", "=AVERAGEA(S!A2)", None),
        _make_node("S!C3", "=AVERAGEA(S!A3)", None),
        _make_node("S!C4", "=AVERAGEA(S!A4)", None),
        _make_node("S!C5", "=AVERAGEA(S!A6)", None),
        _make_node("S!C6", "=AVERAGEA(S!A7)", None),
        _make_node("S!C7", "=AVERAGEA(S!A8)", None),
        _make_node("S!C8", "=AVERAGEA(S!A2,S!A3)", None),
        _make_node("S!C9", "=AVERAGEA(S!A6,S!A1)", None),
        _make_node("S!C10", "=AVERAGEA(S!A6:S!A6)", None),
        _make_node("S!C11", "=AVERAGEA(S!A1:S!A10)", None),
        _make_node("S!C12", '=AVERAGEA(4,"100",TRUE)', None),
        _make_node("S!C13", "=AVERAGEA(4,FALSE)", None),
        _make_node("S!C14", '=AVERAGEA(1,"x")', None),
        _make_node("S!C15", '=AVERAGEA(1,"")', None),
        _make_node("S!C16", "=AVERAGEA(1,,3)", None),
        _make_node("S!C17", "=AVERAGEA(1,3,)", None),
    )
    targets = [f"S!C{i}" for i in range(1, 18)]
    graph = _make_graph(*leaves, *formulas)

    expected: dict[str, object] = {
        "S!C1": 1.625,
        "S!C2": 0.0,
        "S!C3": 1.0,
        "S!C4": 0.0,
        "S!C5": XlError.DIV,
        "S!C6": 0.0,
        "S!C7": 0.0,
        "S!C8": 0.5,
        "S!C9": 4.0,
        "S!C10": XlError.DIV,
        "S!C11": XlError.NA,
        "S!C12": 35.0,
        "S!C13": 2.0,
        "S!C14": XlError.VALUE,
        "S!C15": XlError.VALUE,
        "S!C16": 4.0 / 3.0,
        "S!C17": 4.0 / 3.0,
    }

    results = evaluate_targets(graph, targets)
    for addr, want in expected.items():
        assert results[addr] == want, f"{addr}: {results[addr]!r} != {want!r}"

    # Verify compiled-shape path agrees
    graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev_shaped:
        shaped = ev_shaped.evaluate(targets)
    for addr, want in expected.items():
        assert shaped[addr] == want, f"{addr} (shaped): {shaped[addr]!r} != {want!r}"


def test_averagea_zero_snap_evaluator_shapes_and_export_exact_parity(tmp_path: Path) -> None:
    """Assert exact 0.0 vs raw residue for AVERAGEA across evaluator, shapes, and export."""
    path = tmp_path / "averagea_zero_snap.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = 0.1
    ws["A2"] = 0.2
    ws["A3"] = -0.3
    ws["A4"] = "note"
    ws["A5"] = 0.0
    ws["A6"] = 1.0
    ws["A7"] = 2.0**-49
    ws["A8"] = -1.0
    ws["A9"] = -1.3
    ws["A10"] = "=1=1"
    ws["A11"] = "=1=2"
    ws["A12"] = '=""'

    # Formulas that MUST snap to exact 0.0
    ws["B1"] = "=AVERAGEA(A1:A3)"
    ws["B2"] = "=AVERAGEA(A1,A2,A3)"
    ws["B3"] = "=(AVERAGEA(A1:A3))"
    ws["B4"] = "=IF(AVERAGEA(A1:A3)=0,0,0.31)"
    ws["B5"] = "=AVERAGEA(0.1,0.2,-0.3)"
    ws["B6"] = "=AVERAGEA(A1:A4)"
    ws["B7"] = "=AVERAGEA(A1:A3,A4)"
    ws["B8"] = "=AVERAGEA(A1:A3,A11)"
    ws["B9"] = "=AVERAGEA(A1:A3,A12)"
    ws["B10"] = "=AVERAGEA(A1,A2,A10,A9)"
    ws["B11"] = "=AVERAGEA(A1,A2,A9,A10)"
    ws["B12"] = "=AVERAGEA(0.1,0.2,TRUE,-1.3)"
    ws["B13"] = "=AVERAGEA(A1,A2,-0.3)"
    ws["B14"] = "=AVERAGEA((A1:A3))"

    # Formulas that MUST NOT snap (keep raw IEEE-754 residue)
    ws["C1"] = "=AVERAGEA(A1:A3,A5)"
    ws["C2"] = "=AVERAGEA(A1:A3,0)"
    ws["C3"] = "=AVERAGEA(A1:A3,FALSE)"
    ws["C4"] = '=AVERAGEA(A1:A3,"0")'
    ws["C5"] = "=AVERAGEA(0.1,0.2,-0.3,)"
    ws["C6"] = "=AVERAGEA(A1+A2+A3)"
    ws["C7"] = "=AVERAGEA(A6:A8)"
    wb.save(path)

    snap_targets = [f"S!B{i}" for i in range(1, 15)]
    keep_targets = [f"S!C{i}" for i in range(1, 8)]
    all_targets = snap_targets + keep_targets

    residue = (0.1 + 0.2) - 0.3
    expected_exact: dict[str, object] = {
        "S!B1": 0.0,
        "S!B2": 0.0,
        "S!B3": 0.0,
        "S!B4": 0,
        "S!B5": 0.0,
        "S!B6": 0.0,
        "S!B7": 0.0,
        "S!B8": 0.0,
        "S!B9": 0.0,
        "S!B10": 0.0,
        "S!B11": 0.0,
        "S!B12": 0.0,
        "S!B13": 0.0,
        "S!B14": 0.0,
        "S!C1": residue / 4.0,
        "S!C2": residue / 4.0,
        "S!C3": residue / 4.0,
        "S!C4": residue / 4.0,
        "S!C5": residue / 4.0,
        "S!C6": residue,
        "S!C7": (2.0**-49) / 3.0,
    }

    graph = create_dependency_graph(path, all_targets)
    with FormulaEvaluator(graph) as ev:
        eval_results = ev.evaluate(all_targets)
    for addr, want in expected_exact.items():
        assert eval_results[addr] == want, f"{addr}: evaluator {eval_results[addr]!r} != {want!r}"

    graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev_shaped:
        shaped_results = ev_shaped.evaluate(all_targets)
    for addr, want in expected_exact.items():
        assert shaped_results[addr] == want, (
            f"{addr} (shaped): {shaped_results[addr]!r} != {want!r}"
        )

    doc = bindings_document(
        *(
            series_entry(
                f"in_{i}",
                f"S!A{i}",
                layout="scalar",
                direction="input",
                dtype="string" if i == 4 else "number",
            )
            for i in range(1, 10)
        ),
        series_entry("flag_true", "S!A10", layout="scalar", direction="internal", dtype="bool"),
        series_entry("flag_false", "S!A11", layout="scalar", direction="internal", dtype="bool"),
        series_entry("empty_txt", "S!A12", layout="scalar", direction="internal", dtype="string"),
        *(
            series_entry(f"b{i}", f"S!B{i}", layout="scalar", direction="output")
            for i in range(1, 15)
        ),
        *(
            series_entry(f"c{i}", f"S!C{i}", layout="scalar", direction="output")
            for i in range(1, 8)
        ),
    )
    bindings = validate_bindings_document(doc)
    modules = generate_inverted_tree_modules(
        graph, series_bindings=bindings, bindings_workbook=path
    )
    pkg_name = "averagea_zero_snap_parity_pkg"
    pkg = load_package(modules, tmp_path / "pkg", name=pkg_name)
    try:
        defaults = {
            "in_1": 0.1,
            "in_2": 0.2,
            "in_3": -0.3,
            "in_4": "note",
            "in_5": 0.0,
            "in_6": 1.0,
            "in_7": 2.0**-49,
            "in_8": -1.0,
            "in_9": -1.3,
        }
        for i in range(1, 15):
            got_b = invoke_public_compute(pkg, getattr(pkg, f"compute_b{i}"), defaults)
            assert got_b == expected_exact[f"S!B{i}"], f"export B{i}: {got_b!r}"
        for i in range(1, 8):
            got_c = invoke_public_compute(pkg, getattr(pkg, f"compute_c{i}"), defaults)
            assert got_c == expected_exact[f"S!C{i}"], f"export C{i}: {got_c!r}"
    finally:
        unload_package(pkg_name)


def test_averagea_in_compiled_labels_module(tmp_path: Path) -> None:
    """Compiled labels.py matches evaluator on AVERAGEA single-cell refs and snapping."""
    formulas = {
        "B1": '=IF(AVERAGEA(A1:A3)=0,"r_zero","r_nz")',
        "C1": '=IF(AVERAGEA(A1,A2,A3)=0,"c_zero","c_nz")',
        "D1": '=IF(AVERAGEA(A1,A2,A3,A4)=0,"txt_zero","txt_nz")',
        "E1": '=IF(AVERAGEA(A1,A2,A3,0)=0,"trail0_zero","trail0_nz")',
        "F1": '="ref_"&AVERAGEA(A4,A5)',
    }
    wb = write_workbook(
        tmp_path / "averagea_labels.xlsx",
        {
            "Inputs": {
                "A1": 0.1,
                "A2": 0.2,
                "A3": -0.3,
                "A4": "100",
                "A5": True,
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
                "B1": "r_zero",
                "C1": "c_zero",
                "D1": "txt_zero",
                "E1": "trail0_nz",
                "F1": "ref_0.5",
            }
        },
    )
    bindings = bindings_document(
        series_entry("a1", "Inputs!A1", layout="scalar", direction="input"),
        series_entry("a2", "Inputs!A2", layout="scalar", direction="input"),
        series_entry("a3", "Inputs!A3", layout="scalar", direction="input"),
        series_entry("a4", "Inputs!A4", layout="scalar", direction="input", dtype="string"),
        series_entry("a5", "Inputs!A5", layout="scalar", direction="input", dtype="bool"),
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
    labels_mod = _load_labels_pkg(tmp_path, "lbl_averagea", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["LBL"]

    addresses = [f"Inputs!{cell}" for cell in formulas]
    eval_graph = create_dependency_graph(wb, addresses, load_values=True)
    ev_res = FormulaEvaluator(eval_graph).evaluate(addresses)
    expected_keys = ("r_zero", "c_zero", "txt_zero", "trail0_nz", "ref_0.5")
    assert tuple(ev_res[address] for address in addresses) == expected_keys
    assert labels_mod.evaluate_axes(
        {"a1": 0.1, "a2": 0.2, "a3": -0.3, "a4": "100", "a5": True}, (axis_id,)
    )[axis_id] == labels_mod.Axis("LBL", expected_keys, str)


def test_averagea_date_cells_in_ranges_evaluator_shapes_export_and_labels_parity(
    tmp_path: Path,
) -> None:
    """Date cells stored as `datetime` count as Excel serials inside AVERAGEA ranges."""
    path = tmp_path / "averagea_dates.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = datetime(2028, 8, 15)  # Excel serial 46980
    ws["A2"] = 1
    ws["A3"] = "note"
    # A4 left blank intentionally.

    ws["B1"] = "=AVERAGEA(A1:A2)"
    ws["B2"] = "=AVERAGEA(A1)"
    ws["B3"] = "=AVERAGEA(A1,1)"
    ws["B4"] = "=AVERAGEA(A1:A4)"
    wb.save(path)

    targets = ["S!B1", "S!B2", "S!B3", "S!B4"]
    expected = {
        "S!B1": 23490.5,
        "S!B2": 46980.0,
        "S!B3": 23490.5,
        "S!B4": (46980.0 + 1.0) / 3.0,
    }

    graph = create_dependency_graph(path, targets)
    with FormulaEvaluator(graph) as ev:
        eval_results = ev.evaluate(targets)
    for addr, want in expected.items():
        assert eval_results[addr] == want, f"{addr}: evaluator {eval_results[addr]!r} != {want!r}"

    graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev_shaped:
        shaped = ev_shaped.evaluate(targets)
    for addr, want in expected.items():
        assert shaped[addr] == want, f"{addr} (shaped): {shaped[addr]!r} != {want!r}"

    doc = bindings_document(
        series_entry("as_of", "S!A1", layout="scalar", direction="input", dtype="datetime"),
        series_entry("num", "S!A2", layout="scalar", direction="input", dtype="number"),
        series_entry("txt", "S!A3", layout="scalar", direction="input", dtype="string"),
        series_entry("blank_cell", "S!A4", layout="scalar", direction="input", dtype="number"),
        series_entry("b1", "S!B1", layout="scalar", direction="output"),
        series_entry("b2", "S!B2", layout="scalar", direction="output"),
        series_entry("b3", "S!B3", layout="scalar", direction="output"),
        series_entry("b4", "S!B4", layout="scalar", direction="output"),
    )
    bindings = validate_bindings_document(doc)
    modules = generate_inverted_tree_modules(
        graph, series_bindings=bindings, bindings_workbook=path
    )
    pkg_name = "averagea_dates_parity_pkg"
    pkg = load_package(modules, tmp_path / "pkg_dates", name=pkg_name)
    try:
        defaults = {
            "as_of": datetime(2028, 8, 15),
            "num": 1.0,
            "txt": "note",
            "blank_cell": None,
        }
        for i in range(1, 5):
            got = invoke_public_compute(pkg, getattr(pkg, f"compute_b{i}"), defaults)
            assert got == expected[f"S!B{i}"], f"export B{i}: {got!r}"
    finally:
        unload_package(pkg_name)

    # Also verify compiled labels.py with a datetime input cell reference.
    label_formulas = {
        "B1": '="d1_"&AVERAGEA(A1)',
        "C1": '="d2_"&AVERAGEA(A1:A2)',
        "D1": '="d3_"&AVERAGEA(A1,1)',
    }
    label_wb = write_workbook(
        tmp_path / "averagea_dates_labels.xlsx",
        {
            "Inputs": {
                "A1": datetime(2028, 8, 15),
                "A2": 1.0,
                **label_formulas,
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
            },
            "Outputs": {"A1": "=SUM(Inputs!B2:D2)"},
        },
        cached_values={
            "Inputs": {
                "B1": "d1_46980",
                "C1": "d2_23490.5",
                "D1": "d3_23490.5",
            }
        },
    )
    label_doc = bindings_document(
        series_entry("as_of", "Inputs!A1", layout="scalar", direction="input", dtype="datetime"),
        series_entry("num", "Inputs!A2", layout="scalar", direction="input"),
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
    label_doc["concept_scheme"]["concepts"].append({"id": "LBL", "dtype": "string"})
    catalog, _deps, _graph, plan = _build_plan(label_wb, label_doc, targets=["Outputs!A1"])
    labels_mod = _load_labels_pkg(tmp_path, "lbl_averagea_dates", emit_labels_module(plan, catalog))
    axis_id = plan.series["vals"].dynamic_axes["LBL"]
    expected_labels = ("d1_46980", "d2_23490.5", "d3_23490.5")
    assert labels_mod.evaluate_axes({"as_of": datetime(2028, 8, 15), "num": 1.0}, (axis_id,))[
        axis_id
    ] == labels_mod.Axis("LBL", expected_labels, str)
