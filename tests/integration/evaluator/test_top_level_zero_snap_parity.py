"""Top-level +/- floating-point zero snapping (Excel KB 78113): evaluator ↔ export parity.

Live Excel parity lives in ``test_top_level_zero_snap_excel_parity.py`` (slow,
run-if-available).
"""

from __future__ import annotations

from pathlib import Path

import fastpyxl
import pytest

from excel_grapher import DependencyGraph, FormulaEvaluator, Node, create_dependency_graph
from excel_grapher.core.address_keys import parse_address
from excel_grapher.exporter.inverted_tree import generate_inverted_tree_modules
from excel_grapher.grapher.formula_shapes import warm_formula_shapes
from excel_grapher.series_bindings import validate_bindings_document
from tests.integration.utils.parity_harness import evaluate_targets
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    invoke_public_compute,
    load_package,
    series_entry,
    unload_package,
)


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


def test_top_level_zero_snap_issue_1147_workbook_reproduction(tmp_path: Path) -> None:
    """Reproduce issue #1147 with a real workbook, both AST and compiled-shape paths."""
    path = tmp_path / "residue.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = 0.1
    ws["A2"] = 0.2
    ws["A3"] = 0.3
    ws["A4"] = 33.33333333333332
    ws["A5"] = 33.333333333333336
    ws["B1"] = "=A1+A2-A3"
    ws["B2"] = "=(A1+A2-A3)"
    ws["B3"] = "=A4-A5"
    ws["B4"] = "=IF(B3=0, 0, 0.31)"
    wb.save(path)

    targets = ["S!B1", "S!B2", "S!B3", "S!B4"]
    graph = create_dependency_graph(path, targets)

    with FormulaEvaluator(graph) as ev:
        assert ev.evaluate("S!B1") == 0.0
        assert ev.evaluate("S!B2") == 5.551115123125783e-17
        assert ev.evaluate("S!B3") == 0.0
        assert ev.evaluate("S!B4") == 0

    graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev_shaped:
        assert ev_shaped.evaluate("S!B1") == 0.0
        assert ev_shaped.evaluate("S!B2") == 5.551115123125783e-17
        assert ev_shaped.evaluate("S!B3") == 0.0
        assert ev_shaped.evaluate("S!B4") == 0


def test_top_level_zero_snap_evaluator_and_export_exact_parity(tmp_path: Path) -> None:
    """Assert exact 0.0 vs raw residue agreement across evaluator, shapes, and inverted-tree export."""
    path = tmp_path / "kb78113.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "S"
    ws["A1"] = 0.1
    ws["A2"] = 0.2
    ws["A3"] = 0.3
    ws["A4"] = 33.33333333333332
    ws["A5"] = 33.333333333333336

    # Formulas that MUST snap to exact 0.0
    ws["B1"] = "=A1+A2-A3"
    ws["B2"] = "=(A1+A2)-A3"
    ws["B3"] = "=A1+(A2-A3)"
    ws["B4"] = "=+A1+A2-A3"
    ws["B5"] = "=A4-A5"
    ws["B6"] = "=-A4+A5"
    ws["B7"] = "=1.333+1.225-1.333-1.225"
    ws["B8"] = "=0.5-0.4-0.1"
    ws["B9"] = "=IF(B5=0, 0, 0.31)"

    # Formulas that MUST NOT snap (keep raw IEEE-754 residue)
    ws["C1"] = "=(A1+A2-A3)"
    ws["C2"] = "=((A1+A2-A3))"
    ws["C3"] = "=+(A1+A2-A3)"
    ws["C4"] = "=-(A1+A2-A3)"
    ws["C5"] = "=1*(A1+A2-A3)"
    ws["C6"] = "=A1+A2-A3+0"
    ws["C7"] = "=IF(TRUE, A1+A2-A3, 0)"
    ws["C8"] = "=A1+A2-A3=0"
    ws["C9"] = "=1+2^-49-1"
    wb.save(path)

    snap_targets = [f"S!B{i}" for i in range(1, 10)]
    keep_targets = [f"S!C{i}" for i in range(1, 10)]
    all_targets = snap_targets + keep_targets

    graph = create_dependency_graph(path, all_targets)
    with FormulaEvaluator(graph) as ev:
        eval_results = ev.evaluate(all_targets)

    expected_exact: dict[str, object] = {
        "S!B1": 0.0,
        "S!B2": 0.0,
        "S!B3": 0.0,
        "S!B4": 0.0,
        "S!B5": 0.0,
        "S!B6": 0.0,
        "S!B7": 0.0,
        "S!B8": 0.0,
        "S!B9": 0,
        "S!C1": 5.551115123125783e-17,
        "S!C2": 5.551115123125783e-17,
        "S!C3": 5.551115123125783e-17,
        "S!C4": -5.551115123125783e-17,
        "S!C5": 5.551115123125783e-17,
        "S!C6": 5.551115123125783e-17,
        "S!C7": 5.551115123125783e-17,
        "S!C8": False,
        "S!C9": 2.0**-49,
    }
    for addr, want in expected_exact.items():
        got = eval_results[addr]
        assert got == want, f"{addr}: evaluator {got!r} != {want!r}"

    # Verify compiled-shape path agrees exactly
    graph.formula_shapes = warm_formula_shapes(graph)
    with FormulaEvaluator(graph) as ev_shaped:
        shaped_results = ev_shaped.evaluate(all_targets)
    for addr, want in expected_exact.items():
        assert shaped_results[addr] == want, (
            f"{addr} (shaped): {shaped_results[addr]!r} != {want!r}"
        )

    # Verify inverted-tree export agrees EXACTLY (not merely pytest.approx)
    doc = bindings_document(
        *(
            series_entry(f"in_{i}", f"S!A{i}", layout="scalar", direction="input")
            for i in range(1, 6)
        ),
        *(
            series_entry(f"b{i}", f"S!B{i}", layout="scalar", direction="output")
            for i in range(1, 10)
        ),
        *(
            series_entry(
                f"c{i}",
                f"S!C{i}",
                layout="scalar",
                direction="output",
                dtype="bool" if i == 8 else "number",
            )
            for i in range(1, 10)
        ),
    )
    bindings = validate_bindings_document(doc)
    modules = generate_inverted_tree_modules(
        graph, series_bindings=bindings, bindings_workbook=path
    )
    pkg_name = "kb78113_exact_parity"
    pkg = load_package(modules, tmp_path / "pkg", name=pkg_name)
    try:
        defaults = {
            "in_1": 0.1,
            "in_2": 0.2,
            "in_3": 0.3,
            "in_4": 33.33333333333332,
            "in_5": 33.333333333333336,
        }
        for i in range(1, 10):
            got_b = invoke_public_compute(pkg, getattr(pkg, f"compute_b{i}"), defaults)
            assert got_b == expected_exact[f"S!B{i}"], f"export B{i}: {got_b!r}"
            got_c = invoke_public_compute(pkg, getattr(pkg, f"compute_c{i}"), defaults)
            assert got_c == expected_exact[f"S!C{i}"], f"export C{i}: {got_c!r}"
    finally:
        unload_package(pkg_name)


def test_top_level_zero_snap_parity_harness_synthetic_graph() -> None:
    graph = _make_graph(
        _make_node("S!A1", None, 0.1),
        _make_node("S!A2", None, 0.2),
        _make_node("S!A3", None, 0.3),
        _make_node("S!B1", "=S!A1+S!A2-S!A3", None),
        _make_node("S!B2", "=(S!A1+S!A2-S!A3)", None),
        _make_node("S!B3", "=IF(S!B1=0, 1, 0)", None),
        _make_node("S!B4", "=IF(S!B2=0, 1, 0)", None),
    )

    results = evaluate_targets(graph, ["S!B1", "S!B2", "S!B3", "S!B4"])
    assert results["S!B1"] == 0.0
    assert results["S!B2"] == pytest.approx(5.551115123125783e-17, rel=0, abs=0)
    assert results["S!B3"] == 1
    assert results["S!B4"] == 0
