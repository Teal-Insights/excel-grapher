"""Sibling and disjoint formula-header windows each evaluate their own header slice."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_grapher.evaluator import FormulaEvaluator
from excel_grapher.exporter.inverted_tree.catalog import BoundSeries
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    inverted_graph_parts,
    load_package,
    series_entry,
    write_workbook,
)


def _input(series_id: str, data_range: str) -> dict:
    return series_entry(series_id, data_range, layout="series", direction="input", header_row=2)


def _output(series_id: str, data_range: str, *, scalar: bool = False) -> dict:
    if scalar:
        return series_entry(series_id, data_range, direction="output")
    return series_entry(series_id, data_range, layout="series", direction="output", header_row=2)


def _assert_matches_evaluator(model: object, series: BoundSeries, graph: object) -> None:
    expected = FormulaEvaluator(graph).evaluate(list(series.cells))
    got = getattr(model, series.series_id)
    if series.single_valued:
        assert got == pytest.approx(expected[series.cells[0]])
        return
    assert tuple(got.domain.axes[0].keys) == tuple(point["TIME_PERIOD"] for point in series.domain)
    for (_coord, value), cell in zip(got.items(), series.cells, strict=True):
        assert value == pytest.approx(expected[cell])


def test_sibling_windows_evaluate_their_own_header_cells(tmp_path: Path) -> None:
    """`early`, `late`, and `span` each shift cleanly from Stage-1 `first_year`."""

    def write_case(path: Path, first_year: int) -> Path:
        return write_workbook(
            path,
            {
                "Inputs": {
                    "A1": first_year,
                    "A2": "=A1",
                    "B2": "=A2+1",
                    "C2": "=B2+1",
                    "D2": "=C2+1",
                    "A3": 1,
                    "B3": 2,
                    "C3": 3,
                    "D3": 4,
                    "A4": 10,
                    "B4": 20,
                    "C5": 30,
                    "D5": 40,
                    "E3": "=A3+B3+C3+D3",
                    "E4": "=A4+B4",
                    "A6": "=A4",
                    "B6": "=B4",
                    "C6": "=C5",
                    "D6": "=D5",
                }
            },
            cached_values={
                "Inputs": {
                    "A2": first_year,
                    "B2": first_year + 1,
                    "C2": first_year + 2,
                    "D2": first_year + 3,
                }
            },
        )

    template = write_case(tmp_path / "years.xlsx", 2024)
    document = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        _input("span", "Inputs!A3:D3"),
        _input("early", "Inputs!A4:B4"),
        _input("late", "Inputs!C5:D5"),
        _output("total", "Inputs!E3", scalar=True),
        _output("early_total", "Inputs!E4", scalar=True),
        _output("window", "Inputs!A6:D6"),
    )
    pkg = load_package(generate_inverted(template, document), tmp_path, name="sibling_headers")
    catalog, _deps, graph = inverted_graph_parts(template, document)
    model = pkg.Model.from_workbook(template)
    for series_id in ("total", "early_total", "window"):
        _assert_matches_evaluator(model, catalog.get(series_id), graph)
    assert tuple(model.span.domain.axes[0].keys) == (2024, 2025, 2026, 2027)
    assert tuple(model.early.domain.axes[0].keys) == (2024, 2025)
    assert tuple(model.late.domain.axes[0].keys) == (2026, 2027)
    assert dict(model.cells("early")) == {(2024,): "Inputs!A4", (2025,): "Inputs!B4"}
    assert dict(model.cells("late")) == {(2026,): "Inputs!C5", (2027,): "Inputs!D5"}

    case = write_case(tmp_path / "case.xlsx", 2030)
    shifted_catalog, _deps, shifted_graph = inverted_graph_parts(case, document)
    shifted = pkg.Model.from_workbook(case)
    for series_id in ("total", "early_total", "window"):
        _assert_matches_evaluator(shifted, shifted_catalog.get(series_id), shifted_graph)
    assert tuple(shifted.early.domain.axes[0].keys) == (2030, 2031)
    assert tuple(shifted.late.domain.axes[0].keys) == (2032, 2033)
    assert tuple(shifted.window.domain.axes[0].keys) == (2030, 2031, 2032, 2033)
    assert dict(shifted.cells("early")) == {(2030,): "Inputs!A4", (2031,): "Inputs!B4"}
    assert dict(shifted.cells("window")) == {
        (2030,): "Inputs!A6",
        (2031,): "Inputs!B6",
        (2032,): "Inputs!C6",
        (2033,): "Inputs!D6",
    }


def test_disjoint_formula_header_windows_with_no_covering_span(tmp_path: Path) -> None:
    """Two non-nesting windows (`early` and `late`) without a covering `span` both shift."""

    def write_case(path: Path, first_year: int) -> Path:
        return write_workbook(
            path,
            {
                "Inputs": {
                    "A1": first_year,
                    "A2": "=A1",
                    "B2": "=A2+1",
                    "C2": "=B2+1",
                    "D2": "=C2+1",
                    "A4": 10,
                    "B4": 20,
                    "C5": 30,
                    "D5": 40,
                    "A6": "=A4",
                    "B6": "=B4",
                    "C6": "=C5",
                    "D6": "=D5",
                }
            },
            cached_values={
                "Inputs": {
                    "A2": first_year,
                    "B2": first_year + 1,
                    "C2": first_year + 2,
                    "D2": first_year + 3,
                }
            },
        )

    template = write_case(tmp_path / "disjoint.xlsx", 2024)
    document = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        _input("early", "Inputs!A4:B4"),
        _input("late", "Inputs!C5:D5"),
        _output("window", "Inputs!A6:D6"),
    )
    pkg = load_package(generate_inverted(template, document), tmp_path, name="disjoint_headers")
    shifted = pkg.Model.stage(first_year=2030).from_defaults()
    assert shifted.early.domain.axes[0].keys == (2030, 2031)
    assert shifted.late.domain.axes[0].keys == (2032, 2033)
    assert shifted.window.domain.axes[0].keys == (2030, 2031, 2032, 2033)
    assert [v for _c, v in shifted.window.items()] == pytest.approx([10, 20, 30, 40])
