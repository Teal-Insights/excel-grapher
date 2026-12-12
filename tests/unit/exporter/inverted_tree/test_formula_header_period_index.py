"""A static period-index axis coexists cleanly with a dynamic calendar-year axis."""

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


def _assert_matches_evaluator(model: object, series: BoundSeries, graph: object) -> None:
    expected = FormulaEvaluator(graph).evaluate(list(series.cells))
    got = getattr(model, series.series_id)
    assert tuple(got.domain.axes[0].keys) == tuple(point["TIME_PERIOD"] for point in series.domain)
    for (_coord, value), cell in zip(got.items(), series.cells, strict=True):
        assert value == pytest.approx(expected[cell])


def test_period_index_reads_calendar_year_series_by_column(tmp_path: Path) -> None:
    """Static period-index keys (2, 3) stay static while calendar years shift."""
    cells_base: dict[str, object] = {
        "A1": 2024,
        "B1": "=A1+1",
        "C1": "=B1+1",
        "D1": "=C1+1",
        "A2": 0,
        "B2": 1,
        "C2": 2,
        "D2": 3,
        "A3": 10,
        "B3": 20,
        "C3": 30,
        "D3": 40,
        "C4": "=A3",
        "D4": "=B3",
    }
    path = write_workbook(
        tmp_path / "years.xlsx",
        {"Inputs": cells_base},
        cached_values={"Inputs": {"B1": 2025, "C1": 2026, "D1": 2027}},
    )
    document = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("amount", "Inputs!A3:D3", layout="series", direction="input", header_row=1),
        series_entry("picked", "Inputs!C4:D4", layout="series", direction="output", header_row=2),
    )
    pkg = load_package(generate_inverted(path, document), tmp_path, name="period_index_pick")
    catalog, _deps, graph = inverted_graph_parts(path, document)
    model = pkg.Model.from_workbook(path)
    _assert_matches_evaluator(model, catalog.get("picked"), graph)
    assert tuple(model.amount.domain.axes[0].keys) == (2024, 2025, 2026, 2027)
    assert tuple(model.picked.domain.axes[0].keys) == (2, 3)
    assert model.picked[(2,)] == pytest.approx(10)
    assert model.picked[(3,)] == pytest.approx(20)

    case_cells = {**cells_base, "A1": 2030}
    case = write_workbook(
        tmp_path / "shifted.xlsx",
        {"Inputs": case_cells},
        cached_values={"Inputs": {"B1": 2031, "C1": 2032, "D1": 2033}},
    )
    shifted_catalog, _deps, shifted_graph = inverted_graph_parts(case, document)
    shifted = pkg.Model.from_workbook(case)
    _assert_matches_evaluator(shifted, shifted_catalog.get("picked"), shifted_graph)
    assert tuple(shifted.amount.domain.axes[0].keys) == (2030, 2031, 2032, 2033)
    assert tuple(shifted.picked.domain.axes[0].keys) == (2, 3)
    assert shifted.picked[(2,)] == pytest.approx(10)
    assert shifted.picked[(3,)] == pytest.approx(20)


def test_period_index_sum_spans_calendar_years_in_the_same_columns(tmp_path: Path) -> None:
    """A SUM over calendar-year columns inside a static period-index output stays aligned."""
    cells_base: dict[str, object] = {
        "A1": 2024,
        "B1": "=A1+1",
        "C1": "=B1+1",
        "D1": "=C1+1",
        "A2": 0,
        "B2": 1,
        "C2": 2,
        "D2": 3,
        "A3": 10,
        "B3": 20,
        "C3": 30,
        "D3": 40,
        "C4": "=SUM(A3:C3)",
        "D4": "=SUM(B3:D3)",
    }
    path = write_workbook(
        tmp_path / "sum.xlsx",
        {"Inputs": cells_base},
        cached_values={"Inputs": {"B1": 2025, "C1": 2026, "D1": 2027}},
    )
    document = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("amount", "Inputs!A3:D3", layout="series", direction="input", header_row=1),
        series_entry("rolled", "Inputs!C4:D4", layout="series", direction="output", header_row=2),
    )
    pkg = load_package(generate_inverted(path, document), tmp_path, name="period_index_sum")
    shifted = pkg.Model.stage(first_year=2030).from_defaults()
    assert shifted.amount.domain.axes[0].keys == (2030, 2031, 2032, 2033)
    assert shifted.rolled.domain.axes[0].keys == (2, 3)
    assert shifted.rolled[(2,)] == pytest.approx(60)
    assert shifted.rolled[(3,)] == pytest.approx(90)
