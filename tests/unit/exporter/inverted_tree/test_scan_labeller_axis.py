"""Mutually recursive scans and hoisted views over distinct dynamic formula-header windows."""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    load_package,
    series_entry,
    write_workbook,
)


def test_scan_formulas_keep_distinct_formula_header_axes_static_internally(tmp_path: Path) -> None:
    """Two distinct dynamic windows in one mutually recursive scan shift independently."""
    path = write_workbook(
        tmp_path / "shared_axis.xlsx",
        {
            "Data": {
                "A1": 2017,
                "B1": "=A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "E1": 2019,
                "F1": "=E1",
                "G1": "=F1+1",
                "H1": "=G1+1",
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
                "F2": 4.0,
                "G2": 5.0,
                "H2": 6.0,
                "B4": "=10",
                "C4": "=G5",
                "D4": "=30",
                "F5": "=C4",
                "G5": "=40",
                "H5": "=B4",
            }
        },
        cached_values={
            "Data": {"B1": 2017, "C1": 2018, "D1": 2019, "F1": 2019, "G1": 2020, "H1": 2021}
        },
    )
    document = bindings_document(
        series_entry("first_early", "Data!A1", direction="input", dtype="int"),
        series_entry("first_late", "Data!E1", direction="input", dtype="int"),
        series_entry("early", "Data!B2:D2", layout="series", direction="input", header_row=1),
        series_entry("late", "Data!F2:H2", layout="series", direction="input", header_row=1),
        series_entry("alpha", "Data!B4:D4", layout="series", direction="output", header_row=1),
        series_entry("beta", "Data!F5:H5", layout="series", direction="output", header_row=1),
        schema_version="1.22.0",
    )
    modules = generate_inverted(path, document)
    assert "_ax_" not in modules["internals.py"]

    pkg = load_package(modules, tmp_path, name="shared_axis")
    model = pkg.Model.stage(first_early=2025, first_late=2030).from_defaults()
    assert tuple(model.alpha.domain.axes[0].keys) == (2025, 2026, 2027)
    assert tuple(model.beta.domain.axes[0].keys) == (2030, 2031, 2032)
    assert [v for _c, v in model.alpha.items()] == pytest.approx([10.0, 40.0, 30.0])
    assert [v for _c, v in model.beta.items()] == pytest.approx([40.0, 40.0, 10.0])


def test_hoisted_view_over_dynamic_formula_header_input(tmp_path: Path) -> None:
    """A SUM range over a dynamic input evaluates cleanly on shifted Stage-1 keys."""
    path = write_workbook(
        tmp_path / "sum_window.xlsx",
        {
            "Data": {
                "A1": 2017,
                "B1": "=A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
                "B4": "=SUM(B2:D2)",
                "C4": "=SUM(B2:D2)+1",
                "D4": "=C4",
            }
        },
        cached_values={"Data": {"B1": 2017, "C1": 2018, "D1": 2019}},
    )
    document = bindings_document(
        series_entry("first_year", "Data!A1", direction="input", dtype="int"),
        series_entry("early", "Data!B2:D2", layout="series", direction="input", header_row=1),
        series_entry("out", "Data!B4:D4", layout="series", direction="output", header_row=1),
        schema_version="1.22.0",
    )
    pkg = load_package(generate_inverted(path, document), tmp_path, name="sum_window")
    shifted = pkg.Model.stage(first_year=2030).from_defaults()
    assert tuple(shifted.out.domain.axes[0].keys) == (2030, 2031, 2032)
    assert [v for _c, v in shifted.out.items()] == pytest.approx([6.0, 7.0, 7.0])


def test_deferred_scalar_in_scan_with_sparse_dynamic_input(tmp_path: Path) -> None:
    """A scalar + dynamic series in one scan with an excluded column shifts cleanly."""
    path = write_workbook(
        tmp_path / "deferred_scalar.xlsx",
        {
            "Engine": {
                "Z1": 2024,
                "A1": "=$Z$1",
                "B1": "=A1+1",
                "C1": "=B1+1",
                "A2": 1.0,
                "C2": 3.0,
                "D2": "=SUM(A2:C2)+A3",
                "A3": "=10",
                "B3": "=A3+1",
                "C3": "=D2",
            }
        },
        cached_values={"Engine": {"A1": 2024, "B1": 2025, "C1": 2026}},
    )
    odd = series_entry(
        "odd_years", "Engine!A2:C2", layout="series", direction="input", header_row=1
    )
    odd["exclude_columns"] = ["B"]
    document = bindings_document(
        series_entry("first_year", "Engine!Z1", direction="input", dtype="int"),
        odd,
        series_entry("total", "Engine!D2", direction="output", dtype="float"),
        series_entry("path", "Engine!A3:C3", layout="series", direction="output", header_row=1),
        schema_version="1.22.0",
    )
    pkg = load_package(
        generate_inverted(path, document, blank_ranges=["Engine!B2"]),
        tmp_path,
        name="deferred_scalar_axis",
    )
    model = pkg.Model.stage(first_year=2030).from_defaults()
    assert model.total == pytest.approx(14.0)
    assert model.path.domain.axes[0].keys == (2030, 2031, 2032)
    assert [v for _c, v in model.path.items()] == pytest.approx([10.0, 11.0, 14.0])
