"""Staged runtime axis labels compiled from worksheet formula header cells."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from excel_grapher.evaluator import FormulaEvaluator
from excel_grapher.exporter.inverted_tree.errors import InvertedTreeExportError
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    call_compute,
    generate_inverted,
    inverted_graph_parts,
    load_package,
    named_input_kwargs,
    series_entry,
    write_workbook,
)
from tests.unit.exporter.inverted_tree.test_shape_a10_other_series_lag import (
    _lag_bindings,
    _lag_workbook,
)


def _labelled_workbook(tmp_path: Path, *, first: int = 2024, shock_year: int = 2025) -> Path:
    years = (first, first + 1, first + 2)
    return write_workbook(
        tmp_path / f"labelled_{first}_{shock_year}.xlsx",
        {
            "Inputs": {
                "A1": first,
                "B1": shock_year,
                "A2": "=$A$1",
                "B2": "=A2+1",
                "C2": "=B2+1",
                "A3": 3.5,
                "B3": 4.0,
                "C3": 4.5,
            },
            "Engine": {
                "A1": "=Inputs!A1",
                "B1": "=A1+1",
                "C1": "=B1+1",
                "A2": "=Inputs!A3",
                "B2": "=A2+1",
                "C2": "=B2+1",
                "A3": "=IF(A1>=Inputs!B1,1,0)",
                "B3": "=IF(B1>=Inputs!B1,1,0)",
                "C3": "=IF(C1>=Inputs!B1,1,0)",
            },
        },
        cached_values={
            "Inputs": {"A2": years[0], "B2": years[1], "C2": years[2]},
            "Engine": {"A1": years[0], "B1": years[1], "C1": years[2]},
        },
    )


def _labelled_bindings() -> dict[str, Any]:
    return bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("shock_year", "Inputs!B1", direction="input", dtype="int"),
        series_entry(
            "growth",
            "Inputs!A3:C3",
            layout="series",
            direction="input",
            header_row=2,
        ),
        series_entry(
            "year_labels",
            "Engine!A1:C1",
            layout="series",
            direction="internal",
            dtype="int",
            header_row=1,
        ),
        series_entry(
            "shock_active",
            "Engine!A3:C3",
            layout="series",
            direction="internal",
            dtype="int",
            header_row=1,
        ),
        series_entry(
            "path",
            "Engine!A2:C2",
            layout="series",
            direction="output",
            header_row=1,
        ),
        schema_version="1.22.0",
    )


def _duplicate_header_workbook(tmp_path: Path) -> Path:
    return write_workbook(
        tmp_path / "duplicate_headers.xlsx",
        {
            "Inputs": {"A1": 2024, "C1": 2026},
            "Engine": {
                "A1": "=Inputs!A1",
                "B1": "=A1+1",
                "C1": "=Inputs!C1",
                "A2": "=A1",
                "B2": "=B1",
                "C2": "=C1",
            },
        },
        cached_values={"Engine": {"A1": 2024, "B1": 2025, "C1": 2026}},
    )


def _duplicate_header_bindings() -> dict[str, Any]:
    return bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("third_year", "Inputs!C1", direction="input", dtype="int"),
        series_entry(
            "year_labels",
            "Engine!A1:C1",
            layout="series",
            direction="internal",
            dtype="int",
            header_row=1,
        ),
        series_entry(
            "path",
            "Engine!A2:C2",
            layout="series",
            direction="output",
            header_row=1,
        ),
        schema_version="1.22.0",
    )


def test_static_packages_do_not_emit_runtime_axis_machinery(tmp_path: Path) -> None:
    modules = generate_inverted(_lag_workbook(tmp_path), _lag_bindings())
    assert "labels.py" not in modules
    assert "ModelStage" not in modules["model.py"]
    assert "def cells(" not in modules["model.py"]


def test_shift_oracle_moves_keys_and_preserves_positional_values(tmp_path: Path) -> None:
    workbook = _labelled_workbook(tmp_path)
    pkg = load_package(generate_inverted(workbook, _labelled_bindings()), tmp_path, name="shift_ok")

    baseline = pkg.Model.stage_from_defaults().from_defaults()
    assert tuple(baseline.path.domain.axes[0].keys) == (2024, 2025, 2026)
    assert [v for _c, v in baseline.path.items()] == pytest.approx([3.5, 4.5, 5.5])

    shifted = pkg.Model.stage(first_year=2025).from_defaults(shock_year=2026)
    assert tuple(shifted.growth.domain.axes[0].keys) == (2025, 2026, 2027)
    assert tuple(shifted.path.domain.axes[0].keys) == (2025, 2026, 2027)
    assert [v for _c, v in shifted.path.items()] == pytest.approx([3.5, 4.5, 5.5])
    assert dict(shifted.shock_active.items()) == {(2025,): 0, (2026,): 1, (2027,): 1}


def test_compute_result_is_a_series_and_rejects_snapshot_keys(tmp_path: Path) -> None:
    workbook = _labelled_workbook(tmp_path)
    pkg = load_package(generate_inverted(workbook, _labelled_bindings()), tmp_path, name="reject_k")

    stage = pkg.PathInputs.stage(first_year=2025)
    with pytest.raises(pkg.tensor.SchemaError, match="unknown labels"):
        stage.bind(growth=pkg.data.GROWTH_DEFAULT)

    shifted_growth = stage.specs.growth.with_values((3.5, 4.0, 4.5))
    result = pkg.compute_path(stage.bind(growth=shifted_growth))
    assert isinstance(result, pkg.Series)
    assert tuple(result.domain.axes[0].keys) == (2025, 2026, 2027)
    assert result[2025] == pytest.approx(3.5)
    assert result[2027] == pytest.approx(5.5)


def test_duplicate_header_raises_schema_error(tmp_path: Path) -> None:
    workbook = _duplicate_header_workbook(tmp_path)
    pkg = load_package(
        generate_inverted(workbook, _duplicate_header_bindings()), tmp_path, name="dup_hdr"
    )
    model = pkg.Model(first_year=2024, third_year=2025)
    with pytest.raises(pkg.tensor.SchemaError, match="duplicate"):
        _ = model.path


def test_package_matches_evaluator_at_snapshot_and_shifted_year(tmp_path: Path) -> None:
    workbook = _labelled_workbook(tmp_path)
    bindings = _labelled_bindings()
    pkg = load_package(generate_inverted(workbook, bindings), tmp_path, name="eval_parity")

    catalog, _deps, graph = inverted_graph_parts(workbook, bindings)
    got_snap = call_compute(pkg, "path", named_input_kwargs(pkg, catalog, graph))
    exp_snap = FormulaEvaluator(graph).evaluate(list(catalog.get("path").cells))
    assert [v for _c, v in got_snap.items()] == pytest.approx(
        [exp_snap[c] for c in catalog.get("path").cells]
    )

    graph.set_node_value("Inputs!A1", 2030)
    graph.set_node_value("Inputs!B1", 2031)
    exp_shift = FormulaEvaluator(graph).evaluate(
        [*catalog.get("path").cells, *catalog.get("shock_active").cells]
    )
    shifted = pkg.Model.stage(first_year=2030).from_defaults(shock_year=2031)
    assert tuple(shifted.path.domain.axes[0].keys) == (2030, 2031, 2032)
    assert [v for _c, v in shifted.path.items()] == pytest.approx(
        [exp_shift[c] for c in catalog.get("path").cells]
    )
    assert [v for _c, v in shifted.shock_active.items()] == [
        exp_shift[c] for c in catalog.get("shock_active").cells
    ]


def test_model_cells_bind_runtime_keys_and_key_note(tmp_path: Path) -> None:
    workbook = _labelled_workbook(tmp_path)
    modules = generate_inverted(workbook, _labelled_bindings())
    assert "Keys along `TIME_PERIOD` are determined by `first_year`." in modules["api.py"]

    pkg = load_package(modules, tmp_path, name="cells_note")
    model = pkg.Model.stage(first_year=2030).from_defaults()
    assert dict(model.cells("path")) == {
        (2030,): "Engine!A2",
        (2031,): "Engine!B2",
        (2032,): "Engine!C2",
    }
    assert dict(model.cells("growth")) == {
        (2030,): "Inputs!A3",
        (2031,): "Inputs!B3",
        (2032,): "Inputs!C3",
    }
    assert model.shock_active.sel(TIME_PERIOD=2031) == 1


def test_suffix_and_prefix_windows_with_lags_shift_cleanly(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "windows.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "A2": "=$A$1",
                "B2": "=A2+1",
                "C2": "=B2+1",
                "D2": "=C2+1",
                "A3": 10.0,
                "B3": 20.0,
                "C3": 30.0,
                "D3": 40.0,
                "B4": "=A3+B3",
                "C4": "=B3+C3",
                "D4": "=C3+D3",
                "A5": "=A3*2",
                "B5": "=B3*2",
            }
        },
        cached_values={"Inputs": {"A2": 2024, "B2": 2025, "C2": 2026, "D2": 2027}},
    )
    doc = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("base", "Inputs!A3:D3", layout="series", direction="input", header_row=2),
        series_entry("suffix", "Inputs!B4:D4", layout="series", direction="output", header_row=2),
        series_entry("prefix", "Inputs!A5:B5", layout="series", direction="output", header_row=2),
    )
    pkg = load_package(generate_inverted(wb, doc), tmp_path, name="win_shift")
    model = pkg.Model.stage(first_year=2030).from_defaults()
    assert model.suffix.domain.axes[0].keys == (2031, 2032, 2033)
    assert [v for _c, v in model.suffix.items()] == pytest.approx([30.0, 50.0, 70.0])
    assert model.prefix.domain.axes[0].keys == (2030, 2031)
    assert [v for _c, v in model.prefix.items()] == pytest.approx([20.0, 40.0])


def test_self_referential_label_cycle_fails_closed(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "self_cycle.xlsx",
        {
            "Inputs": {
                "A2": "=A3",
                "B2": "=A2+1",
                "A3": 2024,
                "B3": 2025,
                "A4": "=A3+B3",
            }
        },
        cached_values={"Inputs": {"A2": 2024, "B2": 2025}},
    )
    doc = bindings_document(
        series_entry(
            "growth", "Inputs!A3:B3", layout="series", direction="input", dtype="int", header_row=2
        ),
        series_entry("out", "Inputs!A4", direction="output"),
    )
    with pytest.raises(InvertedTreeExportError, match="cycle"):
        generate_inverted(wb, doc)


def test_data_cell_output_relabels_end_to_end_matching_column_header(tmp_path: Path) -> None:
    """Issue #1102 MCVE: `bind.kind: data_cell` output relabels alongside `column_header`."""
    wb = write_workbook(
        tmp_path / "issue_1102.xlsx",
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
    year_headers = series_entry(
        "year_headers",
        "Sheet1!B1:D1",
        layout="series",
        direction="output",
        dtype="int",
    )
    year_headers["structure"]["dimensions"] = [
        {
            "id": "TIME_PERIOD",
            "concept": "TIME_PERIOD",
            "role": "key",
            "scope": "cell",
            "bind": {"kind": "data_cell", "read": "int"},
        }
    ]
    year_headers["key"] = ["TIME_PERIOD"]
    doc = bindings_document(
        series_entry(
            "base_year",
            "Sheet1!A1",
            layout="scalar",
            direction="input",
            dtype="int",
            domain={"between": {"min": 2000, "max": 2100}},
        ),
        year_headers,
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
    modules = generate_inverted(wb, doc)
    pkg = load_package(modules, tmp_path, name="issue_1102_pkg")

    vals = pkg.compute_values_by_year(pkg.ValuesByYearInputs.from_defaults(base_year=2025))
    hdrs = pkg.compute_year_headers(pkg.YearHeadersInputs.from_defaults(base_year=2025))

    assert vals.domain.axis("TIME_PERIOD").keys == (2025, 2026, 2027)
    assert list(vals.items()) == [((2025,), 20250.0), ((2026,), 20260.0), ((2027,), 20270.0)]
    assert hdrs.domain.axis("TIME_PERIOD").keys == (2025, 2026, 2027)
    assert list(hdrs.items()) == [((2025,), 2025), ((2026,), 2026), ((2027,), 2027)]

    model = pkg.Model.from_defaults(base_year=2025)
    assert model.year_headers.domain.axis("TIME_PERIOD").keys == (2025, 2026, 2027)
    assert dict(model.cells("year_headers")) == {
        (2025,): "Sheet1!B1",
        (2026,): "Sheet1!C1",
        (2027,): "Sheet1!D1",
    }


def test_data_cell_output_driven_by_stage2_input_end_to_end(tmp_path: Path) -> None:
    """`data_cell` output driven by a dynamically-labelled Stage-2 input relabels end to end."""
    wb = write_workbook(
        tmp_path / "data_cell_stage2_e2e.xlsx",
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
    buckets = series_entry(
        "buckets",
        "Outputs!B1:C1",
        layout="series",
        direction="output",
        dtype="int",
    )
    buckets["structure"]["dimensions"] = [
        {
            "id": "BUCKET",
            "concept": "BUCKET",
            "role": "key",
            "scope": "cell",
            "bind": {"kind": "data_cell", "read": "int"},
        }
    ]
    buckets["key"] = ["BUCKET"]
    doc = bindings_document(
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
        buckets,
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "BUCKET", "dtype": "int"})
    pkg = load_package(generate_inverted(wb, doc), tmp_path, name="data_cell_stage2_pkg")

    stage = pkg.BucketsInputs.stage(base_year=2025)
    rates = stage.specs.rates.with_values((15, 30))
    res = pkg.compute_buckets(stage.bind(rates=rates))
    assert res.domain.axis("BUCKET").keys == (30, 60)
    assert list(res.items()) == [((30,), 30), ((60,), 60)]
