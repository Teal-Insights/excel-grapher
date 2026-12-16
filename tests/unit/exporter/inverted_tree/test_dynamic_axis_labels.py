"""Staged runtime axis labels compiled from worksheet formula header cells."""

from __future__ import annotations

import subprocess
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


def _slot_value_map_series(
    series_id: str,
    data_range: str,
    *,
    direction: str,
    dtype: str,
    domain: dict[str, Any] | None = None,
) -> dict[str, Any]:
    entry = series_entry(
        series_id,
        data_range,
        layout="series",
        direction=direction,
        dtype=dtype,
        domain=domain,
    )
    entry["structure"]["dimensions"] = [
        {
            "id": "SLOT",
            "concept": "SLOT",
            "role": "key",
            "scope": "cell",
            "bind": {
                "kind": "value_map",
                "values": {"first": "B", "second": "C"},
                "read": "string",
            },
        }
    ]
    entry["key"] = ["SLOT"]
    return entry


def test_compute_with_dynamic_internal_series_does_not_require_unbound_label_driver(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Issue #1105 MCVE: internal series dynamic axis does not break per-output compute_*."""
    wb = write_workbook(
        tmp_path / "issue_1105.xlsx",
        {
            "Sheet": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": 10.0,
                "C2": 20.0,
                "B3": "=B2*2",
                "C3": "=C2*2",
                "B4": "=SUM(B3:C3)",
            }
        },
        cached_values={"Sheet": {"B1": 2024, "C1": 2025}},
    )
    doc = bindings_document(
        series_entry(
            "driver_year",
            "Sheet!A1",
            layout="scalar",
            direction="input",
            dtype="int",
            domain={"between": {"min": 2020, "max": 2030}},
        ),
        _slot_value_map_series(
            "raw_values",
            "Sheet!B2:C2",
            direction="input",
            dtype="float",
            domain={"real_between": {"min": 0, "max": 1000}},
        ),
        _slot_value_map_series(
            "year_headers",
            "Sheet!B1:C1",
            direction="internal",
            dtype="int",
        ),
        series_entry(
            "doubled",
            "Sheet!B3:C3",
            layout="series",
            direction="internal",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "total_doubled",
            "Sheet!B4",
            layout="scalar",
            direction="output",
            dtype="float",
        ),
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "SLOT", "dtype": "string"})
    modules = generate_inverted(wb, doc)
    pkg = load_package(modules, tmp_path, name="issue_1105_pkg")

    # Per-output Inputs excludes unrelated internal label driver `driver_year`.
    assert set(pkg.TotalDoubledInputs.__dataclass_fields__) == {"raw_values"}
    assert pkg.TotalDoubledInputs.STAGE1_INPUTS == ()

    inputs = pkg.TotalDoubledInputs.from_defaults()
    assert pkg.compute_total_doubled(inputs) == pytest.approx(60.0)

    # Full Model still relabels the internal series and memoizes its raw evaluation.
    calls = 0
    real_doubled = pkg.internals.doubled

    def counting_doubled(*args: Any, **kwargs: Any) -> Any:
        nonlocal calls
        calls += 1
        return real_doubled(*args, **kwargs)

    monkeypatch.setattr(pkg.internals, "doubled", counting_doubled)
    model = pkg.Model.from_defaults(driver_year=2028)
    assert model.total_doubled == pytest.approx(60.0)
    assert calls == 1
    assert model.doubled.domain.axis("TIME_PERIOD").keys == (2028, 2029)
    assert list(model.doubled.items()) == [((2028,), 20.0), ((2029,), 40.0)]
    assert calls == 1
    assert dict(model.cells("doubled")) == {(2028,): "Sheet!B3", (2029,): "Sheet!C3"}

    # Generated modules remain lint-clean.
    pkg_dir = tmp_path / "issue_1105_pkg"
    lint = subprocess.run(
        [
            "uv",
            "run",
            "--no-sync",
            "ruff",
            "check",
            "--no-fix",
            str(pkg_dir / "model.py"),
            str(pkg_dir / "api.py"),
            str(pkg_dir / "labels.py"),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert lint.returncode == 0, lint.stdout + lint.stderr


def test_compute_with_dynamic_recurrence_group_internal_does_not_require_unbound_driver(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Multi-series SCC intermediate with a dynamic axis does not break downstream compute_*."""
    wb = write_workbook(
        tmp_path / "issue_1105_scc.xlsx",
        {
            "Sheet": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": 10.0,
                "C2": 20.0,
                # Mutual recurrence between row 3 (series_a) and row 4 (series_b):
                "B3": "=B2",
                "C3": "=B4+C2",
                "B4": "=B3+1",
                "C4": "=C3+1",
                "B5": "=SUM(B3:C3)",
            }
        },
        cached_values={"Sheet": {"B1": 2024, "C1": 2025}},
    )
    doc = bindings_document(
        series_entry("driver_year", "Sheet!A1", layout="scalar", direction="input", dtype="int"),
        _slot_value_map_series("raw_values", "Sheet!B2:C2", direction="input", dtype="float"),
        series_entry(
            "series_a",
            "Sheet!B3:C3",
            layout="series",
            direction="internal",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "series_b",
            "Sheet!B4:C4",
            layout="series",
            direction="internal",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        series_entry("total", "Sheet!B5", layout="scalar", direction="output", dtype="float"),
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "SLOT", "dtype": "string"})
    modules = generate_inverted(wb, doc)
    pkg = load_package(modules, tmp_path, name="issue_1105_scc_pkg")

    assert set(pkg.TotalInputs.__dataclass_fields__) == {"raw_values"}
    # B3 = 10, B4 = 11, C3 = 11 + 20 = 31 -> B5 = 41.
    assert pkg.compute_total(pkg.TotalInputs.from_defaults()) == pytest.approx(41.0)

    calls = 0
    real_scan = pkg.internals.scan_series_a

    def counting_scan(*args: Any, **kwargs: Any) -> Any:
        nonlocal calls
        calls += 1
        return real_scan(*args, **kwargs)

    monkeypatch.setattr(pkg.internals, "scan_series_a", counting_scan)
    model = pkg.Model.from_defaults(driver_year=2030)
    assert model.total == pytest.approx(41.0)
    assert calls == 1
    assert model.series_a.domain.axis("TIME_PERIOD").keys == (2030, 2031)
    assert list(model.series_a.items()) == [((2030,), 10.0), ((2031,), 31.0)]
    assert calls == 1


def test_compute_with_dynamic_output_dependency_and_staged_partial_model(tmp_path: Path) -> None:
    """Staged package: downstream dynamic output ignores upstream dynamic output's label driver."""
    wb = write_workbook(
        tmp_path / "issue_1105_staged.xlsx",
        {
            "Sheet": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": 5.0,
                "C2": 6.0,
                "B3": 10.0,
                "C3": 20.0,
                "B4": "=B3*2",
                "C4": "=C3*2",
                "A5": 2030,
                "B5": "=A5",
                "C5": "=B5+1",
                "B6": "=B4+1",
                "C6": "=C4+1",
            }
        },
        cached_values={"Sheet": {"B1": 2024, "C1": 2025, "B5": 2030, "C5": 2031}},
    )
    doc = bindings_document(
        series_entry("driver_a", "Sheet!A1", layout="scalar", direction="input", dtype="int"),
        series_entry("driver_b", "Sheet!A5", layout="scalar", direction="input", dtype="int"),
        # Gives the package a staged Model (Stage-1 = driver_a) via an unrelated dynamic input.
        series_entry(
            "unrelated_in",
            "Sheet!B2:C2",
            layout="series",
            direction="input",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        _slot_value_map_series("raw_values", "Sheet!B3:C3", direction="input", dtype="float"),
        series_entry(
            "out_a",
            "Sheet!B4:C4",
            layout="series",
            direction="output",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "out_b",
            "Sheet!B6:C6",
            layout="series",
            direction="output",
            dtype="float",
            header_row=5,
            key_read="int",
        ),
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "SLOT", "dtype": "string"})
    modules = generate_inverted(wb, doc)
    pkg = load_package(modules, tmp_path, name="issue_1105_staged_pkg")

    assert pkg.Model.STAGE1_INPUTS == ("driver_a",)
    assert pkg.OutBInputs.STAGE1_INPUTS == ()
    assert set(pkg.OutBInputs.__dataclass_fields__) == {"driver_b", "raw_values"}

    res_b = pkg.compute_out_b(pkg.OutBInputs.from_defaults(driver_b=2040))
    assert res_b.domain.axis("TIME_PERIOD").keys == (2040, 2041)
    assert list(res_b.items()) == [((2040,), 21.0), ((2041,), 41.0)]

    # Partial staged Model omitting driver_a can still evaluate out_b cleanly.
    partial_model = pkg.Model.stage().bind(
        driver_b=2045,
        raw_values=pkg.data.RAW_VALUES_DEFAULT,
    )
    assert partial_model.out_b.domain.axis("TIME_PERIOD").keys == (2045, 2046)
    assert list(partial_model.out_b.items()) == [((2045,), 21.0), ((2046,), 41.0)]

    # Full Model still relabels out_a with driver_a.
    full = pkg.Model.stage(driver_a=2028).from_defaults(driver_b=2040)
    assert full.out_a.domain.axis("TIME_PERIOD").keys == (2028, 2029)
    assert full.out_b.domain.axis("TIME_PERIOD").keys == (2040, 2041)


def test_dynamic_override_input_consumed_by_output(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Override input with a dynamic axis works via raw evaluation and public relabeling."""
    wb = write_workbook(
        tmp_path / "issue_1105_override.xlsx",
        {
            "Sheet": {
                "A1": 2024,
                "B1": "=A1",
                "C1": "=B1+1",
                "B2": 10.0,
                "C2": 20.0,
                "B3": "=B2*2",
                "C3": "=C2*2",
                "B4": "=SUM(B3:C3)",
            }
        },
        cached_values={"Sheet": {"B1": 2024, "C1": 2025}},
    )
    ovr = series_entry(
        "ovr",
        "Sheet!B3:C3",
        layout="series",
        direction="input",
        dtype="float",
        header_row=1,
        key_read="int",
    )
    ovr["input"] = {"mode": "override"}
    doc = bindings_document(
        series_entry("driver_year", "Sheet!A1", layout="scalar", direction="input", dtype="int"),
        _slot_value_map_series("raw_values", "Sheet!B2:C2", direction="input", dtype="float"),
        ovr,
        series_entry("total", "Sheet!B4", layout="scalar", direction="output", dtype="float"),
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "SLOT", "dtype": "string"})
    modules = generate_inverted(wb, doc)
    pkg = load_package(modules, tmp_path, name="issue_1105_override_pkg")

    # Default override (UNSET): template formula computes 20 + 40 = 60.
    default_inputs = pkg.TotalInputs.stage_from_defaults().from_defaults()
    assert pkg.compute_total(default_inputs) == pytest.approx(60.0)

    # Shifted runtime-labelled override replaces cell values cleanly.
    stage = pkg.TotalInputs.stage(driver_year=2028)
    custom_ovr = stage.specs.ovr.with_records([((2028,), 100.0), ((2029,), 250.0)])
    assert pkg.compute_total(
        stage.bind(raw_values=pkg.data.RAW_VALUES_DEFAULT, ovr=custom_ovr)
    ) == pytest.approx(350.0)

    calls = 0
    real_ovr = pkg.internals.ovr

    def counting_ovr(*args: Any, **kwargs: Any) -> Any:
        nonlocal calls
        calls += 1
        return real_ovr(*args, **kwargs)

    monkeypatch.setattr(pkg.internals, "ovr", counting_ovr)
    model = pkg.Model.stage(driver_year=2028).from_defaults(ovr=custom_ovr)
    assert model.total == pytest.approx(350.0)
    assert calls == 1
    assert model.ovr.domain.axis("TIME_PERIOD").keys == (2028, 2029)
    assert list(model.ovr.items()) == [((2028,), 100.0), ((2029,), 250.0)]
    assert calls == 1


def test_erroring_intermediate_dynamic_header_does_not_block_downstream_output(
    tmp_path: Path,
) -> None:
    """An intermediate series with an erroring dynamic header stays lazy on downstream reads."""
    wb = write_workbook(
        tmp_path / "issue_1105_err_hdr.xlsx",
        {
            "Sheet": {
                "A1": 1,
                "B1": "=IF(A1=0, 1/0, A1)",
                "C1": "=B1+1",
                "B2": 10.0,
                "C2": 20.0,
                "B3": "=B2*2",
                "C3": "=C2*2",
                "B4": "=SUM(B3:C3)",
            }
        },
        cached_values={"Sheet": {"B1": 1, "C1": 2}},
    )
    doc = bindings_document(
        series_entry("flag", "Sheet!A1", layout="scalar", direction="input", dtype="int"),
        _slot_value_map_series("raw_values", "Sheet!B2:C2", direction="input", dtype="float"),
        series_entry(
            "doubled",
            "Sheet!B3:C3",
            layout="series",
            direction="internal",
            dtype="float",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "total_doubled", "Sheet!B4", layout="scalar", direction="output", dtype="float"
        ),
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "SLOT", "dtype": "string"})
    pkg = load_package(generate_inverted(wb, doc), tmp_path, name="issue_1105_err_hdr_pkg")

    model = pkg.Model.from_defaults(flag=0)
    assert model.total_doubled == pytest.approx(60.0)
    with pytest.raises(pkg.tensor.SchemaError, match="DIV/0"):
        _ = model.doubled
