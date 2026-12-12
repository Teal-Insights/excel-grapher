"""Runtime primitives for concrete named-coordinate axes, provenance, and workbook reads."""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from typing import Any, cast

import pytest
from fastpyxl import Workbook

from excel_grapher.exporter.export_runtime.provenance import (
    GridCells,
    RectangleCells,
    block_cells,
    column_cells,
    grid_cells,
    relabel_cells,
    row_cells,
)
from excel_grapher.exporter.export_runtime.tensor import (
    UNSET,
    Axis,
    AxisError,
    CoordinateError,
    Domain,
    DomainError,
    SchemaError,
    Series,
    SeriesSpec,
    Tensor,
    TensorSchema,
    coerce_axis_label,
    define_series,
    label_axis,
    relabel_series,
)
from excel_grapher.exporter.export_runtime.workbook import read_bound_inputs
from excel_grapher.exporter.inverted_tree.runtime import as_records, publish


def test_axis_position_returns_the_key_index() -> None:
    axis = Axis("TIME_PERIOD", (2024, 2025, 2026), int)
    assert axis.position(2024) == 0
    assert axis.position(2026) == 2
    with pytest.raises(CoordinateError, match="TIME_PERIOD"):
        axis.position(2023)


def test_axis_contains_typed_keys_only() -> None:
    axis = Axis("TIME_PERIOD", (2024, 2025, 2026), int)
    assert 2025 in axis
    assert 2023 not in axis
    assert "2025" not in axis
    assert 2025.0 not in axis


def test_label_axis_builds_an_axis_and_names_collisions() -> None:
    axis = label_axis("TIME_PERIOD", (2026, 2027), int)
    assert axis == Axis("TIME_PERIOD", (2026, 2027), int)
    with pytest.raises(AxisError, match="TIME_PERIOD.*duplicate label 2026"):
        label_axis("TIME_PERIOD", (2026, 2026), int)
    with pytest.raises(AxisError, match="TIME_PERIOD.*label 2026.5 must be int"):
        label_axis("TIME_PERIOD", (2026.5, 2027), int)


def test_coerce_axis_label_handles_types_normalization_and_errors() -> None:
    assert coerce_axis_label(2025, int, axis_name="TIME_PERIOD", address="Inputs!C15") == 2025
    assert coerce_axis_label(2025.0, int, axis_name="TIME_PERIOD", address="Inputs!C15") == 2025
    assert coerce_axis_label(" 2025 ", int, axis_name="TIME_PERIOD", address="Inputs!C15") == 2025
    assert (
        coerce_axis_label(
            " Primary deficit ",
            str,
            normalize="strip",
            axis_name="INDICATOR",
            address="Inputs!A10",
        )
        == "Primary deficit"
    )
    assert (
        coerce_axis_label(
            " Primary deficit ",
            str,
            normalize="none",
            axis_name="INDICATOR",
            address="Inputs!A10",
        )
        == " Primary deficit "
    )
    assert (
        coerce_axis_label(
            "GDP (% of GDP)",
            str,
            normalize="strip_trailing_unit",
            axis_name="INDICATOR",
            address="Inputs!A10",
        )
        == "GDP"
    )
    assert (
        coerce_axis_label(2025.0, str, normalize="strip", axis_name="VARIANT", address="S!A1")
        == "2025"
    )
    for bad in (None, "#VALUE!", "#REF!", True, 2025.5, "not-an-int"):
        with pytest.raises(SchemaError, match="TIME_PERIOD"):
            coerce_axis_label(bad, int, axis_name="TIME_PERIOD", address="Inputs!C15")
    for bad_str in (None, "#N/A", "   "):
        with pytest.raises(SchemaError, match="INDICATOR"):
            coerce_axis_label(
                bad_str, str, normalize="strip", axis_name="INDICATOR", address="Inputs!A10"
            )


def test_domain_axis_and_relabel_product_and_sparse() -> None:
    domain = Domain.product(
        Axis("COUNTRY", ("Borvelia", "Litellia"), str),
        Axis("TIME_PERIOD", (2024, 2025, 2026), int),
    )
    assert domain.axis("TIME_PERIOD").keys == (2024, 2025, 2026)
    with pytest.raises(DomainError, match="INSTRUMENT"):
        domain.axis("INSTRUMENT")

    shifted = domain.relabel(TIME_PERIOD=Axis("TIME_PERIOD", (2026, 2027, 2028), int))
    assert shifted.axis("COUNTRY").keys == ("Borvelia", "Litellia")
    assert shifted.axis("TIME_PERIOD").keys == (2026, 2027, 2028)
    assert shifted.coordinates is None
    assert domain.relabel(TIME_PERIOD=Axis("TIME_PERIOD", (2024, 2025, 2026), int)) is domain

    sparse = Domain.explicit(
        axes=(
            Axis("COMMODITY", ("Beta", "Alpha"), str),
            Axis("TIME_PERIOD", (2024, 2025), int),
        ),
        coordinates=(("Beta", 2024), ("Beta", 2025), ("Alpha", 2024)),
    )
    relabelled_sparse = sparse.relabel(
        COMMODITY=Axis("COMMODITY", ("Cereal", "Metal"), str),
        TIME_PERIOD=Axis("TIME_PERIOD", (2026, 2027), int),
    )
    assert relabelled_sparse.coordinates == (
        ("Cereal", 2026),
        ("Cereal", 2027),
        ("Metal", 2026),
    )

    with pytest.raises(SchemaError, match="TIME_PERIOD"):
        domain.relabel(TIME_PERIOD=Axis("TIME_PERIOD", (2026, 2027), int))
    with pytest.raises(SchemaError, match="SCENARIO"):
        domain.relabel(TIME_PERIOD=Axis("SCENARIO", (2026, 2027, 2028), int))


def test_series_and_spec_with_domain_swap_without_copying_values() -> None:
    old_years = Axis("TIME_PERIOD", (2024, 2025), int)
    new_years = Axis("TIME_PERIOD", (2026, 2027), int)
    old_domain = Domain.product(old_years)
    new_domain = Domain.product(new_years)
    old_cells = row_cells("Inputs", 16, "C", old_years)

    spec = define_series("growth", old_domain, cells=old_cells, value_types=(float, int))
    assert isinstance(spec, SeriesSpec)
    rebound_spec = spec.with_domain(
        new_domain,
        cells=relabel_cells(old_cells, old_domain, new_domain),
    )
    assert rebound_spec.domain == new_domain
    assert rebound_spec.required == new_domain
    assert dict(rebound_spec.cells or {}) == {(2026,): "Inputs!C16", (2027,): "Inputs!D16"}

    series = define_series(
        "growth", old_domain, (3.5, 4.0), cells=old_cells, value_types=(float, int)
    )
    rebound = series.with_domain(
        new_domain,
        schema=rebound_spec.schema,
        cells=rebound_spec.cells,
    )
    assert rebound._values is series._values
    assert dict(rebound.items()) == {(2026,): 3.5, (2027,): 4.0}
    assert rebound.schema == rebound_spec.schema
    assert dict(rebound.cells or {}) == {(2026,): "Inputs!C16", (2027,): "Inputs!D16"}


def test_relabel_series_updates_domain_and_schema_when_concrete() -> None:
    old_years = Axis("TIME_PERIOD", (2024, 2025), int)
    new_years = Axis("TIME_PERIOD", (2026, 2027), int)
    series = define_series(
        "growth",
        Domain.product(old_years),
        (3.5, 4.0),
        cells=row_cells("Inputs", 16, "C", old_years),
        value_types=(float, int),
    )
    relabelled = relabel_series(series, TIME_PERIOD=new_years)
    assert relabelled.domain == Domain.product(new_years)
    assert relabelled.schema.domain == Domain.product(new_years)
    assert dict(relabelled.items()) == {(2026,): 3.5, (2027,): 4.0}
    assert dict(relabelled.cells or {}) == {(2026,): "Inputs!C16", (2027,): "Inputs!D16"}


def test_relabel_cells_preserves_rectangle_grid_and_dict_provenance() -> None:
    rows_old = Axis("COUNTRY", ("Borvelia", "Litellia"), str)
    rows_new = Axis("COUNTRY", ("Country A", "Country B"), str)
    cols_old = Axis("TIME_PERIOD", (2024, 2025), int)
    cols_new = Axis("TIME_PERIOD", (2026, 2027), int)

    dom_row_old = Domain.product(cols_old)
    dom_row_new = Domain.product(cols_new)
    rc = row_cells("Engine", 10, "C", cols_old)
    rc_new = relabel_cells(rc, dom_row_old, dom_row_new)
    assert isinstance(rc_new, RectangleCells)
    assert dict(rc_new) == {(2026,): "Engine!C10", (2027,): "Engine!D10"}

    dom_col_old = Domain.product(rows_old)
    dom_col_new = Domain.product(rows_new)
    cc = column_cells("Engine", "B", 5, rows_old)
    cc_new = relabel_cells(cc, dom_col_old, dom_col_new)
    assert isinstance(cc_new, RectangleCells)
    assert dict(cc_new) == {("Country A",): "Engine!B5", ("Country B",): "Engine!B6"}

    dom_2d_old = Domain.product(rows_old, cols_old)
    dom_2d_new = Domain.product(rows_new, cols_new)
    bc = block_cells(
        "Engine",
        5,
        "C",
        rows_old,
        cols_old,
        exceptions={("Litellia", 2025): "Engine!Z99"},
    )
    bc_new = relabel_cells(bc, dom_2d_old, dom_2d_new)
    assert isinstance(bc_new, RectangleCells)
    assert dict(bc_new) == {
        ("Country A", 2026): "Engine!C5",
        ("Country A", 2027): "Engine!D5",
        ("Country B", 2026): "Engine!C6",
        ("Country B", 2027): "Engine!Z99",
    }

    gc = grid_cells(
        "Engine",
        dom_2d_old,
        rows=(("COUNTRY",), {"Borvelia": 5, "Litellia": 9}),
        cols=(("TIME_PERIOD",), {2024: "C", 2025: "F"}),
        exceptions={("Borvelia", 2025): "Engine!X1"},
    )
    gc_new = relabel_cells(gc, dom_2d_old, dom_2d_new)
    assert isinstance(gc_new, GridCells)
    assert dict(gc_new) == {
        ("Country A", 2026): "Engine!C5",
        ("Country A", 2027): "Engine!X1",
        ("Country B", 2026): "Engine!C9",
        ("Country B", 2027): "Engine!F9",
    }

    raw = {("Borvelia", 2024): "S!A1", ("Litellia", 2025): "S!B2"}
    raw_new = relabel_cells(raw, dom_2d_old, dom_2d_new)
    assert raw_new == {("Country A", 2026): "S!A1", ("Country B", 2027): "S!B2"}


def test_schema_coerce_series_preserves_series_and_wraps_plain_tensors() -> None:
    domain = Domain.product(Axis("TIME_PERIOD", (2024, 2025), int))
    schema = TensorSchema("rates", domain, (int, float, str, type(None)))
    cells = {(2024,): "S!A1", (2025,): "S!B1"}
    original = Series(domain, (1.0, 2.0), schema=schema, cells=cells)
    assert schema.coerce_series(original, cells=cells) is original

    plain = Tensor.from_nested(domain=domain, values=(5.0, 6.0))
    wrapped = schema.coerce_series(plain, cells=cells)
    assert isinstance(wrapped, Series)
    assert wrapped.schema is schema
    assert wrapped.cells == cells
    assert tuple(v for _c, v in wrapped.items()) == (5.0, 6.0)

    cellless = Series(domain, (3.0, 4.0), schema=schema, cells=None)
    restored = schema.coerce_series(cellless, cells=cells)
    assert restored.cells == cells

    with pytest.raises(SchemaError, match="rates: expected Tensor"):
        schema.coerce_series((1.0, 2.0), cells=cells)


def test_publish_and_as_records_accept_dynamic_output_domain() -> None:
    static_schema = TensorSchema(
        "out",
        Domain.product(Axis("TIME_PERIOD", (1, 2), int)),
        (int, str, type(None)),
    )

    @publish(static_schema, dynamic_axes=("TIME_PERIOD",))
    def compute_out() -> Tensor[int]:
        return Tensor.from_nested(
            domain=Domain.product(Axis("TIME_PERIOD", (2030, 2031), int)), values=(6, 8)
        )

    result = compute_out()
    published = cast(Any, compute_out)
    assert published.__key__ == ("TIME_PERIOD",)
    assert as_records(compute_out, result) == [
        {"TIME_PERIOD": 2030, "OBS_VALUE": 6},
        {"TIME_PERIOD": 2031, "OBS_VALUE": 8},
    ]


def test_read_bound_inputs_uses_stage_specs_without_cached_headers(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Inputs"
    ws["B3"] = 2026
    # Header cells hold formulas with NO cached value at all (simulating fastpyxl edit).
    ws["C15"] = "=B3"
    ws["D15"] = "=C15+1"
    ws["C16"] = 3.5
    ws["D16"] = 4.25
    ws["C17"] = "=C16*2"
    ws["D17"] = 9.0
    wb.save(path)

    snap_years = Axis("TIME_PERIOD", (2024, 2025), int)
    run_years = Axis("TIME_PERIOD", (2026, 2027), int)
    snap_domain = Domain.product(snap_years)
    run_domain = Domain.product(run_years)

    growth_default = define_series(
        "growth",
        snap_domain,
        (1.0, 2.0),
        cells=row_cells("Inputs", 16, "C", snap_years),
        value_types=(float, int),
    )
    override_spec = define_series(
        "adj",
        snap_domain,
        cells=row_cells("Inputs", 17, "C", snap_years),
        value_types=(float, int),
    )
    data_module = SimpleNamespace(
        FIRST_YEAR_DEFAULT=2024,
        FIRST_YEAR_CELLS="Inputs!B3",
        GROWTH_DEFAULT=growth_default,
        ADJ=override_spec,
        ADJ_DEFAULT=UNSET,
    )
    stage_specs = {
        "growth": SeriesSpec(
            schema=TensorSchema("growth", run_domain, (float, int)),
            domain=run_domain,
            cells=row_cells("Inputs", 16, "C", run_years),
        ),
        "adj": SeriesSpec(
            schema=TensorSchema("adj", run_domain, (float, int)),
            domain=run_domain,
            cells=row_cells("Inputs", 17, "C", run_years),
        ),
    }

    values = read_bound_inputs(
        path,
        ("first_year", "growth", "adj"),
        data_module,
        override_names=("adj",),
        specs=stage_specs,
    )
    assert values["first_year"] == 2026
    growth = values["growth"]
    assert isinstance(growth, Series)
    assert dict(growth.items()) == {(2026,): 3.5, (2027,): 4.25}
    adj = values["adj"]
    assert isinstance(adj, Series)
    assert adj[(2026,)] is UNSET
    assert adj[(2027,)] == 9.0
