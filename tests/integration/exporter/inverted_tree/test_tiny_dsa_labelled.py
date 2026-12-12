"""Tiny DSA canary for staged runtime TIME_PERIOD labels."""

from __future__ import annotations

import pytest

from excel_grapher.exporter.codegen import CodeGenerator
from excel_grapher.grapher import create_dependency_graph
from excel_grapher.grapher.dynamic_refs import DynamicRefConfig
from excel_grapher.series_bindings.load import load_series_bindings
from excel_grapher.series_bindings.workflow import all_series_targets
from tests.paths import INVERTED_TREE_TINY_DSA_LABELLED
from tests.unit.exporter.inverted_tree.helpers import (
    load_package,
    required_param_names,
)

_WORKBOOK = INVERTED_TREE_TINY_DSA_LABELLED / "tiny-dsa-labelled.xlsx"
_BINDINGS_DIR = INVERTED_TREE_TINY_DSA_LABELLED / "bindings"

_DEFAULT_BASELINE = (
    61.28985507246378,
    62.0859413288525,
    62.38587341256677,
    62.18725444354536,
    61.48767596259631,
)


def _labelled_graph():
    bindings = load_series_bindings(_BINDINGS_DIR)
    targets = all_series_targets(bindings, workbook=_WORKBOOK)
    graph = create_dependency_graph(
        _WORKBOOK,
        targets,
        load_values=True,
        dynamic_refs=DynamicRefConfig.from_bindings(
            bindings, _WORKBOOK, bindings_path=_BINDINGS_DIR
        ),
    )
    return bindings, graph


@pytest.fixture(scope="module")
def labelled_pkg(tmp_path_factory: pytest.TempPathFactory):
    bindings, graph = _labelled_graph()
    with CodeGenerator(graph) as gen:
        modules = gen.generate_modules(series_bindings=bindings, bindings_workbook=_WORKBOOK)
    tmp_path = tmp_path_factory.mktemp("tiny_dsa_labelled")
    return load_package(modules, tmp_path, name="tiny_dsa_labelled")


def test_labelled_package_exposes_staged_api_and_static_internals(labelled_pkg) -> None:
    assert labelled_pkg.Model.STAGE1_INPUTS == ("first_projection_year",)
    assert labelled_pkg.OutputBaselineInputs.STAGE1_INPUTS == ("first_projection_year",)
    assert labelled_pkg.OutputShockedInputs.STAGE1_INPUTS == ("first_projection_year",)
    assert hasattr(labelled_pkg.model.Model, "cells")
    # Static internals: output_baseline does not reference header cells as values,
    # whereas shock_active explicitly compares Engine!C5:G5 >= shock_year.
    assert "engine_year_labels" not in required_param_names(labelled_pkg.internals.output_baseline)
    assert "engine_year_labels" in required_param_names(labelled_pkg.internals.shock_active)


def test_stage_from_defaults_binds_snapshot_inputs(labelled_pkg) -> None:
    model = labelled_pkg.Model.stage_from_defaults().from_defaults()
    baseline = model.output_baseline
    assert tuple(baseline.domain.axes[0].keys) == (1, 2, 3, 4, 5)
    assert tuple(baseline[year] for year in range(1, 6)) == pytest.approx(
        _DEFAULT_BASELINE, abs=1e-9
    )


def test_stage_shifts_labelled_keys_and_rekeys_defaults(labelled_pkg) -> None:
    years = (2024, 2025, 2026, 2027, 2028)
    model = labelled_pkg.Model.stage(first_projection_year=2024).from_defaults()
    baseline = model.output_baseline
    assert tuple(baseline.domain.axes[0].keys) == years
    for index, year in enumerate(years):
        assert baseline[year] == pytest.approx(_DEFAULT_BASELINE[index])


def test_staged_compute_parity_and_stale_key_rejection(labelled_pkg) -> None:
    default_inputs = labelled_pkg.OutputBaselineInputs.stage_from_defaults().from_defaults()
    baseline = labelled_pkg.compute_output_baseline(default_inputs)
    assert tuple(baseline.domain.axes[0].keys) == (1, 2, 3, 4, 5)
    assert tuple(baseline[year] for year in range(1, 6)) == pytest.approx(
        _DEFAULT_BASELINE, abs=1e-9
    )

    years = (2024, 2025, 2026, 2027, 2028)
    stage = labelled_pkg.OutputBaselineInputs.stage(first_projection_year=2024)
    assert stage.axes["TIME_PERIOD"].keys == years
    shifted_inputs = stage.bind(
        country_name=labelled_pkg.data.COUNTRY_NAME_DEFAULT,
        country_initial_debt=labelled_pkg.data.COUNTRY_INITIAL_DEBT_DEFAULT,
        growth_baseline=stage.specs.growth_baseline.with_values(
            tuple(
                labelled_pkg.data.GROWTH_BASELINE_DEFAULT[c]
                for c in labelled_pkg.data.GROWTH_BASELINE_DEFAULT.domain
            )
        ),
        interest_baseline=stage.specs.interest_baseline.with_values(
            tuple(
                labelled_pkg.data.INTEREST_BASELINE_DEFAULT[c]
                for c in labelled_pkg.data.INTEREST_BASELINE_DEFAULT.domain
            )
        ),
        primary_balance_baseline=stage.specs.primary_balance_baseline.with_values(
            tuple(
                labelled_pkg.data.PRIMARY_BALANCE_BASELINE_DEFAULT[c]
                for c in labelled_pkg.data.PRIMARY_BALANCE_BASELINE_DEFAULT.domain
            )
        ),
    )
    shifted = labelled_pkg.compute_output_baseline(shifted_inputs)
    assert tuple(shifted.domain.axes[0].keys) == years
    for index, year in enumerate(years):
        assert shifted[year] == pytest.approx(_DEFAULT_BASELINE[index])

    with pytest.raises(labelled_pkg.tensor.SchemaError, match="unknown labels"):
        stage.bind(
            country_name=labelled_pkg.data.COUNTRY_NAME_DEFAULT,
            country_initial_debt=labelled_pkg.data.COUNTRY_INITIAL_DEBT_DEFAULT,
            growth_baseline=labelled_pkg.data.GROWTH_BASELINE_DEFAULT,
            interest_baseline=labelled_pkg.data.INTEREST_BASELINE_DEFAULT,
            primary_balance_baseline=labelled_pkg.data.PRIMARY_BALANCE_BASELINE_DEFAULT,
        )


def test_model_cells_runtime_internals_and_from_workbook(labelled_pkg) -> None:
    model = labelled_pkg.Model.stage(first_projection_year=2024).from_defaults(shock_year=2025)
    assert model.baseline_path_internal.sel(TIME_PERIOD=2026) == pytest.approx(
        model.output_baseline[2026]
    )
    cells = model.cells("shock_active")
    assert dict(cells)[(2024,)].endswith("C10")
    assert dict(cells)[(2028,)].endswith("G10")
    assert model.shock_active[2024] == 0
    assert model.shock_active[2025] == 1

    from_wb = labelled_pkg.Model.from_workbook(_WORKBOOK)
    assert tuple(from_wb.output_baseline[year] for year in range(1, 6)) == pytest.approx(
        _DEFAULT_BASELINE, abs=1e-9
    )
