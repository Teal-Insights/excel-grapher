"""Domain and required-subset validation on dynamically labelled Stage-2 inputs."""

from __future__ import annotations

from pathlib import Path
from typing import Annotated

import pytest

from excel_grapher.core.cell_types import RealBetween
from excel_grapher.exporter.inverted_tree.emit import generate_inverted_tree_modules
from excel_grapher.grapher import DynamicRefConfig, create_dependency_graph
from excel_grapher.series_bindings import validate_bindings_document
from excel_grapher.series_bindings.workflow import output_series_targets
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    load_package,
    series_entry,
    write_workbook,
)

_WIDE = {"real_between": {"min": -1.0e15, "max": 1.0e15}}


def _account_workbook(path: Path) -> Path:
    return write_workbook(
        path,
        {
            "Data": {
                "A1": 2017,
                "B1": "=A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "B2": 1.0,
                "C2": 2.0,
                "D2": 3.0,
                "E2": "=B2+C2+D2",
            }
        },
        cached_values={"Data": {"B1": 2017, "C1": 2018, "D1": 2019}},
    )


def _account_bindings(*, domain: dict | None = _WIDE) -> dict:
    return bindings_document(
        series_entry("first_year", "Data!A1", direction="input", dtype="int"),
        series_entry(
            "current_account",
            "Data!B2:D2",
            layout="series",
            direction="input",
            header_row=1,
            domain=domain,
        ),
        series_entry("total", "Data!E2", direction="output"),
    )


def test_dynamic_stage2_input_validates_measure_domain_on_shifted_keys(tmp_path: Path) -> None:
    path = _account_workbook(tmp_path / "stage2_domain.xlsx")
    pkg = load_package(generate_inverted(path, _account_bindings()), tmp_path, name="s2_domain")

    stage = pkg.TotalInputs.stage(first_year=2025)
    assert stage.specs.current_account.domain.axis("TIME_PERIOD").keys == (2025, 2026, 2027)
    ok = stage.specs.current_account.with_values((1.0, 2.0, 3.0))
    assert pkg.compute_total(stage.bind(current_account=ok)) == pytest.approx(6.0)

    bad = stage.specs.current_account.with_values((1.0e16, 2.0, 3.0))
    with pytest.raises(ValueError, match=r"current_account.*out of domain"):
        stage.bind(current_account=bad)


def test_required_subset_skips_off_graph_coordinates_on_dynamic_stage2_input(
    tmp_path: Path,
) -> None:
    """Off-graph coordinates stay unchecked even when their values exceed the domain."""
    path = write_workbook(
        tmp_path / "subset.xlsx",
        {
            "Data": {
                "A1": 2017,
                "B1": "=A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "E1": "=D1+1",
                "B2": 100.0,
                "C2": 100.0,
                "D2": 3.0,
                "E2": 4.0,
                "F2": "=D2+E2",
            }
        },
        cached_values={"Data": {"B1": 2017, "C1": 2018, "D1": 2019, "E1": 2020}},
    )
    document = bindings_document(
        series_entry("first_year", "Data!A1", direction="input", dtype="int"),
        series_entry(
            "current_account",
            "Data!B2:E2",
            layout="series",
            direction="input",
            header_row=1,
            domain={"real_between": {"min": 0, "max": 10}},
        ),
        series_entry("total", "Data!F2", direction="output"),
    )
    bindings = validate_bindings_document(document)
    graph = create_dependency_graph(
        path,
        output_series_targets(bindings, workbook=path),
        load_values=True,
        capture_dependency_provenance=True,
    )
    modules = generate_inverted_tree_modules(
        graph, series_bindings=bindings, bindings_workbook=path
    )
    pkg = load_package(modules, tmp_path, name="required_subset")

    stage = pkg.TotalInputs.stage(first_year=2025)
    assert list(stage.specs.current_account.required) == [(2027,), (2028,)]
    assert pkg.compute_total(stage.from_defaults()) == pytest.approx(7.0)

    rejected = stage.specs.current_account.with_values((100.0, 100.0, 1.0e16, 4.0))
    with pytest.raises(ValueError, match=r"current_account.*out of domain"):
        stage.bind(current_account=rejected)


def test_element_constraint_loop_checks_dynamic_stage2_input(tmp_path: Path) -> None:
    """Annotated element constraints validate over shifted Stage-2 schemas."""
    path = _account_workbook(tmp_path / "annotated.xlsx")
    bounds = RealBetween(-1.0e15, 1.0e15)
    modules = generate_inverted(
        path,
        _account_bindings(domain=None),
        dynamic_refs=DynamicRefConfig.from_constraints(
            {
                "Data!B2": Annotated[float, bounds],
                "Data!C2": Annotated[float, bounds],
                "Data!D2": Annotated[float, bounds],
            }
        ),
    )
    pkg = load_package(modules, tmp_path, name="annotated_s2")
    stage = pkg.TotalInputs.stage(first_year=2025)
    assert pkg.compute_total(stage.from_defaults()) == pytest.approx(6.0)
    bad = stage.specs.current_account.with_values((1.0e16, 2.0, 3.0))
    with pytest.raises(ValueError, match=r"current_account.*out of domain"):
        stage.bind(current_account=bad)
