"""Dynamic formula-header axis on a 2-D matrix input at any rank."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_grapher.evaluator import FormulaEvaluator
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    inverted_graph_parts,
    load_package,
    series_entry,
    write_workbook,
)


def _service_series() -> dict:
    return {
        "id": "service",
        "sheet": "Inputs",
        "data_range": "Inputs!A10:D11",
        "layout": "series",
        "input": {},
        "structure": {
            "measure": {
                "concept": "OBS_VALUE",
                "dtype": "float",
                "bind": {"kind": "data_cell", "read": "float"},
            },
            "dimensions": [
                {
                    "id": "INSTRUMENT",
                    "concept": "INSTRUMENT",
                    "role": "key",
                    "scope": "cell",
                    "bind": {
                        "kind": "value_map",
                        "values": {"IMF": 10, "IDA": 11},
                        "read": "string",
                    },
                },
                {
                    "id": "TIME_PERIOD",
                    "concept": "TIME_PERIOD",
                    "role": "key",
                    "scope": "cell",
                    "bind": {"kind": "column_header", "header_row": 2, "read": "int"},
                },
            ],
        },
        "key": ["INSTRUMENT", "TIME_PERIOD"],
    }


def _bindings() -> dict:
    document = bindings_document(
        series_entry("origin", "Inputs!A1", direction="input", dtype="int"),
        _service_series(),
        series_entry("path", "Inputs!A5:D5", layout="series", direction="output", header_row=2),
        series_entry("window", "Inputs!A6:B6", layout="series", direction="output", header_row=2),
    )
    document["concept_scheme"]["concepts"].append({"id": "INSTRUMENT", "dtype": "string"})
    return document


def _write(path: Path, origin: int) -> Path:
    sheet: dict[str, object] = {
        "A1": origin,
        "A2": "=A1",
        "B2": "=A2+1",
        "C2": "=B2+1",
        "D2": "=C2+1",
        "A5": "=A10+A11",
        "B5": "=B10+B11",
        "C5": "=C10",
        "D5": "=D10",
        "A6": "=A10+A11",
        "B6": "=B10+B11",
    }
    for column, values in zip("ABCD", ((1, 2), (3, 4), (5, 6), (7, 8)), strict=True):
        sheet[f"{column}10"] = values[0]
        sheet[f"{column}11"] = values[1]
    return write_workbook(
        path,
        {"Inputs": sheet},
        cached_values={
            "Inputs": {"A2": origin, "B2": origin + 1, "C2": origin + 2, "D2": origin + 3}
        },
    )


def test_matrix_input_with_second_axis_dynamic_shifts_cleanly(tmp_path: Path) -> None:
    template = _write(tmp_path / "template.xlsx", 2024)
    document = _bindings()
    pkg = load_package(generate_inverted(template, document), tmp_path, name="matrix_dyn_axis")

    stage = pkg.Model.stage(origin=2030)
    assert stage.specs.service.domain.axis("INSTRUMENT").keys == ("IMF", "IDA")
    assert stage.specs.service.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032, 2033)
    assert stage.specs.service.cells[("IMF", 2030)] == "Inputs!A10"
    assert stage.specs.service.cells[("IDA", 2033)] == "Inputs!D11"

    case = _write(tmp_path / "case.xlsx", 2030)
    catalog, _deps, graph = inverted_graph_parts(case, document)
    expected = FormulaEvaluator(graph).evaluate(
        [*catalog.get("path").cells, *catalog.get("window").cells]
    )

    model = pkg.Model.from_workbook(case)
    assert model.service.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032, 2033)
    assert model.path.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032, 2033)
    assert model.window.domain.axis("TIME_PERIOD").keys == (2030, 2031)
    for (_coord, val), cell in zip(model.path.items(), catalog.get("path").cells, strict=True):
        assert val == pytest.approx(expected[cell])
    for (_coord, val), cell in zip(model.window.items(), catalog.get("window").cells, strict=True):
        assert val == pytest.approx(expected[cell])
    assert dict(model.cells("window")) == {(2030,): "Inputs!A6", (2031,): "Inputs!B6"}
