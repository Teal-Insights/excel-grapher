"""Inverted-tree export keeps mixed-case dimension ids, including case-only pairs."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    invoke_public_compute,
    load_package,
    series_entry,
    write_workbook,
)


def _student_count_workbook(tmp_path: Path) -> Path:
    return write_workbook(
        tmp_path / "student_count.xlsx",
        {
            "School": {
                "B1": 6,
                "C1": 7,
                "D1": 8,
                "B2": 10,
                "C2": 11,
                "D2": 12,
                "A3": "=SUM(B2:D2)",
            }
        },
    )


def _student_count_bindings() -> dict[str, Any]:
    counts = series_entry(
        "student_count",
        "School!B2:D2",
        layout="series",
        direction="input",
        header_row=1,
        dtype="int",
        key_concept="GradeLevel",
    )
    counts["structure"]["dimensions"][0]["id"] = "EntryGrade"
    counts["key"] = ["EntryGrade"]
    document = bindings_document(
        counts,
        series_entry("total", "School!A3", layout="scalar", direction="output", dtype="int"),
        schema_version="1.22.0",
    )
    document["concept_scheme"]["concepts"].append({"id": "GradeLevel", "dtype": "int"})
    return document


def _case_pair_workbook(tmp_path: Path) -> Path:
    return write_workbook(
        tmp_path / "case_pair.xlsx",
        {
            "Sheet1": {
                "B1": 2020,
                "C1": 2021,
                "D1": 2022,
                "A2": "x",
                "B2": 1.0,
                "C2": "=B2+1",
                "D2": "=C2+1",
            }
        },
    )


def _case_pair_bindings() -> dict[str, Any]:
    series = {
        "id": "path",
        "sheet": "Sheet1",
        "data_range": "Sheet1!B2:D2",
        "layout": "series",
        "output": {"compute": {"name": "compute_path"}},
        "structure": {
            "measure": {
                "concept": "OBS_VALUE",
                "dtype": "float",
                "bind": {"kind": "data_cell", "read": "float"},
            },
            "dimensions": [
                {
                    "id": "Year",
                    "concept": "Year",
                    "role": "key",
                    "scope": "series",
                    "bind": {"kind": "constant", "value": "x"},
                },
                {
                    "id": "YEAR",
                    "concept": "YEAR",
                    "role": "key",
                    "scope": "cell",
                    "bind": {"kind": "column_header", "header_row": 1, "read": "int"},
                },
            ],
        },
        "key": ["Year", "YEAR"],
    }
    document = bindings_document(series, schema_version="1.22.0")
    document["concept_scheme"]["concepts"].extend(
        [{"id": "Year", "dtype": "string"}, {"id": "YEAR", "dtype": "int"}]
    )
    return document


def _dynamic_case_pair_workbook(tmp_path: Path) -> Path:
    return write_workbook(
        tmp_path / "dynamic_case_pair.xlsx",
        {
            "Inputs": {
                "A1": 2024,
                "B1": "alpha",
                "A2": "=$A$1",
                "B2": "=A2+1",
                "C2": "=B2+1",
                "A3": 1.0,
                "B3": 2.0,
                "C3": 3.0,
                "A4": "=$B$1",
                "B4": '=$B$1&"x"',
                "C4": '=$B$1&"y"',
                "A5": 4.0,
                "B5": 5.0,
                "C5": 6.0,
                "A6": "=SUM(A3:C3)+SUM(A5:C5)",
            }
        },
        cached_values={
            "Inputs": {
                "A2": 2024,
                "B2": 2025,
                "C2": 2026,
                "A4": "alpha",
                "B4": "alphax",
                "C4": "alphay",
            }
        },
    )


def _series_with_header(
    series_id: str,
    data_range: str,
    *,
    header_row: int,
    key_id: str,
    key_read: str,
    dtype: str,
) -> dict[str, Any]:
    return {
        "id": series_id,
        "sheet": "Inputs",
        "data_range": data_range,
        "layout": "series",
        "input": {},
        "structure": {
            "measure": {
                "concept": "OBS_VALUE",
                "dtype": dtype,
                "bind": {"kind": "data_cell", "read": dtype},
            },
            "dimensions": [
                {
                    "id": key_id,
                    "concept": key_id,
                    "role": "key",
                    "scope": "cell",
                    "bind": {
                        "kind": "column_header",
                        "header_row": header_row,
                        "read": key_read,
                    },
                }
            ],
        },
        "key": [key_id],
    }


def _dynamic_case_pair_bindings() -> dict[str, Any]:
    document = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("tag", "Inputs!B1", direction="input", dtype="string"),
        _series_with_header(
            "amounts",
            "Inputs!A3:C3",
            header_row=2,
            key_id="YEAR",
            key_read="int",
            dtype="float",
        ),
        _series_with_header(
            "names",
            "Inputs!A5:C5",
            header_row=4,
            key_id="Year",
            key_read="string",
            dtype="float",
        ),
        series_entry("total", "Inputs!A6", layout="scalar", direction="output"),
        schema_version="1.22.0",
    )
    document["concept_scheme"]["concepts"].extend(
        [{"id": "YEAR", "dtype": "int"}, {"id": "Year", "dtype": "string"}]
    )
    return document


def test_mixed_case_dimension_id_survives_inverted_tree_export(tmp_path: Path) -> None:
    workbook = _student_count_workbook(tmp_path)
    modules = generate_inverted(workbook, _student_count_bindings())
    assert "ENTRYGRADE_AXIS = Axis('EntryGrade'" in modules["data.py"]
    pkg = load_package(modules, tmp_path, name="mixed_case_export")
    axis = pkg.data.STUDENT_COUNT.domain.axes[0]
    assert axis.name == "EntryGrade"
    assert tuple(axis.keys) == (6, 7, 8)
    assert pkg.compute_total.__key__ == ()
    total = invoke_public_compute(
        pkg,
        pkg.compute_total,
        {"student_count": pkg.data.STUDENT_COUNT},
    )
    assert total == 33


def test_case_only_dimension_ids_disambiguate_named_emit_identifiers(tmp_path: Path) -> None:
    workbook = _case_pair_workbook(tmp_path)
    modules = generate_inverted(workbook, _case_pair_bindings())
    data = modules["data.py"]
    internals = modules["internals.py"]
    assert "YEAR_AXIS = Axis('Year'" in data
    assert "YEAR_AXIS_2 = Axis('YEAR'" in data
    assert "def formula(year: str, year_key: int)" in internals
    pkg = load_package(modules, tmp_path, name="case_pair_export")
    assert tuple(axis.name for axis in pkg.data.PATH.domain.axes) == ("Year", "YEAR")
    result = invoke_public_compute(pkg, pkg.compute_path, {})
    assert result[("x", 2020)] == pytest.approx(1.0)
    assert result[("x", 2022)] == pytest.approx(3.0)


def test_case_only_dynamic_axes_disambiguate_label_ids(tmp_path: Path) -> None:
    workbook = _dynamic_case_pair_workbook(tmp_path)
    modules = generate_inverted(workbook, _dynamic_case_pair_bindings())
    labels = modules["labels.py"]
    assert "'year': ('YEAR'" in labels
    assert "'year_2': ('Year'" in labels
    pkg = load_package(modules, tmp_path, name="dynamic_case_pair_export")
    model = pkg.Model.stage_from_defaults().from_defaults()
    assert tuple(model.amounts.domain.axes[0].keys) == (2024, 2025, 2026)
    assert tuple(model.names.domain.axes[0].keys) == ("alpha", "alphax", "alphay")
    shifted = pkg.Model.stage(first_year=2030, tag="beta").from_defaults()
    assert tuple(shifted.amounts.domain.axes[0].keys) == (2030, 2031, 2032)
    assert tuple(shifted.names.domain.axes[0].keys) == ("beta", "betax", "betay")
