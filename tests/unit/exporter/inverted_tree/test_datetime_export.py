"""YEAR, MONTH, and DAY in inverted-tree exports (#1160)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pytest

from excel_grapher.series_bindings.workflow import run_binding_checks
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    invoke_public_compute,
    load_package,
    series_entry,
    write_workbook,
)


def _compute(
    tmp_path: Path,
    cell_value: object,
    formula: str,
    *,
    input_dtype: str = "float",
    output_dtype: str = "int",
) -> object:
    workbook = write_workbook(tmp_path / "dt.xlsx", {"Engine": {"A1": cell_value, "B1": formula}})
    document = bindings_document(
        series_entry("dt", "Engine!A1", direction="constant", dtype=input_dtype),
        series_entry("result", "Engine!B1", direction="output", dtype=output_dtype),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    return invoke_public_compute(package, package.compute_result, {})


@pytest.mark.parametrize(
    "cell_value, input_dtype, formula, expected",
    [
        (datetime(2028, 8, 15), "datetime", "=YEAR(A1)-2017", 11),
        (datetime(2028, 8, 15), "datetime", "=MONTH(A1)", 8),
        (datetime(2028, 8, 15), "datetime", "=DAY(A1)", 15),
        (46980, "float", "=YEAR(A1)-2017", 11),
        (46980.75, "float", "=MONTH(A1)", 8),
        (46980.75, "float", "=DAY(A1)", 15),
        (0, "float", "=YEAR(A1)", 1900),
        (0, "float", "=MONTH(A1)", 1),
        (0, "float", "=DAY(A1)", 0),
        (60, "float", "=YEAR(A1)", 1900),
        (60, "float", "=MONTH(A1)", 2),
        (60, "float", "=DAY(A1)", 29),
        (-1, "float", "=YEAR(A1)", "#NUM!"),
        (-1, "float", "=IFERROR(YEAR(A1),0)", 0),
        ("abc", "string", "=YEAR(A1)", "#VALUE!"),
        ("2028-08-15", "string", "=YEAR(A1)", 2028),
        (datetime(2028, 8, 15), "datetime", "=YEAR(A1+0)", 2028),
        (datetime(2028, 8, 15), "datetime", "=A1+1", 46981),
        (datetime(2028, 8, 15), "datetime", "=YEAR(A1)+A1", 49008),
        (datetime(2028, 8, 15), "datetime", "=YEAR()", "#VALUE!"),
        (datetime(2028, 8, 15), "datetime", "=YEAR(A1,A1)", "#VALUE!"),
        (datetime(2028, 8, 15), "datetime", "=MONTH()", "#VALUE!"),
        (datetime(2028, 8, 15), "datetime", "=DAY(A1,A1)", "#VALUE!"),
    ],
)
def test_year_month_day_export(
    tmp_path: Path,
    cell_value: object,
    input_dtype: str,
    formula: str,
    expected: object,
) -> None:
    assert _compute(tmp_path, cell_value, formula, input_dtype=input_dtype) == expected


def test_issue_1160_maturity_date_runtime_input_and_smoke(tmp_path: Path) -> None:
    """Issue #1160 repro: `=YEAR(maturity_date)-2017` evaluates, overrides, and smoke-tests."""
    workbook = write_workbook(
        tmp_path / "year.xlsx",
        {"S": {"A1": datetime(2028, 8, 15), "B1": "=YEAR(A1)-2017"}},
    )
    document = bindings_document(
        series_entry("maturity_date", "S!A1", direction="input", dtype="datetime"),
        series_entry("remaining_years", "S!B1", direction="output", dtype="int"),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    assert package.compute_remaining_years(package.RemainingYearsInputs.from_defaults()) == 11
    assert (
        invoke_public_compute(
            package,
            package.compute_remaining_years,
            {"maturity_date": datetime(2032, 3, 1)},
        )
        == 15
    )

    bindings_path = tmp_path / "year.bindings.yaml"
    bindings_path.write_text(
        "schema_version: 1.22.0\n"
        "workbook: year.xlsx\n"
        "concept_scheme:\n"
        "  id: t\n"
        "  concepts:\n"
        "    - {id: OBS_VALUE, name: Value, dtype: number}\n"
        "series:\n"
        "  - id: maturity_date\n"
        "    sheet: S\n"
        '    data_range: "S!A1"\n'
        "    layout: scalar\n"
        "    input: {}\n"
        "    structure:\n"
        "      measure: {concept: OBS_VALUE, dtype: datetime, bind: {kind: data_cell, read: datetime}}\n"
        "      dimensions: []\n"
        "    key: []\n"
        "  - id: remaining_years\n"
        "    sheet: S\n"
        '    data_range: "S!B1"\n'
        "    layout: scalar\n"
        "    output: {compute: {name: compute_remaining_years, record_contract: records}}\n"
        "    structure:\n"
        "      measure: {concept: OBS_VALUE, dtype: int, bind: {kind: data_cell, read: int}}\n"
        "      dimensions: []\n"
        "    key: []\n",
        encoding="utf-8",
    )
    checked = run_binding_checks(
        workbook,
        bindings_path,
        module_dir=tmp_path / "issue_1160_smoke_pkg",
        package_name="issue_1160_smoke_pkg",
        smoke_test=True,
    )
    assert checked["report"]["ok"], checked["report"]["issues"]


def test_year_copied_down_a_series(tmp_path: Path) -> None:
    """A formula family using YEAR over a datetime series keeps per-row results."""
    workbook = write_workbook(
        tmp_path / "year_series.xlsx",
        {
            "Engine": {
                "E1": "BondA",
                "E2": "BondB",
                "F1": datetime(2028, 8, 15),
                "F2": datetime(2031, 12, 31),
                "G1": "=YEAR(F1)-2017",
                "G2": "=YEAR(F2)-2017",
            }
        },
    )
    document = bindings_document(
        series_entry(
            "maturities",
            "Engine!F1:F2",
            layout="series",
            direction="input",
            dtype="datetime",
            label_column="E",
            key_read="string",
        ),
        series_entry(
            "remaining",
            "Engine!G1:G2",
            layout="series",
            direction="output",
            dtype="int",
            label_column="E",
            key_read="string",
        ),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    result = package.compute_remaining(package.RemainingInputs.from_defaults())
    assert (result["BondA"], result["BondB"]) == (11, 14)
