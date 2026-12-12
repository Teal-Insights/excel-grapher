"""Formula-header timelines whose outputs extend beyond an input's column window."""

from __future__ import annotations

import subprocess
from pathlib import Path
from typing import Any

import pytest

from excel_grapher import create_dependency_graph
from excel_grapher.evaluator import FormulaEvaluator
from excel_grapher.exporter.inverted_tree import generate_inverted_tree_modules
from excel_grapher.series_bindings import validate_bindings_document
from excel_grapher.series_bindings.workflow import all_series_targets
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    load_package,
    series_entry,
    write_workbook,
)

FIRST = 2024
_REPO_ROOT = Path(__file__).resolve().parents[4]


def _assert_generated_package_typechecks(pkg_dir: Path) -> None:
    public_targets = [
        str(pkg_dir / name) for name in ("api.py", "model.py", "labels.py", "validation.py")
    ]
    for cmd in (
        ["uv", "run", "--no-sync", "ruff", "check", *public_targets],
        [
            "uv",
            "run",
            "--no-sync",
            "ruff",
            "check",
            "--select",
            "F821",
            str(pkg_dir / "internals.py"),
            str(pkg_dir / "data.py"),
        ],
        [
            "uv",
            "run",
            "--no-sync",
            "ty",
            "check",
            "--project",
            str(_REPO_ROOT),
            "--extra-search-path",
            str(pkg_dir.parent),
            "--ignore",
            "unresolved-attribute",
            str(pkg_dir / "api.py"),
            str(pkg_dir / "model.py"),
            str(pkg_dir / "labels.py"),
            str(pkg_dir / "internals.py"),
            str(pkg_dir / "data.py"),
        ],
    ):
        proc = subprocess.run(
            cmd,
            cwd=str(_REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, proc.stdout + proc.stderr


def _write_extended_workbook(path: Path, first_year: int) -> Path:
    return write_workbook(
        path,
        {
            "Input": {
                "A1": first_year,
                "A2": "IMF",
                "B1": "=A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "B2": 10.0,
                "C2": 20.0,
                "D2": 30.0,
            },
            "Ext": {
                "A2": "IMF",
                "A3": "Total",
                "B1": "=Input!B1-1",
                "C1": "=Input!B1",
                "D1": "=Input!C1",
                "E1": "=Input!D1",
                "F1": "=E1+1",
                "B2": "=0",
                "B3": "=0",
                "C2": "=IF(ISNUMBER(Input!B2),Input!B2,0)",
                "D2": "=IF(ISNUMBER(Input!C2),Input!C2,0)",
                "E2": "=IF(ISNUMBER(Input!D2),Input!D2,0)",
                "F2": "=E2*2",
                "C3": "=C2",
                "D3": "=D2",
                "E3": "=E2",
                "F3": "=F2",
            },
        },
        cached_values={
            "Input": {"B1": first_year, "C1": first_year + 1, "D1": first_year + 2},
            "Ext": {
                "B1": first_year - 1,
                "C1": first_year,
                "D1": first_year + 1,
                "E1": first_year + 2,
                "F1": first_year + 3,
            },
        },
    )


def _extended_bindings() -> dict[str, Any]:
    doc = bindings_document(
        series_entry("first_year", "Input!A1", direction="input", dtype="int"),
        {
            "id": "old_debt_service",
            "sheet": "Input",
            "data_range": "Input!B2:D2",
            "layout": "series",
            "input": {},
            "key": ["INSTRUMENT", "TIME_PERIOD"],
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
                        "bind": {"kind": "row_label", "label_column": "A", "read": "string"},
                    },
                    {
                        "id": "TIME_PERIOD",
                        "concept": "TIME_PERIOD",
                        "role": "key",
                        "scope": "cell",
                        "bind": {"kind": "column_header", "header_row": 1, "read": "int"},
                    },
                ],
            },
        },
        {
            "id": "ext_debt_service",
            "sheet": "Ext",
            "data_range": "Ext!B2:F3",
            "layout": "matrix",
            "output": {"compute": {"name": "compute_ext_debt_service"}},
            "key": ["INSTRUMENT", "TIME_PERIOD"],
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
                        "bind": {"kind": "row_label", "label_column": "A", "read": "string"},
                    },
                    {
                        "id": "TIME_PERIOD",
                        "concept": "TIME_PERIOD",
                        "role": "key",
                        "scope": "cell",
                        "bind": {"kind": "column_header", "header_row": 1, "read": "int"},
                    },
                ],
            },
        },
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "INSTRUMENT", "dtype": "string"})
    return doc


def test_extended_prior_and_trailing_years_shift_and_typecheck(tmp_path: Path) -> None:
    """Output with both prior (`t-1`) and trailing (`t+3`) years shifts and passes ruff/ty."""
    template = _write_extended_workbook(tmp_path / "template.xlsx", FIRST)
    document = validate_bindings_document(_extended_bindings())
    graph = create_dependency_graph(
        template, all_series_targets(document, workbook=template), load_values=True
    )
    modules = generate_inverted_tree_modules(
        graph, series_bindings=document, bindings_workbook=template
    )
    pkg_dir = tmp_path / "ext_window_pkg"
    pkg_dir.mkdir()
    for name, src in modules.items():
        (pkg_dir / name).write_text(src, encoding="utf-8")
    _assert_generated_package_typechecks(pkg_dir)

    pkg = load_package(modules, tmp_path, name="ext_window_pkg")
    shifted_year = 2030
    case = _write_extended_workbook(tmp_path / "case.xlsx", shifted_year)
    case_graph = create_dependency_graph(
        case, all_series_targets(document, workbook=case), load_values=True
    )
    model = pkg.Model.from_workbook(case)
    assert model.old_debt_service.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032)
    assert model.ext_debt_service.domain.axis("TIME_PERIOD").keys == (2029, 2030, 2031, 2032, 2033)
    expected = FormulaEvaluator(case_graph).evaluate(
        ["Ext!B2", "Ext!C2", "Ext!D2", "Ext!E2", "Ext!F2", "Ext!F3"]
    )
    assert model.ext_debt_service["IMF", 2029] == pytest.approx(expected["Ext!B2"])
    assert model.ext_debt_service["IMF", 2030] == pytest.approx(expected["Ext!C2"])
    assert model.ext_debt_service["IMF", 2033] == pytest.approx(expected["Ext!F2"])
    assert model.ext_debt_service["Total", 2033] == pytest.approx(expected["Ext!F3"])
