"""Constants on dynamic formula-header axes stay static internally and relabel cleanly."""

from __future__ import annotations

import subprocess
from pathlib import Path
from typing import Any

import pytest

from excel_grapher import create_dependency_graph
from excel_grapher.evaluator import FormulaEvaluator
from excel_grapher.exporter.export_runtime.provenance import column_letter
from excel_grapher.exporter.inverted_tree import generate_inverted_tree_modules
from excel_grapher.series_bindings import validate_bindings_document
from excel_grapher.series_bindings.workflow import all_series_targets
from tests.unit.exporter.inverted_tree.helpers import (
    generate_inverted,
    inverted_graph_parts,
    load_package,
    series_entry,
    write_workbook,
)
from tests.unit.exporter.inverted_tree.test_sparse_domain_emit import _ragged_labelled_bindings

_REPO_ROOT = Path(__file__).resolve().parents[4]

FIRST_YEAR = 2011
LAST_YEAR = 2044
SNAPSHOT = (2018, 2019, 2020, 2021, 2022)
HEADER_ROW = 7
INPUT_ROW = 8
CONSTANT_ROW = 9
OUTPUT_ROW = 10


def _year_column(year: int) -> str:
    return column_letter(year - FIRST_YEAR + 2)


def _write_year_shift_workbook(
    path: Path,
    first_year: int,
    *,
    input_offset: float = 0.0,
) -> Path:
    cells: dict[str, object] = {"A1": first_year}
    caches: dict[str, object] = {}
    previous = ""
    for offset in range(LAST_YEAR - FIRST_YEAR + 1):
        column = column_letter(offset + 2)
        header = f"{column}{HEADER_ROW}"
        shifted = first_year + offset
        cells[header] = "=$A$1" if offset == 0 else f"={previous}+1"
        caches[header] = shifted
        cells[f"{column}{INPUT_ROW}"] = input_offset
        previous = header
    for index, year in enumerate(SNAPSHOT, start=1):
        column = _year_column(year)
        cells[f"{column}{CONSTANT_ROW}"] = float(index)
        cells[f"{column}{OUTPUT_ROW}"] = f"={column}{CONSTANT_ROW}+{column}{INPUT_ROW}"
    first_col = _year_column(SNAPSHOT[0])
    last_col = _year_column(SNAPSHOT[-1])
    cells["A12"] = f"=SUM({first_col}{CONSTANT_ROW}:{last_col}{CONSTANT_ROW})"
    cells["B12"] = f"=${first_col}${CONSTANT_ROW}"
    cells["C12"] = f"=INDEX({first_col}{CONSTANT_ROW}:{last_col}{CONSTANT_ROW},3)"
    return write_workbook(path, {"Input": cells}, cached_values={"Input": caches})


def _dimension(axis_id: str, *, header_row: int = HEADER_ROW, read: str = "int") -> dict[str, Any]:
    return {
        "id": axis_id,
        "concept": axis_id,
        "role": "key",
        "scope": "cell",
        "bind": {"kind": "column_header", "header_row": header_row, "read": read},
    }


def _measure() -> dict[str, Any]:
    return {
        "concept": "OBS_VALUE",
        "dtype": "float",
        "bind": {"kind": "data_cell", "read": "float"},
    }


def _year_shift_bindings(
    *,
    account_id: str = "current_account",
    deflator_id: str = "us_deflator",
    include_extras: bool = False,
) -> dict[str, Any]:
    span = f"{_year_column(FIRST_YEAR)}{INPUT_ROW}:{_year_column(LAST_YEAR)}{INPUT_ROW}"
    window = f"{_year_column(SNAPSHOT[0])}{CONSTANT_ROW}:{_year_column(SNAPSHOT[-1])}{CONSTANT_ROW}"
    output = f"{_year_column(SNAPSHOT[0])}{OUTPUT_ROW}:{_year_column(SNAPSHOT[-1])}{OUTPUT_ROW}"
    series: list[dict[str, Any]] = [
        series_entry("first_year", "Input!A1", direction="input", dtype="int"),
        {
            "id": account_id,
            "sheet": "Input",
            "data_range": f"Input!{span}",
            "layout": "series",
            "input": {},
            "key": ["TIME_PERIOD"],
            "structure": {"measure": _measure(), "dimensions": [_dimension("TIME_PERIOD")]},
        },
        {
            "id": deflator_id,
            "sheet": "Input",
            "data_range": f"Input!{window}",
            "layout": "series",
            "constant": {},
            "key": ["TIME_PERIOD"],
            "structure": {"measure": _measure(), "dimensions": [_dimension("TIME_PERIOD")]},
        },
        {
            "id": "deflator_path",
            "sheet": "Input",
            "data_range": f"Input!{output}",
            "layout": "series",
            "output": {"compute": {"name": "compute_deflator_path"}},
            "key": ["TIME_PERIOD"],
            "structure": {"measure": _measure(), "dimensions": [_dimension("TIME_PERIOD")]},
        },
    ]
    if include_extras:
        series.extend(
            [
                series_entry("window_sum", "Input!A12", direction="output"),
                series_entry("pinned_first", "Input!B12", direction="output"),
                series_entry("indexed_third", "Input!C12", direction="output"),
            ]
        )
    return {
        "schema_version": "1.22.0",
        "concept_scheme": {
            "id": "year_shift",
            "concepts": [
                {"id": "TIME_PERIOD", "dtype": "int"},
                {"id": "OBS_VALUE", "dtype": "number"},
            ],
        },
        "series": series,
    }


def test_formula_header_constant_window_survives_axis_shifts(tmp_path: Path) -> None:
    """Constants on shifted dynamic axes match FormulaEvaluator across arbitrary shifts."""
    template = _write_year_shift_workbook(tmp_path / "template.xlsx", FIRST_YEAR)
    document = validate_bindings_document(_year_shift_bindings(include_extras=True))
    graph = create_dependency_graph(
        template, all_series_targets(document, workbook=template), load_values=True
    )
    modules = generate_inverted_tree_modules(
        graph, series_bindings=document, bindings_workbook=template
    )
    pkg = load_package(modules, tmp_path, name="yearshift")

    assert pkg.data.US_DEFLATOR.domain.axis("TIME_PERIOD").keys == SNAPSHOT
    template_model = pkg.Model.from_workbook(template)
    assert template_model.deflator_path.domain.axis("TIME_PERIOD").keys == SNAPSHOT
    assert tuple(v for _c, v in template_model.deflator_path.items()) == (1.0, 2.0, 3.0, 4.0, 5.0)
    assert template_model.window_sum == pytest.approx(15.0)
    assert template_model.pinned_first == pytest.approx(1.0)
    assert template_model.indexed_third == pytest.approx(3.0)

    for delta, input_offset in ((1, 0.0), (-2, 10.0), (19, 0.5)):
        case = _write_year_shift_workbook(
            tmp_path / f"shifted_{delta}.xlsx", FIRST_YEAR + delta, input_offset=input_offset
        )
        case_graph = create_dependency_graph(
            case, all_series_targets(document, workbook=case), load_values=True
        )
        deflator_cells = [f"Input!{_year_column(year)}{OUTPUT_ROW}" for year in SNAPSHOT]
        expected = FormulaEvaluator(case_graph).evaluate(
            [*deflator_cells, "Input!A12", "Input!B12", "Input!C12"]
        )

        model = pkg.Model.from_workbook(case)
        expected_years = tuple(year + delta for year in SNAPSHOT)
        assert model.deflator_path.domain.axis("TIME_PERIOD").keys == expected_years
        for (_coord, value), cell in zip(model.deflator_path.items(), deflator_cells, strict=True):
            assert value == pytest.approx(expected[cell])
        assert model.window_sum == pytest.approx(expected["Input!A12"])
        assert model.pinned_first == pytest.approx(expected["Input!B12"])
        assert model.indexed_third == pytest.approx(expected["Input!C12"])

        bundle = pkg.DeflatorPathInputs.from_workbook(case)
        via_compute = pkg.compute_deflator_path(bundle)
        assert list(via_compute.items()) == list(model.deflator_path.items())

        cells = dict(model.cells("us_deflator"))
        assert tuple(cells) == tuple((year,) for year in expected_years)
        assert cells[(expected_years[0],)] == f"Input!{_year_column(SNAPSHOT[0])}{CONSTANT_ROW}"


def test_constant_overrides_work_on_shifted_axis(tmp_path: Path) -> None:
    """`data.overrides` swaps static constant values while outputs still relabel onto Stage 1."""
    template = _write_year_shift_workbook(tmp_path / "template.xlsx", FIRST_YEAR)
    shifted = _write_year_shift_workbook(tmp_path / "shifted.xlsx", FIRST_YEAR + 1)
    pkg = load_package(
        generate_inverted(template, _year_shift_bindings()),
        tmp_path,
        name="yearshift_overrides",
    )

    doubled = pkg.data.US_DEFLATOR.with_values((2.0, 4.0, 6.0, 8.0, 10.0))
    with pkg.data.overrides(US_DEFLATOR=doubled):
        got = pkg.Model.from_workbook(shifted).deflator_path
        assert got.domain.axis("TIME_PERIOD").keys == (2019, 2020, 2021, 2022, 2023)
        assert tuple(v for _c, v in got.items()) == (2.0, 4.0, 6.0, 8.0, 10.0)


def test_ragged_matrix_constant_shifts_output_and_cells(tmp_path: Path) -> None:
    """Shifted dynamic years preserve ragged constant positions and per-year outputs."""
    workbook = write_workbook(
        tmp_path / "ragged_labelled_pos.xlsx",
        {
            "Origin": {"A1": 2017},
            "Data": {
                "B1": "=Origin!A1",
                "C1": "=B1+1",
                "D1": "=C1+1",
                "A4": "outstanding",
                "B4": 10.0,
                "C4": 20.0,
                "D4": 30.0,
                "A5": "short",
                "B5": 1.0,
                "C5": 2.0,
                "E4": "=1*B4+2*C4+3*D4+4*B5+5*C5",
                "B6": "=B4+B5",
                "C6": "=C4+C5",
                "D6": "=D4",
            },
        },
        cached_values={"Data": {"B1": 2017, "C1": 2018, "D1": 2019}},
    )
    document = _ragged_labelled_bindings()
    document["series"].append(
        series_entry(
            "annual_stock", "Data!B6:D6", layout="series", direction="output", header_row=1
        )
    )
    pkg = load_package(generate_inverted(workbook, document), tmp_path, name="ragged_const_shift")
    catalog, _deps, graph = inverted_graph_parts(workbook, document)
    graph.set_node_value("Origin!A1", 2025)
    annual_cells = list(catalog.get("annual_stock").cells)
    expected = FormulaEvaluator(graph).evaluate(["Data!E4", *annual_cells])

    shifted_model = pkg.Model(first_year=2025)
    assert shifted_model.total == pytest.approx(expected["Data!E4"])
    assert shifted_model.annual_stock.domain.axis("TIME_PERIOD").keys == (2025, 2026, 2027)
    assert list(shifted_model.annual_stock.items()) == [
        (coord, pytest.approx(expected[cell]))
        for coord, cell in zip(shifted_model.annual_stock.domain, annual_cells, strict=True)
    ]
    stock_cells = dict(shifted_model.cells("stock"))
    assert ("short", 2027) not in stock_cells
    assert stock_cells[("outstanding", 2025)] == "Data!B4"


def test_recurrence_group_and_matrix_constants_on_formula_axes(tmp_path: Path) -> None:
    """A 2-D constant on dynamic axes aligns cleanly inside a mutually recursive scan."""

    def write_case(path: Path, *, lang: str, first_year: int) -> Path:
        rows = ("Alpha", "Beta") if lang == "en" else ("Public", "Private")
        return write_workbook(
            path,
            {
                "Inputs": {
                    "Z1": lang,
                    "Z2": first_year,
                    "B1": "=$Z$2",
                    "C1": "=B1+1",
                    "D1": "=C1+1",
                    "A2": '=IF($Z$1="en","Alpha","Public")',
                    "A3": '=IF($Z$1="en","Beta","Private")',
                    "B2": 1.0,
                    "C2": 2.0,
                    "D2": 3.0,
                    "B3": 4.0,
                    "C3": 5.0,
                    "D3": 6.0,
                    "F2": '=IF($Z$1="en","Beta","Private")',
                    "F3": '=IF($Z$1="en","Alpha","Public")',
                    "G2": 100.0,
                    "H2": 200.0,
                    "G3": 10.0,
                    "H3": 20.0,
                    "C5": "=G3+C2",
                    "D5": "=C6+H3+D2",
                    "C6": "=C5+G2+C3",
                    "D6": "=D5+H2+D3",
                }
            },
            cached_values={
                "Inputs": {
                    "B1": first_year,
                    "C1": first_year + 1,
                    "D1": first_year + 2,
                    "A2": rows[0],
                    "A3": rows[1],
                    "F2": rows[1],
                    "F3": rows[0],
                }
            },
        )

    template = write_case(tmp_path / "scan_template.xlsx", lang="en", first_year=2020)
    document = {
        "schema_version": "1.22.0",
        "concept_scheme": {
            "id": "matrix_scan",
            "concepts": [
                {"id": "SECTOR", "dtype": "string"},
                {"id": "TIME_PERIOD", "dtype": "int"},
                {"id": "OBS_VALUE", "dtype": "number"},
            ],
        },
        "series": [
            series_entry("lang", "Inputs!Z1", direction="input", dtype="string"),
            series_entry("first_year", "Inputs!Z2", direction="input", dtype="int"),
            {
                "id": "flows",
                "sheet": "Inputs",
                "data_range": "Inputs!B2:D3",
                "layout": "matrix",
                "input": {},
                "key": ["SECTOR", "TIME_PERIOD"],
                "structure": {
                    "measure": _measure(),
                    "dimensions": [
                        {
                            "id": "SECTOR",
                            "concept": "SECTOR",
                            "role": "key",
                            "scope": "cell",
                            "bind": {"kind": "row_label", "label_column": "A", "read": "string"},
                        },
                        _dimension("TIME_PERIOD", header_row=1),
                    ],
                },
            },
            {
                "id": "stocks",
                "sheet": "Inputs",
                "data_range": "Inputs!G2:H3",
                "layout": "matrix",
                "constant": {},
                "key": ["SECTOR", "TIME_PERIOD"],
                "structure": {
                    "measure": _measure(),
                    "dimensions": [
                        {
                            "id": "SECTOR",
                            "concept": "SECTOR",
                            "role": "key",
                            "scope": "cell",
                            "bind": {"kind": "row_label", "label_column": "F", "read": "string"},
                        },
                        {
                            "id": "TIME_PERIOD",
                            "concept": "TIME_PERIOD",
                            "role": "key",
                            "scope": "cell",
                            "bind": {
                                "kind": "value_map",
                                "values": {2021: "G", 2022: "H"},
                                "read": "int",
                            },
                        },
                    ],
                },
            },
            series_entry(
                "path_alpha", "Inputs!C5:D5", layout="series", direction="output", header_row=1
            ),
            series_entry(
                "path_beta", "Inputs!C6:D6", layout="series", direction="output", header_row=1
            ),
        ],
    }
    pkg = load_package(generate_inverted(template, document), tmp_path, name="matrix_scan")
    shifted = write_case(tmp_path / "scan_shifted.xlsx", lang="fr", first_year=2025)
    shifted_catalog, _deps, shifted_graph = inverted_graph_parts(shifted, document)
    expected = FormulaEvaluator(shifted_graph).evaluate(
        [*shifted_catalog.get("path_alpha").cells, *shifted_catalog.get("path_beta").cells]
    )

    model = pkg.Model.from_workbook(shifted)
    assert model.path_alpha.domain.axis("TIME_PERIOD").keys == (2026, 2027)
    assert model.path_beta.domain.axis("TIME_PERIOD").keys == (2026, 2027)
    for (_c, value), cell in zip(
        model.path_alpha.items(), shifted_catalog.get("path_alpha").cells, strict=True
    ):
        assert value == pytest.approx(expected[cell])
    for (_c, value), cell in zip(
        model.path_beta.items(), shifted_catalog.get("path_beta").cells, strict=True
    ):
        assert value == pytest.approx(expected[cell])


def test_generated_long_name_staged_package_passes_ruff_and_ty(tmp_path: Path) -> None:
    """Long LIC-DSF-style series ids wrap cleanly for ruff check and ty check."""
    template = _write_year_shift_workbook(tmp_path / "template.xlsx", FIRST_YEAR)
    document = _year_shift_bindings(
        account_id="input3_input_3_macro_current_account",
        deflator_id="input3_private_external_debt_stock_historical_override",
    )
    modules = generate_inverted(template, document)
    package = tmp_path / "long_const_lint"
    package.mkdir()
    for filename, content in modules.items():
        (package / filename).write_text(content, encoding="utf-8")

    targets = [str(package / name) for name in ("api.py", "model.py", "labels.py", "validation.py")]
    check = subprocess.run(
        ["uv", "run", "--no-sync", "ruff", "check", *targets],
        cwd=str(_REPO_ROOT),
        capture_output=True,
        text=True,
        check=False,
    )
    assert check.returncode == 0, check.stdout + check.stderr

    undefined = subprocess.run(
        [
            "uv",
            "run",
            "--no-sync",
            "ruff",
            "check",
            "--select",
            "F821",
            str(package / "internals.py"),
            str(package / "data.py"),
        ],
        cwd=str(_REPO_ROOT),
        capture_output=True,
        text=True,
        check=False,
    )
    assert undefined.returncode == 0, undefined.stdout + undefined.stderr

    ty = subprocess.run(
        [
            "uv",
            "run",
            "--no-sync",
            "ty",
            "check",
            "--extra-search-path",
            str(tmp_path),
            "--project",
            str(_REPO_ROOT),
            "--ignore",
            "unresolved-attribute",
            str(package / "api.py"),
            str(package / "model.py"),
            str(package / "labels.py"),
            str(package / "internals.py"),
            str(package / "data.py"),
        ],
        cwd=str(_REPO_ROOT),
        capture_output=True,
        text=True,
        check=False,
    )
    assert ty.returncode == 0, ty.stdout + ty.stderr
