"""Dynamic string formula headers (translations, remaps, matrices, diagonals)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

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


def _document(*series: dict[str, Any]) -> dict[str, Any]:
    document = bindings_document(*series, schema_version="1.22.0")
    known = {item["id"] for item in document["concept_scheme"]["concepts"]}
    for concept in ("COMMODITY", "COUNTRY", "INSTRUMENT"):
        if concept not in known:
            document["concept_scheme"]["concepts"].append({"id": concept, "dtype": "string"})
    return document


def _row(
    series_id: str,
    data_range: str,
    label_column: str,
    *,
    direction: str,
    key: str,
    dtype: str = "float",
) -> dict[str, Any]:
    return series_entry(
        series_id,
        data_range,
        layout="series",
        direction=direction,
        dtype=dtype,
        label_column=label_column,
        key_concept=key,
        key_read="string",
    )


def test_dynamic_string_headers_copy_and_remap_across_languages(tmp_path: Path) -> None:
    """Dynamic string headers follow a Stage-1 language switch while reading static producers."""

    def write_case(path: Path, *, lang: str) -> Path:
        rows = ("Oil", "Gas") if lang == "en" else ("Pétrole", "Gaz")
        return write_workbook(
            path,
            {
                "Inputs": {
                    "Z1": lang,
                    "A2": '=IF($Z$1="en","Oil","Pétrole")',
                    "A3": '=IF($Z$1="en","Gas","Gaz")',
                    "B2": 10.0,
                    "B3": 20.0,
                    "D2": "Crude",
                    "D3": "LNG",
                    "E2": 100.0,
                    "E3": 200.0,
                    "C2": "=B2+E2",
                    "C3": "=B3+E3",
                }
            },
            cached_values={"Inputs": {"A2": rows[0], "A3": rows[1]}},
        )

    template = write_case(tmp_path / "en.xlsx", lang="en")
    doc = _document(
        series_entry(
            "lang",
            "Inputs!Z1",
            direction="input",
            dtype="string",
            domain={"enum": ["en", "fr"]},
        ),
        _row("flags", "Inputs!B2:B3", "A", direction="input", key="COMMODITY"),
        _row("prices", "Inputs!E2:E3", "D", direction="input", key="COMMODITY"),
        _row("total", "Inputs!C2:C3", "A", direction="output", key="COMMODITY"),
    )
    pkg = load_package(generate_inverted(template, doc), tmp_path, name="str_remap_lang")
    assert pkg.Model.STAGE1_INPUTS == ("lang",)

    fr = write_case(tmp_path / "fr.xlsx", lang="fr")
    catalog, _deps, graph = inverted_graph_parts(fr, doc)
    expected = FormulaEvaluator(graph).evaluate(list(catalog.get("total").cells))

    model = pkg.Model.from_workbook(fr)
    assert model.flags.domain.axis("COMMODITY").keys == ("Pétrole", "Gaz")
    assert model.prices.domain.axis("COMMODITY").keys == ("Crude", "LNG")
    assert model.total.domain.axis("COMMODITY").keys == ("Pétrole", "Gaz")
    assert model.total["Pétrole"] == pytest.approx(expected["Inputs!C2"])
    assert model.total["Gaz"] == pytest.approx(expected["Inputs!C3"])


def test_matrix_with_dynamic_string_row_and_dynamic_year_column(tmp_path: Path) -> None:
    """2-D matrix shifts both string rows and integer columns independently."""

    def write_case(path: Path, *, lang: str, first_year: int) -> Path:
        rows = ("Alpha", "Beta") if lang == "en" else ("Public", "Privé")
        return write_workbook(
            path,
            {
                "Inputs": {
                    "Z1": lang,
                    "Z2": first_year,
                    "B1": "=$Z$2",
                    "C1": "=B1+1",
                    "A2": '=IF($Z$1="en","Alpha","Public")',
                    "A3": '=IF($Z$1="en","Beta","Privé")',
                    "B2": 1.0,
                    "C2": 2.0,
                    "B3": 3.0,
                    "C3": 4.0,
                    "B5": "=B2+B3",
                    "C5": "=C2+C3",
                    "B6": "=B2*10",
                    "C6": "=C2*10",
                    "B7": "=B3*10",
                    "C7": "=C3*10",
                    "A6": "=A2",
                    "A7": "=A3",
                }
            },
            cached_values={
                "Inputs": {
                    "B1": first_year,
                    "C1": first_year + 1,
                    "A2": rows[0],
                    "A3": rows[1],
                    "A6": rows[0],
                    "A7": rows[1],
                }
            },
        )

    template = write_case(tmp_path / "mat_en.xlsx", lang="en", first_year=2024)
    row_dim = {
        "id": "INSTRUMENT",
        "concept": "INSTRUMENT",
        "role": "key",
        "scope": "cell",
        "bind": {"kind": "row_label", "label_column": "A", "read": "string"},
    }
    col_dim = {
        "id": "TIME_PERIOD",
        "concept": "TIME_PERIOD",
        "role": "key",
        "scope": "cell",
        "bind": {"kind": "column_header", "header_row": 1, "read": "int"},
    }
    measure = {
        "concept": "OBS_VALUE",
        "dtype": "float",
        "bind": {"kind": "data_cell", "read": "float"},
    }
    doc = _document(
        series_entry("lang", "Inputs!Z1", direction="input", dtype="string"),
        series_entry("first_year", "Inputs!Z2", direction="input", dtype="int"),
        {
            "id": "grid",
            "sheet": "Inputs",
            "data_range": "Inputs!B2:C3",
            "layout": "matrix",
            "input": {},
            "key": ["INSTRUMENT", "TIME_PERIOD"],
            "structure": {"measure": measure, "dimensions": [row_dim, col_dim]},
        },
        {
            "id": "scaled",
            "sheet": "Inputs",
            "data_range": "Inputs!B6:C7",
            "layout": "matrix",
            "output": {"compute": {"name": "compute_scaled"}},
            "key": ["INSTRUMENT", "TIME_PERIOD"],
            "structure": {"measure": measure, "dimensions": [row_dim, col_dim]},
        },
    )
    pkg = load_package(generate_inverted(template, doc), tmp_path, name="str_mat_2d")
    shifted = pkg.Model.stage(lang="fr", first_year=2030).from_defaults()
    assert shifted.scaled.domain.axis("INSTRUMENT").keys == ("Public", "Privé")
    assert shifted.scaled.domain.axis("TIME_PERIOD").keys == (2030, 2031)
    assert shifted.scaled["Public", 2030] == pytest.approx(10.0)
    assert shifted.scaled["Privé", 2031] == pytest.approx(40.0)
