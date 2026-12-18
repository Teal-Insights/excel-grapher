"""SEARCH in inverted-tree exports (#1111)."""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    invoke_public_compute,
    load_package,
    series_entry,
    write_workbook,
)


def _compute(tmp_path: Path, within: object, formula: str) -> object:
    workbook = write_workbook(tmp_path / "search.xlsx", {"Engine": {"A1": within, "B1": formula}})
    document = bindings_document(
        series_entry("within", "Engine!A1", direction="constant"),
        series_entry("result", "Engine!B1", direction="output"),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    return invoke_public_compute(package, package.compute_result, {})


@pytest.mark.parametrize(
    "within, formula, expected",
    [
        ("Total Revenue", '=SEARCH("rev",A1)', 7),
        ("Total Revenue", '=SEARCH("t*l",A1,2)', 3),
        ("a*b", '=SEARCH("~*",A1)', 2),
        ("abc", '=SEARCH("z",A1)', "#VALUE!"),
        ("abc", '=SEARCH("a",A1,4)', "#VALUE!"),
        ("abc", '=IFERROR(SEARCH("z",A1),-1)', -1),
        ("abc", '=ISNUMBER(SEARCH("B",A1))', True),
        ("abc", '=IF(ISNUMBER(SEARCH("z",A1)),"yes","no")', "no"),
        (2010, "=SEARCH(1,A1)", 3),
    ],
)
def test_search_export(tmp_path: Path, within: object, formula: str, expected: object) -> None:
    assert _compute(tmp_path, within, formula) == expected


def test_search_copied_down_an_output_series(tmp_path: Path) -> None:
    """A formula family with a relative `within_text` cell keeps per-row results."""
    workbook = write_workbook(
        tmp_path / "search_series.xlsx",
        {
            "Engine": {
                "E1": 2020,
                "E2": 2021,
                "F1": "Gross debt",
                "F2": "Net DEBT ratio",
                "G1": '=SEARCH("debt",F1)',
                "G2": '=SEARCH("debt",F2)',
            }
        },
    )
    document = bindings_document(
        series_entry(
            "names",
            "Engine!F1:F2",
            layout="series",
            direction="constant",
            dtype="string",
            label_column="E",
        ),
        series_entry(
            "result", "Engine!G1:G2", layout="series", direction="output", label_column="E"
        ),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    result = invoke_public_compute(package, package.compute_result, {})
    assert (result[2020], result[2021]) == (7, 5)


def test_search_with_runtime_input_and_left(tmp_path: Path) -> None:
    """SEARCH over a dynamic runtime input composes cleanly with LEFT/IFERROR."""
    workbook = write_workbook(
        tmp_path / "search_input.xlsx",
        {
            "Engine": {
                "A1": "Gross debt",
                "B1": '=IFERROR(LEFT(A1,SEARCH(" ",A1)-1),A1)',
            }
        },
    )
    document = bindings_document(
        series_entry("label", "Engine!A1", direction="input", dtype="string"),
        series_entry("prefix", "Engine!B1", direction="output", dtype="string"),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    assert invoke_public_compute(package, package.compute_prefix, {"label": "Net revenue"}) == "Net"
    assert invoke_public_compute(package, package.compute_prefix, {"label": "EBITDA"}) == "EBITDA"
