"""AVERAGEIF in inverted-tree exports including top-left-anchor resizing (#1113)."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_grapher.exporter.inverted_tree.errors import InvertedTreeExportError
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    compute_scalar_cases,
    generate_inverted,
    invoke_public_compute,
    load_package,
    series_entry,
    write_workbook,
)

_CELLS: dict[str, object] = {
    "A1": 1,
    "A2": 2,
    "A3": 2,
    "A4": "b",
    "C1": 10,
    "C2": 20,
    "C3": 5,
    "C4": 7,
    "E1": 2,
}


def _compute(
    tmp_path: Path,
    cells: dict[str, object],
    formula: str,
    *,
    blank_ranges: tuple[str, ...] | None = None,
) -> object:
    all_cells = {**cells, "B9": formula}
    blank_cells = set(cells) - {cell for cell, value in cells.items() if value is not None}
    workbook = write_workbook(tmp_path / "averageif.xlsx", {"Engine": all_cells})
    document = bindings_document(
        *(
            series_entry(f"value_{i}", f"Engine!{cell}", direction="constant")
            for i, cell in enumerate(cells)
            if cell not in blank_cells
        ),
        series_entry("result", "Engine!B9", direction="output"),
    )
    modules = generate_inverted(workbook, document, blank_ranges=blank_ranges)
    package = load_package(modules, tmp_path)
    return invoke_public_compute(package, package.compute_result, {})


_CASES = [
    ("=AVERAGEIF(A1:A4,2,C1:C4)", 12.5),
    ('=AVERAGEIF(A1:A4,">1",C1:C4)', 12.5),
    ('=AVERAGEIF(A1:A3,">1")', 2.0),
    ('=AVERAGEIF(A1:A4,"B",C1:C4)', 7.0),
    ('=AVERAGEIF(A1:A4,"<>2",C1:C4)', 8.5),
    ("=AVERAGEIF(A1:A4,E1,C1:C4)", 12.5),
    ("=AVERAGEIF(A1:A4,99,C1:C4)", "#DIV/0!"),
    ("=AVERAGEIF(A1:A4,2,C1)", 12.5),
    ("=AVERAGEIF(A1:A4,2,C1:C2)", 12.5),
    ("=AVERAGEIF(A1:A4,2,C1:F1)", 12.5),
    ("=AVERAGEIF(A1:A2,2,C1:C4)", 20.0),
    ("=AVERAGEIF(A1:A4,2,C:C)", 12.5),
]


@pytest.fixture(scope="module")
def scalar_results(tmp_path_factory: pytest.TempPathFactory) -> dict[str, object]:
    return compute_scalar_cases(
        tmp_path_factory.mktemp("averageif"), _CELLS, [formula for formula, _ in _CASES]
    )


@pytest.mark.parametrize(
    ("formula", "expected"),
    _CASES,
)
def test_averageif_export(
    scalar_results: dict[str, object], formula: str, expected: float | str
) -> None:
    result = scalar_results[formula]
    if isinstance(expected, str):
        assert result == expected
    else:
        assert result == pytest.approx(expected)


def test_averageif_skips_non_numeric_and_propagates_matched_errors(tmp_path: Path) -> None:
    workbook = write_workbook(
        tmp_path / "averageif_errors.xlsx",
        {
            "Engine": {
                "A2": 2020,
                "A3": 2021,
                "A4": 2022,
                "A5": 2023,
                "B2": "=1+0",
                "B3": "=1/0",
                "B4": "=1+0",
                "B5": "=2+0",
                "C2": "=10+0",
                "C3": "=20+0",
                "C4": '="text"',
                "C5": "=NA()",
                "D2": "=AVERAGEIF(B2:B5,1,C2)",
                "D3": "=AVERAGEIF(B2:B5,2,C2)",
            }
        },
    )
    document = bindings_document(
        series_entry(
            "keys",
            "Engine!B2:B5",
            layout="series",
            direction="internal",
            dtype="string",
            label_column="A",
        ),
        series_entry(
            "vals",
            "Engine!C2:C5",
            layout="series",
            direction="internal",
            dtype="string",
            label_column="A",
        ),
        series_entry("avg_1", "Engine!D2", direction="output"),
        series_entry("avg_2", "Engine!D3", direction="output"),
    )
    modules = generate_inverted(workbook, document)
    assert "xl_averageif(" in modules["internals.py"]
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    assert invoke_public_compute(package, package.compute_avg_1, {}) == pytest.approx(10.0)
    assert invoke_public_compute(package, package.compute_avg_2, {}) == "#N/A"


def test_averageif_copied_down_output_series_with_anchor(tmp_path: Path) -> None:
    workbook = write_workbook(
        tmp_path / "averageif_series.xlsx",
        {
            "Engine": {
                "A1": 1,
                "A2": 2,
                "A3": 2,
                "C1": 10,
                "C2": 20,
                "C3": 5,
                "E1": 2020,
                "E2": 2021,
                "F1": 1,
                "F2": 2,
                "G1": "=AVERAGEIF($A$1:$A$3,F1,$C$1)",
                "G2": "=AVERAGEIF($A$1:$A$3,F2,$C$1)",
            }
        },
    )
    document = bindings_document(
        *(
            series_entry(f"value_{i}", f"Engine!{cell}", direction="constant")
            for i, cell in enumerate(("A1", "A2", "A3", "C1", "C2", "C3", "F1", "F2"))
        ),
        series_entry(
            "result", "Engine!G1:G2", layout="series", direction="output", label_column="E"
        ),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    result = invoke_public_compute(package, package.compute_result, {})
    assert (result[2020], result[2021]) == (pytest.approx(10.0), pytest.approx(12.5))


def test_dynamic_average_range_fails_closed_at_generation(tmp_path: Path) -> None:
    with pytest.raises(InvertedTreeExportError, match="AVERAGEIF range arguments"):
        _compute(tmp_path, _CELLS, "=AVERAGEIF(A1:A4,2,OFFSET(C1,0,0))")
