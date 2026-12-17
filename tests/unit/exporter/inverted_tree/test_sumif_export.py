"""SUMIF in inverted-tree exports (#1103)."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_grapher.exporter.inverted_tree.errors import InvertedTreeExportError
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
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
    workbook = write_workbook(tmp_path / "sumif.xlsx", {"Engine": all_cells})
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


@pytest.mark.parametrize(
    "formula, expected",
    [
        ("=SUMIF(A1:A4,2,C1:C4)", 25.0),
        ('=SUMIF(A1:A4,">1",C1:C4)', 25.0),
        ('=SUMIF(A1:A3,">1")', 4.0),
        ('=SUMIF(A1:A4,"B",C1:C4)', 7.0),
        ('=SUMIF(A1:A4,"<>2",C1:C4)', 17.0),
        ("=SUMIF(A1:A4,E1,C1:C4)", 25.0),
        ("=SUMIF(A1:A4,99,C1:C4)", 0.0),
    ],
)
def test_sumif_export(tmp_path: Path, formula: str, expected: float) -> None:
    assert _compute(tmp_path, _CELLS, formula) == pytest.approx(expected)


def test_blank_range_cells_keep_rows_paired(tmp_path: Path) -> None:
    """A declared blank inside the criteria range must not shift `sum_range` rows."""
    cells: dict[str, object] = {"A1": 1, "A2": None, "A3": 1, "C1": 10, "C2": 20, "C3": 30}
    result = _compute(tmp_path, cells, '=SUMIF(A1:A3,"",C1:C3)', blank_ranges=("Engine!A2",))
    assert result == pytest.approx(20.0)


@pytest.mark.parametrize("sum_range", ["C1:C3", "C1:F1"], ids=["shorter", "transposed"])
def test_mismatched_sum_range_fails_closed_at_generation(tmp_path: Path, sum_range: str) -> None:
    with pytest.raises(InvertedTreeExportError, match="SUMIF sum_range shape"):
        _compute(tmp_path, _CELLS, f"=SUMIF(A1:A4,2,{sum_range})")


def test_runtime_helper_ignores_errors_in_unmatched_rows() -> None:
    from excel_grapher.exporter.inverted_tree.excel import xl_sumif

    assert xl_sumif((1, "#DIV/0!", 2), 2, (10, "#N/A", 5)) == 5.0


def test_sumif_copied_down_an_output_series(tmp_path: Path) -> None:
    """A formula family with a relative criteria cell keeps per-row results."""
    workbook = write_workbook(
        tmp_path / "sumif_series.xlsx",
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
                "G1": "=SUMIF($A$1:$A$3,F1,$C$1:$C$3)",
                "G2": "=SUMIF($A$1:$A$3,F2,$C$1:$C$3)",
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
    assert (result[2020], result[2021]) == (pytest.approx(10.0), pytest.approx(25.0))
