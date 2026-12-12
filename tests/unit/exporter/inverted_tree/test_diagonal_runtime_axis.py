"""Diagonal bands on dynamic formula-header axes match FormulaEvaluator."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from fastpyxl.utils.cell import column_index_from_string, get_column_letter

from tests.unit.exporter.inverted_tree.helpers import (
    assert_package_matches_evaluator,
    bindings_document,
    generate_inverted,
    load_package,
    write_workbook,
)

_MEASURE = {
    "concept": "OBS_VALUE",
    "dtype": "float",
    "bind": {"kind": "data_cell", "read": "float"},
}


def _header_formulas(
    years: tuple[int, ...], *, anchor_cell: str = "$A$1", row: int = 1
) -> dict[str, str]:
    cells: dict[str, str] = {}
    for index, _year in enumerate(years):
        column = get_column_letter(index + 2)
        if index == 0:
            cells[f"{column}{row}"] = f"={anchor_cell}"
        else:
            previous = get_column_letter(index + 1)
            cells[f"{column}{row}"] = f"={previous}{row}+1"
    return cells


def _header_caches(years: tuple[int, ...], *, row: int = 1) -> dict[str, int]:
    return {f"{get_column_letter(index + 2)}{row}": year for index, year in enumerate(years)}


def _row_formulas(
    years: tuple[int, ...], *, anchor_cell: str = "$Z$2", column: str = "A", start_row: int = 2
) -> dict[str, str]:
    cells: dict[str, str] = {}
    for index, _year in enumerate(years):
        row = start_row + index
        if index == 0:
            cells[f"{column}{row}"] = f"={anchor_cell}"
        else:
            cells[f"{column}{row}"] = f"={column}{row - 1}+1"
    return cells


def _row_label(concept: str, *, column: str = "A") -> dict[str, Any]:
    return {
        "id": concept,
        "concept": concept,
        "role": "key",
        "scope": "cell",
        "bind": {"kind": "row_label", "label_column": column, "read": "int"},
    }


def _column_header(concept: str, *, row: int = 1) -> dict[str, Any]:
    return {
        "id": concept,
        "concept": concept,
        "role": "key",
        "scope": "cell",
        "bind": {"kind": "column_header", "header_row": row, "read": "int"},
    }


def _series(
    series_id: str,
    data_range: str,
    dimensions: list[dict[str, Any]],
    key: list[str],
    *,
    output: bool,
    dtype: str = "float",
) -> dict[str, Any]:
    measure = dict(_MEASURE)
    if dtype != "float":
        measure = {
            "concept": "OBS_VALUE",
            "dtype": dtype,
            "bind": {"kind": "data_cell", "read": dtype},
        }
    entry: dict[str, Any] = {
        "id": series_id,
        "sheet": data_range.split("!", 1)[0],
        "data_range": data_range,
        "layout": "scalar" if not key else "series",
        "structure": {"measure": measure, "dimensions": dimensions},
        "key": key,
    }
    if output:
        entry["output"] = {"compute": {"name": f"compute_{series_id}"}}
    else:
        entry["input"] = {}
    return entry


def _document(*series: dict[str, Any]) -> dict[str, Any]:
    document = bindings_document(*series, schema_version="1.22.0")
    document["concept_scheme"]["concepts"].append({"id": "ISSUANCE_YEAR", "dtype": "int"})
    return document


def _vintage_grid(
    years: tuple[int, ...],
    issued: tuple[int, ...],
    *,
    formula_for: Any,
    label_row: int = 2,
    header_formulas: bool = True,
    row_formulas: bool = False,
) -> tuple[dict[str, object], dict[str, int]]:
    """Build one vintage block: headers, row labels, per-cell formulas, and caches."""
    cells: dict[str, object] = {}
    caches: dict[str, int] = {}
    if header_formulas:
        cells["A1"] = years[0]
        cells.update(_header_formulas(years))
        caches.update(_header_caches(years))
    else:
        for index, year in enumerate(years):
            cells[f"{get_column_letter(index + 2)}1"] = year
    if row_formulas:
        cells["Z2"] = issued[0]
        cells.update(_row_formulas(issued, start_row=label_row))
        caches.update({f"A{label_row + i}": y for i, y in enumerate(issued)})
    else:
        for index, year in enumerate(issued):
            cells[f"A{label_row + index}"] = year
    for row_offset, issuance in enumerate(issued):
        row = label_row + row_offset
        for index, year in enumerate(years):
            column = get_column_letter(index + 2)
            formula = formula_for(year, issuance, column, row)
            if formula is not None:
                cells[f"{column}{row}"] = formula
    return cells, caches


def test_labelled_column_diagonal_compares_year_keys(tmp_path: Path) -> None:
    """A diagonal on a dynamic column axis shifts cleanly without runtime `_ax_` hacks."""
    years = (2024, 2025, 2026, 2027, 2028, 2029)
    issued = (2024, 2025, 2026)

    def formula(year: int, issuance: int, column: str, row: int) -> str | None:
        if year == issuance:
            return "=$Z$1"
        if year > issuance:
            previous = get_column_letter(column_index_from_string(column) - 1)
            return f"={previous}{row}"
        if column == "B" and row == 4:
            return "=99"
        return None

    cells, caches = _vintage_grid(years, issued, formula_for=formula)
    cells["Z1"] = 7
    for index, amount in enumerate((10, 20, 30, 40, 50, 60)):
        cells[f"{get_column_letter(index + 2)}6"] = amount
    path = write_workbook(
        tmp_path / "years.xlsx", {"Sheet": cells}, cached_values={"Sheet": caches}
    )
    period = _column_header("TIME_PERIOD")
    issuance = _row_label("ISSUANCE_YEAR")
    document = _document(
        _series("first_year", "Sheet!A1", [], [], output=False, dtype="int"),
        _series("seed", "Sheet!Z1", [], [], output=False),
        _series("opening", "Sheet!B6:G6", [period], ["TIME_PERIOD"], output=False),
        _series(
            "stock",
            "Sheet!B2:G4",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=True,
        ),
    )
    blanks = ["Sheet!B3", "Sheet!C4"]
    pkg = assert_package_matches_evaluator(
        path, document, tmp_path, "diagonal_year_keys", blank_ranges=blanks
    )
    shifted = pkg.Model.stage(first_year=2030).from_defaults().stock
    assert shifted.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032, 2033, 2034, 2035)
    assert shifted[2024, 2030] == pytest.approx(7)
    assert shifted[2024, 2031] == pytest.approx(7)
    assert shifted[2026, 2030] == pytest.approx(99)


def test_misaligned_labelled_column_uses_key_difference(tmp_path: Path) -> None:
    """A misaligned calendar diagonal matches FormulaEvaluator at snapshot and shifted years."""
    years = tuple(range(2020, 2028))
    issued = (2024, 2025, 2026)

    def formula(year: int, issuance: int, column: str, row: int) -> str:
        del column, row
        if year == issuance:
            return "=$Z$1"
        if year == issuance + 1:
            return "=$Z$1*2"
        return "=0"

    cells, caches = _vintage_grid(years, issued, formula_for=formula)
    cells["Z1"] = 7
    for index, _year in enumerate(years):
        cells[f"{get_column_letter(index + 2)}12"] = float(index)
    path = write_workbook(
        tmp_path / "misaligned.xlsx", {"Sheet": cells}, cached_values={"Sheet": caches}
    )
    period = _column_header("TIME_PERIOD")
    issuance = _row_label("ISSUANCE_YEAR")
    last = get_column_letter(len(years) + 1)
    document = _document(
        _series("first_year", "Sheet!A1", [], [], output=False, dtype="int"),
        _series("seed", "Sheet!Z1", [], [], output=False),
        _series("opening", f"Sheet!B12:{last}12", [period], ["TIME_PERIOD"], output=False),
        _series(
            "stock",
            f"Sheet!B2:{last}4",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=True,
        ),
    )
    pkg = assert_package_matches_evaluator(path, document, tmp_path, "diagonal_misaligned")
    shifted = pkg.Model.stage(first_year=2025).from_defaults().stock
    assert shifted[2024, 2029] == pytest.approx(7)
    assert shifted[2024, 2030] == pytest.approx(14)


def test_labelled_column_open_band_compares_keys(tmp_path: Path) -> None:
    """An open band after the diagonal preserves positional parity on shifted years."""
    years = (2024, 2025, 2026, 2027, 2028)
    issued = (2026, 2027, 2028)

    def formula(year: int, issuance: int, column: str, row: int) -> str:
        source = f"{column}{row - 6}"
        if year == issuance:
            return f"={source}"
        if year > issuance:
            return f"={source}*2"
        return f"={source}*0"

    cells, caches = _vintage_grid(years, issued, formula_for=formula, label_row=8)
    for row_offset, issuance in enumerate(issued):
        cells[f"A{2 + row_offset}"] = issuance
        for index, _year in enumerate(years):
            cells[f"{get_column_letter(index + 2)}{2 + row_offset}"] = float(index + 1)
    path = write_workbook(
        tmp_path / "open_band.xlsx", {"Sheet": cells}, cached_values={"Sheet": caches}
    )
    period = _column_header("TIME_PERIOD")
    issuance = _row_label("ISSUANCE_YEAR")
    document = _document(
        _series("first_year", "Sheet!A1", [], [], output=False, dtype="int"),
        _series(
            "vintage",
            "Sheet!B2:F4",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=False,
        ),
        _series(
            "aged",
            "Sheet!B8:F10",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=True,
        ),
    )
    pkg = assert_package_matches_evaluator(path, document, tmp_path, "diagonal_open_band")
    shifted = pkg.Model.stage(first_year=2030).from_defaults().aged
    assert shifted.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032, 2033, 2034)
    assert shifted[2026, 2032] == pytest.approx(3.0)
    assert shifted[2026, 2033] == pytest.approx(8.0)


def test_labelled_row_diagonal_compares_year_keys(tmp_path: Path) -> None:
    """A dynamic row axis shifts cleanly while preserving diagonal parity."""
    years = (2024, 2025, 2026)
    issued = years

    def formula(year: int, issuance: int, column: str, row: int) -> str:
        if year == issuance:
            return f"={column}{row - 6}"
        return "=0"

    cells, _caches = _vintage_grid(
        years, issued, formula_for=formula, label_row=8, header_formulas=False
    )
    cells["Z2"] = issued[0]
    cells.update(_row_formulas(issued, start_row=2))
    cells.update(_row_formulas(issued, start_row=8))
    for row_offset, _issuance in enumerate(issued):
        for index in range(len(years)):
            cells[f"{get_column_letter(index + 2)}{2 + row_offset}"] = float(index + 1)
    caches = {
        **{f"A{2 + index}": year for index, year in enumerate(issued)},
        **{f"A{8 + index}": year for index, year in enumerate(issued)},
    }
    path = write_workbook(
        tmp_path / "row_axis.xlsx", {"Sheet": cells}, cached_values={"Sheet": caches}
    )
    period = _column_header("TIME_PERIOD")
    issuance = _row_label("ISSUANCE_YEAR")
    document = _document(
        _series("first_issued", "Sheet!Z2", [], [], output=False, dtype="int"),
        _series(
            "vintage",
            "Sheet!B2:D4",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=False,
        ),
        _series(
            "stock",
            "Sheet!B8:D10",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=True,
        ),
    )
    pkg = assert_package_matches_evaluator(path, document, tmp_path, "diagonal_row_axis")
    shifted = pkg.Model.stage(first_issued=2030).from_defaults().stock
    assert shifted.domain.axis("ISSUANCE_YEAR").keys == (2030, 2031, 2032)
    assert shifted[2030, 2024] == pytest.approx(1.0)
    assert shifted[2031, 2025] == pytest.approx(2.0)


def test_two_labelled_axes_compare_positions(tmp_path: Path) -> None:
    """Two dynamic axes both shift independently while preserving diagonal parity."""
    years = (2024, 2025, 2026)

    def formula(year: int, issuance: int, column: str, row: int) -> str:
        if year == issuance:
            return f"={column}{row - 6}"
        return "=0"

    cells, _caches = _vintage_grid(
        years, years, formula_for=formula, label_row=8, header_formulas=False, row_formulas=False
    )
    cells["A1"] = years[0]
    cells["Z2"] = years[0]
    cells.update(_header_formulas(years))
    cells.update(_row_formulas(years, start_row=2))
    cells.update(_row_formulas(years, start_row=8))
    for row_offset in range(len(years)):
        for index in range(len(years)):
            cells[f"{get_column_letter(index + 2)}{2 + row_offset}"] = float(
                row_offset * 10 + index
            )
    caches = {
        **_header_caches(years),
        **{f"A{2 + index}": year for index, year in enumerate(years)},
        **{f"A{8 + index}": year for index, year in enumerate(years)},
    }
    path = write_workbook(
        tmp_path / "both_axes.xlsx", {"Sheet": cells}, cached_values={"Sheet": caches}
    )
    period = _column_header("TIME_PERIOD")
    issuance = _row_label("ISSUANCE_YEAR")
    document = _document(
        _series("first_year", "Sheet!A1", [], [], output=False, dtype="int"),
        _series("first_issued", "Sheet!Z2", [], [], output=False, dtype="int"),
        _series(
            "vintage",
            "Sheet!B2:D4",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=False,
        ),
        _series(
            "stock",
            "Sheet!B8:D10",
            [issuance, period],
            ["ISSUANCE_YEAR", "TIME_PERIOD"],
            output=True,
        ),
    )
    modules = generate_inverted(path, document)
    assert "_ax_" not in modules["internals.py"]
    pkg = load_package(modules, tmp_path, name="diagonal_both_positions")
    shifted = pkg.Model.stage(first_year=2030, first_issued=2040).from_defaults().stock
    assert shifted.domain.axis("ISSUANCE_YEAR").keys == (2040, 2041, 2042)
    assert shifted.domain.axis("TIME_PERIOD").keys == (2030, 2031, 2032)
    assert shifted[2040, 2030] == pytest.approx(0.0)
    assert shifted[2041, 2031] == pytest.approx(11.0)
    assert shifted[2042, 2032] == pytest.approx(22.0)
