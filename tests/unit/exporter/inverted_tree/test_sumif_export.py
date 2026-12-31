"""SUMIF in inverted-tree exports (#1103)."""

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


_CASES = [
    ("=SUMIF(A1:A4,2,C1:C4)", 25.0),
    ('=SUMIF(A1:A4,">1",C1:C4)', 25.0),
    ('=SUMIF(A1:A3,">1")', 4.0),
    ('=SUMIF(A1:A4,"B",C1:C4)', 7.0),
    ('=SUMIF(A1:A4,"<>2",C1:C4)', 17.0),
    ("=SUMIF(A1:A4,E1,C1:C4)", 25.0),
    ("=SUMIF(A1:A4,99,C1:C4)", 0.0),
]

_RESIZED_CASES = [
    ("=SUMIF(A1:A4,2,C1)", 25.0),
    ("=SUMIF(A1:A4,2,C1:C2)", 25.0),
    ("=SUMIF(A1:A4,2,C1:F1)", 25.0),
    ("=SUMIF(A1:A2,2,C1:C4)", 20.0),
    ("=SUMIF(A1:A4,2,C:C)", 25.0),
]


@pytest.fixture(scope="module")
def scalar_results(tmp_path_factory: pytest.TempPathFactory) -> dict[str, object]:
    return compute_scalar_cases(
        tmp_path_factory.mktemp("sumif"),
        _CELLS,
        [formula for formula, _ in _CASES + _RESIZED_CASES],
    )


@pytest.mark.parametrize(
    ("formula", "expected"),
    _CASES,
)
def test_sumif_export(scalar_results: dict[str, object], formula: str, expected: float) -> None:
    assert scalar_results[formula] == pytest.approx(expected)


def test_blank_range_cells_keep_rows_paired(tmp_path: Path) -> None:
    """A declared blank inside the criteria range must not shift `sum_range` rows."""
    cells: dict[str, object] = {"A1": 1, "A2": None, "A3": 1, "C1": 10, "C2": 20, "C3": 30}
    result = _compute(tmp_path, cells, '=SUMIF(A1:A3,"",C1:C3)', blank_ranges=("Engine!A2",))
    assert result == pytest.approx(20.0)


@pytest.mark.parametrize(
    ("formula", "expected"),
    _RESIZED_CASES,
    ids=["anchor_only", "truncated", "transposed", "oversized", "whole_col_target"],
)
def test_resized_sum_range_export(
    scalar_results: dict[str, object], formula: str, expected: float
) -> None:
    """Mismatched static `sum_range` resizes from its top-left cell to `range`'s shape."""
    assert scalar_results[formula] == pytest.approx(expected)


def test_resized_anchor_covers_bound_series_view(tmp_path: Path) -> None:
    """Single-cell anchor `C2` resized to `B2:B5` lowers as `view(...)` over bound `vals`."""
    workbook = write_workbook(
        tmp_path / "sumif_resize_view.xlsx",
        {
            "Engine": {
                "A2": 2020,
                "A3": 2021,
                "A4": 2022,
                "A5": 2023,
                "B2": 1,
                "B3": 2,
                "B4": 2,
                "B5": 3,
                "C2": 10,
                "C3": 20,
                "C4": 5,
                "C5": 7,
                "D2": "=SUMIF(B2:B5,2,C2)",
            }
        },
    )
    document = bindings_document(
        series_entry(
            "keys", "Engine!B2:B5", layout="series", direction="constant", label_column="A"
        ),
        series_entry("vals", "Engine!C2:C5", layout="series", direction="input", label_column="A"),
        series_entry("result", "Engine!D2", direction="output"),
    )
    modules = generate_inverted(workbook, document)
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    assert invoke_public_compute(
        package, package.compute_result, {"vals": package.data.VALS}
    ) == pytest.approx(25.0)
    assert invoke_public_compute(
        package,
        package.compute_result,
        {"vals": package.data.VALS.with_nested((100.0, 200.0, 50.0, 70.0))},
    ) == pytest.approx(250.0)


def test_resized_anchor_bound_separately_from_tail_and_unbound_tail_fails_closed(
    tmp_path: Path,
) -> None:
    """Anchor `C1` bound separately from `C2:C4` works; missing binding in `C2:C4` fails closed."""
    workbook = write_workbook(
        tmp_path / "sumif_split_anchor.xlsx",
        {
            "Engine": {
                "A1": 1,
                "A2": 2,
                "A3": 2,
                "C1": 10,
                "C2": 20,
                "C3": 5,
                "E2": 2021,
                "E3": 2022,
                "B9": "=SUMIF(A1:A3,2,C1)",
            }
        },
    )
    split_doc = bindings_document(
        series_entry("a1", "Engine!A1", direction="constant"),
        series_entry("a2", "Engine!A2", direction="constant"),
        series_entry("a3", "Engine!A3", direction="constant"),
        series_entry("c1", "Engine!C1", direction="constant"),
        series_entry(
            "c_tail", "Engine!C2:C3", layout="series", direction="constant", label_column="E"
        ),
        series_entry("result", "Engine!B9", direction="output"),
    )
    package = load_package(generate_inverted(workbook, split_doc), tmp_path)
    assert invoke_public_compute(package, package.compute_result, {}) == pytest.approx(25.0)

    unbound_doc = bindings_document(
        series_entry("a1", "Engine!A1", direction="constant"),
        series_entry("a2", "Engine!A2", direction="constant"),
        series_entry("a3", "Engine!A3", direction="constant"),
        series_entry("c1", "Engine!C1", direction="constant"),
        series_entry("result", "Engine!B9", direction="output"),
    )
    with pytest.raises(InvertedTreeExportError):
        generate_inverted(workbook, unbound_doc)


def test_oversized_and_transposed_unused_tail_need_not_be_bound(tmp_path: Path) -> None:
    """Cells outside the resized target footprint (e.g. `C3`, `D1`) are neither bound nor read."""
    workbook = write_workbook(
        tmp_path / "sumif_unused_tail.xlsx",
        {
            "Engine": {
                "A1": 1,
                "A2": 2,
                "C1": 10,
                "C2": 20,
                "C3": "=1/0",
                "D1": "=1/0",
                "B9": "=SUMIF(A1:A2,2,C1:C3)",
                "B10": "=SUMIF(A1:A2,2,C1:D1)",
            }
        },
    )
    document = bindings_document(
        series_entry("a1", "Engine!A1", direction="constant"),
        series_entry("a2", "Engine!A2", direction="constant"),
        series_entry("c1", "Engine!C1", direction="constant"),
        series_entry("c2", "Engine!C2", direction="constant"),
        series_entry("res_over", "Engine!B9", direction="output"),
        series_entry("res_trans", "Engine!B10", direction="output"),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    assert invoke_public_compute(package, package.compute_res_over, {}) == pytest.approx(20.0)
    assert invoke_public_compute(package, package.compute_res_trans, {}) == pytest.approx(20.0)


def test_dynamic_sum_range_fails_closed_at_generation(tmp_path: Path) -> None:
    with pytest.raises(InvertedTreeExportError, match="SUMIF range arguments"):
        _compute(tmp_path, _CELLS, "=SUMIF(A1:A4,2,OFFSET(C1,0,0))")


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


def test_bound_series_view_propagates_matched_error_and_skips_unmatched_errors(
    tmp_path: Path,
) -> None:
    """Errors stored inside a `view(...)` series must propagate when matched and skip otherwise."""
    workbook = write_workbook(
        tmp_path / "sumif_view_errors.xlsx",
        {
            "Engine": {
                "A2": 2020,
                "A3": 2021,
                "A4": 2022,
                "A5": 2023,
                "B2": "=1+0",
                "B3": "=1/0",
                "B4": "=2+0",
                "B5": '="b"',
                "C2": "=10+0",
                "C3": "=20+0",
                "C4": "=NA()",
                "C5": "=7+0",
                "D2": "=SUMIF(B2:B5,1,C2:C5)",
                "D3": '=SUMIF(B2:B5,"<>2",C2:C5)',
                "D4": '=SUMIF(B2:B5,"#*",C2:C5)',
                "D5": "=SUMIF(B2:B5,2,C2:C5)",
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
            label_column="A",
        ),
        series_entry("sum_eq_1", "Engine!D2", direction="output"),
        series_entry("sum_ne_2", "Engine!D3", direction="output"),
        series_entry("sum_wild", "Engine!D4", direction="output"),
        series_entry("sum_matched_err", "Engine!D5", direction="output"),
    )
    modules = generate_inverted(workbook, document)
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    assert invoke_public_compute(package, package.compute_sum_eq_1, {}) == pytest.approx(10.0)
    assert invoke_public_compute(package, package.compute_sum_ne_2, {}) == pytest.approx(37.0)
    assert invoke_public_compute(package, package.compute_sum_wild, {}) == pytest.approx(0.0)
    assert invoke_public_compute(package, package.compute_sum_matched_err, {}) == "#N/A"


def test_horizontal_series_view_paired_with_blank_range(tmp_path: Path) -> None:
    """A 1xN bound series `view(...)` keeps its 1xN shape when paired with a blank-bearing range."""
    workbook = write_workbook(
        tmp_path / "sumif_horizontal.xlsx",
        {
            "Engine": {
                "B1": 2020,
                "C1": 2021,
                "D1": 2022,
                "B2": 1,
                "C2": 2,
                "D2": 2,
                "B3": 10,
                "C3": None,
                "D3": 30,
                "B5": "=SUMIF(B2:D2,2,B3:D3)",
                "B6": '=SUMIF(B3:D3,"",B2:D2)',
            }
        },
    )
    document = bindings_document(
        series_entry(
            "keys",
            "Engine!B2:D2",
            layout="series",
            direction="constant",
            header_row=1,
        ),
        series_entry("v0", "Engine!B3", direction="constant"),
        series_entry("v2", "Engine!D3", direction="constant"),
        series_entry("forward", "Engine!B5", direction="output"),
        series_entry("reverse", "Engine!B6", direction="output"),
    )
    modules = generate_inverted(workbook, document, blank_ranges=("Engine!C3",))
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    assert invoke_public_compute(package, package.compute_forward, {}) == pytest.approx(30.0)
    assert invoke_public_compute(package, package.compute_reverse, {}) == pytest.approx(2.0)


def test_two_dimensional_matrix_view_paired_with_multi_series_range(tmp_path: Path) -> None:
    """A 2D matrix `view(...)` keeps its (rows, cols) shape when paired with a multi-series block."""
    workbook = write_workbook(
        tmp_path / "sumif_2d.xlsx",
        {
            "Engine": {
                "A2": "US",
                "A3": "KE",
                "B1": 2020,
                "C1": 2021,
                "B2": 1,
                "C2": 2,
                "B3": 2,
                "C3": 1,
                "E2": 10,
                "F2": 20,
                "E3": 30,
                "F3": 40,
                "B5": "=SUMIF(B2:C3,2,E2:F3)",
            }
        },
    )
    keys_matrix = {
        "id": "keys",
        "sheet": "Engine",
        "data_range": "Engine!B2:C3",
        "layout": "matrix",
        "constant": {},
        "structure": {
            "measure": {
                "concept": "OBS_VALUE",
                "dtype": "float",
                "bind": {"kind": "data_cell", "read": "float"},
            },
            "dimensions": [
                {
                    "concept": "COUNTRY",
                    "role": "key",
                    "scope": "cell",
                    "bind": {"kind": "row_label", "label_column": "A", "read": "string"},
                },
                {
                    "concept": "TIME_PERIOD",
                    "role": "key",
                    "scope": "cell",
                    "bind": {"kind": "column_header", "header_row": 1, "read": "int"},
                },
            ],
        },
        "key": ["COUNTRY", "TIME_PERIOD"],
    }
    document = bindings_document(
        keys_matrix,
        *(
            series_entry(f"val_{i}", f"Engine!{cell}", direction="constant")
            for i, cell in enumerate(("E2", "F2", "E3", "F3"))
        ),
        series_entry("result", "Engine!B5", direction="output"),
    )
    modules = generate_inverted(workbook, document)
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    assert invoke_public_compute(package, package.compute_result, {}) == pytest.approx(50.0)


def test_unbound_empty_excel_cell_in_sumif_range_exports_as_blank(tmp_path: Path) -> None:
    """An empty off-catalog Excel cell accepted by `deps.py` lowers as `None` without `blank_ranges`."""
    cells: dict[str, object] = {"A1": 1, "A2": None, "A3": 1, "C1": 10, "C2": 20, "C3": 30}
    assert _compute(tmp_path, cells, '=SUMIF(A1:A3,"",C1:C3)') == pytest.approx(20.0)
    assert _compute(tmp_path, cells, "=SUMIF(A1:A3,1,C1:C3)") == pytest.approx(40.0)


def test_bound_series_sumif_folds_and_uses_views(tmp_path: Path) -> None:
    """Bound-series `SUMIF` copied down an output series uses hoisted `view(...)` tables."""
    workbook = write_workbook(
        tmp_path / "sumif_bound_series.xlsx",
        {
            "Engine": {
                "A2": 2020,
                "A3": 2021,
                "A4": 2022,
                "B2": 1,
                "B3": 2,
                "B4": 2,
                "C2": 10,
                "C3": 20,
                "C4": 5,
                "E2": 2020,
                "E3": 2021,
                "F2": 1,
                "F3": 2,
                "G2": "=SUMIF($B$2:$B$4,F2,$C$2:$C$4)",
                "G3": "=SUMIF($B$2:$B$4,F3,$C$2:$C$4)",
            }
        },
    )
    document = bindings_document(
        series_entry(
            "keys", "Engine!B2:B4", layout="series", direction="constant", label_column="A"
        ),
        series_entry(
            "vals", "Engine!C2:C4", layout="series", direction="constant", label_column="A"
        ),
        series_entry(
            "crit", "Engine!F2:F3", layout="series", direction="constant", label_column="E"
        ),
        series_entry(
            "result", "Engine!G2:G3", layout="series", direction="output", label_column="E"
        ),
    )
    modules = generate_inverted(workbook, document)
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    result = invoke_public_compute(package, package.compute_result, {})
    assert (result[2020], result[2021]) == (pytest.approx(10.0), pytest.approx(25.0))
