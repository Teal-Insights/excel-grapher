"""SUMIFS in inverted-tree exports (#1110)."""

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
    "A1": "a",
    "A2": "a",
    "A3": "b",
    "A4": "a",
    "B1": 1,
    "B2": 2,
    "B3": 2,
    "B4": 3,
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
    all_cells = {**cells, "H9": formula}
    blank_cells = {cell for cell, value in cells.items() if value is None}
    workbook = write_workbook(tmp_path / "sumifs.xlsx", {"Engine": all_cells})
    document = bindings_document(
        *(
            series_entry(f"value_{i}", f"Engine!{cell}", direction="constant")
            for i, cell in enumerate(cells)
            if cell not in blank_cells
        ),
        series_entry("result", "Engine!H9", direction="output"),
    )
    modules = generate_inverted(workbook, document, blank_ranges=blank_ranges)
    package = load_package(modules, tmp_path)
    return invoke_public_compute(package, package.compute_result, {})


_CASES = [
    ('=SUMIFS(C1:C4,A1:A4,"a",B1:B4,">1")', 27.0),
    ("=SUMIFS(C1:C4,B1:B4,2)", 25.0),
    ("=SUMIFS(C1:C4,B1:B4,E1)", 25.0),
    ('=SUMIFS(C1:C4,A1:A4,"A",B1:B4,"<>2")', 17.0),
    ('=SUMIFS(C1:C4,A1:A4,"?",B1:B4,"<3",B1:B4,">=2")', 25.0),
    ('=SUMIFS(C1:C4,A1:A4,"z*")', 0.0),
]


@pytest.fixture(scope="module")
def scalar_results(tmp_path_factory: pytest.TempPathFactory) -> dict[str, object]:
    return compute_scalar_cases(
        tmp_path_factory.mktemp("sumifs"), _CELLS, [formula for formula, _ in _CASES]
    )


@pytest.mark.parametrize(
    ("formula", "expected"),
    _CASES,
)
def test_sumifs_export(scalar_results: dict[str, object], formula: str, expected: float) -> None:
    assert scalar_results[formula] == pytest.approx(expected)


@pytest.mark.parametrize(
    "blank, formula",
    [
        ("A2", '=SUMIFS(C1:C3,A1:A3,"",B1:B3,1)'),
        ("B2", '=SUMIFS(C1:C3,A1:A3,1,B1:B3,"")'),
    ],
)
def test_blank_cells_in_each_criteria_range_keep_rows_paired(
    tmp_path: Path, blank: str, formula: str
) -> None:
    """A declared blank inside any criteria range must not shift the other ranges."""
    cells: dict[str, object] = {
        "A1": 1,
        "A2": 1,
        "A3": 1,
        "B1": 1,
        "B2": 1,
        "B3": 1,
        "C1": 10,
        "C2": 20,
        "C3": 30,
    }
    cells[blank] = None
    blank_ranges = (f"Engine!{blank}",)
    assert _compute(tmp_path, cells, formula, blank_ranges=blank_ranges) == pytest.approx(20.0)
    assert _compute(
        tmp_path, cells, "=SUMIFS(C1:C3,A1:A3,1,B1:B3,1)", blank_ranges=blank_ranges
    ) == pytest.approx(40.0)


@pytest.mark.parametrize(
    "formula",
    ["=SUMIFS(C1:C3,A1:A4,1)", "=SUMIFS(C1:C4,A1:A4,1,B1:E1,1)", "=SUMIFS(C1,A1:A4,1)"],
    ids=["shorter_sum_range", "transposed_criteria_range", "anchor_sum_range"],
)
def test_mismatched_shape_exports_value_error(tmp_path: Path, formula: str) -> None:
    """Excel answers #VALUE! (no resizing), so the export must too rather than refuse."""
    assert _compute(tmp_path, _CELLS, formula) == "#VALUE!"


@pytest.mark.parametrize("formula", ["=SUMIFS(C1:C4)", "=SUMIFS(C1:C4,A1:A4,1,B1:B4)"])
def test_bad_arity_fails_closed_at_generation(tmp_path: Path, formula: str) -> None:
    with pytest.raises(InvertedTreeExportError, match="SUMIFS takes"):
        _compute(tmp_path, _CELLS, formula)


def test_runtime_helper_ignores_errors_in_unmatched_rows() -> None:
    from excel_grapher.exporter.inverted_tree.excel import xl_sumifs

    assert xl_sumifs((10, "#N/A", 5), (1, "#DIV/0!", 2), 2, ("a", "#REF!", "a"), "a") == 5.0


def test_sumifs_copied_down_an_output_series(tmp_path: Path) -> None:
    """A formula family with a relative criteria cell keeps per-row results."""
    workbook = write_workbook(
        tmp_path / "sumifs_series.xlsx",
        {
            "Engine": {
                "A1": 1,
                "A2": 2,
                "A3": 2,
                "B1": "x",
                "B2": "x",
                "B3": "y",
                "C1": 10,
                "C2": 20,
                "C3": 5,
                "E1": 2020,
                "E2": 2021,
                "F1": 1,
                "F2": 2,
                "G1": '=SUMIFS($C$1:$C$3,$A$1:$A$3,F1,$B$1:$B$3,"x")',
                "G2": '=SUMIFS($C$1:$C$3,$A$1:$A$3,F2,$B$1:$B$3,"x")',
            }
        },
    )
    document = bindings_document(
        *(
            series_entry(f"value_{i}", f"Engine!{cell}", direction="constant")
            for i, cell in enumerate(
                ("A1", "A2", "A3", "B1", "B2", "B3", "C1", "C2", "C3", "F1", "F2")
            )
        ),
        series_entry(
            "result", "Engine!G1:G2", layout="series", direction="output", label_column="E"
        ),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    result = invoke_public_compute(package, package.compute_result, {})
    assert (result[2020], result[2021]) == (pytest.approx(10.0), pytest.approx(20.0))


def test_bound_series_view_propagates_matched_error_and_skips_unmatched_errors(
    tmp_path: Path,
) -> None:
    """Errors stored inside `view(...)` series propagate when matched and are skipped otherwise."""
    workbook = write_workbook(
        tmp_path / "sumifs_view_errors.xlsx",
        {
            "Engine": {
                "A2": 2020,
                "A3": 2021,
                "A4": 2022,
                "A5": 2023,
                "B2": "=1+0",
                "B3": "=1/0",
                "B4": "=2+0",
                "B5": "=2+0",
                "C2": "=10+0",
                "C3": "=20+0",
                "C4": "=NA()",
                "C5": "=7+0",
                "D2": '="x"',
                "D3": '="x"',
                "D4": '="x"',
                "D5": "=1/0",
                "F2": '=SUMIFS(C2:C5,B2:B5,1,D2:D5,"x")',
                "F3": '=SUMIFS(C2:C5,B2:B5,"<>1",D2:D5,"<>x")',
                "F4": '=SUMIFS(C2:C5,B2:B5,2,D2:D5,"x")',
            }
        },
    )
    document = bindings_document(
        series_entry(
            "keys", "Engine!B2:B5", layout="series", direction="internal", label_column="A"
        ),
        series_entry(
            "vals", "Engine!C2:C5", layout="series", direction="internal", label_column="A"
        ),
        series_entry(
            "tags",
            "Engine!D2:D5",
            layout="series",
            direction="internal",
            dtype="string",
            label_column="A",
        ),
        series_entry("sum_match", "Engine!F2", direction="output"),
        series_entry("sum_ne", "Engine!F3", direction="output"),
        series_entry("sum_matched_err", "Engine!F4", direction="output"),
    )
    modules = generate_inverted(workbook, document)
    assert "view(" in modules["internals.py"]
    package = load_package(modules, tmp_path)
    assert invoke_public_compute(package, package.compute_sum_match, {}) == pytest.approx(10.0)
    # B5=2, D5=#DIV/0!: an error cell matches "<>x", so only row 5 sums (B3 is an error
    # and matches "<>1", but D3="x" fails "<>x").
    assert invoke_public_compute(package, package.compute_sum_ne, {}) == pytest.approx(7.0)
    assert invoke_public_compute(package, package.compute_sum_matched_err, {}) == "#N/A"


def test_horizontal_series_view_paired_with_blank_range(tmp_path: Path) -> None:
    """A 1xN bound series `view(...)` keeps its shape when paired with a blank-bearing range."""
    workbook = write_workbook(
        tmp_path / "sumifs_horizontal.xlsx",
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
                "B5": "=SUMIFS(B3:D3,B2:D2,2)",
                "B6": '=SUMIFS(B2:D2,B3:D3,"",B2:D2,">1")',
            }
        },
    )
    document = bindings_document(
        series_entry("keys", "Engine!B2:D2", layout="series", direction="constant", header_row=1),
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
        tmp_path / "sumifs_2d.xlsx",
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
                "B5": '=SUMIFS(E2:F3,B2:C3,2,E2:F3,">15")',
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


def test_unbound_empty_excel_cell_in_criteria_range_exports_as_blank(tmp_path: Path) -> None:
    """An empty off-catalog Excel cell accepted by `deps.py` lowers as `None`."""
    cells: dict[str, object] = {"A1": 1, "A2": None, "A3": 1, "C1": 10, "C2": 20, "C3": 30}
    assert _compute(tmp_path, cells, '=SUMIFS(C1:C3,A1:A3,"")') == pytest.approx(20.0)
    assert _compute(tmp_path, cells, "=SUMIFS(C1:C3,A1:A3,1)") == pytest.approx(40.0)


def test_bound_series_sumifs_folds_and_uses_views(tmp_path: Path) -> None:
    """Bound-series `SUMIFS` copied down an output series uses hoisted `view(...)` tables."""
    workbook = write_workbook(
        tmp_path / "sumifs_bound_series.xlsx",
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
                "G2": '=SUMIFS($C$2:$C$4,$B$2:$B$4,F2,$C$2:$C$4,">0")',
                "G3": '=SUMIFS($C$2:$C$4,$B$2:$B$4,F3,$C$2:$C$4,">0")',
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


def test_error_valued_criteria_matches_error_cells_without_eager_raise(tmp_path: Path) -> None:
    """Error-producing criteria match same-error cells and yield #VALUE! on shape mismatch."""
    workbook = write_workbook(
        tmp_path / "sumifs_err_crit.xlsx",
        {
            "Engine": {
                "A2": 2020,
                "A3": 2021,
                "A4": 2022,
                "A5": 2023,
                "B2": "=1+0",
                "B3": "=1/0",
                "B4": "=2+0",
                "B5": "=NA()",
                "C2": 10,
                "C3": 20,
                "C4": 5,
                "C5": 7,
                "E2": "=1/0",
                "F2": "=SUMIFS(C2:C5,B2:B5,NA())",
                "F3": "=SUMIFS(C2:C5,B2:B5,1/0)",
                "F4": "=SUMIFS(C2:C5,B2:B5,E2)",
                "F5": "=SUMIFS(C2:C4,B2:B5,NA())",
                "F6": '=SUMIFS(C2:C5,B2:B5,"#DIV/0!")',
            }
        },
    )
    document = bindings_document(
        series_entry(
            "keys", "Engine!B2:B5", layout="series", direction="internal", label_column="A"
        ),
        series_entry(
            "vals", "Engine!C2:C5", layout="series", direction="constant", label_column="A"
        ),
        series_entry("err_crit", "Engine!E2", direction="internal"),
        series_entry("direct_na", "Engine!F2", direction="output"),
        series_entry("direct_div", "Engine!F3", direction="output"),
        series_entry("cell_div", "Engine!F4", direction="output"),
        series_entry("mismatch_na", "Engine!F5", direction="output"),
        series_entry("text_div", "Engine!F6", direction="output"),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    assert invoke_public_compute(package, package.compute_direct_na, {}) == pytest.approx(7.0)
    assert invoke_public_compute(package, package.compute_direct_div, {}) == pytest.approx(20.0)
    assert invoke_public_compute(package, package.compute_cell_div, {}) == pytest.approx(20.0)
    assert invoke_public_compute(package, package.compute_mismatch_na, {}) == "#VALUE!"
    assert invoke_public_compute(package, package.compute_text_div, {}) == pytest.approx(20.0)


def test_single_cell_range_errors_do_not_raise_eagerly(tmp_path: Path) -> None:
    """Single-cell range operands evaluate lazily so unmatched errors and mismatches match Excel."""
    workbook = write_workbook(
        tmp_path / "sumifs_single_cell_err.xlsx",
        {
            "Engine": {
                "A1": "a",
                "A2": "a",
                "J1": "=NA()",
                "K1": "b",
                "J2": 10,
                "K2": "=1/0",
                "F1": '=SUMIFS(J1,K1,"a")',
                "F2": '=SUMIFS(J2,K2,"a")',
                "F3": "=SUMIFS(J2,K2,1/0)",
                "F4": '=SUMIFS(J1,A1:A2,"a")',
            }
        },
    )
    document = bindings_document(
        series_entry("a1", "Engine!A1", direction="constant"),
        series_entry("a2", "Engine!A2", direction="constant"),
        series_entry("j1", "Engine!J1", direction="internal"),
        series_entry("k1", "Engine!K1", direction="constant"),
        series_entry("j2", "Engine!J2", direction="constant"),
        series_entry("k2", "Engine!K2", direction="internal"),
        series_entry("unmatched_sum_err", "Engine!F1", direction="output"),
        series_entry("unmatched_crit_err", "Engine!F2", direction="output"),
        series_entry("matched_crit_err", "Engine!F3", direction="output"),
        series_entry("mismatch_sum_err", "Engine!F4", direction="output"),
    )
    package = load_package(generate_inverted(workbook, document), tmp_path)
    assert invoke_public_compute(package, package.compute_unmatched_sum_err, {}) == pytest.approx(
        0.0
    )
    assert invoke_public_compute(package, package.compute_unmatched_crit_err, {}) == pytest.approx(
        0.0
    )
    assert invoke_public_compute(package, package.compute_matched_crit_err, {}) == pytest.approx(
        10.0
    )
    assert invoke_public_compute(package, package.compute_mismatch_sum_err, {}) == "#VALUE!"


def test_non_reference_range_argument_fails_closed(tmp_path: Path) -> None:
    """Non-reference range arguments fail closed with a SUMIFS-specific message."""
    with pytest.raises(
        InvertedTreeExportError, match="SUMIFS range arguments must be worksheet references"
    ):
        _compute(tmp_path, _CELLS, "=SUMIFS(C1:C4,1+1,2)")
