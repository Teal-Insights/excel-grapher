"""Inverted-tree operators coerce measures instead of raising TypeError (#635)."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_grapher.evaluator import FormulaEvaluator
from excel_grapher.grapher import create_dependency_graph
from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    invoke_public_compute,
    load_package,
    series_entry,
    write_workbook,
)


@pytest.mark.parametrize(
    "value,expected",
    [(45345.0, "45345Brent"), (None, "Brent"), (True, "TRUEBrent"), ("#N/A", "#N/A")],
)
def test_concatenation_uses_excel_value_formatting(tmp_path: Path, value, expected) -> None:
    workbook = write_workbook(tmp_path / "concat.xlsx", {"M": {"A1": 1, "B1": '=A1&"Brent"'}})
    document = bindings_document(
        series_entry("source", "M!A1", direction="input"),
        series_entry("result", "M!B1", direction="output", dtype="string"),
    )
    pkg = load_package(generate_inverted(workbook, document), tmp_path, name="concat")
    assert invoke_public_compute(pkg, pkg.compute_result, dict(source=value)) == expected
    assert pkg.internals.result(source=value) == expected


def _arith_workbook(tmp_path: Path) -> Path:
    return write_workbook(
        tmp_path / "operator_coerce.xlsx",
        {
            "Inputs": {
                "B1": "abc",
                "C1": '"',
                "D1": 4.0,
                "B10": 1,
                "C10": 2,
                "D10": 3,
            },
            "Engine": {
                "B1": "=Inputs!B1+1",
                "C1": "=Inputs!C1/100",
                "D1": "=Inputs!D1*2",
                "B10": 1,
                "C10": 2,
                "D10": 3,
            },
            "Outputs": {
                "A1": "=Engine!B1",
                "B1": "=Engine!C1",
                "C1": "=Engine!D1",
                "A10": 1,
                "B10": 2,
                "C10": 3,
            },
        },
    )


def _arith_bindings() -> dict:
    return bindings_document(
        series_entry(
            "inputs",
            "Inputs!B1:D1",
            layout="series",
            direction="input",
            header_row=10,
        ),
        series_entry(
            "engine_row",
            "Engine!B1:D1",
            layout="series",
            direction="internal",
            header_row=10,
        ),
        series_entry(
            "output_row",
            "Outputs!A1:C1",
            layout="series",
            direction="output",
            header_row=10,
        ),
    )


def test_emitted_arithmetic_uses_excel_helpers(tmp_path: Path) -> None:
    modules = generate_inverted(_arith_workbook(tmp_path), _arith_bindings())
    internals = modules["internals.py"]
    assert "xl_add(" in internals
    assert "xl_div(" in internals
    assert "xl_mul(" in internals
    assert "def xl_add" in modules["excel.py"]
    assert "def xl_div" in modules["excel.py"]


def _compare_workbook(tmp_path: Path) -> Path:
    return write_workbook(
        tmp_path / "operator_compare.xlsx",
        {
            "Engine": {
                "A1": 1,
                "B1": "a",
                "C1": "=A1<B1",
            },
        },
    )


def _compare_bindings() -> dict:
    return bindings_document(
        series_entry("num", "Engine!A1", layout="scalar", direction="input"),
        series_entry("text", "Engine!B1", layout="scalar", direction="input", dtype="string"),
        series_entry("ordered", "Engine!C1", layout="scalar", direction="output"),
    )


def test_emitted_compare_uses_runtime_helper(tmp_path: Path) -> None:
    modules = generate_inverted(_compare_workbook(tmp_path), _compare_bindings())
    assert "xl_lt(" in modules["internals.py"]
    pkg = load_package(modules, tmp_path, name="op_compare")
    assert invoke_public_compute(pkg, pkg.compute_ordered, dict(num=1, text="a")) == 1.0


def test_text_cell_arithmetic_matches_formula_evaluator(tmp_path: Path) -> None:
    workbook = _arith_workbook(tmp_path)
    cells = ["Engine!B1", "Engine!C1", "Engine!D1"]
    graph = create_dependency_graph(workbook, cells, load_values=True)
    expected = FormulaEvaluator(graph).evaluate(cells)
    pkg = load_package(
        generate_inverted(workbook, _arith_bindings()),
        tmp_path,
        name="op_coerce_eval",
    )
    got = invoke_public_compute(
        pkg,
        pkg.compute_output_row,
        dict(inputs=pkg.data.INPUTS.with_records((((1,), "abc"), ((2,), '"'), ((3,), 4.0)))),
    )
    assert tuple(got[year] for year in (1, 2, 3)) == tuple(expected[cell] for cell in cells)
    assert dict(got.items()) == {(1,): "#VALUE!", (2,): "#VALUE!", (3,): 8.0}


def test_series_with_stored_errors_in_elementwise_operators_matches_evaluator(
    tmp_path: Path,
) -> None:
    """Stored error-code strings in bound series stay per-cell errors across operators (#285)."""
    workbook = write_workbook(
        tmp_path / "series_error_arrays.xlsx",
        {
            "M": {
                "A1": "alpha",
                "A2": "=1/0",
                "A3": "beta",
                "A4": "=NA()",
                "A5": "alpha",
                "B1": 10.0,
                "B2": 20.0,
                "B3": 30.0,
                "B4": 40.0,
                "B5": 50.0,
                "C1": "x",
                "C2": "y",
                "C3": "z",
                "C4": "w",
                "C5": "v",
                "D1": 1,
                "D2": 2,
                "D3": 3,
                "D4": 4,
                "D5": 5,
                # Outputs exercising compare, unary, and concat over a series with stored errors.
                "E1": '=LOOKUP(2,1/(A1:A5="alpha"),B1:B5)',
                "E2": '=INDEX(A1:A5="alpha",2)',
                "E3": '=MATCH("betaz",A1:A5&C1:C5,0)',
                "E4": '=MATCH("#DIV/0!y",A1:A5&C1:C5,0)',
                "E5": '=INDEX(A1:A5&"!",2)',
                "E6": '=INDEX(--(A1:A5="alpha"),1)',
                "E7": '=INDEX(--(A1:A5="alpha"),2)',
                "E8": '=SUMPRODUCT(--(A1:A5="alpha"),B1:B5)',
            }
        },
    )
    document = bindings_document(
        series_entry(
            "labels",
            "M!A1:A5",
            layout="series",
            direction="internal",
            dtype="string",
            label_column="D",
        ),
        series_entry(
            "amounts",
            "M!B1:B5",
            layout="series",
            direction="input",
            label_column="D",
        ),
        series_entry(
            "tags",
            "M!C1:C5",
            layout="series",
            direction="input",
            dtype="string",
            label_column="D",
        ),
        series_entry("lookup_val", "M!E1", layout="scalar", direction="output"),
        series_entry("cmp_err", "M!E2", layout="scalar", direction="output"),
        series_entry("concat_match", "M!E3", layout="scalar", direction="output"),
        series_entry("concat_no_false_match", "M!E4", layout="scalar", direction="output"),
        series_entry("concat_err", "M!E5", layout="scalar", direction="output", dtype="string"),
        series_entry("unary_ok", "M!E6", layout="scalar", direction="output"),
        series_entry("unary_err", "M!E7", layout="scalar", direction="output"),
        series_entry("sumprod_err", "M!E8", layout="scalar", direction="output"),
    )
    targets = [f"M!E{i}" for i in range(1, 9)]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    expected = FormulaEvaluator(graph).evaluate(targets)

    pkg = load_package(generate_inverted(workbook, document), tmp_path, name="series_err_ops")
    defaults = {"amounts": pkg.data.AMOUNTS, "tags": pkg.data.TAGS}

    assert invoke_public_compute(pkg, pkg.compute_lookup_val, defaults) == pytest.approx(50.0)
    assert expected["M!E1"] == pytest.approx(50.0)

    assert invoke_public_compute(pkg, pkg.compute_cmp_err, defaults) == "#DIV/0!"
    assert str(expected["M!E2"]) == "#DIV/0!"

    assert invoke_public_compute(pkg, pkg.compute_concat_match, defaults) == pytest.approx(3.0)
    assert expected["M!E3"] == 3

    assert invoke_public_compute(pkg, pkg.compute_concat_no_false_match, defaults) == "#N/A"
    assert str(expected["M!E4"]) == "#N/A"

    assert invoke_public_compute(pkg, pkg.compute_concat_err, defaults) == "#DIV/0!"
    assert str(expected["M!E5"]) == "#DIV/0!"

    assert invoke_public_compute(pkg, pkg.compute_unary_ok, defaults) == pytest.approx(1.0)
    assert expected["M!E6"] == pytest.approx(1.0)

    assert invoke_public_compute(pkg, pkg.compute_unary_err, defaults) == "#DIV/0!"
    assert str(expected["M!E7"]) == "#DIV/0!"

    assert invoke_public_compute(pkg, pkg.compute_sumprod_err, defaults) == "#DIV/0!"
    assert str(expected["M!E8"]) == "#DIV/0!"
