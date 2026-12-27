"""Series error-code measures used as IF conditions keep their codes (#1122)."""

from __future__ import annotations

from pathlib import Path

from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    invoke_public_compute,
    load_package,
    series_entry,
    write_workbook,
)


def test_stored_error_if_condition_keeps_div0(tmp_path: Path) -> None:
    workbook = write_workbook(
        tmp_path / "stored_selector_errors.xlsx",
        {
            "Inputs": {"B1": 0.0},
            "Engine": {
                "B1": "=1/Inputs!B1",
                "B2": "=IF(Engine!B1, 1, 2)",
            },
            "Outputs": {"A1": "=Engine!B2"},
        },
    )
    bindings = bindings_document(
        series_entry("denominator", "Inputs!B1", layout="scalar", direction="input"),
        series_entry("engine_error", "Engine!B1", layout="scalar", direction="internal"),
        series_entry("if_result", "Engine!B2", layout="scalar", direction="internal"),
        series_entry("output_if", "Outputs!A1", layout="scalar", direction="output"),
    )
    pkg = load_package(generate_inverted(workbook, bindings), tmp_path, name="stored_sel")
    assert invoke_public_compute(pkg, pkg.compute_output_if, dict(denominator=0.0)) == "#DIV/0!"
