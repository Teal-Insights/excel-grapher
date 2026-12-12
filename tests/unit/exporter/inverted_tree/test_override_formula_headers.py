"""Override inputs with formula headers fold or stage cleanly without infecting siblings."""

from __future__ import annotations

from pathlib import Path

import pytest

from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    load_package,
    series_entry,
    write_workbook,
)


def test_constant_formula_headers_on_override_input_fold_to_static(tmp_path: Path) -> None:
    """Formula headers with no input leaves (e.g. `="Default"`) fold to static axes."""
    wb = write_workbook(
        tmp_path / "static_ovr.xlsx",
        {
            "Inputs": {
                "A2": '="Alpha"',
                "A3": '="Beta"',
                "B2": 1.0,
                "B3": 2.0,
                "C2": '="Alpha"',
                "C3": '="Beta"',
                "D2": "=B2*10",
                "D3": "=B3*10",
                "E2": "=D2+1",
                "E3": "=D3+1",
            }
        },
        cached_values={"Inputs": {"A2": "Alpha", "A3": "Beta", "C2": "Alpha", "C3": "Beta"}},
    )
    override = series_entry(
        "rates",
        "Inputs!D2:D3",
        layout="series",
        direction="input",
        label_column="C",
        key_concept="NAME",
        key_read="string",
    )
    override["input"]["mode"] = "override"
    doc = bindings_document(
        series_entry(
            "amounts",
            "Inputs!B2:B3",
            layout="series",
            direction="input",
            label_column="A",
            key_concept="NAME",
            key_read="string",
        ),
        override,
        series_entry(
            "out",
            "Inputs!E2:E3",
            layout="series",
            direction="output",
            label_column="C",
            key_concept="NAME",
            key_read="string",
        ),
        schema_version="1.22.0",
    )
    doc["concept_scheme"]["concepts"].append({"id": "NAME", "dtype": "string"})
    modules = generate_inverted(wb, doc)
    assert "labels.py" not in modules
    pkg = load_package(modules, tmp_path, name="ovr_static_fold")
    assert pkg.Model.from_defaults().out["Alpha"] == pytest.approx(11.0)
    assert pkg.Model.from_defaults().out["Beta"] == pytest.approx(21.0)


def test_dynamic_formula_headers_on_override_input_stage_and_displace(tmp_path: Path) -> None:
    """An override input with input-driven formula headers stages and supports partial overrides."""

    def write_case(
        path: Path,
        *,
        first_year: int = 2024,
        slot0: object = "=B2*10",
        slot1: object = "=C2*10",
    ) -> Path:
        return write_workbook(
            path,
            {
                "Inputs": {
                    "A1": first_year,
                    "B1": "=$A$1",
                    "C1": "=B1+1",
                    "B2": 2.0,
                    "C2": 3.0,
                    "B3": slot0,
                    "C3": slot1,
                    "B4": "=B3+1",
                    "C4": "=C3+1",
                }
            },
            cached_values={"Inputs": {"B1": first_year, "C1": first_year + 1}},
        )

    template = write_case(tmp_path / "ovr_template.xlsx")
    slot = series_entry("slot", "Inputs!B3:C3", layout="series", direction="input", header_row=1)
    slot["input"]["mode"] = "override"
    doc = bindings_document(
        series_entry("first_year", "Inputs!A1", direction="input", dtype="int"),
        series_entry("base", "Inputs!B2:C2", layout="series", direction="input", header_row=1),
        slot,
        series_entry("out", "Inputs!B4:C4", layout="series", direction="output", header_row=1),
    )
    pkg = load_package(generate_inverted(template, doc), tmp_path, name="ovr_dynamic")

    # Default override keeps template formulas under shifted Stage-1 years.
    shifted = pkg.Model.stage(first_year=2030).from_defaults()
    assert shifted.out.domain.axes[0].keys == (2030, 2031)
    assert shifted.out[2030] == pytest.approx(21.0)
    assert shifted.out[2031] == pytest.approx(31.0)

    # Displacing one cell in a case workbook works even with shifted year!
    displaced = write_case(tmp_path / "ovr_displaced.xlsx", first_year=2030, slot0=99.0)
    loaded = pkg.Model.from_workbook(displaced)
    assert loaded.out.domain.axes[0].keys == (2030, 2031)
    assert loaded.out[2030] == pytest.approx(100.0)
    assert loaded.out[2031] == pytest.approx(31.0)
