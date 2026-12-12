"""End-to-end tests for the 2-stage computed-label workflow in exported packages."""

from __future__ import annotations

import subprocess
from pathlib import Path
from typing import Any

import pytest

from tests.unit.exporter.inverted_tree.helpers import (
    bindings_document,
    generate_inverted,
    load_package,
    series_entry,
    write_workbook,
)


def _two_axis_workbook(
    path: Path,
    *,
    first_year: int = 2024,
    lang: str = "English",
    growth: tuple[float, float, float] = (3.0, 4.0, 5.0),
    commodities: tuple[float, float] = (10.0, 20.0),
    static_scalar: float = 2.0,
    with_cache: bool = True,
) -> Path:
    cached: dict[str, dict[str, object]] | None = None
    if with_cache:
        m10 = 0 if lang == "English" else 1
        c1 = " Base metal " if m10 == 0 else " Métal de base "
        c2 = " Energy " if m10 == 0 else " Énergie "
        cached = {
            "START": {"M10": m10},
            "Inputs": {
                "C1": first_year,
                "D1": first_year + 1,
                "E1": first_year + 2,
                "A5": c1,
                "A6": c2,
            },
            "Outputs": {
                "C1": first_year,
                "D1": first_year + 1,
                "E1": first_year + 2,
                "A5": c1,
                "A6": c2,
            },
        }
    return write_workbook(
        path,
        {
            "START": {
                "K10": lang,
                "M10": '=IF(K10="English",0,1)',
            },
            "translation": {
                "C1": " Base metal ",
                "D1": " Métal de base ",
                "C2": " Energy ",
                "D2": " Énergie ",
            },
            "Inputs": {
                "A1": first_year,
                "B1": static_scalar,
                "C1": "=$A$1",
                "D1": "=C1+1",
                "E1": "=D1+1",
                "C2": growth[0],
                "D2": growth[1],
                "E2": growth[2],
                "A5": "=OFFSET(translation!C1,0,START!$M$10)",
                "A6": "=OFFSET(translation!C2,0,START!$M$10)",
                "B5": commodities[0],
                "B6": commodities[1],
            },
            "Outputs": {
                "A1": "=Inputs!B1*10",
                "C1": "=Inputs!$A$1",
                "D1": "=C1+1",
                "E1": "=D1+1",
                "C2": "=IF(C1>=2026, Inputs!C2*Inputs!B1, Inputs!C2)",
                "D2": "=IF(D1>=2026, Inputs!D2*Inputs!B1, Inputs!D2)",
                "E2": "=IF(E1>=2026, Inputs!E2*Inputs!B1, Inputs!E2)",
                "A5": "=Inputs!A5",
                "A6": "=Inputs!A6",
                "B5": "=Inputs!B5+Inputs!B1",
                "B6": "=Inputs!B6+Inputs!B1",
            },
        },
        cached_values=cached,
    )


def _two_axis_bindings() -> dict[str, Any]:
    doc = bindings_document(
        series_entry("first_year", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry(
            "lang",
            "START!K10",
            layout="scalar",
            direction="input",
            dtype="string",
            domain={"enum": ["English", "French"]},
        ),
        series_entry("scale", "Inputs!B1", layout="scalar", direction="input"),
        series_entry(
            "growth",
            "Inputs!C2:E2",
            layout="series",
            direction="input",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "commodities",
            "Inputs!B5:B6",
            layout="series",
            direction="input",
            label_column="A",
            key_concept="COMMODITY",
            key_read="string",
        ),
        series_entry("static_out", "Outputs!A1", layout="scalar", direction="output"),
        series_entry(
            "output_years",
            "Outputs!C1:E1",
            layout="series",
            direction="internal",
            dtype="int",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "growth_out",
            "Outputs!C2:E2",
            layout="series",
            direction="output",
            header_row=1,
            key_read="int",
        ),
        series_entry(
            "commodity_out",
            "Outputs!B5:B6",
            layout="series",
            direction="output",
            label_column="A",
            key_concept="COMMODITY",
            key_read="string",
        ),
    )
    doc["concept_scheme"]["concepts"].append({"id": "COMMODITY", "dtype": "string"})
    return doc


def test_staged_end_to_end_user_flow_and_mixed_outputs(tmp_path: Path) -> None:
    wb = _two_axis_workbook(tmp_path / "template.xlsx")
    modules = generate_inverted(wb, _two_axis_bindings())
    assert "labels.py" in modules
    assert "AxisTemplate" not in modules["data.py"]
    assert "DomainTemplate" not in modules["data.py"]
    assert "_ax_" not in modules["internals.py"]

    pkg = load_package(modules, tmp_path, name="staged_two_axis")

    # 1. Mixed package: static output stays single-stage; dynamic outputs are 2-stage.
    assert pkg.StaticOutInputs.STAGE1_INPUTS == ()
    static_inputs = pkg.StaticOutInputs(scale=3.0)
    assert pkg.compute_static_out(static_inputs) == pytest.approx(30.0)

    assert pkg.GrowthOutInputs.STAGE1_INPUTS == ("first_year",)
    assert pkg.CommodityOutInputs.STAGE1_INPUTS == ("lang",)
    assert pkg.Model.STAGE1_INPUTS == ("first_year", "lang")

    # 2. Out-of-order construction fails closed with actionable TypeError.
    with pytest.raises(TypeError, match=r"2-stage workflow.*first_year.*GrowthOutInputs\.stage"):
        pkg.GrowthOutInputs(first_year=2026)
    with pytest.raises(TypeError, match=r"2-stage workflow.*first_year.*lang.*Model\.stage"):
        pkg.Model(first_year=2026)

    # 3. Pre-stage describe() flags stage=1/2, label_inputs, and resolved=False.
    pre_desc = pkg.GrowthOutInputs.describe()
    assert pre_desc["first_year"].stage == 1
    assert pre_desc["first_year"].resolved is True
    assert pre_desc["scale"].stage == 2
    assert pre_desc["scale"].resolved is True
    assert pre_desc["growth"].stage == 2
    assert pre_desc["growth"].label_inputs == ("first_year",)
    assert pre_desc["growth"].resolved is False
    assert pre_desc["growth"].domain is None

    # 4. Stage 1 materializes concrete axes, specs, and post-stage describe().
    stage = pkg.GrowthOutInputs.stage(first_year=2026)
    assert stage.axes["TIME_PERIOD"].keys == (2026, 2027, 2028)
    assert stage.specs.growth.domain.axes[0].keys == (2026, 2027, 2028)
    assert stage.specs.growth.cells[(2026,)] == "Inputs!C2"

    post_desc = stage.describe()
    assert post_desc["growth"].resolved is True
    assert post_desc["growth"].domain.axes[0].keys == (2026, 2027, 2028)
    assert post_desc["growth"].cells[(2026,)] == "Inputs!C2"
    assert post_desc["growth"].default[2026] == pytest.approx(3.0)

    # 5. Stale snapshot keys fail closed in Stage 2; matching keys succeed.
    stale_growth = pkg.data.GROWTH_DEFAULT  # keyed on 2024..2026
    with pytest.raises(pkg.tensor.SchemaError):
        stage.bind(scale=2.0, growth=stale_growth)

    growth_2026 = stage.specs.growth.with_records([((2026,), 3.0), ((2027,), 4.0), ((2028,), 5.0)])
    inputs = stage.bind(scale=2.0, growth=growth_2026)
    result = pkg.compute_growth_out(inputs)
    assert result.domain.axes[0].keys == (2026, 2027, 2028)
    # In 2026..2028 all years >= 2026 so IF(year>=2026, growth*scale, growth) doubles all 3!
    assert result[2026] == pytest.approx(6.0)
    assert result[2027] == pytest.approx(8.0)
    assert result[2028] == pytest.approx(10.0)

    # 6. stage_from_defaults().from_defaults() rekeys defaults positionally.
    rekeyed = pkg.GrowthOutInputs.stage_from_defaults(first_year=2026).from_defaults()
    assert rekeyed.growth.domain.axes[0].keys == (2026, 2027, 2028)
    assert pkg.compute_growth_out(rekeyed)[2026] == pytest.approx(6.0)
    with pytest.raises(pkg.tensor.SchemaError):
        pkg.GrowthOutInputs.stage_from_defaults(first_year=2026).from_defaults(growth=stale_growth)

    # 7. French language Stage 1 evaluates OFFSET translation table + strip normalization.
    fr_stage = pkg.CommodityOutInputs.stage(lang="French")
    assert fr_stage.axes["COMMODITY"].keys == ("Métal de base", "Énergie")
    fr_model = pkg.Model.stage(lang="French").from_defaults()
    assert fr_model.commodity_out.domain.axes[0].keys == ("Métal de base", "Énergie")
    assert fr_model.commodity_out["Métal de base"] == pytest.approx(12.0)
    assert fr_model.cells("commodity_out")[("Énergie",)] == "Outputs!B6"


def test_partial_model_stage_and_from_workbook_without_cached_headers(tmp_path: Path) -> None:
    wb = _two_axis_workbook(tmp_path / "template.xlsx")
    pkg = load_package(generate_inverted(wb, _two_axis_bindings()), tmp_path, name="staged_partial")

    # Partial Model.stage: supply only first_year, omit lang.
    stage = pkg.Model.stage(first_year=2026)
    assert stage.specs.growth is not None
    assert stage.specs.growth.domain.axes[0].keys == (2026, 2027, 2028)
    assert stage.specs.commodities is None

    desc = stage.describe()
    assert desc["growth"].resolved is True
    assert desc["commodities"].resolved is False

    # Binding commodities without lang fails with an explicit message naming lang.
    with pytest.raises(ValueError, match="lang"):
        stage.bind(commodities=pkg.data.COMMODITIES_DEFAULT)

    # Binding only growth + scale succeeds and computes growth_out.
    g = stage.specs.growth.with_records([((2026,), 1.0), ((2027,), 2.0), ((2028,), 3.0)])
    model = stage.bind(scale=5.0, growth=g)
    assert model.growth_out[2026] == pytest.approx(5.0)
    assert model.cells("growth_out")[(2028,)] == "Outputs!E2"

    # from_workbook on a case workbook with NO cached formula headers at all!
    uncached_case = _two_axis_workbook(
        tmp_path / "uncached_case.xlsx",
        first_year=2027,
        lang="French",
        growth=(10.0, 20.0, 30.0),
        commodities=(7.0, 8.0),
        static_scalar=3.0,
        with_cache=False,
    )
    loaded = pkg.Model.from_workbook(uncached_case)
    assert loaded.growth_out.domain.axes[0].keys == (2027, 2028, 2029)
    assert loaded.growth_out[2027] == pytest.approx(30.0)
    assert loaded.commodity_out.domain.axes[0].keys == ("Métal de base", "Énergie")
    assert loaded.commodity_out["Métal de base"] == pytest.approx(10.0)

    # from_workbook with Stage-1 override rekeys workbook Stage-2 cells onto overridden year.
    shifted = pkg.Model.from_workbook(uncached_case, first_year=2024)
    assert shifted.growth_out.domain.axes[0].keys == (2024, 2025, 2026)
    assert shifted.growth_out[2024] == pytest.approx(10.0)  # 2024 < 2026 -> unscaled
    assert shifted.growth_out[2026] == pytest.approx(90.0)  # 2026 >= 2026 -> scaled by 3.0

    # Per-output from_workbook also works without cached headers.
    out_inputs = pkg.GrowthOutInputs.from_workbook(uncached_case)
    assert pkg.compute_growth_out(out_inputs)[2027] == pytest.approx(30.0)


def test_output_only_dynamic_headers_remain_single_stage(tmp_path: Path) -> None:
    wb = write_workbook(
        tmp_path / "output_only.xlsx",
        {
            "Inputs": {"A1": 2024, "B1": 10.0},
            "Outputs": {
                "B1": "=Inputs!A1",
                "C1": "=B1+1",
                "B2": "=Inputs!B1",
                "C2": "=Inputs!B1*2",
            },
        },
        cached_values={"Outputs": {"B1": 2024, "C1": 2025}},
    )
    bindings = bindings_document(
        series_entry("first_year", "Inputs!A1", layout="scalar", direction="input", dtype="int"),
        series_entry("scale", "Inputs!B1", layout="scalar", direction="input"),
        series_entry(
            "out",
            "Outputs!B2:C2",
            layout="series",
            direction="output",
            header_row=1,
            key_read="int",
        ),
    )
    pkg = load_package(generate_inverted(wb, bindings), tmp_path, name="staged_out_only")
    assert pkg.Model.STAGE1_INPUTS == ()
    assert pkg.OutInputs.STAGE1_INPUTS == ()

    model = pkg.Model(first_year=2030, scale=5.0)
    assert model.out.domain.axes[0].keys == (2030, 2031)
    assert model.out[2030] == pytest.approx(5.0)
    assert model.out[2031] == pytest.approx(10.0)
    assert model.cells("out")[(2031,)] == "Outputs!C2"

    res = pkg.compute_out(pkg.OutInputs(first_year=2035, scale=4.0))
    assert res.domain.axes[0].keys == (2035, 2036)
    assert res[2035] == pytest.approx(4.0)


def test_generated_staged_package_passes_ruff(tmp_path: Path) -> None:
    wb = _two_axis_workbook(tmp_path / "template.xlsx")
    modules = generate_inverted(wb, _two_axis_bindings())
    pkg_dir = tmp_path / "staged_lint"
    pkg_dir.mkdir()
    for name, source in modules.items():
        (pkg_dir / name).write_text(source, encoding="utf-8")
    result = subprocess.run(
        [
            "uv",
            "run",
            "--no-sync",
            "ruff",
            "check",
            "--no-fix",
            str(pkg_dir / "model.py"),
            str(pkg_dir / "labels.py"),
            str(pkg_dir / "validation.py"),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 0, result.stdout + result.stderr
