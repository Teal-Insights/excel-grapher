from __future__ import annotations

import zipfile
from pathlib import Path

import fastpyxl
import pytest
import xlsxwriter
from fastpyxl.styles import Border, Font, PatternFill, Side
from fastpyxl.workbook.defined_name import DefinedName
from fastpyxl.worksheet.datavalidation import DataValidation
from fastpyxl.worksheet.formula import ArrayFormula

from excel_grapher.core.cell_types import CellKind, CellType, RealIntervalDomain
from excel_grapher.core.formula_ast import parse_preserving_axes
from excel_grapher.exporter.projection import IdentityTransitCompression
from excel_grapher.grapher import (
    DependencyGraph,
    build_graph_cache_meta,
    create_dependency_graph,
    dump_graph,
    load_graph,
    save_graph_cache,
    try_load_graph_cache,
    warm_formula_shapes,
    write_workbook,
)
from excel_grapher.grapher.node import make_cell_node
from excel_grapher.series_bindings import validate_bindings_document

_LIC_DSF_XLSM = Path("tests/fixtures/lic_dsf/lic-dsf-template-2025-08-12.xlsm")


def _write_chain_workbook(path: Path) -> None:
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["B1"] = "=A1"
    ws["C1"] = "=B1*2"
    ws["D1"] = 5
    ws["Z99"] = "off-closure"
    wb.save(path)
    wb.close()


def test_extracted_keys_recorded_and_preserved_across_edits_and_projection(
    tmp_path: Path,
) -> None:
    source = tmp_path / "chain.xlsx"
    _write_chain_workbook(source)

    assert DependencyGraph().extracted_keys is None

    graph = create_dependency_graph(source, ["Sheet1!C1"])
    assert graph.extracted_keys == frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"})

    # Chained moves do not pollute extracted_keys with transient stops.
    graph.move_node("Sheet1!C1", "Sheet1!C2")
    graph.move_node("Sheet1!C2", "Sheet1!C3")
    assert graph.extracted_keys == frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"})
    assert graph.copy().extracted_keys == frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"})

    # Materializing a previously unvisited workbook cell extends extracted_keys.
    graph.replace_node_formula("Sheet1!C3", "=B1+D1", None, workbook=source)
    assert graph.extracted_keys == frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1", "Sheet1!D1"})

    projection = IdentityTransitCompression().project(graph)
    assert projection.extracted_keys == frozenset(
        {"Sheet1!A1", "Sheet1!B1", "Sheet1!C1", "Sheet1!D1"}
    )
    assert "Sheet1!B1" not in projection


def test_extracted_keys_round_trip_json_cache_and_pickle(tmp_path: Path) -> None:
    source = tmp_path / "chain.xlsx"
    _write_chain_workbook(source)

    targets = ["Sheet1!C1"]
    graph = create_dependency_graph(source, targets)
    graph.move_node("Sheet1!C1", "Sheet1!C5")

    # JSON cache round-trip (including vacated key C1 absent from current nodes).
    cache_path = tmp_path / "graph.json"
    meta = build_graph_cache_meta(source, targets)
    save_graph_cache(cache_path, graph, meta)
    from_json = try_load_graph_cache(cache_path, expected_meta=meta)
    assert from_json is not None
    assert from_json.extracted_keys == frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"})

    # Multipart pickle round-trip (including vacated key C1 absent from current nodes).
    pkl_path = tmp_path / "graph.pkl"
    dump_graph(graph, pkl_path)
    from_pkl = load_graph(pkl_path)
    assert from_pkl.extracted_keys == frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"})


def test_strip_validation_coords_splits_rectangles_and_drops_empty_rules() -> None:
    from excel_grapher.grapher.cell_validation import strip_validation_coords

    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws.add_data_validation(
        DataValidation(type="whole", operator="between", formula1="1", formula2="9", sqref="A1:C3")
    )
    ws.add_data_validation(DataValidation(type="list", formula1='"x,y"', sqref="E5"))
    ws.add_data_validation(
        DataValidation(type="decimal", operator="greaterThan", formula1="0", sqref="G1:G4")
    )

    strip_validation_coords({"Sheet1": ws}, {"Sheet1": {"B2", "E5"}})

    dvs = ws.data_validations.dataValidation
    assert len(dvs) == 2

    covered_first: list[tuple[int, int]] = []
    for rng in dvs[0].sqref.ranges:
        for row in range(rng.min_row, rng.max_row + 1):
            for col in range(rng.min_col, rng.max_col + 1):
                covered_first.append((col, row))
    expected_border = {
        (col, row) for col in range(1, 4) for row in range(1, 4) if (col, row) != (2, 2)
    }
    assert len(covered_first) == 8
    assert set(covered_first) == expected_border
    assert str(dvs[1].sqref) == "G1:G4"


def _write_rich_workbook(path: Path) -> None:
    wb = fastpyxl.Workbook()
    summary = wb.active
    assert summary is not None
    summary.title = "Summary"
    summary["A1"] = "Executive Dashboard"
    summary["B2"] = "=Sheet1!B1+100"

    ws = wb.create_sheet("Sheet1")
    ws["A1"] = 0.10
    ws["A1"].font = Font(bold=True, color="00FF0000")
    ws["A1"].fill = PatternFill(fill_type="solid", fgColor="00FFFF00")
    ws["A1"].number_format = "0.00%"
    ws["B1"] = "=A1*2"
    ws["B1"].number_format = "0.00%"
    ws["G1"] = "Merged Banner"
    ws.merge_cells("G1:H1")
    ws["Z99"] = "Untouched Note"

    wb.defined_names.add(DefinedName(name="FixedMargin", attr_text="0.05"))
    wb.defined_names.add(DefinedName(name="LocalBanner", attr_text="Sheet1!$G$1", localSheetId=1))
    wb.save(path)
    wb.close()


def test_in_place_preserves_styles_sheets_off_closure_cells_defined_names_and_sets_full_calc(
    tmp_path: Path,
) -> None:
    path = tmp_path / "rich.xlsx"
    _write_rich_workbook(path)

    graph = create_dependency_graph(path, ["Sheet1!B1"])
    graph.set_node_value("Sheet1!A1", 0.25)
    graph.replace_node_formula("Sheet1!B1", "=A1*4", None)

    write_workbook(graph, path, in_place=True)

    wb = fastpyxl.load_workbook(path)
    try:
        assert wb.sheetnames == ["Summary", "Sheet1"]
        assert wb["Summary"]["A1"].value == "Executive Dashboard"
        assert wb["Summary"]["B2"].value == "=Sheet1!B1+100"

        ws = wb["Sheet1"]
        assert ws["A1"].value == pytest.approx(0.25)
        assert ws["A1"].font.bold is True
        assert ws["A1"].fill.fill_type == "solid"
        assert ws["A1"].number_format == "0.00%"
        assert ws["B1"].value == "=A1*4"
        assert ws["B1"].number_format == "0.00%"
        assert ws["Z99"].value == "Untouched Note"
        assert [str(rng) for rng in ws.merged_cells.ranges] == ["G1:H1"]

        assert wb.defined_names["FixedMargin"].attr_text == "0.05"
        assert ws.defined_names["LocalBanner"].attr_text == "Sheet1!$G$1"
        assert wb.calculation.fullCalcOnLoad is True
    finally:
        wb.close()


def test_template_mode_patches_into_new_destination_and_honors_overwrite(
    tmp_path: Path,
) -> None:
    source = tmp_path / "template.xlsx"
    dest = tmp_path / "patched.xlsx"
    _write_rich_workbook(source)
    original_bytes = source.read_bytes()

    graph = create_dependency_graph(source, ["Sheet1!B1"])
    graph.set_node_value("Sheet1!A1", 0.5)

    write_workbook(graph, dest, template=source)
    assert source.read_bytes() == original_bytes

    wb = fastpyxl.load_workbook(dest)
    try:
        assert wb["Sheet1"]["A1"].value == pytest.approx(0.5)
        assert wb["Sheet1"]["Z99"].value == "Untouched Note"
        assert wb["Summary"]["A1"].value == "Executive Dashboard"
    finally:
        wb.close()

    with pytest.raises(FileExistsError, match="patched.xlsx"):
        write_workbook(graph, dest, template=source)

    graph.set_node_value("Sheet1!A1", 0.75)
    write_workbook(graph, dest, template=source, overwrite=True)
    wb2 = fastpyxl.load_workbook(dest)
    try:
        assert wb2["Sheet1"]["A1"].value == pytest.approx(0.75)
    finally:
        wb2.close()


def test_in_place_path_and_extension_validation(tmp_path: Path) -> None:
    source = tmp_path / "src.xlsx"
    _write_chain_workbook(source)
    graph = create_dependency_graph(source, ["Sheet1!C1"])

    with pytest.raises(FileNotFoundError):
        write_workbook(graph, tmp_path / "missing.xlsx", in_place=True)

    subdir = tmp_path / "dir_dest"
    subdir.mkdir()
    with pytest.raises(IsADirectoryError):
        write_workbook(graph, subdir, in_place=True)

    other = tmp_path / "other.xlsx"
    _write_chain_workbook(other)
    with pytest.raises(ValueError, match="in_place"):
        write_workbook(graph, source, in_place=True, template=other)

    with pytest.raises(ValueError, match=r"\.xlsm"):
        write_workbook(graph, tmp_path / "out.xlsm", template=source)


def test_in_place_preserves_xlsm_vba_project(tmp_path: Path) -> None:
    with zipfile.ZipFile(_LIC_DSF_XLSM) as zf:
        vba_bytes = zf.read("xl/vbaProject.bin")
    vba_bin = tmp_path / "vbaProject.bin"
    vba_bin.write_bytes(vba_bytes)

    xlsm_path = tmp_path / "macro_book.xlsm"
    xwb = xlsxwriter.Workbook(xlsm_path)
    xwb.add_vba_project(str(vba_bin))
    xws = xwb.add_worksheet("Sheet1")
    xws.write_number(0, 0, 7)
    xws.write_formula(0, 1, "=A1*3", None, 21)
    xws.write_string(4, 4, "Keep macro note")
    xwb.close()

    graph = create_dependency_graph(xlsm_path, ["Sheet1!B1"])
    graph.set_node_value("Sheet1!A1", 12)

    with pytest.raises(ValueError, match=r"\.xlsm"):
        write_workbook(graph, tmp_path / "wrong.xlsx", template=xlsm_path)

    write_workbook(graph, xlsm_path, in_place=True)

    with zipfile.ZipFile(xlsm_path) as zf_after:
        assert zf_after.read("xl/vbaProject.bin") == vba_bytes

    wb = fastpyxl.load_workbook(xlsm_path)
    try:
        assert wb["Sheet1"]["A1"].value == 12
        assert wb["Sheet1"]["B1"].value == "=A1*3"
        assert wb["Sheet1"]["E5"].value == "Keep macro note"
    finally:
        wb.close()


def test_in_place_clears_vacated_cells_across_move_compress_projection_and_caches(
    tmp_path: Path,
) -> None:
    # 1. Chained move_node clears original C1 while keeping border style and transient C2 untouched.
    move_book = tmp_path / "move.xlsx"
    _write_chain_workbook(move_book)
    wb_init = fastpyxl.load_workbook(move_book)
    thin = Side(style="thin", color="00000000")
    wb_init["Sheet1"]["C1"].border = Border(bottom=thin)
    wb_init["Sheet1"]["C2"] = "transient bystander"
    wb_init.save(move_book)
    wb_init.close()

    graph = create_dependency_graph(move_book, ["Sheet1!C1"])
    # Move C1 -> C4 -> C5 (C2 stays untouched because we do not land on it).
    graph.move_node("Sheet1!C1", "Sheet1!C4")
    graph.move_node("Sheet1!C4", "Sheet1!C5")
    write_workbook(graph, move_book, in_place=True)

    wb = fastpyxl.load_workbook(move_book)
    try:
        ws = wb["Sheet1"]
        assert ws["C1"].value is None
        assert ws["C1"].border.bottom.style == "thin"
        assert ws["C4"].value is None
        assert ws["C5"].value == "=B1*2"
        assert ws["C2"].value == "transient bystander"
        assert ws["Z99"].value == "off-closure"
    finally:
        wb.close()

    # 2. In-place compress_identity_transits clears collapsed B1.
    comp_book = tmp_path / "compress.xlsx"
    _write_chain_workbook(comp_book)
    comp_graph = create_dependency_graph(
        comp_book, ["Sheet1!C1"], capture_dependency_provenance=True
    )
    comp_graph.compress_identity_transits()
    write_workbook(comp_graph, comp_book, in_place=True)

    wb = fastpyxl.load_workbook(comp_book)
    try:
        ws = wb["Sheet1"]
        assert ws["B1"].value is None
        assert ws["C1"].value == "=A1*2"
        assert ws["Z99"].value == "off-closure"
    finally:
        wb.close()

    # 3. ProjectionResult clears collapsed B1 in template-patched output.
    proj_src = tmp_path / "proj_src.xlsx"
    proj_out = tmp_path / "proj_out.xlsx"
    _write_chain_workbook(proj_src)
    base_graph = create_dependency_graph(
        proj_src, ["Sheet1!C1"], capture_dependency_provenance=True
    )
    projection = IdentityTransitCompression().project(base_graph)
    write_workbook(projection, proj_out, template=proj_src)

    wb = fastpyxl.load_workbook(proj_out)
    try:
        ws = wb["Sheet1"]
        assert ws["B1"].value is None
        assert ws["C1"].value == "=A1*2"
        assert ws["Z99"].value == "off-closure"
    finally:
        wb.close()

    # 4. Restored graph from JSON cache and pickle still clears vacated cell on in-place write.
    for suffix in ("json", "pkl"):
        book = tmp_path / f"cached_{suffix}.xlsx"
        _write_chain_workbook(book)
        g = create_dependency_graph(book, ["Sheet1!C1"])
        g.move_node("Sheet1!C1", "Sheet1!C6")
        if suffix == "json":
            cpath = tmp_path / "g.json"
            meta = build_graph_cache_meta(book, ["Sheet1!C1"])
            save_graph_cache(cpath, g, meta)
            restored = try_load_graph_cache(cpath, expected_meta=meta)
            assert restored is not None
        else:
            ppath = tmp_path / "g.pkl"
            dump_graph(g, ppath)
            restored = load_graph(ppath)
        write_workbook(restored, book, in_place=True)
        wb = fastpyxl.load_workbook(book)
        try:
            assert wb["Sheet1"]["C1"].value is None
            assert wb["Sheet1"]["C6"].value == "=B1*2"
        finally:
            wb.close()


def test_in_place_refuses_overwriting_occupied_off_closure_cells_and_array_blocks(
    tmp_path: Path,
) -> None:
    path = tmp_path / "collision.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 1
    ws["A2"] = 2
    ws["A3"] = 3
    ws["B1"] = "=A1*10"
    ws["Z99"] = "Do not clobber"
    ws["F1"] = ArrayFormula("F1:F3", "=A1:A3*5")
    wb.save(path)
    wb.close()
    before_bytes = path.read_bytes()

    # Collision with occupied off-closure literal cell Z99.
    g1 = create_dependency_graph(path, ["Sheet1!B1"])
    g1.move_node("Sheet1!B1", "Sheet1!Z99")
    with pytest.raises(ValueError, match="Sheet1!Z99"):
        write_workbook(g1, path, in_place=True)
    assert path.read_bytes() == before_bytes

    # Collision with interior cell F2 of an off-closure ArrayFormula F1:F3.
    g2 = create_dependency_graph(path, ["Sheet1!B1"])
    g2.move_node("Sheet1!B1", "Sheet1!F2")
    with pytest.raises(ValueError, match="F1:F3"):
        write_workbook(g2, path, in_place=True)
    assert path.read_bytes() == before_bytes

    # Planned ArrayFormula spilling onto occupied off-closure cell Z99 fails closed.
    g3 = DependencyGraph(sheet_order=["Sheet1"])
    g3.add_node(
        make_cell_node(
            "Sheet1",
            "Z",
            98,
            is_leaf=False,
            formula_ast=parse_preserving_axes("=1", anchor="Sheet1!Z98"),
            is_array_formula=True,
            array_formula_ref="Z98:Z99",
        )
    )
    with pytest.raises(ValueError, match="Z99"):
        write_workbook(g3, path, in_place=True)
    assert path.read_bytes() == before_bytes


def test_in_place_round_trips_dynamic_array_and_clears_stale_spill_literals(
    tmp_path: Path,
) -> None:
    path = tmp_path / "dyn_in_place.xlsx"
    xwb = xlsxwriter.Workbook(path)
    xws = xwb.add_worksheet("Sheet1")
    for row in range(3):
        xws.write_number(row, 0, row + 1)
    xws.write_dynamic_array_formula("E1:E3", "=A1:A3*2", None, 0)
    xws.write_string(0, 7, "Keep H1")
    xwb.close()

    graph = create_dependency_graph(path, ["Sheet1!E1"])
    graph.set_node_value("Sheet1!A1", 10)
    write_workbook(graph, path, in_place=True)

    wb = fastpyxl.load_workbook(path)
    try:
        ws = wb["Sheet1"]
        assert isinstance(ws["E1"].value, ArrayFormula)
        assert ws["E1"].value.ref == "E1:E3"
        assert ws["E2"].value is None
        assert ws["E3"].value is None
        assert ws["H1"].value == "Keep H1"
    finally:
        wb.close()


@pytest.mark.parametrize(
    ("sheet_name", "off_closure_formula"),
    [
        ("Sheet1", "=A2+1"),
        ("Sheet1", "=SUM(A1:A3)"),
        ("Sheet1", "=SUM(Sheet1!A1:A3)"),
        ("Sheet1", "=SUM(Sheet1!A1:Sheet1!A3)"),
        ("My Sheet", "=SUM('My Sheet'!A1:'My Sheet'!A3)"),
        ("Sheet1", "=SUM(A:A)"),
        ("Sheet1", "=SUM(2:2)"),
        ("Sheet1", "=OFFSET(A1,1,0)"),
    ],
)
def test_in_place_refuses_vacating_cell_referenced_by_off_closure_formula(
    tmp_path: Path,
    sheet_name: str,
    off_closure_formula: str,
) -> None:
    path = tmp_path / "dangling.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = sheet_name
    ws["A1"] = 1
    ws["A2"] = 2
    ws["A3"] = 3
    ws["B2"] = f"='{sheet_name}'!A2*10" if " " in sheet_name else "=A2*10"
    ws["D1"] = off_closure_formula
    wb.save(path)
    wb.close()
    before_bytes = path.read_bytes()

    target = f"'{sheet_name}'!B2" if " " in sheet_name else f"{sheet_name}!B2"
    old_leaf = f"'{sheet_name}'!A2" if " " in sheet_name else f"{sheet_name}!A2"
    new_leaf = f"'{sheet_name}'!C5" if " " in sheet_name else f"{sheet_name}!C5"

    graph = create_dependency_graph(path, [target])
    graph.move_node(old_leaf, new_leaf)

    with pytest.raises(ValueError, match="D1"):
        write_workbook(graph, path, in_place=True)
    assert path.read_bytes() == before_bytes


def test_in_place_defined_name_guard_and_retarget_upsert(tmp_path: Path) -> None:
    path = tmp_path / "named.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["B1"] = "=TaxInput*2"
    wb.defined_names.add(DefinedName(name="TaxInput", attr_text="Sheet1!$A$1"))
    wb.defined_names.add(DefinedName(name="OtherConst", attr_text="0.15"))
    wb.save(path)
    wb.close()

    graph = create_dependency_graph(path, ["Sheet1!B1"])
    graph.move_node("Sheet1!A1", "Sheet1!A5")

    # Without updating TaxInput, vacating Sheet1!A1 fails closed.
    with pytest.raises(ValueError, match="TaxInput"):
        write_workbook(graph, path, in_place=True)

    # Retargeting TaxInput in graph.named_ranges upserts TaxInput and preserves OtherConst.
    assert graph.named_ranges is not None
    graph.named_ranges["TaxInput"] = ("Sheet1", "A5")
    write_workbook(graph, path, in_place=True)

    wb_after = fastpyxl.load_workbook(path)
    try:
        assert wb_after["Sheet1"]["A1"].value is None
        assert wb_after["Sheet1"]["A5"].value == 10
        assert wb_after.defined_names["TaxInput"].attr_text == "Sheet1!$A$5"
        assert wb_after.defined_names["OtherConst"].attr_text == "0.15"
    finally:
        wb_after.close()


def test_in_place_repeated_saves_reconcile_validations_and_default_bindings_workbook(
    tmp_path: Path,
) -> None:
    path = tmp_path / "validated.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5.0
    ws["A2"] = 6.0
    ws["A3"] = 7.0
    ws["B1"] = "Revenue Label"
    ws["C1"] = "=A1*2"
    ws.add_data_validation(
        DataValidation(
            type="decimal",
            operator="between",
            formula1="0",
            formula2="100",
            sqref="A1:A3",
        )
    )
    wb.save(path)
    wb.close()

    bindings = validate_bindings_document(
        {
            "schema_version": "1.21.0",
            "series": [
                {
                    "id": "rate",
                    "sheet": "Sheet1",
                    "data_range": "Sheet1!A1",
                    "layout": "scalar",
                    "input": {},
                    "domain": {"real_between": {"min": 1.0, "max": 20.0}},
                    "structure": {
                        "measure": {
                            "concept": "OBS_VALUE",
                            "dtype": "float",
                            "bind": {"kind": "data_cell", "read": "float"},
                        },
                        "dimensions": [
                            {
                                "concept": "METRIC",
                                "role": "key",
                                "scope": "series",
                                "dtype": "string",
                                "bind": {"kind": "cell", "address": "Sheet1!B1", "read": "string"},
                            }
                        ],
                    },
                    "key": ["METRIC"],
                },
                {
                    "id": "out",
                    "sheet": "Sheet1",
                    "data_range": "Sheet1!C1",
                    "layout": "scalar",
                    "output": {"compute": {"name": "compute_out"}},
                    "structure": {
                        "measure": {
                            "concept": "OBS_VALUE",
                            "dtype": "float",
                            "bind": {"kind": "data_cell", "read": "float"},
                        },
                        "dimensions": [],
                    },
                    "key": [],
                },
            ],
        }
    )

    # Save twice in place without passing bindings_workbook explicitly.
    for next_val in (8.0, 12.0):
        graph = create_dependency_graph(path, ["Sheet1!C1"], load_values=True)
        graph.set_node_value("Sheet1!A1", next_val)
        write_workbook(graph, path, in_place=True, series_bindings=bindings)

    wb_after = fastpyxl.load_workbook(path)
    try:
        ws_after = wb_after["Sheet1"]
        assert ws_after["A1"].value == pytest.approx(12.0)
        assert ws_after["B1"].value == "Revenue Label"
        dvs = ws_after.data_validations.dataValidation
        # Exactly 2 rules: split off-closure A2:A3 rule + single fresh A1 rule (no duplicates).
        assert len(dvs) == 2
        sqrefs = {str(dv.sqref): (dv.formula1, dv.formula2) for dv in dvs}
        assert sqrefs == {
            "A2:A3": ("0", "100"),
            "A1": ("1", "20"),
        }
    finally:
        wb_after.close()


def test_in_place_shared_formulas_coexist_with_off_closure_shared_formulas(
    tmp_path: Path,
) -> None:
    from excel_grapher.grapher.shared_formulas import SharedFormula

    path = tmp_path / "shared_in_place.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    for row in (1, 2, 3):
        ws[f"A{row}"] = row
    ws["B1"] = SharedFormula(0, ref="B1:B3", text="=A1*2")
    ws["B2"] = SharedFormula(0)
    ws["B3"] = SharedFormula(0)
    ws["D1"] = SharedFormula(1, ref="D1:D2", text="=A1+10")
    ws["D2"] = SharedFormula(1)
    wb.save(path)
    wb.close()

    graph = create_dependency_graph(
        path, ["Sheet1!B1", "Sheet1!B2", "Sheet1!B3"], warm_formula_shapes=True
    )
    graph.set_node_value("Sheet1!A1", 100)
    graph.formula_shapes = warm_formula_shapes(graph)
    write_workbook(graph, path, in_place=True, shared_formulas="require")

    wb_after = fastpyxl.load_workbook(path)
    try:
        ws_after = wb_after["Sheet1"]
        assert ws_after["A1"].value == 100
        assert ws_after["B1"].value == "=A1*2"
        assert ws_after["B2"].value == "=A2*2"
        assert ws_after["B3"].value == "=A3*2"
        assert ws_after["D1"].value == "=A1+10"
        assert ws_after["D2"].value == "=A2+10"
    finally:
        wb_after.close()


def test_data_validations_none_vs_tuple_persists_across_copy_projection_and_caches(
    tmp_path: Path,
) -> None:
    source = tmp_path / "chain.xlsx"
    _write_chain_workbook(source)

    assert DependencyGraph().data_validations is None

    targets = ["Sheet1!C1"]
    graph = create_dependency_graph(source, targets, capture_dependency_provenance=True)
    assert graph.data_validations == ()
    assert graph.copy().data_validations == ()

    projection = IdentityTransitCompression().project(graph)
    assert projection.data_validations == ()

    cache_path = tmp_path / "graph.json"
    meta = build_graph_cache_meta(source, targets)
    save_graph_cache(cache_path, graph, meta)
    from_json = try_load_graph_cache(cache_path, expected_meta=meta)
    assert from_json is not None
    assert from_json.data_validations == ()

    pkl_path = tmp_path / "graph.pkl"
    dump_graph(graph, pkl_path)
    from_pkl = load_graph(pkl_path)
    assert from_pkl.data_validations == ()


def test_in_place_preserves_extracted_validations_and_relocates_moved_cell(
    tmp_path: Path,
) -> None:
    path = tmp_path / "preserve_dv.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5
    ws["B1"] = "Yes"
    ws["C1"] = 10
    ws["D1"] = '=IF(B1="Yes",A1+C1,0)'
    ws.add_data_validation(
        DataValidation(
            type="decimal",
            operator="between",
            formula1="0",
            formula2="100",
            sqref="A1",
        )
    )
    ws.add_data_validation(DataValidation(type="list", formula1='"Yes,No"', sqref="B1"))
    ws.add_data_validation(
        DataValidation(
            type="whole",
            operator="between",
            formula1="1",
            formula2="50",
            sqref="C1",
        )
    )
    wb.save(path)
    wb.close()

    graph = create_dependency_graph(path, ["Sheet1!D1"])
    graph.set_node_value("Sheet1!A1", 8)
    graph.move_node("Sheet1!C1", "Sheet1!C3")
    write_workbook(graph, path, in_place=True)

    wb_after = fastpyxl.load_workbook(path)
    try:
        ws_after = wb_after["Sheet1"]
        assert ws_after["A1"].value == 8
        assert ws_after["C1"].value is None
        assert ws_after["C3"].value == 10
        sqrefs = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in ws_after.data_validations.dataValidation
        }
        # Retained A1 and B1 keep their validations; moved C1 relocates to C3 and vacates C1.
        assert sqrefs == {
            "A1": ("decimal", "0", "100"),
            "B1": ("list", '"Yes,No"', None),
            "C3": ("whole", "1", "50"),
        }
    finally:
        wb_after.close()


def test_in_place_cell_type_env_overrides_constrained_only_and_never_deletes_unconstrained(
    tmp_path: Path,
) -> None:
    path = tmp_path / "sparse_env.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5.0
    ws["B1"] = "Yes"
    ws["C1"] = 10.0
    ws["D1"] = '=IF(B1="Yes",A1+C1,0)'
    ws.add_data_validation(
        DataValidation(
            type="decimal",
            operator="between",
            formula1="0",
            formula2="100",
            sqref="A1",
        )
    )
    ws.add_data_validation(DataValidation(type="list", formula1='"Yes,No"', sqref="B1"))
    ws.add_data_validation(
        DataValidation(
            type="decimal",
            operator="between",
            formula1="1",
            formula2="50",
            sqref="C1",
        )
    )
    wb.save(path)
    wb.close()

    graph = create_dependency_graph(path, ["Sheet1!D1"])
    # Constrained A1 overrides; unconstrained C1 does NOT delete C1's worksheet validation;
    # B1 stays intact. Explicit removal happens on graph.data_validations.
    graph.cell_type_env = {
        "Sheet1!A1": CellType(
            kind=CellKind.NUMBER,
            real_interval=RealIntervalDomain(min=1.0, max=20.0),
        ),
        "Sheet1!C1": CellType(kind=CellKind.NUMBER),
    }
    write_workbook(graph, path, in_place=True)

    wb_after = fastpyxl.load_workbook(path)
    try:
        ws_after = wb_after["Sheet1"]
        sqrefs = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in ws_after.data_validations.dataValidation
        }
        assert sqrefs == {
            "A1": ("decimal", "1", "20"),
            "B1": ("list", '"Yes,No"', None),
            "C1": ("decimal", "1", "50"),
        }
    finally:
        wb_after.close()


def test_in_place_series_bindings_overlay_default_and_authoritative_opt_in(
    tmp_path: Path,
) -> None:
    path = tmp_path / "bindings_governed.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5.0
    ws["A2"] = 6.0
    ws["A3"] = 7.0
    ws["B1"] = "Yes"
    ws["C1"] = '=IF(B1="Yes",A1*2,0)'
    ws.add_data_validation(
        DataValidation(
            type="decimal",
            operator="between",
            formula1="0",
            formula2="100",
            sqref="A1:A3",
        )
    )
    ws.add_data_validation(DataValidation(type="list", formula1='"Yes,No"', sqref="B1"))
    wb.save(path)
    wb.close()

    def _bindings(*, with_domain: bool):
        rate_series: dict[str, object] = {
            "id": "rate",
            "sheet": "Sheet1",
            "data_range": "Sheet1!A1",
            "layout": "scalar",
            "input": {},
            "structure": {
                "measure": {
                    "concept": "OBS_VALUE",
                    "dtype": "float",
                    "bind": {"kind": "data_cell", "read": "float"},
                },
                "dimensions": [],
            },
            "key": [],
        }
        if with_domain:
            rate_series["domain"] = {"real_between": {"min": 1.0, "max": 20.0}}
        return validate_bindings_document(
            {
                "schema_version": "1.21.0",
                "series": [
                    rate_series,
                    {
                        "id": "out",
                        "sheet": "Sheet1",
                        "data_range": "Sheet1!C1",
                        "layout": "scalar",
                        "output": {"compute": {"name": "compute_out"}},
                        "structure": {
                            "measure": {
                                "concept": "OBS_VALUE",
                                "dtype": "float",
                                "bind": {"kind": "data_cell", "read": "float"},
                            },
                            "dimensions": [],
                        },
                        "key": [],
                    },
                ],
            }
        )

    # First save: bound A1 gets 1..20; off-closure A2:A3 stays 0..100; unbound in-closure B1 stays Yes/No.
    g1 = create_dependency_graph(path, ["Sheet1!C1"], load_values=True)
    write_workbook(g1, path, in_place=True, series_bindings=_bindings(with_domain=True))

    wb_mid = fastpyxl.load_workbook(path)
    try:
        sqrefs_mid = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in wb_mid["Sheet1"].data_validations.dataValidation
        }
        assert sqrefs_mid == {
            "A2:A3": ("decimal", "0", "100"),
            "A1": ("decimal", "1", "20"),
            "B1": ("list", '"Yes,No"', None),
        }
    finally:
        wb_mid.close()

    # Second save (default "overlay"): undomained bound input preserves extracted A1 rule.
    g2 = create_dependency_graph(path, ["Sheet1!C1"], load_values=True)
    write_workbook(g2, path, in_place=True, series_bindings=_bindings(with_domain=False))

    wb_overlay = fastpyxl.load_workbook(path)
    try:
        sqrefs_overlay = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in wb_overlay["Sheet1"].data_validations.dataValidation
        }
        assert sqrefs_overlay == {
            "A2:A3": ("decimal", "0", "100"),
            "A1": ("decimal", "1", "20"),
            "B1": ("list", '"Yes,No"', None),
        }
    finally:
        wb_overlay.close()

    # Third save (opt-in "authoritative"): removing domain from bound input clears A1 while keeping A2:A3 and B1.
    g3 = create_dependency_graph(path, ["Sheet1!C1"], load_values=True)
    write_workbook(
        g3,
        path,
        in_place=True,
        series_bindings=_bindings(with_domain=False),
        bindings_validation_mode="authoritative",
    )

    wb_after = fastpyxl.load_workbook(path)
    try:
        sqrefs_after = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in wb_after["Sheet1"].data_validations.dataValidation
        }
        assert sqrefs_after == {
            "A2:A3": ("decimal", "0", "100"),
            "B1": ("list", '"Yes,No"', None),
        }
    finally:
        wb_after.close()


def test_in_place_dropping_data_validations_clears_omitted_cells_and_honors_opt_out(
    tmp_path: Path,
) -> None:
    path = tmp_path / "authoritative_dv.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5.0
    ws["B1"] = "Yes"
    ws["C1"] = '=IF(B1="Yes",A1*2,0)'
    ws["Z9"] = 3
    ws.add_data_validation(
        DataValidation(
            type="decimal",
            operator="between",
            formula1="0",
            formula2="100",
            sqref="A1",
        )
    )
    ws.add_data_validation(DataValidation(type="list", formula1='"Yes,No"', sqref="B1"))
    ws.add_data_validation(
        DataValidation(
            type="whole",
            operator="between",
            formula1="1",
            formula2="10",
            sqref="Z9",
        )
    )
    wb.save(path)
    wb.close()

    # With include_cell_validation=False, even clearing graph.data_validations preserves retained validations.
    g_opt_out = create_dependency_graph(path, ["Sheet1!C1"])
    g_opt_out.data_validations = ()
    write_workbook(g_opt_out, path, in_place=True, include_cell_validation=False)

    wb_opt_out = fastpyxl.load_workbook(path)
    try:
        sqrefs_opt_out = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in wb_opt_out["Sheet1"].data_validations.dataValidation
        }
        assert sqrefs_opt_out == {
            "A1": ("decimal", "0", "100"),
            "B1": ("list", '"Yes,No"', None),
            "Z9": ("whole", "1", "10"),
        }
    finally:
        wb_opt_out.close()

    # Clearing graph.data_validations = () removes B1 while authored cell_type_env writes A1;
    # off-closure Z9 stays intact.
    g_auth = create_dependency_graph(path, ["Sheet1!C1"])
    g_auth.data_validations = ()
    g_auth.cell_type_env = {
        "Sheet1!A1": CellType(
            kind=CellKind.NUMBER,
            real_interval=RealIntervalDomain(min=1.0, max=20.0),
        ),
    }
    write_workbook(g_auth, path, in_place=True)

    wb_after = fastpyxl.load_workbook(path)
    try:
        sqrefs_after = {
            str(dv.sqref): (dv.type, dv.formula1, dv.formula2)
            for dv in wb_after["Sheet1"].data_validations.dataValidation
        }
        assert sqrefs_after == {
            "A1": ("decimal", "1", "20"),
            "Z9": ("whole", "1", "10"),
        }
    finally:
        wb_after.close()


def test_in_place_refuses_writing_onto_merged_non_anchor_cells_and_allows_anchor(
    tmp_path: Path,
) -> None:
    path = tmp_path / "merged_collision.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    ws["G1"] = "Merged Banner"
    ws.merge_cells("G1:H2")
    # Empty merged range (anchor value is None) still has read-only MergedCell at K1.
    ws.merge_cells("J1:K1")
    wb.save(path)
    wb.close()
    before_bytes = path.read_bytes()

    # Moving a node onto non-anchor cell H1 of occupied merged range G1:H2 fails closed with ValueError.
    g1 = create_dependency_graph(path, ["Sheet1!B1"])
    g1.move_node("Sheet1!B1", "Sheet1!H1")
    with pytest.raises(ValueError, match="G1:H2"):
        write_workbook(g1, path, in_place=True)
    assert path.read_bytes() == before_bytes

    # Moving a node onto non-anchor cell K1 of empty merged range J1:K1 fails closed with ValueError.
    g2 = create_dependency_graph(path, ["Sheet1!B1"])
    g2.move_node("Sheet1!B1", "Sheet1!K1")
    with pytest.raises(ValueError, match="J1:K1"):
        write_workbook(g2, path, in_place=True)
    assert path.read_bytes() == before_bytes

    # Planned ArrayFormula spilling onto non-anchor cell H2 of merged range G1:H2 fails closed with ValueError.
    g3 = DependencyGraph(sheet_order=["Sheet1"])
    g3.add_node(
        make_cell_node(
            "Sheet1",
            "H",
            3,
            is_leaf=False,
            formula_ast=parse_preserving_axes("=1", anchor="Sheet1!H3"),
            is_array_formula=True,
            array_formula_ref="H2:H3",
        )
    )
    with pytest.raises(ValueError, match="G1:H2"):
        write_workbook(g3, path, in_place=True)
    assert path.read_bytes() == before_bytes

    # Writing back to the top-left anchor cell G1 when G1 is part of the extracted graph succeeds.
    ws_anchor_path = tmp_path / "merged_anchor.xlsx"
    wb_anchor = fastpyxl.Workbook()
    ws_anchor = wb_anchor.active
    assert ws_anchor is not None
    ws_anchor.title = "Sheet1"
    ws_anchor["G1"] = 5
    ws_anchor.merge_cells("G1:H1")
    ws_anchor["B1"] = "=G1*3"
    wb_anchor.save(ws_anchor_path)
    wb_anchor.close()

    g_anchor = create_dependency_graph(ws_anchor_path, ["Sheet1!B1"])
    g_anchor.set_node_value("Sheet1!G1", 9)
    write_workbook(g_anchor, ws_anchor_path, in_place=True)

    wb_after = fastpyxl.load_workbook(ws_anchor_path)
    try:
        ws_after = wb_after["Sheet1"]
        assert ws_after["G1"].value == 9
        assert [str(rng) for rng in ws_after.merged_cells.ranges] == ["G1:H1"]
    finally:
        wb_after.close()


def _make_label_bindings() -> dict[str, object]:
    return {
        "schema_version": "1.21.0",
        "series": [
            {
                "id": "rate",
                "sheet": "Sheet1",
                "data_range": "Sheet1!A1",
                "layout": "scalar",
                "input": {},
                "structure": {
                    "measure": {
                        "concept": "OBS_VALUE",
                        "dtype": "float",
                        "bind": {"kind": "data_cell", "read": "float"},
                    },
                    "dimensions": [
                        {
                            "concept": "METRIC",
                            "role": "key",
                            "scope": "series",
                            "dtype": "string",
                            "bind": {"kind": "cell", "address": "Sheet1!B1", "read": "string"},
                        }
                    ],
                },
                "key": ["METRIC"],
            },
            {
                "id": "out",
                "sheet": "Sheet1",
                "data_range": "Sheet1!C1",
                "layout": "scalar",
                "output": {"compute": {"name": "compute_out"}},
                "structure": {
                    "measure": {
                        "concept": "OBS_VALUE",
                        "dtype": "float",
                        "bind": {"kind": "data_cell", "read": "float"},
                    },
                    "dimensions": [],
                },
                "key": [],
            },
        ],
    }


def test_template_with_distinct_bindings_workbook_allows_bound_label_overwrite(
    tmp_path: Path,
) -> None:
    template_path = tmp_path / "template.xlsx"
    bindings_wb_path = tmp_path / "bindings_source.xlsx"
    dest_path = tmp_path / "patched.xlsx"

    for path, label_text in (
        (template_path, "Old Template Label"),
        (bindings_wb_path, "Fresh Bindings Label"),
    ):
        wb = fastpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Sheet1"
        ws["A1"] = 5.0
        ws["B1"] = label_text
        ws["C1"] = "=A1*2"
        ws["Z99"] = "Off-closure bystander"
        wb.save(path)
        wb.close()

    bindings = validate_bindings_document(_make_label_bindings())
    graph = create_dependency_graph(template_path, ["Sheet1!C1"], load_values=True)
    graph.set_node_value("Sheet1!A1", 11.0)

    # same_as_base=False: bound label Sheet1!B1 from bindings_wb_path should overwrite
    # template's existing B1 without triggering an off-graph collision error.
    write_workbook(
        graph,
        dest_path,
        template=template_path,
        series_bindings=bindings,
        bindings_workbook=bindings_wb_path,
        include_bound_labels=True,
    )

    wb_after = fastpyxl.load_workbook(dest_path)
    try:
        ws_after = wb_after["Sheet1"]
        assert ws_after["A1"].value == pytest.approx(11.0)
        assert ws_after["B1"].value == "Fresh Bindings Label"
        assert ws_after["Z99"].value == "Off-closure bystander"
    finally:
        wb_after.close()

    # Unrelated occupied off-closure cell Z99 is still protected against graph collisions.
    graph.move_node("Sheet1!C1", "Sheet1!Z99")
    with pytest.raises(ValueError, match="Sheet1!Z99"):
        write_workbook(
            graph,
            tmp_path / "collision.xlsx",
            template=template_path,
            series_bindings=bindings,
            bindings_workbook=bindings_wb_path,
            include_bound_labels=True,
        )


def test_in_place_same_as_base_preserves_extracted_bound_label_when_removed_or_projected(
    tmp_path: Path,
) -> None:
    bindings = validate_bindings_document(_make_label_bindings())

    # Build a workbook where Sheet1!B1 is both a bound label AND referenced by a formula
    # so B1 enters graph.extracted_keys, then remove B1 from the graph.
    path = tmp_path / "bound_label_in_closure.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 5.0
    ws["B1"] = "Revenue Label"
    ws["C1"] = '=IF(B1="Revenue Label",A1*2,0)'
    wb.save(path)
    wb.close()

    graph = create_dependency_graph(path, ["Sheet1!C1"], load_values=True)
    assert graph.extracted_keys is not None
    assert "Sheet1!B1" in graph.extracted_keys
    # Rewrite C1 to no longer reference B1, then remove B1 from the graph.
    graph.replace_node_formula("Sheet1!C1", "=A1*3", None)
    graph.remove_node("Sheet1!B1")
    assert "Sheet1!B1" not in graph

    # With include_bound_labels=True (default) and same_as_base=True, Sheet1!B1 must NOT be cleared.
    write_workbook(graph, path, in_place=True, series_bindings=bindings, include_bound_labels=True)

    wb_after = fastpyxl.load_workbook(path)
    try:
        ws_after = wb_after["Sheet1"]
        assert ws_after["B1"].value == "Revenue Label"
        assert ws_after["C1"].value == "=A1*3"
    finally:
        wb_after.close()

    # With include_bound_labels=False, vacating B1 clears it as normal.
    write_workbook(graph, path, in_place=True, series_bindings=bindings, include_bound_labels=False)

    wb_cleared = fastpyxl.load_workbook(path)
    try:
        assert wb_cleared["Sheet1"]["B1"].value is None
    finally:
        wb_cleared.close()

    # ProjectionResult collapsing a formula-valued bound label preserves it in template mode
    # when template == bindings_workbook (same_as_base=True).
    proj_path = tmp_path / "bound_label_proj.xlsx"
    proj_out = tmp_path / "bound_label_proj_out.xlsx"
    wb_proj = fastpyxl.Workbook()
    ws_proj = wb_proj.active
    assert ws_proj is not None
    ws_proj.title = "Sheet1"
    ws_proj["A1"] = 5.0
    ws_proj["D1"] = "Revenue Label"
    ws_proj["B1"] = "=D1"  # Identity transit that is also the bound label at B1
    ws_proj["C1"] = '=IF(B1="Revenue Label",A1*2,0)'
    wb_proj.save(proj_path)
    wb_proj.close()

    proj_graph = create_dependency_graph(
        proj_path, ["Sheet1!C1"], load_values=True, capture_dependency_provenance=True
    )
    projection = IdentityTransitCompression().project(proj_graph)
    assert "Sheet1!B1" not in projection
    write_workbook(
        projection,
        proj_out,
        template=proj_path,
        series_bindings=bindings,
        include_bound_labels=True,
    )

    wb_proj_after = fastpyxl.load_workbook(proj_out)
    try:
        assert wb_proj_after["Sheet1"]["B1"].value == "=D1"
    finally:
        wb_proj_after.close()


def test_in_place_dangling_guard_case_insensitive_sheets_and_leading_equals_defined_name(
    tmp_path: Path,
) -> None:
    # 1. Case-insensitive sheet reference (=sheet1!A2+1) blocks vacating Sheet1!A2.
    path = tmp_path / "case_sheet.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A2"] = 10
    ws["B2"] = "=A2*2"
    ws["D1"] = "=sheet1!A2+1"
    wb.save(path)
    wb.close()

    g = create_dependency_graph(path, ["Sheet1!B2"])
    g.move_node("Sheet1!A2", "Sheet1!C5")
    with pytest.raises(ValueError, match="D1"):
        write_workbook(g, path, in_place=True)

    # 2. Case-insensitive 3D sheet span (=SUM(sheet1:sheet3!A1:A3)) blocks vacating Sheet2!A2.
    path_3d = tmp_path / "span_3d.xlsx"
    wb3 = fastpyxl.Workbook()
    ws1 = wb3.active
    assert ws1 is not None
    ws1.title = "Sheet1"
    ws2 = wb3.create_sheet("Sheet2")
    ws3 = wb3.create_sheet("Sheet3")
    ws2["A2"] = 5
    ws2["B2"] = "=A2*3"
    ws3["D1"] = "=SUM(sheet1:sheet3!A1:A3)"
    wb3.save(path_3d)
    wb3.close()

    g3d = create_dependency_graph(path_3d, ["Sheet2!B2"])
    g3d.move_node("Sheet2!A2", "Sheet2!C5")
    with pytest.raises(ValueError, match="D1"):
        write_workbook(g3d, path_3d, in_place=True)

    # 3. DefinedName whose attr_text starts with a leading '=' still triggers the guard.
    path_dn = tmp_path / "leading_eq_dn.xlsx"
    wb_dn = fastpyxl.Workbook()
    ws_dn = wb_dn.active
    assert ws_dn is not None
    ws_dn.title = "Sheet1"
    ws_dn["A1"] = 7
    ws_dn["B1"] = "=A1*2"
    wb_dn.defined_names.add(DefinedName(name="EqTax", attr_text="=sheet1!$A$1"))
    wb_dn.save(path_dn)
    wb_dn.close()

    g_dn = create_dependency_graph(path_dn, ["Sheet1!B1"])
    g_dn.move_node("Sheet1!A1", "Sheet1!A5")
    with pytest.raises(ValueError, match="EqTax"):
        write_workbook(g_dn, path_dn, in_place=True)


def test_in_place_manual_graph_extracted_keys_none_vs_empty_frozenset(tmp_path: Path) -> None:
    path = tmp_path / "manual_patch.xlsx"
    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    ws["Z99"] = "Keep"
    wb.save(path)
    wb.close()

    # Manual graph with extracted_keys=None treats its current keys as baseline-owned
    # so callers can patch explicit cells directly.
    manual = DependencyGraph(sheet_order=["Sheet1"])
    manual.add_node(make_cell_node("Sheet1", "A", 1, is_leaf=True, value=42))
    assert manual.extracted_keys is None
    write_workbook(manual, path, in_place=True)

    wb_after = fastpyxl.load_workbook(path)
    try:
        assert wb_after["Sheet1"]["A1"].value == 42
        assert wb_after["Sheet1"]["B1"].value == "=A1*2"
        assert wb_after["Sheet1"]["Z99"].value == "Keep"
    finally:
        wb_after.close()

    # Setting extracted_keys=frozenset() opts into strict empty-baseline collision checks.
    strict_manual = DependencyGraph(sheet_order=["Sheet1"])
    strict_manual.extracted_keys = frozenset()
    strict_manual.add_node(make_cell_node("Sheet1", "A", 1, is_leaf=True, value=99))
    with pytest.raises(ValueError, match="Sheet1!A1"):
        write_workbook(strict_manual, path, in_place=True)


def test_projection_extracted_keys_is_isolated_from_later_original_graph_mutations(
    tmp_path: Path,
) -> None:
    source = tmp_path / "proj_iso.xlsx"
    _write_chain_workbook(source)

    graph = create_dependency_graph(source, ["Sheet1!C1"], capture_dependency_provenance=True)
    projection = IdentityTransitCompression().project(graph)
    expected_snapshot = frozenset({"Sheet1!A1", "Sheet1!B1", "Sheet1!C1"})
    assert projection.extracted_keys == expected_snapshot

    # Later replace_node_formula(..., workbook=...) extends graph.extracted_keys with D1,
    # but the earlier ProjectionResult snapshot must remain unchanged.
    graph.replace_node_formula("Sheet1!C1", "=B1+D1", None, workbook=source)
    assert graph.extracted_keys == expected_snapshot | {"Sheet1!D1"}
    assert projection.extracted_keys == expected_snapshot


def test_strip_validation_coords_chunks_sqref_within_limit_and_is_deterministic() -> None:
    from excel_grapher.grapher.cell_validation import strip_validation_coords

    wb = fastpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws.add_data_validation(
        DataValidation(
            type="whole",
            operator="between",
            formula1="1",
            formula2="999",
            sqref="A1:A160",
        )
    )

    removed = {f"A{row}" for row in range(2, 160, 2)}
    strip_validation_coords({"Sheet1": ws}, {"Sheet1": removed})

    dvs = ws.data_validations.dataValidation
    assert len(dvs) >= 2
    covered: set[tuple[int, int]] = set()
    for dv in dvs:
        assert len(str(dv.sqref)) <= 255
        assert dv.type == "whole"
        assert dv.operator == "between"
        assert dv.formula1 == "1"
        assert dv.formula2 == "999"
        for rng in dv.sqref.ranges:
            for row in range(rng.min_row, rng.max_row + 1):
                for col in range(rng.min_col, rng.max_col + 1):
                    covered.add((col, row))
    expected = {(1, row) for row in range(1, 161) if f"A{row}" not in removed}
    assert covered == expected
