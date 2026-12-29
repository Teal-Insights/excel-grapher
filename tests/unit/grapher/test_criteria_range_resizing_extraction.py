"""Graph extraction and consistency tests for SUMIF / AVERAGEIF resizing (#1113)."""

from __future__ import annotations

from pathlib import Path

import fastpyxl
import pytest

from excel_grapher import create_dependency_graph
from excel_grapher.core.formula_ast import CellRefNode, FunctionCallNode
from excel_grapher.grapher.graph_consistency import collect_graph_consistency_issues


def _build_workbook(tmp_path: Path, sheets: dict[str, dict[str, object]]) -> Path:
    wb = fastpyxl.Workbook()
    first = True
    for name, cells in sheets.items():
        if first:
            ws = wb.active
            assert ws is not None
            ws.title = name
            first = False
        else:
            ws = wb.create_sheet(title=name)
        for coord, val in cells.items():
            ws[coord] = val
    path = tmp_path / "criteria_resize.xlsx"
    wb.save(path)
    return path


@pytest.mark.parametrize(
    ("formula", "expected_deps"),
    [
        (
            '=SUMIF(A1:A4, ">1", B1)',
            {"S!A1", "S!A2", "S!A3", "S!A4", "S!B1", "S!B2", "S!B3", "S!B4"},
        ),
        (
            '=AVERAGEIF(A1:A4, ">1", B1:B2)',
            {"S!A1", "S!A2", "S!A3", "S!A4", "S!B1", "S!B2", "S!B3", "S!B4"},
        ),
        (
            '=SUMIF(A1:A2, ">0", B1:B5)',
            {"S!A1", "S!A2", "S!B1", "S!B2"},
        ),
        (
            '=SUMIF(A1:A4, ">0", B1:E1)',
            {"S!A1", "S!A2", "S!A3", "S!A4", "S!B1", "S!B2", "S!B3", "S!B4"},
        ),
        (
            '=SUMIF(A1:A4, ">0", B:B)',
            {"S!A1", "S!A2", "S!A3", "S!A4", "S!B1", "S!B2", "S!B3", "S!B4"},
        ),
        (
            '=SUMIF(A1:A3, ">0", B1) + AVERAGEIF(A1:A3, ">0", C1)',
            {"S!A1", "S!A2", "S!A3", "S!B1", "S!B2", "S!B3", "S!C1", "S!C2", "S!C3"},
        ),
    ],
    ids=[
        "anchor_only",
        "truncated",
        "oversized_trims_tail",
        "transposed_drops_horizontal_tail",
        "whole_col_target_trims_to_criteria",
        "multiple_calls_in_formula",
    ],
)
def test_extraction_resolves_resized_precedents_and_stays_consistent(
    tmp_path: Path, formula: str, expected_deps: set[str]
) -> None:
    cells: dict[str, object] = {
        "A1": 1,
        "A2": 2,
        "A3": 3,
        "A4": 4,
        "B1": 10,
        "B2": 20,
        "B3": 30,
        "B4": 40,
        "B5": 50,
        "C1": 1,
        "C2": 2,
        "C3": 3,
        "D1": 99,
        "E1": 99,
        "F1": formula,
    }
    path = _build_workbook(tmp_path, {"S": cells})
    graph = create_dependency_graph(path, ["S!F1"], load_values=False)

    assert set(graph.get_dependencies("S!F1")) == expected_deps
    assert collect_graph_consistency_issues(graph) == ()


def test_cross_sheet_2d_resizing_and_ast_not_mutated(tmp_path: Path) -> None:
    path = _build_workbook(
        tmp_path,
        {
            "Inputs": {"A1": 1, "B1": 2, "A2": 3, "B2": 4, "F1": '=SUMIF(A1:B2, ">0", Data!D3)'},
            "Data": {"D3": 10, "E3": 20, "D4": 30, "E4": 40},
        },
    )
    graph = create_dependency_graph(path, ["Inputs!F1"], load_values=False)

    expected = {
        "Inputs!A1",
        "Inputs!B1",
        "Inputs!A2",
        "Inputs!B2",
        "Data!D3",
        "Data!E3",
        "Data!D4",
        "Data!E4",
    }
    assert set(graph.get_dependencies("Inputs!F1")) == expected
    assert collect_graph_consistency_issues(graph) == ()

    # Original formula AST must stay faithful to workbook text (not mutated to Data!D3:E4).
    node = graph.get_node("Inputs!F1")
    assert node is not None
    assert isinstance(node.formula_ast, FunctionCallNode)
    assert isinstance(node.formula_ast.args[2], CellRefNode)


def test_whole_column_criteria_with_shifted_anchor(tmp_path: Path) -> None:
    path = _build_workbook(
        tmp_path,
        {
            "S": {
                "A1": 1,
                "A2": 2,
                "A3": 3,
                "A4": 4,
                "B1": 10,
                "B2": 20,
                "B3": 30,
                "B4": 40,
                "F1": '=SUMIF(A:A, ">1", B2)',
            }
        },
    )
    graph = create_dependency_graph(path, ["S!F1"], load_values=False)
    assert set(graph.get_dependencies("S!F1")) == {
        "S!A1",
        "S!A2",
        "S!A3",
        "S!A4",
        "S!B2",
        "S!B3",
        "S!B4",
        "S!B5",
    }
    assert collect_graph_consistency_issues(graph) == ()


def test_boundary_overflow_clips_extracted_precedents(tmp_path: Path) -> None:
    path = _build_workbook(
        tmp_path,
        {
            "S": {
                "A1": 1,
                "A2": 2,
                "A3": 3,
                "A4": 4,
                "B1048575": 100,
                "B1048576": 200,
                "F1": '=SUMIF(A1:A4, ">0", B1048575)',
            }
        },
    )
    graph = create_dependency_graph(path, ["S!F1"], load_values=False)
    assert set(graph.get_dependencies("S!F1")) == {
        "S!A1",
        "S!A2",
        "S!B1048575",
        "S!B1048576",
    }
    assert collect_graph_consistency_issues(graph) == ()
