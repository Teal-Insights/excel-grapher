"""Defined-name tokens inside Excel string literals are not dependencies (#1123)."""

from __future__ import annotations

from pathlib import Path

import fastpyxl
import pytest
from fastpyxl.workbook.defined_name import DefinedName

from excel_grapher import create_dependency_graph


def _workbook_with_name(
    path: Path,
    formula: str,
    *,
    name: str,
    attr_text: str,
) -> Path:
    wb = fastpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = 1
    ws["B1"] = 2
    ws["C1"] = formula
    wb.defined_names.add(DefinedName(name, attr_text=attr_text))
    wb.save(path)
    wb.close()
    return path


@pytest.mark.parametrize("capture_dependency_provenance", [False, True])
def test_supported_defined_name_inside_string_is_not_a_dependency(
    tmp_path: Path, capture_dependency_provenance: bool
) -> None:
    path = _workbook_with_name(
        tmp_path / "supported_in_string.xlsx",
        '="TaxRate is high"&B1',
        name="TaxRate",
        attr_text="Sheet1!$A$1",
    )
    graph = create_dependency_graph(
        path,
        ["Sheet1!C1"],
        load_values=False,
        capture_dependency_provenance=capture_dependency_provenance,
    )
    assert graph.get_dependencies("Sheet1!C1") == {"Sheet1!B1"}


@pytest.mark.parametrize("capture_dependency_provenance", [False, True])
def test_unsupported_defined_name_inside_string_does_not_raise(
    tmp_path: Path, capture_dependency_provenance: bool
) -> None:
    path = _workbook_with_name(
        tmp_path / "unsupported_in_string.xlsx",
        '="MyTable is high"&B1',
        name="MyTable",
        attr_text="Sheet1!$A$1,Sheet1!$B$1",
    )
    graph = create_dependency_graph(
        path,
        ["Sheet1!C1"],
        load_values=False,
        capture_dependency_provenance=capture_dependency_provenance,
    )
    assert graph.get_dependencies("Sheet1!C1") == {"Sheet1!B1"}


def test_supported_defined_name_outside_string_still_resolves(tmp_path: Path) -> None:
    path = _workbook_with_name(
        tmp_path / "supported_real.xlsx",
        "=TaxRate+B1",
        name="TaxRate",
        attr_text="Sheet1!$A$1",
    )
    graph = create_dependency_graph(path, ["Sheet1!C1"], load_values=False)
    assert graph.get_dependencies("Sheet1!C1") == {"Sheet1!A1", "Sheet1!B1"}


def test_unsupported_defined_name_outside_string_still_raises(tmp_path: Path) -> None:
    path = _workbook_with_name(
        tmp_path / "unsupported_real.xlsx",
        "=SUM(MyTable)",
        name="MyTable",
        attr_text="Sheet1!$A$1,Sheet1!$B$1",
    )
    with pytest.raises(ValueError, match="MyTable"):
        create_dependency_graph(path, ["Sheet1!C1"], load_values=False)


def test_indirect_string_argument_still_resolves_when_name_is_quoted(tmp_path: Path) -> None:
    path = _workbook_with_name(
        tmp_path / "indirect_and_quoted_name.xlsx",
        '=INDIRECT("B1")&"TaxRate"',
        name="TaxRate",
        attr_text="Sheet1!$A$1",
    )
    graph = create_dependency_graph(path, ["Sheet1!C1"], load_values=False)
    assert graph.get_dependencies("Sheet1!C1") == {"Sheet1!B1"}


@pytest.mark.parametrize("capture_dependency_provenance", [False, True])
def test_fallback_extraction_ignores_defined_name_inside_string(
    tmp_path: Path, capture_dependency_provenance: bool
) -> None:
    path = _workbook_with_name(
        tmp_path / "fallback_name_in_string.xlsx",
        '=@B1&"TaxRate is high"',
        name="TaxRate",
        attr_text="Sheet1!$A$1",
    )
    graph = create_dependency_graph(
        path,
        ["Sheet1!C1"],
        load_values=False,
        capture_dependency_provenance=capture_dependency_provenance,
    )
    node = graph.get_node("Sheet1!C1")
    assert node is not None and node.formula_ast is None
    assert graph.get_dependencies("Sheet1!C1") == {"Sheet1!B1"}
