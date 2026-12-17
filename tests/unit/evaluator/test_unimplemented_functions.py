"""Unimplemented Excel functions fail closed instead of evaluating to `#VALUE!`."""

from __future__ import annotations

import pytest

from excel_grapher import DependencyGraph, FormulaEvaluator, Node
from excel_grapher.core.address_keys import parse_address
from excel_grapher.grapher.formula_shapes import warm_formula_shapes


def _make_node(address: str, formula: str | None, value: object = None) -> Node:
    sheet, coord = parse_address(address)
    col = "".join(c for c in coord if c.isalpha())
    row = int("".join(c for c in coord if c.isdigit()))
    return Node(
        sheet=sheet,
        column=col,
        row=row,
        formula=formula,
        normalized_formula=formula,
        value=value,
        is_leaf=formula is None,
    )


def _graph(formula: str, *, shaped: bool) -> DependencyGraph:
    graph = DependencyGraph()
    for row, value in enumerate((1, 2, 3), start=1):
        graph.add_node(_make_node(f"S!A{row}", None, value))
    graph.add_node(_make_node("S!C1", formula))
    for row in (1, 2, 3):
        graph.add_edge("S!C1", f"S!A{row}")
    if shaped:
        graph.formula_shapes = warm_formula_shapes(graph)
    return graph


@pytest.mark.parametrize("shaped", [False, True], ids=["ast", "shape_eval"])
@pytest.mark.parametrize(
    "formula",
    ["=NOTAFUNCTION(S!A1:A3)", "=NOTAFUNCTION(S!A1)", "=NOTAFUNCTION(1/0)"],
    ids=["range_arg", "scalar_arg", "error_arg"],
)
def test_unimplemented_function_raises_naming_function(formula: str, shaped: bool) -> None:
    """A range or error argument must not mask the missing function as `#VALUE!`."""
    graph = _graph(formula, shaped=shaped)
    with (
        FormulaEvaluator(graph) as ev,
        pytest.raises(NotImplementedError, match="NOTAFUNCTION"),
    ):
        ev.evaluate(["S!C1"])
