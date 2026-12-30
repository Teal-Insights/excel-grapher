"""Unit tests for AST shape precedent templates and offset instantiation (#1180)."""

from __future__ import annotations

from typing import Annotated

import pytest

from excel_grapher.core.address_keys import CellKey, RangeKey
from excel_grapher.core.cell_types import Between, RealBetween, constraints_to_cell_type_env
from excel_grapher.core.formula_ast import (
    FormulaStyle,
    intern_formula_ast,
    parse_preserving_axes,
    render_formula,
)
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.ast_precedents import (
    ShapePrecedentTemplate,
    collect_direct_ref_spans,
    compile_shape_precedents,
    instantiate_shape_precedents,
)
from excel_grapher.grapher.dependency_provenance import DependencyCause
from excel_grapher.grapher.guard import (
    And,
    Arith,
    CellRef,
    Compare,
    Literal,
    Neg,
    Not,
    Or,
    intern_guard,
)


def _compile_and_instantiate(
    formula: str,
    *,
    anchor: str = "Sheet1!D5",
    host_row: int = 5,
    host_col: int = 4,
    is_array_formula: bool = False,
    expand_ranges: bool = True,
    max_range_cells: int = 10_000,
    sheet_bounds: dict[str, tuple[int, int]] | None = None,
    cell_type_env=None,
    include_literal_index_as_static: bool = True,
    include_dynamic_index_as_static: bool = False,
):
    ast = parse_preserving_axes(formula, anchor=anchor)
    tpl = compile_shape_precedents(ast, is_array_formula=is_array_formula)
    inst = instantiate_shape_precedents(
        tpl,
        host_row=host_row,
        host_col=host_col,
        expand_ranges=expand_ranges,
        max_range_cells=max_range_cells,
        sheet_bounds=sheet_bounds,
        cell_type_env=cell_type_env,
        include_literal_index_as_static=include_literal_index_as_static,
        include_dynamic_index_as_static=include_dynamic_index_as_static,
    )
    return ast, tpl, inst


def test_template_compiles_once_per_interned_r1c1_shape() -> None:
    intern: dict = {}
    ast_r2 = intern_formula_ast(parse_preserving_axes("=SUM($A$1:B2)+C2", anchor="S!D2"), intern)
    ast_r3 = intern_formula_ast(parse_preserving_axes("=SUM($A$1:B3)+C3", anchor="S!D3"), intern)
    assert ast_r2 is ast_r3

    cache: dict[tuple[int, str, bool], ShapePrecedentTemplate] = {}
    compile_count = 0

    def get_tpl(ast, sheet: str, is_arr: bool) -> ShapePrecedentTemplate:
        nonlocal compile_count
        key = (id(ast), sheet, is_arr)
        tpl = cache.get(key)
        if tpl is None:
            compile_count += 1
            tpl = compile_shape_precedents(ast, is_array_formula=is_arr)
            cache[key] = tpl
        return tpl

    tpl2 = get_tpl(ast_r2, "S", False)
    tpl3 = get_tpl(ast_r3, "S", False)
    assert tpl2 is tpl3
    assert compile_count == 1

    inst2 = instantiate_shape_precedents(tpl2, host_row=2, host_col=4)
    inst3 = instantiate_shape_precedents(tpl3, host_row=3, host_col=4)
    assert set(inst2.direct_edges) == {CellKey("S!C2")}
    assert set(inst2.range_edges) == {RangeKey("S!A1:B2")}
    assert set(inst3.direct_edges) == {CellKey("S!C3")}
    assert set(inst3.range_edges) == {RangeKey("S!A1:B3")}


def test_one_by_one_range_collapses_to_direct_edge_with_static_range_cause() -> None:
    _, _, inst = _compile_and_instantiate("=SUM(A1:A1)+B1", anchor="S!C1", host_row=1, host_col=3)
    assert inst.range_edges == {}
    assert set(inst.direct_edges) == {CellKey("S!A1"), CellKey("S!B1")}
    assert inst.direct_edges[CellKey("S!A1")] == (None, DependencyCause.static_range)
    assert inst.direct_edges[CellKey("S!B1")] == (None, DependencyCause.direct_ref)


def test_if_relative_guards_and_nested_conjunction() -> None:
    intern: dict = {}
    ast2 = intern_formula_ast(
        parse_preserving_axes("=IF(A2>0, IF(B2=1, C2, SUM(D2:D5)), E2)", anchor="S!F2"),
        intern,
    )
    ast3 = intern_formula_ast(
        parse_preserving_axes("=IF(A3>0, IF(B3=1, C3, SUM(D3:D6)), E3)", anchor="S!F3"),
        intern,
    )
    assert ast2 is ast3
    tpl = compile_shape_precedents(ast2)
    assert tpl.is_top_level_conditional is True

    inst3 = instantiate_shape_precedents(tpl, host_row=3, host_col=6)
    g_a = Compare(CellRef("S!A3"), ">", Literal(0))
    g_b = Compare(CellRef("S!B3"), "=", Literal(1))
    assert inst3.direct_edges[CellKey("S!A3")][0] is None
    assert inst3.direct_edges[CellKey("S!B3")][0] == g_a
    assert inst3.direct_edges[CellKey("S!C3")][0] == And((g_a, g_b))
    assert inst3.direct_edges[CellKey("S!E3")][0] == Not(g_a)
    assert inst3.range_edges[RangeKey("S!D3:D6")][0] == And((g_a, Not(g_b)))


def test_ifs_and_switch_relative_guards() -> None:
    _, tpl_ifs, inst_ifs = _compile_and_instantiate(
        "=IFS(A2>10, B2, A2>0, C2, TRUE, D2)",
        anchor="S!E2",
        host_row=2,
        host_col=5,
    )
    assert tpl_ifs.is_top_level_conditional is True
    c1 = Compare(CellRef("S!A2"), ">", Literal(10))
    c2 = Compare(CellRef("S!A2"), ">", Literal(0))
    assert inst_ifs.direct_edges[CellKey("S!A2")][0] is None
    assert inst_ifs.direct_edges[CellKey("S!B2")][0] == c1
    assert inst_ifs.direct_edges[CellKey("S!C2")][0] == And((c2, Not(c1)))
    assert inst_ifs.direct_edges[CellKey("S!D2")][0] == And((Literal(True), Not(c1), Not(c2)))

    _, tpl_sw, inst_sw = _compile_and_instantiate(
        '=SWITCH(A2, 1, B2, "x", C2, D2)',
        anchor="S!E2",
        host_row=2,
        host_col=5,
    )
    assert tpl_sw.is_top_level_conditional is True
    m1 = Compare(CellRef("S!A2"), "=", Literal(1))
    m2 = Compare(CellRef("S!A2"), "=", Literal("x"))
    assert inst_sw.direct_edges[CellKey("S!A2")][0] is None
    assert inst_sw.direct_edges[CellKey("S!B2")][0] == m1
    assert inst_sw.direct_edges[CellKey("S!C2")][0] == And((m2, Not(m1)))
    assert inst_sw.direct_edges[CellKey("S!D2")][0] == And((Not(m1), Not(m2)))


def test_choose_per_instance_domain_resolution_integer_vs_fractional() -> None:
    """Two rows sharing one R1C1 CHOOSE shape get exact vs window guards."""
    intern: dict = {}
    ast2 = intern_formula_ast(
        parse_preserving_axes("=CHOOSE(A2, B2, C2)", anchor="S!D2"),
        intern,
    )
    ast3 = intern_formula_ast(
        parse_preserving_axes("=CHOOSE(A3, B3, C3)", anchor="S!D3"),
        intern,
    )
    assert ast2 is ast3
    tpl = compile_shape_precedents(ast2)

    env = constraints_to_cell_type_env(
        {
            "S!A2": Annotated[int, Between(1, 2)],
            "S!A3": Annotated[float, RealBetween(1.0, 2.5)],
        },
        {},
    )
    inst2 = instantiate_shape_precedents(tpl, host_row=2, host_col=4, cell_type_env=env)
    inst3 = instantiate_shape_precedents(tpl, host_row=3, host_col=4, cell_type_env=env)

    # Row 2: integer selector -> exact equality
    assert inst2.direct_edges[CellKey("S!B2")][0] == Compare(CellRef("S!A2"), "=", Literal(1))
    assert inst2.direct_edges[CellKey("S!C2")][0] == Compare(CellRef("S!A2"), "=", Literal(2))

    # Row 3: fractional selector -> truncation window [i, i+1)
    assert inst3.direct_edges[CellKey("S!B3")][0] == And(
        (
            Compare(CellRef("S!A3"), ">=", Literal(1)),
            Compare(CellRef("S!A3"), "<", Literal(2)),
        )
    )
    assert inst3.direct_edges[CellKey("S!C3")][0] == And(
        (
            Compare(CellRef("S!A3"), ">=", Literal(2)),
            Compare(CellRef("S!A3"), "<", Literal(3)),
        )
    )


def test_arithmetic_and_negative_literal_guards() -> None:
    _, _, inst = _compile_and_instantiate(
        "=IF(AND(A1-B1>-3, -C1<=D1+1.5), E1, F1)",
        anchor="S!G1",
        host_row=1,
        host_col=7,
    )
    expected = And(
        (
            Compare(Arith(CellRef("S!A1"), "-", CellRef("S!B1")), ">", Literal(-3)),
            Compare(Neg(CellRef("S!C1")), "<=", Arith(CellRef("S!D1"), "+", Literal(1.5))),
        )
    )
    assert inst.direct_edges[CellKey("S!E1")][0] == intern_guard(expected)
    assert inst.direct_edges[CellKey("S!F1")][0] == intern_guard(Not(expected))


def test_embedded_conditional_guards_and_unconditional_surrounding_refs() -> None:
    _, tpl, inst = _compile_and_instantiate(
        "=E1+IF(A1=1, SUM(B1:B5), C1)",
        anchor="S!F1",
        host_row=1,
        host_col=6,
    )
    assert tpl.is_top_level_conditional is False
    cond = Compare(CellRef("S!A1"), "=", Literal(1))
    assert inst.direct_edges[CellKey("S!E1")][0] is None
    assert inst.direct_edges[CellKey("S!A1")][0] is None
    assert inst.direct_edges[CellKey("S!C1")][0] == Not(cond)
    assert inst.range_edges[RangeKey("S!B1:B5")][0] == cond


def test_sumif_averageif_top_left_resizing_o1() -> None:
    _, tpl, inst = _compile_and_instantiate(
        '=SUMIF(A1:A4, ">1", B1)',
        anchor="S!F1",
        host_row=1,
        host_col=6,
    )
    assert tpl.has_criteria_resize is True
    assert inst.direct_edges == {}
    assert set(inst.range_edges) == {RangeKey("S!A1:A4"), RangeKey("S!B1:B4")}

    # Boundary clipping
    _, _, inst_clip = _compile_and_instantiate(
        '=AVERAGEIF(A1:A4, ">0", B1048575)',
        anchor="S!F1",
        host_row=1,
        host_col=6,
    )
    assert set(inst_clip.range_edges) == {
        RangeKey("S!A1:A2"),
        RangeKey("S!B1048575:B1048576"),
    }


def test_vlookup_hlookup_literal_narrowing_and_narrowed_area_budget() -> None:
    # VLOOKUP narrows C1:E3 (3x3 = 9 cells) with index 3 -> C1:C3 and E1:E3 (6 narrowed cells)
    _, tpl, inst = _compile_and_instantiate(
        "=VLOOKUP(A1, C1:E3, 3, FALSE)",
        anchor="S!G1",
        host_row=1,
        host_col=7,
        max_range_cells=6,
    )
    assert tpl.has_non_literal_lookup is False
    assert set(inst.direct_edges) == {CellKey("S!A1")}
    assert set(inst.range_edges) == {RangeKey("S!C1:C3"), RangeKey("S!E1:E3")}

    # Narrowed lookup area (6 cells) exceeds max_range_cells=5 (matching #1171)
    with pytest.raises(ValueError, match="exceeding max_cells=5"):
        _compile_and_instantiate(
            "=VLOOKUP(1, C1:E3, 3, FALSE)",
            anchor="S!G1",
            host_row=1,
            host_col=7,
            max_range_cells=5,
        )

    # Out-of-range literal index keeps key line only
    _, _, inst_oor = _compile_and_instantiate(
        "=HLOOKUP(A5, B1:D3, 7, FALSE)",
        anchor="S!A1",
        host_row=1,
        host_col=1,
    )
    assert set(inst_oor.range_edges) == {RangeKey("S!B1:D1")}

    # Non-literal index sets extension flag and keeps full table
    _, tpl_dyn, inst_dyn = _compile_and_instantiate(
        "=HLOOKUP(A5, B1:D3, A5+1, FALSE)",
        anchor="S!A1",
        host_row=1,
        host_col=1,
    )
    assert tpl_dyn.has_non_literal_lookup is True
    assert set(inst_dyn.range_edges) == {RangeKey("S!B1:D3")}


def test_whole_column_and_whole_row_ignore_max_range_cells() -> None:
    bounds = {"S": (50, 20)}
    _, _, inst_col = _compile_and_instantiate(
        "=SUM(A:B)",
        anchor="S!D1",
        host_row=1,
        host_col=4,
        max_range_cells=5,  # 50*2 = 100 > 5, must still succeed
        sheet_bounds=bounds,
    )
    assert set(inst_col.range_edges) == {RangeKey("S!A1:B50")}
    assert inst_col.range_edges[RangeKey("S!A1:B50")][1] == ExcelRange("S", 1, 1, 50, 2)

    _, _, inst_row = _compile_and_instantiate(
        "=SUM(2:3)",
        anchor="S!A1",
        host_row=1,
        host_col=1,
        max_range_cells=5,  # 2*20 = 40 > 5, must still succeed
        sheet_bounds=bounds,
    )
    assert set(inst_row.range_edges) == {RangeKey("S!A2:T3")}


def test_ref_only_functions_skipped_unless_nested_call() -> None:
    _, tpl, inst = _compile_and_instantiate(
        "=ROW($B$1)+COLUMN(C2)+ROWS($A$1:$A$10)+COLUMNS(B1:D1)+E1",
        anchor="S!F1",
        host_row=1,
        host_col=6,
    )
    assert tpl.has_ref_only_calls is True
    assert set(inst.direct_edges) == {CellKey("S!E1")}
    assert inst.range_edges == {}

    # Nested call inside ROW(...) keeps inner refs visible
    _, tpl_nested, inst_nested = _compile_and_instantiate(
        "=ROW(INDEX(A1:A5, B1))",
        anchor="S!F1",
        host_row=1,
        host_col=6,
    )
    assert tpl_nested.has_dynamic_calls is True
    assert len(tpl_nested.dynamic_calls) == 1


def test_array_context_if_sets_fallback_flag() -> None:
    _, tpl_sum_if, _ = _compile_and_instantiate(
        "=SUM(IF(A1:A10>0, B1:B10, 0))",
        anchor="S!C1",
        host_row=1,
        host_col=3,
    )
    assert tpl_sum_if.has_array_if_guards is True

    _, tpl_cse, _ = _compile_and_instantiate(
        "=IF(A1:A10>0, B1:B10, 0)",
        anchor="S!C1",
        host_row=1,
        host_col=3,
        is_array_formula=True,
    )
    assert tpl_cse.has_array_if_guards is True

    # Scalar condition inside SUM(IF(...)) does NOT trigger array-IF fallback
    _, tpl_scalar, _ = _compile_and_instantiate(
        "=SUM(IF(A1>0, B1:B10, 0))",
        anchor="S!C1",
        host_row=1,
        host_col=3,
    )
    assert tpl_scalar.has_array_if_guards is False


def test_dynamic_call_hybrid_extraction_masks_only_dynamic_call() -> None:
    _, tpl, inst = _compile_and_instantiate(
        "=SUM(A1:A100)+OFFSET(B1, C1, 0)+D1",
        anchor="S!E1",
        host_row=1,
        host_col=5,
    )
    assert tpl.has_dynamic_calls is True
    assert len(tpl.dynamic_calls) == 1
    assert tpl.dynamic_calls[0].kind == "offset"
    assert set(inst.range_edges) == {RangeKey("S!A1:A100")}
    assert set(inst.direct_edges) == {CellKey("S!D1")}


def test_expand_ranges_false_skips_static_ranges_but_keeps_direct_cells() -> None:
    _, _, inst = _compile_and_instantiate(
        '=SUM(A1:A10)+SUMIF(B1:B4, ">0", C1)+D1',
        anchor="S!E1",
        host_row=1,
        host_col=5,
        expand_ranges=False,
    )
    assert inst.range_edges == {}
    assert set(inst.direct_edges) == {CellKey("S!C1"), CellKey("S!D1")}


def test_collect_direct_ref_spans_matches_rendered_formula() -> None:
    anchor = CellKey("Sheet1!E1")
    ast = parse_preserving_axes('=SUM(A1:A10)+B1+SUMIF(C1:C4,">0",D1)+B1', anchor=anchor)
    tpl = compile_shape_precedents(ast)
    rendered = render_formula(ast, anchor=anchor, style=FormulaStyle.A1_ABSOLUTE)
    spans = collect_direct_ref_spans(
        rendered,
        template=tpl,
        current_sheet="Sheet1",
        expand_ranges=True,
        sheet_bounds={"Sheet1": (10, 10)},
    )
    # D1 inside SUMIF is resized to D1:D4 so it must NOT have a direct-ref span.
    assert "Sheet1!D1" not in spans
    assert len(spans["Sheet1!B1"]) == 2
    for start, end in spans["Sheet1!B1"]:
        assert rendered[start:end] == "Sheet1!B1"


def test_or_guard_merges_duplicate_range_across_branches() -> None:
    _, _, inst = _compile_and_instantiate(
        "=IF(A1=1, SUM(B1:B5), IF(A1=2, SUM(B1:B5), 0))",
        anchor="S!C1",
        host_row=1,
        host_col=3,
    )
    c1 = Compare(CellRef("S!A1"), "=", Literal(1))
    c2 = Compare(CellRef("S!A1"), "=", Literal(2))
    assert inst.range_edges[RangeKey("S!B1:B5")][0] == intern_guard(Or((c1, And((Not(c1), c2)))))


def test_cross_sheet_3d_range_expansion_and_budget() -> None:
    sheets = ["S1", "S2", "S3", "Out"]
    ast_1x1 = parse_preserving_axes("=SUM(S1!A1:S3!A1)", anchor=CellKey("Out!Z1"))
    tpl_1x1 = compile_shape_precedents(ast_1x1)
    inst_1x1 = instantiate_shape_precedents(tpl_1x1, host_row=1, host_col=26, sheet_order=sheets)
    assert inst_1x1.range_edges == {}
    assert set(inst_1x1.direct_edges) == {CellKey("S1!A1"), CellKey("S2!A1"), CellKey("S3!A1")}

    ast_rect = parse_preserving_axes("=SUM(S1!A1:S3!B2)", anchor=CellKey("Out!Z1"))
    tpl_rect = compile_shape_precedents(ast_rect)
    inst_rect = instantiate_shape_precedents(tpl_rect, host_row=1, host_col=26, sheet_order=sheets)
    assert inst_rect.direct_edges == {}
    assert set(inst_rect.range_edges) == {
        RangeKey("S1!A1:B2"),
        RangeKey("S2!A1:B2"),
        RangeKey("S3!A1:B2"),
    }

    with pytest.raises(ValueError, match="exceeds max_range_cells"):
        instantiate_shape_precedents(
            tpl_rect, host_row=1, host_col=26, sheet_order=sheets, max_range_cells=10
        )
