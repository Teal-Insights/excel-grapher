"""Unit tests for geometry-first lookup expansion and symbolic index resolution (#1171)."""

from __future__ import annotations

from collections.abc import Callable

import pytest

from excel_grapher.grapher.dynamic_refs import DynamicRefConfig
from excel_grapher.grapher.lookup_index import LookupIndexResolver
from excel_grapher.grapher.parser import (
    CellRef,
    expand_lookup_table_range_ref,
    lookup_table_arg_spans,
    lookup_table_line_cells,
)


def test_expand_lookup_table_range_ref_vlookup_multi_index() -> None:
    cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="B", row=2),
        end=CellRef(sheet="Sheet1", column="F", row=4),
        default_sheet="Sheet1",
        fn="VLOOKUP",
        indices=frozenset({2, 5}),
        max_cells=100,
    )
    # Key col B (1), col 2 -> C, col 5 -> F; rows 2..4 in row-major order.
    assert cells == [
        ("Sheet1", "B2"),
        ("Sheet1", "C2"),
        ("Sheet1", "F2"),
        ("Sheet1", "B3"),
        ("Sheet1", "C3"),
        ("Sheet1", "F3"),
        ("Sheet1", "B4"),
        ("Sheet1", "C4"),
        ("Sheet1", "F4"),
    ]


def test_expand_lookup_table_range_ref_hlookup_multi_index() -> None:
    cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="B", row=1),
        end=CellRef(sheet="Sheet1", column="D", row=5),
        default_sheet="Sheet1",
        fn="HLOOKUP",
        indices=frozenset({3, 5}),
        max_cells=100,
    )
    assert cells == [
        ("Sheet1", "B1"),
        ("Sheet1", "C1"),
        ("Sheet1", "D1"),
        ("Sheet1", "B3"),
        ("Sheet1", "C3"),
        ("Sheet1", "D3"),
        ("Sheet1", "B5"),
        ("Sheet1", "C5"),
        ("Sheet1", "D5"),
    ]


def test_expand_lookup_table_range_ref_out_of_range_keeps_key_line_only() -> None:
    cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="A", row=2),
        end=CellRef(sheet="Sheet1", column="C", row=4),
        default_sheet="Sheet1",
        fn="VLOOKUP",
        indices=frozenset({9}),
        max_cells=100,
    )
    assert cells == [("Sheet1", "A2"), ("Sheet1", "A3"), ("Sheet1", "A4")]


def test_expand_lookup_table_range_ref_skips_full_table_budget_check() -> None:
    # Full rectangle A1:CV100 is 100 x 100 = 10,000 cells (> max_cells=500),
    # but key col A + result col 50 (AX) is only 200 cells (<= 500).
    cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="A", row=1),
        end=CellRef(sheet="Sheet1", column="CV", row=100),
        default_sheet="Sheet1",
        fn="VLOOKUP",
        indices=frozenset({50}),
        max_cells=500,
    )
    assert len(cells) == 200
    assert cells[0] == ("Sheet1", "A1")
    assert cells[1] == ("Sheet1", "AX1")
    assert cells[-2] == ("Sheet1", "A100")
    assert cells[-1] == ("Sheet1", "AX100")


def test_expand_lookup_table_range_ref_enforces_budget_on_narrowed_cells() -> None:
    # Key col + 1 result col = 200 cells > max_cells=150.
    with pytest.raises(ValueError, match="exceeding max_cells=150"):
        expand_lookup_table_range_ref(
            start=CellRef(sheet="Sheet1", column="A", row=1),
            end=CellRef(sheet="Sheet1", column="CV", row=100),
            default_sheet="Sheet1",
            fn="VLOOKUP",
            indices=frozenset({50}),
            max_cells=150,
        )


def test_expand_lookup_table_range_ref_whole_column_and_whole_row() -> None:
    bounds = {"Sheet1": (4, 5)}
    col_cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="B", row=1, range_kind="whole_column"),
        end=CellRef(sheet="Sheet1", column="E", row=1, range_kind="whole_column"),
        default_sheet="Sheet1",
        fn="VLOOKUP",
        indices=frozenset({3}),
        max_cells=10,
        sheet_bounds=bounds,
    )
    assert col_cells == [
        ("Sheet1", "B1"),
        ("Sheet1", "D1"),
        ("Sheet1", "B2"),
        ("Sheet1", "D2"),
        ("Sheet1", "B3"),
        ("Sheet1", "D3"),
        ("Sheet1", "B4"),
        ("Sheet1", "D4"),
    ]

    row_cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="A", row=2, range_kind="whole_row"),
        end=CellRef(sheet="Sheet1", column="A", row=6, range_kind="whole_row"),
        default_sheet="Sheet1",
        fn="HLOOKUP",
        indices=frozenset({4}),
        max_cells=10,
        sheet_bounds=bounds,
    )
    assert row_cells == [
        ("Sheet1", "A2"),
        ("Sheet1", "B2"),
        ("Sheet1", "C2"),
        ("Sheet1", "D2"),
        ("Sheet1", "E2"),
        ("Sheet1", "A5"),
        ("Sheet1", "B5"),
        ("Sheet1", "C5"),
        ("Sheet1", "D5"),
        ("Sheet1", "E5"),
    ]


def test_expand_lookup_table_range_ref_reversed_corners() -> None:
    cells = expand_lookup_table_range_ref(
        start=CellRef(sheet="Sheet1", column="D", row=3),
        end=CellRef(sheet="Sheet1", column="B", row=1),
        default_sheet="Sheet1",
        fn="HLOOKUP",
        indices=frozenset({3}),
        max_cells=100,
    )
    assert cells == [
        ("Sheet1", "B1"),
        ("Sheet1", "C1"),
        ("Sheet1", "D1"),
        ("Sheet1", "B3"),
        ("Sheet1", "C3"),
        ("Sheet1", "D3"),
    ]


def test_lookup_table_line_cells_accepts_multiple_indices() -> None:
    all_cells = [("Sheet1", f"{col}{row}") for row in (2, 3) for col in ("A", "B", "C", "D")]
    kept = lookup_table_line_cells(
        all_cells,
        "VLOOKUP",
        frozenset({2, 4}),
        origin_col=1,
        origin_row=2,
    )
    assert kept == [
        ("Sheet1", "A2"),
        ("Sheet1", "B2"),
        ("Sheet1", "D2"),
        ("Sheet1", "A3"),
        ("Sheet1", "B3"),
        ("Sheet1", "D3"),
    ]


def test_lookup_table_arg_spans_handles_quoted_sheet_with_comma_and_parens() -> None:
    formula = "=VLOOKUP(A1,'Debt, (2025)'!B1:Z10,3,FALSE)"
    spans = lookup_table_arg_spans(formula)
    assert len(spans) == 1
    got = {formula[a:b]: sel for (a, b), sel in spans.items()}
    assert got == {"'Debt, (2025)'!B1:Z10": ("VLOOKUP", 3)}


# ---------------------------------------------------------------------------
# LookupIndexResolver unit tests
# ---------------------------------------------------------------------------


def _resolver_for_formulas(
    formulas: dict[str, str],
    *,
    dynamic_refs: DynamicRefConfig | None = None,
    use_cached_dynamic_refs: bool = False,
    resolve_cached_value: Callable[[str, str], object | None] | None = None,
) -> LookupIndexResolver:
    from excel_grapher.core.formula_ast import parse_preserving_axes_optional

    asts = {
        addr: parse_preserving_axes_optional(formula, anchor=addr)
        for addr, formula in formulas.items()
    }
    return LookupIndexResolver(
        get_cell_ast=asts.get,
        is_formula_cell=formulas.__contains__,
        dynamic_refs=dynamic_refs,
        use_cached_dynamic_refs=use_cached_dynamic_refs,
        resolve_cached_value=resolve_cached_value,
    )


def test_resolver_constant_folding_and_position_intrinsics() -> None:
    resolver = _resolver_for_formulas({})
    spans = resolver.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,2+3*2-1,FALSE)+HLOOKUP(A1,B1:D20,COLUMN(E1)-COLUMN(B1)+1,0)",
        current_sheet="Sheet1",
        current_a1="A1",
    )
    assert list(spans.values()) == [("VLOOKUP", frozenset({7})), ("HLOOKUP", frozenset({4}))]

    spans_pos = resolver.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,COLUMN()-1,FALSE)",
        current_sheet="Sheet1",
        current_a1="F5",
    )
    assert list(spans_pos.values()) == [("VLOOKUP", frozenset({5}))]


def test_resolver_affine_cancellation_across_formula_chain() -> None:
    # Mirrors MTDS-AT-Golden.xlsm:
    # Existing_Debt!B7 is an unconstrained leaf (base year).
    # Existing_Debt!B8 = Existing_Debt!B7 + 1
    # New_Debt!D4 = Existing_Debt!B7 + 1, E4 = D4 + 1, F4 = E4 + 1
    # Index: F$4 - Existing_Debt!$B$8 + 4  =>  (B7 + 3) - (B7 + 1) + 4 = 6
    formulas = {
        "Existing_Debt!B8": "=Existing_Debt!$B$7+1",
        "'New_Debt (Original Currency)'!D4": "=Existing_Debt!$B$7+1",
        "'New_Debt (Original Currency)'!E4": "=D4+1",
        "'New_Debt (Original Currency)'!F4": "=E4+1",
    }
    resolver = _resolver_for_formulas(formulas)
    formula = (
        "=VLOOKUP(LEFT($B63,5),'Macro and Market Data'!$D$158:$BM$177,"
        "F$4-Existing_Debt!$B$8+4,FALSE)"
    )
    spans = resolver.resolve_table_arg_spans(
        formula,
        current_sheet="New_Debt (Original Currency)",
        current_a1="F63",
    )
    assert len(spans) == 1
    (span, (fn, indices)) = next(iter(spans.items()))
    assert formula[span[0] : span[1]] == "'Macro and Market Data'!$D$158:$BM$177"
    assert fn == "VLOOKUP"
    assert indices == frozenset({6})


def test_resolver_finite_if_choose_switch_iferror_branch_sets() -> None:
    resolver = _resolver_for_formulas(
        {
            "Sheet1!C1": "=Sheet1!A1+1",
            "Sheet1!D1": "=Sheet1!A1+4",
        }
    )
    cases = [
        ("=VLOOKUP(A1,B1:Z10,IF($B$14=TRUE,5,2),FALSE)", frozenset({2, 5})),
        ("=VLOOKUP(A1,B1:Z10,IF($B$14=TRUE,C1,D1)-Sheet1!A1+2,FALSE)", frozenset({3, 6})),
        ("=VLOOKUP(A1,B1:Z10,IFS(X1=1,2,X1=2,4,TRUE,6),FALSE)", frozenset({2, 4, 6})),
        ("=VLOOKUP(A1,B1:Z10,CHOOSE(X1,3,5,7),FALSE)", frozenset({3, 5, 7})),
        ('=VLOOKUP(A1,B1:Z10,SWITCH(X1,"a",2,"b",4,6),FALSE)', frozenset({2, 4, 6})),
        ("=VLOOKUP(A1,B1:Z10,IFERROR(IF(X1=1,3,5),2),FALSE)", frozenset({2, 3, 5})),
    ]
    for formula, expected in cases:
        spans = resolver.resolve_table_arg_spans(
            formula,
            current_sheet="Sheet1",
            current_a1="A1",
        )
        assert list(spans.values()) == [("VLOOKUP", expected)], formula


def test_resolver_unconstrained_leaf_falls_back_soundly() -> None:
    # J3 traces back to unconstrained leaf E3 via +1 chain; without dynamic_refs
    # or use_cached_dynamic_refs, must NOT narrow.
    formulas = {
        "Sheet1!F3": "=E3+1",
        "Sheet1!G3": "=F3+1",
        "Sheet1!H3": "=G3+1",
        "Sheet1!I3": "=H3+1",
        "Sheet1!J3": "=I3+1",
    }
    resolver = _resolver_for_formulas(formulas)
    spans = resolver.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,$J$3,FALSE)",
        current_sheet="Sheet1",
        current_a1="A1",
    )
    assert spans == {}


def test_resolver_dynamic_refs_resolves_constrained_leaf_chain() -> None:
    from typing import Annotated, Literal

    from excel_grapher.core.cell_types import Between
    from excel_grapher.grapher.dynamic_refs import DynamicRefConfig

    formulas = {
        "Sheet1!F3": "=E3+1",
        "Sheet1!G3": "=F3+1",
        "Sheet1!H3": "=G3+1",
        "Sheet1!I3": "=H3+1",
        "Sheet1!J3": "=I3+1",
    }
    cfg_lit = DynamicRefConfig.from_constraints({"Sheet1!E3": Literal[0]})
    resolver_lit = _resolver_for_formulas(formulas, dynamic_refs=cfg_lit)
    spans = resolver_lit.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,$J$3,FALSE)",
        current_sheet="Sheet1",
        current_a1="A1",
    )
    assert list(spans.values()) == [("VLOOKUP", frozenset({5}))]

    cfg_interval = DynamicRefConfig.from_constraints({"Sheet1!E3": Annotated[int, Between(0, 2)]})
    resolver_interval = _resolver_for_formulas(formulas, dynamic_refs=cfg_interval)
    spans_i = resolver_interval.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,$J$3,FALSE)",
        current_sheet="Sheet1",
        current_a1="A1",
    )
    assert list(spans_i.values()) == [("VLOOKUP", frozenset({5, 6, 7}))]


def test_resolver_cached_dynamic_refs_resolves_leaf_chain() -> None:
    formulas = {
        "Sheet1!F3": "=E3+1",
        "Sheet1!G3": "=F3+1",
        "Sheet1!H3": "=G3+1",
        "Sheet1!I3": "=H3+1",
        "Sheet1!J3": "=I3+1",
    }
    cached_vals = {"Sheet1!E3": 0}
    resolver = _resolver_for_formulas(
        formulas,
        use_cached_dynamic_refs=True,
        resolve_cached_value=lambda sh, a1: cached_vals.get(f"{sh}!{a1}"),
    )
    spans = resolver.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,$J$3,FALSE)",
        current_sheet="Sheet1",
        current_a1="A1",
    )
    assert list(spans.values()) == [("VLOOKUP", frozenset({5}))]


def test_resolver_cycle_in_index_chain_falls_back_soundly() -> None:
    formulas = {
        "Sheet1!A1": "=Sheet1!B1+1",
        "Sheet1!B1": "=Sheet1!A1+1",
    }
    resolver = _resolver_for_formulas(formulas)
    spans = resolver.resolve_table_arg_spans(
        "=VLOOKUP(C1,D1:Z10,A1-B1+3,FALSE)",
        current_sheet="Sheet1",
        current_a1="C2",
    )
    assert spans == {}


def test_resolver_cached_none_fails_closed_without_is_formula_cell() -> None:
    from excel_grapher.core.formula_ast import parse_preserving_axes_optional

    # When `is_formula_cell` is omitted and cached value is None, do NOT assume 0.
    formulas = {"Sheet1!F3": "=E3+5"}
    asts = {k: parse_preserving_axes_optional(v, anchor=k) for k, v in formulas.items()}
    resolver = LookupIndexResolver(
        get_cell_ast=asts.get,
        use_cached_dynamic_refs=True,
        resolve_cached_value=lambda _sh, _a1: None,
    )
    spans = resolver.resolve_table_arg_spans(
        "=VLOOKUP(A1,B1:Z10,$F$3,FALSE)",
        current_sheet="Sheet1",
        current_a1="A1",
    )
    assert spans == {}


def test_split_top_level_args_respects_single_quoted_sheet_names() -> None:
    from excel_grapher.grapher.parser import _split_top_level_args

    assert _split_top_level_args("'Debt, (2025)'!A1:B5, 2, 3") == [
        "'Debt, (2025)'!A1:B5",
        "2",
        "3",
    ]
