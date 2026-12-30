"""Differential AST-vs-regex oracle test across the fixture workbook corpus (#1180).

Compares `compile_shape_precedents` + `instantiate_shape_precedents` +
`collect_direct_ref_spans` against the legacy regex extractor (`extract_deps_with_guards`
+ `collect_provenance_for_formula` semantics) across every parseable static formula
in the repository's `.xlsx`/`.xlsm` fixture corpus — checking cell sets, guards,
provenance causes, AND `direct_sites_normalized` spans.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import fastpyxl
import fastpyxl.utils.cell
import pytest
from fastpyxl.worksheet.formula import ArrayFormula

from excel_grapher.core.address_keys import CellKey, format_key
from excel_grapher.core.formula_ast import (
    AstNode,
    FormulaStyle,
    intern_formula_ast,
    parse_preserving_axes_optional,
    render_formula,
)
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.ast_precedents import (
    STATIC_RANGE_PROVENANCE,
    ShapePrecedentTemplate,
    collect_direct_ref_spans,
    compile_shape_precedents,
    instantiate_shape_precedents,
)
from excel_grapher.grapher.builder import (
    _choose_branch_guard,
    _conjoin_guards,
    _merge_guarded_dep,
    _outermost_embedded_conditional_spans,
    _sequential_default_guard,
    _top_level_conditional_formula,
)
from excel_grapher.grapher.dependency_provenance import (
    DependencyCause,
    EdgeProvenance,
    merge_edge_provenance,
)
from excel_grapher.grapher.guard import And, Compare, GuardExpr, Not, Or, or_guard
from excel_grapher.grapher.parser import (
    DEFAULT_MAX_RANGE_CELLS,
    FormulaNormalizer,
    criteria_resized_ranges,
    expand_range,
    expand_range_ref,
    lookup_table_arg_spans,
    lookup_table_line_cells,
    mask_ref_only_function_calls,
    mask_spans,
    mask_string_literals,
    parse_guard_expr,
    parse_range_refs_with_spans,
    parse_standalone_cell_refs_with_spans,
    split_top_level_choose,
    split_top_level_if,
    split_top_level_ifs,
    split_top_level_switch,
)
from excel_grapher.grapher.provenance_collect import (
    _sheet_bounds_from_workbook,
    collect_provenance_for_formula,
)
from excel_grapher.grapher.resolver import build_named_range_map

_REPO_ROOT = Path(__file__).resolve().parents[3]


def _discover_fixture_workbooks() -> list[Path]:
    paths: list[Path] = []
    for folder in (_REPO_ROOT / "examples", _REPO_ROOT / "tests" / "fixtures"):
        if not folder.exists():
            continue
        for p in sorted(folder.rglob("*")):
            if p.suffix.lower() not in (".xlsx", ".xlsm"):
                continue
            if p.name.startswith("~$"):
                continue
            paths.append(p)
    return paths


def _legacy_regex_extract_static(
    rendered_formula: str,
    *,
    current_sheet: str,
    current_a1: str,
    wb_formulas: fastpyxl.Workbook,
    normalizer: FormulaNormalizer,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    defined_names: set[str],
    sheet_bounds: dict[str, tuple[int, int]],
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
) -> tuple[dict[str, GuardExpr | None], dict[str, EdgeProvenance]]:
    """Reference legacy regex extractor for static (non-dynamic, non-array-IF) formulas."""
    prov_acc: dict[str, EdgeProvenance] = {}
    is_top_cond = _top_level_conditional_formula(rendered_formula)

    def _note(
        sh: str, a1: str, cause: DependencyCause, span: tuple[int, int] | None = None
    ) -> None:
        if not is_top_cond:
            return
        k = format_key(sh, a1)
        new = (
            EdgeProvenance(causes=cause, direct_sites_normalized=(span,))
            if span is not None
            else EdgeProvenance(causes=cause)
        )
        prev = prov_acc.get(k)
        prov_acc[k] = prev.merge(new) if prev is not None else new

    def extract_expr(expr: str) -> list[tuple[str, str]]:
        f = expr if expr.startswith("=") else "=" + expr
        masked = mask_string_literals(mask_ref_only_function_calls(f))
        deps: list[tuple[str, str]] = []
        resized = criteria_resized_ranges(
            masked,
            current_sheet=current_sheet,
            sheet_bounds=sheet_bounds,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
        )
        if resized:
            masked = mask_spans(masked, [sp for sp, _r in resized])
            for _sp, eff in resized:
                for dep_sh, dep_a1 in expand_range(
                    sheet=eff.sheet,
                    start_col=fastpyxl.utils.cell.get_column_letter(eff.start_col),
                    start_row=eff.start_row,
                    end_col=fastpyxl.utils.cell.get_column_letter(eff.end_col),
                    end_row=eff.end_row,
                    max_cells=max_range_cells,
                ):
                    deps.append((dep_sh, dep_a1))
                    _note(dep_sh, dep_a1, DependencyCause.static_range)
        lookup_tables = lookup_table_arg_spans(masked)
        for start, end, span in parse_range_refs_with_spans(masked):
            sh = start.sheet if start.sheet is not None else current_sheet
            cells = expand_range_ref(
                start=start,
                end=end,
                default_sheet=sh,
                max_cells=max_range_cells,
                sheet_bounds=sheet_bounds,
            )
            lookup = lookup_tables.get(span)
            if lookup is not None:
                cells = lookup_table_line_cells(
                    cells,
                    lookup[0],
                    lookup[1],
                    origin_col=(
                        fastpyxl.utils.cell.column_index_from_string(start.column)
                        if start.column
                        else 1
                    ),
                    origin_row=start.row or 1,
                )
            for dep_sh, dep_a1 in cells:
                deps.append((dep_sh, dep_a1))
                _note(dep_sh, dep_a1, DependencyCause.static_range)
        for ref, span in parse_standalone_cell_refs_with_spans(masked):
            sh = ref.sheet if ref.sheet is not None else current_sheet
            a1 = f"{ref.column}{ref.row}"
            deps.append((sh, a1))
            _note(sh, a1, DependencyCause.direct_ref, span)
        return list(dict.fromkeys(deps))

    def extract_guarded(expr: str) -> dict[tuple[str, str], GuardExpr | None]:
        f = expr if expr.startswith("=") else "=" + expr
        out: dict[tuple[str, str], GuardExpr | None] = {}

        def add_branch(branch_expr: str, branch_guard: GuardExpr | None) -> None:
            for k, inner_g in extract_guarded(branch_expr).items():
                _merge_guarded_dep(out, k, _conjoin_guards(branch_guard, inner_g))

        if_parts = split_top_level_if(f)
        if if_parts is not None:
            cond_s, then_s, else_s = if_parts
            cond_g = parse_guard_expr(
                cond_s, current_sheet=current_sheet, named_ranges=named_ranges
            )
            for pair in extract_expr(cond_s):
                _merge_guarded_dep(out, pair, None)
            add_branch(then_s, cond_g)
            if else_s:
                add_branch(else_s, None if cond_g is None else Not(cond_g))
            return out

        ifs_args = split_top_level_ifs(f)
        if ifs_args is not None:
            pairs = ifs_args
            ifs_default = None
            if len(pairs) >= 2:
                if len(pairs) % 2 == 1:
                    ifs_default = pairs[-1]
                    pairs = pairs[:-1]
                for i in range(0, len(pairs), 2):
                    for pair in extract_expr(pairs[i]):
                        _merge_guarded_dep(out, pair, None)
                prev_negs: list[GuardExpr] = []
                for i in range(0, len(pairs), 2):
                    cg = parse_guard_expr(
                        pairs[i], current_sheet=current_sheet, named_ranges=named_ranges
                    )
                    g: GuardExpr | None
                    if cg is None:
                        g = None
                    else:
                        ops = [cg, *prev_negs]
                        g = ops[0] if len(ops) == 1 else And(tuple(ops))
                        prev_negs.append(Not(cg))
                    add_branch(pairs[i + 1], g)
                if ifs_default is not None:
                    add_branch(ifs_default, _sequential_default_guard(prev_negs))
            return out

        choose_args = split_top_level_choose(f)
        if choose_args is not None and len(choose_args) >= 2:
            idx_expr = parse_guard_expr(
                choose_args[0], current_sheet=current_sheet, named_ranges=named_ranges
            )
            for pair in extract_expr(choose_args[0]):
                _merge_guarded_dep(out, pair, None)
            for i, choice_s in enumerate(choose_args[1:], start=1):
                g = _choose_branch_guard(idx_expr, i, None) if idx_expr is not None else None
                add_branch(choice_s, g)
            return out

        switch_args = split_top_level_switch(f)
        if switch_args is not None and len(switch_args) >= 3:
            expr_ge = parse_guard_expr(
                switch_args[0], current_sheet=current_sheet, named_ranges=named_ranges
            )
            for pair in extract_expr(switch_args[0]):
                _merge_guarded_dep(out, pair, None)
            sw_pairs = switch_args[1:]
            sw_default = None
            if len(sw_pairs) % 2 == 1:
                sw_default = sw_pairs[-1]
                sw_pairs = sw_pairs[:-1]
            match_negs: list[GuardExpr] = []
            for i in range(0, len(sw_pairs), 2):
                val_ge = parse_guard_expr(
                    sw_pairs[i], current_sheet=current_sheet, named_ranges=named_ranges
                )
                match: GuardExpr | None = None
                if expr_ge is not None and val_ge is not None:
                    match = Compare(left=expr_ge, op="=", right=val_ge)
                case_g: GuardExpr | None = None
                if match is not None:
                    ops2 = [match, *match_negs]
                    case_g = ops2[0] if len(ops2) == 1 else And(tuple(ops2))
                    match_negs.append(Not(match))
                add_branch(sw_pairs[i + 1], case_g)
            if sw_default is not None:
                add_branch(sw_default, _sequential_default_guard(match_negs))
            return out

        emb = _outermost_embedded_conditional_spans(f)
        if emb:
            for sp in emb:
                for k, g in extract_guarded(f[sp[0] : sp[1]]).items():
                    _merge_guarded_dep(out, k, g)
            for pair in extract_expr(mask_spans(f, emb)):
                _merge_guarded_dep(out, pair, None)
            return out

        for pair in extract_expr(f):
            _merge_guarded_dep(out, pair, None)
        return out

    guarded_pairs = extract_guarded(rendered_formula)
    guards_by_key = {format_key(sh, a1): g for (sh, a1), g in guarded_pairs.items()}

    if is_top_cond:
        provs_by_key = {
            k: EdgeProvenance(causes=prov_acc[k].causes)
            if k in prov_acc
            else EdgeProvenance.empty()
            for k in guards_by_key
        }
    else:
        raw_provs = collect_provenance_for_formula(
            rendered_formula,
            normalized_formula=rendered_formula,
            current_sheet=current_sheet,
            current_a1=current_a1,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            normalizer=normalizer,
            defined_names=defined_names,
            expand_ranges=True,
            max_range_cells=max_range_cells,
            use_cached_dynamic_refs=False,
            dynamic_refs=None,
            wb_formulas=wb_formulas,
            resolve_cached_value=lambda _s, _a: None,
            sheet_bounds=sheet_bounds,
        )
        provs_by_key = {k: raw_provs.get(k, EdgeProvenance.empty()) for k in guards_by_key}

    return guards_by_key, provs_by_key


def _expand_instantiated_for_oracle(
    template: ShapePrecedentTemplate,
    *,
    rendered_formula: str,
    current_sheet: str,
    host_row: int,
    host_col: int,
    sheet_bounds: dict[str, tuple[int, int]],
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
) -> tuple[dict[str, GuardExpr | None], dict[str, EdgeProvenance]]:
    """Expand AST shape instantiation into per-cell guards and provenance for oracle comparison."""
    inst = instantiate_shape_precedents(
        template,
        host_row=host_row,
        host_col=host_col,
        expand_ranges=True,
        max_range_cells=max_range_cells,
        sheet_bounds=sheet_bounds,
    )
    direct_spans: dict[str, tuple[tuple[int, int], ...]] = {}
    if not template.is_top_level_conditional and template.direct_cells:
        direct_spans = collect_direct_ref_spans(
            rendered_formula,
            template=template,
            current_sheet=current_sheet,
            expand_ranges=True,
            sheet_bounds=sheet_bounds,
        )

    guards: dict[str, GuardExpr | None] = {}
    provs: dict[str, EdgeProvenance] = {}

    def _merge(k: str, g: GuardExpr | None, p: EdgeProvenance) -> None:
        if k not in guards:
            guards[k] = g
        else:
            prev_g = guards[k]
            if prev_g is None or g is None:
                guards[k] = None
            elif prev_g != g:
                guards[k] = or_guard(prev_g, g)
        provs[k] = merge_edge_provenance(provs.get(k), p) or p

    for ck, (g, cause) in inst.direct_edges.items():
        k = str(ck)
        if template.is_top_level_conditional:
            prov = EdgeProvenance(causes=cause)
        else:
            spans = direct_spans.get(k, ()) if (cause & DependencyCause.direct_ref) else ()
            prov = EdgeProvenance(causes=cause, direct_sites_normalized=spans)
        _merge(k, g, prov)

    for _rk, (g, rect) in inst.range_edges.items():
        assert isinstance(rect, ExcelRange)
        for r in range(rect.start_row, rect.end_row + 1):
            for c in range(rect.start_col, rect.end_col + 1):
                k = format_key(rect.sheet, f"{fastpyxl.utils.cell.get_column_letter(c)}{r}")
                _merge(k, g, STATIC_RANGE_PROVENANCE)

    return guards, provs


def _guard_atoms(expr: GuardExpr, out: set[GuardExpr]) -> None:
    if isinstance(expr, Not):
        _guard_atoms(expr.operand, out)
    elif isinstance(expr, (And, Or)):
        for op in expr.operands:
            _guard_atoms(op, out)
    else:
        out.add(expr)


def _eval_bool(expr: GuardExpr, env: dict[GuardExpr, bool]) -> bool:
    if isinstance(expr, Not):
        return not _eval_bool(expr.operand, env)
    if isinstance(expr, And):
        return all(_eval_bool(op, env) for op in expr.operands)
    if isinstance(expr, Or):
        return any(_eval_bool(op, env) for op in expr.operands)
    return env[expr]


def _guard_equiv(a: GuardExpr | None, b: GuardExpr | None) -> bool:
    """Compare guards structurally, falling back to exact boolean equivalence.

    Compact range edges merge direct + range guards at the outer edge boundary
    (producing e.g. `(¬A ∧ B) ∨ (¬A ∧ ¬B)`), while expanded extraction factors
    the outer guard (`¬A ∧ (B ∨ ¬B)`). Truth-table verification over their
    shared atomic predicates proves exact logical equivalence.
    """
    if a == b:
        return True
    if a is None or b is None:
        return False
    atoms: set[GuardExpr] = set()
    _guard_atoms(a, atoms)
    _guard_atoms(b, atoms)
    atom_list = list(atoms)
    if len(atom_list) > 12:
        return False
    for mask in range(1 << len(atom_list)):
        env = {atom: bool(mask & (1 << i)) for i, atom in enumerate(atom_list)}
        if _eval_bool(a, env) != _eval_bool(b, env):
            return False
    return True


_FIXTURE_WORKBOOKS = _discover_fixture_workbooks()


_SMALL_FIXTURE_WORKBOOKS = [p for p in _FIXTURE_WORKBOOKS if p.stat().st_size <= 1_000_000]
_LARGE_FIXTURE_WORKBOOKS = [p for p in _FIXTURE_WORKBOOKS if p.stat().st_size > 1_000_000]


def _run_oracle_on_workbook(
    workbook_path: Path,
    *,
    max_per_shape: int,
    max_unique_shapes: int | None = None,
) -> None:
    """Verify AST shape instantiation matches legacy regex extraction on `workbook_path`."""
    wb = fastpyxl.load_workbook(
        workbook_path,
        data_only=False,
        keep_vba=workbook_path.suffix.lower() == ".xlsm",
    )
    try:
        sheet_bounds = _sheet_bounds_from_workbook(wb)
        named_maps = build_named_range_map(wb)
        named_ranges = named_maps.cell_map
        named_range_ranges = named_maps.range_map
        normalizer = FormulaNormalizer(named_ranges, named_range_ranges)
        defined_names = {str(n) for n in wb.defined_names}

        ast_intern: dict[AstNode, AstNode] = {}
        tpl_cache: dict[tuple[int, str, bool], ShapePrecedentTemplate] = {}
        checked_per_shape: dict[tuple[int, str, bool], int] = {}
        checked_count = 0

        stop = False
        for ws in wb.worksheets:
            if stop:
                break
            sheet = ws.title
            for row_cells in ws.iter_rows():
                if stop:
                    break
                for cell in row_cells:
                    raw: Any = cell.value
                    is_arr = isinstance(raw, ArrayFormula)
                    if is_arr:
                        raw = raw.text or ""
                        if raw and not raw.startswith("="):
                            raw = f"={raw}"
                    if not isinstance(raw, str) or not raw.startswith("="):
                        continue

                    a1 = cell.coordinate
                    key = format_key(sheet, a1)
                    ast = parse_preserving_axes_optional(
                        raw,
                        anchor=CellKey(key),
                        named_ranges=named_ranges,
                        named_range_ranges=named_range_ranges,
                        name_state=normalizer.name_state,
                    )
                    if ast is None:
                        continue
                    ast = intern_formula_ast(ast, ast_intern)
                    tkey = (id(ast), sheet, is_arr)
                    tpl = tpl_cache.get(tkey)
                    if tpl is None:
                        tpl = compile_shape_precedents(ast, is_array_formula=is_arr)
                        tpl_cache[tkey] = tpl

                    # Dynamic calls & array-context IFs route through their dedicated paths.
                    if tpl.has_dynamic_calls or tpl.has_array_if_guards:
                        continue

                    seen_for_shape = checked_per_shape.get(tkey, 0)
                    if seen_for_shape >= max_per_shape:
                        continue
                    if (
                        max_unique_shapes is not None
                        and tkey not in checked_per_shape
                        and len(checked_per_shape) >= max_unique_shapes
                    ):
                        stop = True
                        break
                    checked_per_shape[tkey] = seen_for_shape + 1

                    rendered = render_formula(
                        ast, anchor=CellKey(key), style=FormulaStyle.A1_ABSOLUTE
                    )
                    host_row = int(cell.row)
                    host_col = int(cell.column)

                    try:
                        legacy_guards, legacy_provs = _legacy_regex_extract_static(
                            rendered,
                            current_sheet=sheet,
                            current_a1=a1,
                            wb_formulas=wb,
                            normalizer=normalizer,
                            named_ranges=named_ranges,
                            named_range_ranges=named_range_ranges,
                            defined_names=defined_names,
                            sheet_bounds=sheet_bounds,
                        )
                    except ValueError:
                        # If legacy raises (e.g. range > max_range_cells), AST must raise too.
                        with pytest.raises(ValueError):
                            instantiate_shape_precedents(
                                tpl,
                                host_row=host_row,
                                host_col=host_col,
                                expand_ranges=True,
                                sheet_bounds=sheet_bounds,
                            )
                        continue

                    ast_guards, ast_provs = _expand_instantiated_for_oracle(
                        tpl,
                        rendered_formula=rendered,
                        current_sheet=sheet,
                        host_row=host_row,
                        host_col=host_col,
                        sheet_bounds=sheet_bounds,
                    )

                    assert set(ast_guards) == set(legacy_guards), (
                        f"{workbook_path.name} {key} ({rendered}): dep cell set mismatch"
                    )
                    for dep_key in legacy_guards:
                        assert _guard_equiv(ast_guards[dep_key], legacy_guards[dep_key]), (
                            f"{workbook_path.name} {key} -> {dep_key} ({rendered}): "
                            f"guard mismatch: ast={ast_guards[dep_key]!r} vs legacy={legacy_guards[dep_key]!r}"
                        )
                        assert ast_provs[dep_key] == legacy_provs[dep_key], (
                            f"{workbook_path.name} {key} -> {dep_key} ({rendered}): "
                            f"provenance mismatch: ast={ast_provs[dep_key]!r} vs legacy={legacy_provs[dep_key]!r}"
                        )
                    checked_count += 1

        assert checked_count > 0 or workbook_path.name in {
            "induced_graph.xlsx",
            "series_bindings.xlsx",
        }
    finally:
        wb.close()


@pytest.mark.parametrize(
    "workbook_path",
    _SMALL_FIXTURE_WORKBOOKS,
    ids=[str(p.relative_to(_REPO_ROOT)) for p in _SMALL_FIXTURE_WORKBOOKS],
)
def test_ast_shape_precedents_matches_regex_oracle_on_fixture_corpus(
    workbook_path: Path,
) -> None:
    """Verify AST shape instantiation matches legacy regex extraction across fixture workbooks."""
    _run_oracle_on_workbook(workbook_path, max_per_shape=2)


@pytest.mark.parametrize(
    "workbook_path",
    _LARGE_FIXTURE_WORKBOOKS,
    ids=[str(p.relative_to(_REPO_ROOT)) for p in _LARGE_FIXTURE_WORKBOOKS],
)
def test_ast_shape_precedents_matches_regex_oracle_on_large_fixture_sample(
    workbook_path: Path,
) -> None:
    """Verify a broad sample of unique shapes in large fixtures in default CI."""
    _run_oracle_on_workbook(workbook_path, max_per_shape=1, max_unique_shapes=500)


@pytest.mark.slow
@pytest.mark.parametrize(
    "workbook_path",
    _LARGE_FIXTURE_WORKBOOKS,
    ids=[str(p.relative_to(_REPO_ROOT)) for p in _LARGE_FIXTURE_WORKBOOKS],
)
def test_ast_shape_precedents_matches_regex_oracle_on_large_fixture_full(
    workbook_path: Path,
) -> None:
    """Verify 100% of unique shapes in large fixtures (e.g. all 11k+ shapes in LIC-DSF)."""
    _run_oracle_on_workbook(workbook_path, max_per_shape=1)
