from __future__ import annotations

import hashlib
import re
import time
import warnings
from collections import deque
from collections.abc import Iterable, Iterator, Mapping
from contextlib import contextmanager
from pathlib import Path

import fastpyxl
import fastpyxl.utils.cell
from fastpyxl.worksheet.formula import ArrayFormula
from fastpyxl.worksheet.worksheet import Worksheet

from excel_grapher.core.address_keys import (
    CellKey,
    RangeKey,
    format_range_key,
    normalize_key,
    parse_address,
    quote_sheet_if_needed,
    sort_node_keys,
    sort_sheet_a1_pairs,
)
from excel_grapher.core.cell_types import (
    CellType,
    CellTypeEnv,
    CellTypeEnvDict,
    leaves_missing_cell_type_constraints,
    normalize_cell_type_env_key,
)
from excel_grapher.core.excel_function_names import normalize_excel_function_name
from excel_grapher.core.formula_ast import (
    AstNode,
    BinaryOpNode,
    CellRefNode,
    FormulaStyle,
    FunctionCallNode,
    RangeNode,
    UnaryOpNode,
    WholeColumnNode,
    WholeRowNode,
    intern_formula_ast,
    parse_preserving_axes_optional,
    render_formula,
    resolve_cell_ref,
    resolve_whole_column_ref,
    resolve_whole_row_ref,
)
from excel_grapher.core.formula_normalization import DEFINED_NAME_TOKEN_RE
from excel_grapher.core.formula_shape import fingerprint_formula_shape
from excel_grapher.core.types import ExcelRange

from .ast_precedents import (
    DIRECT_REF_PROVENANCE,
    STATIC_RANGE_PROVENANCE,
    DynamicCallTemplate,
    ShapePrecedentTemplate,
    _col_letter,
    _format_canonical_cell,
    choose_branch_guard,
    collect_active_dynamic_calls,
    collect_direct_ref_spans,
    compile_shape_precedents,
    instantiate_relative_guard,
    instantiate_shape_precedents,
    is_integer_valued_guard_expr,
)
from .blank_ranges import (
    address_in_blank_ranges,
    cell_in_blank_ranges,
    normalize_blank_range_specs,
)
from .dependency_provenance import DependencyCause, EdgeProvenance
from .dynamic_ref_walk import DynamicRefWalkContext
from .dynamic_refs import (
    DynamicRefCellLimitError,
    DynamicRefConfig,
    DynamicRefError,
    DynamicRefLimits,
    DynamicRefTraceEvent,
    GlobalWorkbookBounds,
    _emit_trace,
    _pop_undomained_exact_match_sink,
    _push_undomained_exact_match_sink,
    clear_index_target_cache,
    dynamic_ref_selectors_boundable_without_expand,
    expand_leaf_env_to_argument_env,
    infer_dynamic_index_targets,
    infer_dynamic_indirect_targets,
    infer_dynamic_offset_targets,
    prepare_dynamic_selector_expr,
)
from .edge_budget import (
    DEFAULT_MAX_EDGES,
    EdgeBudgetExceededError,
    _clip_rects_against_blanks,
    _rects_union_area,
    build_streaming_budget_report,
    estimate_static_edges_from_workbook,
    validate_max_edges,
)
from .graph import DependencyGraph, NodeHook
from .guard import (
    And,
    Compare,
    GuardExpr,
    Literal,
    Not,
    and_guard,
    guard_range_shape,
    instantiate_element_guard,
    or_guard,
)
from .lookup_index import LookupIndexContext, LookupIndexResolver
from .node import Node
from .parser import (
    DEFAULT_MAX_RANGE_CELLS,
    CellRef,
    FormulaNormalizer,
    _find_function_calls_with_spans,
    _split_function_args,
    criteria_resized_ranges,
    element_aligned_range_cells,
    expand_lookup_table_range_ref,
    expand_range,
    expand_range_ref,
    format_key,
    mask_ref_only_function_calls,
    mask_spans,
    mask_string_literals,
    parse_dynamic_range_refs_with_spans,
    parse_guard_expr,
    parse_range_refs_with_spans,
    parse_standalone_cell_refs,
    parse_standalone_cell_refs_with_spans,
    split_top_level_choose,
    split_top_level_function,
    split_top_level_if,
    split_top_level_ifs,
    split_top_level_switch,
)
from .provenance_collect import _sheet_bounds_from_workbook, collect_provenance_for_formula
from .resolver import build_named_range_map
from .target_expansion import expand_targets_to_roots
from .type_analysis_cache import TypeAnalysisCache

_CANDIDATES_BFS_PROGRESS_INTERVAL = 5000
"""Emit a `bfs-progress` trace every N outer BFS nodes in candidate listing."""
_CANDIDATES_ARG_PROGRESS_INTERVAL = 50_000
"""Emit a `candidates-arg-progress` trace every N argument-subgraph visits."""
_CONDITIONAL_FN_NAMES = frozenset({"IF", "IFS", "CHOOSE", "SWITCH"})
_DYNAMIC_REF_FN_NAMES = frozenset({"OFFSET", "INDIRECT", "INDEX"})
# Functions that consume a whole array argument and reduce or reshape it. A
# conditional nested inside one of these is evaluated element-wise by Excel
# (`SUM(IF(A1:A10>0,B1:B10,0))`), which is the array context that turns a
# range-typed condition into per-element edge guards. See issue #483.
#
# Those guards record *influence*, not Excel's load/precedent set. Excel still
# treats the whole value range as a precedent and typically materializes it
# when evaluating the array `IF`. The graph nevertheless guards `B3` with
# `A3>0` because changing `B3` cannot change the result unless that aligned
# condition holds. That matches scalar `IF` (unused-branch cells stay in
# Excel's calc chain) and is enough for an Excel-correct value, fewer edges
# to walk, and tighter may-cycle classification. Condition cells stay
# unguarded: they are always consumed to build the boolean array.
#
# Element alignment is positional, matching CSE and dynamic-array evaluation.
# The one form it does not describe is legacy implicit intersection, where the
# formula's own row/column selects a single element instead. Excel 2019+ writes
# that reading explicitly as `@A1:A10`, which never parses into a range template
# (so those formulas stay conservative); only a pre-2019 save of a non-CSE
# `SUM(IF(range,...))` — a formula that already returns a one-element result in
# that engine — could be read the other way.
_ARRAY_CONSUMING_FN_NAMES = frozenset(
    {
        "AGGREGATE",
        "AVEDEV",
        "AVERAGE",
        "AVERAGEA",
        "CONCAT",
        "COUNT",
        "COUNTA",
        "DEVSQ",
        "GEOMEAN",
        "HARMEAN",
        "LARGE",
        "MAX",
        "MAXA",
        "MEDIAN",
        "MIN",
        "MINA",
        "MMULT",
        "MODE",
        "MODE.MULT",
        "MODE.SNGL",
        "PERCENTILE",
        "PERCENTILE.EXC",
        "PERCENTILE.INC",
        "PRODUCT",
        "QUARTILE",
        "QUARTILE.EXC",
        "QUARTILE.INC",
        "SMALL",
        "STDEV",
        "STDEV.P",
        "STDEV.S",
        "STDEVA",
        "STDEVP",
        "SUM",
        "SUMPRODUCT",
        "SUMSQ",
        "TEXTJOIN",
        "TRANSPOSE",
        "VAR",
        "VAR.P",
        "VAR.S",
        "VARA",
        "VARP",
    }
)
# Matches volatile builtins with optional Excel compatibility prefixes. Add new
# volatile function names to this pattern only (not prefix variants);
# ``_XLFN.`` / ``_XLUDF.`` are handled generically here.
_VOLATILE_DYNAMIC_REF_PATTERN = re.compile(
    r"(?<![A-Z0-9_])(?:_XLFN\.|_XLUDF\.)?(?:NOW|TODAY|RANDBETWEEN|RANDARRAY|RAND|INFO)\s*\("
)
_POSITION_DEPENDENT_DYNAMIC_REF_PATTERN = re.compile(
    r"(?<![A-Z0-9_])(?:ROW|COLUMN)\s*\(\s*\)",
    re.IGNORECASE,
)
# Any ROW/COLUMN call (including `ROW(A1)`) makes INDEX/OFFSET targets depend on
# the referenced address, so shape-keyed inference must stay per-cell.
_ROW_OR_COLUMN_CALL_PATTERN = re.compile(
    r"(?<![A-Z0-9_])(?:ROW|COLUMN)\s*\(",
    re.IGNORECASE,
)
# Position-independent formulas: (normalized_formula, sheet).
# Formulas with argument-less ROW()/COLUMN(): (normalized_formula, sheet, cell_a1).
_DynamicRefCacheKey = tuple[str, str] | tuple[str, str, str]
_DynamicRefTargets = tuple[set[str], set[str], set[str]]
# Deps and inferred targets are keyed by the extraction formula string
# (AST `render_formula` when parseable). Masking spans refer to offsets in
# that same string, not the raw workbook formula.
_DynamicRefDependencyCacheValue = tuple[list[tuple[str, str]], _DynamicRefTargets]


def _dynamic_ref_cache_key(
    formula_for_infer: str,
    current_sheet: str,
    current_a1: str,
) -> _DynamicRefCacheKey:
    """Return the safest per-build cache key for dynamic-ref expansion."""
    if _POSITION_DEPENDENT_DYNAMIC_REF_PATTERN.search(formula_for_infer):
        return (formula_for_infer, current_sheet, current_a1)
    return (formula_for_infer, current_sheet)


def _index_offset_lookup_bases(
    calls: list[tuple[str, str, tuple[int, int]]],
) -> tuple[str, ...]:
    """Return INDEX array / OFFSET base argument texts in call order."""
    bases: list[str] = []
    for fn_name, inner, _span in calls:
        if fn_name not in {"INDEX", "OFFSET"}:
            continue
        args = _split_function_args(inner)
        if not args:
            continue
        bases.append(args[0].strip())
    return tuple(bases)


def _shape_instance_cache_token(
    params: tuple[object, ...],
    cell_type_env: CellTypeEnv,
    *,
    anchor: str,
) -> tuple[object, ...]:
    """Return the per-copy facts that can change INDEX/OFFSET targets.

    Cell holes contribute only their domain, so row-wise copies with the same
    selector domain still share inference. Range holes contribute resolved
    corners, so a shifted MATCH lookup does not reuse another row's collapsed
    targets. Whole-column and whole-row holes contribute the anchor-resolved
    span, so a relative `C:C` on one host does not share an absolute column
    or another host's column. Relative axes are resolved against `anchor`
    (the formula cell).
    """
    tokens: list[object] = []
    for leaf in params:
        if isinstance(leaf, CellRefNode):
            addr = resolve_cell_ref(leaf.ref, anchor)
            tokens.append(cell_type_env.get(normalize_cell_type_env_key(addr)))
        elif isinstance(leaf, RangeNode):
            tokens.append(
                (
                    resolve_cell_ref(leaf.start_ref, anchor),
                    resolve_cell_ref(leaf.end_ref, anchor),
                )
            )
        elif isinstance(leaf, WholeColumnNode):
            tokens.append(("column", *resolve_whole_column_ref(leaf, anchor)))
        elif isinstance(leaf, WholeRowNode):
            tokens.append(("row", *resolve_whole_row_ref(leaf, anchor)))
        else:
            tokens.append(leaf)
    return tuple(tokens)


def _dynamic_shape_cache_key(
    formula_for_infer: str,
    current_sheet: str,
    current_a1: str,
    lookup_bases: tuple[str, ...],
    *,
    has_indirect: bool,
    formula_ast: AstNode | None,
    cell_type_env: CellTypeEnv | None = None,
) -> tuple[object, ...]:
    """Key inferred INDEX/OFFSET targets by shape, bases, and selector domains.

    Host A1 is omitted so row-wise copies over a fixed array share inference
    when their selector domains match. Distinct exact-MATCH pins do not share
    a collapsed target set. `INDIRECT` and any `ROW(` / `COLUMN(` call stay
    per-cell: their targets depend on host position or the referenced address.
    """
    if has_indirect or formula_ast is None or _ROW_OR_COLUMN_CALL_PATTERN.search(formula_for_infer):
        return (formula_for_infer, current_sheet, current_a1)
    shape = fingerprint_formula_shape(formula_ast)
    return (
        shape.shape_key,
        lookup_bases,
        current_sheet,
        _shape_instance_cache_token(
            shape.params,
            cell_type_env or {},
            anchor=format_key(current_sheet, current_a1),
        ),
    )


def _top_level_conditional_formula(formula: str) -> bool:
    """Return True when `formula` is a top-level IF/IFS/CHOOSE/SWITCH."""
    if split_top_level_if(formula) is not None:
        return True
    ifs_args = split_top_level_ifs(formula)
    if ifs_args is not None and len(ifs_args) >= 2:
        return True
    choose_args = split_top_level_choose(formula)
    if choose_args is not None and len(choose_args) >= 2:
        return True
    switch_args = split_top_level_switch(formula)
    return switch_args is not None and len(switch_args) >= 3


def _dynamic_cause(fn_name: str) -> DependencyCause:
    if fn_name == "OFFSET":
        return DependencyCause.dynamic_offset
    if fn_name == "INDIRECT":
        return DependencyCause.dynamic_indirect
    if fn_name == "INDEX":
        return DependencyCause.dynamic_index
    raise ValueError(f"not a dynamic-ref function: {fn_name}")


def _workbook_sorted_sheet_a1_pairs(
    pairs: Iterable[tuple[str, str]], *, sheet_order: list[str]
) -> list[tuple[str, str]]:
    """Return `(sheet, a1)` pairs in workbook sheet/row/column order."""
    return sort_sheet_a1_pairs(pairs, sheet_order=sheet_order)


def _sorted_guard_deps(
    dep_map: Mapping[tuple[str, str], GuardExpr | None], *, sheet_order: list[str]
) -> list[tuple[str, str, GuardExpr | None]]:
    return [
        (sh, a1, dep_map[(sh, a1)])
        for sh, a1 in _workbook_sorted_sheet_a1_pairs(dep_map.keys(), sheet_order=sheet_order)
    ]


def _conjoin_guards(outer: GuardExpr | None, inner: GuardExpr | None) -> GuardExpr | None:
    """AND an enclosing branch guard with a nested guard.

    `None` (unconditional or opaque) acts as identity: the other guard is still a
    sound necessary condition for the dependency to be active.
    """
    if outer is None:
        return inner
    if inner is None:
        return outer
    return and_guard(outer, inner)


def _merge_guarded_dep(
    out: dict[tuple[str, str], GuardExpr | None],
    key: tuple[str, str],
    guard: GuardExpr | None,
) -> None:
    """Merge a guarded dep into `out`, ORing guards when the dep repeats.

    `None` (unconditional/opaque) always wins, mirroring `DependencyGraph.add_edge`.
    """
    if key not in out:
        out[key] = guard
        return
    existing = out[key]
    if existing is None or guard is None:
        out[key] = None
    elif existing != guard:
        out[key] = or_guard(existing, guard)


def _sequential_default_guard(negations: list[GuardExpr]) -> GuardExpr:
    """Guard for a sequential default branch: NOT(cond_1) AND ... NOT(cond_n)."""
    if not negations:
        return Literal(True)
    if len(negations) == 1:
        return negations[0]
    return And(tuple(negations))


def _is_integer_valued(expr: GuardExpr, cell_type_env: CellTypeEnv | None) -> bool:
    """Return whether `expr` provably holds only (non-bool) integers."""
    return is_integer_valued_guard_expr(expr, cell_type_env)


def _choose_branch_guard(
    index_expr: GuardExpr, i: int, cell_type_env: CellTypeEnv | None
) -> GuardExpr:
    """Guard for `CHOOSE` branch `i`, which Excel selects when `INT(index) = i`.

    A provably integer index keeps the exact `index = i` form; otherwise the
    truncation window `index >= i AND index < i+1` stays sound for fractions.
    """
    return choose_branch_guard(index_expr, i, cell_type_env)


def _span_contains(outer: tuple[int, int], inner: tuple[int, int]) -> bool:
    """Return True when `inner` lies strictly inside `outer`."""
    return outer[0] <= inner[0] and inner[1] <= outer[1] and outer != inner


def _is_whole_formula_call(formula: str, span: tuple[int, int]) -> bool:
    """Return True when `span` covers the entire formula body after a leading `=`."""
    body_start = 1 if formula.startswith("=") else 0
    while body_start < len(formula) and formula[body_start].isspace():
        body_start += 1
    body_end = len(formula)
    while body_end > body_start and formula[body_end - 1].isspace():
        body_end -= 1
    return span[0] <= body_start and span[1] >= body_end


def _outermost_embedded_conditional_spans(
    formula: str,
) -> list[tuple[int, int]]:
    """Return spans of outermost conditional calls embedded in a larger expression.

    Skips:

    - the formula's own top-level call (avoids re-entering when splitters reject it,
      e.g. a two-argument `IF`);
    - conditionals nested inside another conditional (handled by recursive
      top-level branching);
    - conditionals whose entire call lies inside an `OFFSET`/`INDIRECT`/`INDEX`
      span (dynamic-ref argument analysis owns those deps).
    """
    dyn_spans = [
        span for _, _, span in _find_function_calls_with_spans(formula, _DYNAMIC_REF_FN_NAMES)
    ]
    cond_spans = [
        span
        for _, _, span in _find_function_calls_with_spans(formula, _CONDITIONAL_FN_NAMES)
        if not _is_whole_formula_call(formula, span)
        and not any(_span_contains(dyn, span) for dyn in dyn_spans)
    ]
    return [
        span for span in cond_spans if not any(_span_contains(other, span) for other in cond_spans)
    ]


def _spans_in_array_context(formula: str) -> list[tuple[int, int]]:
    """Return spans of calls that impose array context on nested conditionals."""
    return [
        span for _, _, span in _find_function_calls_with_spans(formula, _ARRAY_CONSUMING_FN_NAMES)
    ]


def _expand_targets_to_roots(
    targets: Iterable[str],
    *,
    sheetnames: list[str],
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    max_range_cells: int,
) -> list[tuple[str, str]]:
    return expand_targets_to_roots(
        targets,
        sheetnames=sheetnames,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        max_range_cells=max_range_cells,
    )


def _format_missing_leaves(missing_leaves: set[str]) -> list[str]:
    """Format missing leaf cells for error messages.

    Per sheet, references are summarized without overstating coverage:

    - Within a column, contiguous rows become one vertical range.
    - Adjacent columns with the same row runs merge into one rectangle per run.
    """
    from fastpyxl.utils import range_boundaries
    from fastpyxl.utils.cell import coordinate_to_tuple, get_column_letter

    by_sheet: dict[str, dict[int, list[int]]] = {}
    others: list[str] = []

    for addr in missing_leaves:
        if "!" not in addr:
            others.append(addr)
            continue
        try:
            sheet, a1 = parse_address(addr)
        except ValueError:
            others.append(addr)
            continue
        if ":" in a1:
            try:
                min_col, min_row, max_col, max_row = range_boundaries(a1)
            except ValueError:
                others.append(addr)
                continue
            col_map = by_sheet.setdefault(sheet, {})
            for c in range(min_col, max_col + 1):
                col_map.setdefault(c, []).extend(range(min_row, max_row + 1))
            continue
        try:
            row, col = coordinate_to_tuple(a1)
        except ValueError:
            others.append(addr)
            continue
        by_sheet.setdefault(sheet, {}).setdefault(col, []).append(row)

    parts: list[str] = []
    for sheet in sorted(by_sheet.keys()):
        col_map = by_sheet[sheet]
        intervals_by_col: dict[int, tuple[tuple[int, int], ...]] = {}
        for col_idx, rows in col_map.items():
            rows_sorted = sorted(set(rows))
            merged: list[tuple[int, int]] = []
            if rows_sorted:
                run_start = prev = rows_sorted[0]
                for r in rows_sorted[1:]:
                    if r == prev + 1:
                        prev = r
                        continue
                    merged.append((run_start, prev))
                    run_start = prev = r
                merged.append((run_start, prev))
            intervals_by_col[col_idx] = tuple(merged)

        cols_sorted = sorted(intervals_by_col.keys())
        i = 0
        while i < len(cols_sorted):
            c0 = cols_sorted[i]
            ivals = intervals_by_col[c0]
            j = i + 1
            while (
                j < len(cols_sorted)
                and cols_sorted[j] == cols_sorted[j - 1] + 1
                and intervals_by_col[cols_sorted[j]] == ivals
            ):
                j += 1
            c_last = cols_sorted[j - 1]
            c_start_letter = get_column_letter(c0)
            c_end_letter = get_column_letter(c_last)
            for r1, r2 in ivals:
                if c0 == c_last and r1 == r2:
                    parts.append(format_key(sheet, f"{c_start_letter}{r1}"))
                else:
                    parts.append(
                        format_range_key(
                            sheet,
                            f"{c_start_letter}{r1}",
                            f"{c_end_letter}{r2}",
                        )
                    )
            i = j

    parts.extend(sorted(others))
    return sorted(parts)


_REF_ONLY_AST_FN_NAMES = frozenset({"ROW", "COLUMN", "ROWS", "COLUMNS"})
_DEFAULT_MAX_DEPTH = 50


def _ast_has_cell_dependencies(node: AstNode) -> bool:
    """Return whether `node` references any cell, range, or dynamic-ref target.

    Address-only functions (`ROW`, `COLUMN`, `ROWS`, `COLUMNS`) inspect static
    reference geometry rather than cell values (matching
    `mask_ref_only_function_calls`), so bare static reference arguments do not
    create cell dependencies while dynamic sub-expressions still do. `INDIRECT`
    may resolve a string literal to a cell at runtime, so it always counts as
    having cell dependencies.
    """
    if isinstance(node, (CellRefNode, RangeNode, WholeColumnNode, WholeRowNode)):
        return True
    if isinstance(node, BinaryOpNode):
        return _ast_has_cell_dependencies(node.left) or _ast_has_cell_dependencies(node.right)
    if isinstance(node, UnaryOpNode):
        return _ast_has_cell_dependencies(node.operand)
    if isinstance(node, FunctionCallNode):
        fn_name = normalize_excel_function_name(node.name)
        if fn_name == "INDIRECT":
            return True
        if fn_name in _REF_ONLY_AST_FN_NAMES:
            return any(
                _ast_has_cell_dependencies(arg)
                for arg in node.args
                if not isinstance(arg, (CellRefNode, RangeNode, WholeColumnNode, WholeRowNode))
            )
        return any(_ast_has_cell_dependencies(arg) for arg in node.args)
    return False


def create_dependency_graph(
    workbook: Path | str,
    targets: Iterable[str] | None = None,
    *,
    max_depth: int = _DEFAULT_MAX_DEPTH,
    expand_ranges: bool = True,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
    max_edges: int | None = DEFAULT_MAX_EDGES,
    hooks: list[NodeHook] | None = None,
    load_values: bool = True,
    dynamic_refs: DynamicRefConfig | None = None,
    use_cached_dynamic_refs: bool = False,
    capture_dependency_provenance: bool = False,
    store_raw_formula: bool = False,
    blank_ranges: Iterable[str] | None = None,
    type_analysis_cache: TypeAnalysisCache | None = None,
    warm_ast_cache: bool = False,
    warm_formula_shapes: bool = False,
    formula_overrides: Mapping[str, str] | None = None,
    materialize_edges: bool = True,
) -> DependencyGraph:
    r"""Build a dependency graph starting from target cells (or load workbook nodes).

    `targets` accepts any mix of:

    - sheet-qualified single cells (`"Sheet1!A1"`, `"'My Sheet'!B2"`);
    - sheet-qualified rectangular ranges (`"Sheet1!B12:F12"`,
      `"Sheet1!A1:B2"`, `"'My Sheet'!A1:B2"`); and
    - defined names that resolve to a single cell or a rectangular range
      (`"MyInput"`, `"DataRange"`).

    Range and named-range targets are expanded to one BFS root per cell
    (subject to `max_range_cells`, default `DEFAULT_MAX_RANGE_CELLS`); the
    deduplicated union seeds traversal. Rectangles larger than
    `max_range_cells` raise `ValueError`. Targets that are neither
    sheet-qualified nor a known defined name raise `ValueError`.

    When `materialize_edges` is False, the builder skips BFS traversal and
    per-cell range edge expansion entirely and instead loads all populated
    formula and value cells across every worksheet into a node-only
    `DependencyGraph` (`graph.edges_materialized == False`,
    `graph.edge_count() == 0`). This mode is intended for lazy
    `FormulaEvaluator` execution on workbooks with large range references
    where materializing per-cell range edges would be prohibitive. In this
    mode:

    - `targets` is optional (`None` loads all populated workbook cells with no
      target markers; passing `targets` validates them and marks their root
      cells with `is_target=True`, materializing blank target cells unless
      covered by `blank_ranges`, while still loading the whole workbook rather
      than a target-seeded BFS cone).
    - `Node.is_leaf` is determined from `formula_ast`: value cells and parsed
      formulas with no cell/range/`INDIRECT` references (e.g. `=1+2`, `=PI()`,
      `=ROW(A1)`) are leaves (`is_leaf=True`); formulas that reference cells or
      cannot be parsed have `is_leaf=False`.
    - `OFFSET`/`INDIRECT`/`INDEX` workbooks load without requiring
      `dynamic_refs` or `use_cached_dynamic_refs=True`.
    - `sheet_bounds` and named ranges are populated; valid A1 addresses on
      known worksheets that are absent from the graph (and were not deleted via
      `remove_node`) evaluate as blank (`None`) in `FormulaEvaluator`, while
      unknown sheets, malformed/out-of-bounds coordinates, and deleted extracted
      nodes raise `KeyError`.
    - Topology-dependent operations (`get_dependencies`, `cycle_report`,
      `evaluation_order`, compression, projections, series derivation,
      exporters/visualizers) raise `MaterializedEdgesRequiredError`.
    - BFS- and edge-only options (`capture_dependency_provenance=True`,
      `expand_ranges=False`, `use_cached_dynamic_refs=True`,
      `type_analysis_cache` set, or non-default `max_depth`) raise `ValueError`,
      as does any `formula_overrides` key targeting an unknown sheet. `max_edges`
      is still validated, while edge-budget pre-check and streaming enforcement
      are skipped because zero edges are materialized.

    When `load_values` is True (default), the workbook is loaded once with
    `keep_formula_cache=True` so formula text and Excel's last-calculated
    cache are available without a second `data_only` parse. When False,
    formula nodes keep `value=None` and the formula-cache side map is not
    populated.

    Supports basic A1 references, sheet-qualified references, and dynamic references
    (OFFSET/INDIRECT/INDEX). For OFFSET/INDIRECT/INDEX:

    - **use_cached_dynamic_refs=True**: Resolve using cached workbook values (existing path).
      `dynamic_refs` is ignored.
    - **use_cached_dynamic_refs=False** (default), **dynamic_refs=None**: On any formula
      that contains OFFSET, INDIRECT, or INDEX requiring resolution, raise `DynamicRefError`.
      Callers can pass a `DynamicRefConfig` or set `use_cached_dynamic_refs=True` to avoid.
    - **use_cached_dynamic_refs=False**, **dynamic_refs** set: Resolve OFFSET/INDIRECT/INDEX via
      the config's `cell_type_env` and `limits`; missing or invalid domains raise
      `DynamicRefError`.

    To build a config from a `dict[str, type]` constraints schema, use
    `DynamicRefConfig.from_constraints`.

    When `capture_dependency_provenance` is True, each edge stores merged
    `excel_grapher.grapher.dependency_provenance.EdgeProvenance` on
    `DependencyGraph._edge_provenance` (how the dependency arises: direct
    reference, static range, dynamic OFFSET/INDIRECT/INDEX). Direct-reference spans
    are recorded against `Node.normalized_formula` only.

    When `store_raw_formula` is True, each formula cell also keeps the workbook
    formula text on `Node.formula`. It defaults to False because the string is
    not needed to evaluate, compress, or export a graph: `formula_ast` is the
    in-memory source of truth, `normalized_formula` is a derived
    `render_formula(..., style=A1_ABSOLUTE)` view (not stored on the node), and
    dropping the raw copy is a sizeable memory saving on large workbooks.
    Enable it when you need the original text -- audit / display use, and TACO
    range compression (`excel_grapher.grapher.range_compression`), which infers
    stride patterns from the relative/absolute (`$`) markers that
    normalization strips.

    Raw formulas are audit records of extraction: compression and projection
    rewrite `formula_ast` (the derived `normalized_formula` view follows), so on a
    compressed graph `Node.formula` still shows the pre-compression workbook
    text and must not be re-parsed as the node's current definition.

    Extraction always parses each formula cell into `Node.formula_ast` from the
    raw workbook text, preserving per-axis relative/absolute intent. Distinct
    ASTs share one interned tree (keyed by the frozen tree itself, not by a
    JSON encoding or by formula text). `normalized_formula` is derived
    absolute A1 via `render_formula`. Build-time dependency extraction and
    provenance spans run against that same rendered string, not against regex
    `FormulaNormalizer` output. Formulas the AST parser cannot handle leave
    `formula_ast` unset and fall back to regex normalization (transitional,
    non-authoritative) so extraction can still record the cell and its
    dependencies. CSE and spilled array formulas also store
    `Node.is_array_formula` and the observed fastpyxl `ref` on
    `Node.array_formula_ref` so `write_workbook` can emit `ArrayFormula`
    instead of a scalar formula string. fastpyxl does not distinguish legacy
    CSE from dynamic-array spills.

    Data validations that cover materialized cells are stored on
    `DependencyGraph.data_validations` via `suggest_validation_domains`
    (always a `tuple`, even `()` when none apply, distinguishing extracted
    graphs from manually constructed graphs where `data_validations` is
    `None`). Rules that compile to `enum` / `between` / `real_between` keep
    that domain; other rules keep the original worksheet validation so
    write-back can emit them. Cells the traversal does not materialize are
    omitted. `remove_node` drops the vacated cell's stored validations while
    `extracted_keys` preserves vacated-cell clearing for in-place write-back;
    `move_node` relocates stored validations to the destination cell.

    `blank_ranges` is an optional iterable of sheet-qualified A1 rectangles
    (e.g. `\"Sheet1!B2:D10\"`) treated as structurally empty: no nodes are
    created for those cells (edges into them are kept), and dynamic-ref leaf
    constraints are not required for addresses inside these ranges. Pair with the
    same declarations on `excel_grapher.FormulaEvaluator` and
    `excel_grapher.exporter.codegen.CodeGenerator.generate_modules` for
    **evaluator <-> export** parity (consistent behavior between evaluation and
    generated packages).

    When `warm_ast_cache` is True, each distinct derived `normalized_formula`
    in the built graph is stored on `DependencyGraph.preparsed_formulas` as an
    absolute-bound AST (`bind_axes` of `Node.formula_ast`). The mapping is
    keyed by absolute A1 text, not `NodeKey`. `FormulaEvaluator` evaluates
    per-node trees directly and seeds its string-keyed fallback cache from
    those bound ASTs, so first evaluation does not re-parse unless formulas
    change after extraction. Seeding is best-effort when distinct formulas
    exceed `FormulaEvaluator.ast_cache_maxsize` (oldest warmed entries may be
    evicted). `preparsed_formulas` is not stored in JSON graph caches; call
    `warm_preparsed_formulas` after cache load or formula mutation if you need
    the string-keyed overlay.

    Formula-shape overlay (`DependencyGraph.formula_shapes`) is opt-in
    acceleration for eval and codegen. Default remains
    `warm_formula_shapes=False`; parameterized shapes from GitHub #517 stay
    opt-in. `Node.formula_ast` is authoritative. Missing or dropped shapes
    fall back to AST, so correctness does not require the overlay to be warm.

    When `warm_formula_shapes` is True, the same parse pass interns punched AST
    skeletons on `DependencyGraph.formula_shapes`, keyed by `NodeKey`.
    `FormulaEvaluator` compiles each shape once at construction.
    `write_workbook` may emit Excel shared formulas for contiguous autofill runs.
    Package export (`CodeGenerator.generate_modules`) compiles per-node formula
    ASTs. The table is not JSON/pickle serialized. Compression and formula rewrite
    drop it (`None`). After those events, call `warm_formula_shapes(graph)` and
    assign the result; the graph does not auto-rewarm. Rewarming does not refresh
    `_shape_fns` on a live `FormulaEvaluator` -- construct a new one
    (GitHub #560).

    **Cost model**: constraint-based dynamic-ref expansion (`dynamic_refs` set,
    `use_cached_dynamic_refs=False`) skips `argument_subgraph_refs` and
    `expand_leaf_env_to_argument_env` when every INDEX/OFFSET selector can be
    bounded from static range geometry (`MATCH` over a rectangular lookup,
    `ROWS`/`COLUMNS`, literals) without cell types (issue #757).  Otherwise it
    expands only when some argument-subgraph ref is not yet in the shared
    cell-type cache.  The first formula that needs a given set of argument
    cells pays for expansion; later formulas whose argument refs are already
    typed skip the expand call and reuse the env (issue #528).  INDEX / OFFSET
    *target* inference is keyed by `FormulaShape.shape_key`, lookup bases, and
    the domains of that shape's cell parameters so row-wise copies over a fixed
    array share the inferred set when those domains match (issue #716).
    Distinct selector domains (different exact-MATCH pins) do not share a
    collapsed target set. Shifted arrays (distinct INDEX/OFFSET first-arg text,
    or a shifted lookup range) miss that cache and keep per-cell deps.
    `INDIRECT` and any `ROW(` / `COLUMN(` call stay per-cell.

    Provenance collection (`capture_dependency_provenance=True`) reads the
    per-cell `_dyn_cache` of inferred targets filled during extraction.
    That cache uses the same shape, lookup-base, and selector-domain key, so
    row-wise copies share inference only when those domains match (issue #716).
    Host A1 stays in the key for `INDIRECT` and any `ROW(` / `COLUMN(` call,
    where the shifted array, host position, or referenced address actually
    changes the target set.

    Top-level IF/IFS/CHOOSE/SWITCH provenance is accumulated during
    `extract_deps_with_guards` (the same walk that builds guards). Other
    formulas still use `collect_provenance_for_formula` for span-accurate
    direct-ref sites. Extraction and provenance share one
    `DynamicRefWalkContext` for argument-subgraph BFS and static ref parsing
    (issue #539). Callers doing iterative constraint-tuning workflows can
    leave `capture_dependency_provenance=False` (the default) to skip
    remaining provenance overhead.

    `formula_overrides` is an optional map of canonical node keys to formula
    text used instead of the workbook cell when that address is visited. The
    rest of the BFS still reads the workbook. Used by
    `DependencyGraph.replace_node_formula` to re-extract a cell whose in-memory
    formula has changed.

    `max_edges` sets a stored-edge budget (default `DEFAULT_MAX_EDGES`,
    5,000,000; pass `None` to disable). Because static range references are
    stored as compact range edges (`DependencyGraph.edge_count() ==
    direct_edge_count() + range_edge_count()`), each static range counts as 1
    stored edge rather than its expanded cell area. Before materializing edges,
    a lightweight static reachability pre-check counts stored edges without
    expanding ranges and aborts early with `EdgeBudgetExceededError` if that
    static lower bound exceeds `max_edges`. Dynamic references
    (`OFFSET`/`INDIRECT`/`INDEX`, including literal-argument forms) are masked
    in the pre-check so constrained dynamic refs never trigger false positives;
    a streaming guard inside the BFS loop enforces the exact rebuilt stored-edge
    budget (including dynamic-ref direct edges and respecting `max_depth` and
    `blank_ranges`) before adding overflowing edges to the graph.
    `EdgeBudgetExceededError` subclasses `ValueError` and reports both stored
    and expanded logical edge counts, top contributing sheets, formula/range
    patterns, top static range references, and actionable remediation guidance.
    """
    if not isinstance(workbook, (str, Path)):
        raise TypeError(
            "create_dependency_graph requires a path or path-like string for "
            f"`workbook`; got {type(workbook).__name__}. Pass a path so the "
            "builder can load formulas and cached values together via "
            "`keep_formula_cache=True` (or load formulas alone when "
            "`load_values=False`)."
        )
    if materialize_edges and targets is None:
        raise ValueError("`targets` is required when `materialize_edges=True`")
    if not materialize_edges:
        if capture_dependency_provenance:
            raise ValueError(
                "`capture_dependency_provenance=True` requires `materialize_edges=True`"
            )
        if not expand_ranges:
            raise ValueError("`expand_ranges=False` requires `materialize_edges=True`")
        if use_cached_dynamic_refs:
            raise ValueError("`use_cached_dynamic_refs=True` requires `materialize_edges=True`")
        if max_depth != _DEFAULT_MAX_DEPTH:
            raise ValueError("custom `max_depth` requires `materialize_edges=True`")
        if type_analysis_cache is not None:
            raise ValueError("`type_analysis_cache` requires `materialize_edges=True`")

    validate_max_edges(max_edges)
    blank_rects = normalize_blank_range_specs(blank_ranges)
    formula_override_map = (
        {normalize_key(k): v for k, v in formula_overrides.items()} if formula_overrides else {}
    )

    def load_wb(
        *,
        data_only: bool = False,
        keep_formula_cache: bool = False,
    ) -> fastpyxl.Workbook:
        path = Path(workbook)
        keep_vba = path.suffix.lower() == ".xlsm"
        return fastpyxl.load_workbook(
            path,
            data_only=data_only,
            keep_vba=keep_vba,
            keep_formula_cache=keep_formula_cache,
        )

    _t0 = time.perf_counter()
    # One parse supplies both formulas (`cell.value`) and Excel's last-calculated
    # cache (`cell.cached_value`) when values are requested.
    wb_formulas = load_wb(keep_formula_cache=load_values)
    _emit_trace(
        DynamicRefTraceEvent(
            kind="workbook-loaded",
            name="create_dependency_graph",
            elapsed_s=time.perf_counter() - _t0,
            detail={"keep_formula_cache": load_values},
        )
    )
    # Lazy fallback for resolve_cached_value when the initial load omitted caches
    # (`load_values=False`) but dynamic-ref resolution later needs them.
    wb_values: fastpyxl.Workbook | None = None

    # Compute workbook SHA-256 for persistent type-analysis cache
    _wb_sha256: str | None = None
    if type_analysis_cache is not None:
        with open(workbook, "rb") as _f:
            _wb_sha256 = hashlib.file_digest(_f, "sha256").hexdigest()

    sheet_order = list(wb_formulas.sheetnames)
    graph = DependencyGraph(sheet_order=sheet_order, edges_materialized=materialize_edges)
    sheet_bounds = _sheet_bounds_from_workbook(wb_formulas)
    for h in hooks or []:
        graph.register_hook(h)

    named_range_maps = build_named_range_map(wb_formulas)
    named_ranges = named_range_maps.cell_map
    named_range_ranges = named_range_maps.range_map
    normalizer = FormulaNormalizer(named_ranges, named_range_ranges)
    defined_names: set[str] = {str(name) for name in wb_formulas.defined_names}
    # Clear per-graph-build caches from previous invocations.
    clear_index_target_cache()

    # Per-graph cache: (normalized_formula, current_sheet, current_a1) -> targets.
    # Populated by extract_expr_deps (constraint path); consumed by collect_provenance_for_formula
    # to avoid re-running the expensive expand_leaf_env_to_argument_env call.
    _dyn_cache: dict[tuple[str, str, str], _DynamicRefTargets] = {}
    # Shape + INDEX/OFFSET lookup bases (issue #716): row-wise copies over a
    # fixed array share inferred targets without keying on host A1.
    _dyn_shape_cache: dict[tuple[object, ...], _DynamicRefTargets] = {}
    # Per-graph cache for the full dependency contribution of constraint-based
    # dynamic refs. Position-independent repeated formulas can share this before
    # rebuilding argument domains and rerunning INDEX/MATCH inference.
    _dyn_dep_cache: dict[_DynamicRefCacheKey, _DynamicRefDependencyCacheValue] = {}
    # Provenance depends on the rendered absolute formula, its sheet, and only
    # on the host cell when argument-less ROW()/COLUMN() makes evaluation
    # position-sensitive. Repeated absolute formulas can therefore reuse the
    # complete (and comparatively expensive) conditional provenance walk.
    _provenance_cache: dict[_DynamicRefCacheKey, dict[str, EdgeProvenance]] = {}
    # Shared cell-type cache for expand_leaf_env_to_argument_env: intermediate
    # formula cells inferred once are reused across BFS nodes, avoiding redundant
    # recursive domain inference when many dynamic-ref formulas share intermediates.
    _shared_cell_type_cache: dict[str, CellType] = CellTypeEnvDict()
    _dyn_stats = {
        "infer_calls": 0,
        "cache_hits": 0,
        "dep_cache_hits": 0,
        "env_cache_hits": 0,
        "arg_subgraph_hits": 0,
        "geometry_skips": 0,
    }

    # Worksheet caches: avoid repeated O(#sheets) __getitem__ scans on every BFS node.
    _ws_f_cache: dict[str, Worksheet] = {}
    _ws_v_cache: dict[str, Worksheet] = {}

    def _get_ws_f(sheet: str) -> Worksheet:
        ws = _ws_f_cache.get(sheet)
        if ws is None:
            ws = wb_formulas[sheet]
            _ws_f_cache[sheet] = ws
            max_row = getattr(ws, "max_row", None) or 1
            max_col = getattr(ws, "max_column", None) or 1
            if max_row < 1:
                max_row = 1
            if max_col < 1:
                max_col = 1
            sheet_bounds[sheet] = (max_row, max_col)
        return ws

    def _ensure_sheet_bounds(sheet: str) -> None:
        if sheet not in sheet_bounds:
            _get_ws_f(sheet)

    def _cell_value(sheet: str, a1: str) -> object:
        return _get_ws_f(sheet)[a1].value

    ref_walk = DynamicRefWalkContext(
        normalizer=normalizer,
        max_range_cells=max_range_cells,
        get_cell_value=_cell_value,
        sheet_names=wb_formulas.sheetnames,
        shared_cell_type_cache=_shared_cell_type_cache,
        stats=_dyn_stats,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        name_state=normalizer.name_state,
    )

    def _get_ws_v(sheet: str) -> Worksheet:
        # Only used for the lazy data_only fallback workbook.
        ws = _ws_v_cache.get(sheet)
        if ws is None:
            assert wb_values is not None
            ws = wb_values[sheet]
            _ws_v_cache[sheet] = ws
        return ws

    def _cached_value_from_formula_cell(cell: object) -> object | None:
        """Return Excel's cached result for a formula cell, else the cell value."""
        data_type = getattr(cell, "data_type", None)
        raw = getattr(cell, "value", None)
        is_formula = data_type == "f" or isinstance(raw, ArrayFormula)
        if is_formula:
            return getattr(cell, "cached_value", None)
        return raw

    def resolve_cached_value(sheet: str, a1: str) -> object | None:
        nonlocal wb_values
        if wb_formulas.keep_formula_cache:
            return _cached_value_from_formula_cell(_get_ws_f(sheet)[a1])
        if wb_values is None:
            wb_values = load_wb(data_only=True)
        return _get_ws_v(sheet)[a1].value

    _sheet_names_set = set(wb_formulas.sheetnames)

    def _is_formula_cell_addr(addr: str) -> bool:
        try:
            sh, cell_a1 = parse_address(addr)
        except ValueError:
            return False
        if sh not in _sheet_names_set:
            return False
        raw = _cell_value(sh, cell_a1)
        return isinstance(raw, ArrayFormula) or (isinstance(raw, str) and raw.startswith("="))

    lookup_index_resolver = LookupIndexResolver(
        get_cell_ast=ref_walk.cell_ast,
        is_formula_cell=_is_formula_cell_addr,
        dynamic_refs=dynamic_refs,
        use_cached_dynamic_refs=use_cached_dynamic_refs,
        resolve_cached_value=resolve_cached_value,
        ref_walk=ref_walk,
        normalizer=normalizer,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        max_range_cells=max_range_cells,
        type_analysis_cache=type_analysis_cache,
        workbook_sha256=_wb_sha256,
        blank_rects=blank_rects or None,
    )

    def _contains_volatile_function(formula_or_expr: str) -> bool:
        formula_text = formula_or_expr if formula_or_expr.startswith("=") else "=" + formula_or_expr
        upper_formula = formula_text.upper()
        if "RANDARRAY(" in upper_formula:
            return True
        return bool(_VOLATILE_DYNAMIC_REF_PATTERN.search(upper_formula))

    def _collect_refs_for_volatile_scan(formula_text: str, sheet_of_cell: str) -> set[str]:
        normalized = normalizer.normalize(
            formula_text if formula_text.startswith("=") else "=" + formula_text,
            sheet_of_cell,
        )
        normalized = mask_ref_only_function_calls(normalized)
        out: set[str] = set()
        for ref in parse_standalone_cell_refs(normalized):
            sh = ref.sheet if ref.sheet is not None else sheet_of_cell
            out.add(format_key(sh, f"{ref.column}{ref.row}"))
        for start, end, _span in parse_range_refs_with_spans(normalized):
            sh = start.sheet if start.sheet is not None else sheet_of_cell
            _ensure_sheet_bounds(sh)
            for dep_sheet, dep_a1 in expand_range_ref(
                start=start,
                end=end,
                default_sheet=sh,
                max_cells=max_range_cells,
                sheet_bounds=sheet_bounds,
            ):
                out.add(format_key(dep_sheet, dep_a1))
        return out

    def _call_has_volatile_dependency_chain(
        fn_name: str,
        inner_args: str,
        *,
        current_sheet: str,
    ) -> bool:
        args = _split_function_args(inner_args)
        if args is None:
            return False
        if fn_name == "OFFSET":
            relevant_args = args[1:]
        elif fn_name == "INDIRECT":
            relevant_args = args[:1]
        else:
            relevant_args = []

        to_visit: set[str] = set()
        visited: set[str] = set()
        for arg in relevant_args:
            expr = "=" + arg
            if _contains_volatile_function(expr):
                return True
            normalized = normalizer.normalize(expr, current_sheet)
            normalized = mask_ref_only_function_calls(normalized)
            for ref in parse_standalone_cell_refs(normalized):
                sh = ref.sheet if ref.sheet is not None else current_sheet
                to_visit.add(format_key(sh, f"{ref.column}{ref.row}"))

        while to_visit:
            addr = to_visit.pop()
            if addr in visited:
                continue
            visited.add(addr)
            sh, a1 = parse_address(addr)
            if sh not in wb_formulas.sheetnames:
                continue
            cell_val = _get_ws_f(sh)[a1].value
            if isinstance(cell_val, ArrayFormula):
                cell_val = cell_val.text or ""
                if cell_val and not cell_val.startswith("="):
                    cell_val = f"={cell_val}"
            if not isinstance(cell_val, str) or not cell_val.startswith("="):
                continue
            if _contains_volatile_function(cell_val):
                return True
            to_visit.update(_collect_refs_for_volatile_scan(cell_val, sh))
        return False

    def extract_deps_with_guards(
        formula: str,
        current_sheet: str,
        current_a1: str,
        *,
        array_formula: bool = False,
        formula_ast: AstNode | None = None,
        force_accumulate_prov: bool = False,
    ) -> tuple[list[tuple[str, str, GuardExpr | None]], dict[str, EdgeProvenance] | None]:
        if not formula.startswith("="):
            return [], {} if capture_dependency_provenance else None
        try:
            return _extract_deps_with_guards_inner(
                formula,
                current_sheet,
                current_a1,
                array_formula=array_formula,
                formula_ast=formula_ast,
                force_accumulate_prov=force_accumulate_prov,
            )
        except DynamicRefError:
            raise
        except ValueError as exc:
            raise ValueError(f"{current_sheet}!{current_a1}: {exc}") from exc

    def _extract_deps_with_guards_inner(
        formula: str,
        current_sheet: str,
        current_a1: str,
        *,
        array_formula: bool = False,
        formula_ast: AstNode | None = None,
        force_accumulate_prov: bool = False,
    ) -> tuple[list[tuple[str, str, GuardExpr | None]], dict[str, EdgeProvenance] | None]:
        prov_acc: dict[str, EdgeProvenance] = {}
        accumulate_extract_prov = capture_dependency_provenance and (
            force_accumulate_prov or _top_level_conditional_formula(formula)
        )

        def _note_prov(
            sheet: str,
            a1: str,
            cause: DependencyCause,
            span: tuple[int, int] | None = None,
        ) -> None:
            if not accumulate_extract_prov:
                return
            key = format_key(sheet, a1)
            new = (
                EdgeProvenance(causes=cause, direct_sites_normalized=(span,))
                if span is not None
                else EdgeProvenance(causes=cause)
            )
            prev = prov_acc.get(key)
            prov_acc[key] = prev.merge(new) if prev is not None else new

        def extract_expr_deps(
            expr: str,
            *,
            unmasked_for_lookup: str | None = None,
        ) -> list[tuple[str, str]]:
            """Extract dependencies from an expression fragment (no leading '=')."""
            f = "=" + expr if not expr.startswith("=") else expr
            deps: list[tuple[str, str]] = []

            masked = f

            # 0) Dynamic refs (OFFSET/INDIRECT/INDEX): cached, raise, or constraint-based.
            dyn_spans: list[tuple[int, int]] = []
            if use_cached_dynamic_refs:
                dyn_fn_at_span = {
                    sp: fn
                    for fn, _inner, sp in _find_function_calls_with_spans(f, _DYNAMIC_REF_FN_NAMES)
                }
                for start, end, span, arg_refs in parse_dynamic_range_refs_with_spans(
                    f,
                    current_sheet=current_sheet,
                    current_cell_a1=current_a1,
                    named_ranges=named_ranges,
                    named_range_ranges=named_range_ranges,
                    normalizer=normalizer,
                    value_resolver=resolve_cached_value,
                ):
                    dyn_spans.append(span)
                    sheet = start.sheet if start.sheet is not None else current_sheet
                    fn_at_span = dyn_fn_at_span.get(span)
                    cause_dyn = _dynamic_cause(fn_at_span) if fn_at_span is not None else None
                    for dep_sheet, dep_a1 in expand_range(
                        sheet=sheet,
                        start_col=start.column,
                        start_row=start.row,
                        end_col=end.column,
                        end_row=end.row,
                        max_cells=max_range_cells,
                    ):
                        deps.append((dep_sheet, dep_a1))
                        if cause_dyn is not None:
                            _note_prov(dep_sheet, dep_a1, cause_dyn)
                    for ref in arg_refs:
                        arg_sheet = ref.sheet if ref.sheet is not None else current_sheet
                        deps.append((arg_sheet, f"{ref.column}{ref.row}"))
                        if cause_dyn is not None:
                            _note_prov(arg_sheet, f"{ref.column}{ref.row}", cause_dyn)
            else:
                calls = _find_function_calls_with_spans(
                    f, frozenset({"OFFSET", "INDIRECT", "INDEX"})
                )
                if dynamic_refs is None:
                    static_dynamic_calls_by_span: dict[
                        tuple[int, int], tuple[CellRef, CellRef, list[CellRef]]
                    ] = {}
                    try:
                        static_calls = parse_dynamic_range_refs_with_spans(
                            f,
                            current_sheet=current_sheet,
                            current_cell_a1=current_a1,
                            named_ranges=named_ranges,
                            named_range_ranges=named_range_ranges,
                            normalizer=normalizer,
                            value_resolver=None,
                        )
                        static_dynamic_calls_by_span = {
                            span: (start, end, arg_refs)
                            for start, end, span, arg_refs in static_calls
                        }
                    except ValueError:
                        static_dynamic_calls_by_span = {}
                    # Filter out INDEX calls that only have literal args (no dynamic resolution needed).
                    dynamic_calls = []
                    saw_volatile_in_dynamic_ref_chain = False
                    for fn_name_check, inner_check, span_check in calls:
                        is_volatile_dynamic_call = False
                        if fn_name_check in {"OFFSET", "INDIRECT"}:
                            is_volatile_dynamic_call = _call_has_volatile_dependency_chain(
                                fn_name_check,
                                inner_check,
                                current_sheet=current_sheet,
                            )
                            if is_volatile_dynamic_call:
                                saw_volatile_in_dynamic_ref_chain = True
                        if fn_name_check == "INDEX":
                            # INDEX only needs dynamic resolution when row/col args are non-literal
                            idx_args = _split_function_args(inner_check)
                            if idx_args is not None and len(idx_args) >= 2:
                                has_non_literal = False
                                for j, idx_arg in enumerate(idx_args):
                                    if j == 0:
                                        continue  # skip array arg
                                    try:
                                        float(idx_arg.strip())
                                    except ValueError:
                                        has_non_literal = True
                                        break
                                if not has_non_literal:
                                    continue
                        if fn_name_check in {"OFFSET", "INDIRECT"}:
                            static_call = static_dynamic_calls_by_span.get(span_check)
                            if static_call is not None:
                                if is_volatile_dynamic_call:
                                    dynamic_calls.append((fn_name_check, inner_check, span_check))
                                    continue
                                start_ref, end_ref, arg_refs = static_call
                                dyn_spans.append(span_check)
                                call_sheet = (
                                    start_ref.sheet
                                    if start_ref.sheet is not None
                                    else current_sheet
                                )
                                cause_dyn = _dynamic_cause(fn_name_check)
                                for dep_sheet, dep_a1 in expand_range(
                                    sheet=call_sheet,
                                    start_col=start_ref.column,
                                    start_row=start_ref.row,
                                    end_col=end_ref.column,
                                    end_row=end_ref.row,
                                    max_cells=max_range_cells,
                                ):
                                    deps.append((dep_sheet, dep_a1))
                                    _note_prov(dep_sheet, dep_a1, cause_dyn)
                                for ref in arg_refs:
                                    arg_sheet = (
                                        ref.sheet if ref.sheet is not None else current_sheet
                                    )
                                    deps.append((arg_sheet, f"{ref.column}{ref.row}"))
                                    _note_prov(arg_sheet, f"{ref.column}{ref.row}", cause_dyn)
                                continue
                        dynamic_calls.append((fn_name_check, inner_check, span_check))
                    calls = dynamic_calls
                    if calls:
                        if saw_volatile_in_dynamic_ref_chain:
                            warnings.warn(
                                "Detected volatile function in OFFSET/INDIRECT dependency chain. "
                                "use_cached_dynamic_refs=True is still required for resolution, and "
                                "FormulaEvaluator.evaluate or CodeGenerator output may hit runtime errors "
                                "until volatile dynamic-ref support is fully implemented.",
                                UserWarning,
                                stacklevel=2,
                            )
                        cell_key = format_key(current_sheet, current_a1)
                        fn_names = sorted({fn for fn, _, _ in calls})
                        raise DynamicRefError(
                            f"Formula at {cell_key} contains {'/'.join(fn_names)} that require resolution. "
                            "Pass dynamic_refs=DynamicRefConfig.from_bindings(...) / "
                            "DynamicRefConfig.from_constraints(...) or set "
                            "use_cached_dynamic_refs=True."
                        )
                else:
                    bounds = GlobalWorkbookBounds(sheet=current_sheet)
                    if calls:
                        formula_for_infer = normalizer.normalize(
                            f if f.startswith("=") else "=" + f,
                            current_sheet,
                        )
                        _cell_cache_key = (formula_for_infer, current_sheet, current_a1)
                        _dyn_dep_cache_key = _dynamic_ref_cache_key(
                            formula_for_infer,
                            current_sheet,
                            current_a1,
                        )
                        _cached_dynamic_deps = _dyn_dep_cache.get(_dyn_dep_cache_key)
                        if _cached_dynamic_deps is not None:
                            cached_deps, cached_targets = _cached_dynamic_deps
                            deps.extend(cached_deps)
                            dyn_spans.extend(span for _, _, span in calls)
                            _dyn_cache[_cell_cache_key] = cached_targets
                            _dyn_stats["dep_cache_hits"] += 1
                            offset_targets, indirect_targets, index_targets = cached_targets
                            for addr in offset_targets:
                                sh, a1 = parse_address(addr)
                                _note_prov(sh, a1, DependencyCause.dynamic_offset)
                            for addr in indirect_targets:
                                sh, a1 = parse_address(addr)
                                _note_prov(sh, a1, DependencyCause.dynamic_indirect)
                            for addr in index_targets:
                                sh, a1 = parse_address(addr)
                                _note_prov(sh, a1, DependencyCause.dynamic_index)
                            target_keys = offset_targets | indirect_targets | index_targets
                            arg_causes = tuple(_dynamic_cause(fn) for fn, _inner, _span in calls)
                            for sh, a1 in cached_deps:
                                if format_key(sh, a1) in target_keys:
                                    continue
                                for cause in arg_causes:
                                    _note_prov(sh, a1, cause)
                            calls = []
                    argument_addrs: set[str] = set()
                    if calls:
                        _deps_start = len(deps)
                        for fn_name, inner, span in calls:
                            dyn_spans.append(span)
                            args = _split_function_args(inner)
                            if args is None:
                                continue
                            dyn_cause = _dynamic_cause(fn_name)
                            for i, arg in enumerate(args):
                                normalized = normalizer.normalize(
                                    "=" + arg,
                                    current_sheet,
                                )
                                # Variable args: always traverse to leaves for domain expansion.
                                # OFFSET base (i==0): only traverse when base is an expression (e.g. INDEX(...))
                                # INDEX: array arg (i==0) is not variable; row/col args (i>=1) are.
                                is_variable = (
                                    (fn_name == "OFFSET" and i >= 1)
                                    or (fn_name == "OFFSET" and i == 0 and "(" in normalized)
                                    or fn_name == "INDIRECT"
                                    or (fn_name == "INDEX" and i >= 1)
                                )
                                # INDEX array arg: do not add refs/ranges here — nested parens mean the
                                # array is an expression (OFFSET/INDEX/...) and still needs traversal.
                                # Static ranges are handled by infer_dynamic_index_targets (GH-156).
                                if fn_name == "INDEX" and i == 0 and "(" not in normalized:
                                    continue
                                value_expr = prepare_dynamic_selector_expr(
                                    normalized, current_sheet=current_sheet
                                )
                                for ref in parse_standalone_cell_refs(value_expr):
                                    sh = ref.sheet if ref.sheet is not None else current_sheet
                                    a1 = f"{ref.column}{ref.row}"
                                    deps.append((sh, a1))
                                    _note_prov(sh, a1, dyn_cause)
                                    if is_variable:
                                        argument_addrs.add(format_key(sh, a1))
                                if is_variable:
                                    for start, end, _span in parse_range_refs_with_spans(
                                        value_expr
                                    ):
                                        range_sheet = (
                                            start.sheet
                                            if start.sheet is not None
                                            else current_sheet
                                        )
                                        for dep_sheet, dep_a1 in expand_range(
                                            sheet=range_sheet,
                                            start_col=start.column,
                                            start_row=start.row,
                                            end_col=end.column,
                                            end_row=end.row,
                                            max_cells=max_range_cells,
                                        ):
                                            deps.append((dep_sheet, dep_a1))
                                            _note_prov(dep_sheet, dep_a1, dyn_cause)
                                            argument_addrs.add(format_key(dep_sheet, dep_a1))
                    if calls:
                        _col_letter, _current_row = fastpyxl.utils.cell.coordinate_from_string(
                            current_a1
                        )
                        _current_col = fastpyxl.utils.cell.column_index_from_string(_col_letter)
                        _cache_key = (formula_for_infer, current_sheet, current_a1)
                        _lookup_bases = _index_offset_lookup_bases(calls)
                        _has_indirect = any(fn == "INDIRECT" for fn, _inner, _span in calls)
                        _shape_key = _dynamic_shape_cache_key(
                            formula_for_infer,
                            current_sheet,
                            current_a1,
                            _lookup_bases,
                            has_indirect=_has_indirect,
                            formula_ast=formula_ast,
                            cell_type_env=dynamic_refs.cell_type_env,
                        )
                        if _cache_key in _dyn_cache:
                            offset_targets, indirect_targets, index_targets = _dyn_cache[_cache_key]
                            _dyn_stats["cache_hits"] += 1
                        elif _shape_key in _dyn_shape_cache:
                            offset_targets, indirect_targets, index_targets = _dyn_shape_cache[
                                _shape_key
                            ]
                            _dyn_cache[_cache_key] = (
                                offset_targets,
                                indirect_targets,
                                index_targets,
                            )
                            _dyn_stats["cache_hits"] += 1
                        else:
                            _dyn_stats["infer_calls"] += 1
                            skip_expand = dynamic_ref_selectors_boundable_without_expand(
                                formula_for_infer,
                                current_sheet=current_sheet,
                                limits=dynamic_refs.limits,
                                current_row=_current_row,
                                current_col=_current_col,
                            )
                            if skip_expand:
                                _dyn_stats["geometry_skips"] += 1
                                _emit_trace(
                                    DynamicRefTraceEvent(
                                        kind="expand-env-skipped",
                                        name="dynamic_ref_selectors_boundable_without_expand",
                                        detail={
                                            "reason": "static-geometry",
                                            "formula": formula_for_infer,
                                            "current_sheet": current_sheet,
                                        },
                                    )
                                )
                                expanded_env = dynamic_refs.cell_type_env
                            else:
                                all_refs, leaves = ref_walk.argument_subgraph_refs(argument_addrs)
                                missing_leaves = leaves_missing_cell_type_constraints(
                                    leaves, dynamic_refs.cell_type_env
                                )
                                if blank_rects:
                                    missing_leaves = {
                                        a
                                        for a in missing_leaves
                                        if not address_in_blank_ranges(a, blank_rects)
                                    }
                                if missing_leaves:
                                    cell_key = format_key(current_sheet, current_a1)
                                    formatted_missing = _format_missing_leaves(missing_leaves)
                                    raise DynamicRefError(
                                        f"Formula at {cell_key} contains OFFSET, INDIRECT, or INDEX; "
                                        "the following leaf "
                                        f"cells that feed them have no constraint: {formatted_missing}. "
                                        "Add constraints only for leaf (non-formula) cells."
                                    )
                                if all_refs and all(
                                    addr in _shared_cell_type_cache for addr in all_refs
                                ):
                                    expanded_env = _shared_cell_type_cache
                                    _dyn_stats["env_cache_hits"] += 1
                                else:
                                    expanded_env = expand_leaf_env_to_argument_env(
                                        all_refs,
                                        ref_walk.cell_formula,
                                        ref_walk.refs_in_formula_without_dynamic,
                                        dynamic_refs.cell_type_env,
                                        dynamic_refs.limits,
                                        named_ranges=named_ranges,
                                        named_range_ranges=named_range_ranges,
                                        max_range_cells=max_range_cells,
                                        shared_cell_type_cache=_shared_cell_type_cache,
                                        type_analysis_cache=type_analysis_cache,
                                        workbook_sha256=_wb_sha256,
                                        get_cell_ast=ref_walk.cell_ast,
                                        blank_rects=blank_rects or None,
                                    )
                            try:
                                offset_targets = infer_dynamic_offset_targets(
                                    formula_for_infer,
                                    current_sheet=current_sheet,
                                    cell_type_env=expanded_env,
                                    limits=dynamic_refs.limits,
                                    bounds=bounds,
                                    named_ranges=named_ranges,
                                    named_range_ranges=named_range_ranges,
                                    current_row=_current_row,
                                    current_col=_current_col,
                                    blank_rects=blank_rects or None,
                                )
                                indirect_targets = infer_dynamic_indirect_targets(
                                    formula_for_infer,
                                    current_sheet=current_sheet,
                                    cell_type_env=expanded_env,
                                    limits=dynamic_refs.limits,
                                    bounds=bounds,
                                    named_ranges=named_ranges,
                                    named_range_ranges=named_range_ranges,
                                )
                                index_targets = infer_dynamic_index_targets(
                                    formula_for_infer,
                                    current_sheet=current_sheet,
                                    cell_type_env=expanded_env,
                                    limits=dynamic_refs.limits,
                                    bounds=bounds,
                                    named_ranges=named_ranges,
                                    named_range_ranges=named_range_ranges,
                                    current_row=_current_row,
                                    current_col=_current_col,
                                    blank_rects=blank_rects or None,
                                )
                            except DynamicRefError as exc:
                                cell_key = format_key(current_sheet, current_a1)
                                raise DynamicRefError(
                                    f"{exc} (while analyzing dynamic OFFSET/INDIRECT/INDEX for {cell_key}; "
                                    f"normalized formula {formula_for_infer!r})"
                                ) from exc
                            targets = (
                                offset_targets,
                                indirect_targets,
                                index_targets,
                            )
                            _dyn_cache[_cache_key] = targets
                            _dyn_shape_cache[_shape_key] = targets
                        for addr in offset_targets | indirect_targets | index_targets:
                            sh, a1 = parse_address(addr)
                            deps.append((sh, a1))
                        for addr in offset_targets:
                            sh, a1 = parse_address(addr)
                            _note_prov(sh, a1, DependencyCause.dynamic_offset)
                        for addr in indirect_targets:
                            sh, a1 = parse_address(addr)
                            _note_prov(sh, a1, DependencyCause.dynamic_indirect)
                        for addr in index_targets:
                            sh, a1 = parse_address(addr)
                            _note_prov(sh, a1, DependencyCause.dynamic_index)
                        _dyn_dep_cache[_dyn_dep_cache_key] = (
                            deps[_deps_start:],
                            (offset_targets, indirect_targets, index_targets),
                        )
            masked = mask_spans(masked, dyn_spans)
            masked = mask_ref_only_function_calls(masked)
            masked = mask_string_literals(masked)

            # Expand ranges when requested, then always parse standalone cells
            # (range spans masked) so bare endpoints in single-prefix forms are
            # never attributed to the formula's local sheet.
            if expand_ranges:
                resized_criteria = criteria_resized_ranges(
                    masked,
                    current_sheet=current_sheet,
                    sheet_bounds=sheet_bounds,
                    ensure_sheet_bounds=_ensure_sheet_bounds,
                    named_ranges=named_ranges,
                    named_range_ranges=named_range_ranges,
                )
                if resized_criteria:
                    masked = mask_spans(masked, [span for span, _rng in resized_criteria])
                    for _span, eff_rng in resized_criteria:
                        for dep_sheet, dep_a1 in expand_range(
                            sheet=eff_rng.sheet,
                            start_col=fastpyxl.utils.cell.get_column_letter(eff_rng.start_col),
                            start_row=eff_rng.start_row,
                            end_col=fastpyxl.utils.cell.get_column_letter(eff_rng.end_col),
                            end_row=eff_rng.end_row,
                            max_cells=max_range_cells,
                        ):
                            deps.append((dep_sheet, dep_a1))
                            _note_prov(dep_sheet, dep_a1, DependencyCause.static_range)
                lookup_base = (
                    (
                        "=" + unmasked_for_lookup
                        if not unmasked_for_lookup.startswith("=")
                        else unmasked_for_lookup
                    )
                    if unmasked_for_lookup is not None
                    else f
                )
                lookup_source = mask_spans(lookup_base, dyn_spans)
                lookup_tables = lookup_index_resolver.resolve_table_arg_spans(
                    lookup_source,
                    current_sheet=current_sheet,
                    current_a1=current_a1,
                )
                for start, end, span in parse_range_refs_with_spans(masked):
                    sheet = start.sheet if start.sheet is not None else current_sheet
                    _ensure_sheet_bounds(sheet)
                    lookup = lookup_tables.get(span)
                    if lookup is not None:
                        # Narrow H/VLOOKUP table geometry before expanding cells (#1027, #1171).
                        range_cells = expand_lookup_table_range_ref(
                            start=start,
                            end=end,
                            default_sheet=sheet,
                            fn=lookup[0],
                            indices=lookup[1],
                            max_cells=max_range_cells,
                            sheet_bounds=sheet_bounds,
                        )
                    else:
                        range_cells = expand_range_ref(
                            start=start,
                            end=end,
                            default_sheet=sheet,
                            max_cells=max_range_cells,
                            sheet_bounds=sheet_bounds,
                        )
                    for dep_sheet, dep_a1 in range_cells:
                        deps.append((dep_sheet, dep_a1))
                        _note_prov(dep_sheet, dep_a1, DependencyCause.static_range)

            if accumulate_extract_prov:
                for ref, span in parse_standalone_cell_refs_with_spans(masked):
                    sh = ref.sheet if ref.sheet is not None else current_sheet
                    a1 = f"{ref.column}{ref.row}"
                    deps.append((sh, a1))
                    _note_prov(sh, a1, DependencyCause.direct_ref, span)
            else:
                for ref in parse_standalone_cell_refs(masked):
                    sh = ref.sheet if ref.sheet is not None else current_sheet
                    deps.append((sh, f"{ref.column}{ref.row}"))

            # 3) Named ranges
            for m in DEFINED_NAME_TOKEN_RE.finditer(masked):
                token = m.group("name")
                if token is None:
                    continue
                resolved = named_ranges.get(token)
                if resolved is not None:
                    deps.append(resolved)
                    _note_prov(resolved[0], resolved[1], DependencyCause.direct_ref, m.span())
                    continue
                resolved_range = named_range_ranges.get(token)
                if resolved_range is not None:
                    if expand_ranges:
                        sheet, start_a1, end_a1 = resolved_range
                        start_col, start_row = fastpyxl.utils.cell.coordinate_from_string(start_a1)
                        end_col, end_row = fastpyxl.utils.cell.coordinate_from_string(end_a1)
                        for dep_sheet, dep_a1 in expand_range(
                            sheet=sheet,
                            start_col=start_col,
                            start_row=int(start_row),
                            end_col=end_col,
                            end_row=int(end_row),
                            max_cells=max_range_cells,
                        ):
                            deps.append((dep_sheet, dep_a1))
                            _note_prov(dep_sheet, dep_a1, DependencyCause.static_range)
                    continue
                if token in defined_names:
                    raise ValueError(f"Unsupported defined name referenced in formula: {token}")

            # Deduplicate while preserving order
            seen: set[tuple[str, str]] = set()
            out: list[tuple[str, str]] = []
            for d in deps:
                if d in seen:
                    continue
                seen.add(d)
                out.append(d)
            # Intermediate fragment order is not observable; `_sorted_guard_deps`
            # sorts once when emitting the formula's dependency list.
            return out

        def extract_array_if_deps(f: str) -> dict[tuple[str, str], GuardExpr | None] | None:
            """Extract per-element deps for an array-context `IF`, else `None`.

            In array context Excel evaluates `IF` element-wise over its range
            arguments, so element `i` of a value range can change the result
            only under element `i` of the condition. The condition is parsed
            once into a template (`RangeRef` placeholders) and instantiated
            per element; branch cells that are not element-aligned with the
            condition — differently shaped ranges, scalars, ranges under an
            aggregate — stay unconditional.

            This is influence, not load: Excel still names the whole value
            range as a precedent. See the note on `_ARRAY_CONSUMING_FN_NAMES`.

            Returns `None` when the form is not an array-context `IF` (no
            parseable range-typed condition), leaving the scalar handling below
            to run unchanged.
            """
            args = split_top_level_function(f, "IF")
            if args is None or len(args) not in (2, 3) or not args[0] or not args[1]:
                return None
            cond_s = args[0]
            template = parse_guard_expr(
                cond_s,
                current_sheet=current_sheet,
                named_ranges=named_ranges,
                allow_ranges=True,
            )
            if template is None:
                return None
            shape = guard_range_shape(template)
            if shape is None:
                return None

            out: dict[tuple[str, str], GuardExpr | None] = {}
            # The whole condition range is read to build the boolean array.
            for sh, a1 in extract_expr_deps(cond_s):
                _merge_guarded_dep(out, (sh, a1), None)

            def add_array_branch(branch_expr: str, *, negated: bool) -> None:
                if not branch_expr:
                    return
                aligned = element_aligned_range_cells(
                    branch_expr,
                    current_sheet=current_sheet,
                    shape=shape,
                    max_cells=max_range_cells,
                )
                for key, inner_guard in extract_expr_deps_guarded(
                    branch_expr, array_context=True
                ).items():
                    offset = aligned.get(key)
                    element_guard: GuardExpr | None = None
                    if offset is not None:
                        element_guard = instantiate_element_guard(
                            template, row_offset=offset[0], col_offset=offset[1]
                        )
                        if element_guard is not None and negated:
                            element_guard = Not(element_guard)
                    _merge_guarded_dep(out, key, _conjoin_guards(element_guard, inner_guard))

            add_array_branch(args[1], negated=False)
            if len(args) == 3:
                add_array_branch(args[2], negated=True)
            return out

        def extract_expr_deps_guarded(
            expr: str, *, array_context: bool = False
        ) -> dict[tuple[str, str], GuardExpr | None]:
            """Extract guarded deps from an expression, recursing into conditionals.

            Deps of a branch that is itself a conditional carry the conjunction of
            the enclosing branch guard and their own (inner) guard. Conditionals
            embedded inside a larger expression (arithmetic, aggregates, etc.) are
            scanned the same way; surrounding refs stay unconditional. A dep
            reachable through several branches gets the disjunction of its
            per-branch guards (`None` — unconditional/opaque — always wins).

            Args:
                expr: Expression text, with or without a leading `=`.
                array_context: Whether Excel evaluates `expr` element-wise (a CSE
                    array formula, or nesting inside an array-consuming call), in
                    which case a range-typed `IF` condition yields per-element
                    guards instead of one guard for the whole range.
            """
            f = expr if expr.startswith("=") else "=" + expr
            out: dict[tuple[str, str], GuardExpr | None] = {}

            def add_branch(branch_expr: str, branch_guard: GuardExpr | None) -> None:
                for key, inner_guard in extract_expr_deps_guarded(
                    branch_expr, array_context=array_context
                ).items():
                    _merge_guarded_dep(out, key, _conjoin_guards(branch_guard, inner_guard))

            # 0) Array-context IF(range_condition, ...): per-element guards.
            if array_context:
                array_out = extract_array_if_deps(f)
                if array_out is not None:
                    return array_out

            # 1) IF(cond, then, else)
            if_parts = split_top_level_if(f)
            if if_parts is not None:
                cond_s, then_s, else_s = if_parts
                cond_guard = parse_guard_expr(
                    cond_s, current_sheet=current_sheet, named_ranges=named_ranges
                )
                for sh, a1 in extract_expr_deps(cond_s):
                    _merge_guarded_dep(out, (sh, a1), None)

                # If the condition can't be parsed, branch deps are still conditional,
                # but opaque.
                add_branch(then_s, cond_guard)
                if else_s:
                    add_branch(else_s, None if cond_guard is None else Not(cond_guard))
                return out

            # 2) IFS(cond1, value1, cond2, value2, ..., [default])
            ifs_args = split_top_level_ifs(f)
            if ifs_args is not None:
                conditions: list[str] = []
                values: list[str] = []
                ifs_default: str | None = None
                if len(ifs_args) >= 2:
                    pairs = ifs_args
                    if len(pairs) % 2 == 1:
                        ifs_default = pairs[-1]
                        pairs = pairs[:-1]
                    for i in range(0, len(pairs), 2):
                        conditions.append(pairs[i])
                        values.append(pairs[i + 1])

                # All condition expressions may be evaluated (sequentially), so include
                # deps from all conditions as unconditional to avoid missing required
                # inputs.
                for c in conditions:
                    for sh, a1 in extract_expr_deps(c):
                        _merge_guarded_dep(out, (sh, a1), None)

                prev_negations: list[GuardExpr] = []
                for cond_s, val_s in zip(conditions, values, strict=False):
                    cond_guard = parse_guard_expr(
                        cond_s, current_sheet=current_sheet, named_ranges=named_ranges
                    )
                    # Build sequential guard: cond_i AND NOT(cond_1) AND ... NOT(cond_{i-1})
                    g: GuardExpr | None
                    if cond_guard is None:
                        g = None
                    else:
                        ops: list[GuardExpr] = [cond_guard, *prev_negations]
                        g = ops[0] if len(ops) == 1 else And(tuple(ops))
                        prev_negations.append(Not(cond_guard))
                    add_branch(val_s, g)

                if ifs_default is not None:
                    add_branch(ifs_default, _sequential_default_guard(prev_negations))
                return out

            # 3) CHOOSE(index, value1, value2, ...)
            choose_args = split_top_level_choose(f)
            if choose_args is not None and len(choose_args) >= 2:
                index_s = choose_args[0]
                index_expr = parse_guard_expr(
                    index_s, current_sheet=current_sheet, named_ranges=named_ranges
                )
                for sh, a1 in extract_expr_deps(index_s):
                    _merge_guarded_dep(out, (sh, a1), None)

                index_env = dynamic_refs.cell_type_env if dynamic_refs is not None else None
                for i, choice_s in enumerate(choose_args[1:], start=1):
                    guard: GuardExpr | None = None
                    if index_expr is not None:
                        guard = _choose_branch_guard(index_expr, i, index_env)
                    add_branch(choice_s, guard)
                return out

            # 4) SWITCH(expr, value1, result1, ..., [default])
            switch_args = split_top_level_switch(f)
            if switch_args is not None and len(switch_args) >= 3:
                expr_s = switch_args[0]
                expr_ge = parse_guard_expr(
                    expr_s, current_sheet=current_sheet, named_ranges=named_ranges
                )
                for sh, a1 in extract_expr_deps(expr_s):
                    _merge_guarded_dep(out, (sh, a1), None)

                switch_pairs = switch_args[1:]
                switch_default: str | None = None
                if len(switch_pairs) % 2 == 1:
                    switch_default = switch_pairs[-1]
                    switch_pairs = switch_pairs[:-1]

                match_negations: list[GuardExpr] = []
                for i in range(0, len(switch_pairs), 2):
                    val_s = switch_pairs[i]
                    res_s = switch_pairs[i + 1]
                    for sh, a1 in extract_expr_deps(val_s):
                        _merge_guarded_dep(out, (sh, a1), None)
                    val_ge = parse_guard_expr(
                        val_s, current_sheet=current_sheet, named_ranges=named_ranges
                    )
                    match: GuardExpr | None = None
                    if expr_ge is not None and val_ge is not None:
                        match = Compare(left=expr_ge, op="=", right=val_ge)

                    case_guard: GuardExpr | None = None
                    if match is not None:
                        ops2: list[GuardExpr] = [match, *match_negations]
                        case_guard = ops2[0] if len(ops2) == 1 else And(tuple(ops2))
                        match_negations.append(Not(match))
                    add_branch(res_s, case_guard)

                if switch_default is not None:
                    add_branch(switch_default, _sequential_default_guard(match_negations))
                return out

            # 5) Conditionals embedded in a larger expression (e.g. `1+IF(...)`,
            # `SUM(IF(...),E1)`). Recurse into each outermost call for guarded
            # deps, then treat remaining surrounding refs as unconditional.
            embedded_spans = _outermost_embedded_conditional_spans(f)
            if embedded_spans:
                array_spans = _spans_in_array_context(f)
                for span in embedded_spans:
                    start, end = span
                    nested_array_context = array_context or any(
                        _span_contains(outer, span) for outer in array_spans
                    )
                    for key, guard in extract_expr_deps_guarded(
                        f[start:end], array_context=nested_array_context
                    ).items():
                        _merge_guarded_dep(out, key, guard)
                for sh, a1 in extract_expr_deps(
                    mask_spans(f, embedded_spans),
                    unmasked_for_lookup=f,
                ):
                    _merge_guarded_dep(out, (sh, a1), None)
                return out

            for sh, a1 in extract_expr_deps(f):
                _merge_guarded_dep(out, (sh, a1), None)
            return out

        guarded = _sorted_guard_deps(
            extract_expr_deps_guarded(formula, array_context=array_formula),
            sheet_order=sheet_order,
        )
        if not capture_dependency_provenance:
            return guarded, None
        if _top_level_conditional_formula(formula):
            return guarded, {
                key: EdgeProvenance(causes=prov.causes) for key, prov in prov_acc.items()
            }
        return guarded, prov_acc

    visited: set[str] = set()
    enqueued: set[str] = set()
    visited_ranges: set[RangeKey] = set()
    q: deque[tuple[str, str, int]] = deque()
    wb_sheetname_set = set(wb_formulas.sheetnames)
    target_roots: list[tuple[str, str]] = (
        _expand_targets_to_roots(
            targets,
            sheetnames=list(wb_formulas.sheetnames),
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            max_range_cells=max_range_cells,
        )
        if targets is not None
        else []
    )
    target_root_keys = {format_key(sh, a1) for sh, a1 in target_roots}
    materialized_or_queued: set[str] = set()
    if materialize_edges:
        for sh, a1 in target_roots:
            root_key = format_key(sh, a1)
            if root_key not in enqueued:
                enqueued.add(root_key)
                q.append((sh, a1, 0))
            if max_depth >= 0 and sh in wb_sheetname_set:
                if blank_rects:
                    t_col_s, t_row_i = fastpyxl.utils.cell.coordinate_from_string(a1)
                    t_col_i = fastpyxl.utils.cell.column_index_from_string(t_col_s)
                    if cell_in_blank_ranges(sh, int(t_row_i), t_col_i, blank_rects):
                        continue
                materialized_or_queued.add(root_key)

    blank_rects_by_sheet: dict[str, list[tuple[int, int, int, int]]] = {}
    if blank_rects:
        for br_sheet, br_r1, br_c1, br_r2, br_c2 in blank_rects:
            blank_rects_by_sheet.setdefault(br_sheet, []).append((br_r1, br_c1, br_r2, br_c2))

    def _enqueue_cell(dep_sheet: str, dep_a1: str, dep_key: str, next_depth: int) -> None:
        if next_depth > max_depth or dep_key in enqueued:
            return
        if dep_sheet not in wb_sheetname_set:
            return
        enqueued.add(dep_key)
        materialized_or_queued.add(dep_key)
        q.append((dep_sheet, dep_a1, next_depth))

    def _enqueue_range(rk: RangeKey, rect: ExcelRange, next_depth: int) -> None:
        if rk in visited_ranges:
            return
        visited_ranges.add(rk)
        if next_depth > max_depth or rect.sheet not in wb_sheetname_set:
            return
        rect_sheet = rect.sheet
        for rr in range(rect.start_row, rect.end_row + 1):
            for cc in range(rect.start_col, rect.end_col + 1):
                if blank_rects and cell_in_blank_ranges(rect_sheet, rr, cc, blank_rects):
                    continue
                member_key = _format_canonical_cell(rect_sheet, rr, cc)
                if member_key not in enqueued:
                    enqueued.add(member_key)
                    materialized_or_queued.add(member_key)
                    q.append((rect_sheet, f"{_col_letter(cc)}{rr}", next_depth))

    def _range_frontier_members(rect: ExcelRange) -> set[str]:
        """Return cells of `rect` already in `materialized_or_queued` (for `depth >= max_depth`)."""
        found: set[str] = set()
        rect_sheet = rect.sheet
        area = (rect.end_row - rect.start_row + 1) * (rect.end_col - rect.start_col + 1)
        if len(materialized_or_queued) < area:
            for cand in materialized_or_queued:
                c_sheet, c_a1 = parse_address(cand)
                if c_sheet != rect_sheet:
                    continue
                c_col_s, c_row = fastpyxl.utils.cell.coordinate_from_string(c_a1)
                c_row_i = int(c_row)
                if not (rect.start_row <= c_row_i <= rect.end_row):
                    continue
                c_col_i = fastpyxl.utils.cell.column_index_from_string(c_col_s)
                if rect.start_col <= c_col_i <= rect.end_col:
                    found.add(cand)
        else:
            for rr in range(rect.start_row, rect.end_row + 1):
                for cc in range(rect.start_col, rect.end_col + 1):
                    mk = _format_canonical_cell(rect_sheet, rr, cc)
                    if mk in materialized_or_queued:
                        found.add(mk)
        return found

    def _direct_survives(dep_sheet: str, dep_a1: str, dep_key: str, *, at_frontier: bool) -> bool:
        if dep_sheet not in wb_sheetname_set:
            return False
        if blank_rects:
            d_col_s, d_row_i = fastpyxl.utils.cell.coordinate_from_string(dep_a1)
            d_col_i = fastpyxl.utils.cell.column_index_from_string(d_col_s)
            if cell_in_blank_ranges(dep_sheet, int(d_row_i), d_col_i, blank_rects):
                return False
        return not (at_frontier and dep_key not in materialized_or_queued)

    def _count_surviving_logical_edges(
        surviving_direct_keys: list[str],
        surviving_ranges: list[tuple[RangeKey, ExcelRange]],
        *,
        at_frontier: bool,
    ) -> int:
        """Count unique surviving logical cell edges without expanding ranges below `max_depth`."""
        if not surviving_ranges:
            return len(set(surviving_direct_keys))
        if at_frontier:
            cells: set[str] = set(surviving_direct_keys)
            for _rk, rect in surviving_ranges:
                cells.update(_range_frontier_members(rect))
            return len(cells)
        rects_by_sheet: dict[str, list[tuple[int, int, int, int]]] = {}
        for _rk, rect in surviving_ranges:
            rects_by_sheet.setdefault(rect.sheet, []).append(
                (rect.start_row, rect.start_col, rect.end_row, rect.end_col)
            )
        direct_other_sheets: set[str] = set()
        for dk in surviving_direct_keys:
            d_sheet, d_a1 = parse_address(dk)
            if d_sheet in rects_by_sheet:
                d_col_s, d_row = fastpyxl.utils.cell.coordinate_from_string(d_a1)
                d_col_i = fastpyxl.utils.cell.column_index_from_string(d_col_s)
                d_row_i = int(d_row)
                rects_by_sheet[d_sheet].append((d_row_i, d_col_i, d_row_i, d_col_i))
            else:
                direct_other_sheets.add(dk)
        total = len(direct_other_sheets)
        for sh, s_rects in rects_by_sheet.items():
            area = _rects_union_area(s_rects)
            sh_blanks = blank_rects_by_sheet.get(sh)
            if sh_blanks:
                clipped = _clip_rects_against_blanks(s_rects, sh_blanks)
                if clipped:
                    area -= _rects_union_area(clipped)
            total += area
        return total

    include_literal_index_as_static = not (dynamic_refs is not None and not use_cached_dynamic_refs)

    def _active_dynamic_calls(tpl: ShapePrecedentTemplate) -> tuple[DynamicCallTemplate, ...]:
        return collect_active_dynamic_calls(
            tpl,
            include_literal_index_as_static=include_literal_index_as_static,
            include_dynamic_index_as_static=use_cached_dynamic_refs,
        )

    _bfs_t0 = time.perf_counter()
    _bfs_count = 0
    _bfs_next_log = 5000
    _direct_edges_added = 0
    _range_edges_added = 0
    frontier_range_nodes: set[str] = set()
    formula_ast_intern: dict[AstNode, AstNode] = {}
    ast_has_deps_cache: dict[AstNode, bool] = {}
    _shape_tpl_cache: dict[tuple[int, str, bool], ShapePrecedentTemplate] = {}
    choose_env = dynamic_refs.cell_type_env if dynamic_refs is not None else None
    range_prov_singleton = STATIC_RANGE_PROVENANCE if capture_dependency_provenance else None

    def _build_node_from_cell(
        sheet: str,
        col: str,
        row_i: int,
        key: str,
        cell: object,
        *,
        need_extraction_formula: bool,
    ) -> tuple[Node, bool, bool, str | None, AstNode | None, str | None]:
        override = formula_override_map.get(key)
        if override is not None:
            raw: object = override
            is_array_formula = False
            array_formula_ref = None
        else:
            raw = getattr(cell, "value", None)
            # CSE array formulas are evaluated element-wise, which is one of the
            # array contexts that make range-typed `IF` conditions per-element.
            is_array_formula = isinstance(raw, ArrayFormula)
            array_formula_ref = None
            if is_array_formula:
                assert isinstance(raw, ArrayFormula)
                observed_ref = raw.ref
                array_formula_ref = observed_ref if observed_ref else None
                raw = raw.text or ""
                if raw and not raw.startswith("="):
                    raw = f"={raw}"
        is_formula = isinstance(raw, str) and raw.startswith("=")

        extraction_formula: str | None = None
        formula_str: str | None = None
        if is_formula:
            formula_str = str(raw)
            formula = formula_str if store_raw_formula else None
            value = _cached_value_from_formula_cell(cell) if load_values else None
            is_leaf = False
            formula_ast = parse_preserving_axes_optional(
                formula_str,
                anchor=CellKey(key),
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
                name_state=normalizer.name_state,
            )
            if formula_ast is not None:
                formula_ast = intern_formula_ast(formula_ast, formula_ast_intern)
                if materialize_edges:
                    ref_walk.store_cell_ast(key, formula_ast)
                    if need_extraction_formula:
                        extraction_formula = render_formula(
                            formula_ast,
                            anchor=CellKey(key),
                            style=FormulaStyle.A1_ABSOLUTE,
                        )
                else:
                    has_deps = ast_has_deps_cache.get(formula_ast)
                    if has_deps is None:
                        has_deps = _ast_has_cell_dependencies(formula_ast)
                        ast_has_deps_cache[formula_ast] = has_deps
                    is_leaf = not has_deps
                node_normalized: str | None = None
            else:
                extraction_formula = normalizer.normalize(formula_str, sheet)
                node_normalized = extraction_formula
        else:
            formula = None
            node_normalized = None
            value = raw
            is_leaf = True
            formula_ast = None

        node = Node(
            sheet=sheet,
            column=col,
            row=row_i,
            formula=formula,
            normalized_formula=node_normalized,
            value=value,
            is_leaf=is_leaf,
            is_target=key in target_root_keys,
            formula_ast=formula_ast,
            is_array_formula=is_array_formula,
            array_formula_ref=array_formula_ref,
        )
        return node, is_formula, is_array_formula, extraction_formula, formula_ast, formula_str

    try:
        if not materialize_edges:
            if formula_override_map:
                for override_key in formula_override_map:
                    sh, _a1 = parse_address(override_key)
                    if sh not in wb_sheetname_set:
                        raise ValueError(f"Sheet not found in formula_overrides: {sh}")

            col_letters: dict[int, str] = {}
            for ws in wb_formulas.worksheets:
                sheet = ws.title
                sheet_prefix = f"{quote_sheet_if_needed(sheet)}!"
                # Walk the sparse cell dict directly: fastpyxl's `iter_rows`
                # allocates dense empty cells across `max_row * max_column`.
                for (row_i, col_idx), cell in sorted(ws._cells.items()):
                    if blank_rects and cell_in_blank_ranges(sheet, row_i, col_idx, blank_rects):
                        continue
                    col = col_letters.get(col_idx)
                    if col is None:
                        col = fastpyxl.utils.cell.get_column_letter(col_idx)
                        col_letters[col_idx] = col
                    key = f"{sheet_prefix}{col}{row_i}"
                    if (
                        cell.value is None
                        and key not in formula_override_map
                        and key not in target_root_keys
                    ):
                        continue
                    node, _is_f, _is_arr, _ext_f, _ast, _f_str = _build_node_from_cell(
                        sheet,
                        col,
                        row_i,
                        key,
                        cell,
                        need_extraction_formula=False,
                    )
                    graph.add_node(node)

            for sh, a1 in target_roots:
                key = format_key(sh, a1)
                if key in graph._nodes:
                    continue
                col_str, row_num = fastpyxl.utils.cell.coordinate_from_string(a1)
                col_idx = fastpyxl.utils.cell.column_index_from_string(col_str)
                if blank_rects and cell_in_blank_ranges(sh, int(row_num), col_idx, blank_rects):
                    continue
                cell = _get_ws_f(sh)[a1]
                node, _is_f, _is_arr, _ext_f, _ast, _f_str = _build_node_from_cell(
                    sh,
                    col_str,
                    int(row_num),
                    key,
                    cell,
                    need_extraction_formula=False,
                )
                graph.add_node(node)

            if formula_override_map:
                for override_key in formula_override_map:
                    if override_key in graph._nodes:
                        continue
                    sh, a1 = parse_address(override_key)
                    col_str, row_num = fastpyxl.utils.cell.coordinate_from_string(a1)
                    col_idx = fastpyxl.utils.cell.column_index_from_string(col_str)
                    if blank_rects and cell_in_blank_ranges(sh, int(row_num), col_idx, blank_rects):
                        continue
                    cell = _get_ws_f(sh)[a1]
                    node, _is_f, _is_arr, _ext_f, _ast, _f_str = _build_node_from_cell(
                        sh,
                        col_str,
                        int(row_num),
                        override_key,
                        cell,
                        need_extraction_formula=False,
                    )
                    graph.add_node(node)
        else:
            if max_edges is not None:
                precheck = estimate_static_edges_from_workbook(
                    wb_formulas,
                    target_roots,
                    normalizer=normalizer,
                    named_ranges=named_ranges,
                    named_range_ranges=named_range_ranges,
                    sheet_bounds=sheet_bounds,
                    get_ws_f=_get_ws_f,
                    ensure_sheet_bounds=_ensure_sheet_bounds,
                    max_depth=max_depth,
                    expand_ranges=expand_ranges,
                    max_range_cells=max_range_cells,
                    max_edges=max_edges,
                    blank_rects=blank_rects,
                    formula_override_map=formula_override_map,
                    lookup_index_resolver=lookup_index_resolver,
                    collect_diagnostics=False,
                )
                if precheck.exceeded:
                    _emit_trace(
                        DynamicRefTraceEvent(
                            kind="edge-budget-exceeded",
                            name="create_dependency_graph",
                            elapsed_s=time.perf_counter() - _bfs_t0,
                            detail={
                                "phase": "precheck",
                                "estimated_edges": precheck.estimated_edges,
                                "estimated_expanded_edges": precheck.estimated_expanded_edges,
                                "max_edges": max_edges,
                                "scanned_formulas": precheck.scanned_formulas,
                                "queued": precheck.queued_formulas,
                            },
                        )
                    )
                    raise EdgeBudgetExceededError(precheck)

            def _check_streaming_budget(
                cell_sheet: str,
                cell_a1: str,
                cell_formula_str: str,
                cell_formula_ast: AstNode | None,
                *,
                n_direct: int,
                n_range: int,
                overflow_direct_keys: list[str],
                overflow_ranges: list[tuple[RangeKey, ExcelRange]],
                at_frontier: bool,
            ) -> None:
                nonlocal _direct_edges_added, _range_edges_added
                if max_edges is None:
                    return
                next_direct = _direct_edges_added + n_direct
                next_range = _range_edges_added + n_range
                next_edges = next_direct + next_range
                if next_edges > max_edges:
                    overflow_expanded = _count_surviving_logical_edges(
                        overflow_direct_keys,
                        overflow_ranges,
                        at_frontier=at_frontier,
                    )
                    report = build_streaming_budget_report(
                        graph=graph,
                        overflow_sheet=cell_sheet,
                        overflow_a1=cell_a1,
                        overflow_formula=cell_formula_str,
                        overflow_direct_edges=n_direct,
                        overflow_range_edges=n_range,
                        overflow_expanded_edges=overflow_expanded,
                        total_direct_edges=next_direct,
                        total_range_edges=next_range,
                        max_edges=max_edges,
                        queued_cells=len(q),
                        normalizer=normalizer,
                        named_ranges=named_ranges,
                        named_range_ranges=named_range_ranges,
                        sheet_bounds=sheet_bounds,
                        ensure_sheet_bounds=_ensure_sheet_bounds,
                        expand_ranges=expand_ranges,
                        max_range_cells=max_range_cells,
                        overflow_formula_ast=cell_formula_ast,
                        overflow_ranges=overflow_ranges,
                        overflow_at_frontier=at_frontier,
                        frontier_range_nodes=frontier_range_nodes,
                        materialized_or_queued=materialized_or_queued,
                        blank_rects=blank_rects,
                    )
                    _emit_trace(
                        DynamicRefTraceEvent(
                            kind="edge-budget-exceeded",
                            name="create_dependency_graph",
                            elapsed_s=time.perf_counter() - _bfs_t0,
                            detail={
                                "phase": "build",
                                "estimated_edges": next_edges,
                                "estimated_expanded_edges": report.estimated_expanded_edges,
                                "max_edges": max_edges,
                                "scanned_formulas": report.scanned_formulas,
                                "queued": len(q),
                            },
                        )
                    )
                    raise EdgeBudgetExceededError(report)
                _direct_edges_added = next_direct
                _range_edges_added = next_range

            while q:
                sheet, a1, depth = q.popleft()
                key = format_key(sheet, a1)
                if key in visited:
                    continue
                visited.add(key)
                _bfs_count += 1
                if _bfs_count >= _bfs_next_log:
                    _emit_trace(
                        DynamicRefTraceEvent(
                            kind="bfs-progress",
                            name="create_dependency_graph",
                            elapsed_s=time.perf_counter() - _bfs_t0,
                            detail={
                                "nodes": _bfs_count,
                                "queue": len(q),
                                "depth": depth,
                                "last": key,
                                "infer_calls": _dyn_stats["infer_calls"],
                                "cache_hits": _dyn_stats["cache_hits"],
                                "dep_cache_hits": _dyn_stats["dep_cache_hits"],
                                "env_cache_hits": _dyn_stats["env_cache_hits"],
                                "arg_subgraph_hits": _dyn_stats["arg_subgraph_hits"],
                                "env_cache_size": len(_shared_cell_type_cache),
                            },
                        )
                    )
                    _bfs_next_log += 5000
                if depth > max_depth:
                    continue

                col, row = fastpyxl.utils.cell.coordinate_from_string(a1)
                row_int = int(row)
                col_idx = fastpyxl.utils.cell.column_index_from_string(col)
                if blank_rects and cell_in_blank_ranges(sheet, row_int, col_idx, blank_rects):
                    continue

                ws_f = _get_ws_f(sheet)
                cell = ws_f[a1]
                (
                    node,
                    is_formula,
                    is_array_formula,
                    extraction_formula,
                    formula_ast,
                    formula_str,
                ) = _build_node_from_cell(
                    sheet,
                    col,
                    row_int,
                    key,
                    cell,
                    need_extraction_formula=False,
                )
                graph.add_node(node)

                if not is_formula:
                    continue
                assert formula_str is not None

                shape_tpl: ShapePrecedentTemplate | None = None
                if formula_ast is not None:
                    tkey = (id(formula_ast), sheet, is_array_formula)
                    shape_tpl = _shape_tpl_cache.get(tkey)
                    if shape_tpl is None:
                        shape_tpl = compile_shape_precedents(
                            formula_ast,
                            is_array_formula=is_array_formula,
                        )
                        _shape_tpl_cache[tkey] = shape_tpl

                next_depth = depth + 1
                at_frontier = depth >= max_depth
                has_any_dep = False

                if shape_tpl is not None and not shape_tpl.has_array_if_guards:
                    active_dyns = _active_dynamic_calls(shape_tpl)
                    try:
                        inst = instantiate_shape_precedents(
                            shape_tpl,
                            host_row=row_int,
                            host_col=col_idx,
                            host_sheet=sheet,
                            expand_ranges=expand_ranges,
                            max_range_cells=max_range_cells,
                            sheet_bounds=sheet_bounds,
                            ensure_sheet_bounds=_ensure_sheet_bounds,
                            cell_type_env=choose_env,
                            include_literal_index_as_static=include_literal_index_as_static,
                            include_dynamic_index_as_static=use_cached_dynamic_refs,
                            sheet_order=sheet_order,
                            lookup_index_resolver=lookup_index_resolver,
                        )
                    except ValueError as exc:
                        raise ValueError(f"{sheet}!{a1}: {exc}") from exc

                    direct_keys = (
                        sort_node_keys(inst.direct_edges, sheet_order=sheet_order)
                        if len(inst.direct_edges) > 1
                        else list(inst.direct_edges)
                    )
                    surviving_static_direct: list[
                        tuple[str, str, str, GuardExpr | None, DependencyCause]
                    ] = []
                    for dep_key in direct_keys:
                        guard, cause = inst.direct_edges[CellKey(dep_key)]
                        has_any_dep = True
                        dep_sheet, dep_a1 = parse_address(dep_key)
                        if _direct_survives(dep_sheet, dep_a1, dep_key, at_frontier=at_frontier):
                            surviving_static_direct.append(
                                (dep_sheet, dep_a1, dep_key, guard, cause)
                            )

                    range_keys_ordered = (
                        [
                            RangeKey(rk_s)
                            for rk_s in sort_node_keys(inst.range_edges, sheet_order=sheet_order)
                        ]
                        if len(inst.range_edges) > 1
                        else list(inst.range_edges)
                    )
                    surviving_ranges: list[tuple[RangeKey, ExcelRange, GuardExpr | None]] = []
                    for rk in range_keys_ordered:
                        guard, rect = inst.range_edges[rk]
                        has_any_dep = True
                        if rect.sheet not in wb_sheetname_set:
                            continue
                        if at_frontier and not _range_frontier_members(rect):
                            continue
                        if blank_rects and rect.sheet in blank_rects_by_sheet:
                            r_tuple = (rect.start_row, rect.start_col, rect.end_row, rect.end_col)
                            area = (rect.end_row - rect.start_row + 1) * (
                                rect.end_col - rect.start_col + 1
                            )
                            clipped = _clip_rects_against_blanks(
                                [r_tuple], blank_rects_by_sheet[rect.sheet]
                            )
                            if clipped and _rects_union_area(clipped) >= area:
                                continue
                        surviving_ranges.append((rk, rect, guard))

                    dyn_emits: list[
                        tuple[str, str, str, GuardExpr | None, EdgeProvenance | None]
                    ] = []
                    if active_dyns:
                        # When dynamic_refs is None and multiple dynamic calls exist without
                        # guards, run them in one expression so DynamicRefError reports all
                        # unresolved function names together.
                        if (
                            dynamic_refs is None
                            and not use_cached_dynamic_refs
                            and len(active_dyns) > 1
                            and all(d.guard is None for d in active_dyns)
                        ):
                            combined_expr = "=" + "+".join(
                                render_formula(
                                    d.call,
                                    anchor=CellKey(key),
                                    style=FormulaStyle.A1_ABSOLUTE,
                                )[1:]
                                for d in active_dyns
                            )
                            dyn_deps, dyn_prov = extract_deps_with_guards(
                                combined_expr,
                                sheet,
                                a1,
                                array_formula=False,
                                formula_ast=None,
                                force_accumulate_prov=capture_dependency_provenance,
                            )
                            for dep_sheet, dep_a1, inner_g in dyn_deps:
                                has_any_dep = True
                                dep_key = format_key(dep_sheet, dep_a1)
                                if not _direct_survives(
                                    dep_sheet, dep_a1, dep_key, at_frontier=at_frontier
                                ):
                                    continue
                                p = (
                                    (
                                        dyn_prov.get(dep_key, EdgeProvenance.empty())
                                        if dyn_prov is not None
                                        else EdgeProvenance.empty()
                                    )
                                    if capture_dependency_provenance
                                    else None
                                )
                                dyn_emits.append((dep_sheet, dep_a1, dep_key, inner_g, p))
                        else:
                            for dyn in active_dyns:
                                call_formula = render_formula(
                                    dyn.call,
                                    anchor=CellKey(key),
                                    style=FormulaStyle.A1_ABSOLUTE,
                                )
                                dyn_guard = instantiate_relative_guard(
                                    dyn.guard,
                                    host_row=row_int,
                                    host_col=col_idx,
                                    cell_type_env=choose_env,
                                )
                                dyn_deps, dyn_prov = extract_deps_with_guards(
                                    call_formula,
                                    sheet,
                                    a1,
                                    array_formula=False,
                                    formula_ast=dyn.call,
                                    force_accumulate_prov=capture_dependency_provenance,
                                )
                                for dep_sheet, dep_a1, inner_g in dyn_deps:
                                    has_any_dep = True
                                    dep_key = format_key(dep_sheet, dep_a1)
                                    if not _direct_survives(
                                        dep_sheet, dep_a1, dep_key, at_frontier=at_frontier
                                    ):
                                        continue
                                    edge_g = _conjoin_guards(dyn_guard, inner_g)
                                    p = (
                                        (
                                            dyn_prov.get(dep_key, EdgeProvenance.empty())
                                            if dyn_prov is not None
                                            else EdgeProvenance.empty()
                                        )
                                        if capture_dependency_provenance
                                        else None
                                    )
                                    dyn_emits.append((dep_sheet, dep_a1, dep_key, edge_g, p))

                    if max_edges is not None:
                        if dyn_emits:
                            all_direct_keys = [
                                dk for _sh, _a1, dk, _g, _c in surviving_static_direct
                            ]
                            all_direct_keys.extend(dk for _sh, _a1, dk, _g, _p in dyn_emits)
                            n_direct = len(set(all_direct_keys))
                        else:
                            n_direct = len(surviving_static_direct)
                            all_direct_keys = (
                                [dk for _sh, _a1, dk, _g, _c in surviving_static_direct]
                                if _direct_edges_added
                                + _range_edges_added
                                + n_direct
                                + len(surviving_ranges)
                                > max_edges
                                else []
                            )
                        n_range = len(surviving_ranges)
                        overflow_ranges = (
                            [(rk, rect) for rk, rect, _g in surviving_ranges]
                            if _direct_edges_added + _range_edges_added + n_direct + n_range
                            > max_edges
                            else []
                        )
                        _check_streaming_budget(
                            sheet,
                            a1,
                            formula_str,
                            formula_ast,
                            n_direct=n_direct,
                            n_range=n_range,
                            overflow_direct_keys=all_direct_keys,
                            overflow_ranges=overflow_ranges,
                            at_frontier=at_frontier,
                        )

                    direct_spans: dict[str, tuple[tuple[int, int], ...]] | None = None
                    if (
                        capture_dependency_provenance
                        and not shape_tpl.is_top_level_conditional
                        and surviving_static_direct
                        and any(
                            cause & DependencyCause.direct_ref
                            for _sh, _a1, _dk, _g, cause in surviving_static_direct
                        )
                    ):
                        assert formula_ast is not None
                        rendered = render_formula(
                            formula_ast,
                            anchor=CellKey(key),
                            style=FormulaStyle.A1_ABSOLUTE,
                        )
                        mask_dyn_fns: frozenset[str] | None = None
                        if active_dyns:
                            mask_dyn_fns = frozenset(
                                "OFFSET"
                                if d.kind == "offset"
                                else ("INDIRECT" if d.kind == "indirect" else "INDEX")
                                for d in active_dyns
                            )
                        direct_spans = collect_direct_ref_spans(
                            rendered,
                            template=shape_tpl,
                            current_sheet=sheet,
                            expand_ranges=expand_ranges,
                            sheet_bounds=sheet_bounds,
                            ensure_sheet_bounds=_ensure_sheet_bounds,
                            mask_dynamic_fns=mask_dyn_fns,
                        )

                    for dep_sheet, dep_a1, dep_key, guard, cause in surviving_static_direct:
                        if capture_dependency_provenance:
                            if shape_tpl.is_top_level_conditional or not (
                                cause & DependencyCause.direct_ref
                            ):
                                if cause == DependencyCause.direct_ref:
                                    prov = DIRECT_REF_PROVENANCE
                                elif cause == DependencyCause.static_range:
                                    prov = STATIC_RANGE_PROVENANCE
                                else:
                                    prov = EdgeProvenance(causes=cause)
                            else:
                                spans = (
                                    direct_spans.get(dep_key, ())
                                    if direct_spans is not None
                                    else ()
                                )
                                if cause == DependencyCause.direct_ref and not spans:
                                    prov = DIRECT_REF_PROVENANCE
                                else:
                                    prov = EdgeProvenance(
                                        causes=cause, direct_sites_normalized=spans
                                    )
                            graph._add_edge_normalized(key, dep_key, guard=guard, provenance=prov)
                        else:
                            graph._add_edge_normalized(key, dep_key, guard=guard)
                        _enqueue_cell(dep_sheet, dep_a1, dep_key, next_depth)

                    if at_frontier and surviving_ranges:
                        frontier_range_nodes.add(key)
                    for rk, rect, guard in surviving_ranges:
                        graph._add_range_edge_normalized(
                            key, rk, guard=guard, provenance=range_prov_singleton
                        )
                        _enqueue_range(rk, rect, next_depth)

                    for dep_sheet, dep_a1, dep_key, edge_g, p in dyn_emits:
                        if p is not None:
                            graph._add_edge_normalized(key, dep_key, guard=edge_g, provenance=p)
                        else:
                            graph._add_edge_normalized(key, dep_key, guard=edge_g)
                        _enqueue_cell(dep_sheet, dep_a1, dep_key, next_depth)
                else:
                    # Fallback path: unparseable formulas (`formula_ast is None`),
                    # unsupported defined names, and array-context `IF` per-element guards.
                    if extraction_formula is None:
                        assert formula_ast is not None
                        extraction_formula = render_formula(
                            formula_ast,
                            anchor=CellKey(key),
                            style=FormulaStyle.A1_ABSOLUTE,
                        )
                    deps_and_guards, extract_prov = extract_deps_with_guards(
                        extraction_formula,
                        sheet,
                        a1,
                        array_formula=is_array_formula,
                        formula_ast=formula_ast,
                    )
                    if deps_and_guards:
                        has_any_dep = True

                    if depth < max_depth and not blank_rects:
                        surviving_deps = [
                            (dep_sheet, dep_a1, guard, format_key(dep_sheet, dep_a1))
                            for dep_sheet, dep_a1, guard in deps_and_guards
                            if dep_sheet in wb_sheetname_set
                        ]
                    else:
                        surviving_deps = []
                        for dep_sheet, dep_a1, guard in deps_and_guards:
                            dep_key = format_key(dep_sheet, dep_a1)
                            if _direct_survives(
                                dep_sheet, dep_a1, dep_key, at_frontier=at_frontier
                            ):
                                surviving_deps.append((dep_sheet, dep_a1, guard, dep_key))

                    if max_edges is not None:
                        n_direct = len(surviving_deps)
                        _check_streaming_budget(
                            sheet,
                            a1,
                            formula_str,
                            formula_ast,
                            n_direct=n_direct,
                            n_range=0,
                            overflow_direct_keys=(
                                [dk for _sh, _a1, _g, dk in surviving_deps]
                                if _direct_edges_added + _range_edges_added + n_direct > max_edges
                                else []
                            ),
                            overflow_ranges=[],
                            at_frontier=at_frontier,
                        )

                    prov_map: dict[str, EdgeProvenance] | None = None
                    if capture_dependency_provenance and surviving_deps:
                        provenance_cache_key = _dynamic_ref_cache_key(extraction_formula, sheet, a1)
                        prov_map = _provenance_cache.get(provenance_cache_key)
                        if prov_map is None:
                            if _top_level_conditional_formula(extraction_formula):
                                prov_map = extract_prov if extract_prov is not None else {}
                            else:
                                prov_map = collect_provenance_for_formula(
                                    extraction_formula,
                                    normalized_formula=extraction_formula,
                                    current_sheet=sheet,
                                    current_a1=a1,
                                    named_ranges=named_ranges,
                                    named_range_ranges=named_range_ranges,
                                    normalizer=normalizer,
                                    defined_names=defined_names,
                                    expand_ranges=expand_ranges,
                                    max_range_cells=max_range_cells,
                                    use_cached_dynamic_refs=use_cached_dynamic_refs,
                                    dynamic_refs=dynamic_refs,
                                    wb_formulas=wb_formulas,
                                    resolve_cached_value=resolve_cached_value,
                                    dynamic_expansion_cache=_dyn_cache,
                                    type_analysis_cache=type_analysis_cache,
                                    workbook_sha256=_wb_sha256,
                                    ref_walk=ref_walk,
                                    sheet_bounds=sheet_bounds,
                                    blank_rects=blank_rects,
                                    lookup_index_resolver=lookup_index_resolver,
                                )
                            _provenance_cache[provenance_cache_key] = prov_map

                    for dep_sheet, dep_a1, guard, dep_key in surviving_deps:
                        if prov_map is not None:
                            p = prov_map.get(dep_key)
                            if p is None:
                                p = EdgeProvenance.empty()
                            graph._add_edge_normalized(key, dep_key, guard=guard, provenance=p)
                        else:
                            graph._add_edge_normalized(key, dep_key, guard=guard)
                        _enqueue_cell(dep_sheet, dep_a1, dep_key, next_depth)

                if not has_any_dep:
                    node.is_leaf = True
        from excel_grapher.series_bindings.validation_domains import suggest_validation_domains

        graph.data_validations = suggest_validation_domains(
            wb_formulas,
            tuple(graph._nodes),
        )
    finally:
        if (
            _dyn_stats["infer_calls"]
            or _dyn_stats["cache_hits"]
            or _dyn_stats["dep_cache_hits"]
            or _dyn_stats["env_cache_hits"]
            or _dyn_stats["arg_subgraph_hits"]
            or _dyn_stats["geometry_skips"]
        ):
            _emit_trace(
                DynamicRefTraceEvent(
                    kind="bfs-done",
                    name="create_dependency_graph",
                    elapsed_s=time.perf_counter() - _bfs_t0,
                    detail={
                        "nodes": _bfs_count,
                        "infer_calls": _dyn_stats["infer_calls"],
                        "cache_hits": _dyn_stats["cache_hits"],
                        "dep_cache_hits": _dyn_stats["dep_cache_hits"],
                        "env_cache_hits": _dyn_stats["env_cache_hits"],
                        "arg_subgraph_hits": _dyn_stats["arg_subgraph_hits"],
                        "geometry_skips": _dyn_stats["geometry_skips"],
                        "env_cache_size": len(_shared_cell_type_cache),
                    },
                )
            )
        if wb_values is not None:
            wb_values.close()
        if not isinstance(workbook, fastpyxl.Workbook):
            wb_formulas.close()

    graph.named_ranges = dict(named_ranges)
    graph.named_range_ranges = dict(named_range_ranges)
    graph.sheet_bounds = dict(sheet_bounds)
    graph.lookup_index_context = LookupIndexContext(
        dynamic_refs=dynamic_refs,
        use_cached_dynamic_refs=use_cached_dynamic_refs,
        blank_rects=tuple(blank_rects),
        max_range_cells=max_range_cells,
        cached_formula_values=dict(lookup_index_resolver.cached_formula_values),
    )
    graph.extracted_keys = frozenset(graph._nodes)
    if warm_ast_cache or warm_formula_shapes:
        from .formula_shapes import warm_formula_shapes as intern_graph_formula_shapes
        from .preparsed_formulas import warm_preparsed_formulas

        parsed = warm_preparsed_formulas(graph)
        if warm_ast_cache:
            graph.preparsed_formulas = parsed
        if warm_formula_shapes:
            graph.formula_shapes = intern_graph_formula_shapes(graph, parsed=parsed)
    if dynamic_refs is not None:
        env = dynamic_refs.cell_type_env
        bind_graph = getattr(env, "bind_graph", None)
        if callable(bind_graph):
            graph.domains = bind_graph(graph)
            graph.cell_type_env = graph.domains
            graph._domains_handle = getattr(graph.domains, "handle", None)
        else:
            graph.cell_type_env = dict(env)
    graph.rebuild_adjacency()
    return graph


@contextmanager
def _suppress_recoverable_dynamic_ref_errors() -> Iterator[None]:
    """Swallow analysis errors, but not `max_cells` overflows.

    A bounding rectangle that exceeds `max_cells` is a known target set we
    refuse to drop; other `DynamicRefError` kinds stay best-effort.
    """
    try:
        yield
    except DynamicRefCellLimitError:
        raise
    except DynamicRefError:
        pass


def list_dynamic_ref_constraint_candidates(
    workbook: Path | str | fastpyxl.Workbook,
    targets: Iterable[str],
    *,
    dynamic_refs: DynamicRefConfig | None = None,
    max_depth: int = 50,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
    type_analysis_cache: TypeAnalysisCache | None = None,
    blank_ranges: Iterable[str] | None = None,
    undomained_exact_match: list[str] | None = None,
) -> list[str]:
    """Return sorted leaf cells missing dynamic-ref constraint entries.

    These are leaf cell addresses that feed dynamic-ref arguments
    (OFFSET/INDIRECT/INDEX) but have no entry in `dynamic_refs.cell_type_env`.
    Cells in `blank_ranges` are structural numeric zeros, so they are not
    candidates. INDEX and OFFSET inference uses those same rectangles.

    Unlike `create_dependency_graph`, this function does **not** raise
    `DynamicRefError` when constraints are missing.  Instead it collects all
    missing leaf addresses in a single pass and returns them sorted.

    `undomained_exact_match`, when provided, receives lookup cells that exact
    MATCH kept only because they have no cell type. That list is not merged
    into the returned must-bind addresses. Proven misses, cells after a
    certain hit, and lookups whose needle was never scanned are omitted. The
    scan still warns via `ExactMatchUndomainedCellWarning`. An empty
    `dynamic_refs` skips inference, so the collection stays empty.

    When `dynamic_refs` is `None` the function treats it as an empty constraint
    environment: all leaf cells that feed dynamic-ref arguments are returned as
    candidates.

    **Completeness caveat**: Cells reachable only through unresolvable dynamic refs
    will not be visited, so their constraint candidates won't appear in the output.
    A second call after adding the first batch of constraints will quickly find any
    remaining missing entries.

    OFFSET argument domains that are known but too wide to enumerate under
    `max_branches` still walk the bounding rectangle of possible targets, so a
    failed exact inference does not hide downstream missing leaves.

    Raises:
        DynamicRefCellLimitError: An inferred OFFSET/INDEX/INDIRECT target set
            exceeds `max_cells`. The scan refuses to return an incomplete list.
    """
    blank_rects = normalize_blank_range_specs(blank_ranges)
    if isinstance(workbook, fastpyxl.Workbook):
        wb_formulas = workbook
        _owns_wb = False
    else:
        path = Path(workbook)
        keep_vba = path.suffix.lower() == ".xlsm"
        wb_formulas = fastpyxl.load_workbook(path, data_only=False, keep_vba=keep_vba)
        _owns_wb = True

    _wb_sha256_cand: str | None = None
    if type_analysis_cache is not None and isinstance(workbook, (str, Path)):
        with open(workbook, "rb") as _f:
            _wb_sha256_cand = hashlib.file_digest(_f, "sha256").hexdigest()

    # Shared across every dynamic-ref call site so intermediates in overlapping
    # argument subgraphs are inferred once, as in `create_dependency_graph`.
    _shared_cell_type_cache_cand: dict[str, CellType] = CellTypeEnvDict()
    # Worksheet cache: avoid repeated O(#sheets) __getitem__ scans (issue #484).
    _ws_f_cache: dict[str, Worksheet] = {}
    # Memoize static-ref extraction across candidate BFS / argument walks.
    # Store frozensets and return a fresh mutable set on every call so callers
    # that mutate in place (e.g. expand_leaf_env_to_argument_env's `refs |= …`)
    # cannot poison later lookups.
    _refs_cache: dict[tuple[str, str], frozenset[str]] = {}
    _arg_subgraph_cache_cand: dict[frozenset[str], tuple[frozenset[str], frozenset[str]]] = {}
    _arg_node_cache_cand: dict[str, tuple[frozenset[str], bool]] = {}

    def _get_ws_f(sheet: str) -> Worksheet:
        ws = _ws_f_cache.get(sheet)
        if ws is None:
            ws = wb_formulas[sheet]
            _ws_f_cache[sheet] = ws
        return ws

    def _cell_value(sheet: str, a1: str) -> object | None:
        return _get_ws_f(sheet)[a1].value

    sink_token = _push_undomained_exact_match_sink(undomained_exact_match)
    try:
        named_range_maps = build_named_range_map(wb_formulas)
        named_ranges = named_range_maps.cell_map
        named_range_ranges = named_range_maps.range_map
        normalizer = FormulaNormalizer(named_ranges, named_range_ranges)
        cell_type_env = {} if dynamic_refs is None else dynamic_refs.cell_type_env
        sheetnames = list(wb_formulas.sheetnames)
        sheetname_set = set(sheetnames)

        def _refs_without_dynamic(formula_str: str, sheet: str) -> set[str]:
            """Static (non-dynamic-ref) cell addresses referenced by *formula_str*."""
            f = formula_str if formula_str.startswith("=") else "=" + formula_str
            cache_key = (f, sheet)
            cached = _refs_cache.get(cache_key)
            if cached is not None:
                return set(cached)
            dyn = _find_function_calls_with_spans(f, frozenset({"OFFSET", "INDIRECT", "INDEX"}))
            spans = [span for _fn, _inner, span in dyn]
            masked = mask_spans(f, spans)
            masked = mask_ref_only_function_calls(masked)
            norm = mask_string_literals(normalizer.normalize(masked, sheet))
            out: set[str] = set()
            resized_criteria = criteria_resized_ranges(
                norm,
                current_sheet=sheet,
                named_ranges=named_ranges,
                named_range_ranges=named_range_ranges,
            )
            if resized_criteria:
                norm = mask_spans(norm, [span for span, _rng in resized_criteria])
                for _span, eff_rng in resized_criteria:
                    for dep_sheet, dep_a1 in expand_range(
                        sheet=eff_rng.sheet,
                        start_col=fastpyxl.utils.cell.get_column_letter(eff_rng.start_col),
                        start_row=eff_rng.start_row,
                        end_col=fastpyxl.utils.cell.get_column_letter(eff_rng.end_col),
                        end_row=eff_rng.end_row,
                        max_cells=max_range_cells,
                    ):
                        out.add(format_key(dep_sheet, dep_a1))
            for ref in parse_standalone_cell_refs(norm):
                sh = ref.sheet if ref.sheet is not None else sheet
                out.add(format_key(sh, f"{ref.column}{ref.row}"))
            for start, end, _span in parse_range_refs_with_spans(norm):
                sh = start.sheet if start.sheet is not None else sheet
                for dep_sheet, dep_a1 in expand_range(
                    sheet=sh,
                    start_col=start.column,
                    start_row=start.row,
                    end_col=end.column,
                    end_row=end.row,
                    max_cells=max_range_cells,
                ):
                    out.add(format_key(dep_sheet, dep_a1))
            for m in DEFINED_NAME_TOKEN_RE.finditer(norm):
                token = m.group("name")
                if token is None:
                    continue
                resolved = named_ranges.get(token)
                if resolved is not None:
                    out.add(format_key(resolved[0], resolved[1]))
                    continue
                resolved_range = named_range_ranges.get(token)
                if resolved_range is not None:
                    rsh, start_a1, end_a1 = resolved_range
                    s_col, s_row = fastpyxl.utils.cell.coordinate_from_string(start_a1)
                    e_col, e_row = fastpyxl.utils.cell.coordinate_from_string(end_a1)
                    for dep_sheet, dep_a1 in expand_range(
                        sheet=rsh,
                        start_col=s_col,
                        start_row=int(s_row),
                        end_col=e_col,
                        end_row=int(e_row),
                        max_cells=max_range_cells,
                    ):
                        out.add(format_key(dep_sheet, dep_a1))
            _refs_cache[cache_key] = frozenset(out)
            return out

        collected: set[str] = set()
        visited: set[str] = set()
        queue: deque[tuple[str, str, int]] = deque()

        target_roots = _expand_targets_to_roots(
            targets,
            sheetnames=sheetnames,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            max_range_cells=max_range_cells,
        )
        for sh, a1 in target_roots:
            queue.append((sh, a1, 0))

        _bfs_t0 = time.perf_counter()
        _bfs_count = 0
        _bfs_next_log = _CANDIDATES_BFS_PROGRESS_INTERVAL
        _arg_walk_count = 0
        _arg_next_log = _CANDIDATES_ARG_PROGRESS_INTERVAL

        while queue:
            current_sheet, current_a1, depth = queue.popleft()
            key = format_key(current_sheet, current_a1)
            if key in visited:
                continue
            visited.add(key)
            _bfs_count += 1
            if _bfs_count >= _bfs_next_log:
                _emit_trace(
                    DynamicRefTraceEvent(
                        kind="bfs-progress",
                        name="list_dynamic_ref_constraint_candidates",
                        elapsed_s=time.perf_counter() - _bfs_t0,
                        detail={
                            "nodes": _bfs_count,
                            "queue": len(queue),
                            "depth": depth,
                            "last": key,
                            "collected": len(collected),
                            "refs_cache_size": len(_refs_cache),
                            "arg_visited": _arg_walk_count,
                        },
                    )
                )
                _bfs_next_log += _CANDIDATES_BFS_PROGRESS_INTERVAL

            if depth >= max_depth or current_sheet not in sheetname_set:
                continue

            cell_val = _cell_value(current_sheet, current_a1)
            if isinstance(cell_val, ArrayFormula):
                cell_val = cell_val.text or ""
                if cell_val and not cell_val.startswith("="):
                    cell_val = f"={cell_val}"
            if not isinstance(cell_val, str) or not cell_val.startswith("="):
                continue  # leaf cell — nothing to do

            f = cell_val

            # Find dynamic calls (OFFSET/INDIRECT/INDEX), filter static INDEX.
            calls = _find_function_calls_with_spans(f, frozenset({"OFFSET", "INDIRECT", "INDEX"}))
            dynamic_calls = []
            for fn_name, inner, span in calls:
                if fn_name == "INDEX":
                    idx_args = _split_function_args(inner)
                    if idx_args is not None and len(idx_args) >= 2:
                        has_non_literal = False
                        for j, idx_arg in enumerate(idx_args):
                            if j == 0:
                                continue  # skip array arg
                            try:
                                float(idx_arg.strip())
                            except ValueError:
                                has_non_literal = True
                                break
                        if not has_non_literal:
                            continue  # static INDEX — skip
                dynamic_calls.append((fn_name, inner, span))

            if dynamic_calls:
                # Collect variable argument addresses for leaf discovery.
                argument_addrs: set[str] = set()
                for fn_name, inner, _span in dynamic_calls:
                    args = _split_function_args(inner)
                    if args is None:
                        continue
                    for i, arg in enumerate(args):
                        normalized_arg = normalizer.normalize("=" + arg, current_sheet)
                        is_variable = (
                            (fn_name == "OFFSET" and i >= 1)
                            or (fn_name == "OFFSET" and i == 0 and "(" in normalized_arg)
                            or fn_name == "INDIRECT"
                            or (fn_name == "INDEX" and i >= 1)
                        )
                        if is_variable:
                            value_arg = prepare_dynamic_selector_expr(
                                normalized_arg, current_sheet=current_sheet
                            )
                            for ref in parse_standalone_cell_refs(value_arg):
                                sh = ref.sheet if ref.sheet is not None else current_sheet
                                argument_addrs.add(format_key(sh, f"{ref.column}{ref.row}"))
                            for start, end, _span in parse_range_refs_with_spans(value_arg):
                                range_sheet = (
                                    start.sheet if start.sheet is not None else current_sheet
                                )
                                for dep_sheet, dep_a1 in expand_range(
                                    sheet=range_sheet,
                                    start_col=start.column,
                                    start_row=start.row,
                                    end_col=end.column,
                                    end_row=end.row,
                                    max_cells=max_range_cells,
                                ):
                                    argument_addrs.add(format_key(dep_sheet, dep_a1))

                formula_for_infer_cand = normalizer.normalize(f, current_sheet)
                _col_letter, _current_row = fastpyxl.utils.cell.coordinate_from_string(current_a1)
                _current_col = fastpyxl.utils.cell.column_index_from_string(_col_letter)
                cand_limits = (
                    dynamic_refs.limits if dynamic_refs is not None else DynamicRefLimits()
                )
                # Geometry-only selectors need no argument walk. Exact MATCH
                # still reads the caller cell-type env, the same env graph
                # build passes when it skips expansion.
                skip_expand = dynamic_ref_selectors_boundable_without_expand(
                    formula_for_infer_cand,
                    current_sheet=current_sheet,
                    limits=cand_limits,
                    current_row=_current_row,
                    current_col=_current_col,
                )
                if skip_expand:
                    argument_addrs = set()

                # Walk argument_addrs to statically-reachable leaves.
                arg_key = frozenset(argument_addrs)
                cached_subgraph = _arg_subgraph_cache_cand.get(arg_key)
                if cached_subgraph is not None:
                    all_refs, leaves = set(cached_subgraph[0]), set(cached_subgraph[1])
                else:
                    all_refs = set()
                    leaves = set()
                    to_visit_inner = set(argument_addrs)
                    while to_visit_inner:
                        addr = to_visit_inner.pop()
                        if addr in all_refs:
                            continue
                        all_refs.add(addr)
                        node = _arg_node_cache_cand.get(addr)
                        if node is None:
                            _arg_walk_count += 1
                            if _arg_walk_count >= _arg_next_log:
                                _emit_trace(
                                    DynamicRefTraceEvent(
                                        kind="candidates-arg-progress",
                                        name="list_dynamic_ref_constraint_candidates",
                                        elapsed_s=time.perf_counter() - _bfs_t0,
                                        detail={
                                            "visited": _arg_walk_count,
                                            "pending": len(to_visit_inner),
                                            "last": addr,
                                            "bfs_nodes": _bfs_count,
                                            "refs_cache_size": len(_refs_cache),
                                        },
                                    )
                                )
                                _arg_next_log += _CANDIDATES_ARG_PROGRESS_INTERVAL
                            children: frozenset[str] = frozenset()
                            is_leaf = False
                            sh, a1 = parse_address(addr)
                            if sh in sheetname_set:
                                inner_val = _cell_value(sh, a1)
                                if isinstance(inner_val, str) and inner_val.startswith("="):
                                    children = frozenset(_refs_without_dynamic(inner_val, sh))
                                else:
                                    is_leaf = True
                            node = (children, is_leaf)
                            _arg_node_cache_cand[addr] = node
                        children, is_leaf = node
                        if is_leaf:
                            leaves.add(addr)
                        else:
                            to_visit_inner.update(children)
                    _arg_subgraph_cache_cand[arg_key] = (
                        frozenset(all_refs),
                        frozenset(leaves),
                    )

                missing = leaves_missing_cell_type_constraints(leaves, cell_type_env)
                if blank_rects:
                    missing = {a for a in missing if not address_in_blank_ranges(a, blank_rects)}
                if missing:
                    collected.update(missing)
                    # Skip infer — dynamic targets unknown without full constraints.
                elif dynamic_refs is not None:
                    # All leaves constrained — run infer to discover dynamic targets.
                    # Expand and each infer kind are isolated so one DynamicRefError
                    # (branch limit, divisor, missing domain) does not hide targets
                    # that another path can still resolve.
                    bounds = GlobalWorkbookBounds(sheet=current_sheet)
                    formula_for_infer = formula_for_infer_cand
                    expanded_env = dynamic_refs.cell_type_env
                    with _suppress_recoverable_dynamic_ref_errors():
                        # An empty argument set is the static-geometry skip. Keep the
                        # authored env above so exact MATCH classifies lookup cells.
                        # Expanding no refs would replace that env with the shared cache.
                        if all_refs and all(
                            addr in _shared_cell_type_cache_cand for addr in all_refs
                        ):
                            expanded_env = _shared_cell_type_cache_cand
                        elif all_refs:

                            def _get_cell_formula(addr: str) -> str | None:
                                sh2, a1_2 = parse_address(addr)
                                if sh2 not in sheetname_set:
                                    return None
                                v = _cell_value(sh2, a1_2)
                                if not isinstance(v, str) or not v.startswith("="):
                                    return None
                                return normalizer.normalize(v, sh2)

                            def _get_cell_ast(addr: str) -> AstNode | None:
                                sh2, a1_2 = parse_address(addr)
                                if sh2 not in sheetname_set:
                                    return None
                                v = _cell_value(sh2, a1_2)
                                if not isinstance(v, str) or not v.startswith("="):
                                    return None
                                return parse_preserving_axes_optional(
                                    v,
                                    anchor=addr,
                                    named_ranges=named_ranges,
                                    named_range_ranges=named_range_ranges,
                                    name_state=normalizer.name_state,
                                )

                            expanded_env = expand_leaf_env_to_argument_env(
                                all_refs,
                                _get_cell_formula,
                                _refs_without_dynamic,
                                dynamic_refs.cell_type_env,
                                dynamic_refs.limits,
                                named_ranges=named_ranges,
                                named_range_ranges=named_range_ranges,
                                max_range_cells=max_range_cells,
                                shared_cell_type_cache=_shared_cell_type_cache_cand,
                                type_analysis_cache=type_analysis_cache,
                                workbook_sha256=_wb_sha256_cand,
                                get_cell_ast=_get_cell_ast,
                                blank_rects=blank_rects or None,
                            )

                    dyn_targets: set[str] = set()
                    with _suppress_recoverable_dynamic_ref_errors():
                        dyn_targets |= infer_dynamic_offset_targets(
                            formula_for_infer,
                            current_sheet=current_sheet,
                            cell_type_env=expanded_env,
                            limits=dynamic_refs.limits,
                            bounds=bounds,
                            named_ranges=named_ranges,
                            named_range_ranges=named_range_ranges,
                            current_row=_current_row,
                            current_col=_current_col,
                            allow_wide_bounds=True,
                            blank_rects=blank_rects or None,
                        )
                    with _suppress_recoverable_dynamic_ref_errors():
                        dyn_targets |= infer_dynamic_indirect_targets(
                            formula_for_infer,
                            current_sheet=current_sheet,
                            cell_type_env=expanded_env,
                            limits=dynamic_refs.limits,
                            bounds=bounds,
                            named_ranges=named_ranges,
                            named_range_ranges=named_range_ranges,
                        )
                    with _suppress_recoverable_dynamic_ref_errors():
                        dyn_targets |= infer_dynamic_index_targets(
                            formula_for_infer,
                            current_sheet=current_sheet,
                            cell_type_env=expanded_env,
                            limits=dynamic_refs.limits,
                            bounds=bounds,
                            named_ranges=named_ranges,
                            named_range_ranges=named_range_ranges,
                            current_row=_current_row,
                            current_col=_current_col,
                            blank_rects=blank_rects or None,
                        )
                    for addr in sort_node_keys(dyn_targets, sheet_order=sheetnames):
                        sh, a1 = parse_address(addr)
                        queue.append((sh, a1, depth + 1))

            # Queue static (non-dynamic-ref) deps for continued BFS.
            for addr in _refs_without_dynamic(f, current_sheet):
                sh, a1 = parse_address(addr)
                if sh in sheetname_set:
                    queue.append((sh, a1, depth + 1))

        _emit_trace(
            DynamicRefTraceEvent(
                kind="bfs-done",
                name="list_dynamic_ref_constraint_candidates",
                elapsed_s=time.perf_counter() - _bfs_t0,
                detail={
                    "nodes": _bfs_count,
                    "collected": len(collected),
                    "refs_cache_size": len(_refs_cache),
                    "arg_visited": _arg_walk_count,
                },
            )
        )

    finally:
        _pop_undomained_exact_match_sink(sink_token)
        if _owns_wb:
            wb_formulas.close()

    return sorted(collected)
