"""Topology-aware formula replace for `DependencyGraph`.

Projection `set_node_formula` parses into `formula_ast` and leaves edges
alone. `replace_node_formula` is the separate durable-edit API: it re-extracts
outgoing edges, guards, and provenance, materializes newly referenced cells when
a workbook is provided, and fails closed when that context is required but
missing.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from pathlib import Path
from typing import TYPE_CHECKING

import fastpyxl.utils.cell

from excel_grapher.core.address_keys import (
    CellKey,
    RangeKey,
    format_key,
    format_range_key,
    normalize_key,
    parse_address,
)
from excel_grapher.core.formula_ast import (
    AstNode,
    WholeColumnNode,
    WholeRowNode,
    parse_formula_text,
    parse_preserving_axes_optional,
)
from excel_grapher.core.formula_normalization import DEFINED_NAME_TOKEN_RE

from .ast_precedents import (
    STATIC_RANGE_PROVENANCE,
    collect_active_dynamic_calls,
    compile_shape_precedents,
    instantiate_shape_precedents,
)
from .dependency_provenance import DependencyCause, EdgeProvenance
from .guard import GuardExpr
from .lookup_index import LookupIndexContext, LookupIndexResolver
from .node import Node, NodeKey, copy_node
from .parser import (
    DEFAULT_MAX_RANGE_CELLS,
    FormulaNormalizer,
    _find_function_calls_with_spans,
    _split_function_args,
    expand_range,
    expand_range_ref,
    mask_ref_only_function_calls,
    mask_spans,
    mask_string_literals,
    parse_dynamic_range_refs_with_spans,
    parse_range_refs_with_spans,
    parse_standalone_cell_refs_with_spans,
)
from .range_index import NodeCoverageIndex

if TYPE_CHECKING:
    from .dynamic_refs import DynamicRefConfig
    from .graph import DependencyGraph

_CELL_LIKE_TOKEN_RE = re.compile(r"^[A-Za-z]{1,3}\d+$")
_BOOL_TOKENS = frozenset({"TRUE", "FALSE"})
_DYNAMIC_REF_FNS = frozenset({"OFFSET", "INDIRECT", "INDEX"})

__all__ = ["WorkbookContextRequiredError", "replace_node_formula"]


class WorkbookContextRequiredError(ValueError):
    """Raised when `replace_node_formula` needs workbook context that was omitted.

    Named ranges missing from the graph maps, dynamic OFFSET/INDIRECT/INDEX
    that need the book, and newly referenced cells absent from the subgraph all
    require a workbook. The graph is left unchanged.
    """


def replace_node_formula(
    graph: DependencyGraph,
    key: NodeKey,
    formula: str | None,
    normalized_formula: str | None,
    *,
    workbook: str | Path | None = None,
    dynamic_refs: DynamicRefConfig | None = None,
    use_cached_dynamic_refs: bool = False,
    load_values: bool = True,
    capture_dependency_provenance: bool = True,
    max_depth: int = 50,
    expand_ranges: bool = True,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
) -> None:
    """Replace a node's formula and rewire outgoing topology from extraction.

    See `DependencyGraph.replace_node_formula`.
    """
    nk = normalize_key(key)
    node = graph._nodes.get(nk)
    if node is None:
        raise KeyError(f"Cell {key} not found in graph")

    if formula is None:
        _apply_formula_text(node, None, None)
        _replace_outgoing(graph, nk, ())
        node.is_leaf = True
        graph._invalidate_formula_shapes()
        graph.rebuild_adjacency()
        return

    if workbook is not None:
        _replace_with_workbook(
            graph,
            nk,
            node,
            formula,
            normalized_formula,
            workbook=workbook,
            dynamic_refs=dynamic_refs,
            use_cached_dynamic_refs=use_cached_dynamic_refs,
            load_values=load_values,
            capture_dependency_provenance=capture_dependency_provenance,
            max_depth=max_depth,
            expand_ranges=expand_ranges,
            max_range_cells=max_range_cells,
        )
        return

    edges, range_edges = _graph_only_edges(
        graph,
        node,
        nk,
        formula,
        max_range_cells=max_range_cells,
        expand_ranges=expand_ranges,
    )
    _apply_formula_text(
        node,
        formula,
        normalized_formula,
        named_ranges=graph.named_ranges,
        named_range_ranges=graph.named_range_ranges,
    )
    _replace_outgoing(graph, nk, edges, range_edges)
    node.is_leaf = not (
        bool(graph.get_direct_dependencies(nk)) or bool(graph.get_range_dependencies(nk))
    )
    graph._invalidate_formula_shapes()
    graph.rebuild_adjacency()


def _apply_formula_text(
    node: Node,
    formula: str | None,
    normalized_formula: str | None,
    *,
    named_ranges: dict[str, tuple[str, str]] | None = None,
    named_range_ranges: dict[str, tuple[str, str, str]] | None = None,
) -> None:
    node.formula = formula
    ast = None
    if formula is not None:
        ast = parse_preserving_axes_optional(
            formula,
            anchor=node.address or node.key,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
        )
    if ast is None:
        ast = parse_formula_text(
            normalized_formula,
            anchor=node.address or node.key,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
        )
    node.formula_ast = ast
    if ast is not None:
        node._unparseable_formula = None
    else:
        node._unparseable_formula = normalized_formula


def _replace_outgoing(
    graph: DependencyGraph,
    host: NodeKey,
    edges: tuple[tuple[NodeKey, GuardExpr | None, EdgeProvenance | None], ...],
    range_edges: tuple[tuple[RangeKey, GuardExpr | None, EdgeProvenance | None], ...] = (),
) -> None:
    for dep in list(graph.get_direct_dependencies(host)):
        graph._remove_edge(host, dep)
    for rk in list(graph.get_range_dependencies(host)):
        graph._remove_range_edge(host, rk)
    for dep_key, guard, provenance in edges:
        graph.add_edge(host, dep_key, guard=guard, provenance=provenance)
    for rk, guard, provenance in range_edges:
        graph.add_range_edge(host, rk, guard=guard, provenance=provenance)


def _replace_with_workbook(
    graph: DependencyGraph,
    nk: NodeKey,
    node: Node,
    formula: str,
    normalized_formula: str | None,
    *,
    workbook: str | Path,
    dynamic_refs: DynamicRefConfig | None,
    use_cached_dynamic_refs: bool,
    load_values: bool,
    capture_dependency_provenance: bool,
    max_depth: int,
    expand_ranges: bool,
    max_range_cells: int,
) -> None:
    from excel_grapher.grapher.builder import create_dependency_graph

    override = formula if formula.startswith("=") else f"={formula}"
    extracted = create_dependency_graph(
        workbook,
        [nk],
        formula_overrides={nk: override},
        dynamic_refs=dynamic_refs,
        use_cached_dynamic_refs=use_cached_dynamic_refs,
        load_values=load_values,
        capture_dependency_provenance=capture_dependency_provenance,
        max_depth=max_depth,
        expand_ranges=expand_ranges,
        max_range_cells=max_range_cells,
    )
    extracted_host = extracted.get_node(nk)
    if extracted_host is None:
        raise WorkbookContextRequiredError(f"workbook extraction did not produce host cell {nk}")

    new_direct_deps = extracted.get_direct_dependencies(nk)
    missing_after = [dep for dep in sorted(new_direct_deps) if dep not in extracted]
    if missing_after:
        raise WorkbookContextRequiredError(
            f"{nk} formula refs missing subgraph cells: {', '.join(missing_after)}"
        )

    _apply_formula_text(
        node,
        formula,
        normalized_formula,
        named_ranges=extracted.named_ranges or graph.named_ranges,
        named_range_ranges=extracted.named_range_ranges or graph.named_range_ranges,
    )
    _merge_extracted_subgraph(graph, nk, extracted)
    node.is_leaf = not (
        bool(graph.get_direct_dependencies(nk)) or bool(graph.get_range_dependencies(nk))
    )
    graph._invalidate_formula_shapes()
    graph.rebuild_adjacency()


def _merge_extracted_subgraph(
    graph: DependencyGraph,
    host: NodeKey,
    extracted: DependencyGraph,
) -> None:
    existing = set(graph._nodes)
    new_keys = [key for key in extracted if key not in existing]

    for dep in list(graph.get_direct_dependencies(host)):
        graph._remove_edge(host, dep)
    for rk in list(graph.get_range_dependencies(host)):
        graph._remove_range_edge(host, rk)

    previously_extracted = graph.extracted_keys
    for key in new_keys:
        graph.add_node(copy_node(extracted._nodes[key]))
    if new_keys and graph.extracted_keys is not None:
        graph.extracted_keys = graph.extracted_keys | frozenset(new_keys)

    for src in (host, *new_keys):
        for dep in extracted.get_direct_dependencies(src):
            attrs = extracted.get_direct_edge_attrs(src, dep)
            graph.add_edge(src, dep, guard=attrs.guard, provenance=attrs.provenance)
        for rk in extracted.get_range_dependencies(src):
            attrs = extracted.get_range_edge_attrs(src, rk)
            graph.add_range_edge(src, rk, guard=attrs.guard, provenance=attrs.provenance)

    if extracted.named_ranges:
        merged = dict(graph.named_ranges or {})
        merged.update(extracted.named_ranges)
        graph.named_ranges = merged
    if extracted.named_range_ranges:
        merged_ranges = dict(graph.named_range_ranges or {})
        merged_ranges.update(extracted.named_range_ranges)
        graph.named_range_ranges = merged_ranges
    if extracted.sheet_bounds:
        merged_bounds = dict(graph.sheet_bounds or {})
        merged_bounds.update(extracted.sheet_bounds)
        graph.sheet_bounds = merged_bounds
    if graph.sheet_order is None and extracted.sheet_order:
        graph.sheet_order = list(extracted.sheet_order)
    _merge_extracted_validations(
        graph, extracted, new_keys, previously_extracted=previously_extracted
    )


def _merge_extracted_validations(
    graph: DependencyGraph,
    extracted: DependencyGraph,
    new_keys: list[NodeKey],
    *,
    previously_extracted: frozenset[NodeKey] | None,
) -> None:
    """Add validations for cells this replace materialized for the first time.

    Graphs whose validations were never extracted (`data_validations is None`)
    stay `None`. Cells already on `graph` or previously extracted (including
    vacated cells whose rules the caller dropped) keep the stored set.
    """
    if graph.data_validations is None or not new_keys or not extracted.data_validations:
        return
    from excel_grapher.core.cell_types import normalize_cell_type_env_key

    prev_addresses = (
        {normalize_cell_type_env_key(key) for key in previously_extracted}
        if previously_extracted is not None
        else set()
    )
    new_addresses = {normalize_cell_type_env_key(key) for key in new_keys} - prev_addresses
    if not new_addresses:
        return
    have = {normalize_cell_type_env_key(item.address) for item in graph.data_validations}
    extra_items = []
    for item in extracted.data_validations:
        addr = normalize_cell_type_env_key(item.address)
        if addr in new_addresses and addr not in have:
            extra_items.append(item)
    if extra_items:
        graph.data_validations = graph.data_validations + tuple(extra_items)


def _graph_only_edges(
    graph: DependencyGraph,
    node: Node,
    nk: NodeKey,
    formula: str,
    *,
    max_range_cells: int,
    expand_ranges: bool,
) -> tuple[
    tuple[tuple[NodeKey, GuardExpr | None, EdgeProvenance | None], ...],
    tuple[tuple[RangeKey, GuardExpr | None, EdgeProvenance | None], ...],
]:
    sheet = node.sheet or parse_address(nk)[0]
    a1 = f"{node.column}{node.row}"
    named_ranges = dict(graph.named_ranges or {})
    named_range_ranges = dict(graph.named_range_ranges or {})
    normalizer = FormulaNormalizer(named_ranges, named_range_ranges)
    text = formula if formula.startswith("=") else f"={formula}"
    normalized = normalizer.normalize(text, sheet)

    dynamic_reason = _dynamic_ref_requires_workbook(
        normalized,
        sheet,
        a1,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        normalizer=normalizer,
    )
    if dynamic_reason is not None:
        raise WorkbookContextRequiredError(dynamic_reason)

    unknown = _unknown_defined_name(normalized, named_ranges, named_range_ranges)
    if unknown is not None:
        raise WorkbookContextRequiredError(
            f"{nk} formula references defined name {unknown!r} that is not "
            "on the graph; pass workbook= to resolve named ranges"
        )

    formula_ast = parse_preserving_axes_optional(
        text,
        anchor=CellKey(nk),
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        name_state=normalizer.name_state,
    )
    if formula_ast is not None:
        tpl = compile_shape_precedents(formula_ast, is_array_formula=False)
        active_dyns = collect_active_dynamic_calls(
            tpl,
            include_literal_index_as_static=True,
            include_dynamic_index_as_static=False,
        )
        if not active_dyns and not tpl.has_array_if_guards:
            bounds = graph.sheet_bounds or {}
            if expand_ranges:
                for sr in tpl.static_ranges:
                    for leaf in (sr.leaf, sr.criteria_leaf):
                        if (
                            isinstance(leaf, (WholeColumnNode, WholeRowNode))
                            and leaf.sheet not in bounds
                        ):
                            raise WorkbookContextRequiredError(
                                f"whole-column/row ref on {leaf.sheet!r} requires "
                                "sheet_bounds or workbook="
                            )

            host_row = int(node.row) if node.row is not None else 1
            host_col = (
                int(fastpyxl.utils.cell.column_index_from_string(node.column))
                if node.column is not None
                else 1
            )
            lookup_resolver: LookupIndexResolver | None = None
            ctx = graph.lookup_index_context or LookupIndexContext()
            if tpl.has_non_literal_lookup:

                def _graph_cell_ast(addr: str) -> AstNode | None:
                    target = graph.get_node(addr)
                    if target is None or target.is_array_formula:
                        return None
                    return target.formula_ast

                def _graph_is_formula(addr: str) -> bool:
                    target = graph.get_node(addr)
                    return target is not None and target.has_formula

                def _graph_cached_value(sh: str, cell_a1: str) -> object | None:
                    ck = format_key(sh, cell_a1)
                    target = graph.get_node(ck)
                    if target is not None and (not target.has_formula or target.value is not None):
                        return target.value
                    return ctx.cached_formula_values.get(ck)

                lookup_resolver = LookupIndexResolver(
                    get_cell_ast=_graph_cell_ast,
                    is_formula_cell=_graph_is_formula,
                    dynamic_refs=ctx.dynamic_refs,
                    use_cached_dynamic_refs=ctx.use_cached_dynamic_refs,
                    resolve_cached_value=(
                        _graph_cached_value if ctx.use_cached_dynamic_refs else None
                    ),
                    named_ranges=graph.named_ranges,
                    named_range_ranges=graph.named_range_ranges,
                    max_range_cells=max_range_cells,
                    blank_rects=ctx.blank_rects or None,
                )

            try:
                inst = instantiate_shape_precedents(
                    tpl,
                    host_row=host_row,
                    host_col=host_col,
                    host_sheet=sheet,
                    expand_ranges=expand_ranges,
                    max_range_cells=max_range_cells,
                    sheet_bounds=graph.sheet_bounds,
                    sheet_order=graph.sheet_order,
                    lookup_index_resolver=lookup_resolver,
                )
            except ValueError as exc:
                raise WorkbookContextRequiredError(f"range expansion failed: {exc}") from exc

            missing_list: list[str] = [
                str(dep_key) for dep_key in inst.direct_edges if str(dep_key) not in graph._nodes
            ]
            if inst.range_edges:
                coverage = NodeCoverageIndex(graph._nodes, blank_rects=ctx.blank_rects)
                for _rk, (_g, rect) in inst.range_edges.items():
                    missing_list.extend(coverage.missing_members(rect))
            if missing_list:
                missing_sorted = sorted(set(missing_list))
                raise WorkbookContextRequiredError(
                    f"{nk} formula refs missing subgraph cells: {', '.join(missing_sorted)}; "
                    "pass workbook= to materialize newly referenced cells"
                )

            edges = [
                (str(dep_key), guard, EdgeProvenance(causes=cause))
                for dep_key, (guard, cause) in inst.direct_edges.items()
            ]
            range_edges = [
                (rk, guard, STATIC_RANGE_PROVENANCE)
                for rk, (guard, _rect) in inst.range_edges.items()
            ]
            return tuple(edges), tuple(range_edges)

    deps, range_keys, member_keys, whole_ref_reason = _static_dep_keys(
        normalized,
        current_sheet=sheet,
        named_ranges=named_ranges,
        named_range_ranges=named_range_ranges,
        sheet_bounds=graph.sheet_bounds,
        max_range_cells=max_range_cells,
        expand_ranges=expand_ranges,
    )
    if whole_ref_reason is not None:
        raise WorkbookContextRequiredError(whole_ref_reason)

    missing = sorted(dep for dep in (set(deps) | member_keys) if dep not in graph._nodes)
    if missing:
        raise WorkbookContextRequiredError(
            f"{nk} formula refs missing subgraph cells: {', '.join(missing)}; "
            "pass workbook= to materialize newly referenced cells"
        )

    edges_fb: list[tuple[NodeKey, GuardExpr | None, EdgeProvenance | None]] = []
    for dep_key, cause in deps.items():
        edges_fb.append((dep_key, None, EdgeProvenance(causes=cause)))
    range_edges_fb: list[tuple[RangeKey, GuardExpr | None, EdgeProvenance | None]] = [
        (rk, None, STATIC_RANGE_PROVENANCE) for rk in range_keys
    ]
    return tuple(edges_fb), tuple(range_edges_fb)


def _dynamic_ref_requires_workbook(
    formula: str,
    current_sheet: str,
    current_a1: str,
    *,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    normalizer: FormulaNormalizer,
) -> str | None:
    calls = _find_function_calls_with_spans(formula, _DYNAMIC_REF_FNS)
    if not calls:
        return None
    try:
        static_calls = parse_dynamic_range_refs_with_spans(
            formula,
            current_sheet=current_sheet,
            current_cell_a1=current_a1,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            normalizer=normalizer,
            value_resolver=None,
        )
        static_ok = {span for _s, _e, span, _a in static_calls}
    except ValueError:
        static_ok = set()

    needing: list[str] = []
    for fn_name, inner, span in calls:
        if fn_name == "INDEX" and not _index_row_col_non_literal(inner):
            continue
        if span in static_ok:
            continue
        needing.append(fn_name)
    if not needing:
        return None
    names = "/".join(sorted(set(needing)))
    return (
        f"formula contains {names} that require dynamic resolution; "
        "pass workbook= (and use_cached_dynamic_refs=True or dynamic_refs=...) "
        "to re-extract"
    )


def _index_row_col_non_literal(inner: str) -> bool:
    idx_args = _split_function_args(inner)
    if idx_args is None or len(idx_args) < 2:
        return False
    for j, idx_arg in enumerate(idx_args):
        if j == 0:
            continue
        try:
            float(idx_arg.strip())
        except ValueError:
            return True
    return False


def _unknown_defined_name(
    formula: str,
    named_ranges: Mapping[str, tuple[str, str]],
    named_range_ranges: Mapping[str, tuple[str, str, str]],
) -> str | None:
    formula = mask_string_literals(formula)
    for match in DEFINED_NAME_TOKEN_RE.finditer(formula):
        token = match.group("name")
        if token is None:
            continue
        rest = formula[match.end() :].lstrip()
        if rest.startswith("("):
            continue
        if token.upper() in _BOOL_TOKENS:
            continue
        if _CELL_LIKE_TOKEN_RE.fullmatch(token):
            continue
        if token in named_ranges or token in named_range_ranges:
            continue
        return token
    return None


def _static_dep_keys(
    formula: str,
    *,
    current_sheet: str,
    named_ranges: dict[str, tuple[str, str]],
    named_range_ranges: dict[str, tuple[str, str, str]],
    sheet_bounds: dict[str, tuple[int, int]] | None,
    max_range_cells: int,
    expand_ranges: bool,
) -> tuple[dict[NodeKey, DependencyCause], list[RangeKey], set[NodeKey], str | None]:
    deps: dict[NodeKey, DependencyCause] = {}
    range_keys: list[RangeKey] = []
    seen_ranges: set[RangeKey] = set()
    member_keys: set[NodeKey] = set()
    masked = formula
    dyn_spans: list[tuple[int, int]] = []
    try:
        static_dyn = parse_dynamic_range_refs_with_spans(
            formula,
            current_sheet=current_sheet,
            named_ranges=named_ranges,
            named_range_ranges=named_range_ranges,
            value_resolver=None,
        )
    except ValueError:
        static_dyn = []
    for start, end, span, arg_refs in static_dyn:
        dyn_spans.append(span)
        sheet = start.sheet if start.sheet is not None else current_sheet
        cause = DependencyCause.dynamic_offset
        try:
            for dep_sheet, dep_a1 in expand_range_ref(
                start=start,
                end=end,
                default_sheet=sheet,
                max_cells=max_range_cells,
                sheet_bounds=sheet_bounds,
            ):
                deps[format_key(dep_sheet, dep_a1)] = cause
        except ValueError as exc:
            return {}, [], set(), f"dynamic range expansion failed: {exc}"
        for ref in arg_refs:
            arg_sheet = ref.sheet if ref.sheet is not None else current_sheet
            deps[format_key(arg_sheet, f"{ref.column}{ref.row}")] = cause
    masked = mask_spans(masked, dyn_spans)
    masked = mask_ref_only_function_calls(masked)
    masked = mask_string_literals(masked)

    def _record_static_range(pairs: list[tuple[str, str]]) -> None:
        if not pairs:
            return
        if len(pairs) == 1:
            dep_sheet, dep_a1 = pairs[0]
            k = format_key(dep_sheet, dep_a1)
            deps[k] = deps.get(k, DependencyCause(0)) | DependencyCause.static_range
            return
        first_sheet, first_a1 = pairs[0]
        _last_sheet, last_a1 = pairs[-1]
        rk = RangeKey(format_range_key(first_sheet, first_a1, last_a1))
        if rk not in seen_ranges:
            seen_ranges.add(rk)
            range_keys.append(rk)
        for dep_sheet, dep_a1 in pairs:
            member_keys.add(format_key(dep_sheet, dep_a1))

    if expand_ranges:
        for start, end, _span in parse_range_refs_with_spans(masked):
            sheet = start.sheet if start.sheet is not None else current_sheet
            if start.range_kind in {"whole_column", "whole_row"} and (
                not sheet_bounds or sheet not in sheet_bounds
            ):
                return (
                    {},
                    [],
                    set(),
                    f"whole-column/row ref on {sheet!r} requires sheet_bounds or workbook=",
                )
            try:
                pairs = expand_range_ref(
                    start=start,
                    end=end,
                    default_sheet=sheet,
                    max_cells=max_range_cells,
                    sheet_bounds=sheet_bounds,
                )
            except ValueError as exc:
                return {}, [], set(), f"range expansion failed: {exc}"
            _record_static_range(pairs)

    for ref, _span in parse_standalone_cell_refs_with_spans(masked):
        sh = ref.sheet if ref.sheet is not None else current_sheet
        key = format_key(sh, f"{ref.column}{ref.row}")
        deps[key] = deps.get(key, DependencyCause(0)) | DependencyCause.direct_ref

    for match in DEFINED_NAME_TOKEN_RE.finditer(masked):
        token = match.group("name")
        if token is None:
            continue
        rest = masked[match.end() :].lstrip()
        if rest.startswith("(") or token.upper() in _BOOL_TOKENS:
            continue
        if _CELL_LIKE_TOKEN_RE.fullmatch(token):
            continue
        resolved = named_ranges.get(token)
        if resolved is not None:
            key = format_key(resolved[0], resolved[1])
            deps[key] = deps.get(key, DependencyCause(0)) | DependencyCause.direct_ref
            continue
        resolved_range = named_range_ranges.get(token)
        if resolved_range is not None and expand_ranges:
            rsh, start_a1, end_a1 = resolved_range
            start_col, start_row = fastpyxl.utils.cell.coordinate_from_string(start_a1)
            end_col, end_row = fastpyxl.utils.cell.coordinate_from_string(end_a1)
            pairs = expand_range(
                sheet=rsh,
                start_col=start_col,
                start_row=int(start_row),
                end_col=end_col,
                end_row=int(end_row),
                max_cells=max_range_cells,
            )
            _record_static_range(pairs)

    return deps, range_keys, member_keys, None
