"""Fail-closed formula/edge consistency checks for `DependencyGraph`.

Projection primitives (`set_node_formula`, `remove_node`) do not rewire
edges. Codegen and `to_networkx` trust the stored edge set, so a projected
graph whose formulas and edges disagree can emit quietly wrong artifacts.

This module only *detects* disagreement. It never rewrites the graph.

Unlabeled edges count as static formula-ref claims unless the host formula
contains `OFFSET`, `INDIRECT`, or dynamic `INDEX`. Range interiors of those
calls are not treated as static extraction edges. Resolve failures, ranges
over `max_cells`, and whole-column/row refs without `sheet_bounds` are
reported as issues rather than skipped.

Static AST traversal is shared with `ast_precedents.py`. Formula static ranges
are validated directly against stored `get_range_dependencies` in O(1) without
expanding ranges to member cells, while still accepting legacy expanded direct
cell edges.
"""

from __future__ import annotations

from collections.abc import Callable, Iterable
from dataclasses import dataclass
from enum import StrEnum
from typing import TYPE_CHECKING

from fastpyxl.utils.cell import column_index_from_string

from excel_grapher.core.address_keys import RangeKey, format_key
from excel_grapher.core.cell_types import CellType, CellTypeEnvDict
from excel_grapher.core.formula_ast import AstNode
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.ast_precedents import (
    ShapePrecedentTemplate,
    _format_canonical_cell,
    compile_shape_precedents,
    iter_static_consistency_expectations,
)
from excel_grapher.grapher.blank_ranges import cell_in_blank_ranges
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.lookup_index import LookupIndexContext, LookupIndexResolver
from excel_grapher.grapher.node import NodeKey
from excel_grapher.grapher.parser import DEFAULT_MAX_RANGE_CELLS
from excel_grapher.grapher.range_index import parse_cell_key_coords, range_key_to_rect

if TYPE_CHECKING:
    from excel_grapher.grapher.graph import DependencyGraph
    from excel_grapher.grapher.node import Node

__all__ = [
    "GraphConsistencyError",
    "GraphConsistencyIssue",
    "GraphConsistencyKind",
    "collect_graph_consistency_issues",
    "validate_graph_consistency",
]

_FORMULA_REF_CAUSES = DependencyCause.direct_ref | DependencyCause.static_range
_DYNAMIC_CAUSES = (
    DependencyCause.dynamic_offset
    | DependencyCause.dynamic_indirect
    | DependencyCause.dynamic_index
)


class GraphConsistencyKind(StrEnum):
    """Kind of formula/edge/flag disagreement."""

    missing_formula_edge = "missing_formula_edge"
    extra_formula_edge = "extra_formula_edge"
    edge_from_missing_node = "edge_from_missing_node"
    edge_to_missing_node = "edge_to_missing_node"
    leaf_flag_mismatch = "leaf_flag_mismatch"
    formula_flag_mismatch = "formula_flag_mismatch"
    unresolved_formula_ref = "unresolved_formula_ref"
    range_too_large = "range_too_large"
    unbounded_whole_ref = "unbounded_whole_ref"


_ERROR_KIND_MAP: dict[str, GraphConsistencyKind] = {
    "unresolved_formula_ref": GraphConsistencyKind.unresolved_formula_ref,
    "range_too_large": GraphConsistencyKind.range_too_large,
    "unbounded_whole_ref": GraphConsistencyKind.unbounded_whole_ref,
}


@dataclass(frozen=True, slots=True)
class GraphConsistencyIssue:
    """One structured consistency failure.

    Attributes:
        kind: Disagreement class.
        node: Host node for flag issues, when applicable.
        from_key: Edge source, when applicable.
        to_key: Edge target, when applicable.
        message: Human-readable description.
    """

    kind: GraphConsistencyKind
    node: NodeKey | None = None
    from_key: NodeKey | None = None
    to_key: NodeKey | None = None
    message: str = ""


class GraphConsistencyError(ValueError):
    """Raised when `validate_consistency` finds formula/edge disagreement."""

    def __init__(self, issues: tuple[GraphConsistencyIssue, ...]) -> None:
        self.issues = issues
        summary = "; ".join(issue.message for issue in issues) or "unknown disagreement"
        super().__init__(f"graph consistency check failed: {summary}")


def _cell_in_rect(sheet: str, row: int, col: int, rect: ExcelRange) -> bool:
    return (
        sheet == rect.sheet
        and rect.start_row <= row <= rect.end_row
        and rect.start_col <= col <= rect.end_col
    )


def _cell_key_in_any_rect(cell_key: str, rects: list[ExcelRange]) -> bool:
    if not rects:
        return False
    coords = parse_cell_key_coords(cell_key)
    if coords is None:
        return False
    sheet, row, col = coords
    return any(_cell_in_rect(sheet, row, col, rect) for rect in rects)


def collect_graph_consistency_issues(
    graph: DependencyGraph,
) -> tuple[GraphConsistencyIssue, ...]:
    """Return structured disagreements without mutating `graph`."""
    issues: list[GraphConsistencyIssue] = []
    seen: set[tuple[str, str | None, str | None, str | None]] = set()

    def add(issue: GraphConsistencyIssue) -> None:
        key = (issue.kind.value, issue.node, issue.from_key, issue.to_key)
        if key in seen:
            return
        seen.add(key)
        issues.append(issue)

    nodes = graph._nodes
    sources: set[NodeKey] = set(nodes)
    if graph._staging:
        sources.update(graph._edges)
        sources.update(graph._reverse_edges)
        for dests in graph._reverse_edges.values():
            sources.update(dests)
    for src in sources:
        src_missing = src not in nodes
        for dst in graph._iter_direct_dep_keys(src):
            if src_missing:
                add(
                    GraphConsistencyIssue(
                        kind=GraphConsistencyKind.edge_from_missing_node,
                        from_key=src,
                        to_key=dst,
                        message=f"edge from missing node {src} to {dst}",
                    )
                )
            if dst not in nodes:
                add(
                    GraphConsistencyIssue(
                        kind=GraphConsistencyKind.edge_to_missing_node,
                        from_key=src,
                        to_key=dst,
                        message=f"edge from {src} to missing node {dst}",
                    )
                )

    if graph._staging and graph._range_edges:
        for src, rks in graph._range_edges.items():
            if src not in nodes:
                for rk in rks:
                    add(
                        GraphConsistencyIssue(
                            kind=GraphConsistencyKind.edge_from_missing_node,
                            from_key=src,
                            to_key=rk,
                            message=f"edge from missing node {src} to {rk}",
                        )
                    )

    reverse_dests: set[NodeKey] = set(nodes)
    if graph._staging:
        reverse_dests.update(graph._reverse_edges)
    for dst in reverse_dests:
        for src in graph._iter_direct_dependent_keys(dst):
            if graph._has_stored_edge(src, dst):
                continue
            if src not in nodes:
                add(
                    GraphConsistencyIssue(
                        kind=GraphConsistencyKind.edge_from_missing_node,
                        from_key=src,
                        to_key=dst,
                        message=f"edge from missing node {src} to {dst}",
                    )
                )
            if dst not in nodes:
                add(
                    GraphConsistencyIssue(
                        kind=GraphConsistencyKind.edge_to_missing_node,
                        from_key=src,
                        to_key=dst,
                        message=f"edge from {src} to missing node {dst}",
                    )
                )

    ctx = graph.lookup_index_context or LookupIndexContext()

    def _graph_cell_ast(addr: str) -> AstNode | None:
        target = graph.get_node(addr)
        if target is None or target.is_array_formula:
            return None
        return target.formula_ast

    def _graph_is_formula(addr: str) -> bool:
        target = graph.get_node(addr)
        return target is not None and target.has_formula

    def _graph_cached_value(sheet: str, a1: str) -> object | None:
        cell_key = format_key(sheet, a1)
        target = graph.get_node(cell_key)
        if target is not None and (not target.has_formula or target.value is not None):
            return target.value
        return ctx.cached_formula_values.get(cell_key)

    graph_ref_walk = (
        _GraphLookupRefWalk(graph, max_range_cells=ctx.max_range_cells)
        if ctx.dynamic_refs is not None
        else None
    )
    lookup_resolver = LookupIndexResolver(
        get_cell_ast=_graph_cell_ast,
        is_formula_cell=_graph_is_formula,
        dynamic_refs=ctx.dynamic_refs,
        use_cached_dynamic_refs=ctx.use_cached_dynamic_refs,
        resolve_cached_value=_graph_cached_value if ctx.use_cached_dynamic_refs else None,
        ref_walk=graph_ref_walk,
        named_ranges=graph.named_ranges,
        named_range_ranges=graph.named_range_ranges,
        max_range_cells=ctx.max_range_cells,
        blank_rects=ctx.blank_rects or None,
    )

    tpl_cache: dict[tuple[int, bool], ShapePrecedentTemplate] = {}
    range_rect_cache: dict[RangeKey, ExcelRange] = {}
    missing_range_cache: dict[RangeKey, tuple[str, ...]] = {}
    blank_rects = ctx.blank_rects

    def _rect_for_range_key(rk: RangeKey) -> ExcelRange:
        rect = range_rect_cache.get(rk)
        if rect is None:
            rect = range_key_to_rect(rk)
            range_rect_cache[rk] = rect
        return rect

    def _missing_members_for_range(rk: RangeKey, rect: ExcelRange) -> tuple[str, ...]:
        cached = missing_range_cache.get(rk)
        if cached is not None:
            return cached
        missing: list[str] = []
        sh = rect.sheet
        for rr in range(rect.start_row, rect.end_row + 1):
            for cc in range(rect.start_col, rect.end_col + 1):
                if blank_rects and cell_in_blank_ranges(sh, rr, cc, blank_rects):
                    continue
                mk = str(_format_canonical_cell(sh, rr, cc))
                if mk not in nodes:
                    missing.append(mk)
        res = tuple(missing)
        missing_range_cache[rk] = res
        return res

    for key, node in nodes.items():
        direct_deps = graph.get_direct_dependencies(key)
        range_deps = graph.get_range_dependencies(key)
        has_outgoing = bool(direct_deps) or bool(range_deps)
        if node.is_leaf == has_outgoing:
            add(
                GraphConsistencyIssue(
                    kind=GraphConsistencyKind.leaf_flag_mismatch,
                    node=key,
                    from_key=key,
                    message=(
                        f"{key} is_leaf={node.is_leaf} but outgoing edges "
                        f"{'exist' if has_outgoing else 'are absent'}"
                    ),
                )
            )
        if not node.has_formula and has_outgoing:
            add(
                GraphConsistencyIssue(
                    kind=GraphConsistencyKind.formula_flag_mismatch,
                    node=key,
                    from_key=key,
                    message=f"{key} has dependency edges but no formula",
                )
            )
        _add_formula_edge_issues(
            graph,
            node,
            key,
            direct_deps,
            range_deps,
            tpl_cache=tpl_cache,
            rect_for_range_key=_rect_for_range_key,
            missing_members_for_range=_missing_members_for_range,
            lookup_resolver=lookup_resolver,
            max_range_cells=ctx.max_range_cells,
            add=add,
        )

    issues.sort(
        key=lambda issue: (
            issue.kind.value,
            issue.from_key or issue.node or "",
            issue.to_key or "",
            issue.message,
        )
    )
    return tuple(issues)


class _GraphLookupRefWalk:
    """Graph-backed adapter providing the `DynamicRefWalkContext` interface for Tier B replay."""

    def __init__(self, graph: DependencyGraph, *, max_range_cells: int) -> None:
        self._graph = graph
        self._max_range_cells = max_range_cells
        self.shared_cell_type_cache: dict[str, CellType] = CellTypeEnvDict()

    def cell_formula(self, addr: str) -> str | None:
        node = self._graph.get_node(addr)
        if node is None or not node.has_formula:
            return None
        return node.normalized_formula or node.formula

    def cell_ast(self, addr: str) -> AstNode | None:
        node = self._graph.get_node(addr)
        if node is None or node.is_array_formula:
            return None
        return node.formula_ast

    def refs_in_formula_without_dynamic(self, formula_str: str, sheet_of_cell: str) -> set[str]:
        _ = (formula_str, sheet_of_cell)
        return set()

    def argument_subgraph_refs(self, argument_addrs: Iterable[str]) -> tuple[set[str], set[str]]:
        all_refs: set[str] = set()
        leaves: set[str] = set()
        to_visit = set(argument_addrs)
        while to_visit:
            addr = to_visit.pop()
            if addr in all_refs:
                continue
            all_refs.add(addr)
            node = self._graph.get_node(addr)
            if node is None or not node.has_formula:
                leaves.add(addr)
                continue
            to_visit.update(self._graph.get_dependencies(addr))
        return all_refs, leaves


def validate_graph_consistency(graph: DependencyGraph) -> None:
    """Raise `GraphConsistencyError` when `graph` is internally inconsistent."""
    issues = collect_graph_consistency_issues(graph)
    if issues:
        raise GraphConsistencyError(issues)


def _claims_formula_ref(provenance: EdgeProvenance | None, *, host_has_dynamic: bool) -> bool:
    """True when an outgoing edge should match a static formula CellRef/range.

    Unlabeled edges (`provenance` missing or empty) count as formula-ref
    claims unless the host formula contains OFFSET/INDIRECT/dynamic INDEX.
    Dynamic-only provenance is never a static formula-ref claim.
    """
    if provenance is not None:
        causes = provenance.causes
        if causes & _FORMULA_REF_CAUSES:
            return True
        if causes & _DYNAMIC_CAUSES:
            return False
    return not host_has_dynamic


def _add_formula_edge_issues(
    graph: DependencyGraph,
    node: Node,
    key: NodeKey,
    direct_deps: frozenset[NodeKey],
    range_deps: frozenset[RangeKey],
    *,
    tpl_cache: dict[tuple[int, bool], ShapePrecedentTemplate],
    rect_for_range_key: Callable[[RangeKey], ExcelRange],
    missing_members_for_range: Callable[[RangeKey, ExcelRange], tuple[str, ...]],
    lookup_resolver: LookupIndexResolver,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
    add: Callable[[GraphConsistencyIssue], None],
) -> None:
    ast = node.formula_ast
    if ast is None:
        return
    tkey = (id(ast), node.is_array_formula)
    tpl = tpl_cache.get(tkey)
    if tpl is None:
        tpl = compile_shape_precedents(ast, is_array_formula=node.is_array_formula)
        tpl_cache[tkey] = tpl

    host_has_dynamic = tpl.has_dynamic_calls
    if node.row is not None and node.column is not None and node.sheet is not None:
        host_sheet = node.sheet
        host_row = int(node.row)
        host_col = int(column_index_from_string(node.column))
    else:
        coords = parse_cell_key_coords(key)
        if coords is None:
            return
        host_sheet, host_row, host_col = coords
    expected_direct, expected_ranges, errors = iter_static_consistency_expectations(
        tpl,
        host_row=host_row,
        host_col=host_col,
        host_sheet=host_sheet,
        sheet_bounds=graph.sheet_bounds,
        max_range_cells=max_range_cells,
        sheet_order=graph.sheet_order,
        lookup_index_resolver=lookup_resolver,
    )

    for err_kind_name, err_msg in errors:
        add(
            GraphConsistencyIssue(
                kind=_ERROR_KIND_MAP[err_kind_name],
                node=key,
                from_key=key,
                message=f"{key} {err_msg}",
            )
        )

    nodes = graph._nodes
    stored_range_rects = [rect_for_range_key(rk) for rk in range_deps] if range_deps else []

    # 1) Expected direct cells: satisfied by direct edge OR any covering stored range edge
    # (when the target node is still materialized in the graph).
    for dest in sorted(expected_direct):
        dest_str = str(dest)
        if dest_str in direct_deps:
            continue
        if (
            stored_range_rects
            and dest_str in nodes
            and _cell_key_in_any_rect(dest_str, stored_range_rects)
        ):
            continue
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.missing_formula_edge,
                node=key,
                from_key=key,
                to_key=dest_str,
                message=f"{key} formula refs {dest_str} but has no outgoing edge",
            )
        )

    # 2) Expected static ranges: satisfied in O(1) by exact stored range edge (with a
    # once-per-unique-RangeKey node-presence check so removing an interior node fails
    # closed); fall back to per-member coverage check for legacy expanded graphs or
    # distinct covering ranges.
    expected_range_keys: set[RangeKey] = set()
    expected_rects: list[ExcelRange] = []
    for rk, rect in expected_ranges:
        expected_range_keys.add(rk)
        expected_rects.append(rect)
        if rk in range_deps:
            for missing_member in missing_members_for_range(rk, rect):
                if missing_member in direct_deps:
                    continue
                add(
                    GraphConsistencyIssue(
                        kind=GraphConsistencyKind.missing_formula_edge,
                        node=key,
                        from_key=key,
                        to_key=missing_member,
                        message=(
                            f"{key} formula refs {missing_member} but node is missing from graph"
                        ),
                    )
                )
            continue
        # Legacy expanded graph (or distinct covering range): verify every member cell.
        for r in range(rect.start_row, rect.end_row + 1):
            for c in range(rect.start_col, rect.end_col + 1):
                member_key = str(_format_canonical_cell(rect.sheet, r, c))
                if member_key in direct_deps:
                    continue
                if (
                    stored_range_rects
                    and member_key in nodes
                    and any(_cell_in_rect(rect.sheet, r, c, sr) for sr in stored_range_rects)
                ):
                    continue
                add(
                    GraphConsistencyIssue(
                        kind=GraphConsistencyKind.missing_formula_edge,
                        node=key,
                        from_key=key,
                        to_key=member_key,
                        message=f"{key} formula refs {member_key} but has no outgoing edge",
                    )
                )

    # 3) Extra stored range edges.
    for rk in sorted(range_deps):
        if rk in expected_range_keys:
            continue
        provenance = graph.get_range_edge_attrs(key, rk).provenance
        if not _claims_formula_ref(provenance, host_has_dynamic=host_has_dynamic):
            continue
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.extra_formula_edge,
                node=key,
                from_key=key,
                to_key=rk,
                message=f"{key} has formula-ref range edge to {rk} not present in formula",
            )
        )

    # 4) Extra stored direct edges.
    expected_direct_strs: set[str] = {str(ck) for ck in expected_direct}
    for dest in sorted(direct_deps):
        if dest in expected_direct_strs:
            continue
        if expected_rects and _cell_key_in_any_rect(dest, expected_rects):
            continue
        provenance = graph.get_direct_edge_attrs(key, dest).provenance
        if not _claims_formula_ref(provenance, host_has_dynamic=host_has_dynamic):
            continue
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.extra_formula_edge,
                node=key,
                from_key=key,
                to_key=dest,
                message=f"{key} has formula-ref edge to {dest} not present in formula",
            )
        )
