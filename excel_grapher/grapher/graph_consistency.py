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
"""

from __future__ import annotations

from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass
from enum import StrEnum
from typing import TYPE_CHECKING

from fastpyxl.utils.cell import (
    column_index_from_string,
    coordinate_from_string,
    get_column_letter,
)

from excel_grapher.core.address_keys import (
    format_key,
    format_range_key,
    normalize_key,
    parse_address,
)
from excel_grapher.core.addressing import (
    EXCEL_MAX_COL,
    EXCEL_MAX_ROW,
    resize_criteria_target_range,
)
from excel_grapher.core.cell_types import CellType, CellTypeEnvDict
from excel_grapher.core.excel_function_meta import ref_only_function_names
from excel_grapher.core.excel_function_names import normalize_excel_function_name
from excel_grapher.core.formula_ast import (
    AstNode,
    BinaryOpNode,
    CellRefNode,
    FunctionCallNode,
    NumberNode,
    RangeNode,
    UnaryOpNode,
    WholeColumnNode,
    WholeRowNode,
    resolve_cell_ref,
    resolve_whole_column_ref,
    resolve_whole_row_ref,
)
from excel_grapher.core.range_shorthand import (
    expand_whole_column_span_deps,
    expand_whole_row_span_deps,
    resolve_whole_column_span,
    resolve_whole_row_span,
)
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.dependency_provenance import DependencyCause, EdgeProvenance
from excel_grapher.grapher.lookup_index import LookupIndexContext, LookupIndexResolver
from excel_grapher.grapher.node import NodeKey
from excel_grapher.grapher.parser import (
    DEFAULT_MAX_RANGE_CELLS,
    expand_lookup_table_lines,
    expand_range,
)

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

    for key, node in nodes.items():
        deps = graph.get_dependencies(key)
        has_outgoing = bool(deps)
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
            deps,
            add,
            lookup_resolver=lookup_resolver,
            max_range_cells=ctx.max_range_cells,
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
    deps: frozenset[NodeKey],
    add: Callable[[GraphConsistencyIssue], None],
    *,
    lookup_resolver: LookupIndexResolver,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
) -> None:
    if node.formula_ast is None:
        return
    host_has_dynamic = _formula_has_dynamic_call(node.formula_ast)
    expected = _expected_formula_ref_keys(
        graph,
        node,
        key,
        add,
        lookup_resolver=lookup_resolver,
        max_range_cells=max_range_cells,
    )
    for dest in sorted(expected - deps):
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.missing_formula_edge,
                node=key,
                from_key=key,
                to_key=dest,
                message=f"{key} formula refs {dest} but has no outgoing edge",
            )
        )
    for dest in sorted(deps):
        if dest in expected:
            continue
        provenance = graph.get_edge_attrs(key, dest).provenance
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


def _expected_formula_ref_keys(
    graph: DependencyGraph,
    node: Node,
    key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
    *,
    lookup_resolver: LookupIndexResolver,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
) -> set[NodeKey]:
    ast = node.formula_ast
    if ast is None:
        return set()
    anchor = str(node.address or key)
    expected: set[NodeKey] = set()
    for leaf, lookup, criteria_pair in _iter_static_address_leaves(
        ast, anchor=anchor, lookup_resolver=lookup_resolver
    ):
        if criteria_pair is not None:
            expected.update(
                _keys_for_criteria_pair(
                    graph,
                    criteria_pair[0],
                    criteria_pair[1],
                    anchor=anchor,
                    host_key=key,
                    add=add,
                )
            )
            continue
        assert leaf is not None
        if lookup is not None:
            expected.update(
                _lookup_table_keys(
                    graph,
                    leaf,
                    lookup,
                    anchor=anchor,
                    host_key=key,
                    add=add,
                    max_range_cells=max_range_cells,
                )
            )
            continue
        expected.update(_keys_for_address_leaf(graph, leaf, anchor=anchor, host_key=key, add=add))
    return expected


@dataclass(frozen=True, slots=True)
class _LookupSelection:
    """Narrowed `HLOOKUP`/`VLOOKUP` table selection for consistency checking."""

    fn: str
    indices: frozenset[int]


_AddressLeaf = CellRefNode | RangeNode | WholeColumnNode | WholeRowNode
_CriteriaPair = tuple[_AddressLeaf, _AddressLeaf]


def _lookup_table_keys(
    graph: DependencyGraph,
    leaf: _AddressLeaf,
    lookup: _LookupSelection,
    *,
    anchor: str,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
) -> set[NodeKey]:
    """Resolve narrowed `HLOOKUP`/`VLOOKUP` table keys directly from geometry (#1027, #1171).

    Never materializes skipped columns or rows.
    """
    is_whole_axis = False
    try:
        match leaf:
            case RangeNode():
                start = normalize_key(resolve_cell_ref(leaf.start_ref, anchor))
                end = normalize_key(resolve_cell_ref(leaf.end_ref, anchor))
                start_sheet, start_a1 = parse_address(start)
                end_sheet, end_a1 = parse_address(end)
                if start_sheet != end_sheet:
                    add(
                        GraphConsistencyIssue(
                            kind=GraphConsistencyKind.unresolved_formula_ref,
                            node=host_key,
                            from_key=host_key,
                            message=(
                                f"{host_key} range spans sheets {start_sheet!r} and {end_sheet!r}"
                            ),
                        )
                    )
                    return set()
                c1_s, r1 = coordinate_from_string(start_a1)
                c2_s, r2 = coordinate_from_string(end_a1)
                c1, c2 = column_index_from_string(c1_s), column_index_from_string(c2_s)
                rng = ExcelRange(
                    start_sheet,
                    min(int(r1), int(r2)),
                    min(c1, c2),
                    max(int(r1), int(r2)),
                    max(c1, c2),
                )
            case WholeColumnNode():
                is_whole_axis = True
                sheet, start_letter, end_letter = resolve_whole_column_ref(leaf, anchor)
                bounds = graph.sheet_bounds
                if not bounds or sheet not in bounds:
                    add(
                        GraphConsistencyIssue(
                            kind=GraphConsistencyKind.unbounded_whole_ref,
                            node=host_key,
                            from_key=host_key,
                            message=(
                                f"{host_key} whole-column ref "
                                f"{format_range_key(sheet, start_letter, end_letter)} "
                                "requires sheet_bounds"
                            ),
                        )
                    )
                    return set()
                rng = resolve_whole_column_span(sheet, start_letter, end_letter, bounds)
            case WholeRowNode():
                is_whole_axis = True
                sheet, start_row, end_row = resolve_whole_row_ref(leaf, anchor)
                bounds = graph.sheet_bounds
                if not bounds or sheet not in bounds:
                    add(
                        GraphConsistencyIssue(
                            kind=GraphConsistencyKind.unbounded_whole_ref,
                            node=host_key,
                            from_key=host_key,
                            message=(
                                f"{host_key} whole-row ref "
                                f"{format_range_key(sheet, str(start_row), str(end_row))} "
                                "requires sheet_bounds"
                            ),
                        )
                    )
                    return set()
                rng = resolve_whole_row_span(sheet, start_row, end_row, bounds)
            case _:
                return set()
    except ValueError as exc:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.unresolved_formula_ref,
                node=host_key,
                from_key=host_key,
                message=f"{host_key} formula ref could not be resolved: {exc}",
            )
        )
        return set()

    try:
        pairs = expand_lookup_table_lines(
            rng,
            fn=lookup.fn,
            indices=lookup.indices,
            max_cells=max_range_cells,
            enforce_max_cells=not is_whole_axis,
        )
    except ValueError as exc:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.range_too_large,
                node=host_key,
                from_key=host_key,
                message=f"{host_key} range exceeds expansion budget: {exc}",
            )
        )
        return set()

    return {format_key(sheet, a1) for sheet, a1 in pairs}


def _lookup_selection(
    node: FunctionCallNode,
    *,
    anchor: str,
    lookup_resolver: LookupIndexResolver,
) -> _LookupSelection | None:
    """Return a `_LookupSelection` when `HLOOKUP`/`VLOOKUP` narrows under the build tiers."""
    name = normalize_excel_function_name(node.name)
    if name not in {"HLOOKUP", "VLOOKUP"} or len(node.args) not in (3, 4):
        return None
    indices = lookup_resolver.resolve_index_ast(node.args[2], anchor=anchor)
    if indices is None:
        return None
    return _LookupSelection(fn=name, indices=indices)


def _ast_contains_function_call(node: AstNode) -> bool:
    """Return True if `node` is or contains any `FunctionCallNode`."""
    match node:
        case FunctionCallNode():
            return True
        case BinaryOpNode(left=left, right=right):
            return _ast_contains_function_call(left) or _ast_contains_function_call(right)
        case UnaryOpNode(operand=operand):
            return _ast_contains_function_call(operand)
        case _:
            return False


def _iter_static_address_leaves(
    node: AstNode,
    *,
    anchor: str,
    lookup_resolver: LookupIndexResolver,
    dynamic_mask: bool = False,
) -> Iterator[tuple[_AddressLeaf | None, _LookupSelection | None, _CriteriaPair | None]]:
    """Yield address leaves extraction would record as static formula refs.

    CellRefs inside OFFSET/INDIRECT/dynamic INDEX still count (argument
    refs). Range and whole-column/row leaves inside those calls are masked,
    matching builder extraction. Ref-only `ROW`/`COLUMN`/`ROWS`/`COLUMNS`
    calls without nested function calls are skipped, matching
    `mask_ref_only_function_calls`. A leaf that is the table of an
    H/VLOOKUP is paired with its `_LookupSelection`. Three-argument
    SUMIF/AVERAGEIF calls with static worksheet references yield a
    `CriteriaPair` so target resizing matches builder extraction.
    """
    match node:
        case CellRefNode():
            yield node, None, None
        case RangeNode() | WholeColumnNode() | WholeRowNode() if dynamic_mask:
            return
        case RangeNode() | WholeColumnNode() | WholeRowNode():
            yield node, None, None
        case BinaryOpNode(left=left, right=right):
            yield from _iter_static_address_leaves(
                left, anchor=anchor, lookup_resolver=lookup_resolver, dynamic_mask=dynamic_mask
            )
            yield from _iter_static_address_leaves(
                right, anchor=anchor, lookup_resolver=lookup_resolver, dynamic_mask=dynamic_mask
            )
        case UnaryOpNode(operand=operand):
            yield from _iter_static_address_leaves(
                operand,
                anchor=anchor,
                lookup_resolver=lookup_resolver,
                dynamic_mask=dynamic_mask,
            )
        case FunctionCallNode(args=args):
            name = normalize_excel_function_name(node.name)
            if name in ref_only_function_names() and not any(
                _ast_contains_function_call(arg) for arg in args
            ):
                return
            nested = dynamic_mask or _masks_static_ranges(node)
            if (
                not nested
                and name in {"SUMIF", "AVERAGEIF"}
                and len(args) == 3
                and isinstance(args[0], CellRefNode | RangeNode | WholeColumnNode | WholeRowNode)
                and isinstance(args[2], CellRefNode | RangeNode | WholeColumnNode | WholeRowNode)
            ):
                yield None, None, (args[0], args[2])
                yield from _iter_static_address_leaves(
                    args[1], anchor=anchor, lookup_resolver=lookup_resolver, dynamic_mask=nested
                )
                return
            lookup = _lookup_selection(node, anchor=anchor, lookup_resolver=lookup_resolver)
            for i, arg in enumerate(args):
                if (
                    i == 1
                    and lookup is not None
                    and not nested
                    and isinstance(arg, RangeNode | WholeColumnNode | WholeRowNode)
                ):
                    yield arg, lookup, None
                    continue
                yield from _iter_static_address_leaves(
                    arg, anchor=anchor, lookup_resolver=lookup_resolver, dynamic_mask=nested
                )
        case _:
            return


def _formula_has_dynamic_call(node: AstNode) -> bool:
    match node:
        case FunctionCallNode() if _masks_static_ranges(node):
            return True
        case FunctionCallNode(args=args):
            return any(_formula_has_dynamic_call(arg) for arg in args)
        case BinaryOpNode(left=left, right=right):
            return _formula_has_dynamic_call(left) or _formula_has_dynamic_call(right)
        case UnaryOpNode(operand=operand):
            return _formula_has_dynamic_call(operand)
        case _:
            return False


def _masks_static_ranges(node: FunctionCallNode) -> bool:
    name = normalize_excel_function_name(node.name)
    if name in {"OFFSET", "INDIRECT"}:
        return True
    if name == "INDEX":
        return _index_row_col_non_literal(node)
    return False


def _index_row_col_non_literal(node: FunctionCallNode) -> bool:
    if len(node.args) < 2:
        return False
    return any(not _is_numeric_literal(arg) for arg in node.args[1:])


def _is_numeric_literal(node: AstNode) -> bool:
    match node:
        case NumberNode():
            return True
        case UnaryOpNode(op=op, operand=operand) if op in {"+", "-"}:
            return _is_numeric_literal(operand)
        case _:
            return False


def _leaf_geometry(
    graph: DependencyGraph,
    leaf: _AddressLeaf,
    *,
    anchor: str,
    is_criteria: bool,
) -> ExcelRange | None:
    """Resolve a static AST leaf to `ExcelRange`, or `None` if unresolvable."""
    match leaf:
        case CellRefNode():
            resolved = normalize_key(resolve_cell_ref(leaf, anchor))
            sheet, a1 = parse_address(resolved)
            col_s, row = coordinate_from_string(a1)
            col = column_index_from_string(col_s)
            return ExcelRange(sheet, int(row), col, int(row), col)
        case RangeNode():
            start = normalize_key(resolve_cell_ref(leaf.start_ref, anchor))
            end = normalize_key(resolve_cell_ref(leaf.end_ref, anchor))
            s1, a1 = parse_address(start)
            s2, a2 = parse_address(end)
            if s1 != s2:
                return None
            c1_s, r1 = coordinate_from_string(a1)
            c2_s, r2 = coordinate_from_string(a2)
            c1, c2 = column_index_from_string(c1_s), column_index_from_string(c2_s)
            return ExcelRange(
                s1, min(int(r1), int(r2)), min(c1, c2), max(int(r1), int(r2)), max(c1, c2)
            )
        case WholeColumnNode():
            sheet, start_letter, end_letter = resolve_whole_column_ref(leaf, anchor)
            bounds = graph.sheet_bounds
            if bounds and sheet in bounds:
                return resolve_whole_column_span(sheet, start_letter, end_letter, bounds)
            if is_criteria:
                return None
            c1 = column_index_from_string(start_letter.upper())
            c2 = column_index_from_string(end_letter.upper())
            return ExcelRange(sheet, 1, min(c1, c2), EXCEL_MAX_ROW, max(c1, c2))
        case WholeRowNode():
            sheet, start_row, end_row = resolve_whole_row_ref(leaf, anchor)
            bounds = graph.sheet_bounds
            if bounds and sheet in bounds:
                return resolve_whole_row_span(sheet, start_row, end_row, bounds)
            if is_criteria:
                return None
            return ExcelRange(
                sheet, min(start_row, end_row), 1, max(start_row, end_row), EXCEL_MAX_COL
            )


def _expand_excel_range_keys(
    rng: ExcelRange,
    *,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
) -> set[NodeKey]:
    try:
        pairs = expand_range(
            sheet=rng.sheet,
            start_col=get_column_letter(rng.start_col),
            start_row=rng.start_row,
            end_col=get_column_letter(rng.end_col),
            end_row=rng.end_row,
            max_cells=DEFAULT_MAX_RANGE_CELLS,
        )
    except ValueError as exc:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.range_too_large,
                node=host_key,
                from_key=host_key,
                message=f"{host_key} range exceeds expansion budget: {exc}",
            )
        )
        return set()
    return {format_key(sheet, a1) for sheet, a1 in pairs}


def _keys_for_criteria_pair(
    graph: DependencyGraph,
    crit_leaf: _AddressLeaf,
    target_leaf: _AddressLeaf,
    *,
    anchor: str,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
) -> set[NodeKey]:
    """Resolve static `(criteria_range, sum/average_range)` with top-left resizing."""
    try:
        crit_geom = _leaf_geometry(graph, crit_leaf, anchor=anchor, is_criteria=True)
        target_geom = _leaf_geometry(graph, target_leaf, anchor=anchor, is_criteria=False)
    except ValueError:
        crit_geom = None
        target_geom = None
    if crit_geom is None or target_geom is None:
        return _keys_for_address_leaf(
            graph, crit_leaf, anchor=anchor, host_key=host_key, add=add
        ) | _keys_for_address_leaf(graph, target_leaf, anchor=anchor, host_key=host_key, add=add)
    try:
        eff_crit, eff_target = resize_criteria_target_range(crit_geom, target_geom)
    except ValueError:
        return _keys_for_address_leaf(
            graph, crit_leaf, anchor=anchor, host_key=host_key, add=add
        ) | _keys_for_address_leaf(graph, target_leaf, anchor=anchor, host_key=host_key, add=add)
    return _expand_excel_range_keys(
        eff_crit, host_key=host_key, add=add
    ) | _expand_excel_range_keys(eff_target, host_key=host_key, add=add)


def _keys_for_address_leaf(
    graph: DependencyGraph,
    leaf: CellRefNode | RangeNode | WholeColumnNode | WholeRowNode,
    *,
    anchor: str,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
) -> set[NodeKey]:
    try:
        match leaf:
            case CellRefNode():
                return {normalize_key(resolve_cell_ref(leaf, anchor))}
            case RangeNode():
                return _keys_for_range(graph, leaf, anchor=anchor, host_key=host_key, add=add)
            case WholeColumnNode():
                return _keys_for_whole_column(
                    graph, leaf, anchor=anchor, host_key=host_key, add=add
                )
            case WholeRowNode():
                return _keys_for_whole_row(graph, leaf, anchor=anchor, host_key=host_key, add=add)
    except ValueError as exc:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.unresolved_formula_ref,
                node=host_key,
                from_key=host_key,
                message=f"{host_key} formula ref could not be resolved: {exc}",
            )
        )
        return set()
    return set()


def _keys_for_range(
    graph: DependencyGraph,
    leaf: RangeNode,
    *,
    anchor: str,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
) -> set[NodeKey]:
    start = normalize_key(resolve_cell_ref(leaf.start_ref, anchor))
    end = normalize_key(resolve_cell_ref(leaf.end_ref, anchor))
    start_sheet, start_a1 = parse_address(start)
    end_sheet, end_a1 = parse_address(end)
    if start_sheet != end_sheet:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.unresolved_formula_ref,
                node=host_key,
                from_key=host_key,
                message=(f"{host_key} range spans sheets {start_sheet!r} and {end_sheet!r}"),
            )
        )
        return set()
    start_col, start_row = coordinate_from_string(start_a1)
    end_col, end_row = coordinate_from_string(end_a1)
    try:
        pairs = expand_range(
            sheet=start_sheet,
            start_col=start_col,
            start_row=int(start_row),
            end_col=end_col,
            end_row=int(end_row),
            max_cells=DEFAULT_MAX_RANGE_CELLS,
        )
    except ValueError as exc:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.range_too_large,
                node=host_key,
                from_key=host_key,
                message=f"{host_key} range exceeds expansion budget: {exc}",
            )
        )
        return set()
    return {format_key(sheet, a1) for sheet, a1 in pairs}


def _keys_for_whole_column(
    graph: DependencyGraph,
    leaf: WholeColumnNode,
    *,
    anchor: str,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
) -> set[NodeKey]:
    sheet, start_letter, end_letter = resolve_whole_column_ref(leaf, anchor)
    bounds = graph.sheet_bounds
    if not bounds or sheet not in bounds:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.unbounded_whole_ref,
                node=host_key,
                from_key=host_key,
                message=(
                    f"{host_key} whole-column ref "
                    f"{format_range_key(sheet, start_letter, end_letter)} "
                    "requires sheet_bounds"
                ),
            )
        )
        return set()
    pairs = expand_whole_column_span_deps(sheet, start_letter, end_letter, bounds)
    return {format_key(dep_sheet, a1) for dep_sheet, a1 in pairs}


def _keys_for_whole_row(
    graph: DependencyGraph,
    leaf: WholeRowNode,
    *,
    anchor: str,
    host_key: NodeKey,
    add: Callable[[GraphConsistencyIssue], None],
) -> set[NodeKey]:
    sheet, start_row, end_row = resolve_whole_row_ref(leaf, anchor)
    bounds = graph.sheet_bounds
    if not bounds or sheet not in bounds:
        add(
            GraphConsistencyIssue(
                kind=GraphConsistencyKind.unbounded_whole_ref,
                node=host_key,
                from_key=host_key,
                message=(
                    f"{host_key} whole-row ref "
                    f"{format_range_key(sheet, str(start_row), str(end_row))} "
                    "requires sheet_bounds"
                ),
            )
        )
        return set()
    pairs = expand_whole_row_span_deps(sheet, start_row, end_row, bounds)
    return {format_key(dep_sheet, a1) for dep_sheet, a1 in pairs}
