from __future__ import annotations

import array
import copy
import heapq
import warnings
from collections.abc import Callable, Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Literal, Protocol, SupportsIndex, runtime_checkable

if TYPE_CHECKING:
    from pathlib import Path

    from excel_grapher.core.cell_types import CellType
    from excel_grapher.series_bindings.domains import SeriesDomainIndex
    from excel_grapher.series_bindings.validation_domains import ValidationDomainSuggestion

    from .compression import IdentityTransitCompressionRecord, OptimalCompressionRecord
    from .dynamic_refs import DynamicRefConfig
    from .graph_consistency import GraphConsistencyIssue
    from .lookup_index import LookupIndexContext

from excel_grapher.core.address_keys import (
    CellKey,
    RangeKey,
    normalize_key,
    parse_address,
    parse_node_key,
    sort_node_keys,
)
from excel_grapher.core.cell_types import CellTypeEnv
from excel_grapher.core.formula_ast import (
    AstNode,
    BinaryOpNode,
    FunctionCallNode,
    RangeNode,
    UnaryOpNode,
    bind_axes,
    parse_formula_text,
    parse_preserving_axes_optional,
    rebase_relative_axes,
    replace_resolved_cell_ref,
    resolve_cell_ref,
    retarget_resolved_refs,
    unparse_normalized_formula,
)
from excel_grapher.core.formula_shape import FormulaShapeTable
from excel_grapher.core.types import ExcelRange

from .csr_adjacency import (
    CsrCscArrays,
    RangeCsrCscArrays,
    build_csr_csc,
    build_range_csr_csc,
    empty_range_csr_csc,
)
from .dependency_provenance import DependencyCause, EdgeProvenance, merge_edge_provenance
from .edge_meta import (
    DirectAndRangeMetaArrays,
    EdgeMetaArrays,
    EdgeMetaLookup,
    RangeEdgeMetaLookup,
    pack_direct_and_range_meta_ids,
    pack_edge_meta_ids,
)
from .graph_pickle import dumps_graph_blob, loads_graph_blob
from .guard import (
    And,
    Arith,
    CellRef,
    Compare,
    GuardConstraints,
    GuardExpr,
    Neg,
    Not,
    Or,
    RangeRef,
    guard_cell_keys,
    intern_guard,
    or_guard,
    rewrite_guard_aliases,
    rewrite_guard_keys,
)
from .guard import Literal as GuardLiteral
from .may_cycle import GuardConeAbstraction, identity_alias_map
from .node import Node, NodeKey, NodeView, copy_node, node_to_view
from .range_index import (
    RangeSpatialIndex,
    parse_cell_key_coords,
    parse_range_key_rect,
    range_key_to_rect,
)

# Sentinel so `set_node_ast(..., formula=None)` can clear the raw audit string
# while omitting `formula=` keeps the existing workbook formula.
_FORMULA_UNSET = object()

NodeHook = Callable[[NodeKey, Node], None]

EdgeKey = tuple[NodeKey, NodeKey]
RangeEdgeKey = tuple[NodeKey, RangeKey]


def _empty_uint32() -> array.array[int]:
    """Return an empty uint32 array for CSR field defaults."""
    return array.array("I")


def _empty_guard_intern() -> list[GuardExpr | None]:
    """Return a 1-based guard intern table whose index `0` slot is unused."""
    return [None]


def _empty_prov_intern() -> list[EdgeProvenance | None]:
    """Return a 1-based provenance intern table whose index `0` slot is unused."""
    return [None]


def _copy_adjacency(adjacency: dict[NodeKey, set[NodeKey]]) -> dict[NodeKey, set[NodeKey]]:
    """Copy neighbor sets, omitting empty entries."""
    return {key: set(neighbors) for key, neighbors in adjacency.items() if neighbors}


def _discard_adjacency(
    adjacency: dict[NodeKey, set[NodeKey]], key: NodeKey, neighbor: NodeKey
) -> None:
    """Remove `neighbor` from `key`'s set; drop the key when the set is empty."""
    neighbors = adjacency.get(key)
    if neighbors is None:
        return
    neighbors.discard(neighbor)
    if not neighbors:
        del adjacency[key]


def _discard_key_set(adjacency: dict[Any, set[Any]], key: Any, neighbor: Any) -> None:
    """Remove `neighbor` from `key`'s set; drop the key when the set is empty."""
    neighbors = adjacency.get(key)
    if neighbors is None:
        return
    neighbors.discard(neighbor)
    if not neighbors:
        del adjacency[key]


def _normalize_range_key_or_none(range_key: RangeKey | str) -> RangeKey | None:
    """Canonicalize `range_key` to a `RangeKey`, or return `None` if not a range."""
    try:
        parsed = parse_node_key(range_key)
    except ValueError:
        return None
    return parsed if isinstance(parsed, RangeKey) else None


def _guard_has_range_ref_covering_key(expr: GuardExpr, key: NodeKey) -> bool:
    """Return whether `expr` contains a `RangeRef` whose rectangle covers `key`."""
    coords = parse_cell_key_coords(key)
    if coords is None:
        return False
    sheet, row, col = coords
    stack: list[GuardExpr] = [expr]
    while stack:
        cur = stack.pop()
        if isinstance(cur, RangeRef):
            try:
                _parsed, rect = parse_range_key_rect(cur.key)
            except ValueError:
                return True
            if (
                rect.sheet == sheet
                and rect.start_row <= row <= rect.end_row
                and rect.start_col <= col <= rect.end_col
            ):
                return True
        elif isinstance(cur, (Compare, Arith)):
            stack.append(cur.left)
            stack.append(cur.right)
        elif isinstance(cur, (Not, Neg)):
            stack.append(cur.operand)
        elif isinstance(cur, (And, Or)):
            stack.extend(cur.operands)
    return False


def _or_merge_optional_guards(parts: list[GuardExpr | None]) -> GuardExpr | None:
    """OR-merge guards; `None` (unconditional) wins, matching `add_edge`."""
    if not parts:
        return None
    merged = parts[0]
    for part in parts[1:]:
        if merged is None or part is None:
            merged = None
        elif merged != part:
            merged = or_guard(merged, part)
    return intern_guard(merged) if merged is not None else None


@dataclass(frozen=True)
class EdgeAttrs:
    """Typed read-only container for dependency-edge attributes.

    Returned by `DependencyGraph.get_edge_attrs`. A missing edge yields an
    `EdgeAttrs` with all fields set to `None`.
    """

    guard: GuardExpr | None = None
    provenance: EdgeProvenance | None = None


@dataclass(frozen=True)
class CycleReport:
    """Result of cycle analysis."""

    has_must_cycles: bool
    has_may_cycles: bool
    must_cycles: list[set[NodeKey]]
    may_cycles: list[set[NodeKey]]
    example_must_cycle_path: list[NodeKey] | None = None
    example_may_cycle_path: list[NodeKey] | None = None


class CycleError(ValueError):
    """Raised when a cycle prevents computing evaluation order."""

    def __init__(self, message: str, cycle_path: list[NodeKey], is_must_cycle: bool):
        super().__init__(message)
        self.cycle_path = cycle_path
        self.is_must_cycle = is_must_cycle


class MaterializedEdgesRequiredError(RuntimeError):
    """Raised when a topology-dependent operation is called on an edge-less graph."""


def require_materialized_edges(graph: object, operation: str) -> None:
    """Raise `MaterializedEdgesRequiredError` if `graph` has `edges_materialized=False`."""
    if not getattr(graph, "edges_materialized", True):
        raise MaterializedEdgesRequiredError(
            f"{operation} requires materialized dependency edges, but this graph was built "
            "with materialize_edges=False. Rebuild with "
            "create_dependency_graph(..., materialize_edges=True) for topology queries, "
            "cycle analysis, compression, or export."
        )


@runtime_checkable
class GraphReadView(Protocol):
    """Read-only dependency-graph surface shared by graphs and projected views.

    Consumers that only read a graph (for example `to_networkx`,
    `to_web_viz_payload`, `CodeGenerator`, and `write_workbook`) can accept any
    object satisfying this protocol, including projected facades such as
    `ProjectionResult`, without depending on the concrete `DependencyGraph`
    type. It captures node iteration, node and edge lookups, key listings,
    leaf/formula/target classification, and evaluation order; mutation is
    intentionally excluded.
    """

    leaf_classification: dict[str, str] | None
    sheet_order: list[str] | None
    sheet_bounds: dict[str, tuple[int, int]] | None
    named_ranges: dict[str, tuple[str, str]] | None
    named_range_ranges: dict[str, tuple[str, str, str]] | None
    extracted_keys: frozenset[NodeKey] | None
    data_validations: tuple[ValidationDomainSuggestion, ...] | None
    edges_materialized: bool

    def __contains__(self, key: NodeKey) -> bool: ...

    def __iter__(self) -> Iterator[NodeKey]: ...

    def __len__(self) -> int: ...

    def keys(
        self,
        *,
        order: Literal["insertion", "lexical", "workbook"] = ...,
        source: Iterable[NodeKey] | None = ...,
    ) -> list[NodeKey]: ...

    def get_node(self, address: NodeKey) -> NodeView | None: ...

    def get_dependencies(self, address: NodeKey) -> frozenset[NodeKey]: ...

    def get_dependents(self, address: NodeKey) -> frozenset[NodeKey]: ...

    def get_direct_dependencies(self, address: NodeKey) -> frozenset[NodeKey]: ...

    def get_direct_dependents(self, address: NodeKey) -> frozenset[NodeKey]: ...

    def get_direct_edge_attrs(self, from_key: NodeKey, to_key: NodeKey) -> EdgeAttrs: ...

    def get_range_dependencies(self, address: NodeKey) -> frozenset[RangeKey]: ...

    def get_range_dependents(self, range_key: RangeKey | str) -> frozenset[NodeKey]: ...

    def get_range_edge_attrs(self, from_key: NodeKey, range_key: RangeKey | str) -> EdgeAttrs: ...

    def iter_direct_edges(self) -> Iterator[tuple[NodeKey, NodeKey, EdgeAttrs]]: ...

    def iter_range_edges(self) -> Iterator[tuple[NodeKey, RangeKey, EdgeAttrs]]: ...

    def iter_ranges(self) -> Iterator[RangeKey]: ...

    def range_members(self, range_key: RangeKey | str) -> frozenset[NodeKey]: ...

    def ranges_containing(self, address: NodeKey) -> frozenset[RangeKey]: ...

    def direct_edge_count(self) -> int: ...

    def range_edge_count(self) -> int: ...

    def range_count(self) -> int: ...

    def expanded_edge_count(self) -> int: ...

    def resolve_endpoint(self, address: NodeKey) -> NodeKey | None: ...

    def get_dependency_nodes(self, address: NodeKey) -> frozenset[NodeKey]: ...

    def get_edge_attrs(self, from_key: NodeKey, to_key: NodeKey) -> EdgeAttrs: ...

    def get_edge_guard(self, from_key: NodeKey, to_key: NodeKey) -> GuardExpr | None: ...

    def is_guarded(self, from_key: NodeKey, to_key: NodeKey) -> bool: ...

    def leaf_keys(self) -> list[NodeKey]: ...

    def formula_keys(self) -> list[NodeKey]: ...

    def target_keys(self) -> list[NodeKey]: ...

    def evaluation_order(
        self, *, strict: bool = ..., iterate_enabled: bool | None = ..., cell_type_env: Any = ...
    ) -> list[NodeKey]: ...

    def cycle_report(self, *, cell_type_env: Any = ...) -> CycleReport: ...


@dataclass
class DependencyGraph:
    """Mutable workbook dependency graph.

    Node identity is the canonical sheet-qualified cell address (`CellKey`).
    `get_node(key)` looks up that exact stored key.

    `get_dependencies` / `get_dependents` / `get_edge_attrs` return logical
    cell-level topology (expanding compact range edges lazily over `_nodes`).
    Stored direct edges and stored cell-to-range hyperedges remain independently
    addressable via `get_direct_*` / `get_range_*` / `iter_direct_edges` /
    `iter_range_edges`. Topology is uint32 CSR+CSC after `rebuild_adjacency`;
    `_edges` / `_reverse_edges` and `_range_edges` / `_range_reverse_edges` are
    mutation staging buffers and are empty once compact. Edge guards and
    provenance are nnz-parallel intern-id arrays sharing `_guard_exprs` and
    `_provenances` beside CSR; `_guards` / `_edge_provenance` and
    `_range_guards` / `_range_provenance` are the same kind of staging buffers
    and are empty once compact. Missing adjacency is empty (no per-node empty
    `set()`). `resolve_endpoint` / `get_dependency_nodes` resolve to stored
    cell keys when present (evaluation order, export, codegen). Rebuild drops
    non-node endpoints.

    `formula_shapes` is an optional acceleration overlay from
    `warm_formula_shapes` (unset by default). `Node.formula_ast` is
    authoritative; eval and codegen fall back to AST when the overlay is
    missing. Compression, formula rewrite, and JSON/pickle load drop it
    (`None`). Callers who want shapes again must rewarm; a live
    `FormulaEvaluator` does not pick up a rewarm automatically.

    `data_validations` is the worksheet data-validation set extracted for
    cells this graph materialized (`None` when validations were not extracted,
    such as on a manually constructed `DependencyGraph()`). Compiled rules
    keep the domain from `suggest_validation_domains`; unsupported rules keep
    the original worksheet rule so write-back can emit them. Removing an entry
    drops that rule on the next `write_workbook` (both clean-room and
    in-place/template), and setting `data_validations = ()` clears all
    on-graph worksheet validations. `remove_node` drops the vacated cell's
    stored validations (`extracted_keys` still tracks the vacated cell so
    in-place write-back clears it on disk), and `move_node` relocates stored
    validations to the destination cell.
    `edges_materialized` is True for standard dependency graphs and False for
    node-only graphs built with `create_dependency_graph(..., materialize_edges=False)`
    for lazy `FormulaEvaluator` execution. On an edge-less graph (`edges_materialized=False`),
    `edge_count()` returns `0` and topology-dependent operations (`get_dependencies`,
    `get_dependents`, `get_dependency_nodes`, `get_edge_attrs`, `get_edge_guard`,
    `is_guarded`, `add_edge`, `roots`, `cycle_report`, `evaluation_order`,
    `compress_identity_transits`, `compress_optimal`, `move_node`,
    `replace_node_formula`, `consistency_issues`, `validate_consistency`, and
    topology-based exporters/visualizers) raise `MaterializedEdgesRequiredError`.
    """

    _nodes: dict[NodeKey, Node] = field(default_factory=dict)
    # Staging adjacency (authoritative while `_staging` is True). Missing key
    # means no neighbors. Emptied after `rebuild_adjacency`.
    _edges: dict[NodeKey, set[NodeKey]] = field(default_factory=dict)
    _reverse_edges: dict[NodeKey, set[NodeKey]] = field(default_factory=dict)
    _range_edges: dict[NodeKey, set[RangeKey]] = field(default_factory=dict)
    _range_reverse_edges: dict[RangeKey, set[NodeKey]] = field(default_factory=dict)
    _staging: bool = field(default=True, repr=False)
    _csr_keys: list[NodeKey] = field(default_factory=list, repr=False)
    _node_index: dict[NodeKey, int] = field(default_factory=dict, repr=False)
    _row_ptr: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _col_idx: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _col_ptr: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _row_idx: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _range_keys: list[RangeKey] = field(default_factory=list, repr=False)
    _range_rects: list[ExcelRange] = field(default_factory=list, repr=False)
    _range_index: dict[RangeKey, int] = field(default_factory=dict, repr=False)
    _cell_range_ptr: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _cell_range_idx: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _range_dep_ptr: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _range_dep_idx: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _guard_id: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _prov_id: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _range_guard_id: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _range_prov_id: array.array[int] = field(default_factory=_empty_uint32, repr=False)
    _guard_exprs: list[GuardExpr | None] = field(default_factory=_empty_guard_intern, repr=False)
    _provenances: list[EdgeProvenance | None] = field(
        default_factory=_empty_prov_intern, repr=False
    )
    _guards: dict[EdgeKey, GuardExpr] = field(default_factory=dict)
    _edge_provenance: dict[EdgeKey, EdgeProvenance] = field(default_factory=dict)
    _range_guards: dict[RangeEdgeKey, GuardExpr] = field(default_factory=dict)
    _range_provenance: dict[RangeEdgeKey, EdgeProvenance] = field(default_factory=dict)
    _spatial_index: RangeSpatialIndex | None = field(default=None, repr=False, compare=False)
    _hooks: list[NodeHook] = field(default_factory=list)
    leaf_classification: dict[str, str] | None = None
    sheet_order: list[str] | None = None
    sheet_bounds: dict[str, tuple[int, int]] | None = None
    named_ranges: dict[str, tuple[str, str]] | None = None
    named_range_ranges: dict[str, tuple[str, str, str]] | None = None
    # Opt-in string-keyed AST overlay from warm_ast_cache (not JSON-serialized).
    # Keys: stripped absolute A1 `normalized_formula`. Values: bind_axes trees.
    # Re-warm after load, formula mutation, or move_node that changes targets.
    preparsed_formulas: dict[str, AstNode] | None = None
    # Opt-in eval/codegen overlay from warm_formula_shapes. AST is
    # authoritative; missing overlay falls back. Not JSON/pickle serialized;
    # compression and formula rewrite drop it. Callers must rewarm.
    formula_shapes: FormulaShapeTable | None = None
    # Optional leaf domains used by `cycle_report` when the caller does not pass
    # `cell_type_env`. A `SeriesDomainIndex` is stored as both `domains` and
    # `cell_type_env` so Mapping lookups stay lazy. Pickle/JSON persist a handle
    # (`SeriesDomainHandle`) rather than the expanded table.
    cell_type_env: CellTypeEnv | None = None
    domains: SeriesDomainIndex | None = field(default=None, repr=False, compare=False)
    _domains_handle: Any = field(default=None, repr=False, compare=False)
    # Workbook cell keys originally materialized by `create_dependency_graph`
    # (extended when `replace_node_formula(..., workbook=...)` pulls in new
    # cells). Used by in-place `write_workbook` to distinguish vacated cells
    # from unextracted workbook cells.
    extracted_keys: frozenset[NodeKey] | None = field(default=None, repr=False, compare=False)
    # Extracted worksheet data validations covering materialized cells.
    # `None` means validations were not extracted (e.g. a manual patch graph or
    # legacy cache), so in-place/template `write_workbook` preserves existing
    # worksheet validations except on vacated or overridden cells. A tuple
    # (including `()`) makes the graph authoritative over on-graph cells.
    data_validations: tuple[ValidationDomainSuggestion, ...] | None = field(
        default=None, repr=False
    )
    # False for node-only graphs built with `materialize_edges=False` (lazy
    # FormulaEvaluator mode without materialized per-cell dependency edges).
    edges_materialized: bool = True
    # Build-time HLOOKUP/VLOOKUP index-narrowing configuration so
    # `graph_consistency` re-resolves lookups with the builder's exact tiers.
    lookup_index_context: LookupIndexContext | None = field(default=None, repr=False, compare=False)
    # Bumped by `set_node_value` so FormulaEvaluator can skip a full leaf poll
    # when no durable value write has happened since the last eager scan.
    _value_generation: int = field(default=0, repr=False, compare=False)

    def copy(self) -> DependencyGraph:
        """Return a deep copy of this graph (node hooks are not copied)."""
        cloned = copy.deepcopy(self)
        cloned._hooks = []
        return cloned

    def __deepcopy__(self, memo: dict[int, Any]) -> DependencyGraph:
        """Clone without going through the pickle blob reduce path."""
        existing = memo.get(id(self))
        if existing is not None:
            return existing
        cloned = self._copy_for_projection()
        memo[id(self)] = cloned
        cloned._hooks = copy.deepcopy(self._hooks, memo)
        return cloned

    def _copy_for_projection(self) -> DependencyGraph:
        """Return an isolated mutable graph clone for projection rewrites."""
        cloned = DependencyGraph()
        cloned._nodes = {key: copy_node(node) for key, node in self._nodes.items()}
        cloned._staging = self._staging
        if self._staging:
            cloned._edges = _copy_adjacency(self._edges)
            cloned._reverse_edges = _copy_adjacency(self._reverse_edges)
            cloned._guards = dict(self._guards)
            cloned._edge_provenance = dict(self._edge_provenance)
            cloned._range_edges = {
                key: set(ranges) for key, ranges in self._range_edges.items() if ranges
            }
            cloned._range_reverse_edges = {
                rk: set(deps) for rk, deps in self._range_reverse_edges.items() if deps
            }
            cloned._range_guards = dict(self._range_guards)
            cloned._range_provenance = dict(self._range_provenance)
        else:
            cloned._edges = {}
            cloned._reverse_edges = {}
            cloned._range_edges = {}
            cloned._range_reverse_edges = {}
            cloned._csr_keys = list(cloned._nodes)
            cloned._node_index = {key: i for i, key in enumerate(cloned._csr_keys)}
            cloned._row_ptr = self._row_ptr[:]
            cloned._col_idx = self._col_idx[:]
            cloned._col_ptr = self._col_ptr[:]
            cloned._row_idx = self._row_idx[:]
            cloned._range_keys = list(self._range_keys)
            cloned._range_rects = list(self._range_rects)
            cloned._range_index = dict(self._range_index)
            cloned._cell_range_ptr = self._cell_range_ptr[:]
            cloned._cell_range_idx = self._cell_range_idx[:]
            cloned._range_dep_ptr = self._range_dep_ptr[:]
            cloned._range_dep_idx = self._range_dep_idx[:]
            cloned._guard_id = self._guard_id[:]
            cloned._prov_id = self._prov_id[:]
            cloned._range_guard_id = self._range_guard_id[:]
            cloned._range_prov_id = self._range_prov_id[:]
            cloned._guard_exprs = list(self._guard_exprs)
            cloned._provenances = list(self._provenances)
            cloned._guards = {}
            cloned._edge_provenance = {}
            cloned._range_guards = {}
            cloned._range_provenance = {}
        cloned._spatial_index = None
        cloned.leaf_classification = (
            dict(self.leaf_classification) if self.leaf_classification is not None else None
        )
        cloned.sheet_order = list(self.sheet_order) if self.sheet_order is not None else None
        cloned.sheet_bounds = dict(self.sheet_bounds) if self.sheet_bounds is not None else None
        cloned.named_ranges = dict(self.named_ranges) if self.named_ranges is not None else None
        cloned.named_range_ranges = (
            dict(self.named_range_ranges) if self.named_range_ranges is not None else None
        )
        cloned.preparsed_formulas = (
            dict(self.preparsed_formulas) if self.preparsed_formulas is not None else None
        )
        cloned.formula_shapes = (
            self.formula_shapes.copy() if self.formula_shapes is not None else None
        )
        if self.domains is not None:
            cloned.domains = self.domains
            cloned.cell_type_env = self.domains
        elif self.cell_type_env is not None and hasattr(self.cell_type_env, "domain_for"):
            cloned.cell_type_env = self.cell_type_env
            cloned.domains = getattr(self, "domains", None)
        else:
            cloned.cell_type_env = (
                dict(self.cell_type_env) if self.cell_type_env is not None else None
            )
            cloned.domains = None
        cloned._domains_handle = self._domains_handle
        cloned.extracted_keys = self.extracted_keys
        cloned.data_validations = (
            copy.deepcopy(self.data_validations) if self.data_validations is not None else None
        )
        cloned.edges_materialized = self.edges_materialized
        cloned.lookup_index_context = self.lookup_index_context
        cloned._value_generation = self._value_generation
        return cloned

    def _require_materialized_edges(self, operation: str) -> None:
        require_materialized_edges(self, operation)

    # ---- node insertion and iteration ---------------------------------------

    def add_node(self, node: Node) -> None:
        key = node.key
        is_new = key not in self._nodes
        self._nodes[key] = node
        if is_new:
            self._spatial_index = None
            if not self._staging:
                self._csr_keys.append(key)
                self._node_index[key] = len(self._csr_keys) - 1
                if not self._row_ptr:
                    self._row_ptr.append(0)
                    self._col_ptr.append(0)
                self._row_ptr.append(self._row_ptr[-1])
                self._col_ptr.append(self._col_ptr[-1])
                if self._cell_range_ptr:
                    self._cell_range_ptr.append(self._cell_range_ptr[-1])
        for hook in self._hooks:
            hook(key, node)

    def __contains__(self, key: NodeKey) -> bool:
        return normalize_key(key) in self._nodes

    def __iter__(self) -> Iterator[NodeKey]:
        return iter(self._nodes)

    def __len__(self) -> int:
        return len(self._nodes)

    def keys(
        self,
        *,
        order: Literal["insertion", "lexical", "workbook"] = "insertion",
        source: Iterable[NodeKey] | None = None,
    ) -> list[NodeKey]:
        """Return node keys from `source` (or the graph) using the selected order."""
        key_source: Iterable[NodeKey] = self._nodes if source is None else source
        if order == "insertion":
            return list(key_source)
        if order == "lexical":
            return sorted(key_source)
        if order == "workbook":
            if self.sheet_order:
                return sort_node_keys(key_source, sheet_order=self.sheet_order)
            return sorted(key_source)
        raise ValueError(f"Unsupported key order: {order}")

    # ---- edge insertion -----------------------------------------------------

    def add_edge(
        self,
        from_key: NodeKey,
        to_key: NodeKey,
        *,
        guard: GuardExpr | None = None,
        provenance: EdgeProvenance | None = None,
    ) -> None:
        """Add edge: from_key depends on to_key (from_key -> to_key).

        Endpoints are stored as given (after `normalize_key`). Member-cell
        keys are allowed; callers that need owner nodes should resolve via
        `resolve_endpoint` / `get_dependency_nodes`.

        Re-adding an existing edge merges guards with `or_guard` and merges
        provenance via `merge_edge_provenance`. Omitting `provenance` on a
        re-add leaves any existing provenance unchanged.
        """
        self._add_edge_normalized(
            normalize_key(from_key),
            normalize_key(to_key),
            guard=guard,
            provenance=provenance,
        )

    def _add_edge_normalized(
        self,
        from_key: NodeKey,
        to_key: NodeKey,
        *,
        guard: GuardExpr | None = None,
        provenance: EdgeProvenance | None = None,
    ) -> None:
        """Insert an edge whose endpoints are already canonical `NormalizedAddress` strings.

        Internal fast path for callers (such as `create_dependency_graph`) that
        guarantee canonical endpoints: sheet quoted via `quote_sheet_if_needed`,
        uppercase column letters, no `$` markers, and no leading-zero rows.
        Note that `format_key` only quotes the sheet name and does not
        canonicalize cell coordinates. Public callers should use `add_edge`.
        """
        if not self.edges_materialized:
            self._require_materialized_edges("add_edge")
        if not self._staging:
            self._ensure_staging()
        deps_existing = self._edges.get(from_key)
        if deps_existing is None:
            self._edges[from_key] = {to_key}
            was_present = False
        else:
            was_present = to_key in deps_existing
            if not was_present:
                deps_existing.add(to_key)

        rev_existing = self._reverse_edges.get(to_key)
        if rev_existing is None:
            self._reverse_edges[to_key] = {from_key}
        else:
            rev_existing.add(from_key)

        if not was_present and guard is None and provenance is None:
            if self._guards:
                self._guards.pop((from_key, to_key), None)
            if self._edge_provenance:
                self._edge_provenance.pop((from_key, to_key), None)
            return

        ek = (from_key, to_key)
        if not was_present:
            merged_guard = guard
            old_prov: EdgeProvenance | None = None
        else:
            existing_guard = self._guards.get(ek)
            if existing_guard is None or guard is None:
                merged_guard = None
            elif existing_guard == guard:
                merged_guard = guard
            else:
                merged_guard = or_guard(existing_guard, guard)
            old_prov = self._edge_provenance.get(ek)

        if merged_guard is not None:
            self._guards[ek] = intern_guard(merged_guard)
        elif self._guards:
            self._guards.pop(ek, None)

        if provenance is not None:
            merged_prov = merge_edge_provenance(old_prov, provenance)
            if merged_prov is not None:
                self._edge_provenance[ek] = merged_prov
            elif self._edge_provenance:
                self._edge_provenance.pop(ek, None)
        elif not was_present and self._edge_provenance:
            self._edge_provenance.pop(ek, None)

    def _has_dependencies_normalized(self, key: NodeKey) -> bool:
        """Return whether an already-canonical `key` has at least one dependency edge.

        Caller must pass a canonical `NormalizedAddress` (same precondition as
        `_add_edge_normalized`).
        """
        if not self.edges_materialized:
            self._require_materialized_edges("get_dependencies")
        if self._staging:
            return bool(self._edges.get(key)) or bool(self._range_edges.get(key))
        i = self._node_index.get(key)
        if i is None:
            return False
        if self._row_ptr[i] < self._row_ptr[i + 1]:
            return True
        return bool(self._cell_range_ptr) and self._cell_range_ptr[i] < self._cell_range_ptr[i + 1]

    def add_range_edge(
        self,
        from_key: NodeKey,
        range_key: RangeKey | str,
        *,
        guard: GuardExpr | None = None,
        provenance: EdgeProvenance | None = None,
    ) -> None:
        """Add a compact cell-to-range dependency edge (`from_key -> range_key`).

        Degenerate 1×1 ranges collapse to a normal direct cell edge via
        `add_edge`. Re-adding an existing `(from_key, range_key)` edge merges
        guards with `or_guard` (`None` unconditional wins) and merges
        provenance via `merge_edge_provenance`. Omitting `provenance` on a
        re-add leaves any existing provenance unchanged.

        Raises:
            MaterializedEdgesRequiredError: If `edges_materialized` is False.
            ValueError: If `range_key` is a union or not a valid cell/range.
        """
        self._require_materialized_edges("add_range_edge")
        fk = normalize_key(from_key)
        parsed = parse_node_key(range_key)
        if isinstance(parsed, CellKey):
            self.add_edge(fk, parsed, guard=guard, provenance=provenance)
            return
        if not isinstance(parsed, RangeKey):
            raise ValueError(
                f"add_range_edge requires a single cell or rectangular range, got {range_key!r}"
            )
        rk: RangeKey = parsed
        self._add_range_edge_normalized(fk, rk, guard=guard, provenance=provenance)

    def _add_range_edge_normalized(
        self,
        from_key: NodeKey,
        range_key: RangeKey,
        *,
        guard: GuardExpr | None = None,
        provenance: EdgeProvenance | None = None,
    ) -> None:
        """Fast path of `add_range_edge` for already-canonical `from_key` and non-1×1 `RangeKey`."""
        self._require_materialized_edges("add_range_edge")
        fk = from_key
        rk = range_key
        rek: RangeEdgeKey = (fk, rk)
        self._ensure_staging()
        self._spatial_index = None
        rdeps_existing = self._range_edges.get(fk)
        was_present = rdeps_existing is not None and rk in rdeps_existing

        self._range_edges.setdefault(fk, set()).add(rk)
        self._range_reverse_edges.setdefault(rk, set()).add(fk)

        if not was_present:
            merged_guard = guard
            old_prov: EdgeProvenance | None = None
        else:
            existing_guard = self._range_guards.get(rek)
            if existing_guard is None or guard is None:
                merged_guard = None
            elif existing_guard == guard:
                merged_guard = guard
            else:
                merged_guard = or_guard(existing_guard, guard)
            old_prov = self._range_provenance.get(rek)

        if merged_guard is not None:
            self._range_guards[rek] = intern_guard(merged_guard)
        else:
            self._range_guards.pop(rek, None)

        if provenance is not None:
            merged_prov = merge_edge_provenance(old_prov, provenance)
            if merged_prov is not None:
                self._range_provenance[rek] = merged_prov
            else:
                self._range_provenance.pop(rek, None)
        elif not was_present:
            self._range_provenance.pop(rek, None)

    # ---- public read API ----------------------------------------------------

    def _has_range_edges(self) -> bool:
        """Return whether the graph currently stores any range edges."""
        if self._staging:
            return bool(self._range_edges)
        return bool(self._cell_range_idx)

    def _get_spatial_index(self) -> RangeSpatialIndex:
        """Return the lazily constructed geometric spatial index."""
        idx = self._spatial_index
        if idx is not None:
            return idx
        if self._staging:
            range_keys = list(self._range_reverse_edges)
            range_rects = [range_key_to_rect(rk) for rk in range_keys]
            idx = RangeSpatialIndex(
                (),
                range_keys,
                range_rects,
                cell_keys_supplier=lambda: tuple(self._nodes),
                defer_cell_keys=True,
            )
        else:
            idx = RangeSpatialIndex(self._csr_keys, self._range_keys, self._range_rects)
        self._spatial_index = idx
        return idx

    def get_node(self, key: NodeKey) -> NodeView | None:
        """Return an immutable `NodeView` snapshot, or `None` if missing."""
        node = self._nodes.get(normalize_key(key))
        if node is None:
            return None
        return node_to_view(node)

    def get_direct_dependencies(self, key: NodeKey) -> frozenset[NodeKey]:
        """Return stored direct cell dependencies of `key` without range expansion."""
        self._require_materialized_edges("get_direct_dependencies")
        nk = normalize_key(key)
        if self._staging:
            deps = self._edges.get(nk)
            if not deps:
                return frozenset()
            return frozenset(deps)
        return frozenset(self._csr_dep_keys(nk))

    def get_direct_dependents(self, key: NodeKey) -> frozenset[NodeKey]:
        """Return stored direct cell dependents of `key` without reverse range lookup."""
        self._require_materialized_edges("get_direct_dependents")
        nk = normalize_key(key)
        if self._staging:
            deps = self._reverse_edges.get(nk)
            if not deps:
                return frozenset()
            return frozenset(deps)
        return frozenset(self._csr_dependent_keys(nk))

    def get_direct_edge_attrs(self, from_key: NodeKey, to_key: NodeKey) -> EdgeAttrs:
        """Return stored attributes on direct edge `from_key -> to_key` only."""
        self._require_materialized_edges("get_direct_edge_attrs")
        fk = normalize_key(from_key)
        tk = normalize_key(to_key)
        if self._staging:
            if not self._has_stored_edge(fk, tk):
                return EdgeAttrs()
            return EdgeAttrs(
                guard=self._guards.get((fk, tk)),
                provenance=self._edge_provenance.get((fk, tk)),
            )
        k = self._csr_edge_slot(fk, tk)
        if k is None:
            return EdgeAttrs()
        gid = self._guard_id[k]
        pid = self._prov_id[k]
        return EdgeAttrs(
            guard=self._guard_exprs[gid] if gid else None,
            provenance=self._provenances[pid] if pid else None,
        )

    def get_range_dependencies(self, key: NodeKey) -> frozenset[RangeKey]:
        """Return stored `RangeKey` dependencies of `key`."""
        self._require_materialized_edges("get_range_dependencies")
        if not self._has_range_edges():
            return frozenset()
        nk = normalize_key(key)
        if self._staging:
            rdeps = self._range_edges.get(nk)
            if not rdeps:
                return frozenset()
            return frozenset(rdeps)
        return frozenset(self._csr_range_dep_keys(nk))

    def get_range_dependents(self, range_key: RangeKey | str) -> frozenset[NodeKey]:
        """Return cells with a stored range edge referencing `range_key`."""
        self._require_materialized_edges("get_range_dependents")
        if not self._has_range_edges():
            return frozenset()
        rk = _normalize_range_key_or_none(range_key)
        if rk is None:
            return frozenset()
        if self._staging:
            deps = self._range_reverse_edges.get(rk)
            if not deps:
                return frozenset()
            return frozenset(deps)
        r = self._range_index.get(rk)
        if r is None:
            return frozenset()
        start, end = self._range_dep_ptr[r], self._range_dep_ptr[r + 1]
        if start == end:
            return frozenset()
        keys = self._csr_keys
        dep_idx = self._range_dep_idx
        return frozenset(keys[dep_idx[k]] for k in range(start, end))

    def get_range_edge_attrs(self, from_key: NodeKey, range_key: RangeKey | str) -> EdgeAttrs:
        """Return stored attributes on range edge `from_key -> range_key`."""
        self._require_materialized_edges("get_range_edge_attrs")
        if not self._has_range_edges():
            return EdgeAttrs()
        fk = normalize_key(from_key)
        rk = _normalize_range_key_or_none(range_key)
        if rk is None:
            return EdgeAttrs()
        if self._staging:
            rdeps = self._range_edges.get(fk)
            if rdeps is None or rk not in rdeps:
                return EdgeAttrs()
            rek = (fk, rk)
            return EdgeAttrs(
                guard=self._range_guards.get(rek),
                provenance=self._range_provenance.get(rek),
            )
        k = self._csr_range_edge_slot(fk, rk)
        if k is None:
            return EdgeAttrs()
        gid = self._range_guard_id[k]
        pid = self._range_prov_id[k]
        return EdgeAttrs(
            guard=self._guard_exprs[gid] if gid else None,
            provenance=self._provenances[pid] if pid else None,
        )

    def iter_direct_edges(self) -> Iterator[tuple[NodeKey, NodeKey, EdgeAttrs]]:
        """Yield `(from_key, to_key, EdgeAttrs)` for every stored direct edge."""
        self._require_materialized_edges("iter_direct_edges")
        return self._iter_direct_edges()

    def _iter_direct_edges(self) -> Iterator[tuple[NodeKey, NodeKey, EdgeAttrs]]:
        if self._staging:
            guards = self._guards
            provs = self._edge_provenance
            for from_key, deps in self._edges.items():
                for to_key in deps:
                    ek = (from_key, to_key)
                    yield (
                        from_key,
                        to_key,
                        EdgeAttrs(
                            guard=guards.get(ek),
                            provenance=provs.get(ek),
                        ),
                    )
            return
        keys = self._csr_keys
        row_ptr = self._row_ptr
        col_idx = self._col_idx
        guard_id = self._guard_id
        prov_id = self._prov_id
        guard_exprs = self._guard_exprs
        provenances = self._provenances
        for i, from_key in enumerate(keys):
            for k in range(row_ptr[i], row_ptr[i + 1]):
                to_key = keys[col_idx[k]]
                gid = guard_id[k]
                pid = prov_id[k]
                yield (
                    from_key,
                    to_key,
                    EdgeAttrs(
                        guard=guard_exprs[gid] if gid else None,
                        provenance=provenances[pid] if pid else None,
                    ),
                )

    def iter_range_edges(self) -> Iterator[tuple[NodeKey, RangeKey, EdgeAttrs]]:
        """Yield `(from_key, range_key, EdgeAttrs)` for every stored range edge."""
        self._require_materialized_edges("iter_range_edges")
        return self._iter_range_edges()

    def _iter_range_edges(self) -> Iterator[tuple[NodeKey, RangeKey, EdgeAttrs]]:
        if not self._has_range_edges():
            return
        if self._staging:
            rguards = self._range_guards
            rprovs = self._range_provenance
            for from_key, rdeps in self._range_edges.items():
                for rk in rdeps:
                    rek = (from_key, rk)
                    yield (
                        from_key,
                        rk,
                        EdgeAttrs(
                            guard=rguards.get(rek),
                            provenance=rprovs.get(rek),
                        ),
                    )
            return
        keys = self._csr_keys
        range_keys = self._range_keys
        cell_range_ptr = self._cell_range_ptr
        cell_range_idx = self._cell_range_idx
        range_guard_id = self._range_guard_id
        range_prov_id = self._range_prov_id
        guard_exprs = self._guard_exprs
        provenances = self._provenances
        for i, from_key in enumerate(keys):
            for k in range(cell_range_ptr[i], cell_range_ptr[i + 1]):
                rk = range_keys[cell_range_idx[k]]
                gid = range_guard_id[k]
                pid = range_prov_id[k]
                yield (
                    from_key,
                    rk,
                    EdgeAttrs(
                        guard=guard_exprs[gid] if gid else None,
                        provenance=provenances[pid] if pid else None,
                    ),
                )

    def iter_ranges(self) -> Iterator[RangeKey]:
        """Yield distinct stored `RangeKey`s referenced by range edges."""
        self._require_materialized_edges("iter_ranges")
        return self._iter_ranges()

    def _iter_ranges(self) -> Iterator[RangeKey]:
        if not self._has_range_edges():
            return
        if self._staging:
            for rk, deps in self._range_reverse_edges.items():
                if deps:
                    yield rk
            return
        yield from self._range_keys

    def range_members(self, range_key: RangeKey | str) -> frozenset[NodeKey]:
        """Return materialized `_nodes` cell keys inside `range_key`."""
        parsed, rect = parse_range_key_rect(range_key)
        if isinstance(parsed, CellKey):
            return frozenset((parsed,)) if parsed in self._nodes else frozenset()
        if not self._nodes:
            return frozenset()
        return frozenset(self._get_spatial_index().member_keys(rect))

    def ranges_containing(self, key: NodeKey) -> frozenset[RangeKey]:
        """Return stored `RangeKey`s whose rectangle geometrically contains `key`."""
        self._require_materialized_edges("ranges_containing")
        if not self._has_range_edges():
            return frozenset()
        nk = normalize_key(key)
        return frozenset(self._get_spatial_index().containing_range_keys_for_key(nk))

    def direct_edge_count(self) -> int:
        """Return the number of stored direct cell-to-cell dependency edges."""
        if not self.edges_materialized:
            return 0
        if self._staging:
            return sum(len(deps) for deps in self._edges.values())
        return len(self._col_idx)

    def range_edge_count(self) -> int:
        """Return the number of stored cell-to-range dependency hyperedges."""
        if not self.edges_materialized:
            return 0
        if self._staging:
            return sum(len(rdeps) for rdeps in self._range_edges.values())
        return len(self._cell_range_idx)

    def range_count(self) -> int:
        """Return the number of distinct stored rectangles referenced by range edges."""
        if not self.edges_materialized:
            return 0
        if self._staging:
            return sum(1 for deps in self._range_reverse_edges.values() if deps)
        return len(self._range_keys)

    def edge_count(self) -> int:
        """Return the number of stored dependency edges (direct + range)."""
        return self.direct_edge_count() + self.range_edge_count()

    def expanded_edge_count(self) -> int:
        """Return the unique logical cell-to-cell dependency edge count."""
        if not self.edges_materialized:
            return 0
        if not self._has_range_edges():
            return self.direct_edge_count()
        idx = self._get_spatial_index()
        if self._staging:
            total = 0
            sources = self._edges.keys() | self._range_edges.keys()
            for src in sources:
                direct = self._edges.get(src)
                rdeps = self._range_edges.get(src)
                if not rdeps:
                    total += len(direct) if direct else 0
                    continue
                expanded: set[NodeKey] = set(direct) if direct else set()
                for rk in rdeps:
                    expanded.update(idx.member_keys(range_key_to_rect(rk)))
                total += len(expanded)
            return total

        row_ptr = self._row_ptr
        col_idx = self._col_idx
        cell_range_ptr = self._cell_range_ptr
        cell_range_idx = self._cell_range_idx
        rects = self._range_rects
        total = 0
        for i in range(len(self._csr_keys)):
            r_start, r_end = cell_range_ptr[i], cell_range_ptr[i + 1]
            d_start, d_end = row_ptr[i], row_ptr[i + 1]
            if r_start == r_end:
                total += d_end - d_start
                continue
            member_ids: set[int] = set(col_idx[d_start:d_end])
            for k in range(r_start, r_end):
                member_ids.update(idx.iter_member_cell_ids(rects[cell_range_idx[k]]))
            total += len(member_ids)
        return total

    def get_dependencies(self, key: NodeKey) -> frozenset[NodeKey]:
        """Return an immutable snapshot of `key`'s logical dependencies (cells it reads).

        Unions stored direct dependencies with materialized `_nodes` members of
        any stored range edges outgoing from `key`. Use `get_direct_dependencies`
        or `get_range_dependencies` for stored topology without expansion.
        """
        self._require_materialized_edges("get_dependencies")
        nk = normalize_key(key)
        if not self._has_range_edges():
            if self._staging:
                deps = self._edges.get(nk)
                return frozenset(deps) if deps else frozenset()
            return frozenset(self._csr_dep_keys(nk))

        if self._staging:
            direct = self._edges.get(nk)
            rdeps = self._range_edges.get(nk)
            if not rdeps:
                return frozenset(direct) if direct else frozenset()
            idx = self._get_spatial_index()
            out: set[NodeKey] = set(direct) if direct else set()
            for rk in rdeps:
                out.update(idx.member_keys(range_key_to_rect(rk)))
            return frozenset(out)

        i = self._node_index.get(nk)
        if i is None:
            return frozenset()
        r_start, r_end = self._cell_range_ptr[i], self._cell_range_ptr[i + 1]
        if r_start == r_end:
            return frozenset(self._csr_dep_keys(nk))
        idx = self._get_spatial_index()
        keys = self._csr_keys
        out_ids: set[int] = set(self._col_idx[self._row_ptr[i] : self._row_ptr[i + 1]])
        rects = self._range_rects
        cell_range_idx = self._cell_range_idx
        for k in range(r_start, r_end):
            out_ids.update(idx.iter_member_cell_ids(rects[cell_range_idx[k]]))
        return frozenset(keys[cid] for cid in out_ids)

    def get_dependents(self, key: NodeKey) -> frozenset[NodeKey]:
        """Return an immutable snapshot of cells that logically depend on `key`.

        Unions direct dependents with dependents of stored ranges containing
        `key` (only when `key` is materialized in `_nodes`, keeping dependency
        and dependent queries symmetric for missing or excluded cells).
        """
        self._require_materialized_edges("get_dependents")
        nk = normalize_key(key)
        if not self._has_range_edges():
            if self._staging:
                deps = self._reverse_edges.get(nk)
                return frozenset(deps) if deps else frozenset()
            return frozenset(self._csr_dependent_keys(nk))

        if self._staging:
            direct = self._reverse_edges.get(nk)
            if nk not in self._nodes:
                return frozenset(direct) if direct else frozenset()
            containing = self._get_spatial_index().containing_range_keys_for_key(nk)
            if not containing:
                return frozenset(direct) if direct else frozenset()
            out: set[NodeKey] = set(direct) if direct else set()
            rrev = self._range_reverse_edges
            for rk in containing:
                rdeps = rrev.get(rk)
                if rdeps:
                    out.update(rdeps)
            return frozenset(out)

        if nk not in self._nodes:
            return frozenset(self._csr_dependent_keys(nk))
        containing_ids = self._get_spatial_index().containing_range_ids_for_key(nk)
        if not containing_ids:
            return frozenset(self._csr_dependent_keys(nk))
        j = self._node_index.get(nk)
        dep_ids: set[int] = (
            set(self._row_idx[self._col_ptr[j] : self._col_ptr[j + 1]]) if j is not None else set()
        )
        range_dep_ptr = self._range_dep_ptr
        range_dep_idx = self._range_dep_idx
        for rid in containing_ids:
            dep_ids.update(range_dep_idx[range_dep_ptr[rid] : range_dep_ptr[rid + 1]])
        keys = self._csr_keys
        return frozenset(keys[cid] for cid in dep_ids)

    def resolve_endpoint(self, key: NodeKey) -> NodeKey | None:
        """Map an edge endpoint to a stored node key when present.

        Returns `None` when the key is not a graph node.
        """
        return self._resolve_graph_endpoint(key)

    def get_dependency_nodes(self, key: NodeKey) -> frozenset[NodeKey]:
        """Return dependencies that exist as stored graph node keys.

        Unresolvable dangling endpoints are omitted.
        """
        self._require_materialized_edges("get_dependency_nodes")
        out: set[NodeKey] = set()
        for dep in self.get_dependencies(key):
            resolved = self.resolve_endpoint(dep)
            if resolved is not None:
                out.add(resolved)
        return frozenset(out)

    def _matching_range_edge_meta(
        self, fk: NodeKey, tk: NodeKey
    ) -> list[tuple[GuardExpr | None, EdgeProvenance | None]]:
        """Return `(guard, provenance)` for each stored range edge `(fk, R)` containing `tk`."""
        if tk not in self._nodes:
            return []
        coords = parse_cell_key_coords(tk)
        if coords is None:
            return []
        sheet, row, col = coords
        matches: list[tuple[GuardExpr | None, EdgeProvenance | None]] = []
        if self._staging:
            rdeps = self._range_edges.get(fk)
            if not rdeps:
                return matches
            rguards = self._range_guards
            rprovs = self._range_provenance
            for rk in sorted(rdeps):
                rect = range_key_to_rect(rk)
                if (
                    rect.sheet == sheet
                    and rect.start_row <= row <= rect.end_row
                    and rect.start_col <= col <= rect.end_col
                ):
                    rek = (fk, rk)
                    matches.append((rguards.get(rek), rprovs.get(rek)))
            return matches

        i = self._node_index.get(fk)
        if i is None:
            return matches
        start, end = self._cell_range_ptr[i], self._cell_range_ptr[i + 1]
        if start == end:
            return matches
        rects = self._range_rects
        cell_range_idx = self._cell_range_idx
        rgid = self._range_guard_id
        rpid = self._range_prov_id
        guard_exprs = self._guard_exprs
        provenances = self._provenances
        for k in range(start, end):
            rect = rects[cell_range_idx[k]]
            if (
                rect.sheet == sheet
                and rect.start_row <= row <= rect.end_row
                and rect.start_col <= col <= rect.end_col
            ):
                gid = rgid[k]
                pid = rpid[k]
                matches.append(
                    (
                        guard_exprs[gid] if gid else None,
                        provenances[pid] if pid else None,
                    )
                )
        return matches

    def get_edge_attrs(self, from_key: NodeKey, to_key: NodeKey) -> EdgeAttrs:
        """Return a typed snapshot of logical attributes on `from_key -> to_key`.

        Merges any stored direct edge `(from_key, to_key)` with any stored
        range edges `(from_key, R)` whose rectangle contains `to_key` (when
        `to_key in _nodes`). Unconditional (`None`) guard wins; provenance
        merges via `merge_edge_provenance`. Use `get_direct_edge_attrs` or
        `get_range_edge_attrs` for unmerged stored metadata.
        """
        self._require_materialized_edges("get_edge_attrs")
        fk = normalize_key(from_key)
        tk = normalize_key(to_key)
        if not self._has_range_edges():
            return self.get_direct_edge_attrs(fk, tk)

        guards: list[GuardExpr | None] = []
        provs: list[EdgeProvenance | None] = []
        if self._has_stored_edge(fk, tk):
            direct = self.get_direct_edge_attrs(fk, tk)
            guards.append(direct.guard)
            provs.append(direct.provenance)
        for rg, rp in self._matching_range_edge_meta(fk, tk):
            guards.append(rg)
            provs.append(rp)
        if not guards:
            return EdgeAttrs()
        merged_guard = _or_merge_optional_guards(guards)
        merged_prov: EdgeProvenance | None = None
        for p in provs:
            merged_prov = merge_edge_provenance(merged_prov, p)
        return EdgeAttrs(guard=merged_guard, provenance=merged_prov)

    def get_edge_guard(self, from_key: NodeKey, to_key: NodeKey) -> GuardExpr | None:
        """Return the logical guard on edge `from_key -> to_key`, or `None`."""
        self._require_materialized_edges("get_edge_guard")
        fk = normalize_key(from_key)
        tk = normalize_key(to_key)
        if not self._has_range_edges():
            return self._stored_guard(fk, tk)
        guards: list[GuardExpr | None] = []
        if self._has_stored_edge(fk, tk):
            guards.append(self._stored_guard(fk, tk))
        for rg, _rp in self._matching_range_edge_meta(fk, tk):
            guards.append(rg)
        if not guards:
            return None
        return _or_merge_optional_guards(guards)

    def is_guarded(self, from_key: NodeKey, to_key: NodeKey) -> bool:
        """Return whether logical edge `from_key -> to_key` carries a guard.

        When overlapping direct and range edges exist, returns `False` if any
        contributing edge is unconditional (`None`).
        """
        self._require_materialized_edges("is_guarded")
        fk = normalize_key(from_key)
        tk = normalize_key(to_key)
        if not self._has_range_edges():
            if self._staging:
                return (fk, tk) in self._guards
            k = self._csr_edge_slot(fk, tk)
            return k is not None and self._guard_id[k] != 0

        found = False
        if self._has_stored_edge(fk, tk):
            found = True
            if self._stored_guard(fk, tk) is None:
                return False
        for rg, _rp in self._matching_range_edge_meta(fk, tk):
            found = True
            if rg is None:
                return False
        return found

    def rebuild_adjacency(self) -> None:
        """Materialize direct and range CSR+CSC from current topology and drop staging maps.

        Index space is `_nodes` insertion order. Non-node endpoints are
        dropped. Scratch is `O(n)` uint32; a second Python edge index is not
        built. After rebuild, `_edges`, `_reverse_edges`, `_guards`,
        `_edge_provenance`, `_range_edges`, `_range_reverse_edges`,
        `_range_guards`, and `_range_provenance` are empty. Edge metadata lives
        in nnz-parallel intern-id arrays sharing `_guard_exprs` and
        `_provenances`. No-op when `edges_materialized` is False.
        """
        self._spatial_index = None
        if not self.edges_materialized:
            return
        lookup = self._snapshot_edge_meta_lookup()
        has_ranges = self._has_range_edges()
        range_lookup = self._snapshot_range_edge_meta_lookup() if has_ranges else None
        nodes = self._nodes
        empty: tuple[NodeKey, ...] = ()
        empty_ranges: tuple[RangeKey, ...] = ()
        if self._staging:
            edges = self._edges
            range_edges = self._range_edges

            def neighbors_for(key: NodeKey) -> Iterable[NodeKey]:
                return edges.get(key, empty)

            def range_neighbors_for(key: NodeKey) -> Iterable[RangeKey]:
                rdeps = range_edges.get(key)
                if not rdeps:
                    return empty_ranges
                return sorted(rdeps) if len(rdeps) > 1 else rdeps
        else:

            def neighbors_for(key: NodeKey) -> Iterable[NodeKey]:
                return self._csr_dep_keys(key)

            def range_neighbors_for(key: NodeKey) -> Iterable[RangeKey]:
                return self._csr_range_dep_keys(key)

        node_tuple = tuple(nodes)
        built = build_csr_csc(node_tuple, neighbors_for, is_node=nodes.__contains__)
        if has_ranges:
            assert range_lookup is not None
            range_built = build_range_csr_csc(node_tuple, range_neighbors_for)
            meta = pack_direct_and_range_meta_ids(built, lookup, range_built, range_lookup)
            self._install_csr(built)
            self._install_range_csr(range_built)
            self._install_direct_and_range_meta(meta)
        else:
            meta_direct = pack_edge_meta_ids(built, lookup)
            self._install_csr(built)
            self._install_range_csr(empty_range_csr_csc())
            self._install_edge_meta(meta_direct)

    def _install_csr(self, built: CsrCscArrays) -> None:
        self._csr_keys = built.keys
        self._node_index = built.index
        self._row_ptr = built.row_ptr
        self._col_idx = built.col_idx
        self._col_ptr = built.col_ptr
        self._row_idx = built.row_idx
        self._edges = {}
        self._reverse_edges = {}
        self._staging = False

    def _install_range_csr(self, built: RangeCsrCscArrays) -> None:
        self._range_keys = built.range_keys
        self._range_rects = built.range_rects
        self._range_index = built.range_index
        self._cell_range_ptr = built.cell_range_ptr
        self._cell_range_idx = built.cell_range_idx
        self._range_dep_ptr = built.range_dep_ptr
        self._range_dep_idx = built.range_dep_idx
        self._range_edges = {}
        self._range_reverse_edges = {}

    def _install_edge_meta(self, meta: EdgeMetaArrays) -> None:
        """Install nnz intern-id arrays and drop `EdgeKey` staging maps."""
        self._guard_id = meta.guard_id
        self._prov_id = meta.prov_id
        self._range_guard_id = array.array("I")
        self._range_prov_id = array.array("I")
        self._guard_exprs = meta.guard_exprs
        self._provenances = meta.provenances
        self._guards = {}
        self._edge_provenance = {}
        self._range_guards = {}
        self._range_provenance = {}

    def _install_direct_and_range_meta(self, meta: DirectAndRangeMetaArrays) -> None:
        """Install direct + range nnz intern-id arrays and drop staging meta maps."""
        self._guard_id = meta.guard_id
        self._prov_id = meta.prov_id
        self._range_guard_id = meta.range_guard_id
        self._range_prov_id = meta.range_prov_id
        self._guard_exprs = meta.guard_exprs
        self._provenances = meta.provenances
        self._guards = {}
        self._edge_provenance = {}
        self._range_guards = {}
        self._range_provenance = {}

    def _ensure_csr(self) -> None:
        if not self._staging:
            return
        self.rebuild_adjacency()

    def _ensure_staging(self) -> None:
        if self._staging:
            return
        self._rehydrate_adjacency_maps()
        self._rehydrate_range_adjacency_maps()
        self._rehydrate_edge_meta_maps()
        self._rehydrate_range_meta_maps()
        self._clear_csr()
        self._spatial_index = None
        self._staging = True

    def _clear_csr(self) -> None:
        self._csr_keys = []
        self._node_index = {}
        self._row_ptr = array.array("I")
        self._col_idx = array.array("I")
        self._col_ptr = array.array("I")
        self._row_idx = array.array("I")
        self._range_keys = []
        self._range_rects = []
        self._range_index = {}
        self._cell_range_ptr = array.array("I")
        self._cell_range_idx = array.array("I")
        self._range_dep_ptr = array.array("I")
        self._range_dep_idx = array.array("I")
        self._guard_id = array.array("I")
        self._prov_id = array.array("I")
        self._range_guard_id = array.array("I")
        self._range_prov_id = array.array("I")
        self._guard_exprs = _empty_guard_intern()
        self._provenances = _empty_prov_intern()

    def _rehydrate_adjacency_maps(self) -> None:
        edges: dict[NodeKey, set[NodeKey]] = {}
        reverse: dict[NodeKey, set[NodeKey]] = {}
        keys = self._csr_keys
        row_ptr = self._row_ptr
        col_idx = self._col_idx
        for i, src in enumerate(keys):
            start, end = row_ptr[i], row_ptr[i + 1]
            if start == end:
                continue
            deps: set[NodeKey] = set()
            for k in range(start, end):
                dst = keys[col_idx[k]]
                deps.add(dst)
                reverse.setdefault(dst, set()).add(src)
            edges[src] = deps
        self._edges = edges
        self._reverse_edges = reverse

    def _rehydrate_range_adjacency_maps(self) -> None:
        range_edges: dict[NodeKey, set[RangeKey]] = {}
        range_reverse: dict[RangeKey, set[NodeKey]] = {}
        if self._cell_range_idx:
            keys = self._csr_keys
            range_keys = self._range_keys
            cell_range_ptr = self._cell_range_ptr
            cell_range_idx = self._cell_range_idx
            for i, src in enumerate(keys):
                start, end = cell_range_ptr[i], cell_range_ptr[i + 1]
                if start == end:
                    continue
                rdeps: set[RangeKey] = set()
                for k in range(start, end):
                    rk = range_keys[cell_range_idx[k]]
                    rdeps.add(rk)
                    range_reverse.setdefault(rk, set()).add(src)
                range_edges[src] = rdeps
        self._range_edges = range_edges
        self._range_reverse_edges = range_reverse

    def _rehydrate_edge_meta_maps(self) -> None:
        """Rebuild `EdgeKey` staging maps from CSR intern-id arrays."""
        guards: dict[EdgeKey, GuardExpr] = {}
        provenance: dict[EdgeKey, EdgeProvenance] = {}
        keys = self._csr_keys
        row_ptr = self._row_ptr
        col_idx = self._col_idx
        guard_id = self._guard_id
        prov_id = self._prov_id
        guard_exprs = self._guard_exprs
        provenances = self._provenances
        for i, src in enumerate(keys):
            start, end = row_ptr[i], row_ptr[i + 1]
            for k in range(start, end):
                dst = keys[col_idx[k]]
                ek = (src, dst)
                gid = guard_id[k]
                if gid:
                    expr = guard_exprs[gid]
                    if isinstance(expr, GuardExpr):
                        guards[ek] = expr
                pid = prov_id[k]
                if pid:
                    prov = provenances[pid]
                    if isinstance(prov, EdgeProvenance):
                        provenance[ek] = prov
        self._guards = guards
        self._edge_provenance = provenance

    def _rehydrate_range_meta_maps(self) -> None:
        """Rebuild `RangeEdgeKey` staging maps from range CSR intern-id arrays."""
        rguards: dict[RangeEdgeKey, GuardExpr] = {}
        rprov: dict[RangeEdgeKey, EdgeProvenance] = {}
        if self._cell_range_idx:
            keys = self._csr_keys
            range_keys = self._range_keys
            cell_range_ptr = self._cell_range_ptr
            cell_range_idx = self._cell_range_idx
            range_guard_id = self._range_guard_id
            range_prov_id = self._range_prov_id
            guard_exprs = self._guard_exprs
            provenances = self._provenances
            for i, src in enumerate(keys):
                start, end = cell_range_ptr[i], cell_range_ptr[i + 1]
                for k in range(start, end):
                    rk = range_keys[cell_range_idx[k]]
                    rek = (src, rk)
                    gid = range_guard_id[k]
                    if gid:
                        expr = guard_exprs[gid]
                        if isinstance(expr, GuardExpr):
                            rguards[rek] = expr
                    pid = range_prov_id[k]
                    if pid:
                        prov = provenances[pid]
                        if isinstance(prov, EdgeProvenance):
                            rprov[rek] = prov
        self._range_guards = rguards
        self._range_provenance = rprov

    def _snapshot_edge_meta_lookup(self) -> EdgeMetaLookup:
        """Return a `(src, dst)` metadata lookup that outlives rebuild mutation."""
        if self._staging:
            guards = self._guards
            prov = self._edge_provenance

            def lookup(
                src: NodeKey, dst: NodeKey
            ) -> tuple[GuardExpr | None, EdgeProvenance | None]:
                return guards.get((src, dst)), prov.get((src, dst))

            return lookup

        index = self._node_index
        row_ptr = self._row_ptr
        col_idx = self._col_idx
        guard_id = self._guard_id
        prov_id = self._prov_id
        guard_exprs = self._guard_exprs
        provenances = self._provenances

        def lookup(src: NodeKey, dst: NodeKey) -> tuple[GuardExpr | None, EdgeProvenance | None]:
            i = index.get(src)
            j = index.get(dst)
            if i is None or j is None:
                return None, None
            start, end = row_ptr[i], row_ptr[i + 1]
            for k in range(start, end):
                if col_idx[k] == j:
                    gid = guard_id[k]
                    pid = prov_id[k]
                    return (
                        guard_exprs[gid] if gid else None,
                        provenances[pid] if pid else None,
                    )
            return None, None

        return lookup

    def _snapshot_range_edge_meta_lookup(self) -> RangeEdgeMetaLookup:
        """Return a `(src, range_key)` metadata lookup that outlives rebuild mutation."""
        if self._staging:
            rguards = self._range_guards
            rprov = self._range_provenance

            def lookup(
                src: NodeKey, rk: RangeKey
            ) -> tuple[GuardExpr | None, EdgeProvenance | None]:
                return rguards.get((src, rk)), rprov.get((src, rk))

            return lookup

        index = self._node_index
        r_index = self._range_index
        cell_range_ptr = self._cell_range_ptr
        cell_range_idx = self._cell_range_idx
        range_guard_id = self._range_guard_id
        range_prov_id = self._range_prov_id
        guard_exprs = self._guard_exprs
        provenances = self._provenances

        def lookup(src: NodeKey, rk: RangeKey) -> tuple[GuardExpr | None, EdgeProvenance | None]:
            i = index.get(src)
            r = r_index.get(rk)
            if i is None or r is None:
                return None, None
            start, end = cell_range_ptr[i], cell_range_ptr[i + 1]
            for k in range(start, end):
                if cell_range_idx[k] == r:
                    gid = range_guard_id[k]
                    pid = range_prov_id[k]
                    return (
                        guard_exprs[gid] if gid else None,
                        provenances[pid] if pid else None,
                    )
            return None, None

        return lookup

    def _csr_edge_slot(self, from_key: NodeKey, to_key: NodeKey) -> int | None:
        """Return the CSR nnz index of `from_key -> to_key`, or `None`."""
        i = self._node_index.get(from_key)
        j = self._node_index.get(to_key)
        if i is None or j is None:
            return None
        start, end = self._row_ptr[i], self._row_ptr[i + 1]
        col = self._col_idx
        for k in range(start, end):
            if col[k] == j:
                return k
        return None

    def _csr_range_edge_slot(self, from_key: NodeKey, range_key: RangeKey) -> int | None:
        """Return the range-CSR nnz index of `from_key -> range_key`, or `None`."""
        if not self._cell_range_idx:
            return None
        i = self._node_index.get(from_key)
        r = self._range_index.get(range_key)
        if i is None or r is None:
            return None
        start, end = self._cell_range_ptr[i], self._cell_range_ptr[i + 1]
        r_idx = self._cell_range_idx
        for k in range(start, end):
            if r_idx[k] == r:
                return k
        return None

    def _stored_guard(self, from_key: NodeKey, to_key: NodeKey) -> GuardExpr | None:
        """Return the stored direct guard for `from_key -> to_key` in either mode."""
        if self._staging:
            v = self._guards.get((from_key, to_key))
            return v if isinstance(v, GuardExpr) else None
        k = self._csr_edge_slot(from_key, to_key)
        if k is None:
            return None
        gid = self._guard_id[k]
        if not gid:
            return None
        expr = self._guard_exprs[gid]
        return expr if isinstance(expr, GuardExpr) else None

    def _stored_provenance(self, from_key: NodeKey, to_key: NodeKey) -> EdgeProvenance | None:
        """Return stored direct provenance for `from_key -> to_key` in either mode."""
        if self._staging:
            return self._edge_provenance.get((from_key, to_key))
        k = self._csr_edge_slot(from_key, to_key)
        if k is None:
            return None
        pid = self._prov_id[k]
        if not pid:
            return None
        prov = self._provenances[pid]
        return prov if isinstance(prov, EdgeProvenance) else None

    def _iter_guard_exprs(self) -> Iterator[GuardExpr]:
        """Iterate interned guard trees across both direct and range edges."""
        if self._staging:
            yield from self._guards.values()
            yield from self._range_guards.values()
            return
        for expr in self._guard_exprs:
            if isinstance(expr, GuardExpr):
                yield expr

    def _csr_dep_keys(self, key: NodeKey) -> tuple[NodeKey, ...]:
        i = self._node_index.get(key)
        if i is None:
            return ()
        start, end = self._row_ptr[i], self._row_ptr[i + 1]
        if start == end:
            return ()
        keys = self._csr_keys
        col = self._col_idx
        return tuple(keys[col[k]] for k in range(start, end))

    def _csr_dependent_keys(self, key: NodeKey) -> tuple[NodeKey, ...]:
        j = self._node_index.get(key)
        if j is None:
            return ()
        start, end = self._col_ptr[j], self._col_ptr[j + 1]
        if start == end:
            return ()
        keys = self._csr_keys
        rows = self._row_idx
        return tuple(keys[rows[k]] for k in range(start, end))

    def _csr_range_dep_keys(self, key: NodeKey) -> tuple[RangeKey, ...]:
        if not self._cell_range_idx:
            return ()
        i = self._node_index.get(key)
        if i is None:
            return ()
        start, end = self._cell_range_ptr[i], self._cell_range_ptr[i + 1]
        if start == end:
            return ()
        rkeys = self._range_keys
        r_idx = self._cell_range_idx
        return tuple(rkeys[r_idx[k]] for k in range(start, end))

    def _iter_direct_dep_keys(self, key: NodeKey) -> Iterator[NodeKey]:
        """Iterate stored direct cell dependency keys only (no range expansion)."""
        if self._staging:
            yield from self._edges.get(key, ())
            return
        yield from self._csr_dep_keys(key)

    def _iter_direct_dependent_keys(self, key: NodeKey) -> Iterator[NodeKey]:
        """Iterate stored direct cell dependent keys only (no range reverse lookup)."""
        if self._staging:
            yield from self._reverse_edges.get(key, ())
            return
        yield from self._csr_dependent_keys(key)

    def _iter_range_dep_keys(self, key: NodeKey) -> Iterator[RangeKey]:
        """Iterate stored outgoing `RangeKey`s for `key`."""
        if not self._has_range_edges():
            return
        if self._staging:
            yield from self._range_edges.get(key, ())
            return
        yield from self._csr_range_dep_keys(key)

    def _iter_range_member_keys(self, range_key: RangeKey) -> Iterator[NodeKey]:
        """Iterate materialized `_nodes` keys inside `range_key` via forward spatial index."""
        idx = self._get_spatial_index()
        if not self._staging:
            r = self._range_index.get(range_key)
            rect = self._range_rects[r] if r is not None else range_key_to_rect(range_key)
        else:
            rect = range_key_to_rect(range_key)
        return idx.iter_member_keys(rect)

    def _iter_dep_keys(self, key: NodeKey) -> Iterator[NodeKey]:
        """Iterate logical dependency keys (direct + materialized range members)."""
        if not self._has_range_edges():
            yield from self._iter_direct_dep_keys(key)
            return
        seen: set[NodeKey] = set()
        for dep in self._iter_direct_dep_keys(key):
            if dep not in seen:
                seen.add(dep)
                yield dep
        for rk in self._iter_range_dep_keys(key):
            for member in self._iter_range_member_keys(rk):
                if member not in seen:
                    seen.add(member)
                    yield member

    def _iter_dependent_keys(self, key: NodeKey) -> Iterator[NodeKey]:
        """Iterate logical dependent keys (direct + containing-range dependents)."""
        if not self._has_range_edges():
            yield from self._iter_direct_dependent_keys(key)
            return
        seen: set[NodeKey] = set()
        for dep in self._iter_direct_dependent_keys(key):
            if dep not in seen:
                seen.add(dep)
                yield dep
        if key not in self._nodes:
            return
        if self._staging:
            rrev = self._range_reverse_edges
            for rk in self._get_spatial_index().containing_range_keys_for_key(key):
                for dep in rrev.get(rk, ()):
                    if dep not in seen:
                        seen.add(dep)
                        yield dep
            return
        keys = self._csr_keys
        range_dep_ptr = self._range_dep_ptr
        range_dep_idx = self._range_dep_idx
        for rid in self._get_spatial_index().containing_range_ids_for_key(key):
            for k in range(range_dep_ptr[rid], range_dep_ptr[rid + 1]):
                dep = keys[range_dep_idx[k]]
                if dep not in seen:
                    seen.add(dep)
                    yield dep

    def _iter_unguarded_dep_keys(self, key: NodeKey) -> Iterator[NodeKey]:
        """Iterate logical unguarded dependency keys resolved to `_nodes`."""
        has_ranges = self._has_range_edges()
        if not has_ranges:
            if self._staging:
                for dep in self._edges.get(key, ()):
                    if (key, dep) in self._guards:
                        continue
                    resolved = self._resolve_graph_endpoint(dep)
                    if resolved is not None:
                        yield resolved
                return
            i = self._node_index.get(key)
            if i is None:
                return
            keys = self._csr_keys
            col = self._col_idx
            guard_id = self._guard_id
            start, end = self._row_ptr[i], self._row_ptr[i + 1]
            for k in range(start, end):
                if guard_id[k]:
                    continue
                yield keys[col[k]]
            return

        seen: set[NodeKey] = set()
        if self._staging:
            for dep in self._edges.get(key, ()):
                if (key, dep) in self._guards:
                    continue
                resolved = self._resolve_graph_endpoint(dep)
                if resolved is not None and resolved not in seen:
                    seen.add(resolved)
                    yield resolved
            for rk in self._range_edges.get(key, ()):
                if (key, rk) in self._range_guards:
                    continue
                for member in self._iter_range_member_keys(rk):
                    if member not in seen:
                        seen.add(member)
                        yield member
            return

        i = self._node_index.get(key)
        if i is None:
            return
        keys = self._csr_keys
        col = self._col_idx
        guard_id = self._guard_id
        for k in range(self._row_ptr[i], self._row_ptr[i + 1]):
            if guard_id[k]:
                continue
            dep = keys[col[k]]
            if dep not in seen:
                seen.add(dep)
                yield dep
        idx = self._get_spatial_index()
        rects = self._range_rects
        cell_range_idx = self._cell_range_idx
        range_guard_id = self._range_guard_id
        for k in range(self._cell_range_ptr[i], self._cell_range_ptr[i + 1]):
            if range_guard_id[k]:
                continue
            for cid in idx.iter_member_cell_ids(rects[cell_range_idx[k]]):
                dep = keys[cid]
                if dep not in seen:
                    seen.add(dep)
                    yield dep

    def _csr_neighbor_ids(self, i: int, *, unguarded_only: bool = False) -> Iterator[int]:
        start, end = self._row_ptr[i], self._row_ptr[i + 1]
        col = self._col_idx
        if not unguarded_only:
            for k in range(start, end):
                yield col[k]
            return
        guard_id = self._guard_id
        for k in range(start, end):
            if not guard_id[k]:
                yield col[k]

    def _has_stored_edge(self, from_key: NodeKey, to_key: NodeKey) -> bool:
        if self._staging:
            deps = self._edges.get(from_key)
            return deps is not None and to_key in deps
        return self._csr_edge_slot(from_key, to_key) is not None

    # ---- durable node mutation ---------------------------------------------

    def set_node_value(self, key: NodeKey, value: Any) -> None:
        """Set a node's `value` field durably. Raises `KeyError` if missing.

        Increments `_value_generation` so evaluators can skip polling every
        leaf when no durable write has occurred since the last scan.
        """
        nk = normalize_key(key)
        node = self._nodes.get(nk)
        if node is None:
            raise KeyError(f"Cell {key} not found in graph")
        node.value = value
        self._value_generation += 1

    def set_node_metadata(self, key: NodeKey, metadata: Mapping[str, Any]) -> None:
        """Replace a node's metadata mapping durably.

        The provided mapping is copied; subsequent mutations to the caller's
        object do not affect graph state. Raises `KeyError` if the node is
        missing.
        """
        nk = normalize_key(key)
        node = self._nodes.get(nk)
        if node is None:
            raise KeyError(f"Cell {key} not found in graph")
        node.set_metadata(metadata)

    def set_node_formula(
        self,
        key: NodeKey,
        formula: str | None,
        normalized_formula: str | None,
    ) -> None:
        """Set a node's `formula` and parse it into `formula_ast`.

        Parses raw `formula` with axis intent when present; otherwise parses
        `normalized_formula` with the host cell as anchor when available
        (absolute-only when it is not). A successful parse is the source of
        the derived `normalized_formula` view. Unparseable formulas leave
        `formula_ast` unset and keep `normalized_formula` as fallback text.
        Edges are not recomputed; callers rewiring dependencies must update
        edges explicitly. Intended for projection authors building export-only
        graph views. For a topology-aware durable edit, use
        `replace_node_formula`. Drops `formula_shapes`; callers who want the
        overlay must rewarm. Does not validate formula/edge agreement; call
        `validate_consistency` after rewiring.

        Raises:
            KeyError: If the node is missing.
        """
        nk = normalize_key(key)
        node = self._nodes.get(nk)
        if node is None:
            raise KeyError(f"Cell {key} not found in graph")
        node.formula = formula
        ast: AstNode | None = None
        if formula is not None:
            ast = parse_preserving_axes_optional(formula, anchor=node.address or nk)
        if ast is None:
            ast = parse_formula_text(normalized_formula, anchor=node.address or nk)
        node.formula_ast = ast
        if ast is not None:
            node._unparseable_formula = None
        else:
            node._unparseable_formula = normalized_formula
        self._invalidate_formula_shapes()

    def replace_node_formula(
        self,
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
        max_range_cells: int | None = None,
    ) -> None:
        """Replace a node's formula and rewire outgoing edges from extraction.

        Unlike `set_node_formula` (the projection primitive), this recomputes
        leaf/formula state, outgoing guards, and provenance from the new
        formula. Newly referenced cells are materialized when `workbook` is
        provided. Named ranges that are not on the graph, dynamic
        OFFSET/INDIRECT/INDEX that need the book, and missing subgraph cells
        fail closed with `WorkbookContextRequiredError` when `workbook` is
        omitted — the graph is left unchanged.

        Incoming edges (dependents of this cell) are preserved. `formula_shapes`
        is dropped; callers who want the overlay must rewarm.

        Args:
            key: Existing node to edit.
            formula: New raw formula text, or `None` to clear the formula and
                become a leaf.
            normalized_formula: Fallback parse text when `formula` is
                unparseable. Ignored when `formula` parses.
            workbook: Source `.xlsx` used to resolve named ranges, dynamic
                refs, and to materialize off-path cells.
            dynamic_refs: Constraint-based dynamic-ref config forwarded to
                extraction when `workbook` is set.
            use_cached_dynamic_refs: Resolve OFFSET/INDIRECT/INDEX from cached
                workbook values (requires `workbook`).
            load_values: Load cached Excel values for newly materialized cells.
            capture_dependency_provenance: Record extraction provenance on new
                edges (default True).
            max_depth: BFS depth when materializing from `workbook`.
            expand_ranges: Expand rectangular refs to member cells.
            max_range_cells: Expansion budget; defaults to
                `DEFAULT_MAX_RANGE_CELLS`.

        Raises:
            KeyError: If the node is missing.
            WorkbookContextRequiredError: If workbook context is required and
                `workbook` is omitted.
        """
        self._require_materialized_edges("replace_node_formula")
        from .formula_replace import replace_node_formula as _replace
        from .parser import DEFAULT_MAX_RANGE_CELLS as _DEFAULT_MAX_RANGE_CELLS

        _replace(
            self,
            key,
            formula,
            normalized_formula,
            workbook=workbook,
            dynamic_refs=dynamic_refs,
            use_cached_dynamic_refs=use_cached_dynamic_refs,
            load_values=load_values,
            capture_dependency_provenance=capture_dependency_provenance,
            max_depth=max_depth,
            expand_ranges=expand_ranges,
            max_range_cells=(
                _DEFAULT_MAX_RANGE_CELLS if max_range_cells is None else max_range_cells
            ),
        )

    def set_node_ast(
        self,
        key: NodeKey,
        formula_ast: AstNode | None,
        *,
        formula: str | None | object = _FORMULA_UNSET,
    ) -> None:
        """Set a node's formula from `formula_ast`.

        Derives `normalized_formula` as absolute A1. Omit `formula` to leave
        the raw audit string unchanged. Pass `formula=` to set or clear it.
        Unset `formula_ast` clears the derived formula view and, unless
        `formula=` is passed, the raw audit string. Edges are not recomputed;
        callers rewiring dependencies must update edges explicitly. Drops
        `formula_shapes`; callers who want the overlay must rewarm. Does not
        validate formula/edge agreement; call `validate_consistency` after
        rewiring.

        Raises:
            KeyError: If the node is missing.
        """
        nk = normalize_key(key)
        node = self._nodes.get(nk)
        if node is None:
            raise KeyError(f"Cell {key} not found in graph")
        if formula is not _FORMULA_UNSET:
            node.formula = formula if isinstance(formula, str) or formula is None else None
        elif formula_ast is None:
            node.formula = None
        node.formula_ast = formula_ast
        node._unparseable_formula = None
        self._invalidate_formula_shapes()

    def remove_node(self, key: NodeKey) -> None:
        """Remove a node and all of its incident edges.

        Both outgoing dependency edges (direct and range) and incoming direct
        dependent edges are dropped, along with their guards and provenance.
        Incoming range membership updates automatically via `_nodes`. Stored
        `data_validations` for `key` are also dropped (`extracted_keys`
        continues to track the vacated cell so in-place write-back clears it on
        disk). Dependent formulas are not rewritten; callers collapsing nodes
        must update dependents explicitly. Node hooks are not invoked. Absent
        keys are a no-op. Does not validate remaining formulas; call
        `validate_consistency` after collapsing nodes.
        """
        nk = normalize_key(key)
        if nk not in self._nodes:
            return
        if self.edges_materialized:
            self._ensure_staging()
            for dep in list(self._edges.get(nk, set())):
                self._remove_edge(nk, dep)
            for dependent in list(self._reverse_edges.get(nk, set())):
                self._remove_edge(dependent, nk)
            for rk in list(self._range_edges.get(nk, set())):
                self._remove_range_edge(nk, rk)
            self._edges.pop(nk, None)
            self._reverse_edges.pop(nk, None)
            self._range_edges.pop(nk, None)
        self._nodes.pop(nk, None)
        self._spatial_index = None
        self._drop_validations_for((nk,))
        self.rebuild_adjacency()

    def _drop_validations_for(self, keys: Iterable[NodeKey]) -> None:
        if not self.data_validations:
            return
        from excel_grapher.core.cell_types import normalize_cell_type_env_key

        targets = {normalize_cell_type_env_key(key) for key in keys}
        if not targets:
            return
        self.data_validations = tuple(
            item
            for item in self.data_validations
            if normalize_cell_type_env_key(item.address) not in targets
        )

    def consistency_issues(self) -> tuple[GraphConsistencyIssue, ...]:
        """Return structured formula/edge/flag disagreements (empty if consistent)."""
        self._require_materialized_edges("consistency_issues")
        from .graph_consistency import collect_graph_consistency_issues

        return collect_graph_consistency_issues(self)

    def validate_consistency(self) -> None:
        """Raise `GraphConsistencyError` if formulas, edges, or flags disagree.

        Does not rewrite the graph. Opt-in for projection authors after
        `set_node_formula` / `add_edge` / `remove_node`.

        Raises:
            GraphConsistencyError: If any structured consistency issue is found.
        """
        self._require_materialized_edges("validate_consistency")
        from .graph_consistency import validate_graph_consistency

        validate_graph_consistency(self)

    def move_node(self, old_key: NodeKey, new_key: NodeKey) -> None:
        """Move a node to a new cell, preserving resolved formula targets.

        Excel cut/move: relative axes on the moved host are rewritten so they
        still resolve to the same cells against `new_key`. Dependents that
        resolved to `old_key` are rewritten to resolve to `new_key`. Absolute
        axes keep their kind. `normalized_formula` is a derived absolute-A1
        view and follows the rewritten AST. When `formula_shapes` is warmed,
        affected bindings are re-interned (shared relative params may split or
        join).

        Incoming edges from occupancy (range expansion, whole-column/row
        members) are dropped when the dependent formula was not rewritten to
        mention `new_key`. For compact range edges, dependents whose AST was
        rewritten have affected static range edges rederived from the rewritten
        AST, while vacated interior occupancy drops automatically via `_nodes`.
        Remaining `GuardExpr` trees rewrite `CellRef` keys and `RangeRef`
        endpoints. If the destination already has an incoming edge from the
        same dependent, guards merge with `or_guard` (`None` unconditional
        wins) and provenance merges with `merge_edge_provenance`.

        Stored `data_validations` on `old_key` are relocated to `new_key` (and
        any stale entries at `new_key` are dropped). `ValidationDomainSuggestion`
        entries are moved with their `address` updated verbatim: `formula1`,
        `formula2`, and `rule_id` on `DataValidationRule` are not rewritten, so
        self-referential custom rules or unqualified same-sheet list references
        moved across sheets are not automatically rebased.

        Assigning `Node.address` directly raises; geometry edits must go
        through this method.

        Args:
            old_key: Existing node key.
            new_key: Destination single-cell key.

        Raises:
            KeyError: If `old_key` is missing.
            ValueError: If `new_key` is not a single cell, already exists,
                an affected formula is unparseable, or a range edge / guard
                would split across sheets.
        """
        self._require_materialized_edges("move_node")
        old_nk = normalize_key(old_key)
        dest = parse_node_key(normalize_key(new_key))
        if not isinstance(dest, CellKey):
            raise ValueError(f"move_node destination must be a single cell, got {new_key!r}")
        new_nk = str(dest)
        if old_nk == new_nk:
            return
        node = self._nodes.get(old_nk)
        if node is None:
            raise KeyError(f"Cell {old_key} not found in graph")
        if new_nk in self._nodes:
            raise ValueError(f"Cell {new_key} already exists in graph")

        dependents = [key for key in self.get_dependents(old_nk) if key != old_nk]
        self._require_rewritable_formula(node, old_nk)
        for dep_key in dependents:
            dep_node = self._nodes.get(dep_key)
            if dep_node is None:
                continue
            self._require_rewritable_formula(dep_node, dep_key)
        for guard in self._iter_guard_exprs():
            rewrite_guard_keys(guard, old_nk, new_nk)

        has_ranges = self._has_range_edges()
        range_rewrites: dict[
            NodeKey,
            dict[RangeKey, tuple[list[tuple[CellKey | RangeKey, GuardExpr | None]], bool]],
        ] = {}

        new_host_ast: AstNode | None = node.formula_ast
        if node.formula_ast is not None:
            rebased = rebase_relative_axes(node.formula_ast, old_anchor=old_nk, new_anchor=new_nk)
            new_host_ast = retarget_resolved_refs(
                rebased, old_key=old_nk, new_key=new_nk, anchor=new_nk
            )
            if has_ranges and self.get_range_dependencies(old_nk):
                host_rr = _collect_ast_range_targets(
                    node.formula_ast,
                    new_host_ast,
                    old_anchor=old_nk,
                    new_anchor=new_nk,
                    named_ranges=self.named_ranges,
                )
                if host_rr:
                    range_rewrites[old_nk] = host_rr

        pending_dep_asts: list[tuple[NodeKey, Node, AstNode]] = []
        for dep_key in dependents:
            dep_node = self._nodes.get(dep_key)
            if dep_node is None or dep_node.formula_ast is None:
                continue
            dep_anchor = dep_node.address or dep_key
            new_ast = retarget_resolved_refs(
                dep_node.formula_ast,
                old_key=old_nk,
                new_key=new_nk,
                anchor=dep_anchor,
            )
            if new_ast is dep_node.formula_ast:
                continue
            if has_ranges and self.get_range_dependencies(dep_key):
                dep_rr = _collect_ast_range_targets(
                    dep_node.formula_ast,
                    new_ast,
                    old_anchor=dep_anchor,
                    new_anchor=dep_anchor,
                    named_ranges=self.named_ranges,
                )
                if dep_rr:
                    range_rewrites[dep_key] = dep_rr
            pending_dep_asts.append((dep_key, dep_node, new_ast))

        if node.formula_ast is not None:
            node.formula_ast = new_host_ast
        rewritten_dependents: list[NodeKey] = []
        for dep_key, dep_node, new_ast in pending_dep_asts:
            dep_node.formula_ast = new_ast
            rewritten_dependents.append(dep_key)

        self._relocate_graph_identity(
            old_nk,
            new_nk,
            node,
            rewritten_dependents=frozenset(rewritten_dependents),
            range_rewrites=range_rewrites,
        )
        if self.data_validations:
            from dataclasses import replace as dc_replace

            from excel_grapher.core.cell_types import normalize_cell_type_env_key

            old_addr = normalize_cell_type_env_key(old_nk)
            new_addr = normalize_cell_type_env_key(new_nk)
            relocated: list[ValidationDomainSuggestion] = []
            for item in self.data_validations:
                item_addr = normalize_cell_type_env_key(item.address)
                if item_addr == new_addr:
                    continue
                if item_addr == old_addr:
                    relocated.append(dc_replace(item, address=new_addr))
                else:
                    relocated.append(item)
            self.data_validations = tuple(relocated)
        self._refresh_move_provenance(new_nk, rewritten_dependents)
        self._reintern_moved_formula_shapes(old_nk, new_nk, rewritten_dependents)
        self.rebuild_adjacency()

    def _require_rewritable_formula(self, node: Node, key: NodeKey) -> None:
        if node.formula_ast is None and node.has_formula:
            raise ValueError(f"cannot rewrite unparseable formula at {key} when moving a node")

    def _relocate_graph_identity(
        self,
        old_key: NodeKey,
        new_key: NodeKey,
        node: Node,
        rewritten_dependents: frozenset[NodeKey],
        range_rewrites: Mapping[
            NodeKey,
            Mapping[RangeKey, tuple[list[tuple[CellKey | RangeKey, GuardExpr | None]], bool]],
        ] = {},
    ) -> None:
        self._ensure_staging()
        old_edges = {src: set(dsts) for src, dsts in self._edges.items() if dsts}
        old_guards = dict(self._guards)
        old_prov = dict(self._edge_provenance)
        old_range_edges = {src: set(rks) for src, rks in self._range_edges.items() if rks}
        old_range_guards = dict(self._range_guards)
        old_range_prov = dict(self._range_provenance)

        self._nodes.pop(old_key)
        node._relocate(new_key)
        self._nodes[new_key] = node
        self._spatial_index = None

        def swap(key: NodeKey) -> NodeKey:
            return new_key if key == old_key else key

        def keep_incoming(src: NodeKey, dst: NodeKey) -> bool:
            if dst != old_key:
                return True
            return src == old_key or src in rewritten_dependents

        guard_parts: dict[EdgeKey, list[GuardExpr | None]] = {}
        prov_parts: dict[EdgeKey, list[EdgeProvenance | None]] = {}
        new_edges: dict[NodeKey, set[NodeKey]] = {}
        new_reverse: dict[NodeKey, set[NodeKey]] = {}
        for src, dests in old_edges.items():
            for dst in sorted(dests):
                if not keep_incoming(src, dst):
                    continue
                new_src, new_dst = swap(src), swap(dst)
                new_edges.setdefault(new_src, set()).add(new_dst)
                new_reverse.setdefault(new_dst, set()).add(new_src)
                new_ek = (new_src, new_dst)
                g_old = old_guards.get((src, dst))
                guard_parts.setdefault(new_ek, []).append(
                    rewrite_guard_keys(g_old, old_key, new_key) if g_old is not None else None
                )
                prov_parts.setdefault(new_ek, []).append(old_prov.get((src, dst)))

        range_guard_parts: dict[RangeEdgeKey, list[GuardExpr | None]] = {}
        range_prov_parts: dict[RangeEdgeKey, list[EdgeProvenance | None]] = {}
        new_range_edges: dict[NodeKey, set[RangeKey]] = {}
        new_range_reverse: dict[RangeKey, set[NodeKey]] = {}
        for src, rks in old_range_edges.items():
            src_rewrites = range_rewrites.get(src)
            new_src = swap(src)
            for rk in sorted(rks):
                rg_old = old_range_guards.get((src, rk))
                rg_rewritten = (
                    rewrite_guard_keys(rg_old, old_key, new_key) if rg_old is not None else None
                )
                rp = old_range_prov.get((src, rk))
                rewrite_entry = src_rewrites.get(rk) if src_rewrites is not None else None
                if rewrite_entry is None:
                    emitted: list[tuple[CellKey | RangeKey, GuardExpr | None]] = [
                        (rk, rg_rewritten)
                    ]
                else:
                    target_entries, has_any_ast_guard = rewrite_entry
                    if len(target_entries) > 1 and has_any_ast_guard:
                        emitted = target_entries
                    else:
                        emitted = [(target, rg_rewritten) for target, _ in target_entries]
                for target, target_guard in emitted:
                    if isinstance(target, CellKey):
                        new_edges.setdefault(new_src, set()).add(target)
                        new_reverse.setdefault(target, set()).add(new_src)
                        new_ek = (new_src, target)
                        guard_parts.setdefault(new_ek, []).append(target_guard)
                        prov_parts.setdefault(new_ek, []).append(rp)
                    else:
                        new_range_edges.setdefault(new_src, set()).add(target)
                        new_range_reverse.setdefault(target, set()).add(new_src)
                        new_rek = (new_src, target)
                        range_guard_parts.setdefault(new_rek, []).append(target_guard)
                        range_prov_parts.setdefault(new_rek, []).append(rp)

        self._edges = new_edges
        self._reverse_edges = new_reverse
        self._range_edges = new_range_edges
        self._range_reverse_edges = new_range_reverse

        self._guards = {}
        for ek, parts in guard_parts.items():
            merged = _or_merge_optional_guards(parts)
            if merged is not None:
                self._guards[ek] = merged

        self._edge_provenance = {}
        for ek, parts in prov_parts.items():
            merged_prov = None
            for part in parts:
                merged_prov = merge_edge_provenance(merged_prov, part)
            if merged_prov is not None:
                self._edge_provenance[ek] = merged_prov

        self._range_guards = {}
        for rek, parts in range_guard_parts.items():
            merged = _or_merge_optional_guards(parts)
            if merged is not None:
                self._range_guards[rek] = merged

        self._range_provenance = {}
        for rek, parts in range_prov_parts.items():
            merged_prov = None
            for part in parts:
                merged_prov = merge_edge_provenance(merged_prov, part)
            if merged_prov is not None:
                self._range_provenance[rek] = merged_prov

        if self.leaf_classification is not None and old_key in self.leaf_classification:
            self.leaf_classification[new_key] = self.leaf_classification.pop(old_key)

    def _refresh_move_provenance(self, moved_key: NodeKey, dependents: list[NodeKey]) -> None:
        from .compression import refresh_direct_sites

        keys = [moved_key, *dependents]
        for key in keys:
            node = self._nodes.get(key)
            if node is None:
                continue
            normalized = node.normalized_formula
            for dep in self._iter_direct_dep_keys(key):
                prov = self._edge_provenance.get((key, dep))
                if prov is None or DependencyCause.direct_ref not in prov.causes:
                    continue
                self._edge_provenance[(key, dep)] = refresh_direct_sites(
                    prov, new_normalized=normalized, precedent_key=dep
                )

    def _reintern_moved_formula_shapes(
        self,
        old_key: NodeKey,
        new_key: NodeKey,
        dependents: list[NodeKey],
    ) -> None:
        table = self.formula_shapes
        if table is None:
            return
        table.drop_binding(old_key)
        for key in (new_key, *dependents):
            node = self._nodes.get(key)
            if node is not None and node.formula_ast is not None:
                table.rebind(key, node.formula_ast)
            else:
                table.drop_binding(key)
        table.prune_unused_shapes()

    # ---- internal accessors -------------------------------------------------

    def _get_internal_node(self, key: NodeKey) -> Node | None:
        """Internal accessor for the live stored `Node` (normalizes key).

        Internal-only: external callers must use `get_node` which returns an
        immutable `NodeView`.
        """
        return self._nodes.get(normalize_key(key))

    # ---- hooks --------------------------------------------------------------

    def register_hook(self, hook: NodeHook) -> None:
        self._hooks.append(hook)

    # ---- classifications / iterators ---------------------------------------

    def leaves(self) -> Iterator[NodeKey]:
        """Iterate over keys of leaf nodes (no dependencies)."""
        for key, node in self._nodes.items():
            if node.is_leaf:
                yield key

    def formula_nodes(self) -> Iterator[tuple[NodeKey, Node]]:
        """Iterate over (key, node) pairs for nodes that contain formulas.

        Formula cells are identified by `has_formula` (`formula_ast` or
        unparseable formula text). `normalized_formula` is a derived view.
        """
        for key, node in self._nodes.items():
            if node.has_formula:
                yield key, node

    def leaf_node_items(self) -> Iterator[tuple[NodeKey, Node]]:
        """Iterate over (key, node) pairs for leaf nodes (no cell dependencies)."""
        for key, node in self._nodes.items():
            if node.is_leaf:
                yield key, node

    def formula_keys(self) -> list[NodeKey]:
        """Return sorted list of keys for nodes that contain formulas."""
        return self.keys(
            order="workbook",
            source=(k for k, node in self._nodes.items() if node.has_formula),
        )

    def leaf_keys(self) -> list[NodeKey]:
        """Return sorted list of keys for nodes with no dependency edges (leaves)."""
        return self.keys(
            order="workbook", source=(k for k, node in self._nodes.items() if node.is_leaf)
        )

    def domain_for(self, key: NodeKey) -> CellType | None:
        """Return the bindings-owned domain for `key`, if one is attached."""
        if self.domains is not None:
            return self.domains.domain_for(str(key))
        if self.cell_type_env is None:
            return None
        getter = getattr(self.cell_type_env, "get", None)
        if getter is None:
            return None
        return getter(str(key))

    def attach_domains(
        self,
        bindings: Mapping[str, Any],
        *,
        workbook: Path | str | None = None,
        bindings_path: Path | str | None = None,
    ) -> SeriesDomainIndex:
        """Attach a lazy series-domain index without rebuilding the graph.

        Args:
            bindings: Loaded (merged) series binding manifest.
            workbook: Workbook path for range expansion and `from_workbook` reads.
            bindings_path: Sidecar path stored on the pickle/JSON handle.

        Returns:
            The attached `SeriesDomainIndex` (also exposed as `cell_type_env`).
        """
        from excel_grapher.series_bindings.domains import SeriesDomainIndex

        index = SeriesDomainIndex.from_bindings(
            bindings, workbook=workbook, graph=self, bindings_path=bindings_path
        )
        self.domains = index
        self.cell_type_env = index
        self._domains_handle = index.handle
        return index

    def target_keys(self) -> list[NodeKey]:
        """Return sorted list of keys marked as original build targets."""
        return self.keys(
            order="workbook", source=(k for k, node in self._nodes.items() if node.is_target)
        )

    def roots(self) -> Iterator[NodeKey]:
        """Iterate keys with no in-graph dependents (direct or via ranges)."""
        self._require_materialized_edges("roots")
        return self._iter_roots()

    def _iter_roots(self) -> Iterator[NodeKey]:
        if not self._has_range_edges():
            for key in self._nodes:
                if not any(self._iter_direct_dependent_keys(key)):
                    yield key
            return
        idx = self._get_spatial_index()
        for key in self._nodes:
            if any(self._iter_direct_dependent_keys(key)):
                continue
            coords = parse_cell_key_coords(key)
            if coords is not None and idx.has_containing_range(coords[0], coords[1], coords[2]):
                continue
            yield key

    # ---- adjacency helpers for cycle/order analysis ------------------------

    def _resolve_graph_endpoint(self, key: NodeKey) -> NodeKey | None:
        """Map an edge endpoint to a stored node key when present."""
        nk = normalize_key(key)
        if nk in self._nodes:
            return nk
        return None

    def cycle_report(self, *, cell_type_env: CellTypeEnv | None = None) -> CycleReport:
        """Classify must-cycles vs may-cycles, dropping guard-infeasible SCCs.

        When `cell_type_env` is omitted, uses `self.cell_type_env` (set by
        `create_dependency_graph` from `DynamicRefConfig`). Identity-formula
        cells are rewritten to their copied cell before guards are conjoined, so
        singleton leaf domains apply through aliases. Guard comparisons are first
        decided, where possible, from an affine/interval abstraction of the guard
        cells (`GuardConeAbstraction`).

        Each may-cycle is a residual component: the cyclic part of an SCC left
        after dropping edges whose guard alone is infeasible, and that still
        contains a guard-feasible cycle. It can be smaller than the SCC of the
        full graph.

        The env is the whole contract for leaf values: a leaf with a declared
        domain ranges over it, even when the workbook holds a literal there, and
        a leaf without one is unconstrained. Cycle analysis never assumes a leaf
        keeps its workbook value; pin such a leaf with a singleton domain (for
        example `Literal[0]`) to make it a constant.
        """
        self._require_materialized_edges("cycle_report")
        env = self.cell_type_env if cell_type_env is None else cell_type_env
        aliases = identity_alias_map(self._nodes)
        cone = GuardConeAbstraction(self._nodes, env)
        self._ensure_csr()
        n = len(self._csr_keys)
        keys = self._csr_keys
        r_count = len(self._range_keys)
        total_v = n + r_count

        if r_count == 0:

            def members_for_range(r: int) -> Iterator[int]:
                return iter(())

            def all_neighbors(v: int) -> Iterator[int]:
                return self._csr_neighbor_ids(v)

            def uncond_neighbors(v: int) -> Iterator[int]:
                return self._csr_neighbor_ids(v, unguarded_only=True)
        else:
            idx = self._get_spatial_index()
            range_rects = self._range_rects
            cell_range_ptr = self._cell_range_ptr
            cell_range_idx = self._cell_range_idx
            range_guard_id = self._range_guard_id
            row_ptr = self._row_ptr
            col_idx = self._col_idx
            guard_id = self._guard_id

            def members_for_range(r: int) -> Iterator[int]:
                return idx.iter_member_cell_ids(range_rects[r])

            def all_neighbors(v: int) -> Iterator[int]:
                if v < n:
                    for k in range(row_ptr[v], row_ptr[v + 1]):
                        yield col_idx[k]
                    for k in range(cell_range_ptr[v], cell_range_ptr[v + 1]):
                        yield n + cell_range_idx[k]
                    return
                yield from idx.iter_member_cell_ids(range_rects[v - n])

            def uncond_neighbors(v: int) -> Iterator[int]:
                if v < n:
                    for k in range(row_ptr[v], row_ptr[v + 1]):
                        if not guard_id[k]:
                            yield col_idx[k]
                    for k in range(cell_range_ptr[v], cell_range_ptr[v + 1]):
                        if not range_guard_id[k]:
                            yield n + cell_range_idx[k]
                    return
                yield from idx.iter_member_cell_ids(range_rects[v - n])

        must_id_sccs = _scc_cycle_ids(total_v, uncond_neighbors)
        must_sccs = [{keys[i] for i in scc if i < n} for scc in must_id_sccs]
        example_must = _find_cycle_path_ids(uncond_neighbors, keys, must_id_sccs, n_cells=n)

        may_vid_sccs: list[set[int]] = []
        may_sccs: list[set[NodeKey]] = []
        example_may: list[NodeKey] | None = None
        if len(self._guard_exprs) > 1:
            for scc_vids in _scc_cycle_ids(total_v, all_neighbors):
                scc_vid_set = set(scc_vids)
                if _subgraph_has_cycle_ids(scc_vid_set, uncond_neighbors):
                    continue
                seed = _seed_guard_constraints(
                    env,
                    _scc_guard_keys(self, scc_vid_set, aliases),
                )
                # Report the residual components that still carry a feasible cycle.
                for sub_vids in _edge_refuted_sub_sccs(
                    self,
                    scc_vid_set,
                    seed,
                    cell_type_env=env,
                    aliases=aliases,
                    cone=cone,
                    members_for_range=members_for_range,
                ):
                    if _subgraph_has_feasible_cycle(
                        self,
                        sub_vids,
                        cell_type_env=env,
                        aliases=aliases,
                        cone=cone,
                        seed=seed,
                        members_for_range=members_for_range,
                    ):
                        may_vid_sccs.append(sub_vids)
                        may_sccs.append({keys[v] for v in sub_vids if v < n})

        if may_vid_sccs:
            example_may = _find_feasible_cycle_path(
                self,
                may_vid_sccs[0],
                cell_type_env=env,
                aliases=aliases,
                cone=cone,
                members_for_range=members_for_range,
            )

        return CycleReport(
            has_must_cycles=bool(must_sccs),
            has_may_cycles=bool(may_sccs),
            must_cycles=must_sccs,
            may_cycles=may_sccs,
            example_must_cycle_path=example_must,
            example_may_cycle_path=example_may,
        )

    def _workbook_sorted_keys(self, keys: Iterable[NodeKey]) -> list[NodeKey]:
        """Return `keys` sorted by workbook sheet order, then row, then column."""
        materialized = list(keys)
        if not materialized:
            return []
        if self.sheet_order:
            return sort_node_keys(materialized, sheet_order=self.sheet_order)
        return sorted(materialized)

    def evaluation_order(
        self,
        *,
        strict: bool = True,
        iterate_enabled: bool | None = None,
        cell_type_env: CellTypeEnv | None = None,
    ) -> list[NodeKey]:
        """Return nodes in dependency-first order (leaves before formulas that use them).

        Edge direction is A -> B meaning A depends on B. This method returns an
        ordering suitable for sequential evaluation (dependencies first).

        If `iterate_enabled` is True (workbook has iterative calculation on), any
        must-cycle or may-cycle is rejected: generated Python does not emulate Excel's
        iterative convergence. Pass `False` or `None` to apply the usual strict /
        non-strict rules without this check.

        `cell_type_env` is forwarded to `cycle_report` so leaf-domain constraints
        can prove guarded cycles infeasible.
        """
        self._require_materialized_edges("evaluation_order")
        report = self.cycle_report(cell_type_env=cell_type_env)
        if iterate_enabled is True:
            if report.has_must_cycles:
                raise CycleError(
                    "Iterative calculation is enabled in the workbook, but unconditional "
                    "dependency cycles cannot be reproduced in generated code; break the cycle "
                    "or set calcPr iterate to 0 in the workbook, which may change Excel results.",
                    report.example_must_cycle_path or [],
                    is_must_cycle=True,
                )
            if report.has_may_cycles:
                raise CycleError(
                    "Iterative calculation is enabled in the workbook, but guarded (may-) "
                    "dependency cycles cannot be reproduced in generated code; break the cycle "
                    "or set calcPr iterate to 0 in the workbook, which may change Excel results.",
                    report.example_may_cycle_path or [],
                    is_must_cycle=False,
                )
        if report.has_must_cycles:
            raise CycleError(
                "Must-cycle detected; cannot compute evaluation order",
                report.example_must_cycle_path or [],
                is_must_cycle=True,
            )
        if report.has_may_cycles and strict:
            raise CycleError(
                "May-cycle detected (guarded edges); cannot compute evaluation order in strict mode",
                report.example_may_cycle_path or [],
                is_must_cycle=False,
            )

        exclude: set[NodeKey] = set()
        if report.has_may_cycles and not strict:
            exclude = {n for s in report.may_cycles for n in s}
            warnings.warn(
                f"May-cycles detected; excluding {len(exclude)} nodes from evaluation order",
                UserWarning,
                stacklevel=2,
            )

        self._ensure_csr()
        keys = self._csr_keys
        n = len(keys)
        r_count = len(self._range_keys)
        node_index = self._node_index
        sorted_keys = self._workbook_sorted_keys(keys)
        rank = [0] * n
        for pos_idx, k in enumerate(sorted_keys):
            rank[node_index[k]] = pos_idx
        exclude_ids = {node_index[k] for k in exclude if k in node_index}

        row_ptr = self._row_ptr
        col_idx = self._col_idx
        guard_id = self._guard_id
        cell_range_ptr = self._cell_range_ptr
        cell_range_idx = self._cell_range_idx
        range_guard_id = self._range_guard_id
        range_rects = self._range_rects
        idx = self._get_spatial_index() if r_count > 0 else None
        range_rank: list[int] = []
        if r_count > 0:
            if self.sheet_order:
                sheet_pos = {s: i for i, s in enumerate(self.sheet_order)}
                fallback_pos = len(sheet_pos)
                range_order = sorted(
                    range(r_count),
                    key=lambda r: (
                        sheet_pos.get(range_rects[r].sheet, fallback_pos),
                        range_rects[r].sheet,
                        range_rects[r].start_row,
                        range_rects[r].start_col,
                        range_rects[r].end_row,
                        range_rects[r].end_col,
                    ),
                )
            else:
                range_order = sorted(
                    range(r_count),
                    key=lambda r: (
                        range_rects[r].sheet,
                        range_rects[r].start_row,
                        range_rects[r].start_col,
                        range_rects[r].end_row,
                        range_rects[r].end_col,
                    ),
                )
            range_rank = [0] * r_count
            for pos_idx, r in enumerate(range_order):
                range_rank[r] = pos_idx

        order: list[NodeKey] = []
        perm = bytearray(n + r_count)
        temp = bytearray(n + r_count)

        def iter_children(v: int) -> Iterator[int]:
            if v < n:
                direct = [
                    col_idx[k]
                    for k in range(row_ptr[v], row_ptr[v + 1])
                    if not guard_id[k] and col_idx[k] not in exclude_ids
                ]
                if len(direct) > 1:
                    direct.sort(key=rank.__getitem__)
                yield from direct
                if r_count == 0:
                    return
                r_start, r_end = cell_range_ptr[v], cell_range_ptr[v + 1]
                if r_start == r_end:
                    return
                hubs = [
                    n + cell_range_idx[k] for k in range(r_start, r_end) if not range_guard_id[k]
                ]
                if len(hubs) > 1:
                    hubs.sort(key=lambda h: range_rank[h - n])
                yield from hubs
                return
            assert idx is not None
            if exclude_ids:
                for cid in idx.iter_member_cell_ids(range_rects[v - n]):
                    if cid not in exclude_ids:
                        yield cid
            else:
                yield from idx.iter_member_cell_ids(range_rects[v - n])

        for root_key in sorted_keys:
            root = node_index[root_key]
            if root in exclude_ids or perm[root]:
                continue
            temp[root] = 1
            stack: list[tuple[int, Iterator[int]]] = [(root, iter_children(root))]
            while stack:
                v, it = stack[-1]
                try:
                    w = next(it)
                except StopIteration:
                    stack.pop()
                    temp[v] = 0
                    perm[v] = 1
                    if v < n:
                        order.append(keys[v])
                    continue
                if perm[w]:
                    continue
                if temp[w]:
                    bad_key = keys[w] if w < n else (keys[v] if v < n else root_key)
                    raise CycleError(
                        f"Cycle detected involving {bad_key}", [bad_key], is_must_cycle=True
                    )
                temp[w] = 1
                stack.append((w, iter_children(w)))

        return order

    def compress_identity_transits(
        self,
        *,
        preserve: set[NodeKey] | None = None,
        record: IdentityTransitCompressionRecord | None = None,
    ) -> list[NodeKey]:
        """Remove identity transit nodes and rewire dependents.

        Transit nodes whose formula is a single cell reference to one dependency
        are removed, dependents' formulas are rewritten, and edges are rewired.
        Requires dependency provenance from graph construction with
        `capture_dependency_provenance=True` for safe edges.

        Identity forwarding rewrites `CellRefNode` leaves only. If a dependent
        mentions the transit as a `RangeNode` endpoint or a whole-column/row
        leaf, the transit is left in place so the formula cannot keep naming a
        removed node and range geometry is not rewritten.

        Skips `is_target` nodes and any keys in `preserve` so public extraction
        and series-bound addresses stay in the graph.

        Node hooks are not invoked for removed or updated nodes. Drops
        `formula_shapes`; callers who want the overlay must rewarm after
        compression. `write_workbook` persists this rewrite into a new
        `.xlsx`; prefer `IdentityTransitCompression().project` when the
        canonical graph must stay unchanged.

        Args:
            preserve: Node keys that must not be forwarded. Always unioned with
                `target_keys()` so marked targets stay public.
            record: When provided, populate with removal lineage for projection
                manifests.

        Returns:
            Keys of removed transit nodes, in removal order.
        """
        self._require_materialized_edges("compress_identity_transits")
        from .compression import (
            candidate_blocked_by_range_membership,
            clear_identity_singleton_ref_cache,
            compression_safe_provenance,
            identity_rewrite_sites_are_cell_refs,
            is_identity_transit,
            require_compression_provenance,
            snapshot_transit_node,
        )

        collapse_preserve = frozenset(self.target_keys())
        if preserve is not None:
            collapse_preserve |= frozenset(normalize_key(key) for key in preserve)

        require_compression_provenance(self)
        self._ensure_staging()
        clear_identity_singleton_ref_cache()
        try:
            heap: list[NodeKey] = list(self._nodes.keys())
            heapq.heapify(heap)
            removed: list[NodeKey] = []
            while heap:
                t_key = heapq.heappop(heap)
                if t_key not in self._nodes:
                    continue
                if t_key in collapse_preserve:
                    continue
                if candidate_blocked_by_range_membership(self, t_key):
                    continue
                r_key = is_identity_transit(self, t_key)
                if r_key is None:
                    continue
                dependents_t = self._reverse_edges.get(t_key, set())
                if not dependents_t:
                    continue
                ok = True
                for d_key in dependents_t:
                    prov = self._edge_provenance.get((d_key, t_key))
                    if not compression_safe_provenance(prov):
                        ok = False
                        break
                if not ok:
                    continue
                if not identity_rewrite_sites_are_cell_refs(self, t_key, dependents_t):
                    continue
                if not self._can_rewrite_transit_guards(dependents_t, t_key, r_key):
                    continue

                dependents_before = list(dependents_t)
                snapshot = snapshot_transit_node(self, t_key) if record is not None else None
                self._compress_one_transit(t_key, r_key, record=record)
                if record is not None and snapshot is not None:
                    record.note_removal(t_key, r_key, snapshot)
                removed.append(t_key)
                for d_key in dependents_before:
                    heapq.heappush(heap, d_key)
            if removed:
                self._drop_validations_for(removed)
            self.rebuild_adjacency()
            return removed
        finally:
            clear_identity_singleton_ref_cache()

    def compress_optimal(
        self,
        *,
        preserve: set[NodeKey] | None = None,
        record: OptimalCompressionRecord | None = None,
    ) -> list[NodeKey]:
        """Remove identity transits and inline single-call-site formula nodes.

        Collapses nodes when substitution is safe. Both identity-transit forwarding
        and formula inlining skip `is_target` nodes and any keys in `preserve`
        (external consumers such as series-bound public addresses). Forwarding
        targets are also protected from later inlining. Identity forwarding is
        cell-ref-only: a transit mentioned as a range endpoint or whole-column/row
        leaf is left in place. Drops `formula_shapes`; callers who want the overlay
        must rewarm after compression. `write_workbook` persists this rewrite into
        a new `.xlsx`; prefer `OptimalCompression().project` when the canonical
        graph must stay unchanged.

        Args:
            preserve: Node keys that must not be collapsed (forwarded or inlined).
                Always unioned with `target_keys()` so marked targets stay public.
            record: When provided, populate with removal lineage for projection.

        Returns:
            Keys of removed nodes, in removal order.
        """
        self._require_materialized_edges("compress_optimal")
        from .compression import (
            IdentityTransitCompressionRecord,
            _incoming_edge_substitutable,
            candidate_blocked_by_range_membership,
            clear_identity_singleton_ref_cache,
            compression_safe_provenance,
            dependent_context_substitutable,
            identity_rewrite_sites_are_cell_refs,
            is_identity_transit,
            node_body_substitutable,
            require_compression_provenance,
            snapshot_transit_node,
        )

        collapse_preserve = frozenset(self.target_keys())
        if preserve is not None:
            collapse_preserve |= frozenset(normalize_key(key) for key in preserve)
        forwarding_protected: set[NodeKey] = set()

        require_compression_provenance(self)
        self._ensure_staging()
        clear_identity_singleton_ref_cache()
        try:
            heap: list[NodeKey] = list(self._nodes.keys())
            heapq.heapify(heap)
            removed: list[NodeKey] = []
            while heap:
                t_key = heapq.heappop(heap)
                if t_key not in self._nodes:
                    continue
                if t_key in collapse_preserve:
                    continue
                if candidate_blocked_by_range_membership(self, t_key):
                    continue

                r_key = is_identity_transit(self, t_key)
                if r_key is not None:
                    dependents_t = self._reverse_edges.get(t_key, set())
                    if not dependents_t:
                        continue
                    ok = True
                    for d_key in dependents_t:
                        prov = self._edge_provenance.get((d_key, t_key))
                        if not compression_safe_provenance(prov):
                            ok = False
                            break
                    if not ok:
                        continue
                    if not identity_rewrite_sites_are_cell_refs(self, t_key, dependents_t):
                        continue
                    if not self._can_rewrite_transit_guards(dependents_t, t_key, r_key):
                        continue

                    dependents_before = list(dependents_t)
                    snapshot = snapshot_transit_node(self, t_key) if record is not None else None
                    id_record = IdentityTransitCompressionRecord()
                    self._compress_one_transit(t_key, r_key, record=id_record)
                    if record is not None and snapshot is not None:
                        record.note_forwarding(t_key, r_key, snapshot)
                        record.formula_rewrites.extend(id_record.formula_rewrites)
                    forwarding_protected.add(r_key)
                    removed.append(t_key)
                    for d_key in dependents_before:
                        heapq.heappush(heap, d_key)
                    continue

                t_node = self.get_node(t_key)
                if t_node is None or t_node.is_leaf or not t_node.has_formula:
                    continue
                if t_key in forwarding_protected:
                    continue

                dependents_t = self._reverse_edges.get(t_key, set())
                if len(dependents_t) != 1:
                    continue
                d_key = next(iter(dependents_t))
                if self._is_dependency_reachable(t_key, d_key):
                    continue
                if not _incoming_edge_substitutable(self, d_key, t_key):
                    continue
                if not node_body_substitutable(self, t_key):
                    continue
                if not dependent_context_substitutable(self, d_key, replacing=t_key):
                    continue

                snapshot = snapshot_transit_node(self, t_key) if record is not None else None
                self._inline_one_node(t_key, d_key, record=record)
                if record is not None and snapshot is not None:
                    record.note_inline(t_key, d_key, snapshot)
                removed.append(t_key)
                heapq.heappush(heap, d_key)
            if removed:
                self._drop_validations_for(removed)
            self.rebuild_adjacency()
            return removed
        finally:
            clear_identity_singleton_ref_cache()

    # ---- serialization ------------------------------------------------------

    def __reduce_ex__(self, protocol: SupportsIndex, /) -> str | tuple[Any, ...]:
        """Pickle via a multipart blob so unpickle peak stays near final size."""
        del protocol
        return (loads_graph_blob, (dumps_graph_blob(self),))

    def to_dict(self) -> dict[str, Any]:
        """Serialize this graph to a self-describing JSON-compatible dict.

        Runtime `_hooks`, `preparsed_formulas`, and `formula_shapes` are omitted.
        """
        from .serialization import graph_to_dict

        return graph_to_dict(self)

    @classmethod
    def from_dict(cls, payload: Mapping[str, Any]) -> DependencyGraph:
        """Rebuild a `DependencyGraph` from a `to_dict` payload."""
        from .serialization import graph_from_dict

        return graph_from_dict(payload)

    def _invalidate_formula_shapes(self) -> None:
        """Drop interned shapes after a formula rewrite.

        Does not rewarm. Call `warm_formula_shapes` and assign the result if
        the overlay is needed again. A live `FormulaEvaluator` still keeps
        its construction-time shape helpers until reconstructed.
        """
        self.formula_shapes = None

    # ---- internal edge mutation --------------------------------------------

    def _remove_edge(self, from_key: NodeKey, to_key: NodeKey) -> None:
        self._ensure_staging()
        _discard_adjacency(self._edges, from_key, to_key)
        _discard_adjacency(self._reverse_edges, to_key, from_key)
        ek = (from_key, to_key)
        self._guards.pop(ek, None)
        self._edge_provenance.pop(ek, None)

    def _remove_range_edge(self, from_key: NodeKey, range_key: RangeKey) -> None:
        self._ensure_staging()
        _discard_key_set(self._range_edges, from_key, range_key)
        _discard_key_set(self._range_reverse_edges, range_key, from_key)
        rek = (from_key, range_key)
        self._range_guards.pop(rek, None)
        self._range_provenance.pop(rek, None)
        self._spatial_index = None

    def _can_rewrite_transit_guards(
        self,
        dependents: Iterable[NodeKey],
        t_key: NodeKey,
        r_key: NodeKey,
    ) -> bool:
        """Return whether all guards on `dependents`' outgoing edges can safely rewrite `t_key -> r_key`."""
        for d_key in dependents:
            for dep in self._edges.get(d_key, ()):
                g = self._guards.get((d_key, dep))
                if g is None:
                    continue
                if _guard_has_range_ref_covering_key(g, t_key):
                    return False
                try:
                    rewrite_guard_keys(g, t_key, r_key)
                except ValueError:
                    return False
            for rk in self._range_edges.get(d_key, ()):
                rg = self._range_guards.get((d_key, rk))
                if rg is None:
                    continue
                if _guard_has_range_ref_covering_key(rg, t_key):
                    return False
                try:
                    rewrite_guard_keys(rg, t_key, r_key)
                except ValueError:
                    return False
        return True

    def _compress_one_transit(
        self,
        t_key: NodeKey,
        r_key: NodeKey,
        *,
        record: IdentityTransitCompressionRecord | None = None,
    ) -> None:
        from .compression import (
            FormulaRewrite,
            direct_provenance_for_key_in_normalized,
            refresh_direct_sites,
            replace_substrings_at_spans,
        )

        for d_key in list(self._reverse_edges.get(t_key, set())):
            prov = self._edge_provenance.get((d_key, t_key))
            guard = self._guards.get((d_key, t_key))
            if guard is not None:
                guard = rewrite_guard_keys(guard, t_key, r_key)
            d_node = self._nodes.get(d_key)
            if d_node is None:
                continue

            before_normalized = d_node.normalized_formula
            new_norm = before_normalized
            if d_node.formula_ast is not None:
                d_node.formula_ast = replace_resolved_cell_ref(
                    d_node.formula_ast,
                    old_key=t_key,
                    new_key=r_key,
                    anchor=d_node.address or d_key,
                )
                new_norm = unparse_normalized_formula(
                    d_node.formula_ast, anchor=d_node.address or d_key
                )
            elif isinstance(prov, EdgeProvenance) and prov.direct_sites_normalized and new_norm:
                new_norm = replace_substrings_at_spans(
                    new_norm, prov.direct_sites_normalized, r_key
                )
            elif new_norm and t_key in new_norm:
                new_norm = new_norm.replace(t_key, r_key)

            if d_node.formula_ast is None and before_normalized != new_norm:
                d_node.apply_formula_text(new_norm)

            if record is not None and before_normalized != new_norm:
                record.formula_rewrites.append(
                    FormulaRewrite(
                        dependent=d_key,
                        before_normalized=before_normalized,
                        after_normalized=new_norm,
                    )
                )

            if before_normalized != new_norm:
                self._invalidate_formula_shapes()

            self._remove_edge(d_key, t_key)

            # Rewrite guards mentioning `t_key` on all surviving direct and range
            # edges of `d_key` before merging the forwarded edge `(d_key, r_key)`.
            for dep in list(self._edges.get(d_key, set())):
                ek = (d_key, dep)
                existing_guard = self._guards.get(ek)
                if existing_guard is not None:
                    self._guards[ek] = rewrite_guard_keys(existing_guard, t_key, r_key)
            for rk in list(self._range_edges.get(d_key, set())):
                rek = (d_key, rk)
                existing_rguard = self._range_guards.get(rek)
                if existing_rguard is not None:
                    self._range_guards[rek] = rewrite_guard_keys(existing_rguard, t_key, r_key)

            new_prov = direct_provenance_for_key_in_normalized(new_norm, r_key)
            self.add_edge(d_key, r_key, guard=guard, provenance=new_prov)

            for dep in list(self._edges.get(d_key, set())):
                if dep == r_key:
                    continue
                old_dep_prov = self._edge_provenance.get((d_key, dep))
                if not isinstance(old_dep_prov, EdgeProvenance):
                    continue
                if DependencyCause.direct_ref not in old_dep_prov.causes:
                    continue
                self._edge_provenance[(d_key, dep)] = refresh_direct_sites(
                    old_dep_prov,
                    new_normalized=new_norm,
                    precedent_key=dep,
                )

        for dep in list(self._edges.get(t_key, set())):
            self._remove_edge(t_key, dep)
        self._nodes.pop(t_key, None)
        self._edges.pop(t_key, None)
        self._reverse_edges.pop(t_key, None)
        if self._spatial_index is not None:
            self._spatial_index.invalidate_forward()

    def _is_dependency_reachable(self, start: NodeKey, target: NodeKey) -> bool:
        """Return whether `target` is reachable from `start` along dependency edges."""
        if start == target:
            return True
        seen_cells: set[NodeKey] = {start}
        seen_ranges: set[RangeKey] = set()
        stack: list[NodeKey] = [start]
        has_ranges = self._has_range_edges()
        while stack:
            key = stack.pop()
            for dep in self._iter_direct_dep_keys(key):
                if dep == target:
                    return True
                if dep not in seen_cells:
                    seen_cells.add(dep)
                    stack.append(dep)
            if has_ranges:
                for rk in self._iter_range_dep_keys(key):
                    if rk in seen_ranges:
                        continue
                    seen_ranges.add(rk)
                    for member in self._iter_range_member_keys(rk):
                        if member == target:
                            return True
                        if member not in seen_cells:
                            seen_cells.add(member)
                            stack.append(member)
        return False

    def _inline_one_node(
        self,
        t_key: NodeKey,
        d_key: NodeKey,
        *,
        record: OptimalCompressionRecord | None = None,
    ) -> None:
        from .compression import (
            FormulaRewrite,
            direct_provenance_for_key_in_normalized,
            merge_inline_edge_guards,
            refresh_direct_sites,
            substitute_body_at_spans,
        )

        t_node = self._nodes.get(t_key)
        d_node = self._nodes.get(d_key)
        if t_node is None or d_node is None:
            return
        if t_node.formula_ast is None and t_node.normalized_formula is None:
            return

        prov = self._edge_provenance.get((d_key, t_key))
        if not isinstance(prov, EdgeProvenance):
            return

        before_normalized = d_node.normalized_formula
        new_norm = before_normalized
        if d_node.formula_ast is not None and t_node.formula_ast is not None:
            d_node.formula_ast = replace_resolved_cell_ref(
                d_node.formula_ast,
                old_key=t_key,
                new_key=t_key,
                anchor=d_node.address or d_key,
                replacement=bind_axes(t_node.formula_ast, t_node.address or t_key),
            )
            new_norm = unparse_normalized_formula(
                d_node.formula_ast, anchor=d_node.address or d_key
            )
            self._invalidate_formula_shapes()
        elif (
            new_norm is not None
            and t_node.normalized_formula is not None
            and prov.direct_sites_normalized
        ):
            new_norm = substitute_body_at_spans(
                new_norm,
                prov.direct_sites_normalized,
                t_node.normalized_formula,
            )
            if before_normalized != new_norm:
                d_node.apply_formula_text(new_norm)
                self._invalidate_formula_shapes()

        if record is not None and before_normalized != new_norm:
            record.formula_rewrites.append(
                FormulaRewrite(
                    dependent=d_key,
                    before_normalized=before_normalized,
                    after_normalized=new_norm,
                )
            )

        d_other_deps = set(self._edges.get(d_key, set())) - {t_key}
        t_deps = set(self._edges.get(t_key, set()))
        d_dep_guards = {dep: self._guards.get((d_key, dep)) for dep in d_other_deps}
        t_dep_guards = {dep: self._guards.get((t_key, dep)) for dep in t_deps}
        old_dependent_provenance: dict[NodeKey, EdgeProvenance] = {}
        for dep in d_other_deps:
            prov = self.get_direct_edge_attrs(d_key, dep).provenance
            if isinstance(prov, EdgeProvenance):
                old_dependent_provenance[dep] = prov

        for dep in list(self._edges.get(d_key, set())):
            self._remove_edge(d_key, dep)

        inherited_deps = t_deps - d_other_deps
        for dep in d_other_deps | t_deps:
            guard = merge_inline_edge_guards(
                dependent_guard=d_dep_guards.get(dep),
                dependent_has_edge=dep in d_other_deps,
                transit_guard=t_dep_guards.get(dep),
                transit_has_edge=dep in t_deps,
            )
            if dep in inherited_deps:
                new_prov = direct_provenance_for_key_in_normalized(new_norm, dep)
            else:
                old_prov = old_dependent_provenance.get(dep)
                if old_prov is not None:
                    new_prov = refresh_direct_sites(
                        old_prov,
                        new_normalized=new_norm,
                        precedent_key=dep,
                    )
                else:
                    new_prov = direct_provenance_for_key_in_normalized(new_norm, dep)
            self.add_edge(d_key, dep, guard=guard, provenance=new_prov)

        for dep in list(self._edges.get(t_key, set())):
            self._remove_edge(t_key, dep)
        self._nodes.pop(t_key, None)
        self._edges.pop(t_key, None)
        self._reverse_edges.pop(t_key, None)
        if self._spatial_index is not None:
            self._spatial_index.invalidate_forward()


def _conjoin_optional_guards(a: GuardExpr | None, b: GuardExpr | None) -> GuardExpr | None:
    """Conjoin two optional branch guards (`None` is unconditional/opaque)."""
    if a is None:
        return b
    if b is None:
        return a
    if a == b:
        return a
    return intern_guard(And((a, b)))


def _collect_ast_range_targets(
    old_ast: AstNode,
    new_ast: AstNode,
    *,
    old_anchor: CellKey | str,
    new_anchor: CellKey | str,
    named_ranges: dict[str, tuple[str, str]] | None = None,
) -> dict[RangeKey, tuple[list[tuple[CellKey | RangeKey, GuardExpr | None]], bool]]:
    """Return `{old_range_key: ([(new_target, branch_guard), ...], has_ast_guard)}`.

    Walks `(old_ast, new_ast)` in lockstep while tracking enclosing conditional
    branch guards (`IF`, `IFS`, `CHOOSE`, `SWITCH`) parsed from `new_ast`. When
    multiple differently oriented references canonicalize to the same
    `old_range_key` (for example `IF(Z1=1,SUM(A1:B2),0)+SUM(B1:A2)`), moving
    one corner (`A1 -> D1`) splits them into distinct rectangles and preserves
    each target's exact branch guard rather than copying the pre-move merged
    guard onto every split target.
    """
    from .parser import parse_guard_expr

    try:
        new_sheet, _ = parse_address(str(new_anchor))
    except ValueError:
        new_sheet = ""

    def _parse_cond(node: AstNode) -> GuardExpr | None:
        rendered = unparse_normalized_formula(node, anchor=new_anchor)
        expr_text = rendered[1:] if rendered.startswith("=") else rendered
        return parse_guard_expr(expr_text, current_sheet=new_sheet, named_ranges=named_ranges)

    # old_rk -> target -> list of occurrence branch guards
    all_target_guards: dict[RangeKey, dict[CellKey | RangeKey, list[GuardExpr | None]]] = {}
    changed_keys: set[RangeKey] = set()
    ast_guarded_keys: set[RangeKey] = set()

    def walk(old_cur: AstNode, new_cur: AstNode, branch_guard: GuardExpr | None) -> None:
        if isinstance(old_cur, RangeNode) and isinstance(new_cur, RangeNode):
            old_s = resolve_cell_ref(old_cur.start_ref, old_anchor)
            old_e = resolve_cell_ref(old_cur.end_ref, old_anchor)
            new_s = resolve_cell_ref(new_cur.start_ref, new_anchor)
            new_e = resolve_cell_ref(new_cur.end_ref, new_anchor)
            try:
                old_parsed = parse_node_key(f"{old_s}:{old_e}")
            except ValueError:
                return
            if not isinstance(old_parsed, RangeKey):
                return
            if old_s == new_s and old_e == new_e:
                new_parsed: CellKey | RangeKey = old_parsed
            else:
                try:
                    parsed = parse_node_key(f"{new_s}:{new_e}")
                except ValueError as exc:
                    raise ValueError(
                        f"move_node would split range {old_parsed} across sheets ({new_s}:{new_e})"
                    ) from exc
                if not isinstance(parsed, (CellKey, RangeKey)):
                    return
                new_parsed = parsed
                if new_parsed != old_parsed:
                    changed_keys.add(old_parsed)
            if branch_guard is not None:
                ast_guarded_keys.add(old_parsed)
            all_target_guards.setdefault(old_parsed, {}).setdefault(new_parsed, []).append(
                branch_guard
            )
            return

        if isinstance(old_cur, FunctionCallNode) and isinstance(new_cur, FunctionCallNode):
            fn = new_cur.name.upper()
            n_args = len(new_cur.args)
            if fn == "IF" and n_args in (2, 3):
                walk(old_cur.args[0], new_cur.args[0], branch_guard)
                cond_guard = _parse_cond(new_cur.args[0])
                walk(
                    old_cur.args[1],
                    new_cur.args[1],
                    _conjoin_optional_guards(branch_guard, cond_guard),
                )
                if n_args == 3:
                    else_cond = None if cond_guard is None else intern_guard(Not(cond_guard))
                    walk(
                        old_cur.args[2],
                        new_cur.args[2],
                        _conjoin_optional_guards(branch_guard, else_cond),
                    )
                return
            if fn == "IFS" and n_args >= 2:
                pair_count = n_args // 2
                prev_negs: list[GuardExpr] = []
                for idx_p in range(pair_count):
                    c_i = idx_p * 2
                    v_i = c_i + 1
                    walk(old_cur.args[c_i], new_cur.args[c_i], branch_guard)
                    cond_guard = _parse_cond(new_cur.args[c_i])
                    if cond_guard is None:
                        step_guard: GuardExpr | None = None
                    else:
                        ops: list[GuardExpr] = [cond_guard, *prev_negs]
                        step_guard = ops[0] if len(ops) == 1 else intern_guard(And(tuple(ops)))
                        prev_negs.append(intern_guard(Not(cond_guard)))
                    walk(
                        old_cur.args[v_i],
                        new_cur.args[v_i],
                        _conjoin_optional_guards(branch_guard, step_guard),
                    )
                if n_args % 2 == 1:
                    default_guard: GuardExpr | None = (
                        None
                        if not prev_negs
                        else (
                            prev_negs[0]
                            if len(prev_negs) == 1
                            else intern_guard(And(tuple(prev_negs)))
                        )
                    )
                    walk(
                        old_cur.args[-1],
                        new_cur.args[-1],
                        _conjoin_optional_guards(branch_guard, default_guard),
                    )
                return
            if fn == "CHOOSE" and n_args >= 2:
                walk(old_cur.args[0], new_cur.args[0], branch_guard)
                index_expr = _parse_cond(new_cur.args[0])
                for choice_idx in range(1, n_args):
                    choice_guard = (
                        None
                        if index_expr is None
                        else intern_guard(Compare(index_expr, "=", GuardLiteral(choice_idx)))
                    )
                    walk(
                        old_cur.args[choice_idx],
                        new_cur.args[choice_idx],
                        _conjoin_optional_guards(branch_guard, choice_guard),
                    )
                return
            if fn == "SWITCH" and n_args >= 3:
                walk(old_cur.args[0], new_cur.args[0], branch_guard)
                expr_ge = _parse_cond(new_cur.args[0])
                rem = n_args - 1
                pair_count = rem // 2
                match_negs: list[GuardExpr] = []
                for idx_p in range(pair_count):
                    v_i = 1 + idx_p * 2
                    r_i = v_i + 1
                    walk(old_cur.args[v_i], new_cur.args[v_i], branch_guard)
                    val_ge = _parse_cond(new_cur.args[v_i])
                    match_g = (
                        None
                        if expr_ge is None or val_ge is None
                        else intern_guard(Compare(expr_ge, "=", val_ge))
                    )
                    if match_g is None:
                        case_g: GuardExpr | None = None
                    else:
                        ops2: list[GuardExpr] = [match_g, *match_negs]
                        case_g = ops2[0] if len(ops2) == 1 else intern_guard(And(tuple(ops2)))
                        match_negs.append(intern_guard(Not(match_g)))
                    walk(
                        old_cur.args[r_i],
                        new_cur.args[r_i],
                        _conjoin_optional_guards(branch_guard, case_g),
                    )
                if rem % 2 == 1:
                    default_sw: GuardExpr | None = (
                        None
                        if not match_negs
                        else (
                            match_negs[0]
                            if len(match_negs) == 1
                            else intern_guard(And(tuple(match_negs)))
                        )
                    )
                    walk(
                        old_cur.args[-1],
                        new_cur.args[-1],
                        _conjoin_optional_guards(branch_guard, default_sw),
                    )
                return
            for oa, na in zip(old_cur.args, new_cur.args, strict=True):
                walk(oa, na, branch_guard)
            return

        if isinstance(old_cur, BinaryOpNode) and isinstance(new_cur, BinaryOpNode):
            walk(old_cur.left, new_cur.left, branch_guard)
            walk(old_cur.right, new_cur.right, branch_guard)
            return
        if isinstance(old_cur, UnaryOpNode) and isinstance(new_cur, UnaryOpNode):
            walk(old_cur.operand, new_cur.operand, branch_guard)

    walk(old_ast, new_ast, None)
    out: dict[RangeKey, tuple[list[tuple[CellKey | RangeKey, GuardExpr | None]], bool]] = {}
    for rk in all_target_guards:
        if rk not in changed_keys:
            continue
        entries = [
            (target, _or_merge_optional_guards(guards))
            for target, guards in all_target_guards[rk].items()
        ]
        out[rk] = (entries, rk in ast_guarded_keys)
    return out


def _collect_graph_keys(g: DependencyGraph) -> list[str]:
    seen: set[str] = set()

    def add(s: str) -> None:
        seen.add(s)

    for k in g._nodes:
        add(k)
        for d in g._iter_direct_dep_keys(k):
            add(d)
        for d in g._iter_direct_dependent_keys(k):
            add(d)
    for a, b in g._guards:
        add(a)
        add(b)
    for a, b in g._edge_provenance:
        add(a)
        add(b)
    for a in g._range_edges:
        add(a)
    for a, _rk in g._range_guards:
        add(a)
    for a, _rk in g._range_provenance:
        add(a)
    for guard in g._iter_guard_exprs():
        _guard_collect_cellref_keys(guard, add)
    if g.leaf_classification:
        for k in g.leaf_classification:
            add(k)
    return sorted(seen)


def _guard_collect_cellref_keys(expr: GuardExpr, add: Callable[[str], None]) -> None:
    if isinstance(expr, CellRef):
        add(expr.key)
    elif isinstance(expr, (Compare, Arith)):
        _guard_collect_cellref_keys(expr.left, add)
        _guard_collect_cellref_keys(expr.right, add)
    elif isinstance(expr, (Not, Neg)):
        _guard_collect_cellref_keys(expr.operand, add)
    elif isinstance(expr, (And, Or)):
        for o in expr.operands:
            _guard_collect_cellref_keys(o, add)


def _intern_guard_cell_refs(
    expr: GuardExpr,
    keys: list[str],
    *,
    key_index: dict[str, int] | None = None,
) -> GuardExpr:
    rev = key_index if key_index is not None else {s: i for i, s in enumerate(keys)}
    canon = keys

    def ckey(s: str) -> NodeKey:
        return canon[rev[s]]

    def rec(e: GuardExpr) -> GuardExpr:
        if isinstance(e, CellRef):
            return CellRef(key=ckey(e.key))
        if isinstance(e, (Compare, Arith)):
            return type(e)(left=rec(e.left), op=e.op, right=rec(e.right))
        if isinstance(e, (Not, Neg)):
            return type(e)(operand=rec(e.operand))
        if isinstance(e, And):
            return And(operands=tuple(rec(o) for o in e.operands))
        if isinstance(e, Or):
            return Or(operands=tuple(rec(o) for o in e.operands))
        return e

    return intern_guard(rec(expr))


def _scc_cycle_ids(
    n: int,
    neighbors: Callable[[int], Iterable[int]],
) -> list[list[int]]:
    """Return cyclic SCCs as lists of node ids (size>1 or self-loop)."""
    sccs, self_loop = _tarjan_scc_ids(n, neighbors)
    return [scc for scc in sccs if len(scc) > 1 or self_loop[scc[0]]]


def _tarjan_scc_ids(
    n: int,
    neighbors: Callable[[int], Iterable[int]],
) -> tuple[list[list[int]], bytearray]:
    """Iterative Tarjan's strongly connected components over `0 .. n - 1`."""
    index = 0
    stack: list[int] = []
    on_stack = bytearray(n)
    self_loop = bytearray(n)
    indices = [-1] * n
    lowlinks = [0] * n
    result: list[list[int]] = []

    for root in range(n):
        if indices[root] >= 0:
            continue
        indices[root] = index
        lowlinks[root] = index
        index += 1
        stack.append(root)
        on_stack[root] = 1
        call_stack: list[tuple[int, Iterator[int]]] = [(root, iter(neighbors(root)))]

        while call_stack:
            v, it = call_stack[-1]
            try:
                w = next(it)
            except StopIteration:
                call_stack.pop()
                if lowlinks[v] == indices[v]:
                    scc: list[int] = []
                    while True:
                        node = stack.pop()
                        on_stack[node] = 0
                        scc.append(node)
                        if node == v:
                            break
                    result.append(scc)
                if call_stack:
                    parent = call_stack[-1][0]
                    if lowlinks[v] < lowlinks[parent]:
                        lowlinks[parent] = lowlinks[v]
                continue

            if w == v:
                self_loop[v] = 1
            if indices[w] < 0:
                indices[w] = index
                lowlinks[w] = index
                index += 1
                stack.append(w)
                on_stack[w] = 1
                call_stack.append((w, iter(neighbors(w))))
            elif on_stack[w] and indices[w] < lowlinks[v]:
                lowlinks[v] = indices[w]

    return result, self_loop


def _subgraph_has_cycle_ids(
    nodes: set[int],
    neighbors: Callable[[int], Iterable[int]],
) -> bool:
    if not nodes:
        return False
    ordered = list(nodes)
    local = {node: i for i, node in enumerate(ordered)}

    def local_neighbors(i: int) -> Iterator[int]:
        for w in neighbors(ordered[i]):
            j = local.get(w)
            if j is not None:
                yield j

    return bool(_scc_cycle_ids(len(ordered), local_neighbors))


def _project_virtual_cycle_path(
    path: list[int],
    keys: Sequence[NodeKey],
    n_cells: int,
) -> list[NodeKey]:
    """Strip virtual range hub vertices (`>= n_cells`) from a closed cycle path."""
    body = [keys[v] for v in path[:-1] if v < n_cells]
    if not body:
        return []
    body.append(body[0])
    return body


def _find_cycle_path_ids(
    neighbors: Callable[[int], Iterable[int]],
    keys: Sequence[NodeKey],
    cyclic_sccs: list[list[int]],
    *,
    n_cells: int | None = None,
) -> list[NodeKey] | None:
    """Find one cycle path within the cyclic SCCs (best-effort, iterative)."""
    allowed = {node for scc in cyclic_sccs for node in scc}
    if not allowed:
        return None
    cell_limit = len(keys) if n_cells is None else n_cells
    visited: set[int] = set()
    in_stack: set[int] = set()

    for start in allowed:
        if start in visited:
            continue
        visited.add(start)
        path_stack: list[int] = [start]
        in_stack.add(start)
        call_stack: list[tuple[int, Iterator[int]]] = [(start, iter(neighbors(start)))]
        while call_stack:
            v, it = call_stack[-1]
            try:
                w = next(it)
            except StopIteration:
                call_stack.pop()
                path_stack.pop()
                in_stack.remove(v)
                continue
            if w not in allowed:
                continue
            if w in in_stack:
                i = path_stack.index(w)
                return _project_virtual_cycle_path(path_stack[i:] + [w], keys, cell_limit)
            if w not in visited:
                visited.add(w)
                path_stack.append(w)
                in_stack.add(w)
                call_stack.append((w, iter(neighbors(w))))
    return None


def _apply_guard_constraints(
    constraints: GuardConstraints,
    guard: GuardExpr | None,
    *,
    cell_type_env: CellTypeEnv | None = None,
    aliases: Mapping[NodeKey, NodeKey] | None = None,
    cone: GuardConeAbstraction | None = None,
) -> list[GuardConstraints]:
    """Conjoin an edge guard onto the current constraints.

    For disjunctive guards (OR), this returns multiple possible constraint sets,
    one per feasible disjunct (best-effort). This keeps cycle feasibility checks
    conservative without requiring full boolean reasoning.

    When `cone` is given, comparisons it decides are folded first; a guard
    that folds to false yields no constraint sets.
    """
    if guard is not None and cone is not None:
        folded = cone.simplify(guard)
        if folded is False:
            return []
        guard = None if folded is True else folded
    if guard is not None and aliases:
        guard = rewrite_guard_aliases(guard, aliases)
    if guard is None:
        return [constraints]
    if isinstance(guard, Or):
        out: list[GuardConstraints] = []
        # Best-effort: branch on each disjunct and keep feasible ones.
        for g in guard.operands:
            nxt = constraints.add(g, cell_type_env=cell_type_env)
            if nxt is None:
                continue
            out.append(nxt)
            # Avoid pathological blow-ups.
            if len(out) >= 32:
                break
        return out
    nxt = constraints.add(guard, cell_type_env=cell_type_env)
    return [] if nxt is None else [nxt]


def _default_range_members(graph: DependencyGraph) -> Callable[[int], Iterable[int]]:
    """Build a streaming `range_id -> member cell_ids` lookup over `graph`."""
    r_count = len(graph._range_keys)
    if r_count == 0:
        return lambda _r: ()
    idx = graph._get_spatial_index()
    rects = graph._range_rects

    def lookup(r: int) -> Iterator[int]:
        return idx.iter_member_cell_ids(rects[r])

    return lookup


def _iter_intra_scc_outgoing(
    graph: DependencyGraph,
    vids: set[int],
    v: int,
    *,
    members_for_range: Callable[[int], Iterable[int]],
) -> Iterator[tuple[int, GuardExpr | None]]:
    """Yield `(w, guard)` for every virtual edge `v -> w` with `w in vids`.

    Cell vertices are `0 .. N - 1`, virtual range hubs are `N .. N + R - 1`.
    Guards on `(u -> N + r)` come from `_range_guard_id`, while hub-to-member
    edges `(N + r -> v)` are unconditional (`None`).
    """
    n = len(graph._csr_keys)
    if v < n:
        row_ptr = graph._row_ptr
        col_idx = graph._col_idx
        guard_id = graph._guard_id
        guard_exprs = graph._guard_exprs
        for k in range(row_ptr[v], row_ptr[v + 1]):
            w = col_idx[k]
            if w in vids:
                gid = guard_id[k]
                expr = guard_exprs[gid] if gid else None
                yield w, expr if isinstance(expr, GuardExpr) else None
        if graph._cell_range_idx:
            cell_range_ptr = graph._cell_range_ptr
            cell_range_idx = graph._cell_range_idx
            range_guard_id = graph._range_guard_id
            for k in range(cell_range_ptr[v], cell_range_ptr[v + 1]):
                hub = n + cell_range_idx[k]
                if hub in vids:
                    gid = range_guard_id[k]
                    expr = guard_exprs[gid] if gid else None
                    yield hub, expr if isinstance(expr, GuardExpr) else None
    else:
        for w in members_for_range(v - n):
            if w in vids:
                yield w, None


def _scc_guard_keys(
    graph: DependencyGraph,
    vids: set[int],
    aliases: Mapping[NodeKey, NodeKey] | None,
) -> set[NodeKey]:
    """Return cells mentioned by intra-SCC virtual edge guards, before and after aliasing."""
    n = len(graph._csr_keys)
    row_ptr = graph._row_ptr
    col_idx = graph._col_idx
    guard_id = graph._guard_id
    guard_exprs = graph._guard_exprs
    has_ranges = bool(graph._cell_range_idx)
    cell_range_ptr = graph._cell_range_ptr
    cell_range_idx = graph._cell_range_idx
    range_guard_id = graph._range_guard_id

    keys: set[NodeKey] = set()
    for v in vids:
        if v >= n:
            continue
        for k in range(row_ptr[v], row_ptr[v + 1]):
            if col_idx[k] in vids:
                gid = guard_id[k]
                expr = guard_exprs[gid] if gid else None
                if isinstance(expr, GuardExpr):
                    keys |= guard_cell_keys(expr)
                    if aliases:
                        keys |= guard_cell_keys(rewrite_guard_aliases(expr, aliases))
        if has_ranges:
            for k in range(cell_range_ptr[v], cell_range_ptr[v + 1]):
                if (n + cell_range_idx[k]) in vids:
                    gid = range_guard_id[k]
                    expr = guard_exprs[gid] if gid else None
                    if isinstance(expr, GuardExpr):
                        keys |= guard_cell_keys(expr)
                        if aliases:
                            keys |= guard_cell_keys(rewrite_guard_aliases(expr, aliases))
    return keys


def _seed_guard_constraints(
    cell_type_env: CellTypeEnv | None, keys: Iterable[NodeKey]
) -> GuardConstraints:
    """Seed singleton domains of `keys` only; other pins cannot affect consistency."""
    seed = GuardConstraints()
    if cell_type_env is None:
        return seed
    seeded = seed.seed_cell_type_env(cell_type_env, keys=keys)
    return seed if seeded is None else seeded


def _edge_refuted_sub_sccs(
    graph: DependencyGraph,
    vids: set[int],
    seed: GuardConstraints,
    *,
    cell_type_env: CellTypeEnv | None,
    aliases: Mapping[NodeKey, NodeKey] | None,
    cone: GuardConeAbstraction | None,
    members_for_range: Callable[[int], Iterable[int]] | None = None,
) -> list[set[int]]:
    """Drop edges whose guard alone is infeasible, then return the cyclic virtual sub-SCCs.

    Any feasible cycle in `vids` lies inside one of the returned sets, since
    constraints only grow along a path.
    """
    ordered = list(vids)
    local = {vid: i for i, vid in enumerate(ordered)}
    range_lookup = (
        members_for_range if members_for_range is not None else _default_range_members(graph)
    )

    def feasible_local_neighbors(local_i: int) -> Iterator[int]:
        v = ordered[local_i]
        for w, guard in _iter_intra_scc_outgoing(graph, vids, v, members_for_range=range_lookup):
            if guard is None or _apply_guard_constraints(
                seed, guard, cell_type_env=cell_type_env, aliases=aliases, cone=cone
            ):
                yield local[w]

    return [
        {ordered[i] for i in scc} for scc in _scc_cycle_ids(len(ordered), feasible_local_neighbors)
    ]


def _search_feasible_cycle_vids(
    graph: DependencyGraph,
    vids: set[int],
    *,
    cell_type_env: CellTypeEnv | None = None,
    aliases: Mapping[NodeKey, NodeKey] | None = None,
    cone: GuardConeAbstraction | None = None,
    seed: GuardConstraints | None = None,
    members_for_range: Callable[[int], Iterable[int]] | None = None,
) -> list[int] | None:
    """Iterative DFS finding one guard-feasible cycle of virtual ids in `vids`."""
    range_lookup = (
        members_for_range if members_for_range is not None else _default_range_members(graph)
    )
    if seed is None:
        seed = _seed_guard_constraints(cell_type_env, _scc_guard_keys(graph, vids, aliases))

    def transitions(v: int, c: GuardConstraints) -> Iterator[tuple[int, GuardConstraints]]:
        for w, guard in _iter_intra_scc_outgoing(graph, vids, v, members_for_range=range_lookup):
            for c2 in _apply_guard_constraints(
                c, guard, cell_type_env=cell_type_env, aliases=aliases, cone=cone
            ):
                yield w, c2

    visited: set[tuple[int, GuardConstraints]] = set()
    for start in vids:
        start_state = (start, seed)
        if start_state in visited:
            continue
        visited.add(start_state)
        path_stack: list[int] = [start]
        on_stack: set[int] = {start}
        call_stack: list[tuple[int, Iterator[tuple[int, GuardConstraints]]]] = [
            (start, transitions(start, seed))
        ]
        while call_stack:
            v, it = call_stack[-1]
            try:
                w, c2 = next(it)
            except StopIteration:
                call_stack.pop()
                path_stack.pop()
                on_stack.remove(v)
                continue
            if w in on_stack:
                i = path_stack.index(w)
                return path_stack[i:] + [w]
            next_state = (w, c2)
            if next_state in visited:
                continue
            visited.add(next_state)
            path_stack.append(w)
            on_stack.add(w)
            call_stack.append((w, transitions(w, c2)))
    return None


def _subgraph_has_feasible_cycle(
    graph: DependencyGraph,
    vids: set[int],
    *,
    cell_type_env: CellTypeEnv | None = None,
    aliases: Mapping[NodeKey, NodeKey] | None = None,
    cone: GuardConeAbstraction | None = None,
    seed: GuardConstraints | None = None,
    members_for_range: Callable[[int], Iterable[int]] | None = None,
) -> bool:
    """Return whether virtual SCC `vids` contains a guard-feasible cycle.

    True when at least one cycle within `vids` has jointly consistent
    accumulated edge guards (symbolic, no evaluation).
    """
    return (
        _search_feasible_cycle_vids(
            graph,
            vids,
            cell_type_env=cell_type_env,
            aliases=aliases,
            cone=cone,
            seed=seed,
            members_for_range=members_for_range,
        )
        is not None
    )


def _find_feasible_cycle_path(
    graph: DependencyGraph,
    vids: set[int],
    *,
    cell_type_env: CellTypeEnv | None = None,
    aliases: Mapping[NodeKey, NodeKey] | None = None,
    cone: GuardConeAbstraction | None = None,
    seed: GuardConstraints | None = None,
    members_for_range: Callable[[int], Iterable[int]] | None = None,
) -> list[NodeKey] | None:
    """Best-effort: find one feasible cell cycle path within virtual SCC `vids`."""
    raw = _search_feasible_cycle_vids(
        graph,
        vids,
        cell_type_env=cell_type_env,
        aliases=aliases,
        cone=cone,
        seed=seed,
        members_for_range=members_for_range,
    )
    if raw is None:
        return None
    keys = graph._csr_keys
    return _project_virtual_cycle_path(raw, keys, len(keys))
