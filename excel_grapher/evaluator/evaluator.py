from __future__ import annotations

import sys
from collections.abc import Callable, Mapping, Sequence
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from typing import TYPE_CHECKING, TypeAlias, cast, overload

import fastpyxl.utils.cell

from excel_grapher.core.address_keys import (
    format_cell_key,
    format_key,
    parse_address,
    parse_cell_coords,
)
from excel_grapher.core.address_keys import (
    normalize_key as normalize_address,
)
from excel_grapher.core.addressing import (
    EXCEL_MAX_COL,
    EXCEL_MAX_ROW,
    index_excel_range,
    indirect_text_to_range,
    resize_criteria_target_range,
    split_sheet_qualified_address,
)
from excel_grapher.core.excel_function_meta import (
    grid_range_arg_indices,
    lookup_array_arg_indices,
)
from excel_grapher.core.formula_ast import (
    bind_axes,
    resolve_cell_ref,
    resolve_whole_column_ref,
    resolve_whole_row_ref,
)
from excel_grapher.core.grid import Grid, Range, Scalar
from excel_grapher.core.logic_funcs import logical_if
from excel_grapher.core.range_shorthand import (
    SheetBounds,
    resolve_whole_column_span,
    resolve_whole_row_span,
)
from excel_grapher.core.types import CellValue, ExcelRange, FormulaValue, XlError
from excel_grapher.evaluator.name_utils import normalize_excel_function_name
from excel_grapher.grapher.blank_ranges import (
    address_in_blank_ranges,
    normalize_blank_range_specs,
)
from excel_grapher.runtime.cache import (
    EvalContext,
    warn_circular_reference,
    xl_circular_reference,
    xl_iterative_compute,
)
from excel_grapher.runtime.info import xl_isblank
from excel_grapher.runtime.lookup import xl_index

from .ast_cache import DEFAULT_AST_CACHE_MAXSIZE, AstCache, AstCacheInfo
from .errors import MissingNormalizedFormulaError, ParseError
from .functions import FUNCTIONS
from .helpers import (
    get_error,
    to_bool,
    to_number,
    to_string,
    xl_add,
    xl_column,
    xl_columns,
    xl_concat,
    xl_div,
    xl_eq,
    xl_ge,
    xl_gt,
    xl_le,
    xl_lt,
    xl_mul,
    xl_ne,
    xl_neg,
    xl_offset_ref,
    xl_percent,
    xl_pow,
    xl_row,
    xl_sub,
)
from .parser import (
    AstNode,
    BinaryOpNode,
    BoolNode,
    CellRefNode,
    EmptyArgNode,
    ErrorNode,
    FunctionCallNode,
    NumberNode,
    RangeNode,
    StringNode,
    UnaryOpNode,
    WholeColumnNode,
    WholeRowNode,
    parse,
)
from .shape_eval import ShapeEvalFn, compile_formula_shape

OverrideValue: TypeAlias = Scalar | date | datetime

_SKIP_ERROR_PRECHECK = {
    # Selective Grid consumers: AST precheck must not force a full scan.
    "LOOKUP",
    "VLOOKUP",
    "HLOOKUP",
    "INDEX",
    "MATCH",
    "XLOOKUP",
    # Full-scan reductions that fail-fast (or Excel-skip) internally.
    "SUM",
    "AVERAGE",
    "AVERAGEA",
    "MIN",
    "MAX",
    "STDEV",
    "NPV",
    "SUMPRODUCT",
    "LARGE",
    "RANK",
    "COUNT",
    "COUNTA",
    # Criteria consumers: Excel skips error cells in the criteria range.
    "COUNTIF",
    "AVERAGEIF",
    "SUMIF",
    "SUMIFS",
    # Logical reductions: short-circuit and fail-fast over lazy ranges.
    "AND",
    "OR",
    # IS-family type predicates: Excel passes error values through; the
    # callables return FALSE (they are not numbers/text). ISERROR/ISNA/ISBLANK
    # are AST-special-cased above and never reach this generic path.
    "ISNUMBER",
    "ISTEXT",
}

if TYPE_CHECKING:
    from excel_grapher.grapher import DependencyGraph


DEFAULT_MAX_CALL_DEPTH = 32


def _low_stack_headroom() -> bool:
    """Reserve half the Python recursion budget for the next formula and its helpers."""
    try:
        sys._getframe(sys.getrecursionlimit() // 2)
    except (ValueError, AttributeError):
        # Shallower stack, or an interpreter with only the cell-depth guard.
        return False
    return True


class _UnwindEvaluation(BaseException):
    """Internal control-flow signal to bound Python call-stack depth.

    Inherits from `BaseException` rather than `Exception` so error-handling
    helpers and runtime code cannot accidentally swallow a stack unwind.
    """

    __slots__ = ("target", "frames")

    def __init__(self, target: str, frames: tuple[str, ...]) -> None:
        self.target = target
        self.frames = frames


@dataclass(frozen=True)
class _IndirectSheetBounds:
    """Workbook bounds for `indirect_text_to_range`, keyed to the target sheet."""

    sheet: str
    min_row: int = 1
    max_row: int = 1_048_576
    min_col: int = 1
    max_col: int = 16_384


@dataclass
class FormulaEvaluator:
    """Evaluate Excel formulas over a `DependencyGraph`.

    Holds a shared reference to `graph` (no deep copy). Cell-value and
    parsed-AST caches are per-evaluator.

    Formula-shape helpers (`_shape_fns`) are compiled in `__post_init__`
    from `graph.formula_shapes` at construction. That compile is a snapshot:
    reassigning or rewarming `graph.formula_shapes` later does not refresh
    `_shape_fns`. Construct a new `FormulaEvaluator` after rewarming if you
    want compiled shape helpers. Missing shapes fall back to
    `Node.formula_ast`; correctness does not require the overlay to be warm.

    With `auto_detect_changes` and `eager_invalidation` (the defaults),
    `evaluate` polls leaf values only after `DependencyGraph.set_node_value`
    since the previous scan (or construction). Repeated `evaluate(cell)`
    calls against an unchanged leaf set do not walk unused leaves.

    Each dependency walk runs at most `max_call_depth` active formula cells
    (`DEFAULT_MAX_CALL_DEPTH` by default). On interpreters with frame inspection
    it unwinds earlier if nested expressions consume half the recursion budget.
    A single formula and any user callbacks must still fit on the Python stack.
    """

    graph: DependencyGraph
    auto_detect_changes: bool = True
    eager_invalidation: bool = True
    on_cell_evaluated: Callable[[str, FormulaValue], None] | None = None
    iterate_enabled: bool = False
    iterate_count: int = 100
    iterate_delta: float = 0.001
    blank_ranges: tuple[str, ...] | None = None
    ast_cache_maxsize: int = DEFAULT_AST_CACHE_MAXSIZE
    max_call_depth: int = DEFAULT_MAX_CALL_DEPTH

    def __post_init__(self) -> None:
        if self.max_call_depth < 1:
            raise ValueError(f"max_call_depth must be >= 1, got {self.max_call_depth}")
        self._blank_range_rects = normalize_blank_range_specs(self.blank_ranges)
        self._reset_evaluation_state()
        self._ast_cache = AstCache(maxsize=self.ast_cache_maxsize)
        self._seed_ast_cache_from_graph()
        self._shape_fns: dict[str, ShapeEvalFn] = {}
        table = getattr(self.graph, "formula_shapes", None)
        if table is not None:
            for shape_key, skeleton in table.shapes.items():
                self._shape_fns[shape_key] = compile_formula_shape(skeleton)

    def _reset_call_state(self) -> None:
        """Start a fresh dependency walk, including on a shallow scenario copy."""
        self._call_stack: list[str] = []
        self._call_stack_set: set[str] = set()
        self._suspended_stack: list[str] = []
        self._suspended_set: set[str] = set()
        self._trampoline_active: bool = False
        self._warned_reads: dict[str, int] = {}
        self._warning_index = 0

    def _reset_evaluation_state(self) -> None:
        """Allocate independent value caches and dependency tracking for one scenario."""
        self._overrides: dict[str, OverrideValue] = {}
        self._cache: dict[str, FormulaValue] = {}
        self._reset_call_state()
        self._leaf_values: dict[str, FormulaValue] = {}  # For auto-detection
        self._iteration_values: dict[str, FormulaValue] = {}
        # Runtime dependency edges recorded as cells are evaluated. Unlike the
        # static graph edges (which freeze the build-time resolution of dynamic
        # refs such as OFFSET/INDIRECT under `use_cached_dynamic_refs`), these
        # follow argument-driven resolution shifts, so invalidation tracks the
        # currently-resolved dependency chain. This mirrors the exported
        # `EvalContext` runtime, keeping evaluator and export in parity.
        self._runtime_deps: dict[str, set[str]] = {}
        self._runtime_reverse_deps: dict[str, set[str]] = {}
        self._circular_warning_roots: set[str] = set()
        self._preserve_1x1_ranges: bool = False
        # Last `DependencyGraph._value_generation` observed by a full eager
        # leaf scan (or construction). Eager `evaluate` skips the O(|leaves|)
        # poll while this matches the graph counter.
        self._leaf_scan_generation: int | None = getattr(self.graph, "_value_generation", None)

    def __enter__(self) -> FormulaEvaluator:
        return self

    def __exit__(self, *args: object) -> None:
        return None

    def clear_caches(self) -> None:
        """Clear cached cell values and parsed formula ASTs."""
        self._cache.clear()
        self._circular_warning_roots.clear()
        self._ast_cache.clear()

    def ast_cache_info(self) -> AstCacheInfo:
        """Return hit/miss statistics for the AST parse cache."""
        return self._ast_cache.cache_info()

    def _seed_ast_cache_from_graph(self) -> None:
        """Seed the string-keyed AST LRU from per-node trees and overlays.

        Per-node `formula_ast` is evaluated directly; this cache is the fallback
        parse path for formula cells that still only have `normalized_formula`.

        Cache contract: keys are stripped `normalized_formula` (absolute A1).
        That string is lossy for axis-aware trees, so values are always
        `bind_axes` copies resolved against the host `NodeKey`. Do not store a
        relative tree under this key. `preparsed_formulas` must use the same
        absolute-bound contract. `move_node` that preserves resolved targets
        can leave these entries valid; expire or rebuild when targets change.
        """
        entries: dict[str, AstNode] = {}
        for key, node in self.graph.formula_nodes():
            if len(entries) >= self.ast_cache_maxsize:
                break
            ast = node.formula_ast
            nf = node.normalized_formula
            if ast is None or not isinstance(nf, str):
                continue
            stripped = nf.strip()
            if stripped and stripped not in entries:
                host = node.address if node.address is not None else key
                entries[stripped] = bind_axes(ast, host)
        if entries:
            self._ast_cache.seed(entries)
        preparsed = getattr(self.graph, "preparsed_formulas", None)
        if preparsed:
            self._ast_cache.seed(preparsed)

    def _is_sparse_blank_cell(self, norm: str) -> bool:
        """Return whether an absent node should evaluate as Excel blank (`None`).

        Edge-less workbook graphs (`edges_materialized=False`) collect
        populated cells without materializing empty cells referenced by ranges.
        Any absent, valid A1 cell address within Excel grid bounds on a known
        worksheet is therefore structurally blank, unless that cell was
        originally extracted into the graph and later removed via `remove_node`
        (tracked by `extracted_keys`).
        """
        if getattr(self.graph, "edges_materialized", True):
            return False
        extracted = getattr(self.graph, "extracted_keys", None)
        if extracted is not None and norm in extracted:
            return False
        bounds = getattr(self.graph, "sheet_bounds", None)
        order = getattr(self.graph, "sheet_order", None)
        if bounds is None and order is None:
            return False
        try:
            sheet, row, col = parse_cell_coords(norm)
        except ValueError:
            return False
        if not (1 <= row <= EXCEL_MAX_ROW and 1 <= col <= EXCEL_MAX_COL):
            return False
        if bounds is not None:
            return sheet in bounds
        assert order is not None
        return sheet in order

    def _parse_cached(self, normalized_formula: str) -> AstNode:
        return self._ast_cache.get(normalized_formula, parse_fn=parse)

    def _record_runtime_dependency(self, parent: str, child: str) -> None:
        """Record that `parent` read `child` during the current evaluation."""
        if parent == child:
            return
        self._runtime_deps.setdefault(parent, set()).add(child)
        self._runtime_reverse_deps.setdefault(child, set()).add(parent)

    def _invalidate_with_dependents(self, key: str) -> None:
        """Invalidate cache for a key and all cells that depend on it (transitively).

        Walks runtime dependency edges recorded during evaluation rather than the
        static graph edges, so dependents reached through a shifted dynamic-ref
        resolution are invalidated. Invalidated cells drop their outgoing edges so
        the current dependency chain is re-recorded on recompute.
        """
        to_visit = [key]
        seen: set[str] = set()
        while to_visit:
            addr = to_visit.pop()
            if addr in seen:
                continue
            seen.add(addr)
            self._cache.pop(addr, None)
            self._circular_warning_roots.discard(addr)
            to_visit.extend(self._runtime_reverse_deps.get(addr, set()))
            for dep in self._runtime_deps.get(addr, set()):
                parents = self._runtime_reverse_deps.get(dep)
                if parents is not None:
                    parents.discard(addr)
                    if not parents:
                        self._runtime_reverse_deps.pop(dep, None)
            self._runtime_deps.pop(addr, None)
            self._runtime_reverse_deps.pop(addr, None)

    def _iterative_target_handler(self, addr: str) -> Callable[[EvalContext, str], FormulaValue]:
        def handler(_ctx: EvalContext, _target: str) -> FormulaValue:
            return self._run_cell_trampoline(addr)

        return handler

    def _clone_evaluation_state_for_scenario(self) -> None:
        """Copy baseline caches so a scenario invalidates only overridden cones."""
        self._overrides = {}
        self._cache = dict(self._cache)
        self._reset_call_state()
        self._leaf_values = dict(self._leaf_values)
        self._iteration_values = {}
        self._runtime_deps = {key: set(children) for key, children in self._runtime_deps.items()}
        self._runtime_reverse_deps = {
            key: set(parents) for key, parents in self._runtime_reverse_deps.items()
        }
        self._circular_warning_roots = set(self._circular_warning_roots)
        self._preserve_1x1_ranges = False

    def _with_overrides(self, overrides: Mapping[str, OverrideValue]) -> FormulaEvaluator:
        """Share the graph, compiled shapes, and a cloned AST cache for one scenario."""
        scenario = copy(self)
        scenario._clone_evaluation_state_for_scenario()
        scenario._ast_cache = self._ast_cache.copy()
        for address, value in overrides.items():
            key = normalize_address(address)
            if key in scenario._overrides:
                raise ValueError(f"Duplicate override for {key}")
            node = self.graph.get_node(key)
            if node is None:
                if not self._is_sparse_blank_cell(key):
                    raise KeyError(f"Cell {address} not found in graph")
            elif not node.is_leaf or node.has_formula or node.formula is not None:
                raise ValueError(f"Override requires a leaf cell without a formula: {key}")
            if self._blank_range_rects and address_in_blank_ranges(key, self._blank_range_rects):
                raise ValueError(f"Cannot override {key} inside blank_ranges")
            scenario._overrides[key] = _coerce_override_value(value, key)
            scenario._invalidate_with_dependents(key)
        return scenario

    @overload
    def evaluate(
        self, targets: str, *, overrides: Mapping[str, OverrideValue] | None = None
    ) -> FormulaValue: ...

    @overload
    def evaluate(
        self, targets: Sequence[str], *, overrides: Mapping[str, OverrideValue] | None = None
    ) -> dict[str, FormulaValue]: ...

    def evaluate(
        self, targets: str | Sequence[str], *, overrides: Mapping[str, OverrideValue] | None = None
    ) -> FormulaValue | dict[str, FormulaValue]:
        """Evaluate one or more cells, optionally with temporary inputs.

        `overrides` maps sheet-qualified leaf addresses to scalar values for this call
        only. Accepted values are `Scalar` members, `date`/`datetime` leaves, and
        NumPy 0-d scalars (`np.int64`, `np.bool_`, …), which coerce to Python
        scalars. Unlike `DependencyGraph.set_node_value` or inverted-tree
        `compute_*` / `Model` inputs, it changes neither the graph nor subsequent
        evaluations.

        Raises:
            KeyError: An override names a cell missing from the graph.
            TypeError: An override value is not a scalar.
            ValueError: An override is not a value-only leaf, lies in `blank_ranges`,
                or duplicates another override after address normalization.
        """
        if overrides:
            return self._with_overrides(overrides).evaluate(targets)
        if isinstance(targets, str):
            single = True
            target_list: list[str] = [targets]
        else:
            single = False
            target_list = list(targets)
        # Auto-detect changes in leaf values if enabled
        if self.auto_detect_changes and self.eager_invalidation:
            self._detect_and_invalidate_changed_leaves()
        if self.iterate_enabled:
            target_handlers: dict[str, Callable[[EvalContext, str], FormulaValue]] = {
                addr: self._iterative_target_handler(addr) for addr in target_list
            }
            ctx = EvalContext(
                inputs={},
                resolver=lambda _addr: None,
                cache=cast(dict[str, CellValue], self._cache),
                computing=set(self._call_stack),
                iterative_enabled=True,
                iterate_count=self.iterate_count,
                iterate_delta=self.iterate_delta,
                iteration_values=cast(dict[str, CellValue], self._iteration_values),
            )
            result = xl_iterative_compute(
                ctx,
                cast(
                    dict[str, Callable[[EvalContext, str], CellValue]],
                    target_handlers,
                ),
            )
            self._iteration_values = cast(dict[str, FormulaValue], ctx.iteration_values)
            if single:
                return cast(FormulaValue, next(iter(result.values())))
            return cast(dict[str, FormulaValue], result)
        results = {addr: self._run_cell_trampoline(addr) for addr in target_list}
        return next(iter(results.values())) if single else results

    def _leaf_values_may_have_changed(self) -> bool:
        """Return whether `set_node_value` ran since the last eager leaf scan."""
        generation = getattr(self.graph, "_value_generation", None)
        if generation is None:
            return True
        return generation != self._leaf_scan_generation

    def _detect_and_invalidate_changed_leaves(self) -> None:
        """Scan leaves and invalidate any whose values have changed.

        Skips the walk when `_value_generation` is unchanged since the last
        scan (or evaluator construction). Uses `leaf_node_items` so stored
        keys are not re-normalized through `get_node`.
        """
        generation = getattr(self.graph, "_value_generation", None)
        if generation is not None and generation == self._leaf_scan_generation:
            return
        for key, node in self.graph.leaf_node_items():
            current_value = node.value
            if key in self._leaf_values and self._leaf_values[key] != current_value:
                self._invalidate_with_dependents(key)
            self._leaf_values[key] = current_value
        if generation is not None:
            self._leaf_scan_generation = generation

    def _check_and_invalidate_if_leaves_changed(self, address: str) -> bool:
        """Check if any leaf dependencies of address have changed. Returns True if invalidated."""
        # Get all transitive dependencies (leaves) of this cell
        leaves_to_check = self._get_transitive_leaf_dependencies(address)

        changed = False
        for leaf_key in leaves_to_check:
            node = self.graph.get_node(leaf_key)
            if node is None:
                continue
            current_value = node.value
            if leaf_key in self._leaf_values and self._leaf_values[leaf_key] != current_value:
                self._invalidate_with_dependents(leaf_key)
                changed = True
            self._leaf_values[leaf_key] = current_value

        return changed

    def _get_transitive_leaf_dependencies(self, address: str) -> set[str]:
        """Get all leaf nodes that this address transitively depends on.

        Walks runtime dependency edges (recorded during evaluation) so the leaf
        set reflects the currently-resolved dynamic-ref chain rather than the
        static build-time resolution.
        """
        leaves: set[str] = set()
        visited: set[str] = set()
        queue = [normalize_address(address)]

        while queue:
            current = queue.pop(0)
            if current in visited:
                continue
            visited.add(current)

            node = self.graph.get_node(current)
            if node is None:
                continue

            if node.formula_ast is None and node.normalized_formula is None:
                # A raw formula without AST or normalized text is malformed, not a leaf.
                if node.formula is not None:
                    raise MissingNormalizedFormulaError(current)
                leaves.add(current)
            else:
                # Add its dependencies to the queue
                for dep in self._runtime_deps.get(current, set()):
                    if dep not in visited:
                        queue.append(dep)

        return leaves

    def _evaluate_cell(self, address: str) -> FormulaValue:
        if not self._trampoline_active:
            return self._run_cell_trampoline(address)
        return self._evaluate_cell_step(address)

    def _run_cell_trampoline(self, address: str) -> FormulaValue:
        """Evaluate `address` iteratively so deep chains stay within `max_call_depth`."""
        # A public evaluate() from a callback must catch its own unwinds.
        # Keep the outer ancestors visible for cycles but never resume them here.
        was_active = self._trampoline_active
        outer_stack = self._call_stack
        outer_stack_set = self._call_stack_set
        outer_warned_reads = self._warned_reads
        outer_warning_index = self._warning_index
        outer_suspended = len(self._suspended_stack)
        self._warned_reads = {}
        self._warning_index = 0
        if outer_stack:
            self._suspended_stack.extend(outer_stack)
            self._suspended_set.update(outer_stack)
            self._call_stack = []
            self._call_stack_set = set()
        boundary = len(self._suspended_stack)
        self._trampoline_active = True
        try:
            current = address
            while True:
                try:
                    value = self._evaluate_cell_step(current)
                except _UnwindEvaluation as unwind:
                    self._suspended_stack.extend(unwind.frames)
                    self._suspended_set.update(unwind.frames)
                    current = unwind.target
                    continue
                if len(self._suspended_stack) == boundary:
                    return value
                current = self._suspended_stack.pop()
                self._suspended_set.remove(current)
        finally:
            while len(self._suspended_stack) > outer_suspended:
                self._suspended_set.remove(self._suspended_stack.pop())
            self._call_stack = outer_stack
            self._call_stack_set = outer_stack_set
            self._trampoline_active = was_active
            self._warned_reads = outer_warned_reads
            self._warning_index = outer_warning_index

    def _should_warn_for_read(self) -> bool:
        """Skip only circular reads already reported before this formula restarted."""
        if not self._call_stack:
            return True
        parent = self._call_stack[-1]
        self._warning_index += 1
        if self._warning_index <= self._warned_reads.get(parent, 0):
            return False
        self._warned_reads[parent] = self._warning_index
        return True

    def _evaluate_cell_step(self, address: str) -> FormulaValue:
        norm = normalize_address(address)
        if self._call_stack:
            self._record_runtime_dependency(self._call_stack[-1], norm)
        if norm in self._cache:
            # Lazy invalidation: check if leaf dependencies have changed
            leaves_changed = (
                self.auto_detect_changes
                and not self.eager_invalidation
                and self._leaf_values_may_have_changed()
                and self._check_and_invalidate_if_leaves_changed(norm)
            )
            if not leaves_changed:
                if norm in self._circular_warning_roots and self._should_warn_for_read():
                    warn_circular_reference(stacklevel=3)
                return self._cache[norm]

        if norm in self._call_stack_set or norm in self._suspended_set:
            if self.iterate_enabled:
                return self._iteration_values.get(norm, 0)
            root = self._suspended_stack[0] if self._suspended_stack else self._call_stack[0]
            self._circular_warning_roots.add(root)
            return xl_circular_reference() if self._should_warn_for_read() else 0

        if self._blank_range_rects and address_in_blank_ranges(norm, self._blank_range_rects):
            self._cache[norm] = None
            if self.on_cell_evaluated is not None:
                self.on_cell_evaluated(norm, None)
            return None

        node = self.graph.get_node(norm)
        if node is None:
            if not self._is_sparse_blank_cell(norm):
                raise KeyError(f"Cell {address} not found in graph")
            sparse_value = cast(FormulaValue, self._overrides.get(norm, None))
            self._cache[norm] = sparse_value
            self._leaf_values[norm] = None
            if self.on_cell_evaluated is not None:
                self.on_cell_evaluated(norm, sparse_value)
            return sparse_value

        formula_ast = getattr(node, "formula_ast", None)
        nf = None if formula_ast is not None else node.normalized_formula
        if formula_ast is None and nf is None:
            # A raw formula without AST or normalized text is malformed, not a leaf.
            if node.formula is not None:
                raise MissingNormalizedFormulaError(norm)
            value = self._overrides.get(norm, node.value)
            self._cache[norm] = value
            self._leaf_values[norm] = node.value  # Track for change detection
            if self.on_cell_evaluated is not None:
                self.on_cell_evaluated(norm, value)
            return value

        formula: str | None = None
        if formula_ast is None:
            if not isinstance(nf, str) or not nf.strip():
                raise MissingNormalizedFormulaError(norm)
            formula = nf.strip()

        if self._call_stack and (
            len(self._call_stack) >= self.max_call_depth or _low_stack_headroom()
        ):
            raise _UnwindEvaluation(norm, tuple(self._call_stack))

        self._call_stack.append(norm)
        self._call_stack_set.add(norm)
        prev_warning_index = self._warning_index
        self._warning_index = 0
        prev_preserve = self._preserve_1x1_ranges
        self._preserve_1x1_ranges = False
        try:
            result = self._evaluate_formula(formula, node_key=norm, formula_ast=formula_ast)
            # Auto-resolve 1x1 ExcelRange to single value
            result = self._auto_resolve_single_cell(result)
            # Excel treats formula results of None (empty cell reference) as 0
            if result is None:
                result = 0
            self._cache[norm] = result
            if self.on_cell_evaluated is not None:
                self.on_cell_evaluated(norm, result)
            return result
        finally:
            self._warning_index = prev_warning_index
            self._preserve_1x1_ranges = prev_preserve
            popped = self._call_stack.pop()
            self._call_stack_set.discard(popped)

    def _evaluate_formula(
        self,
        formula: str | None,
        *,
        node_key: str,
        formula_ast: AstNode | None = None,
    ) -> FormulaValue:
        """Evaluate a formula AST, preferring a compiled shape when interned.

        Shape helpers come from the construction-time `_shape_fns` snapshot.
        Missing overlay, missing binding, or a shape not compiled at init
        falls back to `formula_ast` / the string parse path.
        """
        table = getattr(self.graph, "formula_shapes", None)
        if table is not None:
            found = table.lookup(node_key)
            if found is not None:
                shape_key, _skeleton, params = found
                compiled = self._shape_fns.get(shape_key)
                if compiled is not None:
                    return compiled(self, params)
        if formula_ast is not None:
            return self._evaluate_root_ast(formula_ast)
        if formula is None:
            raise MissingNormalizedFormulaError(node_key)
        ast = self._parse_cached(formula)
        return self._evaluate_root_ast(ast)

    def _evaluate_root_ast(self, node: AstNode) -> FormulaValue:
        """Evaluate a root formula AST, applying KB 78113 snapping to top-level +/-."""
        if isinstance(node, BinaryOpNode) and node.op in ("+", "-") and not node.parenthesized:
            return self._eval_binary_op(node, snap_near_zero=True)
        return self._evaluate_ast(node)

    def _evaluate_ast(self, node: AstNode) -> FormulaValue:
        if isinstance(node, EmptyArgNode):
            return None
        if isinstance(node, NumberNode):
            return node.value
        if isinstance(node, StringNode):
            return node.value
        if isinstance(node, BoolNode):
            return node.value
        if isinstance(node, ErrorNode):
            return node.error
        if isinstance(node, CellRefNode):
            return self._evaluate_cell(resolve_cell_ref(node.ref, self._formula_anchor()))
        if isinstance(node, WholeColumnNode):
            sheet, start_col, end_col = resolve_whole_column_ref(node, self._formula_anchor())
            return self._resolve_whole_column(sheet, start_col, end_col)
        if isinstance(node, WholeRowNode):
            sheet, start_row, end_row = resolve_whole_row_ref(node, self._formula_anchor())
            return self._resolve_whole_row(sheet, start_row, end_row)
        if isinstance(node, RangeNode):
            start = resolve_cell_ref(node.start_ref, self._formula_anchor())
            end = resolve_cell_ref(node.end_ref, self._formula_anchor())
            start_sheet, _start_coord = parse_address(start)
            end_sheet = parse_address(end)[0] if "!" in end else start_sheet
            if start_sheet != end_sheet:
                return self._evaluate_cross_sheet_range(start, end)
            return _range_from_a1(start, end)
        if isinstance(node, FunctionCallNode):
            name = normalize_excel_function_name(node.name)
            if name == "IF":
                return self._eval_if(node.args)
            if name == "IFERROR":
                return self._eval_iferror(node.args)
            if name == "IFNA":
                return self._eval_ifna(node.args)
            if name == "ISERROR":
                return self._eval_iserror(node.args)
            if name == "ISNA":
                return self._eval_isna(node.args)
            if name == "ISBLANK":
                return self._eval_isblank(node.args)
            if name == "CHOOSE":
                return self._eval_choose(node.args)
            if name == "OFFSET":
                return self._eval_offset(node.args)
            if name == "INDIRECT":
                return self._eval_indirect(node.args)
            if name == "ROW":
                return self._eval_row(node.args)
            if name == "COLUMN":
                return self._eval_column(node.args)
            if name == "COLUMNS":
                return self._eval_columns(node.args)
            if name == "INDEX":
                return self._eval_index(node.args)
            if name in {"SUMIF", "AVERAGEIF"}:
                return self._eval_criteria_if(node.args, func_name=name)
            if name == "TRUE":
                return True
            if name == "FALSE":
                return False

            # Look up before resolving args: a range or error argument would
            # otherwise surface as `#VALUE!` and hide the missing function.
            fn = FUNCTIONS.get(name)
            if fn is None:
                raise NotImplementedError(f"Excel function not implemented: {name}")
            array_arg_indices = lookup_array_arg_indices(name)
            prev_preserve = self._preserve_1x1_ranges
            args: list[FormulaValue] = []
            try:
                for index, arg_node in enumerate(node.args):
                    self._preserve_1x1_ranges = index in array_arg_indices
                    args.append(self._evaluate_function_arg(arg_node, name, index))
            finally:
                self._preserve_1x1_ranges = prev_preserve
            if name not in _SKIP_ERROR_PRECHECK:
                err = get_error(*args)
                if err is not None:
                    return err
            return fn(*args)

        if isinstance(node, BinaryOpNode):
            return self._eval_binary_op(node)
        if isinstance(node, UnaryOpNode):
            return self._eval_unary_op(node)

        raise TypeError(f"Unknown AST node: {type(node)}")

    def _as_lazy_range(self, rng: ExcelRange) -> Range:
        """Bind an ``ExcelRange`` geometry to the evaluator cell resolver."""
        return Range(
            rng.sheet,
            rng.start_row,
            rng.start_col,
            rng.end_row,
            rng.end_col,
            self._evaluate_cell,
        )

    def _evaluate_function_arg(self, node: AstNode, func_name: str, arg_index: int) -> FormulaValue:
        """Evaluate and resolve one argument of a generic function call.

        A bare cell reference in a Grid position binds as a 1x1 reference rather
        than its value: Excel ignores text and booleans inside references
        (`SUM(A1)` with `A1 = "2"` is 0) but coerces them as direct arguments.
        """
        if isinstance(node, CellRefNode) and arg_index in grid_range_arg_indices(func_name):
            address = resolve_cell_ref(node.ref, self._formula_anchor())
            return self._resolve_function_arg(
                _range_from_a1(address, address), func_name, arg_index
            )
        return self._resolve_function_arg(self._evaluate_ast(node), func_name, arg_index)

    def _resolve_function_arg(
        self,
        value: FormulaValue,
        func_name: str,
        arg_index: int,
    ) -> FormulaValue:
        """Resolve ``ExcelRange`` arguments for runtime function calls.

        Policy:

        - ``grid_range_arg_indices`` → lazy ``Range`` (lookups, criteria
          functions, and full-scan reductions, including 1x1 ranges so skip and
          laziness semantics match Excel and exported code)
        - other 1x1 references in value contexts (e.g. ``TEXT(INDEX(...))``) →
          auto-resolve to scalar
        - multi-cell range in a non-Grid argument → ``#VALUE!``
        """
        if not isinstance(value, ExcelRange):
            return value
        if arg_index in grid_range_arg_indices(func_name):
            # Lazy Range is a legal function operand; omitted from CellValue to
            # avoid a circular import with core.grid.
            return cast(FormulaValue, self._as_lazy_range(value))
        if value.start_row == value.end_row and value.start_col == value.end_col:
            return self._auto_resolve_single_cell(value)
        return XlError.VALUE

    def _single_cell_address(self, rng: ExcelRange) -> str:
        col = fastpyxl.utils.cell.get_column_letter(rng.start_col)
        return format_key(rng.sheet, f"{col}{rng.start_row}")

    def _auto_resolve_single_cell(self, value: FormulaValue) -> FormulaValue:
        """If value is a 1x1 ExcelRange, resolve it to its single cell value."""
        if (
            isinstance(value, ExcelRange)
            and value.start_row == value.end_row
            and value.start_col == value.end_col
        ):
            return self._evaluate_cell(self._single_cell_address(value))
        return value

    def _sheet_bounds(self) -> SheetBounds:
        bounds = getattr(self.graph, "sheet_bounds", None)
        return dict(bounds) if bounds else {}

    def _resolve_whole_column(self, sheet: str, start_col: str, end_col: str) -> ExcelRange:
        return resolve_whole_column_span(sheet, start_col, end_col, self._sheet_bounds())

    def _resolve_whole_row(self, sheet: str, start_row: int, end_row: int) -> ExcelRange:
        return resolve_whole_row_span(sheet, start_row, end_row, self._sheet_bounds())

    def _evaluate_cross_sheet_range(self, start: str, end: str) -> FormulaValue:
        """Evaluate a 3-D range to a nested grid of cell values.

        `ExcelRange` is single-sheet geometry, so 3-D refs cannot be a lazy
        range. `SUM` / `SUMPRODUCT` consume the nested grid via `Grid.wrap`.
        """
        sheet1, row1, col1 = parse_cell_coords(start)
        sheet2, row2, col2 = parse_cell_coords(end)
        order = list(self.graph.sheet_order or [])
        try:
            first = order.index(sheet1)
            last = order.index(sheet2)
        except ValueError as exc:
            raise ValueError("Cross-sheet ranges are not supported") from exc
        lo, hi = (first, last) if first <= last else (last, first)
        r1, r2 = min(row1, row2), max(row1, row2)
        c1, c2 = min(col1, col2), max(col1, col2)
        grid: list[list[CellValue]] = []
        for sheet in order[lo : hi + 1]:
            for row in range(r1, r2 + 1):
                row_values: list[CellValue] = []
                for col in range(c1, c2 + 1):
                    letter = fastpyxl.utils.cell.get_column_letter(col)
                    row_values.append(
                        cast(CellValue, self._evaluate_cell(format_cell_key(sheet, letter, row)))
                    )
                grid.append(row_values)
        return grid

    def _resolve_binary_operand(self, value: FormulaValue) -> FormulaValue:
        """Bind range geometry for element-wise operators.

        Single-cell references (including 1x1 results from `INDEX`) resolve to
        their scalar value in scalar context so comparisons and concatenation
        match Excel. Inside lookup array arguments (`_preserve_1x1_ranges`),
        1x1 ranges stay lazy `Range` values so element-wise expressions such as
        `INDEX((N39:N$39<>0), 0)` keep their 1x1 array shape (issue #1135).
        Multi-cell ranges always stay lazy `Range` for broadcast ops.
        """
        if isinstance(value, ExcelRange):
            if (
                not self._preserve_1x1_ranges
                and value.start_row == value.end_row
                and value.start_col == value.end_col
            ):
                return self._auto_resolve_single_cell(value)
            return cast(FormulaValue, self._as_lazy_range(value))
        return value

    def _eval_binary_op(
        self,
        node: BinaryOpNode,
        *,
        snap_near_zero: bool = False,
    ) -> FormulaValue:
        left = self._resolve_binary_operand(self._evaluate_ast(node.left))
        right = self._resolve_binary_operand(self._evaluate_ast(node.right))
        return self._apply_binary_op(node.op, left, right, snap_near_zero=snap_near_zero)

    def _apply_binary_op(
        self,
        op: str,
        left: FormulaValue,
        right: FormulaValue,
        *,
        snap_near_zero: bool = False,
    ) -> FormulaValue:
        # Propagate errors
        if isinstance(left, XlError):
            return left
        if isinstance(right, XlError):
            return right

        # String concatenation
        if op == "&":
            return xl_concat(left, right)

        # Comparison operators - handle strings case-insensitively
        if op in ("=", "<", ">", "<=", ">=", "<>"):
            cmp_fns = {
                "=": xl_eq,
                "<>": xl_ne,
                "<": xl_lt,
                ">": xl_gt,
                "<=": xl_le,
                ">=": xl_ge,
            }
            return cmp_fns[op](left, right)

        # Arithmetic operators - element-wise when operands include arrays
        if op == "+":
            return xl_add(left, right, snap_near_zero=snap_near_zero)
        if op == "-":
            return xl_sub(left, right, snap_near_zero=snap_near_zero)
        if op == "*":
            return xl_mul(left, right)
        if op == "/":
            return xl_div(left, right)
        if op == "^":
            return xl_pow(left, right)

        raise ValueError(f"Unknown binary operator: {op}")

    def _eval_unary_op(self, node: UnaryOpNode) -> FormulaValue:
        operand = self._resolve_binary_operand(self._evaluate_ast(node.operand))
        return self._apply_unary_op(node.op, operand)

    def _apply_unary_op(self, op: str, operand: FormulaValue) -> FormulaValue:
        if isinstance(operand, XlError):
            return operand

        if op == "-":
            return xl_neg(operand)

        if op == "%":
            return xl_percent(operand)

        raise ValueError(f"Unknown unary operator: {op}")

    def _eval_if_branch(self, arg: AstNode) -> FormulaValue:
        """Evaluate an IF then/else branch.

        An empty argument (`IF(cond, a,)` / `IF(cond, , b)`) is Excel blank,
        which IF materializes as `0`. A truly omitted else (`IF(cond, a)`) is
        handled by the caller and yields `FALSE`.
        """
        if isinstance(arg, EmptyArgNode):
            return 0
        return self._evaluate_ast(arg)

    def _eval_if(self, args: Sequence[AstNode]) -> FormulaValue:
        if len(args) < 2:
            raise ParseError("IF(...)", "IF requires at least 2 arguments")
        cond = self._resolve_binary_operand(self._evaluate_ast(args[0]))
        if Grid.wrap(cond) is not None:
            then = self._resolve_binary_operand(self._eval_if_branch(args[1]))
            otherwise: FormulaValue = False
            if len(args) >= 3:
                otherwise = self._resolve_binary_operand(self._eval_if_branch(args[2]))
            return cast(FormulaValue, logical_if(cond, then, otherwise))
        b = to_bool(cond)
        if isinstance(b, XlError):
            return b
        if b:
            return self._eval_if_branch(args[1])
        if len(args) >= 3:
            return self._eval_if_branch(args[2])
        return False

    def _eval_iferror(self, args: Sequence[AstNode]) -> FormulaValue:
        if len(args) < 2:
            raise ParseError("IFERROR(...)", "IFERROR requires 2 arguments")
        v = self._evaluate_ast(args[0])
        if isinstance(v, XlError):
            return self._evaluate_ast(args[1])
        return v

    def _eval_ifna(self, args: Sequence[AstNode]) -> FormulaValue:
        if len(args) < 2:
            raise ParseError("IFNA(...)", "IFNA requires 2 arguments")
        v = self._evaluate_ast(args[0])
        if v == XlError.NA:
            return self._evaluate_ast(args[1])
        return v

    def _eval_iserror(self, args: Sequence[AstNode]) -> bool:
        if len(args) < 1:
            raise ParseError("ISERROR(...)", "ISERROR requires 1 argument")
        v = self._evaluate_ast(args[0])
        return isinstance(v, XlError)

    def _eval_isna(self, args: Sequence[AstNode]) -> bool:
        if len(args) < 1:
            raise ParseError("ISNA(...)", "ISNA requires 1 argument")
        v = self._evaluate_ast(args[0])
        return v == XlError.NA

    def _eval_isblank(self, args: Sequence[AstNode]) -> bool:
        if len(args) != 1:
            raise ParseError("ISBLANK(...)", "ISBLANK requires 1 argument")
        v = self._evaluate_ast(args[0])
        if isinstance(v, ExcelRange):
            if v.start_row != v.end_row or v.start_col != v.end_col:
                return False
            v = self._evaluate_cell(self._single_cell_address(v))
        return xl_isblank(cast(CellValue, v))

    def _eval_choose(self, args: Sequence[AstNode]) -> FormulaValue:
        if len(args) < 2:
            raise ParseError("CHOOSE(...)", "CHOOSE requires at least 2 arguments")
        index_val = self._evaluate_ast(args[0])
        if isinstance(index_val, XlError):
            return index_val
        n = to_number(index_val)
        if isinstance(n, XlError):
            return n
        idx = int(n)
        if idx < 1 or idx > len(args) - 1:
            return XlError.VALUE
        # Only evaluate the selected choice (lazy)
        return self._evaluate_ast(args[idx])

    def _eval_offset(self, args: Sequence[AstNode]) -> FormulaValue:
        if len(args) < 3:
            raise ParseError("OFFSET(...)", "OFFSET requires at least 3 arguments")

        base = self._range_from_ref_node(args[0])
        if isinstance(base, XlError):
            return base

        rows_val = self._evaluate_ast(args[1])
        cols_val = self._evaluate_ast(args[2])
        if isinstance(rows_val, XlError):
            return rows_val
        if isinstance(cols_val, XlError):
            return cols_val

        height_val = self._evaluate_ast(args[3]) if len(args) >= 4 else None
        if isinstance(height_val, XlError):
            return height_val
        width_val = self._evaluate_ast(args[4]) if len(args) >= 5 else None
        if isinstance(width_val, XlError):
            return width_val

        return xl_offset_ref(
            base,
            cast(CellValue, rows_val),
            cast(CellValue, cols_val),
            cast(CellValue, height_val) if height_val is not None else None,
            cast(CellValue, width_val) if width_val is not None else None,
        )

    def _eval_indirect(self, args: Sequence[AstNode]) -> FormulaValue:
        if len(args) < 1 or isinstance(args[0], EmptyArgNode):
            return XlError.VALUE
        text_val = self._evaluate_ast(args[0])
        if isinstance(text_val, XlError):
            return text_val
        text = to_string(text_val)
        a1 = True
        if len(args) >= 2 and not isinstance(args[1], EmptyArgNode):
            a1_val = self._evaluate_ast(args[1])
            if isinstance(a1_val, XlError):
                return a1_val
            flag = to_bool(a1_val)
            if isinstance(flag, XlError):
                return flag
            a1 = flag
        parsed = split_sheet_qualified_address(text.strip())
        if parsed is not None:
            sheet = parsed[0]
        else:
            anchor = self._formula_anchor()
            sheet = parse_address(anchor)[0] if anchor is not None else "Sheet1"
        bounds = _IndirectSheetBounds(sheet=sheet)
        return indirect_text_to_range(text, a1, bounds=bounds)

    def _formula_anchor(self) -> str | None:
        return self._call_stack[-1] if self._call_stack else None

    def _current_formula_row_col(self) -> tuple[int, int] | None:
        if not self._call_stack:
            return None
        _sheet, cell = parse_address(self._call_stack[-1])
        cell = cell.replace("$", "")
        col_str, row = fastpyxl.utils.cell.coordinate_from_string(cell)
        col = fastpyxl.utils.cell.column_index_from_string(col_str)
        return row, col

    def _eval_row(self, args: Sequence[AstNode]) -> int | XlError:
        if not args or (len(args) == 1 and isinstance(args[0], EmptyArgNode)):
            pos = self._current_formula_row_col()
            return XlError.VALUE if pos is None else pos[0]
        ref = self._range_from_ref_node(args[0])
        if isinstance(ref, XlError):
            return ref
        return xl_row(ref)

    def _eval_column(self, args: Sequence[AstNode]) -> int | XlError:
        if not args or (len(args) == 1 and isinstance(args[0], EmptyArgNode)):
            pos = self._current_formula_row_col()
            return XlError.VALUE if pos is None else pos[1]
        ref = self._range_from_ref_node(args[0])
        if isinstance(ref, XlError):
            return ref
        return xl_column(ref)

    def _eval_columns(self, args: Sequence[AstNode]) -> int | XlError:
        if len(args) < 1:
            raise ParseError("COLUMNS(...)", "COLUMNS requires 1 argument")
        ref = self._range_from_ref_node(args[0])
        if isinstance(ref, XlError):
            return ref
        return xl_columns(ref)

    def _eval_criteria_if(self, args: Sequence[AstNode], *, func_name: str) -> FormulaValue:
        """Evaluate `SUMIF` or `AVERAGEIF` with Excel top-left-anchor target resizing.

        Static worksheet references in arg 0 and arg 2 resize the target from its
        top-left cell to arg 0's `(nrows, ncols)` shape (clipped to Excel sheet
        bounds). Dynamic reference expressions (e.g. `OFFSET`/`INDIRECT`/`INDEX`)
        work when shapes match and fall through to fail closed when mismatched,
        matching static extraction.
        """
        if len(args) not in (2, 3):
            return XlError.VALUE

        prev_preserve = self._preserve_1x1_ranges
        self._preserve_1x1_ranges = False
        try:
            criteria = self._resolve_function_arg(self._evaluate_ast(args[1]), func_name, 1)
        finally:
            self._preserve_1x1_ranges = prev_preserve
        if isinstance(criteria, XlError):
            return criteria

        crit_ref = self._range_from_ref_node(args[0])
        if isinstance(crit_ref, XlError):
            return crit_ref

        fn = FUNCTIONS[func_name]
        if len(args) == 2 or isinstance(args[2], EmptyArgNode):
            return fn(cast(CellValue, self._as_lazy_range(crit_ref)), cast(CellValue, criteria))

        target_ref = self._range_from_ref_node(args[2])
        if isinstance(target_ref, XlError):
            return target_ref

        static_refs = (CellRefNode, RangeNode, WholeColumnNode, WholeRowNode)
        if isinstance(args[0], static_refs) and isinstance(args[2], static_refs):
            eff_crit, eff_target = resize_criteria_target_range(crit_ref, target_ref)
        else:
            eff_crit, eff_target = crit_ref, target_ref

        return fn(
            cast(CellValue, self._as_lazy_range(eff_crit)),
            cast(CellValue, criteria),
            cast(CellValue, self._as_lazy_range(eff_target)),
        )

    def _eval_index(self, args: Sequence[AstNode]) -> FormulaValue:
        """Evaluate INDEX for reference bases and computed value arrays.

        Literal ranges / nested INDEX/OFFSET keep the reference path
        (`ExcelRange` geometry). Computed arrays (e.g. `A1:A3<>0`) use shared
        `xl_index` / `index_cells` so evaluator and export agree (#503).
        """
        if len(args) < 1:
            return XlError.VALUE
        array_node = args[0]
        row_num, col_num, arg_err = self._index_row_col_args(args)
        if arg_err is not None:
            return arg_err

        if self._index_array_is_reference(array_node):
            base = self._index_base_range(array_node)
            if isinstance(base, ExcelRange):
                return index_excel_range(base, row_num, col_num)
            if isinstance(base, XlError) and base is not XlError.VALUE:
                return base
            # Nested INDEX may yield a computed array rather than geometry; fall
            # through to the shared value-INDEX path.

        prev_preserve = self._preserve_1x1_ranges
        self._preserve_1x1_ranges = True
        try:
            array = self._evaluate_ast(array_node)
        finally:
            self._preserve_1x1_ranges = prev_preserve
        if isinstance(array, XlError):
            return array
        if isinstance(array, ExcelRange):
            return index_excel_range(array, row_num, col_num)
        return cast(
            FormulaValue,
            xl_index(array, cast(CellValue, row_num), cast(CellValue, col_num)),
        )

    @staticmethod
    def _index_array_is_reference(node: AstNode) -> bool:
        """True when INDEX's array arg is a reference expression, not a value array."""
        if isinstance(node, (RangeNode, WholeColumnNode, WholeRowNode, CellRefNode)):
            return True
        if isinstance(node, FunctionCallNode):
            return node.name.upper() in {"INDEX", "OFFSET", "INDIRECT"}
        return False

    def _index_row_col_args(
        self, args: Sequence[AstNode]
    ) -> tuple[FormulaValue | None, FormulaValue | None, XlError | None]:
        prev_preserve = self._preserve_1x1_ranges
        self._preserve_1x1_ranges = False
        try:
            if len(args) < 2 or isinstance(args[1], EmptyArgNode):
                row_num: FormulaValue | None = None
            else:
                row_num = self._evaluate_ast(args[1])
                if isinstance(row_num, XlError):
                    return None, None, row_num
            if len(args) < 3:
                col_num: FormulaValue | None = None
            elif isinstance(args[2], EmptyArgNode):
                # A trailing empty column is Excel's whole-row form, same as 0.
                col_num = 0
            else:
                col_num = self._evaluate_ast(args[2])
                if isinstance(col_num, XlError):
                    return None, None, col_num
            return row_num, col_num, None
        finally:
            self._preserve_1x1_ranges = prev_preserve

    def _index_base_range(self, array_node: AstNode) -> ExcelRange | XlError:
        """Resolve INDEX's array argument to `ExcelRange` geometry when possible."""
        if isinstance(array_node, WholeColumnNode):
            sheet, start_col, end_col = resolve_whole_column_ref(array_node, self._formula_anchor())
            return self._resolve_whole_column(sheet, start_col, end_col)
        if isinstance(array_node, WholeRowNode):
            sheet, start_row, end_row = resolve_whole_row_ref(array_node, self._formula_anchor())
            return self._resolve_whole_row(sheet, start_row, end_row)
        if isinstance(array_node, RangeNode):
            start = resolve_cell_ref(array_node.start_ref, self._formula_anchor())
            end = resolve_cell_ref(array_node.end_ref, self._formula_anchor())
            return _range_from_a1(start, end)
        return self._range_from_ref_node(array_node)

    def _index_call_to_range(self, node: FunctionCallNode) -> ExcelRange | XlError:
        if len(node.args) < 1:
            return XlError.VALUE
        base = self._index_base_range(node.args[0])
        if isinstance(base, XlError):
            return base
        row_num, col_num, arg_err = self._index_row_col_args(node.args)
        if arg_err is not None:
            return arg_err
        return index_excel_range(base, row_num, col_num)

    def _range_from_ref_node(self, node: AstNode) -> ExcelRange | XlError:
        """Interpret an AST node as a reference (cell or range) without evaluating its value."""
        if isinstance(node, RangeNode):
            start = resolve_cell_ref(node.start_ref, self._formula_anchor())
            end = resolve_cell_ref(node.end_ref, self._formula_anchor())
            return _range_from_a1(start, end)
        if isinstance(node, WholeColumnNode):
            sheet, start_col, end_col = resolve_whole_column_ref(node, self._formula_anchor())
            return self._resolve_whole_column(sheet, start_col, end_col)
        if isinstance(node, WholeRowNode):
            sheet, start_row, end_row = resolve_whole_row_ref(node, self._formula_anchor())
            return self._resolve_whole_row(sheet, start_row, end_row)

        if isinstance(node, CellRefNode):
            address = resolve_cell_ref(node.ref, self._formula_anchor())
            sheet, coord = parse_address(address)
            coord = coord.replace("$", "")
            col_str, row = fastpyxl.utils.cell.coordinate_from_string(coord)
            col = fastpyxl.utils.cell.column_index_from_string(col_str)
            return ExcelRange(sheet=sheet, start_row=row, start_col=col, end_row=row, end_col=col)

        if isinstance(node, FunctionCallNode) and node.name.upper() == "INDEX":
            return self._index_call_to_range(node)

        evaluated = self._evaluate_ast(node)
        if isinstance(evaluated, XlError):
            return evaluated
        if isinstance(evaluated, ExcelRange):
            return evaluated
        return XlError.VALUE


def _coerce_override_value(value: object, key: str) -> OverrideValue:
    """Return a stored override scalar, coercing NumPy 0-d values when needed."""
    if isinstance(value, OverrideValue):
        return value
    ndim = getattr(value, "ndim", None)
    item = getattr(value, "item", None)
    if ndim == 0 and callable(item):
        native = item()
        if isinstance(native, OverrideValue):
            return native
    raise TypeError(f"Override for {key} must be a scalar value")


def _range_from_a1(start: str, end: str) -> ExcelRange:
    start_sheet, start_coord = parse_address(start)
    if "!" in end:
        end_sheet, end_coord = parse_address(end)
    else:
        end_sheet, end_coord = start_sheet, end
    if start_sheet != end_sheet:
        raise ValueError("Cross-sheet ranges are not supported")

    start_coord = start_coord.replace("$", "")
    end_coord = end_coord.replace("$", "")
    c1, r1 = fastpyxl.utils.cell.coordinate_from_string(start_coord)
    c2, r2 = fastpyxl.utils.cell.coordinate_from_string(end_coord)
    start_col = fastpyxl.utils.cell.column_index_from_string(c1)
    end_col = fastpyxl.utils.cell.column_index_from_string(c2)
    sr, er = sorted((r1, r2))
    sc, ec = sorted((start_col, end_col))
    return ExcelRange(sheet=start_sheet, start_row=sr, start_col=sc, end_row=er, end_col=ec)
