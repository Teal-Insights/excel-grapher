"""Cell-level dynamic label planning, stratification, and standalone emission.

Bound dimension label cells (`column_header`, `row_label`, `cell`, `data_cell`) are
classified against the workbook dependency graph:

* Literal cells and formula cells whose leaf closure contains zero bound
  `input` series fold to static axes at export time.
* Formula cells whose leaf closure reaches at least one bound `input` series
  are compiled at cell granularity into a standalone `labels.py` module.
* Unbound label-only helper formulas and literal leaves (such as translation
  tables) are compiled/embedded automatically without requiring bindings.
* Input series are stratified by label dependency depth. Cycles and 3+ stage
  chains fail closed with `InvertedTreeExportError`.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Literal, cast

from excel_grapher.core.address_keys import (
    CanonicalAddress,
    RangeKey,
    as_canonical,
    parse_cell_coords,
)
from excel_grapher.core.excel_function_meta import grid_range_arg_indices
from excel_grapher.core.formula_ast import (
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
    resolve_cell_ref,
)
from excel_grapher.exporter.inverted_tree.catalog import (
    BoundSeries,
    SeriesCatalog,
    _stored_formula_addresses,
)
from excel_grapher.exporter.inverted_tree.deps import (
    SeriesDeps,
    leaf_closure,
    node_formula_ast,
    normalize_excel_function_name,
)
from excel_grapher.exporter.inverted_tree.errors import InvertedTreeExportError
from excel_grapher.exporter.inverted_tree.named_axes import python_identifier
from excel_grapher.series_bindings.normalize import is_override_input
from excel_grapher.series_bindings.resolve import (
    _bind_source_addresses,
    _pick_label_source,
    _WorkbookValues,
)

if TYPE_CHECKING:
    from excel_grapher.grapher.graph import DependencyGraph
    from excel_grapher.series_bindings.types import WorkbookSeriesBindings

_LABEL_BIND_KINDS = frozenset({"column_header", "row_label", "cell", "data_cell"})

_BINARY_HELPERS: dict[str, str] = {
    "+": "xl_add",
    "-": "xl_sub",
    "*": "xl_mul",
    "/": "xl_div",
    "^": "xl_pow",
    "&": "xl_concat",
    "=": "xl_eq",
    "<>": "xl_ne",
    "<": "xl_lt",
    "<=": "xl_le",
    ">": "xl_gt",
    ">=": "xl_ge",
}
_UNARY_HELPERS: dict[str, str] = {
    "+": "xl_pos",
    "-": "xl_neg",
}
_DIRECT_FUNC_HELPERS: dict[str, str] = {
    "ABS": "xl_abs",
    "AND": "xl_and",
    "AVERAGE": "xl_average",
    "CONCAT": "xl_concatenate",
    "CONCATENATE": "xl_concatenate",
    "COUNT": "xl_count",
    "COUNTIF": "xl_countif",
    "DAY": "xl_day",
    "EXP": "xl_exp",
    "HLOOKUP": "xl_hlookup",
    "INDEX": "xl_index",
    "LARGE": "xl_large",
    "LEFT": "xl_left",
    "LEN": "xl_len",
    "LOOKUP": "xl_lookup",
    "LOWER": "xl_lower",
    "MATCH": "xl_match",
    "MAX": "xl_max",
    "MID": "xl_mid",
    "MIN": "xl_min",
    "MONTH": "xl_month",
    "NORMDIST": "xl_normdist",
    "NOT": "xl_not",
    "NPV": "xl_npv",
    "NUMBERVALUE": "xl_numbervalue",
    "OR": "xl_or",
    "RANK": "xl_rank",
    "RIGHT": "xl_right",
    "ROUND": "xl_round",
    "ROUNDDOWN": "xl_rounddown",
    "SEARCH": "xl_search",
    "STDEV": "xl_stdev",
    "SUBSTITUTE": "xl_substitute",
    "SUM": "xl_sum",
    "SUMPRODUCT": "xl_sumproduct",
    "TEXT": "xl_text",
    "TRIM": "xl_trim",
    "UPPER": "xl_upper",
    "VALUE": "xl_value",
    "VLOOKUP": "xl_vlookup",
    "XLOOKUP": "xl_xlookup",
    "YEAR": "xl_year",
}
_LAZY_ERROR_FUNCS: dict[str, str] = {
    "IFERROR": "xl_iferror",
    "IFNA": "xl_ifna",
    "ISBLANK": "xl_isblank",
    "ISERROR": "xl_iserror",
    "ISNA": "xl_isna",
    "ISNUMBER": "xl_isnumber",
    "ISTEXT": "xl_istext",
}


@dataclass(frozen=True, slots=True)
class DynamicAxisPlan:
    """One deduplicated dynamic axis evaluator."""

    axis_id: str
    name: str
    key_type: type[str] | type[int]
    normalize: str
    snapshot_keys: tuple[str | int, ...]
    sources: tuple[tuple[Literal["cell", "static"], str | int], ...]
    input_ids: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class SeriesLabelPlan:
    """Dynamic axis metadata for one series."""

    series_id: str
    dynamic_axes: Mapping[str, str]
    driver_input_ids: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class LabelPlan:
    """Workbook-wide dynamic label plan and 2-stage input partition."""

    axes: Mapping[str, DynamicAxisPlan]
    series: Mapping[str, SeriesLabelPlan]
    stage1_inputs: tuple[str, ...]
    all_driver_inputs: tuple[str, ...]
    cell_formulas: Mapping[CanonicalAddress, AstNode]
    cell_order: tuple[CanonicalAddress, ...]
    bound_refs: Mapping[CanonicalAddress, tuple[str, tuple[str | int, ...] | None]]
    override_refs: Mapping[CanonicalAddress, tuple[str, tuple[str | int, ...] | None]]
    unbound_literals: Mapping[CanonicalAddress, object]

    @property
    def has_dynamic_labels(self) -> bool:
        """True when at least one series axis is driven by an input."""
        return bool(self.axes)

    @property
    def is_staged(self) -> bool:
        """True when at least one input series has a dynamic axis."""
        return bool(self.stage1_inputs)

    def series_plan(self, series_id: str) -> SeriesLabelPlan | None:
        """Return the dynamic label plan for `series_id`, or `None` if static."""
        return self.series.get(series_id)

    def dynamic_axis_names(self, series_id: str) -> tuple[str, ...]:
        """Return axis names of `series_id` that are runtime-computed."""
        found = self.series.get(series_id)
        return () if found is None else tuple(found.dynamic_axes)

    def stage1_inputs_for_output(
        self,
        output_id: str,
        catalog: SeriesCatalog,
        deps: Mapping[str, SeriesDeps],
    ) -> tuple[str, ...]:
        """Minimal Stage-1 inputs required to materialize inputs of `output_id`."""
        leaves = leaf_closure(output_id, catalog=catalog, deps=dict(deps))
        needed = {sid for sid in leaves if catalog.get(sid).direction == "input"}
        out_plan = self.series.get(output_id)
        if out_plan is not None:
            needed.update(out_plan.driver_input_ids)
        stage1_set: set[str] = set()
        for sid in needed:
            plan = self.series.get(sid)
            if plan is not None:
                stage1_set.update(plan.driver_input_ids)
        return tuple(sid for sid in catalog.order if sid in stage1_set)

    def all_inputs_for_output(
        self,
        output_id: str,
        catalog: SeriesCatalog,
        deps: Mapping[str, SeriesDeps],
    ) -> tuple[str, ...]:
        """All inputs required for `output_id`: value leaves + input/output label drivers."""
        leaves = leaf_closure(output_id, catalog=catalog, deps=dict(deps))
        needed: set[str] = {sid for sid in leaves if catalog.get(sid).direction == "input"}
        out_plan = self.series.get(output_id)
        if out_plan is not None:
            needed.update(out_plan.driver_input_ids)
        for sid in list(needed):
            plan = self.series.get(sid)
            if plan is not None:
                needed.update(plan.driver_input_ids)
        return tuple(sid for sid in catalog.order if sid in needed)


def empty_label_plan() -> LabelPlan:
    """Return an empty `LabelPlan` for completely static workbooks."""
    return LabelPlan(
        axes=MappingProxyType({}),
        series=MappingProxyType({}),
        stage1_inputs=(),
        all_driver_inputs=(),
        cell_formulas=MappingProxyType({}),
        cell_order=(),
        bound_refs=MappingProxyType({}),
        override_refs=MappingProxyType({}),
        unbound_literals=MappingProxyType({}),
    )


def _active_series(catalog: SeriesCatalog, deps: Mapping[str, SeriesDeps]) -> list[BoundSeries]:
    """Series participating in this export (retained + off-graph lookup inputs/constants)."""
    referenced: set[str] = set()
    for info in deps.values():
        referenced.update(info.param_ids)
    selected: list[BoundSeries] = []
    for sid in catalog.order:
        series = catalog.get(sid)
        if (
            series.graph_cells is None
            or series.graph_cells
            or series.direction in {"input", "constant"}
            and sid in referenced
        ):
            selected.append(series)
    return selected


def _series_axis_sources(
    series_list: Sequence[BoundSeries],
    workbook: Path | str,
    graph: DependencyGraph,
) -> dict[tuple[str, str], tuple[str, tuple[CanonicalAddress | None, ...]]]:
    """Map `(series_id, axis_name)` to `(normalize, per_key_label_addresses)`."""
    needs_fill_reader = False
    candidates: list[tuple[BoundSeries, str, dict[str, Any]]] = []
    for series in series_list:
        if series.single_valued or not series.key_fields:
            continue
        for field_name in series.key_fields:
            bind = series.dimension_bind(field_name)
            if not isinstance(bind, Mapping) or bind.get("kind") not in _LABEL_BIND_KINDS:
                continue
            bind_dict = dict(bind)
            if bool(bind_dict.get("fill", False)):
                needs_fill_reader = True
            candidates.append((series, field_name, bind_dict))

    result: dict[tuple[str, str], tuple[str, tuple[CanonicalAddress | None, ...]]] = {}
    if not candidates:
        return result

    fill_reader: _WorkbookValues | None = (
        _WorkbookValues(workbook, data_only=False) if needs_fill_reader else None
    )
    try:
        if fill_reader is not None:
            prefetch: list[str] = []
            for series, _field_name, bind_dict in candidates:
                if not bool(bind_dict.get("fill", False)):
                    continue
                cells = series.cells if series.authored_cells is None else series.authored_cells
                for cell in cells:
                    prefetch.extend(_bind_source_addresses(bind_dict, cell))
            fill_reader.prefetch(prefetch, graph=graph)

        for series, field_name, bind_dict in candidates:
            points = series.domain if series.authored_domain is None else series.authored_domain
            cells = series.cells if series.authored_cells is None else series.authored_cells
            axis = series.axis_named(field_name)
            first_cell_for_key: dict[object, CanonicalAddress | None] = {}
            fill = bool(bind_dict.get("fill", False))
            for point, cell in zip(points, cells, strict=True):
                key = point[field_name]
                if key in first_cell_for_key:
                    continue
                sources = _bind_source_addresses(bind_dict, cell)
                if not sources:
                    first_cell_for_key[key] = None
                    continue
                if fill and fill_reader is not None:
                    picked = _pick_label_source(sources, graph=cast(Any, graph), reader=fill_reader)
                    first_cell_for_key[key] = None if picked is None else as_canonical(picked)
                else:
                    first_cell_for_key[key] = as_canonical(sources[0])
            per_key = tuple(first_cell_for_key.get(key) for key in axis.keys)
            normalize = (
                "none"
                if bind_dict.get("kind") == "data_cell"
                else str(bind_dict.get("normalize", "strip"))
            )
            result[(series.series_id, field_name)] = (normalize, per_key)
    finally:
        if fill_reader is not None:
            fill_reader.close()
    return result


def _extract_label_graph(
    roots: Sequence[CanonicalAddress],
    *,
    series_bindings: WorkbookSeriesBindings | None,
    workbook: Path | str,
    blank_ranges: Sequence[str] | None,
) -> DependencyGraph:
    """Extract a dependency graph rooted at formula label cells."""
    from excel_grapher.grapher import create_dependency_graph
    from excel_grapher.grapher.dynamic_refs import DynamicRefConfig, DynamicRefError

    dynamic_refs: DynamicRefConfig | None = None
    if series_bindings is not None:
        try:
            dynamic_refs = DynamicRefConfig.from_bindings(series_bindings, workbook)
        except Exception:
            dynamic_refs = None
    try:
        return create_dependency_graph(
            workbook,
            list(roots),
            load_values=True,
            dynamic_refs=dynamic_refs,
            use_cached_dynamic_refs=dynamic_refs is None,
            blank_ranges=blank_ranges,
        )
    except DynamicRefError:
        return create_dependency_graph(
            workbook,
            list(roots),
            load_values=True,
            use_cached_dynamic_refs=True,
            blank_ranges=blank_ranges,
        )


def _cell_is_closed_in_graph(
    root: CanonicalAddress,
    graph: DependencyGraph,
    catalog: SeriesCatalog,
    closed_cache: dict[CanonicalAddress, bool],
    closed_ranges: set[RangeKey] | None = None,
) -> bool:
    """True when `root` and all its label-relevant transitive deps already exist in `graph`.

    When `closed_ranges` is provided, ranges visited during a **successful**
    closure check are recorded so subsequent roots skip re-scanning them; a
    failed check never populates `closed_ranges`.
    """
    stack: list[CanonicalAddress] = [root]
    visited: set[CanonicalAddress] = set()
    visited_ranges: set[RangeKey] = set()
    has_ranges = graph.range_edge_count() > 0
    while stack:
        cell = stack.pop()
        if cell in closed_cache:
            if not closed_cache[cell]:
                return False
            continue
        if cell in visited:
            continue
        visited.add(cell)
        owner = catalog.series_for(cell)
        if (
            owner is not None
            and owner.direction in {"input", "constant"}
            and (
                owner.direction == "constant"
                or not is_override_input(cast(dict[str, Any], owner.raw))
            )
        ):
            continue
        node = graph.get_node(cell)
        if node is None:
            return False
        if node.has_formula:
            for dep in graph.get_direct_dependencies(cell):
                stack.append(as_canonical(dep))
            if has_ranges:
                for rk in graph.get_range_dependencies(cell):
                    if (closed_ranges is not None and rk in closed_ranges) or rk in visited_ranges:
                        continue
                    visited_ranges.add(rk)
                    for member in graph.range_members(rk):
                        stack.append(as_canonical(member))
    for cell in visited:
        closed_cache[cell] = True
    if closed_ranges is not None:
        closed_ranges.update(visited_ranges)
    return True


def _coord_for_cell(series: BoundSeries, cell: CanonicalAddress) -> tuple[str | int, ...] | None:
    if series.single_valued:
        return None
    point = series.key_point_for(cell)
    if point is None:
        raise InvertedTreeExportError(
            f"series {series.series_id!r}: label reference {cell} has no key coordinate"
        )
    return cast(tuple[str | int, ...], tuple(point[f] for f in series.key_fields))


def plan_labels(
    catalog: SeriesCatalog,
    deps: Mapping[str, SeriesDeps],
    graph: DependencyGraph,
    *,
    series_bindings: WorkbookSeriesBindings | None = None,
    workbook: Path | str,
    blank_ranges: Sequence[str] | None = None,
) -> LabelPlan:
    """Analyze bound label cells, compile dynamic label DAGs, and stratify inputs.

    Raises:
        InvertedTreeExportError: Label formulas contain a cycle, input label
            dependencies form a cycle, or input stratification exceeds 2 stages.
    """
    active = _active_series(catalog, deps)
    analyzed_ids = {s.series_id for s in active}
    axis_sources = _series_axis_sources(active, workbook, graph)
    if not axis_sources:
        return empty_label_plan()

    label_graphs: list[DependencyGraph] = []

    def lookup_graph_and_node(cell: CanonicalAddress) -> tuple[DependencyGraph | None, Any]:
        for lg in reversed(label_graphs):
            node = lg.get_node(cell)
            if node is not None:
                return lg, node
        node = graph.get_node(cell)
        if node is not None:
            return graph, node
        return None, None

    inputs_of: dict[CanonicalAddress, frozenset[str]] = {}
    visiting: list[CanonicalAddress] = []
    visiting_set: set[CanonicalAddress] = set()
    cell_formulas: dict[CanonicalAddress, AstNode] = {}
    cell_order: list[CanonicalAddress] = []
    bound_refs: dict[CanonicalAddress, tuple[str, tuple[str | int, ...] | None]] = {}
    override_refs: dict[CanonicalAddress, tuple[str, tuple[str | int, ...] | None]] = {}
    unbound_literals: dict[CanonicalAddress, object] = {}
    static_evaluators: dict[int, Any] = {}
    closed_cache: dict[CanonicalAddress, bool] = {}
    closed_ranges: set[RangeKey] = set()

    def static_value_of(cell: CanonicalAddress) -> object:
        g, node = lookup_graph_and_node(cell)
        if node is None or g is None:
            return None
        if node.value is not None or not node.has_formula:
            return node.value
        from excel_grapher.evaluator import FormulaEvaluator

        ev = static_evaluators.get(id(g))
        if ev is None:
            ev = FormulaEvaluator(g)
            static_evaluators[id(g)] = ev
        return ev.evaluate([cell])[cell]

    def walk(cell: CanonicalAddress) -> frozenset[str]:
        cached = inputs_of.get(cell)
        if cached is not None:
            return cached
        if cell in visiting_set:
            cycle = visiting[visiting.index(cell) :] + [cell]
            raise InvertedTreeExportError(
                f"circular reference in label formula: {' -> '.join(str(c) for c in cycle)}"
            )
        owner = catalog.series_for(cell)
        if owner is not None and owner.direction == "constant":
            bound_refs[cell] = (owner.series_id, _coord_for_cell(owner, cell))
            inputs_of[cell] = frozenset()
            return frozenset()
        if owner is not None and owner.direction == "input":
            is_ovr = is_override_input(cast(dict[str, Any], owner.raw))
            coord = _coord_for_cell(owner, cell)
            if not is_ovr:
                bound_refs[cell] = (owner.series_id, coord)
                result = frozenset({owner.series_id})
                inputs_of[cell] = result
                return result
            # Override input: value may come from caller or fall back to template formula.
            override_refs[cell] = (owner.series_id, coord)
            visiting.append(cell)
            visiting_set.add(cell)
            try:
                g, node = lookup_graph_and_node(cell)
                found: set[str] = {owner.series_id}
                if g is not None and node is not None and node.has_formula:
                    deps_list = [as_canonical(d) for d in sorted(g.get_dependencies(cell))]
                    for dep in deps_list:
                        found.update(walk(dep))
                    ast_node = node_formula_ast(g, cell)
                    cell_formulas[cell] = ast_node
                    cell_order.append(cell)
                    for dep in deps_list:
                        if (
                            dep not in bound_refs
                            and dep not in override_refs
                            and dep not in cell_formulas
                        ):
                            unbound_literals.setdefault(dep, static_value_of(dep))
                else:
                    unbound_literals.setdefault(cell, static_value_of(cell))
                res = frozenset(found)
                inputs_of[cell] = res
                return res
            finally:
                visiting.pop()
                visiting_set.remove(cell)

        g, node = lookup_graph_and_node(cell)
        if g is None or node is None or not node.has_formula:
            inputs_of[cell] = frozenset()
            unbound_literals.setdefault(cell, None if node is None else node.value)
            return frozenset()

        visiting.append(cell)
        visiting_set.add(cell)
        try:
            deps_list = [as_canonical(d) for d in sorted(g.get_dependencies(cell))]
            found_inputs: set[str] = set()
            for dep in deps_list:
                found_inputs.update(walk(dep))
            res = frozenset(found_inputs)
            inputs_of[cell] = res
            if res:
                ast_node = node_formula_ast(g, cell)
                cell_formulas[cell] = ast_node
                cell_order.append(cell)
                for dep in deps_list:
                    if (
                        dep not in bound_refs
                        and dep not in override_refs
                        and dep not in cell_formulas
                    ):
                        unbound_literals.setdefault(dep, static_value_of(dep))
            return res
        finally:
            visiting.pop()
            visiting_set.remove(cell)

    pending_sources = dict(axis_sources)
    seen_formula_addrs: set[CanonicalAddress] = set()
    seen_direct_input_addrs: set[CanonicalAddress] = set()
    while pending_sources:
        candidate_addrs = sorted(
            {
                addr
                for _norm, addrs in pending_sources.values()
                for addr in addrs
                if addr is not None
                and addr not in seen_formula_addrs
                and addr not in seen_direct_input_addrs
            }
        )
        formula_addrs = _stored_formula_addresses(workbook, candidate_addrs)
        seen_formula_addrs.update(formula_addrs)
        direct_input_addrs: set[CanonicalAddress] = set()
        for (sid, _axis_name), (_norm, addrs) in pending_sources.items():
            for addr in addrs:
                if addr is None or addr in formula_addrs or addr in seen_direct_input_addrs:
                    continue
                owner = catalog.series_for(addr)
                if owner is not None and owner.direction == "input" and owner.series_id != sid:
                    direct_input_addrs.add(addr)
        seen_direct_input_addrs.update(direct_input_addrs)
        missing_roots = sorted(
            addr
            for addr in formula_addrs
            if not _cell_is_closed_in_graph(addr, graph, catalog, closed_cache, closed_ranges)
            and all(lg.get_node(addr) is None for lg in label_graphs)
        )
        if missing_roots:
            label_graphs.append(
                _extract_label_graph(
                    missing_roots,
                    series_bindings=series_bindings,
                    workbook=workbook,
                    blank_ranges=blank_ranges,
                )
            )
        discovered_inputs: set[str] = set()
        for addr in sorted(formula_addrs | direct_input_addrs):
            discovered_inputs.update(walk(addr))

        # Any newly discovered input driver (not yet in `active`) must also have
        # its own label cells analyzed so 3-stage chains and cycles fail closed.
        newly_active: list[BoundSeries] = []
        for sid in sorted(discovered_inputs):
            if sid not in analyzed_ids:
                analyzed_ids.add(sid)
                s = catalog.get(sid)
                active.append(s)
                newly_active.append(s)
        if not newly_active:
            break
        pending_sources = _series_axis_sources(newly_active, workbook, graph)
        axis_sources.update(pending_sources)

    if not seen_formula_addrs and not seen_direct_input_addrs:
        return empty_label_plan()

    # Deduplicate dynamic axes and attach per-series plans.
    order_rank = {sid: idx for idx, sid in enumerate(catalog.order)}
    axes_by_key: dict[
        tuple[
            str, type[str] | type[int], str, tuple[tuple[Literal["cell", "static"], str | int], ...]
        ],
        DynamicAxisPlan,
    ] = {}
    axes_by_id: dict[str, DynamicAxisPlan] = {}
    used_axis_ids: set[str] = set()
    series_plans: dict[str, SeriesLabelPlan] = {}
    all_drivers: set[str] = set()

    def alloc_axis_id(name: str) -> str:
        base = python_identifier(name.lower())
        candidate = base
        suffix = 2
        while candidate in used_axis_ids:
            candidate = f"{base}_{suffix}"
            suffix += 1
        used_axis_ids.add(candidate)
        return candidate

    for series in active:
        if series.single_valued or not series.key_fields:
            continue
        series_dyn: dict[str, str] = {}
        series_drivers: set[str] = set()
        series_cells = set(series.cells if series.authored_cells is None else series.authored_cells)
        for axis in series.tensor_domain.axes:
            entry = axis_sources.get((series.series_id, axis.name))
            if entry is None:
                continue
            normalize, per_key_addrs = entry
            sources: list[tuple[Literal["cell", "static"], str | int]] = []
            axis_drivers: set[str] = set()
            has_dynamic = False
            for snap_key, addr in zip(axis.keys, per_key_addrs, strict=True):
                if (
                    addr is not None
                    and addr in inputs_of
                    and inputs_of[addr]
                    and (addr in cell_formulas or addr not in series_cells)
                ):
                    sources.append(("cell", str(addr)))
                    axis_drivers.update(inputs_of[addr])
                    has_dynamic = True
                else:
                    sources.append(("static", snap_key))
            if not has_dynamic:
                continue
            sources_tuple = tuple(sources)
            dedup_normalize = "" if axis.key_type is int else normalize
            dedup_key = (axis.name, axis.key_type, dedup_normalize, sources_tuple)
            axis_plan = axes_by_key.get(dedup_key)
            if axis_plan is None:
                axis_id = alloc_axis_id(axis.name)
                ordered_drivers = tuple(sorted(axis_drivers, key=lambda s: order_rank.get(s, 0)))
                axis_plan = DynamicAxisPlan(
                    axis_id=axis_id,
                    name=axis.name,
                    key_type=axis.key_type,
                    normalize=normalize,
                    snapshot_keys=axis.keys,
                    sources=sources_tuple,
                    input_ids=ordered_drivers,
                )
                axes_by_key[dedup_key] = axis_plan
                axes_by_id[axis_id] = axis_plan
            series_dyn[axis.name] = axis_plan.axis_id
            series_drivers.update(axis_plan.input_ids)
            all_drivers.update(axis_plan.input_ids)
        if series_dyn:
            series_plans[series.series_id] = SeriesLabelPlan(
                series_id=series.series_id,
                dynamic_axes=MappingProxyType(series_dyn),
                driver_input_ids=tuple(sorted(series_drivers, key=lambda s: order_rank.get(s, 0))),
            )

    if not axes_by_id:
        return empty_label_plan()

    # Stratify inputs and fail closed on cycles or depth >= 3.
    input_drivers: dict[str, tuple[str, ...]] = {}
    for series in catalog.input_series():
        sp = series_plans.get(series.series_id)
        if sp is not None:
            input_drivers[series.series_id] = sp.driver_input_ids

    stage_depth: dict[str, int] = {}
    stage_chain: dict[str, tuple[str, ...]] = {}
    stack_ids: list[str] = []
    stack_set: set[str] = set()

    def compute_stage(sid: str) -> int:
        if sid in stage_depth:
            return stage_depth[sid]
        if sid in stack_set:
            cycle = stack_ids[stack_ids.index(sid) :] + [sid]
            raise InvertedTreeExportError(
                f"label dependency cycle among inputs: {' -> '.join(cycle)}"
            )
        drivers = input_drivers.get(sid, ())
        if not drivers:
            stage_depth[sid] = 1
            stage_chain[sid] = (sid,)
            return 1
        stack_ids.append(sid)
        stack_set.add(sid)
        try:
            best_depth = 0
            best_chain: tuple[str, ...] = ()
            for drv in drivers:
                d = compute_stage(drv)
                if d > best_depth:
                    best_depth = d
                    best_chain = stage_chain[drv]
            depth = best_depth + 1
            chain = (*best_chain, sid)
            stage_depth[sid] = depth
            stage_chain[sid] = chain
            if depth >= 3:
                raise InvertedTreeExportError(
                    f"input {sid!r} requires {depth} input stages "
                    f"({' -> '.join(chain)}); at most 2 input stages are supported"
                )
            return depth
        finally:
            stack_ids.pop()
            stack_set.remove(sid)

    for sid in input_drivers:
        compute_stage(sid)

    stage1_set = {drv for drivers in input_drivers.values() for drv in drivers}
    stage1_inputs = tuple(sid for sid in catalog.order if sid in stage1_set)
    ordered_all_drivers = tuple(sid for sid in catalog.order if sid in all_drivers)

    # Prune cell_formulas, refs, and literals to only cells reachable from kept DynamicAxisPlans.
    needed_roots = {
        as_canonical(str(val))
        for plan in axes_by_id.values()
        for kind, val in plan.sources
        if kind == "cell"
    }
    kept_cells: set[CanonicalAddress] = set()
    kept_addrs: set[CanonicalAddress] = set(needed_roots)
    prune_stack = list(needed_roots)
    while prune_stack:
        c = prune_stack.pop()
        if c in kept_cells or c not in cell_formulas:
            continue
        kept_cells.add(c)
        g, _node = lookup_graph_and_node(c)
        if g is not None:
            for dep in g.get_dependencies(c):
                d = as_canonical(dep)
                kept_addrs.add(d)
                if d in cell_formulas:
                    prune_stack.append(d)

    kept_order = tuple(c for c in cell_order if c in kept_cells)
    kept_formulas = MappingProxyType({c: cell_formulas[c] for c in kept_order})
    kept_bound_refs = MappingProxyType({c: ref for c, ref in bound_refs.items() if c in kept_addrs})
    kept_override_refs = MappingProxyType(
        {c: ref for c, ref in override_refs.items() if c in kept_addrs}
    )
    kept_unbound_literals = MappingProxyType(
        {c: val for c, val in unbound_literals.items() if c in kept_addrs}
    )
    return LabelPlan(
        axes=MappingProxyType(axes_by_id),
        series=MappingProxyType(series_plans),
        stage1_inputs=stage1_inputs,
        all_driver_inputs=ordered_all_drivers,
        cell_formulas=kept_formulas,
        cell_order=kept_order,
        bound_refs=kept_bound_refs,
        override_refs=kept_override_refs,
        unbound_literals=kept_unbound_literals,
    )


# ---------------------------------------------------------------------------
# Emission of standalone labels.py
# ---------------------------------------------------------------------------


def _label_number_literal(value: float) -> str:
    if value == int(value) and abs(value) < 1e15:
        as_int = int(value)
        if float(as_int) == value:
            return repr(float(as_int)) if value != as_int else repr(as_int)
    return repr(value)


def _range_is_single_cell(node: RangeNode, host_cell: CanonicalAddress) -> bool:
    s, e = node.start_ref, node.end_ref
    if s.sheet == e.sheet and s.col == e.col and s.row == e.row:
        return True
    return resolve_cell_ref(s, host_cell) == resolve_cell_ref(e, host_cell)


class _LabelEmitCtx:
    def __init__(self, plan: LabelPlan, catalog: SeriesCatalog) -> None:
        self.plan = plan
        self.catalog = catalog
        self.used_excel: set[str] = set()
        self.needs_range = False
        self.needs_offset = False
        self.needs_data = False
        self.needs_unset = False

    def use_excel(self, name: str) -> str:
        self.used_excel.add(name)
        return name

    def emit_cell_address(self, addr: CanonicalAddress) -> str:
        if addr in self.plan.override_refs:
            self.needs_unset = True
            sid, coord = self.plan.override_refs[addr]
            if coord is None:
                return f"_ovr_scalar({sid!r}, {str(addr)!r})"
            return f"_ovr_coord({sid!r}, {coord!r}, {str(addr)!r})"
        if addr in self.plan.bound_refs:
            sid, coord = self.plan.bound_refs[addr]
            series = self.catalog.get(sid)
            if series.direction == "constant":
                self.needs_data = True
                if coord is None:
                    return f"data.{sid.upper()}"
                return f"data.{sid.upper()}[{coord!r}]"
            if coord is None:
                return f"inputs[{sid!r}]"
            return f"inputs[{sid!r}][{coord!r}]"
        if addr in self.plan.cell_formulas:
            return f"_eval({str(addr)!r})"
        return f"_LITERALS.get({str(addr)!r})"

    def emit_expr(
        self,
        node: AstNode,
        host_cell: CanonicalAddress,
        *,
        is_root: bool = False,
    ) -> str:
        match node:
            case NumberNode(value):
                return _label_number_literal(value)
            case StringNode(value):
                return repr(value)
            case BoolNode(value):
                return "True" if value else "False"
            case ErrorNode(error):
                return f"{self.use_excel('xl_raise')}({error.value!r})"
            case EmptyArgNode():
                return "0"
            case CellRefNode():
                target = as_canonical(resolve_cell_ref(node, host_cell))
                return self.emit_cell_address(target)
            case RangeNode() if _range_is_single_cell(node, host_cell):
                target = as_canonical(resolve_cell_ref(CellRefNode(node.start_ref), host_cell))
                return self.emit_cell_address(target)
            case RangeNode():
                return self._emit_range(node, host_cell)
            case UnaryOpNode():
                return self._emit_unary(node, host_cell)
            case BinaryOpNode():
                return self._emit_binary(node, host_cell, is_root=is_root)
            case FunctionCallNode():
                return self._emit_function(node, host_cell)
            case _:
                raise InvertedTreeExportError(
                    f"label cell {host_cell}: unsupported AST node {type(node).__name__}"
                )

    def _emit_range(self, node: RangeNode, host_cell: CanonicalAddress) -> str:
        self.needs_range = True
        start = as_canonical(resolve_cell_ref(CellRefNode(node.start_ref), host_cell))
        end = as_canonical(resolve_cell_ref(CellRefNode(node.end_ref), host_cell))
        sheet, start_row, start_col = parse_cell_coords(start)
        _end_sheet, end_row, end_col = parse_cell_coords(end)
        r1, r2 = min(start_row, end_row), max(start_row, end_row)
        c1, c2 = min(start_col, end_col), max(start_col, end_col)
        return f"_make_range({sheet!r}, {r1}, {c1}, {r2}, {c2}, _resolve)"

    def _emit_unary(self, node: UnaryOpNode, host_cell: CanonicalAddress) -> str:
        operand = self.emit_expr(node.operand, host_cell)
        if node.op == "%":
            return f"{self.use_excel('xl_div')}({operand}, 100)"
        helper = _UNARY_HELPERS.get(node.op)
        if helper is None:
            raise InvertedTreeExportError(
                f"label cell {host_cell}: unsupported unary op {node.op!r}"
            )
        return f"{self.use_excel(helper)}({operand})"

    def _emit_binary(
        self,
        node: BinaryOpNode,
        host_cell: CanonicalAddress,
        *,
        is_root: bool = False,
    ) -> str:
        helper = _BINARY_HELPERS.get(node.op)
        if helper is None:
            raise InvertedTreeExportError(
                f"label cell {host_cell}: unsupported binary op {node.op!r}"
            )
        left = self.emit_expr(node.left, host_cell)
        right = self.emit_expr(node.right, host_cell)
        if is_root and node.op in ("+", "-") and not node.parenthesized:
            return f"{self.use_excel(helper)}({left}, {right}, snap_near_zero=True)"
        return f"{self.use_excel(helper)}({left}, {right})"

    def _emit_function(self, node: FunctionCallNode, host_cell: CanonicalAddress) -> str:
        name = normalize_excel_function_name(node.name)
        if name == "IF":
            cond = self.emit_expr(node.args[0], host_cell)
            then_expr = self.emit_expr(node.args[1], host_cell) if len(node.args) > 1 else "True"
            else_expr = self.emit_expr(node.args[2], host_cell) if len(node.args) > 2 else "False"
            return f"({then_expr} if {self.use_excel('xl_bool')}({cond}) else {else_expr})"
        if name == "CHOOSE":
            index_expr = self.emit_expr(node.args[0], host_cell)
            choices = ", ".join(
                f"lambda: {self.emit_expr(arg, host_cell)}" for arg in node.args[1:]
            )
            return f"{self.use_excel('xl_choose_lazy')}({index_expr}, {choices})"
        if name in _LAZY_ERROR_FUNCS:
            helper = self.use_excel(_LAZY_ERROR_FUNCS[name])
            args = [f"lambda: {self.emit_expr(node.args[0], host_cell)}"]
            if len(node.args) > 1:
                args.append(f"lambda: {self.emit_expr(node.args[1], host_cell)}")
            return f"{helper}({', '.join(args)})"
        if name == "OFFSET":
            return self._emit_offset(node, host_cell)
        helper = _DIRECT_FUNC_HELPERS.get(name)
        if helper is None:
            raise InvertedTreeExportError(
                f"label cell {host_cell}: unsupported Excel function {name!r}"
            )
        range_args = grid_range_arg_indices(name)
        rendered_args: list[str] = []
        for index, arg in enumerate(node.args):
            expr = self.emit_expr(arg, host_cell)
            if index in range_args and (
                isinstance(arg, CellRefNode)
                or (isinstance(arg, RangeNode) and _range_is_single_cell(arg, host_cell))
            ):
                expr = f"({expr},)"
            rendered_args.append(expr)
        rendered = ", ".join(rendered_args)
        return f"{self.use_excel(helper)}({rendered})"

    def _emit_offset(self, node: FunctionCallNode, host_cell: CanonicalAddress) -> str:
        self.needs_offset = True
        anchor_node = node.args[0]
        if isinstance(anchor_node, RangeNode) and _range_is_single_cell(anchor_node, host_cell):
            anchor_node = CellRefNode(anchor_node.start_ref)
        if not isinstance(anchor_node, CellRefNode):
            raise InvertedTreeExportError(
                f"label cell {host_cell}: OFFSET anchor must be a cell reference"
            )
        anchor = as_canonical(resolve_cell_ref(anchor_node, host_cell))
        sheet, row, col = parse_cell_coords(anchor)
        rows_expr = self.emit_expr(node.args[1], host_cell)
        cols_expr = self.emit_expr(node.args[2], host_cell)
        if len(node.args) <= 3:
            return f"_offset_cell({sheet!r}, {row}, {col}, {rows_expr}, {cols_expr}, _resolve)"
        height_expr = self.emit_expr(node.args[3], host_cell)
        width_expr = self.emit_expr(node.args[4], host_cell) if len(node.args) > 4 else "1"
        self.needs_range = True
        return (
            f"_offset_range({sheet!r}, {row}, {col}, {rows_expr}, {cols_expr}, "
            f"{height_expr}, {width_expr}, _resolve)"
        )


def emit_labels_module(plan: LabelPlan, catalog: SeriesCatalog) -> str:
    """Emit the standalone `labels.py` module for `plan`."""
    from excel_grapher.exporter.inverted_tree.emit import _py_literal

    ctx = _LabelEmitCtx(plan, catalog)
    compiled_cells: list[tuple[CanonicalAddress, str]] = [
        (addr, ctx.emit_expr(plan.cell_formulas[addr], addr, is_root=True))
        for addr in plan.cell_order
    ]
    compiled_set = {addr for addr, _expr in compiled_cells}
    for axis in plan.axes.values():
        for kind, source in axis.sources:
            if kind != "cell":
                continue
            addr = as_canonical(str(source))
            if addr not in compiled_set:
                compiled_cells.append((addr, ctx.emit_cell_address(addr)))
                compiled_set.add(addr)

    const_cell_map: dict[str, tuple[str, Any]] = {}
    input_cell_map: dict[str, tuple[str, Any]] = {}
    override_cell_map: dict[str, tuple[str, Any]] = {}
    if ctx.needs_range or ctx.needs_offset:
        const_cell_map = {
            str(addr): (sid, coord)
            for addr, (sid, coord) in plan.bound_refs.items()
            if catalog.get(sid).direction == "constant"
        }
        input_cell_map = {
            str(addr): (sid, coord)
            for addr, (sid, coord) in plan.bound_refs.items()
            if catalog.get(sid).direction == "input"
        }
        override_cell_map = {
            str(addr): (sid, coord) for addr, (sid, coord) in plan.override_refs.items()
        }

    needs_unset = ctx.needs_unset or bool(override_cell_map)

    stdlib = [
        "from collections.abc import Iterable, Mapping",
        "from typing import Any",
    ]
    if any("datetime(" in _py_literal(v) for v in plan.unbound_literals.values()):
        stdlib.append("from datetime import datetime")

    local: list[str] = []
    if ctx.needs_data or const_cell_map:
        local.append("from . import data")
    excel_names = sorted(ctx.used_excel | {"XlError"})
    if ctx.needs_range:
        excel_names = sorted({*excel_names, "Range"})
    if ctx.needs_offset:
        excel_names = sorted({*excel_names, "to_number"})
    local.append(f"from .excel import {', '.join(excel_names)}")
    local.append(
        "from .provenance import column_letter, relabel_cells"
        if (ctx.needs_range or ctx.needs_offset)
        else "from .provenance import relabel_cells"
    )
    tensor_imports = [
        "Axis",
        "AxisError",
        "Coordinate",
        "Domain",
        "SchemaError",
        "Series",
        "SeriesSpec",
        "TensorSchema",
        "coerce_axis_label",
        "label_axis",
    ]
    if needs_unset:
        tensor_imports.insert(0, "UNSET")
    tensor_import_line = f"from .tensor import {', '.join(tensor_imports)}"
    if len(tensor_import_line) > 100:
        listed = ",\n    ".join(tensor_imports)
        tensor_import_line = f"from .tensor import (\n    {listed},\n)"
    local.append(tensor_import_line)

    lines: list[str] = [
        '"""Compiled dynamic axis label evaluators."""',
        "",
        "from __future__ import annotations",
        "",
        *stdlib,
        "",
        *local,
        "",
    ]

    # Emit metadata maps
    axis_inputs_map = {aid: axis.input_ids for aid, axis in plan.axes.items()}
    series_axes_map = {sid: dict(sp.dynamic_axes) for sid, sp in plan.series.items()}
    series_inputs_map = {sid: sp.driver_input_ids for sid, sp in plan.series.items()}
    lines.append(f"AXIS_INPUTS: dict[str, tuple[str, ...]] = {axis_inputs_map!r}")
    lines.append(f"SERIES_DYNAMIC_AXES: dict[str, dict[str, str]] = {series_axes_map!r}")
    lines.append(f"SERIES_LABEL_INPUTS: dict[str, tuple[str, ...]] = {series_inputs_map!r}")

    # Emit unbound literals
    lit_entries = [
        f"    {str(addr)!r}: {_py_literal(val)},"
        for addr, val in sorted(plan.unbound_literals.items(), key=lambda kv: str(kv[0]))
    ]
    if lit_entries:
        lines.append("_LITERALS: dict[str, Any] = {")
        lines.extend(lit_entries)
        lines.append("}")
    else:
        lines.append("_LITERALS: dict[str, Any] = {}")

    # Emit cell-resolver maps when Range/OFFSET can look up cells dynamically
    if ctx.needs_range or ctx.needs_offset:
        if const_cell_map:
            lines.append(f"_CONST_CELLS: dict[str, tuple[str, Any]] = {const_cell_map!r}")
        if override_cell_map:
            lines.append(f"_OVERRIDE_CELLS: dict[str, tuple[str, Any]] = {override_cell_map!r}")
        lines.append(f"_INPUT_CELLS: dict[str, tuple[str, Any]] = {input_cell_map!r}")

    # Emit axis specs
    lines.append("")
    lines.append(
        "_AXIS_SPECS: dict[str, tuple[str, type[str] | type[int], str, tuple[tuple[str, Any], ...]]] = {"
    )
    for aid, axis in plan.axes.items():
        kt = axis.key_type.__name__
        lines.append(f"    {aid!r}: ({axis.name!r}, {kt}, {axis.normalize!r}, {axis.sources!r}),")
    lines.append("}")

    if ctx.needs_range or ctx.needs_offset:
        lines.extend(
            [
                "",
                "",
                "def _format_cell_addr(sheet: str, row: int, col: int) -> str:",
                '    quoted = "\'" + sheet.replace("\'", "\'\'") + "\'" if any(c in sheet for c in " -\'") else sheet',
                "    return f'{quoted}!{column_letter(col)}{row}'",
            ]
        )
    if ctx.needs_range:
        lines.extend(
            [
                "",
                "",
                "def _make_range(",
                "    sheet: str, r1: int, c1: int, r2: int, c2: int, resolve: Any",
                ") -> Range:",
                "    return Range(",
                "        sheet,",
                "        r1,",
                "        c1,",
                "        r2,",
                "        c2,",
                "        lambda address: resolve(address),",
                "        _coord_resolver=lambda r, c: resolve(_format_cell_addr(sheet, r, c)),",
                "    )",
            ]
        )
    if ctx.needs_offset:
        lines.extend(
            [
                "",
                "",
                "def _offset_cell(",
                "    sheet: str, row: int, col: int, rows: object, cols: object, resolve: Any",
                ") -> Any:",
                "    dr = int(to_number(rows))",
                "    dc = int(to_number(cols))",
                "    target_row = row + dr",
                "    target_col = col + dc",
                "    if target_row < 1 or target_col < 1:",
                "        raise XlError('#REF!')",
                "    return resolve(_format_cell_addr(sheet, target_row, target_col))",
            ]
        )
        if ctx.needs_range:
            lines.extend(
                [
                    "",
                    "",
                    "def _offset_range(",
                    "    sheet: str,",
                    "    row: int,",
                    "    col: int,",
                    "    rows: object,",
                    "    cols: object,",
                    "    height: object,",
                    "    width: object,",
                    "    resolve: Any,",
                    ") -> Range:",
                    "    r1 = row + int(to_number(rows))",
                    "    c1 = col + int(to_number(cols))",
                    "    h = int(to_number(height))",
                    "    w = int(to_number(width))",
                    "    if r1 < 1 or c1 < 1 or h < 1 or w < 1:",
                    "        raise XlError('#REF!')",
                    "    return _make_range(sheet, r1, c1, r1 + h - 1, c1 + w - 1, resolve)",
                ]
            )

    # Emit evaluate_axes
    lines.extend(
        [
            "",
            "",
            "def evaluate_axes(",
            "    inputs: Mapping[str, Any],",
            "    axis_ids: Iterable[str] | None = None,",
            ") -> dict[str, Axis]:",
            '    """Evaluate dynamic axes from bound input values using a shared cell memo."""',
            "    memo: dict[str, Any] = {}",
            "",
            "    def _eval(address: str) -> Any:",
            "        if address in memo:",
            "            return memo[address]",
            "        try:",
            "            value = _compute(address)",
            "        except XlError as err:",
            "            value = err.code",
            "        memo[address] = value",
            "        return value",
        ]
    )
    if needs_unset:
        lines.extend(
            [
                "",
                "    def _ovr_scalar(series_id: str, address: str) -> Any:",
                "        value = inputs.get(series_id, UNSET)",
                "        return _eval(address) if value is UNSET else value",
                "",
                "    def _ovr_coord(series_id: str, coord: tuple[Any, ...], address: str) -> Any:",
                "        series = inputs.get(series_id, UNSET)",
                "        if series is UNSET:",
                "            return _eval(address)",
                "        value = series[coord]",
                "        return _eval(address) if value is UNSET else value",
            ]
        )
    if ctx.needs_range or ctx.needs_offset:
        lines.extend(
            [
                "",
                "    def _resolve(address: str) -> Any:",
            ]
        )
        if override_cell_map:
            lines.extend(
                [
                    "        if address in _OVERRIDE_CELLS:",
                    "            sid, coord = _OVERRIDE_CELLS[address]",
                    "            if coord is None:",
                    "                return _ovr_scalar(sid, address)",
                    "            return _ovr_coord(sid, coord, address)",
                ]
            )
        lines.extend(
            [
                "        if address in _INPUT_CELLS:",
                "            sid, coord = _INPUT_CELLS[address]",
                "            val = inputs[sid]",
                "            return val if coord is None else val[coord]",
            ]
        )
        if const_cell_map:
            lines.extend(
                [
                    "        if address in _CONST_CELLS:",
                    "            sid, coord = _CONST_CELLS[address]",
                    "            val = getattr(data, sid.upper())",
                    "            return val if coord is None else val[coord]",
                ]
            )
        lines.extend(
            [
                "        if address in _CELL_EVALUATORS:",
                "            return _eval(address)",
                "        return _LITERALS.get(address)",
            ]
        )

    lines.append("")
    lines.append("    _CELL_EVALUATORS: dict[str, Any] = {")
    for addr, expr in compiled_cells:
        lines.append(f"        {str(addr)!r}: lambda: {expr},")
    lines.append("    }")
    lines.extend(
        [
            "",
            "    def _compute(address: str) -> Any:",
            "        fn = _CELL_EVALUATORS.get(address)",
            "        return _LITERALS.get(address) if fn is None else fn()",
            "",
            "    selected = tuple(_AXIS_SPECS) if axis_ids is None else tuple(axis_ids)",
            "    resolved: dict[str, Axis] = {}",
            "    for axis_id in selected:",
            "        name, key_type, normalize, sources = _AXIS_SPECS[axis_id]",
            "        keys: list[str | int] = []",
            "        for kind, source in sources:",
            "            if kind == 'static':",
            "                keys.append(source)",
            "                continue",
            "            raw = _eval(source)",
            "            keys.append(",
            "                coerce_axis_label(",
            "                    raw,",
            "                    key_type,",
            "                    normalize=normalize,",
            "                    axis_name=name,",
            "                    address=source,",
            "                )",
            "            )",
            "        try:",
            "            resolved[axis_id] = label_axis(name, keys, key_type)",
            "        except AxisError as exc:",
            "            raise SchemaError(str(exc)) from exc",
            "    return resolved",
            "",
            "",
            "def relabel_domain_for(",
            "    series_id: str, domain: Domain, resolved_axes: Mapping[str, Axis]",
            ") -> Domain:",
            '    """Relabel `domain` onto evaluated dynamic axes for `series_id`."""',
            "    mapping = SERIES_DYNAMIC_AXES.get(series_id)",
            "    if not mapping:",
            "        return domain",
            "    replacements = {axis_name: resolved_axes[axis_id] for axis_name, axis_id in mapping.items()}",
            "    return domain.relabel(**replacements)",
            "",
            "",
            "def relabel_spec_for(",
            "    series_id: str, spec: SeriesSpec[Any], resolved_axes: Mapping[str, Axis]",
            ") -> SeriesSpec[Any]:",
            '    """Return a concrete `SeriesSpec` over evaluated dynamic axes."""',
            "    mapping = SERIES_DYNAMIC_AXES.get(series_id)",
            "    if not mapping:",
            "        return spec",
            "    new_domain = relabel_domain_for(series_id, spec.domain, resolved_axes)",
            "    new_required = relabel_domain_for(series_id, spec.required, resolved_axes)",
            "    new_cells = (",
            "        None if spec.cells is None else relabel_cells(spec.cells, spec.domain, new_domain)",
            "    )",
            "    return spec.with_domain(new_domain, required=new_required, cells=new_cells)",
            "",
            "",
            "def relabel_series_for(",
            "    series_id: str, series: Series[Any], resolved_axes: Mapping[str, Axis]",
            ") -> Series[Any]:",
            '    """Swap a static-domain `Series` onto evaluated dynamic axes in O(1)."""',
            "    mapping = SERIES_DYNAMIC_AXES.get(series_id)",
            "    if not mapping:",
            "        return series",
            "    new_domain = relabel_domain_for(series_id, series.domain, resolved_axes)",
            "    if new_domain is series.domain:",
            "        return series",
            "    new_required = relabel_domain_for(series_id, series.schema.domain, resolved_axes)",
            "    new_cells = (",
            "        None if series.cells is None else relabel_cells(series.cells, series.domain, new_domain)",
            "    )",
            "    new_schema = TensorSchema(series.schema.series_id, new_required, series.schema.value_types)",
            "    return series.with_domain(new_domain, schema=new_schema, cells=new_cells)",
            "",
            "",
            "def relabel_cells_for(",
            "    series_id: str,",
            "    cells: Mapping[Coordinate, str],",
            "    domain: Domain,",
            "    resolved_axes: Mapping[str, Axis],",
            ") -> Mapping[Coordinate, str]:",
            '    """Return concrete provenance over evaluated dynamic axes."""',
            "    new_domain = relabel_domain_for(series_id, domain, resolved_axes)",
            "    return relabel_cells(cells, domain, new_domain)",
            "",
        ]
    )
    return "\n".join(lines)
