from __future__ import annotations

import copy
from collections import deque
from collections.abc import Iterable, Iterator, Sequence
from dataclasses import dataclass
from typing import Literal

from excel_grapher.core.address_keys import RangeKey, normalize_key
from excel_grapher.core.types import ExcelRange

from .graph import DependencyGraph, EdgeAttrs, require_materialized_edges
from .node import NodeKey, copy_node
from .range_index import parse_cell_key_coords, range_key_to_rect


def _rects_overlap(a: ExcelRange, b: ExcelRange) -> bool:
    """Return whether two worksheet rectangles intersect."""
    return (
        a.sheet == b.sheet
        and a.start_row <= b.end_row
        and b.start_row <= a.end_row
        and a.start_col <= b.end_col
        and b.start_col <= a.end_col
    )


def _rect_contains(rect: ExcelRange, coords: tuple[str, int, int]) -> bool:
    """Return whether `(sheet, row, col)` lies inside `rect`."""
    sheet, row, col = coords
    return (
        rect.sheet == sheet
        and rect.start_row <= row <= rect.end_row
        and rect.start_col <= col <= rect.end_col
    )


def select_shortest_path_subgraph(
    graph: DependencyGraph,
    *,
    source_key: NodeKey,
    target_key: NodeKey,
    directed: bool = True,
    max_path_length: int | None = None,
) -> DependencyGraph:
    """Return the induced subgraph over all hop-shortest paths between two nodes.

    Edge direction on the returned graph follows `DependencyGraph` semantics:
    `A -> B` means `A` depends on `B`. `directed` affects search only.

    Args:
        graph: Dependency graph to search.
        source_key: Path start node.
        target_key: Path end node.
        directed: If `True`, walk outgoing dependency edges only. If `False`,
            treat each edge as bidirectional for reachability.
        max_path_length: Optional hop-count ceiling. `0` allows only the
            trivial same-key path.

    Returns:
        Induced subgraph of every hop-shortest path. Endpoints are always
        included. Returned edges keep original direction, guards, and
        provenance.

    Raises:
        ValueError: If a key is missing, `max_path_length` is negative, no
            path exists under the requested directionality, or the shortest
            path is longer than `max_path_length`. A directed miss that still
            has an undirected path mentions `directed=False`.
    """
    require_materialized_edges(graph, "select_shortest_path_subgraph")
    sources = _normalize_existing_keys(graph, [source_key], arg_name="source_key")
    targets = _normalize_existing_keys(graph, [target_key], arg_name="target_key")
    source = sources[0]
    target = targets[0]
    _validate_limits(max_path_length=max_path_length, max_paths=None)

    path_nodes = _collect_shortest_path_nodes(
        graph,
        source=source,
        target=target,
        directed=directed,
        max_path_length=max_path_length,
    )
    return _induced_dependency_subgraph(graph, path_nodes)


def select_path_induced_subgraph(
    graph: DependencyGraph,
    *,
    source_keys: Sequence[NodeKey],
    target_keys: Sequence[NodeKey],
    max_path_length: int | None = None,
    max_paths: int | None = None,
    include_endpoints: bool = True,
) -> DependencyGraph:
    """Return the induced subgraph over nodes lying on directed source->target paths.

    Edge direction follows `DependencyGraph` semantics: `A -> B` means
    `A` depends on `B`.
    """
    require_materialized_edges(graph, "select_path_induced_subgraph")
    sources = _normalize_existing_keys(graph, source_keys, arg_name="source_keys")
    targets = _normalize_existing_keys(graph, target_keys, arg_name="target_keys")
    _validate_limits(max_path_length=max_path_length, max_paths=max_paths)

    path_nodes = _collect_path_nodes(
        graph,
        sources=sources,
        targets=targets,
        max_path_length=max_path_length,
        max_paths=max_paths,
        include_endpoints=include_endpoints,
    )
    return _induced_dependency_subgraph(graph, path_nodes)


def _normalize_existing_keys(
    graph: DependencyGraph,
    raw_keys: Sequence[NodeKey],
    *,
    arg_name: str,
) -> list[NodeKey]:
    if not raw_keys:
        raise ValueError(f"{arg_name} cannot be empty")

    keys: list[NodeKey] = []
    seen: set[NodeKey] = set()
    missing: list[NodeKey] = []
    for raw in raw_keys:
        nk = normalize_key(raw)
        if nk in seen:
            continue
        seen.add(nk)
        if nk not in graph:
            missing.append(nk)
            continue
        keys.append(nk)
    if missing:
        names = ", ".join(sorted(missing))
        raise ValueError(f"{arg_name} contains keys not present in graph: {names}")
    return graph.keys(order="workbook", source=keys)


def _validate_limits(*, max_path_length: int | None, max_paths: int | None) -> None:
    if max_path_length is not None and max_path_length < 0:
        raise ValueError("max_path_length must be >= 0 when provided")
    if max_paths is not None and max_paths <= 0:
        raise ValueError("max_paths must be > 0 when provided")


_RangeParentTag = tuple[Literal["fwd", "rev"], RangeKey]


@dataclass(frozen=True, slots=True)
class _ShortestParentDAG:
    """Compact shortest-path parent DAG separating direct cell and range hops."""

    cell_parents: dict[NodeKey, list[NodeKey]]
    range_parents: dict[NodeKey, list[_RangeParentTag]]
    fwd_range_parents: dict[RangeKey, list[NodeKey]]
    rev_range_parents: dict[RangeKey, list[NodeKey]]


def _resolved_direct_neighbors(
    graph: DependencyGraph, key: NodeKey, *, directed: bool
) -> list[NodeKey]:
    raw_neighbors: Iterable[NodeKey] = graph.get_direct_dependencies(key)
    if not directed:
        raw_neighbors = (*raw_neighbors, *graph.get_direct_dependents(key))

    neighbors: list[NodeKey] = []
    seen: set[NodeKey] = set()
    for raw in raw_neighbors:
        resolved = graph.resolve_endpoint(raw)
        if resolved is None or resolved in seen:
            continue
        seen.add(resolved)
        neighbors.append(resolved)
    return neighbors


def _bfs_shortest_parents(
    graph: DependencyGraph,
    source: NodeKey,
    *,
    directed: bool,
    target: NodeKey | None = None,
) -> tuple[dict[NodeKey, int], _ShortestParentDAG]:
    """Compute exact 1-hop shortest-path distances and all equal-distance parents.

    Uses separate forward (`current -> R -> members`) and reverse
    (`current in R -> range_dependents(R)`) range state so undirected traversal
    from one side never suppresses traversal from the other, and scans each
    range's members or dependents at most once per direction.
    """
    dist: dict[NodeKey, int] = {source: 0}
    cell_parents: dict[NodeKey, list[NodeKey]] = {source: []}
    range_parents: dict[NodeKey, list[_RangeParentTag]] = {}
    fwd_range_dist: dict[RangeKey, int] = {}
    fwd_range_parents: dict[RangeKey, list[NodeKey]] = {}
    rev_range_dist: dict[RangeKey, int] = {}
    rev_range_parents: dict[RangeKey, list[NodeKey]] = {}

    q: deque[NodeKey] = deque([source])
    while q:
        current = q.popleft()
        cur_dist = dist[current]
        if target is not None:
            target_dist = dist.get(target)
            if target_dist is not None and cur_dist >= target_dist:
                break
        next_dist = cur_dist + 1

        for neighbor in _resolved_direct_neighbors(graph, current, directed=directed):
            prior = dist.get(neighbor)
            if prior is None:
                dist[neighbor] = next_dist
                cell_parents[neighbor] = [current]
                q.append(neighbor)
                continue
            if prior == next_dist:
                cell_parents[neighbor].append(current)

        # Forward range hops: current -> R -> range_members(R) (1 logical hop).
        for rk in graph.get_range_dependencies(current):
            prior_rdist = fwd_range_dist.get(rk)
            if prior_rdist is None:
                fwd_range_dist[rk] = cur_dist
                fwd_range_parents[rk] = [current]
                tag: _RangeParentTag = ("fwd", rk)
                for member in graph.range_members(rk):
                    prior = dist.get(member)
                    if prior is None:
                        dist[member] = next_dist
                        cell_parents[member] = []
                        range_parents.setdefault(member, []).append(tag)
                        q.append(member)
                    elif prior == next_dist:
                        range_parents.setdefault(member, []).append(tag)
            elif prior_rdist == cur_dist:
                fwd_range_parents[rk].append(current)

        if directed:
            continue

        # Reverse range hops (undirected): current in R -> get_range_dependents(R).
        for rk in graph.ranges_containing(current):
            prior_rdist = rev_range_dist.get(rk)
            if prior_rdist is None:
                rev_range_dist[rk] = cur_dist
                rev_range_parents[rk] = [current]
                rtag: _RangeParentTag = ("rev", rk)
                for raw_dep in graph.get_range_dependents(rk):
                    dep = graph.resolve_endpoint(raw_dep)
                    if dep is None:
                        continue
                    prior = dist.get(dep)
                    if prior is None:
                        dist[dep] = next_dist
                        cell_parents[dep] = []
                        range_parents.setdefault(dep, []).append(rtag)
                        q.append(dep)
                    elif prior == next_dist:
                        range_parents.setdefault(dep, []).append(rtag)
            elif prior_rdist == cur_dist:
                rev_range_parents[rk].append(current)

    return dist, _ShortestParentDAG(
        cell_parents=cell_parents,
        range_parents=range_parents,
        fwd_range_parents=fwd_range_parents,
        rev_range_parents=rev_range_parents,
    )


def _nodes_on_shortest_paths(dag: _ShortestParentDAG, target: NodeKey) -> set[NodeKey]:
    keep: set[NodeKey] = set()
    expanded_tags: set[_RangeParentTag] = set()
    stack = [target]
    while stack:
        node = stack.pop()
        if node in keep:
            continue
        keep.add(node)
        stack.extend(dag.cell_parents.get(node, ()))
        for tag in dag.range_parents.get(node, ()):
            if tag in expanded_tags:
                continue
            expanded_tags.add(tag)
            direction, rk = tag
            if direction == "fwd":
                stack.extend(dag.fwd_range_parents[rk])
            else:
                stack.extend(dag.rev_range_parents[rk])
    return keep


def _collect_shortest_path_nodes(
    graph: DependencyGraph,
    *,
    source: NodeKey,
    target: NodeKey,
    directed: bool,
    max_path_length: int | None,
) -> set[NodeKey]:
    if source == target:
        return {source}

    dist, dag = _bfs_shortest_parents(graph, source, directed=directed, target=target)
    hop_length = dist.get(target)
    if hop_length is None:
        if directed:
            undirected_dist, _undirected_dag = _bfs_shortest_parents(
                graph, source, directed=False, target=target
            )
            if target in undirected_dist:
                raise ValueError(
                    f"no directed path from {source} to {target}; "
                    f"pass directed=False to search undirected paths"
                )
        raise ValueError(f"no path from {source} to {target}")

    if max_path_length is not None and hop_length > max_path_length:
        raise ValueError(
            f"max_path_length limit exceeded while collecting shortest paths: {max_path_length}"
        )
    return _nodes_on_shortest_paths(dag, target)


def _sheet_bboxes_and_cells(
    keys: Iterable[NodeKey],
) -> tuple[dict[str, tuple[int, int, int, int]], dict[str, list[tuple[NodeKey, int, int]]]]:
    """Index cell coordinates and bounding boxes per worksheet."""
    bboxes: dict[str, list[int]] = {}
    cells_by_sheet: dict[str, list[tuple[NodeKey, int, int]]] = {}
    for key in keys:
        coords = parse_cell_key_coords(key)
        if coords is None:
            continue
        sheet, row, col = coords
        box = bboxes.get(sheet)
        if box is None:
            bboxes[sheet] = [row, col, row, col]
            cells_by_sheet[sheet] = [(key, row, col)]
        else:
            if row < box[0]:
                box[0] = row
            elif row > box[2]:
                box[2] = row
            if col < box[1]:
                box[1] = col
            elif col > box[3]:
                box[3] = col
            cells_by_sheet[sheet].append((key, row, col))
    return (
        {sheet: (b[0], b[1], b[2], b[3]) for sheet, b in bboxes.items()},
        cells_by_sheet,
    )


def _collect_path_nodes(
    graph: DependencyGraph,
    *,
    sources: Sequence[NodeKey],
    targets: Sequence[NodeKey],
    max_path_length: int | None,
    max_paths: int | None,
    include_endpoints: bool,
) -> set[NodeKey]:
    """Enumerate simple directed `source -> target` paths and collect their nodes.

    Caches filtered members once per distinct range (`range_members(R) ∩
    can_reach_target`) and iterates shared sequences lazily without caching
    expanded per-consumer neighbor lists. Note that unrestricted simple-path
    enumeration can still be exponential in the number of paths (bounded by
    `max_paths` and `max_path_length`) and is excluded from
    `O(V + D + H + M)` guarantees.
    """
    target_set = set(targets)
    can_reach_target = _reverse_reachable_nodes(graph, target_set)
    target_bboxes: dict[str, tuple[int, int, int, int]] | None = None
    target_cells_by_sheet: dict[str, list[tuple[NodeKey, int, int]]] = {}
    range_rect_cache: dict[RangeKey, ExcelRange] = {}
    relevant_range_cache: dict[RangeKey, tuple[NodeKey, ...]] = {}

    def _rect_for(rk: RangeKey) -> ExcelRange:
        rect = range_rect_cache.get(rk)
        if rect is None:
            rect = range_key_to_rect(rk)
            range_rect_cache[rk] = rect
        return rect

    def _relevant_range_members(rk: RangeKey) -> tuple[NodeKey, ...]:
        nonlocal target_bboxes, target_cells_by_sheet
        cached = relevant_range_cache.get(rk)
        if cached is not None:
            return cached
        if target_bboxes is None:
            target_bboxes, target_cells_by_sheet = _sheet_bboxes_and_cells(can_reach_target)
        rect = _rect_for(rk)
        bbox = target_bboxes.get(rect.sheet)
        if (
            bbox is None
            or rect.end_row < bbox[0]
            or rect.start_row > bbox[2]
            or rect.end_col < bbox[1]
            or rect.start_col > bbox[3]
        ):
            relevant_range_cache[rk] = ()
            return ()
        sheet_targets = target_cells_by_sheet[rect.sheet]
        rect_area = (rect.end_row - rect.start_row + 1) * (rect.end_col - rect.start_col + 1)
        if len(sheet_targets) <= rect_area:
            members = tuple(
                key
                for key, row, col in sheet_targets
                if rect.start_row <= row <= rect.end_row
                and rect.start_col <= col <= rect.end_col
                and key in graph
            )
        else:
            members = tuple(m for m in graph.range_members(rk) if m in can_reach_target)
        relevant_range_cache[rk] = members
        return members

    def _iter_relevant_deps(node: NodeKey) -> Iterator[NodeKey]:
        direct_seen: set[NodeKey] = set()
        for raw_dep in graph.get_direct_dependencies(node):
            dep = graph.resolve_endpoint(raw_dep)
            if dep is None or dep not in can_reach_target or dep in direct_seen:
                continue
            direct_seen.add(dep)
            yield dep

        range_deps = graph.get_range_dependencies(node)
        if not range_deps:
            return

        # Deduplicate overlapping range members lazily against earlier rectangles
        # so active DFS stack frames hold O(k_d + k_r) state rather than O(|R|).
        emitted_rects: list[ExcelRange] = []
        for rk in range_deps:
            members = _relevant_range_members(rk)
            if not members:
                continue
            rect = _rect_for(rk)
            overlapping_prev = [prev for prev in emitted_rects if _rects_overlap(rect, prev)]
            emitted_rects.append(rect)
            if not direct_seen and not overlapping_prev:
                yield from members
                continue
            for member in members:
                if direct_seen and member in direct_seen:
                    continue
                if overlapping_prev:
                    coords = parse_cell_key_coords(member)
                    if coords is not None and any(
                        _rect_contains(prev, coords) for prev in overlapping_prev
                    ):
                        continue
                yield member

    path_nodes: set[NodeKey] = set()
    path_count = 0

    def add_path_nodes(path: list[NodeKey]) -> None:
        nonlocal path_count
        path_count += 1
        if max_paths is not None and path_count > max_paths:
            raise ValueError(
                f"max_paths limit exceeded while collecting source->target paths: {max_paths}"
            )
        if include_endpoints:
            path_nodes.update(path)
            return
        if len(path) > 2:
            path_nodes.update(path[1:-1])

    def dfs(current: NodeKey, path: list[NodeKey], visited: set[NodeKey]) -> None:
        if current in target_set:
            add_path_nodes(path)

        for dep in _iter_relevant_deps(current):
            if dep in visited:
                continue

            next_depth = len(path)
            if max_path_length is not None and next_depth > max_path_length:
                raise ValueError(
                    f"max_path_length limit exceeded while collecting "
                    f"source->target paths: {max_path_length}"
                )

            visited.add(dep)
            path.append(dep)
            dfs(dep, path, visited)
            path.pop()
            visited.remove(dep)

    for source in sources:
        if source in can_reach_target:
            dfs(source, [source], {source})
    return path_nodes


def _reverse_reachable_nodes(graph: DependencyGraph, seeds: Iterable[NodeKey]) -> set[NodeKey]:
    seen: set[NodeKey] = set()
    visited_ranges: set[RangeKey] = set()
    q = deque(seeds)
    while q:
        node = q.popleft()
        if node in seen:
            continue
        seen.add(node)
        for dependent in graph.get_direct_dependents(node):
            resolved = graph.resolve_endpoint(dependent) or dependent
            if resolved not in seen:
                q.append(resolved)
        if node in graph:
            for rk in graph.ranges_containing(node):
                if rk in visited_ranges:
                    continue
                visited_ranges.add(rk)
                for dependent in graph.get_range_dependents(rk):
                    resolved = graph.resolve_endpoint(dependent) or dependent
                    if resolved not in seen:
                        q.append(resolved)
    return seen


def _induced_dependency_subgraph(
    graph: DependencyGraph, keep_keys: set[NodeKey]
) -> DependencyGraph:
    """Build the induced subgraph over `keep_keys`, preserving compact ranges.

    Stored direct edges are copied via `get_direct_edge_attrs` so overlapping
    range metadata never contaminates stored direct-edge attributes. A stored
    range edge `(u, R)` with `u in keep_keys` is preserved compactly (via
    `get_range_edge_attrs`) when `R` has at least two materialized members in
    `graph` and every materialized member of `R` is in `keep_keys`—unless `R`
    carries a guard and overlaps a later materialized guarded range in `graph`'s
    canonical range-merge order, in which case `R` is materialized in order so
    logical `Or(...)` guard structure stays bit-for-bit identical. On partial
    slices or single-member ranges, only the kept members `(u, m)` are
    materialized as direct edges.

    Snapshot semantics:
        The returned subgraph is a snapshot of the induced topology over
        `keep_keys`. Because every kept node was already materialized in
        `graph`, preserved range edges have the exact same materialized member
        set in `sub` as in `graph`. Callers should treat the returned slice as
        a snapshot—adding new nodes geometrically inside a preserved `RangeKey`
        afterward would add them to that range's logical members.
    """
    sub = DependencyGraph()
    if graph.sheet_order is not None:
        sub.sheet_order = list(graph.sheet_order)
    if graph.sheet_bounds is not None:
        sub.sheet_bounds = dict(graph.sheet_bounds)
    sub.lookup_index_context = graph.lookup_index_context
    if graph.leaf_classification is not None:
        sub.leaf_classification = dict(graph.leaf_classification)
    if graph.domains is not None:
        sub.domains = graph.domains
        sub.cell_type_env = graph.domains
        sub._domains_handle = graph._domains_handle
    elif graph.cell_type_env is not None and hasattr(graph.cell_type_env, "domain_for"):
        sub.cell_type_env = graph.cell_type_env
        sub.domains = getattr(graph, "domains", None)
        sub._domains_handle = graph._domains_handle
    elif graph.cell_type_env is not None:
        sub.cell_type_env = dict(graph.cell_type_env)
    if graph.data_validations is not None:
        from excel_grapher.core.cell_types import normalize_cell_type_env_key

        kept_addresses = {normalize_cell_type_env_key(key) for key in keep_keys}
        sub.data_validations = tuple(
            copy.deepcopy(item)
            for item in graph.data_validations
            if normalize_cell_type_env_key(item.address) in kept_addresses
        )

    kept_ordered = graph.keys(order="workbook", source=keep_keys)
    for key in kept_ordered:
        node = graph._get_internal_node(key)
        if node is None:
            continue
        sub.add_node(copy_node(node))

    keep_bboxes: dict[str, tuple[int, int, int, int]] | None = None
    range_slice_cache: dict[RangeKey, tuple[ExcelRange, bool, tuple[NodeKey, ...]]] = {}

    def _classify_range(rk: RangeKey) -> tuple[ExcelRange, bool, tuple[NodeKey, ...]]:
        nonlocal keep_bboxes
        cached = range_slice_cache.get(rk)
        if cached is not None:
            return cached
        if keep_bboxes is None:
            keep_bboxes, _ = _sheet_bboxes_and_cells(kept_ordered)
        rect = range_key_to_rect(rk)
        bbox = keep_bboxes.get(rect.sheet)
        if (
            bbox is None
            or rect.end_row < bbox[0]
            or rect.start_row > bbox[2]
            or rect.end_col < bbox[1]
            or rect.start_col > bbox[3]
        ):
            entry = (rect, False, ())
            range_slice_cache[rk] = entry
            return entry
        members = graph.range_members(rk)
        kept_members = tuple(m for m in members if m in keep_keys)
        preserve_compact = len(members) >= 2 and len(kept_members) == len(members)
        entry = (rect, preserve_compact, kept_members)
        range_slice_cache[rk] = entry
        return entry

    for from_key in kept_ordered:
        for to_key in graph.get_direct_dependencies(from_key):
            resolved = graph.resolve_endpoint(to_key)
            if to_key not in keep_keys and (resolved is None or resolved not in keep_keys):
                continue
            attrs = graph.get_direct_edge_attrs(from_key, to_key)
            edge_kwargs = {}
            if attrs.provenance is not None:
                edge_kwargs["provenance"] = attrs.provenance
            sub.add_edge(from_key, to_key, guard=attrs.guard, **edge_kwargs)

        range_deps = graph.get_range_dependencies(from_key)
        if not range_deps:
            continue

        # Follow the exact range iteration order used by `graph._matching_range_edge_meta`.
        if len(range_deps) <= 1:
            ordered_ranges: list[RangeKey] = list(range_deps)
        elif graph._staging:
            ordered_ranges = sorted(range_deps)
        else:
            ordered_ranges = list(graph._csr_range_dep_keys(from_key))

        active_ranges: list[tuple[RangeKey, ExcelRange, EdgeAttrs, bool, tuple[NodeKey, ...]]] = []
        for rk in ordered_ranges:
            rect, preserve_compact, kept_members = _classify_range(rk)
            if not kept_members:
                continue
            attrs = graph.get_range_edge_attrs(from_key, rk)
            active_ranges.append((rk, rect, attrs, preserve_compact, kept_members))

        if not active_ranges:
            continue

        # Reverse pass: if a guarded compact range overlaps any later guarded range
        # that will be materialized as direct edges (including transitively), demote
        # it to direct edges so direct-first OR-merging preserves exact guard order.
        demote = [False] * len(active_ranges)
        if len(active_ranges) > 1:
            demoted_guarded_rects: list[ExcelRange] = []
            for idx in range(len(active_ranges) - 1, -1, -1):
                _rk, rect, attrs, preserve_compact, _kept = active_ranges[idx]
                if attrs.guard is None:
                    continue
                if not preserve_compact:
                    demoted_guarded_rects.append(rect)
                elif any(_rects_overlap(rect, later) for later in demoted_guarded_rects):
                    demote[idx] = True
                    demoted_guarded_rects.append(rect)

        for idx, (rk, _rect, attrs, preserve_compact, kept_members) in enumerate(active_ranges):
            if preserve_compact and not demote[idx]:
                sub.add_range_edge(
                    from_key,
                    rk,
                    guard=attrs.guard,
                    provenance=attrs.provenance,
                )
            else:
                for member in kept_members:
                    sub.add_edge(
                        from_key,
                        member,
                        guard=attrs.guard,
                        provenance=attrs.provenance,
                    )

    sub.rebuild_adjacency()
    return sub
