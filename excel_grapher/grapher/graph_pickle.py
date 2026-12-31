"""Low-peak pickle encoding for `DependencyGraph`.

CPython's unpickler memo retains every reconstructed object until `pickle.load`
returns. A single state-dict pickle would therefore peak near 2x final size:
indexed adjacency sets sit in the memo while live string-keyed maps are built
beside them.

This module writes a two-frame payload (nodes, then CSR+CSC arrays plus
nnz-aligned intern-id edge metadata). Each frame's unpickler is discarded
before the next frame is read, so peak stays close to final resident size. `DependencyGraph.__reduce_ex__` wraps a
gzip-compressed multipart blob so `pickle.loads` also stays near final size;
prefer `dump_graph` / `load_graph` for files (no outer bytes envelope).
"""

from __future__ import annotations

import array
import gzip
import io
import pickle
from pathlib import Path
from typing import Any, BinaryIO, cast

from excel_grapher.core.address_keys import RangeKey

from .csr_adjacency import (
    CsrCscArrays,
    RangeCsrCscArrays,
    build_csr_csc,
    build_range_csr_csc,
    empty_range_csr_csc,
)
from .dependency_provenance import EdgeProvenance
from .edge_meta import pack_direct_and_range_meta_ids, pack_edge_meta_ids
from .node import Node, NodeKey
from .range_index import range_key_to_rect

# Logical payload: magic + little-endian version + two pickle frames.
# v9 adds `edges_materialized` and `sheet_bounds` to Frame 1.
# v10 adds compact range-edge CSR+CSC arrays and range metadata to Frame 2.
# `dumps_graph_blob` gzip-compresses that payload for the pickle reduce path.
_GRAPH_BLOB_MAGIC = b"EGDG"
_GRAPH_BLOB_VERSION = 10
_GRAPH_BLOB_MIN_VERSION = 5
_GRAPH_BLOB_HEADER = _GRAPH_BLOB_MAGIC + _GRAPH_BLOB_VERSION.to_bytes(4, "little")
_GZIP_MAGIC = b"\x1f\x8b"


def dumps_graph_blob(graph: Any) -> bytes:
    """Serialize `graph` to a gzip-compressed multipart pickle blob."""
    buf = io.BytesIO()
    with gzip.GzipFile(fileobj=buf, mode="wb", compresslevel=1) as handle:
        binary = cast(BinaryIO, handle)
        binary.write(_GRAPH_BLOB_HEADER)
        _write_graph_frames(graph, binary)
    return buf.getvalue()


def loads_graph_blob(blob: bytes) -> Any:
    """Restore a graph from `dumps_graph_blob` / `__reduce_ex__` payload."""
    if blob.startswith(_GZIP_MAGIC):
        with gzip.GzipFile(fileobj=io.BytesIO(blob), mode="rb") as handle:
            binary = cast(BinaryIO, handle)
            graph = _load_header_and_frames(binary)
            if binary.read():
                raise TypeError(
                    "Unsupported or corrupted DependencyGraph pickle; rebuild the graph cache."
                )
            return graph
    buf = io.BytesIO(blob)
    graph = _load_header_and_frames(buf)
    if buf.read():
        raise TypeError("Unsupported or corrupted DependencyGraph pickle; rebuild the graph cache.")
    return graph


def dump_graph(
    graph: Any,
    path: str | Path,
    *,
    compress: bool | None = None,
) -> None:
    """Write `graph` to `path` using the low-peak multipart pickle format.

    Args:
        graph: Graph to serialize.
        path: Destination path. Parent directories are created as needed.
        compress: Gzip the file when True. When omitted, gzip is used if `path`
            ends with `.gz`.
    """
    dest = Path(path)
    use_gzip = dest.suffix == ".gz" if compress is None else compress
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_suffix(dest.suffix + ".tmp")
    opener = gzip.open if use_gzip else open
    with opener(tmp, "wb") as handle:
        binary = cast(BinaryIO, handle)
        binary.write(_GRAPH_BLOB_HEADER)
        _write_graph_frames(graph, binary)
    tmp.replace(dest)


def load_graph(path: str | Path) -> Any:
    """Load a graph from `dump_graph` output or a legacy `pickle` stream.

    Sniffs the `EGDG` multipart header first. If absent, falls back to
    `pickle.load` so older single-object pickles still open.

    `formula_shapes` and `preparsed_formulas` are omitted (`None`). Call
    `warm_formula_shapes` / `warm_preparsed_formulas` after load if you want
    those overlays. A live `FormulaEvaluator` does not refresh compiled
    shape helpers from a later rewarm; construct a new evaluator.
    """
    source = Path(path)
    with source.open("rb") as probe:
        is_gz = probe.read(len(_GZIP_MAGIC)) == _GZIP_MAGIC
    opener = gzip.open if is_gz else open
    with opener(source, "rb") as handle:
        binary = cast(BinaryIO, handle)
        header = binary.read(len(_GRAPH_BLOB_HEADER))
        if header.startswith(_GRAPH_BLOB_MAGIC):
            version = int.from_bytes(header[4:8], "little")
            _require_supported_version(version)
            graph = _read_graph_frames(binary, version=version)
            if binary.read():
                raise TypeError(
                    "Unsupported or corrupted DependencyGraph pickle; rebuild the graph cache."
                )
            return graph
        binary.seek(0)
        graph = pickle.load(binary)
        if is_gz:
            binary.read()
        return graph


def _require_supported_version(version: int) -> None:
    if version < _GRAPH_BLOB_MIN_VERSION or version > _GRAPH_BLOB_VERSION:
        raise TypeError("Unsupported or corrupted DependencyGraph pickle; rebuild the graph cache.")


def _load_header_and_frames(buf: BinaryIO) -> Any:
    header = buf.read(len(_GRAPH_BLOB_HEADER))
    if not header.startswith(_GRAPH_BLOB_MAGIC):
        raise TypeError("Unsupported or corrupted DependencyGraph pickle; rebuild the graph cache.")
    version = int.from_bytes(header[4:8], "little")
    _require_supported_version(version)
    return _read_graph_frames(buf, version=version)


def _csr_and_meta_payload(
    graph: Any,
) -> tuple[
    list[NodeKey],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    list[Any],
    list[Any],
    list[str],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
    array.array[int],
]:
    """Return compact direct + range CSR+CSC and shared metadata without mutating `graph`."""
    if not getattr(graph, "edges_materialized", True):
        return (
            list(graph._nodes),
            array.array("I"),
            array.array("I"),
            array.array("I"),
            array.array("I"),
            array.array("I"),
            array.array("I"),
            [],
            [],
            [],
            array.array("I"),
            array.array("I"),
            array.array("I"),
            array.array("I"),
            array.array("I"),
            array.array("I"),
        )
    if not graph._staging:
        return (
            list(graph._csr_keys),
            graph._row_ptr,
            graph._col_idx,
            graph._col_ptr,
            graph._row_idx,
            graph._guard_id,
            graph._prov_id,
            graph._guard_exprs[1:],
            graph._provenances[1:],
            [str(rk) for rk in graph._range_keys],
            graph._cell_range_ptr,
            graph._cell_range_idx,
            graph._range_dep_ptr,
            graph._range_dep_idx,
            graph._range_guard_id,
            graph._range_prov_id,
        )

    empty: tuple[NodeKey, ...] = ()
    empty_ranges: tuple[RangeKey, ...] = ()
    edges = graph._edges
    node_tuple = tuple(graph._nodes)
    built = build_csr_csc(
        node_tuple,
        lambda key: edges.get(key, empty),
        is_node=graph._nodes.__contains__,
    )
    guards = graph._guards
    provenance = graph._edge_provenance
    range_edges = graph._range_edges
    if range_edges:
        range_built: RangeCsrCscArrays = build_range_csr_csc(
            node_tuple,
            lambda key: range_edges.get(key, empty_ranges),
        )
        rguards = graph._range_guards
        rprov = graph._range_provenance
        meta = pack_direct_and_range_meta_ids(
            built,
            lambda src, dst: (guards.get((src, dst)), provenance.get((src, dst))),
            range_built,
            lambda src, rk: (rguards.get((src, rk)), rprov.get((src, rk))),
        )
        return (
            built.keys,
            built.row_ptr,
            built.col_idx,
            built.col_ptr,
            built.row_idx,
            meta.guard_id,
            meta.prov_id,
            meta.guard_exprs[1:],
            meta.provenances[1:],
            [str(rk) for rk in range_built.range_keys],
            range_built.cell_range_ptr,
            range_built.cell_range_idx,
            range_built.range_dep_ptr,
            range_built.range_dep_idx,
            meta.range_guard_id,
            meta.range_prov_id,
        )

    empty_r = empty_range_csr_csc()
    direct_meta = pack_edge_meta_ids(
        built, lambda src, dst: (guards.get((src, dst)), provenance.get((src, dst)))
    )
    return (
        built.keys,
        built.row_ptr,
        built.col_idx,
        built.col_ptr,
        built.row_idx,
        direct_meta.guard_id,
        direct_meta.prov_id,
        direct_meta.guard_exprs[1:],
        direct_meta.provenances[1:],
        [],
        empty_r.cell_range_ptr,
        empty_r.cell_range_idx,
        empty_r.range_dep_ptr,
        empty_r.range_dep_idx,
        array.array("I"),
        array.array("I"),
    )


def _domains_handle_payload(graph: Any) -> dict[str, str] | None:
    handle = getattr(graph, "_domains_handle", None) or getattr(
        getattr(graph, "domains", None), "handle", None
    )
    to_dict = getattr(handle, "to_dict", None)
    if callable(to_dict):
        payload = to_dict()
        if isinstance(payload, dict):
            return {str(key): str(value) for key, value in payload.items()}
    if isinstance(handle, dict):
        return {str(key): str(value) for key, value in handle.items()}
    return None


def _write_graph_frames(graph: Any, buf: BinaryIO) -> None:
    from .graph import _collect_graph_keys

    keys_sorted = _collect_graph_keys(graph)
    (
        csr_keys,
        row_ptr,
        col_idx,
        col_ptr,
        row_idx,
        guard_id,
        prov_id,
        guard_exprs,
        provenances,
        range_keys,
        cell_range_ptr,
        cell_range_idx,
        range_dep_ptr,
        range_dep_idx,
        range_guard_id,
        range_prov_id,
    ) = _csr_and_meta_payload(graph)
    node_keys = csr_keys
    nodes = [graph._nodes[k] for k in node_keys]

    # Frame 1: nodes + graph-level metadata (no adjacency; runtime `_hooks` omitted).
    pickle.dump(
        {
            "keys": keys_sorted,
            "node_keys": node_keys,
            "nodes": nodes,
            "leaf_classification": graph.leaf_classification,
            "sheet_order": list(graph.sheet_order) if graph.sheet_order is not None else None,
            "sheet_bounds": dict(graph.sheet_bounds) if graph.sheet_bounds is not None else None,
            "named_ranges": dict(graph.named_ranges) if graph.named_ranges else None,
            "named_range_ranges": (
                dict(graph.named_range_ranges) if graph.named_range_ranges else None
            ),
            "extracted_keys": (
                sorted(graph.extracted_keys) if graph.extracted_keys is not None else None
            ),
            "data_validations": (
                tuple(graph.data_validations) if graph.data_validations is not None else None
            ),
            "edges_materialized": bool(getattr(graph, "edges_materialized", True)),
            "domains_handle": _domains_handle_payload(graph),
        },
        buf,
        protocol=pickle.HIGHEST_PROTOCOL,
    )

    pickle.dump(
        {
            "row_ptr": row_ptr,
            "col_idx": col_idx,
            "col_ptr": col_ptr,
            "row_idx": row_idx,
            "guard_id": guard_id,
            "prov_id": prov_id,
            "guard_exprs": guard_exprs,
            "provenances": provenances,
            "range_keys": range_keys,
            "cell_range_ptr": cell_range_ptr,
            "cell_range_idx": cell_range_idx,
            "range_dep_ptr": range_dep_ptr,
            "range_dep_idx": range_dep_idx,
            "range_guard_id": range_guard_id,
            "range_prov_id": range_prov_id,
        },
        buf,
        protocol=pickle.HIGHEST_PROTOCOL,
    )


def _read_graph_frames(buf: BinaryIO, *, version: int) -> Any:
    from .graph import DependencyGraph, _intern_guard_cell_refs

    part1 = pickle.load(buf)
    keys: list[str] = part1["keys"]
    node_keys: list[str] = part1["node_keys"]
    nodes: list[Node] = part1["nodes"]
    key_index = {s: i for i, s in enumerate(keys)}

    graph = DependencyGraph.__new__(DependencyGraph)
    interned_nodes = {keys[key_index[k]]: n for k, n in zip(node_keys, nodes, strict=True)}
    graph._nodes = interned_nodes
    graph._hooks = []
    lc = part1["leaf_classification"]
    if lc:
        graph.leaf_classification = {keys[key_index[k]]: v for k, v in lc.items()}
    else:
        graph.leaf_classification = None
    sheet_order = part1.get("sheet_order")
    graph.sheet_order = list(sheet_order) if sheet_order else None
    sheet_bounds = part1.get("sheet_bounds")
    graph.sheet_bounds = (
        {str(k): (int(v[0]), int(v[1])) for k, v in sheet_bounds.items()}
        if sheet_bounds is not None
        else None
    )
    nr = part1.get("named_ranges")
    graph.named_ranges = dict(nr) if nr else None
    nrr = part1.get("named_range_ranges")
    graph.named_range_ranges = dict(nrr) if nrr else None
    raw_extracted = part1.get("extracted_keys")
    if raw_extracted is not None:
        graph.extracted_keys = frozenset(
            keys[key_index[k]] if k in key_index else k for k in raw_extracted
        )
    else:
        graph.extracted_keys = None
    stored_validations = part1.get("data_validations")
    if version < 8:
        if stored_validations is None or (
            len(stored_validations) == 0 and not part1.get("validations_extracted", False)
        ):
            graph.data_validations = None
        else:
            graph.data_validations = tuple(stored_validations)
    else:
        graph.data_validations = (
            tuple(stored_validations) if stored_validations is not None else None
        )
    graph.edges_materialized = bool(part1.get("edges_materialized", True))
    graph.lookup_index_context = None
    graph.preparsed_formulas = None
    graph.formula_shapes = None
    graph.cell_type_env = None
    graph.domains = None
    graph._domains_handle = None
    graph._value_generation = 0
    domains_handle = part1.get("domains_handle")
    graph._edges = {}
    graph._reverse_edges = {}
    graph._range_edges = {}
    graph._range_reverse_edges = {}
    graph._staging = True
    graph._csr_keys = []
    graph._node_index = {}
    graph._row_ptr = array.array("I")
    graph._col_idx = array.array("I")
    graph._col_ptr = array.array("I")
    graph._row_idx = array.array("I")
    graph._range_keys = []
    graph._range_rects = []
    graph._range_index = {}
    graph._cell_range_ptr = array.array("I")
    graph._cell_range_idx = array.array("I")
    graph._range_dep_ptr = array.array("I")
    graph._range_dep_idx = array.array("I")
    graph._guard_id = array.array("I")
    graph._prov_id = array.array("I")
    graph._range_guard_id = array.array("I")
    graph._range_prov_id = array.array("I")
    graph._guard_exprs = [None]
    graph._provenances = [None]
    graph._guards = {}
    graph._edge_provenance = {}
    graph._range_guards = {}
    graph._range_provenance = {}
    graph._spatial_index = None
    del part1, nodes

    part2 = pickle.load(buf)
    if not graph.edges_materialized:
        del part2
        _hydrate_domains(graph, domains_handle)
        return graph
    if version >= 7:
        csr_keys = [keys[key_index[k]] for k in node_keys]
        graph._csr_keys = csr_keys
        graph._node_index = {k: i for i, k in enumerate(csr_keys)}
        graph._row_ptr = part2["row_ptr"]
        graph._col_idx = part2["col_idx"]
        graph._col_ptr = part2["col_ptr"]
        graph._row_idx = part2["row_idx"]
        graph._guard_id = part2["guard_id"]
        graph._prov_id = part2["prov_id"]
        graph._guard_exprs = [None]
        for expr in part2["guard_exprs"]:
            graph._guard_exprs.append(_intern_guard_cell_refs(expr, keys, key_index=key_index))
        graph._provenances = [None]
        for prov in part2["provenances"]:
            graph._provenances.append(cast(EdgeProvenance, prov))
        if version >= 10:
            raw_range_keys = part2.get("range_keys") or []
            if raw_range_keys:
                rkeys = [RangeKey(s) for s in raw_range_keys]
                graph._range_keys = rkeys
                graph._range_rects = [range_key_to_rect(rk) for rk in rkeys]
                graph._range_index = {rk: i for i, rk in enumerate(rkeys)}
                graph._cell_range_ptr = part2["cell_range_ptr"]
                graph._cell_range_idx = part2["cell_range_idx"]
                graph._range_dep_ptr = part2["range_dep_ptr"]
                graph._range_dep_idx = part2["range_dep_idx"]
                graph._range_guard_id = part2["range_guard_id"]
                graph._range_prov_id = part2["range_prov_id"]
        graph._staging = False
        del part2
        _hydrate_domains(graph, domains_handle)
        return graph

    graph._guards = {
        (keys[a], keys[b]): _intern_guard_cell_refs(g, keys, key_index=key_index)
        for a, b, g in part2["_guards"]
    }
    graph._edge_provenance = {
        (keys[a], keys[b]): cast(EdgeProvenance, p) for a, b, p in part2["_edge_provenance"]
    }
    if version >= 6:
        csr_keys = [keys[key_index[k]] for k in node_keys]
        graph._csr_keys = csr_keys
        graph._node_index = {k: i for i, k in enumerate(csr_keys)}
        graph._row_ptr = part2["row_ptr"]
        graph._col_idx = part2["col_idx"]
        graph._col_ptr = part2["col_ptr"]
        graph._row_idx = part2["row_idx"]
        graph._staging = False
        del part2
        _compact_loaded_edge_maps(graph)
        _hydrate_domains(graph, domains_handle)
        return graph

    edge_src: array.array[int] = part2["edge_src"]
    edge_dst: array.array[int] = part2["edge_dst"]
    for s, d in zip(edge_src, edge_dst, strict=True):
        src = keys[s]
        dst = keys[d]
        graph._edges.setdefault(src, set()).add(dst)
        graph._reverse_edges.setdefault(dst, set()).add(src)
    del part2, edge_src, edge_dst
    graph.rebuild_adjacency()
    _hydrate_domains(graph, domains_handle)
    return graph


def _hydrate_domains(graph: Any, payload: object) -> None:
    if not isinstance(payload, dict):
        return
    from excel_grapher.series_bindings.domains import SeriesDomainHandle, SeriesDomainIndex

    handle = SeriesDomainHandle.from_dict({str(key): value for key, value in payload.items()})
    graph._domains_handle = handle
    index = SeriesDomainIndex.from_handle(handle, graph=graph)
    if index is None:
        return
    graph.domains = index
    graph.cell_type_env = index


def _compact_loaded_edge_maps(graph: Any) -> None:
    """Pack v6 EdgeKey maps onto CSR intern-id arrays and drop the maps."""
    built = CsrCscArrays(
        keys=graph._csr_keys,
        index=graph._node_index,
        row_ptr=graph._row_ptr,
        col_idx=graph._col_idx,
        col_ptr=graph._col_ptr,
        row_idx=graph._row_idx,
        dropped_endpoints=0,
    )
    guards = graph._guards
    provenance = graph._edge_provenance
    graph._install_edge_meta(
        pack_edge_meta_ids(
            built, lambda src, dst: (guards.get((src, dst)), provenance.get((src, dst)))
        )
    )
