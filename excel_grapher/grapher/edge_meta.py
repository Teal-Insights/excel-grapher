"""nnz-aligned intern-id sidecars for edge guards and provenance.

CSR `col_idx[k]` already stores the destination of forward arc `k`. These arrays
store intern ids in the same order: `0` means unset, any other value is an
index into the corresponding intern table.
"""

from __future__ import annotations

import array
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

from excel_grapher.core.address_keys import RangeKey
from excel_grapher.grapher.csr_adjacency import CsrCscArrays, RangeCsrCscArrays, uint32_zeros
from excel_grapher.grapher.dependency_provenance import EdgeProvenance
from excel_grapher.grapher.guard import GuardExpr, intern_guard
from excel_grapher.grapher.node import NodeKey

EdgeMetaLookup = Callable[[NodeKey, NodeKey], tuple[GuardExpr | None, EdgeProvenance | None]]
RangeEdgeMetaLookup = Callable[[NodeKey, RangeKey], tuple[GuardExpr | None, EdgeProvenance | None]]


def empty_intern_table() -> list[Any]:
    """Return a 1-based intern table whose index `0` slot is unused."""
    return [None]


@dataclass(frozen=True, slots=True)
class EdgeMetaArrays:
    """CSR-nnz intern-id arrays plus intern tables.

    Attributes:
        guard_id: Per-arc intern id; `0` means unguarded.
        prov_id: Per-arc intern id; `0` means no provenance.
        guard_exprs: Intern table; payload for id `i` is `guard_exprs[i]`.
        provenances: Intern table; payload for id `i` is `provenances[i]`.
    """

    guard_id: array.array[int]
    prov_id: array.array[int]
    guard_exprs: list[GuardExpr | None]
    provenances: list[EdgeProvenance | None]


@dataclass(frozen=True, slots=True)
class DirectAndRangeMetaArrays:
    """Shared intern tables plus direct and range nnz-parallel intern-id arrays."""

    guard_id: array.array[int]
    prov_id: array.array[int]
    range_guard_id: array.array[int]
    range_prov_id: array.array[int]
    guard_exprs: list[GuardExpr | None]
    provenances: list[EdgeProvenance | None]


def empty_edge_meta(nnz: int = 0) -> EdgeMetaArrays:
    """Return zero-filled intern-id arrays of length `nnz` and empty tables."""
    return EdgeMetaArrays(
        guard_id=uint32_zeros(nnz),
        prov_id=uint32_zeros(nnz),
        guard_exprs=empty_intern_table(),
        provenances=empty_intern_table(),
    )


def pack_edge_meta_ids(built: CsrCscArrays, lookup: EdgeMetaLookup) -> EdgeMetaArrays:
    """Fill nnz-parallel intern ids from `(src, dst) -> (guard, provenance)`.

    Guards are interned by `intern_guard` identity. Equal `EdgeProvenance`
    values share one intern id. Lookups that miss (including dangling
    endpoints dropped from `built`) leave id `0`.
    """
    nnz = built.nnz
    guard_id = uint32_zeros(nnz)
    prov_id = uint32_zeros(nnz)
    guard_exprs: list[GuardExpr | None] = empty_intern_table()
    provenances: list[EdgeProvenance | None] = empty_intern_table()
    guard_intern: dict[int, int] = {}
    prov_intern: dict[EdgeProvenance, int] = {}
    keys = built.keys
    col = built.col_idx
    row_ptr = built.row_ptr
    for i, src in enumerate(keys):
        for k in range(row_ptr[i], row_ptr[i + 1]):
            dst = keys[col[k]]
            guard, prov = lookup(src, dst)
            if guard is not None:
                interned = intern_guard(guard)
                gid = guard_intern.get(id(interned))
                if gid is None:
                    gid = len(guard_exprs)
                    guard_exprs.append(interned)
                    guard_intern[id(interned)] = gid
                guard_id[k] = gid
            if prov is not None:
                pid = prov_intern.get(prov)
                if pid is None:
                    pid = len(provenances)
                    provenances.append(prov)
                    prov_intern[prov] = pid
                prov_id[k] = pid
    return EdgeMetaArrays(
        guard_id=guard_id,
        prov_id=prov_id,
        guard_exprs=guard_exprs,
        provenances=provenances,
    )


def pack_direct_and_range_meta_ids(
    built: CsrCscArrays,
    lookup: EdgeMetaLookup,
    range_built: RangeCsrCscArrays,
    range_lookup: RangeEdgeMetaLookup,
) -> DirectAndRangeMetaArrays:
    """Pack direct and range edge metadata into shared guard/provenance tables."""
    direct = pack_edge_meta_ids(built, lookup)
    r_nnz = range_built.nnz
    if r_nnz == 0:
        return DirectAndRangeMetaArrays(
            guard_id=direct.guard_id,
            prov_id=direct.prov_id,
            range_guard_id=array.array("I"),
            range_prov_id=array.array("I"),
            guard_exprs=direct.guard_exprs,
            provenances=direct.provenances,
        )

    guard_exprs = direct.guard_exprs
    provenances = direct.provenances
    guard_intern: dict[int, int] = {
        id(expr): idx for idx, expr in enumerate(guard_exprs) if expr is not None
    }
    prov_intern: dict[EdgeProvenance, int] = {
        prov: idx for idx, prov in enumerate(provenances) if prov is not None
    }
    range_guard_id = uint32_zeros(r_nnz)
    range_prov_id = uint32_zeros(r_nnz)
    keys = built.keys
    range_keys = range_built.range_keys
    cell_range_ptr = range_built.cell_range_ptr
    cell_range_idx = range_built.cell_range_idx
    for i, src in enumerate(keys):
        for k in range(cell_range_ptr[i], cell_range_ptr[i + 1]):
            rk = range_keys[cell_range_idx[k]]
            guard, prov = range_lookup(src, rk)
            if guard is not None:
                interned = intern_guard(guard)
                gid = guard_intern.get(id(interned))
                if gid is None:
                    gid = len(guard_exprs)
                    guard_exprs.append(interned)
                    guard_intern[id(interned)] = gid
                range_guard_id[k] = gid
            if prov is not None:
                pid = prov_intern.get(prov)
                if pid is None:
                    pid = len(provenances)
                    provenances.append(prov)
                    prov_intern[prov] = pid
                range_prov_id[k] = pid

    return DirectAndRangeMetaArrays(
        guard_id=direct.guard_id,
        prov_id=direct.prov_id,
        range_guard_id=range_guard_id,
        range_prov_id=range_prov_id,
        guard_exprs=guard_exprs,
        provenances=provenances,
    )
