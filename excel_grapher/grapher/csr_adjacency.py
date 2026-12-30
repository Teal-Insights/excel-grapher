"""Compact uint32 CSR+CSC adjacency for `DependencyGraph`.

Index space is the graph's current node set. CSR `col_idx[row_ptr[i]:row_ptr[i+1]]`
holds dependency row ids; CSC `row_idx[col_ptr[j]:col_ptr[j+1]]` holds dependent
row ids. There is no `values` array (unweighted).

Build streams one adjacency row at a time and derives CSC from CSR. Scratch is
`O(n)` uint32, not `O(nnz)` Python objects. Endpoints that are not graph nodes
are dropped.
"""

from __future__ import annotations

import array
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass

from excel_grapher.core.address_keys import RangeKey
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.node import NodeKey
from excel_grapher.grapher.range_index import range_key_to_rect

_UINT32_MAX = 0xFFFFFFFF
_ZERO = array.array("I", [0])


def uint32_zeros(length: int) -> array.array[int]:
    """Return a zero-filled uint32 array of `length` without a Python int list."""
    if length == 0:
        return array.array("I")
    return _ZERO * length


def require_uint32(value: int, *, what: str) -> None:
    """Raise `OverflowError` when `value` does not fit in uint32."""
    if value > _UINT32_MAX:
        raise OverflowError(f"{what} {value} exceeds uint32")


@dataclass(frozen=True, slots=True)
class CsrCscArrays:
    """Unweighted CSR + CSC arrays over a dense node-id space.

    Attributes:
        keys: Node key for each row/column id (`keys[i]`).
        index: `NodeKey` -> row id. Keys are the same objects as `keys`.
        row_ptr: CSR row pointers, length `n + 1`.
        col_idx: CSR dependency ids, length `nnz`.
        col_ptr: CSC column pointers, length `n + 1`.
        row_idx: CSC dependent ids, length `nnz`.
        dropped_endpoints: Neighbor keys that were not graph nodes.
    """

    keys: list[NodeKey]
    index: dict[NodeKey, int]
    row_ptr: array.array[int]
    col_idx: array.array[int]
    col_ptr: array.array[int]
    row_idx: array.array[int]
    dropped_endpoints: int

    @property
    def n(self) -> int:
        """Number of node rows (and columns)."""
        return len(self.keys)

    @property
    def nnz(self) -> int:
        """Number of stored in-graph arcs."""
        return len(self.col_idx)


@dataclass(frozen=True, slots=True)
class RangeCsrCscArrays:
    """Unweighted bipartite CSR + CSC arrays from cells (`0..N-1`) to ranges (`0..R-1`).

    When there are no stored range edges, all arrays and tables are empty so
    cell-only graphs pay zero per-node range-CSR overhead.
    """

    range_keys: list[RangeKey]
    range_rects: list[ExcelRange]
    range_index: dict[RangeKey, int]
    cell_range_ptr: array.array[int]
    cell_range_idx: array.array[int]
    range_dep_ptr: array.array[int]
    range_dep_idx: array.array[int]

    @property
    def range_count(self) -> int:
        """Number of distinct interned ranges."""
        return len(self.range_keys)

    @property
    def nnz(self) -> int:
        """Number of stored cell-to-range hyperedges."""
        return len(self.cell_range_idx)


def empty_range_csr_csc() -> RangeCsrCscArrays:
    """Return an empty `RangeCsrCscArrays` with zero allocated arrays."""
    return RangeCsrCscArrays(
        range_keys=[],
        range_rects=[],
        range_index={},
        cell_range_ptr=array.array("I"),
        cell_range_idx=array.array("I"),
        range_dep_ptr=array.array("I"),
        range_dep_idx=array.array("I"),
    )


def bipartite_csr_to_csc(
    row_ptr: array.array[int],
    col_idx: array.array[int],
    n_rows: int,
    n_cols: int,
) -> tuple[array.array[int], array.array[int]]:
    """Return `(col_ptr, row_idx)` for an `n_rows x n_cols` CSR matrix."""
    nnz = len(col_idx)
    col_deg = uint32_zeros(n_cols)
    for j in col_idx:
        col_deg[j] += 1
    col_ptr = uint32_zeros(n_cols + 1)
    for j in range(n_cols):
        col_ptr[j + 1] = col_ptr[j] + col_deg[j]
    row_idx = uint32_zeros(nnz)
    next_slot = col_ptr * 1
    for i in range(n_rows):
        for k in range(row_ptr[i], row_ptr[i + 1]):
            j = col_idx[k]
            slot = next_slot[j]
            row_idx[slot] = i
            next_slot[j] = slot + 1
    return col_ptr, row_idx


def csr_to_csc(
    row_ptr: array.array[int],
    col_idx: array.array[int],
    n: int,
) -> tuple[array.array[int], array.array[int]]:
    """Return `(col_ptr, row_idx)` for the transpose of CSR, using `O(n)` scratch."""
    return bipartite_csr_to_csc(row_ptr, col_idx, n, n)


def build_csr_csc(
    keys: Sequence[NodeKey],
    neighbors_for: Callable[[NodeKey], Iterable[NodeKey]],
    *,
    is_node: Callable[[NodeKey], bool] | None = None,
) -> CsrCscArrays:
    """Build CSR+CSC from a per-row neighbor iterator.

    Materializes one source row at a time. CSC is derived from CSR, so a reverse
    adjacency map is not required. `is_node` defaults to membership in `keys`.
    """
    n = len(keys)
    require_uint32(n, what="node count")
    key_list = list(keys)
    index = {key: i for i, key in enumerate(key_list)}
    in_graph = is_node if is_node is not None else index.__contains__

    degrees = uint32_zeros(n)
    dropped = 0
    nnz = 0
    for i, key in enumerate(key_list):
        count = 0
        for dep in neighbors_for(key):
            if in_graph(dep):
                count += 1
            else:
                dropped += 1
        degrees[i] = count
        nnz += count
    require_uint32(nnz, what="nnz")

    row_ptr = uint32_zeros(n + 1)
    for i in range(n):
        row_ptr[i + 1] = row_ptr[i] + degrees[i]

    col_idx = uint32_zeros(nnz)
    for i, key in enumerate(key_list):
        slot = row_ptr[i]
        for dep in neighbors_for(key):
            j = index.get(dep)
            if j is None:
                continue
            col_idx[slot] = j
            slot += 1

    col_ptr, row_idx = csr_to_csc(row_ptr, col_idx, n)
    return CsrCscArrays(
        keys=key_list,
        index=index,
        row_ptr=row_ptr,
        col_idx=col_idx,
        col_ptr=col_ptr,
        row_idx=row_idx,
        dropped_endpoints=dropped,
    )


def build_range_csr_csc(
    cell_keys: Sequence[NodeKey],
    range_neighbors_for: Callable[[NodeKey], Iterable[RangeKey]],
) -> RangeCsrCscArrays:
    """Build bipartite cell -> range CSR+CSC over `cell_keys` (`0..N-1`).

    Interns only ranges referenced by at least one cell in `cell_keys`. When
    there are no range edges, returns `empty_range_csr_csc()` with zero
    allocated pointer arrays.
    """
    n = len(cell_keys)
    require_uint32(n, what="node count")
    range_keys: list[RangeKey] = []
    range_index: dict[RangeKey, int] = {}
    degrees = uint32_zeros(n)
    nnz = 0

    for i, key in enumerate(cell_keys):
        count = 0
        for rk in range_neighbors_for(key):
            if rk not in range_index:
                range_index[rk] = len(range_keys)
                range_keys.append(rk)
            count += 1
        degrees[i] = count
        nnz += count

    if nnz == 0:
        return empty_range_csr_csc()

    r_count = len(range_keys)
    require_uint32(r_count, what="range count")
    require_uint32(nnz, what="range edge count")

    cell_range_ptr = uint32_zeros(n + 1)
    for i in range(n):
        cell_range_ptr[i + 1] = cell_range_ptr[i] + degrees[i]

    cell_range_idx = uint32_zeros(nnz)
    for i, key in enumerate(cell_keys):
        slot = cell_range_ptr[i]
        for rk in range_neighbors_for(key):
            cell_range_idx[slot] = range_index[rk]
            slot += 1

    range_rects = [range_key_to_rect(rk) for rk in range_keys]
    range_dep_ptr, range_dep_idx = bipartite_csr_to_csc(cell_range_ptr, cell_range_idx, n, r_count)
    return RangeCsrCscArrays(
        range_keys=range_keys,
        range_rects=range_rects,
        range_index=range_index,
        cell_range_ptr=cell_range_ptr,
        cell_range_idx=cell_range_idx,
        range_dep_ptr=range_dep_ptr,
        range_dep_idx=range_dep_idx,
    )
