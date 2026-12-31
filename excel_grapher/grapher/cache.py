"""Layer 2 disk caching and invalidation policy for `DependencyGraph`.

Caching answers: "is this cached file still valid for *this* workbook, targets,
and extraction configuration?" For standalone serialization without invalidation
metadata, see `excel_grapher.grapher.serialization` (`DependencyGraph.to_dict`,
`DependencyGraph.from_dict`, `dump_graph`, `load_graph`).

Both `"json"` (default, portable/inspectable) and `"pickle"` (fast local path
with an `EGDC` header + Frame 0 metadata checked before unpickling graph frames)
cache files are supported, optionally gzip-compressed.
"""

from __future__ import annotations

import gzip
import hashlib
import importlib.metadata
import json
import pickle
import struct
import zlib
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from enum import Enum, StrEnum
from pathlib import Path
from typing import Any, BinaryIO, cast

from .graph import DependencyGraph
from .graph_pickle import (
    _GRAPH_BLOB_VERSION,
    _GZIP_MAGIC,
    _read_graph_frames,
    _require_supported_version,
    _write_graph_frames,
)
from .serialization import (
    GRAPH_SCHEMA_VERSION,
    GraphFormat,
    _edge_provenance_from_json,
    _edge_provenance_to_json,
    _guard_from_json,
    _guard_to_json,
    _infer_format_from_path,
    _is_gzip_file,
    _read_json_file,
    _validate_format,
    _write_json_file,
    dependency_graph_from_json,
    dependency_graph_to_json,
    graph_from_dict,
    graph_to_dict,
)

GRAPH_CACHE_SCHEMA_VERSION = GRAPH_SCHEMA_VERSION

_CACHE_PICKLE_MAGIC = b"EGDC"
_CACHE_PICKLE_VERSION = 1
_CACHE_PICKLE_HEADER_LEN = 12


def _package_version() -> str:
    try:
        return importlib.metadata.version("excel-grapher")
    except importlib.metadata.PackageNotFoundError:  # pragma: no cover
        return "unknown"


def sha256_file(path: Path) -> str:
    """Return the hex SHA-256 digest of the file at `path`."""
    with path.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def sha256_lines(lines: Sequence[str]) -> str:
    """Return the hex SHA-256 digest of newline-delimited strings."""
    h = hashlib.sha256()
    for line in lines:
        h.update(line.encode("utf-8"))
        h.update(b"\n")
    return h.hexdigest()


@dataclass(frozen=True, slots=True)
class WorkbookFingerprint:
    """On-disk identity of an Excel workbook file used for strict cache validation."""

    path: str
    sha256: str
    size: int
    mtime_ns: int

    @classmethod
    def from_path(cls, workbook_path: str | Path) -> WorkbookFingerprint:
        """Compute a fingerprint from an existing workbook file on disk."""
        resolved = Path(workbook_path).resolve()
        st = resolved.stat()
        return cls(
            path=str(resolved),
            sha256=sha256_file(resolved),
            size=int(st.st_size),
            mtime_ns=int(st.st_mtime_ns),
        )

    def to_dict(self) -> dict[str, Any]:
        """Serialize this fingerprint to a JSON-compatible dict."""
        return {
            "path": self.path,
            "sha256": self.sha256,
            "size": self.size,
            "mtime_ns": self.mtime_ns,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> WorkbookFingerprint:
        """Deserialize a `WorkbookFingerprint` from a mapping."""
        if not isinstance(data, Mapping):
            raise TypeError("workbook fingerprint must be a mapping")
        path = data.get("path")
        sha256 = data.get("sha256")
        size = data.get("size")
        mtime_ns = data.get("mtime_ns")
        if not isinstance(path, str) or not isinstance(sha256, str):
            raise TypeError("workbook fingerprint path and sha256 must be strings")
        if (
            not isinstance(size, int)
            or isinstance(size, bool)
            or not isinstance(mtime_ns, int)
            or isinstance(mtime_ns, bool)
        ):
            raise TypeError("workbook fingerprint size and mtime_ns must be ints")
        return cls(path=path, sha256=sha256, size=size, mtime_ns=mtime_ns)


def _normalize_param_value(value: Any) -> Any:
    """Normalize an extraction parameter value into a deterministic JSON-compatible form."""
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, Enum):
        return _normalize_param_value(value.value)
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, Mapping):
        return {
            str(k): _normalize_param_value(v)
            for k, v in sorted(value.items(), key=lambda item: str(item[0]))
        }
    if isinstance(value, (list, tuple)):
        return [_normalize_param_value(item) for item in value]
    if isinstance(value, (set, frozenset)):
        normalized = [_normalize_param_value(item) for item in value]
        normalized.sort(key=lambda item: json.dumps(item, sort_keys=True, ensure_ascii=False))
        return normalized
    raise TypeError(f"Unsupported extraction_params value type: {type(value)!r}")


def _normalize_extraction_params(params: Mapping[str, Any]) -> dict[str, Any]:
    return {
        str(k): _normalize_param_value(v)
        for k, v in sorted(params.items(), key=lambda item: str(item[0]))
    }


@dataclass(frozen=True, slots=True)
class GraphCacheKey:
    """Expected provenance and invalidation key for a cached `DependencyGraph`.

    When `workbook` is populated (via `GraphCacheKey.from_workbook`), cache
    validation checks the workbook's path, size, mtime, and SHA-256 digest.
    When `workbook` is `None` (via `GraphCacheKey.portable`), workbook file
    checks are skipped so caches built on one machine can be loaded on another
    without the original `.xlsx` file.
    """

    targets_sha256: str
    extraction_params: dict[str, Any] = field(default_factory=dict)
    workbook: WorkbookFingerprint | None = None
    schema_version: int = GRAPH_CACHE_SCHEMA_VERSION
    excel_grapher_version: str = field(default_factory=_package_version)

    def __post_init__(self) -> None:
        object.__setattr__(
            self,
            "extraction_params",
            _normalize_extraction_params(self.extraction_params),
        )

    @property
    def is_portable(self) -> bool:
        """Return True when this key has no workbook fingerprint."""
        return self.workbook is None

    @classmethod
    def from_workbook(
        cls,
        workbook_path: str | Path,
        targets: Sequence[str],
        *,
        extraction_params: Mapping[str, Any] | None = None,
        schema_version: int = GRAPH_CACHE_SCHEMA_VERSION,
        excel_grapher_version: str | None = None,
    ) -> GraphCacheKey:
        """Build a strict cache key bound to `workbook_path` on disk."""
        return cls(
            targets_sha256=sha256_lines(targets),
            extraction_params=dict(extraction_params or {}),
            workbook=WorkbookFingerprint.from_path(workbook_path),
            schema_version=schema_version,
            excel_grapher_version=excel_grapher_version or _package_version(),
        )

    @classmethod
    def portable(
        cls,
        targets: Sequence[str],
        *,
        extraction_params: Mapping[str, Any] | None = None,
        schema_version: int = GRAPH_CACHE_SCHEMA_VERSION,
        excel_grapher_version: str | None = None,
    ) -> GraphCacheKey:
        """Build a portable cache key without requiring access to the workbook file."""
        return cls(
            targets_sha256=sha256_lines(targets),
            extraction_params=dict(extraction_params or {}),
            workbook=None,
            schema_version=schema_version,
            excel_grapher_version=excel_grapher_version or _package_version(),
        )

    def to_dict(self) -> dict[str, Any]:
        """Serialize this key to a JSON-compatible dict."""
        return {
            "schema_version": self.schema_version,
            "excel_grapher_version": self.excel_grapher_version,
            "targets_sha256": self.targets_sha256,
            "extraction_params": dict(self.extraction_params),
            "workbook": self.workbook.to_dict() if self.workbook is not None else None,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> GraphCacheKey:
        """Deserialize a `GraphCacheKey` from a mapping."""
        if not isinstance(data, Mapping):
            raise TypeError("cache key metadata must be a mapping")
        schema_version = data.get("schema_version")
        if not isinstance(schema_version, int) or isinstance(schema_version, bool):
            raise TypeError("cache meta schema_version must be an int")
        excel_grapher_version = data.get("excel_grapher_version")
        targets_sha256 = data.get("targets_sha256")
        if not isinstance(excel_grapher_version, str) or not isinstance(targets_sha256, str):
            raise TypeError("cache meta excel_grapher_version and targets_sha256 must be strings")
        extraction_params = data.get("extraction_params")
        if not isinstance(extraction_params, Mapping):
            raise TypeError("cache meta extraction_params must be a mapping")
        raw_workbook = data.get("workbook")
        workbook = None if raw_workbook is None else WorkbookFingerprint.from_dict(raw_workbook)
        return cls(
            targets_sha256=targets_sha256,
            extraction_params=dict(extraction_params),
            workbook=workbook,
            schema_version=schema_version,
            excel_grapher_version=excel_grapher_version,
        )

    def mismatch_reason(self, stored: GraphCacheKey) -> str | None:
        """Return a human-readable staleness reason if `stored` does not satisfy `self`."""
        if stored.schema_version != self.schema_version:
            return (
                f"schema_version mismatch "
                f"(stored={stored.schema_version}, expected={self.schema_version})"
            )
        if stored.excel_grapher_version != self.excel_grapher_version:
            return (
                f"excel_grapher_version mismatch "
                f"(stored={stored.excel_grapher_version!r}, expected={self.excel_grapher_version!r})"
            )
        if stored.targets_sha256 != self.targets_sha256:
            return "targets_sha256 mismatch"
        if stored.extraction_params != self.extraction_params:
            return "extraction_params mismatch"
        if self.workbook is not None:
            if stored.workbook is None:
                return "stored cache has no workbook fingerprint"
            if stored.workbook.path != self.workbook.path:
                return "workbook path mismatch"
            if stored.workbook.sha256 != self.workbook.sha256:
                return "workbook sha256 mismatch"
            if stored.workbook.size != self.workbook.size:
                return "workbook size mismatch"
            if stored.workbook.mtime_ns != self.workbook.mtime_ns:
                return "workbook mtime_ns mismatch"
        return None


class GraphCacheStatus(StrEnum):
    """Outcome classification returned by `load_graph_cache`."""

    HIT = "hit"
    MISSING = "missing"
    STALE = "stale"
    CORRUPT = "corrupt"


@dataclass(frozen=True, slots=True)
class GraphCacheLoadResult:
    """Structured outcome of attempting to load a cached `DependencyGraph`."""

    status: GraphCacheStatus
    graph: DependencyGraph | None = None
    reason: str | None = None
    stored_key: GraphCacheKey | None = None

    @property
    def hit(self) -> bool:
        """Return True when the cache matched and produced a graph."""
        return self.status is GraphCacheStatus.HIT and self.graph is not None


def _sniff_cache_format(path: Path) -> GraphFormat | None:
    opener = gzip.open if _is_gzip_file(path) else open
    with opener(path, "rb") as f:
        head = f.read(64)
    if head.startswith(_CACHE_PICKLE_MAGIC):
        return "pickle"
    if head.lstrip().startswith(b"{"):
        return "json"
    return None


def _write_pickle_cache(
    path: Path, graph: DependencyGraph, key: GraphCacheKey, *, compress: bool
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    header = (
        _CACHE_PICKLE_MAGIC
        + _CACHE_PICKLE_VERSION.to_bytes(4, "little")
        + _GRAPH_BLOB_VERSION.to_bytes(4, "little")
    )
    opener = gzip.open if compress else open
    with opener(tmp, "wb") as handle:
        binary = cast(BinaryIO, handle)
        binary.write(header)
        pickle.dump(key.to_dict(), binary, protocol=pickle.HIGHEST_PROTOCOL)
        _write_graph_frames(graph, binary)
    tmp.replace(path)


def _load_pickle_cache(path: Path, expected: GraphCacheKey) -> GraphCacheLoadResult:
    is_gz = _is_gzip_file(path)
    opener = gzip.open if is_gz else open
    with opener(path, "rb") as handle:
        binary = cast(BinaryIO, handle)
        header = binary.read(_CACHE_PICKLE_HEADER_LEN)
        if len(header) != _CACHE_PICKLE_HEADER_LEN or not header.startswith(_CACHE_PICKLE_MAGIC):
            return GraphCacheLoadResult(
                status=GraphCacheStatus.CORRUPT,
                reason="invalid pickle cache header",
            )
        cache_version = int.from_bytes(header[4:8], "little")
        if cache_version != _CACHE_PICKLE_VERSION:
            return GraphCacheLoadResult(
                status=GraphCacheStatus.STALE,
                reason=(
                    f"pickle cache envelope version mismatch "
                    f"(stored={cache_version}, expected={_CACHE_PICKLE_VERSION})"
                ),
            )
        graph_version = int.from_bytes(header[8:12], "little")
        _require_supported_version(graph_version)

        # Frame 0: metadata only. Check staleness before unpickling graph frames.
        raw_meta = pickle.load(binary)
        stored_key = GraphCacheKey.from_dict(raw_meta)
        reason = expected.mismatch_reason(stored_key)
        if reason is not None:
            return GraphCacheLoadResult(
                status=GraphCacheStatus.STALE,
                reason=reason,
                stored_key=stored_key,
            )

        graph = cast(DependencyGraph, _read_graph_frames(binary, version=graph_version))
        # Read through EOF so gzip verifies its CRC32/ISIZE trailer before accepting HIT.
        if binary.read():
            return GraphCacheLoadResult(
                status=GraphCacheStatus.CORRUPT,
                reason="unexpected trailing bytes in pickle cache",
            )
        return GraphCacheLoadResult(
            status=GraphCacheStatus.HIT,
            graph=graph,
            stored_key=stored_key,
        )


def _load_json_cache(path: Path, expected: GraphCacheKey) -> GraphCacheLoadResult:
    payload = _read_json_file(path)
    if not isinstance(payload, dict):
        return GraphCacheLoadResult(
            status=GraphCacheStatus.CORRUPT,
            reason="cache root must be a JSON object",
        )
    meta = payload.get("meta")
    graph_payload = payload.get("graph")
    if not isinstance(meta, dict) or not isinstance(graph_payload, dict):
        return GraphCacheLoadResult(
            status=GraphCacheStatus.CORRUPT,
            reason="cache envelope must contain 'meta' and 'graph' objects",
        )
    stored_key = GraphCacheKey.from_dict(cast(dict[str, Any], meta))
    reason = expected.mismatch_reason(stored_key)
    if reason is not None:
        return GraphCacheLoadResult(
            status=GraphCacheStatus.STALE,
            reason=reason,
            stored_key=stored_key,
        )
    graph = graph_from_dict(cast(dict[str, Any], graph_payload))
    return GraphCacheLoadResult(
        status=GraphCacheStatus.HIT,
        graph=graph,
        stored_key=stored_key,
    )


def save_graph_cache(
    path: str | Path,
    graph: DependencyGraph,
    key: GraphCacheKey,
    *,
    format: GraphFormat | None = None,
    compress: bool | None = None,
) -> None:
    """Write `graph` together with cache provenance `key` to `path`.

    Args:
        path: Destination cache file path.
        graph: Graph to cache.
        key: Provenance and invalidation key to store alongside `graph`.
        format: Cache file format (`"json"` or `"pickle"`). When omitted,
            `.pkl` / `.pickle` (before optional `.gz`) selects `"pickle"` and
            all other extensions default to `"json"`.
        compress: Gzip the output when True. When omitted, gzip is used if
            `path` ends with `.gz`.
    """
    dest = Path(path)
    resolved_format = (
        _infer_format_from_path(dest, default="json")
        if format is None
        else _validate_format(format)
    )
    use_gzip = dest.suffix.lower() == ".gz" if compress is None else compress
    if resolved_format == "pickle":
        _write_pickle_cache(dest, graph, key, compress=use_gzip)
        return
    envelope = {"meta": key.to_dict(), "graph": graph_to_dict(graph)}
    _write_json_file(dest, envelope, compress=use_gzip)


def load_graph_cache(
    path: str | Path,
    *,
    expected: GraphCacheKey,
    format: GraphFormat | None = None,
) -> GraphCacheLoadResult:
    """Load a cached `DependencyGraph` and report a structured outcome.

    Args:
        path: Cache file path.
        expected: Expected `GraphCacheKey` (strict or portable).
        format: Explicit cache format (`"json"` or `"pickle"`), or `None` to
            auto-detect from file content.

    Returns:
        A `GraphCacheLoadResult` with status `HIT`, `MISSING`, `STALE`, or
        `CORRUPT`, plus a diagnostic `reason` on non-hits.
    """
    source = Path(path)
    if not source.is_file():
        return GraphCacheLoadResult(
            status=GraphCacheStatus.MISSING,
            reason=f"cache file does not exist: {source}",
        )
    try:
        resolved_format = (
            _sniff_cache_format(source) if format is None else _validate_format(format)
        )
        if resolved_format is None:
            return GraphCacheLoadResult(
                status=GraphCacheStatus.CORRUPT,
                reason="unrecognized graph cache header",
            )
        if resolved_format == "pickle":
            return _load_pickle_cache(source, expected)
        return _load_json_cache(source, expected)
    except (
        OSError,
        EOFError,
        zlib.error,
        UnicodeDecodeError,
        json.JSONDecodeError,
        pickle.UnpicklingError,
        ImportError,
        struct.error,
        AttributeError,
        KeyError,
        TypeError,
        ValueError,
    ) as exc:
        return GraphCacheLoadResult(
            status=GraphCacheStatus.CORRUPT,
            reason=str(exc),
        )


def get_or_build_graph_cache(
    path: str | Path,
    *,
    key: GraphCacheKey,
    build: Callable[[], DependencyGraph],
    format: GraphFormat | None = None,
    compress: bool | None = None,
) -> DependencyGraph:
    """Return a valid cached graph for `key`, or build, cache, and return a new one.

    Args:
        path: Cache file path.
        key: Expected cache key (used both to validate and to save on miss).
        build: Zero-argument callable producing the `DependencyGraph` on miss.
        format: Optional explicit cache format (`"json"` or `"pickle"`).
        compress: Optional explicit gzip toggle.
    """
    result = load_graph_cache(path, expected=key, format=format)
    if result.hit and result.graph is not None:
        return result.graph
    graph = build()
    save_graph_cache(path, graph, key, format=format, compress=compress)
    return graph


__all__ = [
    "GRAPH_CACHE_SCHEMA_VERSION",
    "GraphCacheKey",
    "GraphCacheLoadResult",
    "GraphCacheStatus",
    "WorkbookFingerprint",
    "dependency_graph_from_json",
    "dependency_graph_to_json",
    "get_or_build_graph_cache",
    "load_graph_cache",
    "save_graph_cache",
    "sha256_file",
    "sha256_lines",
    "_edge_provenance_from_json",
    "_edge_provenance_to_json",
    "_guard_from_json",
    "_guard_to_json",
    "_GZIP_MAGIC",
]
