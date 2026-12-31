"""Graph cache round-trips and invalidation outcomes (integration).

Covers `WorkbookFingerprint`, `GraphCacheKey`, `GraphCacheStatus`,
`GraphCacheLoadResult`, `save_graph_cache`, `load_graph_cache`, and
`get_or_build_graph_cache` across both JSON and pickle cache files.
"""

from __future__ import annotations

import json
from pathlib import Path
from unittest.mock import patch

import pytest
import xlsxwriter

import excel_grapher.evaluator.evaluator as evaluator_module
from excel_grapher import (
    GRAPH_CACHE_SCHEMA_VERSION,
    FormulaEvaluator,
    GraphCacheKey,
    GraphCacheStatus,
    create_dependency_graph,
    get_or_build_graph_cache,
    load_graph_cache,
    save_graph_cache,
)


def _make_simple_workbook(path: Path, *, a1: int = 2) -> None:
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Sheet1")
    ws.write_number(0, 0, a1)  # A1
    ws.write_number(1, 0, 3)  # A2
    ws.write_formula(2, 0, "=A1+A2", None, a1 + 3)  # A3
    wb.close()


@pytest.mark.parametrize("filename", ["graph.json", "graph.json.gz", "graph.pkl", "graph.pkl.gz"])
def test_cache_roundtrip_strict_hit(tmp_path: Path, filename: str) -> None:
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)

    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    key = GraphCacheKey.from_workbook(
        workbook,
        targets,
        extraction_params={"load_values": True, "max_depth": None},
    )
    assert not key.is_portable
    assert key.workbook is not None

    cache_path = tmp_path / filename
    save_graph_cache(cache_path, graph, key)

    result = load_graph_cache(cache_path, expected=key)
    assert result.status is GraphCacheStatus.HIT
    assert result.hit
    assert result.reason is None
    assert result.stored_key == key
    assert result.graph is not None
    assert result.graph.get_dependencies("Sheet1!A3") == {"Sheet1!A1", "Sheet1!A2"}

    with FormulaEvaluator(result.graph) as ev:
        assert ev.evaluate(["Sheet1!A3"])["Sheet1!A3"] == 5


def test_cache_load_rewarm_avoids_evaluator_parse_on_first_pass(tmp_path: Path) -> None:
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)

    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    key = GraphCacheKey.from_workbook(workbook, targets, extraction_params={"load_values": True})

    cache_path = tmp_path / "graph.json"
    save_graph_cache(cache_path, graph, key)

    result = load_graph_cache(cache_path, expected=key)
    assert result.hit and result.graph is not None
    loaded_node = result.graph.get_node("Sheet1!A3")
    assert loaded_node is not None
    assert loaded_node.formula_ast is not None

    parse_calls = 0
    original_parse = evaluator_module.parse

    def counting_parse(formula: str):
        nonlocal parse_calls
        parse_calls += 1
        return original_parse(formula)

    with (
        FormulaEvaluator(result.graph) as ev,
        patch.object(evaluator_module, "parse", counting_parse),
    ):
        assert ev.evaluate(["Sheet1!A3"])["Sheet1!A3"] == 5
        assert parse_calls == 0


def test_cache_missing_returns_missing_outcome(tmp_path: Path) -> None:
    key = GraphCacheKey.portable(["Sheet1!A3"])
    result = load_graph_cache(tmp_path / "does-not-exist.json", expected=key)
    assert result.status is GraphCacheStatus.MISSING
    assert not result.hit
    assert result.graph is None
    assert result.reason is not None


@pytest.mark.parametrize("filename", ["graph.json", "graph.pkl"])
def test_cache_stale_outcomes_report_reasons(tmp_path: Path, filename: str) -> None:
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)

    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    key = GraphCacheKey.from_workbook(workbook, targets, extraction_params={"max_depth": 50})

    cache_path = tmp_path / filename
    save_graph_cache(cache_path, graph, key)

    # Targets mismatch
    other_targets = GraphCacheKey.from_workbook(
        workbook, ["Sheet1!A2"], extraction_params={"max_depth": 50}
    )
    res_targets = load_graph_cache(cache_path, expected=other_targets)
    assert res_targets.status is GraphCacheStatus.STALE
    assert res_targets.stored_key == key
    assert res_targets.reason and "targets" in res_targets.reason

    # Extraction params mismatch
    other_params = GraphCacheKey.from_workbook(
        workbook, targets, extraction_params={"max_depth": 51}
    )
    res_params = load_graph_cache(cache_path, expected=other_params)
    assert res_params.status is GraphCacheStatus.STALE
    assert res_params.reason and "extraction_params" in res_params.reason

    # Workbook modified on disk
    _make_simple_workbook(workbook, a1=99)
    updated_key = GraphCacheKey.from_workbook(
        workbook, targets, extraction_params={"max_depth": 50}
    )
    res_wb = load_graph_cache(cache_path, expected=updated_key)
    assert res_wb.status is GraphCacheStatus.STALE
    assert res_wb.reason and "workbook" in res_wb.reason


def test_cache_schema_version_mismatch(tmp_path: Path) -> None:
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)

    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    key = GraphCacheKey.from_workbook(workbook, targets)

    cache_path = tmp_path / "graph.json"
    save_graph_cache(cache_path, graph, key)

    payload = json.loads(cache_path.read_text(encoding="utf-8"))
    payload["meta"]["schema_version"] = GRAPH_CACHE_SCHEMA_VERSION - 1
    cache_path.write_text(json.dumps(payload), encoding="utf-8")

    result = load_graph_cache(cache_path, expected=key)
    assert result.status is GraphCacheStatus.STALE
    assert result.reason and "schema_version" in result.reason


def test_pickle_cache_stale_short_circuits_before_unpickling_graph(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Stale pickle cache reads only Frame 0 metadata without loading graph frames."""
    from excel_grapher.grapher import cache as cache_module

    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)
    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    key = GraphCacheKey.from_workbook(workbook, targets)

    cache_path = tmp_path / "graph.pkl"
    save_graph_cache(cache_path, graph, key)

    other_key = GraphCacheKey.from_workbook(workbook, ["Sheet1!A2"])

    load_calls = 0
    original_pickle_load = cache_module.pickle.load

    def counting_load(handle: object, *args: object, **kwargs: object) -> object:
        nonlocal load_calls
        load_calls += 1
        return original_pickle_load(handle, *args, **kwargs)

    monkeypatch.setattr(cache_module.pickle, "load", counting_load)

    result = load_graph_cache(cache_path, expected=other_key)
    assert result.status is GraphCacheStatus.STALE
    assert load_calls == 1


def test_cache_corrupt_outcomes(tmp_path: Path) -> None:
    key = GraphCacheKey.portable(["Sheet1!A3"])

    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{not valid json", encoding="utf-8")
    res_bad_json = load_graph_cache(bad_json, expected=key)
    assert res_bad_json.status is GraphCacheStatus.CORRUPT
    assert res_bad_json.reason is not None

    bad_envelope = tmp_path / "envelope.json"
    bad_envelope.write_text(json.dumps({"meta": "not-a-dict"}), encoding="utf-8")
    res_envelope = load_graph_cache(bad_envelope, expected=key)
    assert res_envelope.status is GraphCacheStatus.CORRUPT

    bad_pkl = tmp_path / "bad.pkl"
    bad_pkl.write_bytes(b"NOT_A_VALID_CACHE")
    res_pkl = load_graph_cache(bad_pkl, expected=key)
    assert res_pkl.status is GraphCacheStatus.CORRUPT


@pytest.mark.parametrize("filename", ["graph.json", "graph.pkl"])
def test_portable_key_hits_strict_cache_without_workbook(tmp_path: Path, filename: str) -> None:
    """Portable keys omit workbook fingerprints instead of using dummy sentinel fields."""
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)

    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    strict_key = GraphCacheKey.from_workbook(
        workbook, targets, extraction_params={"load_values": True}
    )

    cache_path = tmp_path / filename
    save_graph_cache(cache_path, graph, strict_key)

    # Remove the workbook to prove portable load never touches it.
    workbook.unlink()

    portable_expected = GraphCacheKey.portable(
        targets,
        extraction_params={"load_values": True},
    )
    assert portable_expected.is_portable
    assert portable_expected.workbook is None

    loaded = load_graph_cache(cache_path, expected=portable_expected)
    assert loaded.hit and loaded.graph is not None
    with FormulaEvaluator(loaded.graph) as ev:
        assert ev.evaluate(["Sheet1!A3"])["Sheet1!A3"] == 5

    # Still rejects if targets differ.
    portable_other_targets = GraphCacheKey.portable(
        ["Sheet1!A2"],
        extraction_params={"load_values": True},
    )
    assert load_graph_cache(cache_path, expected=portable_other_targets).status is (
        GraphCacheStatus.STALE
    )

    # Still rejects if extraction params differ.
    portable_other_params = GraphCacheKey.portable(
        targets,
        extraction_params={"load_values": False},
    )
    assert load_graph_cache(cache_path, expected=portable_other_params).status is (
        GraphCacheStatus.STALE
    )

    # Portable cache rejected by strict key (missing workbook fingerprint).
    portable_cache = tmp_path / f"portable_{filename}"
    save_graph_cache(portable_cache, graph, portable_expected)
    res_strict_on_portable = load_graph_cache(portable_cache, expected=strict_key)
    assert res_strict_on_portable.status is GraphCacheStatus.STALE
    assert res_strict_on_portable.reason and "workbook" in res_strict_on_portable.reason


@pytest.mark.parametrize("filename", ["graph.json", "graph.pkl.gz"])
def test_get_or_build_graph_cache_hits_and_rebuilds(tmp_path: Path, filename: str) -> None:
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)
    targets = ["Sheet1!A3"]
    cache_path = tmp_path / filename

    builds = 0

    def build_graph():
        nonlocal builds
        builds += 1
        return create_dependency_graph(workbook, targets, load_values=True)

    key = GraphCacheKey.from_workbook(workbook, targets, extraction_params={"load_values": True})

    first = get_or_build_graph_cache(cache_path, key=key, build=build_graph)
    assert builds == 1
    assert first.get_dependencies("Sheet1!A3") == {"Sheet1!A1", "Sheet1!A2"}

    second = get_or_build_graph_cache(cache_path, key=key, build=build_graph)
    assert builds == 1  # cache hit
    assert second.get_dependencies("Sheet1!A3") == {"Sheet1!A1", "Sheet1!A2"}

    # Mutate workbook -> cache is stale -> rebuilds and refreshes cache
    _make_simple_workbook(workbook, a1=10)
    new_key = GraphCacheKey.from_workbook(
        workbook, targets, extraction_params={"load_values": True}
    )
    third = get_or_build_graph_cache(cache_path, key=new_key, build=build_graph)
    assert builds == 2
    with FormulaEvaluator(third) as ev:
        assert ev.evaluate(["Sheet1!A3"])["Sheet1!A3"] == 13


def test_corrupted_gzip_pickle_cache_returns_corrupt_and_rebuilds(tmp_path: Path) -> None:
    """Flipping a bit in a gzipped pickle cache must return CORRUPT (never a wrong HIT)."""
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook, a1=24687)
    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)
    key = GraphCacheKey.from_workbook(workbook, targets, extraction_params={"load_values": True})

    cache_path = tmp_path / "graph.pkl.gz"
    save_graph_cache(cache_path, graph, key)

    # Flip one bit in the gzip CRC32 trailer: pickle frames still decode unless EOF is read.
    raw = bytearray(cache_path.read_bytes())
    raw[-6] ^= 0x01
    cache_path.write_bytes(bytes(raw))

    result = load_graph_cache(cache_path, expected=key)
    assert result.status is GraphCacheStatus.CORRUPT
    assert result.graph is None
    assert result.reason is not None

    # `get_or_build_graph_cache` recovers automatically by rebuilding.
    rebuilt = get_or_build_graph_cache(
        cache_path,
        key=key,
        build=lambda: create_dependency_graph(workbook, targets, load_values=True),
    )
    with FormulaEvaluator(rebuilt) as ev:
        assert ev.evaluate(["Sheet1!A3"])["Sheet1!A3"] == 24690


@pytest.mark.parametrize("filename", ["graph.json", "graph.pkl"])
def test_cache_normalizes_tuple_set_and_path_extraction_params(
    tmp_path: Path, filename: str
) -> None:
    """Tuples, sets, and Paths in `extraction_params` normalize consistently across formats."""
    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)
    targets = ["Sheet1!A3"]
    graph = create_dependency_graph(workbook, targets, load_values=True)

    tuple_key = GraphCacheKey.from_workbook(
        workbook,
        targets,
        extraction_params={
            "blank_ranges": ("Sheet1!C1:C2",),
            "tags": {"b", "a"},
            "nested": {"pair": (1, 2), "dir": tmp_path / "sub"},
        },
    )
    cache_path = tmp_path / filename
    save_graph_cache(cache_path, graph, tuple_key)

    # Reloading with the exact same tuple-valued key must HIT immediately.
    res_same = load_graph_cache(cache_path, expected=tuple_key)
    assert res_same.status is GraphCacheStatus.HIT
    assert res_same.stored_key == tuple_key

    # Equivalent list/str representation must also HIT.
    list_key = GraphCacheKey.from_workbook(
        workbook,
        targets,
        extraction_params={
            "blank_ranges": ["Sheet1!C1:C2"],
            "tags": ["a", "b"],
            "nested": {"pair": [1, 2], "dir": str(tmp_path / "sub")},
        },
    )
    assert load_graph_cache(cache_path, expected=list_key).status is GraphCacheStatus.HIT


def test_pickle_cache_missing_module_returns_corrupt_and_rebuilds(tmp_path: Path) -> None:
    """A pickle cache referencing a missing module returns CORRUPT instead of raising."""
    from excel_grapher.grapher.cache import _CACHE_PICKLE_MAGIC, _CACHE_PICKLE_VERSION
    from excel_grapher.grapher.graph_pickle import _GRAPH_BLOB_VERSION

    workbook = tmp_path / "book.xlsx"
    _make_simple_workbook(workbook)
    targets = ["Sheet1!A3"]
    key = GraphCacheKey.from_workbook(workbook, targets, extraction_params={"load_values": True})

    cache_path = tmp_path / "broken_mod.pkl"
    header = (
        _CACHE_PICKLE_MAGIC
        + _CACHE_PICKLE_VERSION.to_bytes(4, "little")
        + _GRAPH_BLOB_VERSION.to_bytes(4, "little")
    )
    # Protocol 0 GLOBAL opcode referencing a module that does not exist -> ModuleNotFoundError.
    missing_mod_frame = b"c__definitely_missing_excel_grapher_module__\nMissingType\n."
    cache_path.write_bytes(header + missing_mod_frame)

    result = load_graph_cache(cache_path, expected=key)
    assert result.status is GraphCacheStatus.CORRUPT
    assert result.reason is not None

    # `get_or_build_graph_cache` must recover cleanly rather than crashing.
    rebuilt = get_or_build_graph_cache(
        cache_path,
        key=key,
        build=lambda: create_dependency_graph(workbook, targets, load_values=True),
    )
    assert rebuilt.get_dependencies("Sheet1!A3") == {"Sheet1!A1", "Sheet1!A2"}
