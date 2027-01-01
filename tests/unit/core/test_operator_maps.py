"""Unit tests for shared Grid operator maps (#336 Phase 2)."""

from __future__ import annotations

from typing import Any, cast

import pytest

from excel_grapher.core import CellValue, XlError
from excel_grapher.core.grid import Range
from excel_grapher.core.operator_maps import (
    map_arithmetic,
    map_compare,
    map_concat,
    map_unary,
)
from excel_grapher.core.operators import xl_mul


def test_map_arithmetic_over_lazy_range_visits_each_cell_once() -> None:
    calls: list[str] = []

    def resolve(address: str) -> CellValue:
        calls.append(address)
        return {"S!A1": 1, "S!A2": 2, "S!A3": 3}[address]

    rng = Range("S", 1, 1, 3, 1, resolve)
    assert map_arithmetic("*", rng, 2) == [[2], [4], [6]]
    assert calls == ["S!A1", "S!A2", "S!A3"]


def test_map_arithmetic_agrees_with_ndarray_xl_mul_when_fully_consumed() -> None:
    np = pytest.importorskip("numpy")
    values = {"S!A1": 1.5, "S!A2": 2.5, "S!B1": 3.0, "S!B2": 4.0}

    def resolve(address: str) -> CellValue:
        return values[address]

    left = Range("S", 1, 1, 2, 1, resolve)
    right = Range("S", 1, 2, 2, 2, resolve)
    mapped = map_arithmetic("*", left, right)

    arr = xl_mul(
        np.array([[1.5], [2.5]], dtype=object),
        np.array([[3.0], [4.0]], dtype=object),
    )
    assert isinstance(arr, (np.ndarray, list))
    assert mapped == cast(Any, arr).tolist() if hasattr(arr, "tolist") else arr


def test_map_arithmetic_shape_mismatch_returns_value_error() -> None:
    left = Range("S", 1, 1, 2, 1, lambda _a: 1)
    right = Range("S", 1, 1, 3, 1, lambda _a: 1)
    assert map_arithmetic("+", left, right) == XlError.VALUE


def test_map_arithmetic_preserves_embedded_cell_errors() -> None:
    """Array arithmetic keeps per-element errors (Excel; #504)."""

    def resolve(address: str) -> CellValue:
        return {"S!A1": 1, "S!A2": XlError.DIV, "S!A3": 3}[address]

    rng = Range("S", 1, 1, 3, 1, resolve)
    assert map_arithmetic("*", rng, 2) == [[2], [XlError.DIV], [6]]


def test_map_arithmetic_preserves_div_zero_per_element() -> None:
    """``1/(rng<>0)`` must yield a vector of ``1`` / ``#DIV/0!``, not a scalar (#504)."""
    compare = map_compare("<>", [[5], [0], [7]], 0)
    assert compare == [[True], [False], [True]]
    assert map_arithmetic("/", 1, compare) == [[1.0], [XlError.DIV], [1.0]]


def test_map_compare_and_concat_over_nested_lists() -> None:
    assert map_compare("=", [["a"], ["b"]], "b") == [[False], [True]]
    assert map_concat([["x"], ["y"]], "!") == [["x!"], ["y!"]]


def test_map_compare_preserves_embedded_cell_errors() -> None:
    """Element-wise compare keeps per-element errors with left-operand precedence (#285)."""
    left = [[1.0, XlError.DIV], [XlError.REF, "alpha"]]
    right = [[1.0, 2.0], [XlError.NA, "ALPHA"]]
    assert map_compare("=", left, right) == [[True, XlError.DIV], [XlError.REF, True]]
    assert map_compare("<>", left, right) == [[False, XlError.DIV], [XlError.REF, False]]
    assert map_compare("<", [[1.0], [XlError.NA], [3.0]], 2.0) == [[True], [XlError.NA], [False]]
    assert map_compare("=", [[XlError.REF], [1.0]], XlError.DIV) == [[XlError.REF], [XlError.DIV]]


def test_map_concat_preserves_embedded_cell_errors() -> None:
    """Element-wise concat propagates per-cell errors instead of stringifying them (#285)."""
    left = [["a", XlError.DIV], [XlError.REF, "b"]]
    right = [["1", "2"], [XlError.NA, XlError.VALUE]]
    assert map_concat(left, right) == [["a1", XlError.DIV], [XlError.REF, XlError.VALUE]]
    assert map_concat([[XlError.NA], ["ok"]], "!") == [[XlError.NA], ["ok!"]]
    assert map_concat([[XlError.REF], ["ok"]], XlError.DIV) == [[XlError.REF], [XlError.DIV]]


def test_map_unary_over_lazy_range() -> None:
    rng = Range("S", 1, 1, 2, 1, lambda a: {"S!A1": 4, "S!A2": -6}[a])
    assert map_unary("-", rng) == [[-4], [6]]
    assert map_unary("%", [[50], [25]]) == [[0.5], [0.25]]


def test_map_unary_preserves_embedded_cell_errors() -> None:
    """Element-wise unary ops keep per-element errors and coercion failures (#285)."""
    values = [[10, XlError.DIV], ["abc", -5]]
    assert map_unary("-", values) == [[-10.0, XlError.DIV], [XlError.VALUE, 5.0]]
    assert map_unary("+", values) == [[10.0, XlError.DIV], [XlError.VALUE, -5.0]]
    assert map_unary("%", values) == [[0.1, XlError.DIV], [XlError.VALUE, -0.05]]


def test_large_range_fastpath_miss_materializes_cells_only_once(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """When the vectorized fast path declines, reuse the materialized arrays."""
    pytest.importorskip("numpy")
    from excel_grapher.core import operators as operators_mod
    from excel_grapher.core.operator_thresholds import MIN_OPERATOR_FASTPATH_CELLS

    nrows = MIN_OPERATOR_FASTPATH_CELLS
    calls: list[str] = []

    def resolve(address: str) -> CellValue:
        calls.append(address)
        row = int(address.split("!")[1][1:])
        return float(row)

    monkeypatch.setattr(
        operators_mod,
        "try_fastpath_arithmetic_array",
        lambda *_args, **_kwargs: None,
    )

    rng = Range("S", 1, 1, nrows, 1, resolve)
    result = xl_mul(cast(CellValue, rng), 2.0)
    expected = [[float(i) * 2.0] for i in range(1, nrows + 1)]
    actual = cast(Any, result).tolist() if hasattr(result, "tolist") else result
    assert actual == expected
    assert len(calls) == nrows
    assert calls == [f"S!A{i}" for i in range(1, nrows + 1)]
