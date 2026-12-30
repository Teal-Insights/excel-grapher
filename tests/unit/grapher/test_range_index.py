"""Unit tests for the lazy pure-Python `RangeSpatialIndex` (#1179)."""

from __future__ import annotations

import pytest

from excel_grapher.core.address_keys import CellKey, RangeKey, parse_node_key
from excel_grapher.core.types import ExcelRange
from excel_grapher.grapher.range_index import (
    RangeSpatialIndex,
    parse_cell_key_coords,
    parse_range_key_rect,
    range_key_to_rect,
)


def _rk(text: str) -> RangeKey:
    parsed = parse_node_key(text)
    assert isinstance(parsed, RangeKey)
    return parsed


def _make_index(
    cells: list[str], ranges: list[str]
) -> tuple[RangeSpatialIndex, list[RangeKey], list[ExcelRange]]:
    rkeys = [_rk(r) for r in ranges]
    rects = [range_key_to_rect(rk) for rk in rkeys]
    return RangeSpatialIndex(cells, rkeys, rects), rkeys, rects


def test_parse_cell_key_coords_handles_unquoted_and_quoted_sheets() -> None:
    assert parse_cell_key_coords("Sheet1!A1") == ("Sheet1", 1, 1)
    assert parse_cell_key_coords("Sheet1!AA12") == ("Sheet1", 12, 27)
    assert parse_cell_key_coords("'My Sheet'!C5") == ("My Sheet", 5, 3)
    assert parse_cell_key_coords("'It''s Data'!B2") == ("It's Data", 2, 2)
    assert parse_cell_key_coords("Sheet1!A1:B2") is None
    assert parse_cell_key_coords("not_an_address") is None


def test_parse_range_key_rect_normalizes_corners_and_1x1() -> None:
    key, rect = parse_range_key_rect("Sheet1!$C$5:$A$2")
    assert isinstance(key, RangeKey)
    assert key == "Sheet1!A2:C5"
    assert rect == ExcelRange("Sheet1", 2, 1, 5, 3)

    cell_key, cell_rect = parse_range_key_rect("Sheet1!B3:B3")
    assert isinstance(cell_key, CellKey)
    assert cell_key == "Sheet1!B3"
    assert cell_rect == ExcelRange("Sheet1", 3, 2, 3, 2)

    quoted_key, quoted_rect = parse_range_key_rect("'My Sheet'!B2:D2")
    assert isinstance(quoted_key, RangeKey)
    assert quoted_rect == ExcelRange("My Sheet", 2, 2, 2, 4)

    with pytest.raises(ValueError):
        parse_range_key_rect("Sheet1!A1:A3,B1:B3")


def test_independent_lazy_forward_and_reverse_construction() -> None:
    idx, _rkeys, rects = _make_index(
        ["Sheet1!A1", "Sheet1!A2", "Sheet1!A3"],
        ["Sheet1!A1:A3"],
    )
    assert idx.forward_built is False
    assert idx.reverse_built is False

    # Forward query builds ONLY forward sub-index.
    assert idx.member_keys(rects[0]) == ["Sheet1!A1", "Sheet1!A2", "Sheet1!A3"]
    assert idx.forward_built is True
    assert idx.reverse_built is False

    # Reverse query on a fresh index builds ONLY reverse sub-index.
    idx2, _rkeys2, _rects2 = _make_index(
        ["Sheet1!A1", "Sheet1!A2", "Sheet1!A3"],
        ["Sheet1!A1:A3"],
    )
    assert idx2.containing_range_keys("Sheet1", 2, 1) == [RangeKey("Sheet1!A1:A3")]
    assert idx2.forward_built is False
    assert idx2.reverse_built is True


def test_forward_1d_column_1d_row_and_2d_rectangles() -> None:
    cells = [
        "Sheet1!A1",
        "Sheet1!A3",
        "Sheet1!A5",
        "Sheet1!B2",
        "Sheet1!C2",
        "Sheet1!D2",
        "Sheet1!B3",
        "Sheet1!C4",
        "'Other Sheet'!A1",
        "'Other Sheet'!A2",
    ]
    idx, _rkeys, _rects = _make_index(cells, [])

    # 1D column with gaps
    assert set(idx.member_keys(ExcelRange("Sheet1", 1, 1, 4, 1))) == {
        "Sheet1!A1",
        "Sheet1!A3",
    }
    # 1D row
    assert set(idx.member_keys(ExcelRange("Sheet1", 2, 2, 2, 4))) == {
        "Sheet1!B2",
        "Sheet1!C2",
        "Sheet1!D2",
    }
    # 2D tall rectangle (shorter col axis)
    assert set(idx.member_keys(ExcelRange("Sheet1", 1, 1, 5, 2))) == {
        "Sheet1!A1",
        "Sheet1!A3",
        "Sheet1!A5",
        "Sheet1!B2",
        "Sheet1!B3",
    }
    # 2D wide rectangle (shorter row axis)
    assert set(idx.member_keys(ExcelRange("Sheet1", 2, 1, 3, 10))) == {
        "Sheet1!A3",
        "Sheet1!B2",
        "Sheet1!C2",
        "Sheet1!D2",
        "Sheet1!B3",
    }
    # Huge sparse 2D rectangle (fewer populated cols/rows than range dimensions)
    assert set(idx.member_keys(ExcelRange("Sheet1", 1, 1, 10000, 1000))) == {
        "Sheet1!A1",
        "Sheet1!A3",
        "Sheet1!A5",
        "Sheet1!B2",
        "Sheet1!C2",
        "Sheet1!D2",
        "Sheet1!B3",
        "Sheet1!C4",
    }
    # Sheet isolation
    assert set(idx.member_keys(ExcelRange("Other Sheet", 1, 1, 5, 5))) == {
        "'Other Sheet'!A1",
        "'Other Sheet'!A2",
    }
    assert idx.member_keys(ExcelRange("Missing", 1, 1, 5, 5)) == []


def test_reverse_containment_1d_col_1d_row_2d_and_adversarial() -> None:
    ranges = [
        # 1D column adversarial: long range followed by many short disjoint intervals
        "Sheet1!A1:A100000",
        "Sheet1!A10:A20",
        "Sheet1!A50:A60",
        "Sheet1!A500:A510",
        # 1D row adversarial: long row range + short disjoint row intervals
        "Sheet1!A5:ZZ5",
        "Sheet1!C5:E5",
        "Sheet1!H5:J5",
        # 2D rectangles: nested + disjoint + adversarial long vertical span
        "Sheet1!B1:D100000",
        "Sheet1!B2:C4",
        "Sheet1!C3:E6",
        # Other sheet
        "'Other Sheet'!A1:B3",
    ]
    idx, _rkeys, _rects = _make_index([], ranges)

    # A15 is in A1:A100000 and A10:A20
    assert set(idx.containing_range_keys("Sheet1", 15, 1)) == {
        "Sheet1!A1:A100000",
        "Sheet1!A10:A20",
    }
    # A505 is in A1:A100000 and A500:A510 (NOT A10:A20 or A50:A60)
    assert set(idx.containing_range_keys("Sheet1", 505, 1)) == {
        "Sheet1!A1:A100000",
        "Sheet1!A500:A510",
    }
    # A5 is in A1:A100000 (col) AND A5:ZZ5 (row)
    assert set(idx.containing_range_keys("Sheet1", 5, 1)) == {
        "Sheet1!A1:A100000",
        "Sheet1!A5:ZZ5",
    }
    # D5 is in A5:ZZ5 (row), C5:E5 (row), B1:D100000 (2D), C3:E6 (2D)
    assert set(idx.containing_range_keys("Sheet1", 5, 4)) == {
        "Sheet1!A5:ZZ5",
        "Sheet1!C5:E5",
        "Sheet1!B1:D100000",
        "Sheet1!C3:E6",
    }
    # C3 is in B1:D100000, B2:C4, C3:E6
    assert set(idx.containing_range_keys("Sheet1", 3, 3)) == {
        "Sheet1!B1:D100000",
        "Sheet1!B2:C4",
        "Sheet1!C3:E6",
    }
    # E500 is outside B1:D100000 (col E > D) and outside row 5
    assert idx.containing_range_keys("Sheet1", 500, 5) == []
    assert idx.has_containing_range("Sheet1", 500, 5) is False
    assert idx.has_containing_range("Sheet1", 500, 3) is True
    # Quoted sheet
    assert idx.containing_range_keys_for_key("'Other Sheet'!B2") == [
        RangeKey("'Other Sheet'!A1:B3")
    ]
    assert idx.containing_range_keys_for_key("Sheet1!Z999") == []


def test_invalidate_forward_preserves_reverse() -> None:
    idx, _rkeys, rects = _make_index(
        ["Sheet1!A1", "Sheet1!A2"],
        ["Sheet1!A1:A3"],
    )
    assert idx.member_keys(rects[0]) == ["Sheet1!A1", "Sheet1!A2"]
    assert idx.containing_range_keys("Sheet1", 2, 1) == [RangeKey("Sheet1!A1:A3")]
    assert idx.forward_built is True
    assert idx.reverse_built is True

    idx.invalidate_forward(["Sheet1!A1"])
    assert idx.forward_built is False
    assert idx.reverse_built is True
    assert idx.member_keys(rects[0]) == ["Sheet1!A1"]
    assert idx.forward_built is True
