"""Unit tests for `resize_criteria_target_range` (Excel SUMIF / AVERAGEIF resizing)."""

from __future__ import annotations

import pytest

from excel_grapher.core.addressing import (
    EXCEL_MAX_COL,
    EXCEL_MAX_ROW,
    resize_criteria_target_range,
)
from excel_grapher.core.types import ExcelRange


def test_same_shape_returns_normalized_pair() -> None:
    crit = ExcelRange("S", 1, 1, 4, 1)
    target = ExcelRange("S", 1, 2, 4, 2)
    assert resize_criteria_target_range(crit, target) == (crit, target)


def test_single_cell_anchor_expands_to_criteria_shape() -> None:
    crit = ExcelRange("S", 1, 1, 10, 1)
    target = ExcelRange("S", 3, 2, 3, 2)
    eff_crit, eff_target = resize_criteria_target_range(crit, target)
    assert eff_crit == crit
    assert eff_target == ExcelRange("S", 3, 2, 12, 2)


def test_truncated_and_oversized_targets_match_criteria_shape() -> None:
    crit = ExcelRange("S", 1, 1, 4, 1)
    truncated = ExcelRange("S", 1, 2, 2, 2)
    oversized = ExcelRange("S", 1, 2, 10, 2)
    assert resize_criteria_target_range(crit, truncated)[1] == ExcelRange("S", 1, 2, 4, 2)
    assert resize_criteria_target_range(crit, oversized)[1] == ExcelRange("S", 1, 2, 4, 2)


def test_transposed_targets_anchor_on_top_left() -> None:
    col_crit = ExcelRange("S", 1, 1, 4, 1)
    row_target = ExcelRange("S", 2, 3, 2, 6)
    assert resize_criteria_target_range(col_crit, row_target)[1] == ExcelRange("S", 2, 3, 5, 3)

    row_crit = ExcelRange("S", 1, 1, 1, 4)
    col_target = ExcelRange("S", 2, 3, 5, 3)
    assert resize_criteria_target_range(row_crit, col_target)[1] == ExcelRange("S", 2, 3, 2, 6)


def test_two_dimensional_and_cross_sheet_resizing() -> None:
    crit = ExcelRange("Inputs", 2, 1, 4, 2)  # 3x2
    target = ExcelRange("Data", 5, 4, 5, 4)  # D5
    eff_crit, eff_target = resize_criteria_target_range(crit, target)
    assert eff_crit == crit
    assert eff_target == ExcelRange("Data", 5, 4, 7, 5)


def test_reversed_endpoints_anchor_on_minimum_corner() -> None:
    crit = ExcelRange("S", 4, 2, 2, 1)  # normalized: rows 2..4, cols 1..2 (3x2)
    target = ExcelRange("S", 8, 6, 5, 4)  # top-left is (5, 4)
    eff_crit, eff_target = resize_criteria_target_range(crit, target)
    assert eff_crit == ExcelRange("S", 2, 1, 4, 2)
    assert eff_target == ExcelRange("S", 5, 4, 7, 5)


def test_row_boundary_overflow_clips_both_ranges() -> None:
    crit = ExcelRange("S", 1, 1, 4, 1)
    target = ExcelRange("S", EXCEL_MAX_ROW - 1, 2, EXCEL_MAX_ROW - 1, 2)
    eff_crit, eff_target = resize_criteria_target_range(crit, target)
    assert eff_crit == ExcelRange("S", 1, 1, 2, 1)
    assert eff_target == ExcelRange("S", EXCEL_MAX_ROW - 1, 2, EXCEL_MAX_ROW, 2)


def test_column_boundary_overflow_clips_both_ranges() -> None:
    crit = ExcelRange("S", 1, 5, 1, 8)  # 1x4
    target = ExcelRange("S", 1, EXCEL_MAX_COL - 1, 1, EXCEL_MAX_COL - 1)
    eff_crit, eff_target = resize_criteria_target_range(crit, target)
    assert eff_crit == ExcelRange("S", 1, 5, 1, 6)
    assert eff_target == ExcelRange("S", 1, EXCEL_MAX_COL - 1, 1, EXCEL_MAX_COL)


def test_out_of_bounds_anchor_raises_value_error() -> None:
    crit = ExcelRange("S", 1, 1, 2, 1)
    bad = ExcelRange("S", EXCEL_MAX_ROW + 1, 1, EXCEL_MAX_ROW + 1, 1)
    with pytest.raises(ValueError, match="outside sheet bounds"):
        resize_criteria_target_range(crit, bad)
