"""Unit tests for Excel KB 78113 close-to-zero snapping in SUM and AVERAGE."""

from __future__ import annotations

import math
from typing import cast

import pytest

from excel_grapher.core.grid import Range
from excel_grapher.core.math_funcs import (
    average_cells,
    averageif_cells,
    sum_cells,
    sumif_cells,
    sumifs_cells,
)
from excel_grapher.core.sumproduct import sumproduct_cells
from excel_grapher.core.types import CellValue, FormulaValue, XlError


def _col_range(*values: FormulaValue) -> CellValue:
    """Build a lazy 1-column `Range` from `values`."""
    rows = list(values)
    return cast(
        CellValue,
        Range(
            "S",
            1,
            1,
            len(rows),
            1,
            lambda _addr: None,
            _coord_resolver=lambda r, _c: rows[r - 1],
        ),
    )


class TestAggregateZeroSnap:
    @pytest.mark.parametrize(
        "values",
        [
            (0.1, 0.2, -0.3),
            (1.333, 1.225, -1.333, -1.225),
            (123.45, 56.78, -180.23),
            (2878.11, -959.0, -959.0, -960.11),
            (33.33333333333332, -33.333333333333336),
            (1.0, 2.0**-50, -1.0),
            (1e-290, 2e-290, -3e-290),
            (1.75, 0.72, -2.47, None),
            (1.75, 0.72, -2.47, "note", True, False),
            (1.75, 0.72, 0.0, -2.47),
            (1.75, 0.72, -2.47, 0.0, 1.0, -1.0),
        ],
    )
    def test_sum_and_average_over_range_snap_cancellation_residue_to_positive_zero(
        self, values: tuple[FormulaValue, ...]
    ) -> None:
        raw_sum = 0.0
        for item in values:
            if isinstance(item, (int, float)) and not isinstance(item, bool):
                raw_sum += float(item)
        assert raw_sum != 0.0

        rng = _col_range(*values)
        summed = sum_cells(rng)
        assert summed == 0.0
        assert isinstance(summed, float)
        assert math.copysign(1.0, summed) == 1.0

        averaged = average_cells(rng)
        assert averaged == 0.0
        assert isinstance(averaged, float)
        assert math.copysign(1.0, averaged) == 1.0

    def test_sum_and_average_over_separate_cell_refs_snap(self) -> None:
        refs = (_col_range(0.1), _col_range(0.2), _col_range(-0.3))
        assert sum_cells(*refs) == 0.0
        assert average_cells(*refs) == 0.0

        # Nested list / tuple arrays (as emitted by inverted-tree export) also snap
        assert sum_cells((0.1,), (0.2,), (-0.3,)) == 0.0
        assert average_cells((0.1,), (0.2,), (-0.3,)) == 0.0
        assert sum_cells([[0.1], [0.2], [-0.3]]) == 0.0

    @pytest.mark.parametrize(
        "args",
        [
            (0.1, 0.2, -0.3),
            (1.333, 1.225, -1.333, -1.225),
            (123.45, 56.78, -180.23),
            (2878.11, -959.0, -959.0, -960.11),
            (0.1, "0.2", -0.3),
            (1.0, 2.0**-50, -1.0),
        ],
    )
    def test_direct_literal_and_coerced_arguments_snap_on_last_addition(
        self, args: tuple[CellValue, ...]
    ) -> None:
        summed = sum_cells(*args)
        assert summed == 0.0
        assert isinstance(summed, float)
        assert math.copysign(1.0, summed) == 1.0

        averaged = average_cells(*args)
        assert averaged == 0.0
        assert isinstance(averaged, float)
        assert math.copysign(1.0, averaged) == 1.0

    def test_any_trailing_zero_addend_defeats_snap(self) -> None:
        expected_residue = (1.75 + 0.72) - 2.47
        assert expected_residue != 0.0

        # Trailing 0 in a range or cell ref resets the last step to residue + 0 -> no snap
        assert sum_cells(_col_range(1.75, 0.72, -2.47, 0.0)) == expected_residue
        assert (
            sum_cells(_col_range(1.75), _col_range(0.72), _col_range(-2.47), _col_range(0.0))
            == expected_residue
        )
        assert average_cells(_col_range(1.75, 0.72, -2.47, 0.0)) == expected_residue / 4.0

        # Trailing direct 0, FALSE, or "0" also produces residue + 0 -> no snap (Excel 16)
        for trailing_zero in (0, 0.0, False, "0"):
            assert sum_cells(_col_range(1.75, 0.72, -2.47), trailing_zero) == expected_residue
            assert (
                sum_cells(_col_range(1.75), _col_range(0.72), _col_range(-2.47), trailing_zero)
                == expected_residue
            )
            assert (
                average_cells(_col_range(1.75, 0.72, -2.47), trailing_zero)
                == expected_residue / 4.0
            )
        assert sum_cells(0.1, 0.2, -0.3, 0) == (0.1 + 0.2) - 0.3

    @pytest.mark.parametrize(
        ("values", "expected"),
        [
            # Exact 50-binary-exponent boundary: gap == 49 survives
            ((1.0, 2.0**-49, -1.0), 2.0**-49),
            # Intermediate cancellation leaves gap == 48 < 50 on the final step -> survives
            ((10.1, -10.0, -0.1), (10.1 - 10.0) - 0.1),
            # Single tiny value (no prior larger running total) -> survives
            ((5.551115123125783e-17,), 5.551115123125783e-17),
            # Non-canceling IEEE sum preserves exact binary sum
            ((0.1, 0.2), 0.1 + 0.2),
        ],
    )
    def test_threshold_and_non_canceling_ranges_preserve_ieee_value(
        self, values: tuple[FormulaValue, ...], expected: float
    ) -> None:
        assert sum_cells(_col_range(*values)) == expected
        assert average_cells(_col_range(*values)) == expected / len(values)

    def test_single_expression_argument_does_not_snap(self) -> None:
        # e.g. SUM(A1+A2+A3): single addend has prev == 0.0 -> preserves raw residue
        assert sum_cells(0.1 + 0.2 - 0.3) == (0.1 + 0.2) - 0.3
        assert average_cells(0.1 + 0.2 - 0.3) == (0.1 + 0.2) - 0.3

    def test_mixed_reference_and_direct_scalar_arguments(self) -> None:
        # Refs followed by canceling scalar: last addition cancels -> snaps
        assert sum_cells(_col_range(0.1), _col_range(0.2), -0.3) == 0.0
        assert average_cells(_col_range(0.1), _col_range(0.2), -0.3) == 0.0
        # Direct scalars followed by canceling ref: last addition cancels -> snaps
        assert sum_cells(0.1, 0.2, _col_range(-0.3)) == 0.0
        # Non-zero scalar after exact cancellation must not be falsely snapped (prev == 0.0)
        assert sum_cells(1e15, _col_range(-1e15), 1e-5) == 1e-5
        assert average_cells(1e15, _col_range(-1e15), 1e-5) == 1e-5 / 3.0

    def test_other_conditional_and_product_aggregates_do_not_snap(self) -> None:
        rng = _col_range(0.1, 0.2, -0.3)
        expected = (0.1 + 0.2) - 0.3
        assert expected != 0.0

        assert sumif_cells(rng, "<>0") == expected
        assert sumifs_cells(rng, rng, "<>0") == expected
        assert averageif_cells(rng, "<>0") == expected / 3.0
        assert sumproduct_cells(rng) == expected

    def test_errors_and_empty_average_unaffected(self) -> None:
        assert sum_cells(_col_range(0.1, XlError.NA, -0.1)) == XlError.NA
        assert average_cells(_col_range(0.1, XlError.DIV, -0.1)) == XlError.DIV
        assert average_cells(_col_range(None, "text", True)) == XlError.DIV
        assert average_cells() == XlError.DIV
        assert sum_cells() == 0.0
