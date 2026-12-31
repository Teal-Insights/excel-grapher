from __future__ import annotations

import math
from datetime import date, datetime, time
from typing import cast

import pytest

from excel_grapher.core.grid import Range
from excel_grapher.core.math_funcs import averagea_cells
from excel_grapher.core.types import CellValue, FormulaValue, XlError, XlErrorException
from excel_grapher.exporter.export_runtime.math import xl_averagea as export_xl_averagea
from excel_grapher.runtime.math import xl_averagea as runtime_xl_averagea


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


class TestAverageaSemantics:
    def test_mixed_range_counts_numbers_bools_and_text_but_skips_blanks(self) -> None:
        # 4 + 0("100") + 1(True) + 0(False) + (-2) + skip(None) + 0("text") + 0("") + 10 = 13 / 8
        rng = _col_range(4, "100", True, False, -2, None, "text", "", 10)
        assert averagea_cells(rng) == 1.625
        assert runtime_xl_averagea(rng) == 1.625
        assert export_xl_averagea(rng) == 1.625

    def test_single_cell_references_distinguish_text_bools_and_blanks(self) -> None:
        assert averagea_cells(_col_range(4)) == 4.0
        assert averagea_cells(_col_range("100")) == 0.0
        assert averagea_cells(_col_range("text")) == 0.0
        assert averagea_cells(_col_range("")) == 0.0
        assert averagea_cells(_col_range(True)) == 1.0
        assert averagea_cells(_col_range(False)) == 0.0
        assert averagea_cells(_col_range(None)) == XlError.DIV
        assert averagea_cells(_col_range("100"), _col_range(True)) == 0.5
        assert averagea_cells(_col_range(None), _col_range(4)) == 4.0

    def test_nested_list_and_tuple_ranges_match_lazy_range(self) -> None:
        assert averagea_cells([[4], ["100"], [True], [False], [None], [""]]) == 1.0
        assert averagea_cells(("100",), (True,)) == 0.5

    def test_date_datetime_and_time_cells_in_ranges_count_as_excel_serials(self) -> None:
        # 2028-08-15 is Excel serial 46980; 12:00:00 is 0.5.
        dt = datetime(2028, 8, 15)
        d = date(2028, 8, 15)
        t = time(12, 0, 0)

        assert averagea_cells(_col_range(dt)) == 46980.0
        assert averagea_cells(_col_range(d)) == 46980.0
        assert averagea_cells(_col_range(t)) == 0.5
        assert averagea_cells(_col_range(dt, 1)) == 23490.5
        assert averagea_cells(_col_range(dt), 1) == 23490.5
        assert averagea_cells(_col_range(dt, "text", False, True, None)) == (46980.0 + 1.0) / 4.0
        assert averagea_cells((dt,), (1,)) == 23490.5
        assert runtime_xl_averagea(_col_range(dt, 1)) == 23490.5
        assert export_xl_averagea(_col_range(dt, 1)) == 23490.5

    def test_direct_scalar_arguments_coerce_per_excel_rules(self) -> None:
        assert averagea_cells(4, "100", True) == 35.0
        assert averagea_cells(4, False) == 2.0
        assert averagea_cells(True) == 1.0
        assert averagea_cells(False) == 0.0
        assert averagea_cells("100") == 100.0
        # Omitted direct arguments evaluate to None -> coerced to 0.0
        assert averagea_cells(1, None, 3) == 4.0 / 3.0
        assert averagea_cells(1, 3, None) == 4.0 / 3.0
        # Direct non-numeric text (including "") returns #VALUE!
        assert averagea_cells(1, "x") == XlError.VALUE
        assert averagea_cells(1, "") == XlError.VALUE
        assert averagea_cells("x") == XlError.VALUE
        assert averagea_cells("") == XlError.VALUE

    def test_empty_input_and_blank_only_ranges_return_div_zero(self) -> None:
        assert averagea_cells() == XlError.DIV
        assert averagea_cells(_col_range(None, None)) == XlError.DIV

    def test_errors_propagate_and_short_circuit_lazy_range(self) -> None:
        calls: list[str] = []

        def resolve(address: str) -> CellValue:
            calls.append(address)
            return {"S!A1": 1.0, "S!A2": XlError.NA, "S!A3": 99.0}[address]

        rng = cast(CellValue, Range("S", 1, 1, 3, 1, resolve))
        assert averagea_cells(rng) == XlError.NA
        assert "S!A3" not in calls
        assert averagea_cells(_col_range(1.0), XlError.DIV) == XlError.DIV

    def test_export_runtime_wrapper_raises_xl_error_exception(self) -> None:
        with pytest.raises(XlErrorException) as div_exc:
            export_xl_averagea(_col_range(None))
        assert div_exc.value.code == "#DIV/0!"

        with pytest.raises(XlErrorException) as val_exc:
            export_xl_averagea(1, "x")
        assert val_exc.value.code == "#VALUE!"

        with pytest.raises(XlErrorException) as na_exc:
            export_xl_averagea(_col_range(1, XlError.NA))
        assert na_exc.value.code == "#N/A"


class TestAverageaZeroSnap:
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
            (0.1, 0.2, -0.3, None),
            # Reference text, "", and FALSE increment count without trailing +0.0 -> still snaps
            (0.1, 0.2, -0.3, "note"),
            (0.1, 0.2, -0.3, ""),
            (0.1, 0.2, -0.3, False),
            ("note", 0.1, 0.2, -0.3),
            # Reference TRUE participates in running sum (+1.0) and snaps
            (0.1, 0.2, True, -1.3),
            (0.1, 0.2, -1.3, True),
            (1.75, 0.72, 0.0, -2.47),
            (1.75, 0.72, -2.47, 0.0, 1.0, -1.0),
        ],
    )
    def test_range_cancellation_snaps_to_positive_zero(
        self, values: tuple[FormulaValue, ...]
    ) -> None:
        averaged = averagea_cells(_col_range(*values))
        assert averaged == 0.0
        assert isinstance(averaged, float)
        assert math.copysign(1.0, averaged) == 1.0

    @pytest.mark.parametrize(
        "args",
        [
            (0.1, 0.2, -0.3),
            (0.1, "0.2", -0.3),
            (0.1, 0.2, True, -1.3),
            (0.1, 0.2, -1.3, True),
            (1.0, 2.0**-50, -1.0),
        ],
    )
    def test_direct_arguments_snap_to_positive_zero(self, args: tuple[CellValue, ...]) -> None:
        averaged = averagea_cells(*args)
        assert averaged == 0.0
        assert isinstance(averaged, float)
        assert math.copysign(1.0, averaged) == 1.0

    def test_trailing_zero_addend_defeats_snap_while_ref_text_and_false_preserve_snap(
        self,
    ) -> None:
        residue = (0.1 + 0.2) - 0.3
        assert residue != 0.0

        # Trailing numeric 0 cell defeats snap
        assert averagea_cells(_col_range(0.1, 0.2, -0.3, 0.0)) == residue / 4.0
        assert averagea_cells(_col_range(0.1, 0.2, -0.3), _col_range(0.0)) == residue / 4.0

        # Trailing direct 0 / FALSE / "0" / omitted arg defeats snap
        for trailing_zero in (0, 0.0, False, "0", None):
            assert averagea_cells(_col_range(0.1, 0.2, -0.3), trailing_zero) == residue / 4.0
            assert averagea_cells(0.1, 0.2, -0.3, trailing_zero) == residue / 4.0

        # Trailing text / "" / FALSE inside a cell reference still snaps to exact 0.0
        for trailing_ref in ("note", "", False):
            assert averagea_cells(_col_range(0.1, 0.2, -0.3), _col_range(trailing_ref)) == 0.0

    def test_threshold_single_expr_and_non_canceling_preserve_ieee_value(self) -> None:
        assert averagea_cells(_col_range(1.0, 2.0**-49, -1.0)) == (2.0**-49) / 3.0
        assert averagea_cells(0.1 + 0.2 - 0.3) == (0.1 + 0.2) - 0.3
        assert averagea_cells(_col_range(0.1, 0.2)) == (0.1 + 0.2) / 2.0
        assert averagea_cells(1e15, _col_range(-1e15), 1e-5) == 1e-5 / 3.0
