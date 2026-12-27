"""Lazy worksheet views over named coordinates replace per-cell callbacks."""

from __future__ import annotations

from collections.abc import Callable

import pytest

from excel_grapher.core.grid import Range
from excel_grapher.core.types import XlError as CoreXlError
from excel_grapher.exporter.export_runtime.tensor import Axis, Domain, Tensor
from excel_grapher.exporter.inverted_tree import excel, runtime

YEARS = Axis("TIME_PERIOD", (2020, 2021, 2022, 2023), int)
COUNTRIES = Axis("COUNTRY", ("France", "Kenya"), str)


def _series() -> Tensor[float]:
    return Tensor(Domain.product(YEARS), (1.0, 2.0, 3.0, 4.0))


def _matrix() -> Tensor[float]:
    return Tensor(Domain.product(COUNTRIES, YEARS), tuple(float(i) for i in range(8)))


def test_span_returns_inclusive_keys_in_axis_order() -> None:
    assert runtime.span(YEARS, 2021, 2023) == (2021, 2022, 2023)
    assert runtime.span(YEARS, 2022, 2022) == (2022,)


def test_span_outside_axis_is_a_reference_error() -> None:
    try:
        runtime.span(YEARS, 2019, 2021)
    except excel.XlError as error:
        assert error.code == "#REF!"
    else:
        raise AssertionError("expected #REF!")


def test_axis_step_accepts_a_key_sequence() -> None:
    assert runtime.axis_step(YEARS, 2021, 1) == 2022
    assert runtime.axis_step(runtime.span(YEARS, 2021, 2022), 2021, 1) == 2022
    try:
        runtime.axis_step(runtime.span(YEARS, 2021, 2022), 2021, -1)
    except excel.XlError as error:
        assert error.code == "#VALUE!"
    else:
        raise AssertionError("expected #VALUE!")


def test_row_view_exposes_a_one_row_range() -> None:
    row = runtime.view(_series(), cols=runtime.span(YEARS, 2021, 2023))
    assert row.shape == (1, 3)
    assert excel.xl_sum(row) == 9.0
    assert excel.xl_index(row, None, 2) == 3.0


def test_column_view_resolves_only_selected_cells() -> None:
    reads: list[tuple[int, ...]] = []

    class Recording:
        def __getitem__(self, key: tuple[int, ...]) -> float:
            reads.append(key)
            return float(key[0])

    column = runtime.view(Recording(), rows=YEARS.keys)
    assert column.shape == (4, 1)
    assert excel.xl_index(column, 3, 1) == 2022.0
    assert reads == [(2022,)]


def test_block_view_composes_row_and_column_keys() -> None:
    block = runtime.view(_matrix(), rows=COUNTRIES.keys, cols=runtime.span(YEARS, 2022, 2023))
    assert block.shape == (2, 2)
    assert excel.xl_index(block, 2, 1) == 6.0
    transposed = runtime.view(
        Tensor(Domain.product(YEARS, COUNTRIES), tuple(float(i) for i in range(8))),
        rows=COUNTRIES.keys,
        cols=YEARS.keys,
        cols_first=True,
    )
    assert excel.xl_index(transposed, 2, 1) == 1.0


def test_stored_error_in_aggregated_view_propagates() -> None:
    values = Tensor(Domain.product(YEARS), (1.0, "#N/A", 3.0, 4.0))
    try:
        excel.xl_sum(runtime.view(values, cols=YEARS.keys))
    except excel.XlError as error:
        assert error.code == "#N/A"
    else:
        raise AssertionError("expected the stored error to propagate")


@pytest.mark.parametrize(
    "select",
    [
        pytest.param(lambda row: excel.xl_index(row, None, 2), id="index"),
        pytest.param(lambda row: excel.xl_vlookup(1, row, 2, False), id="vlookup"),
        pytest.param(lambda row: excel.xl_choose_range(2, row), id="choose-range"),
    ],
)
@pytest.mark.parametrize("error", ["#DIV/0!", CoreXlError.DIV], ids=["stored", "sentinel"])
def test_selected_error_raises_package_exception(
    select: Callable[[Range], object], error: str
) -> None:
    row = runtime.lazy_table(((lambda: 1.0, lambda: error),))
    with pytest.raises(excel.XlError) as exc:
        select(row)
    assert exc.value.code == "#DIV/0!"
    assert type(exc.value.code) is str
    assert excel.xl_countif(row, ">0") == 1


@pytest.mark.parametrize("error", ["#N/A", CoreXlError.NA], ids=["stored", "sentinel"])
def test_scalar_selection_raises_only_for_the_chosen_error(error: str) -> None:
    assert excel.xl_choose_lazy(1, lambda: 7, lambda: pytest.fail("unused branch")) == 7
    with pytest.raises(excel.XlError, match="#N/A"):
        excel.xl_choose_lazy(2, lambda: 7, lambda: error)
    with pytest.raises(excel.XlError, match="#N/A"):
        excel.xl_at((7, error), 1)
    with pytest.raises(excel.XlError, match="#N/A"):
        excel.xl_if(True, error, 7)
    assert excel.xl_if(False, error, 7) == 7
    assert excel.xl_if(((True, False),), error, 7) == [[error, 7]]
