"""Stored error strings must keep their codes through scalar selectors (#1122)."""

from __future__ import annotations

from typing import cast

import pytest

from excel_grapher.core.grid import Range
from excel_grapher.core.types import XlError as CoreXlError
from excel_grapher.core.types import XlErrorException
from excel_grapher.exporter.inverted_tree import excel


def _one_cell(value: object) -> Range:
    return Range(
        "",
        1,
        1,
        1,
        1,
        lambda _address: None,
        _coord_resolver=lambda _row, _column: value,
    )


@pytest.mark.parametrize("error", ["#DIV/0!", CoreXlError.DIV], ids=["stored", "sentinel"])
def test_if_condition_keeps_stored_error_code(error: object) -> None:
    with pytest.raises(excel.XlError) as exc:
        excel.xl_if(error, 1, 2)
    assert exc.value.code == "#DIV/0!"


def test_if_elementwise_condition_keeps_stored_error_code() -> None:
    got = cast(list[list[object]], excel.xl_if((("#DIV/0!", True),), ((1, 2),), ((3, 4),)))
    assert got[0][0] == "#DIV/0!"
    assert got[0][1] == 2


def test_if_range_condition_keeps_stored_error_code() -> None:
    cond = Range(
        "",
        1,
        1,
        1,
        2,
        lambda _address: None,
        _coord_resolver=lambda _row, column: "#N/A" if column == 1 else True,
    )
    got = cast(list[list[object]], excel.xl_if(cond, ((1, 2),), ((3, 4),)))
    assert got[0][0] == "#N/A"
    assert got[0][1] == 2


@pytest.mark.parametrize(
    ("row_num", "col_num", "code"),
    [
        ("#DIV/0!", 1, "#DIV/0!"),
        (1, "#N/A", "#N/A"),
        (CoreXlError.REF, 1, "#REF!"),
    ],
)
def test_index_control_args_keep_stored_error_code(
    row_num: object, col_num: object, code: str
) -> None:
    with pytest.raises(excel.XlError) as exc:
        excel.xl_index(((1, 2), (3, 4)), row_num, col_num)
    assert exc.value.code == code


def test_choose_raises_stored_error_choice() -> None:
    with pytest.raises(excel.XlError) as exc:
        excel.xl_choose(1, "#DIV/0!", 2.0)
    assert exc.value.code == "#DIV/0!"


def test_typed_range_raises_package_error_for_core_sentinel() -> None:
    typed = excel.xl_typed_range(_one_cell(CoreXlError.DIV), ((1,),))
    with pytest.raises(excel.XlError) as exc:
        typed.cell(1, 1)
    assert exc.value.code == "#DIV/0!"
    assert not isinstance(exc.value, XlErrorException)


def test_iferror_resolves_one_by_one_range_fallback() -> None:
    with pytest.raises(excel.XlError) as exc:
        excel.xl_iferror(lambda: "#DIV/0!", lambda: _one_cell(CoreXlError.REF))
    assert exc.value.code == "#REF!"


def test_ifna_resolves_one_by_one_range_fallback() -> None:
    with pytest.raises(excel.XlError) as exc:
        excel.xl_ifna(lambda: "#N/A", lambda: _one_cell(CoreXlError.REF))
    assert exc.value.code == "#REF!"
