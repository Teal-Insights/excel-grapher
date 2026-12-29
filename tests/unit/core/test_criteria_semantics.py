"""COUNTIF / AVERAGEIF criteria follow Excel (expectations probed against live Excel).

Equality criteria coerce numeric text (`10` matches `"10"`); ordering criteria
never compare across types; `"<>x"` is the complement of `"=x"`, so it also
matches blanks and text; `"="` matches only blank cells while `""` also matches
empty-text formula results.
"""

from __future__ import annotations

import pytest

from excel_grapher.core import XlError
from excel_grapher.core.math_funcs import averageif_cells, countif_cells
from excel_grapher.core.types import CellValue

# 10, "10", TRUE, blank, "apple", 0, "", 5
_CELLS: list[list[CellValue]] = [[10.0], ["10"], [True], [None], ["apple"], [0.0], [""], [5.0]]


@pytest.mark.parametrize(
    ("criteria", "count"),
    [
        (10.0, 2),
        ("10", 2),
        ("=10", 2),
        (">5", 1),
        ("<5", 1),
        ("<>5", 7),
        ("<>", 7),
        ("=", 1),
        ("", 2),
        (True, 1),
        ("TRUE", 1),
        (0.0, 1),
        ("<>apple", 7),
        (">a", 1),
        ("*", 3),
        ("<>*", 5),
    ],
)
def test_countif_criteria_match_excel(criteria: CellValue, count: int) -> None:
    assert countif_cells(_CELLS, criteria) == count


def test_averageif_not_equal_includes_text_and_blank_criteria_cells() -> None:
    criteria_cells: list[list[CellValue]] = [[1.0], [5.0], ["apple"], [10.0], [None], ["avocado"]]
    values: list[list[CellValue]] = [[100.0], [200.0], [300.0], [400.0], [500.0], [600.0]]
    assert averageif_cells(criteria_cells, "<>5", values) == 380.0


def test_averageif_ignores_non_numeric_cells_in_average_range() -> None:
    criteria_cells: list[list[CellValue]] = [[1.0], [1.0], [1.0], [1.0]]
    values: list[list[CellValue]] = [[10.0], ["x"], [None], [True]]
    assert averageif_cells(criteria_cells, 1.0, values) == 10.0
    assert averageif_cells([[1.0]], 1.0, [["x"]]) == XlError.DIV
