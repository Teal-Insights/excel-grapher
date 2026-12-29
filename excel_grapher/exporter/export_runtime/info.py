"""Scalar info helpers for exported code without numpy dependencies."""

from __future__ import annotations

from excel_grapher.core import CellValue
from excel_grapher.core.math_funcs import count_cells

__all__ = ["xl_count"]


def xl_count(*args: CellValue) -> int:
    """Count numbers via the shared Excel `COUNT` implementation (never raises)."""
    return count_cells(*args)
