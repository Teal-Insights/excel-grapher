"""Shared reference worksheet function implementations."""

from __future__ import annotations

import re

import fastpyxl.utils.cell

from .coercions import to_bool, to_number, to_string
from .types import CellValue, ExcelRange, XlError

__all__ = ["address_string", "column_number", "columns_count", "row_number"]


_MAX_ROWS = 1_048_576
_MAX_COLUMNS = 16_384


def _quote_sheet_name(sheet: str) -> str:
    if re.fullmatch(r"[A-Za-z0-9_]+", sheet):
        return sheet
    escaped = sheet.replace("'", "''")
    return f"'{escaped}'"


def address_string(
    row_num: CellValue,
    column_num: CellValue,
    abs_num: CellValue = 1,
    a1: CellValue = True,
    sheet_text: CellValue = None,
) -> str | XlError:
    """Build a cell address string (Excel `ADDRESS`).

    `abs_num` is 1 (`$C$2`), 2 (row absolute, `C$2`), 3 (column absolute,
    `$C2`) or 4 (`C2`). A false `a1` builds R1C1 text, where relative parts
    are bracketed (`R[2]C3`). Rows and columns outside the sheet are `#VALUE!`.
    """
    rn = to_number(row_num)
    if isinstance(rn, XlError):
        return rn
    cn = to_number(column_num)
    if isinstance(cn, XlError):
        return cn
    an = to_number(abs_num)
    if isinstance(an, XlError):
        return an
    a1_mode = to_bool(a1)
    if isinstance(a1_mode, XlError):
        return a1_mode

    r = int(rn)
    c = int(cn)
    if not (1 <= r <= _MAX_ROWS and 1 <= c <= _MAX_COLUMNS):
        return XlError.VALUE

    abs_flag = int(an)
    if abs_flag not in (1, 2, 3, 4):
        return XlError.VALUE
    row_abs = abs_flag in (1, 2)
    col_abs = abs_flag in (1, 3)

    if a1_mode:
        col_letters = fastpyxl.utils.cell.get_column_letter(c)
        addr = f"{'$' if col_abs else ''}{col_letters}{'$' if row_abs else ''}{r}"
    else:
        addr = f"R{r if row_abs else f'[{r}]'}C{c if col_abs else f'[{c}]'}"

    if sheet_text is None or sheet_text == "":
        return addr

    sheet = to_string(sheet_text)
    return f"{_quote_sheet_name(sheet)}!{addr}"


def row_number(ref: CellValue) -> int | XlError:
    """Return the row number of a reference."""
    if isinstance(ref, ExcelRange):
        return ref.start_row
    return XlError.VALUE


def column_number(ref: CellValue) -> int | XlError:
    """Return the column number of a reference."""
    if isinstance(ref, ExcelRange):
        return ref.start_col
    return XlError.VALUE


def columns_count(ref: CellValue) -> int | XlError:
    """Return the column count of a reference."""
    if isinstance(ref, ExcelRange):
        return ref.end_col - ref.start_col + 1
    return XlError.VALUE
