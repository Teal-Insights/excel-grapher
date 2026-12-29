"""Reference (per-cell loop) array implementations for Excel binary operators.

These functions are the golden reference for vectorized fast paths.
Comparisons fail-fast on the first embedded error; arithmetic embeds
per-element errors in the result array (Excel array arithmetic).

Array helpers lazily import NumPy so the default (no-`fast`) install can load
this module without the accelerator. Scalar helpers stay NumPy-free and are
shared with `operator_maps` / export.
"""

from __future__ import annotations

import math
from typing import Any

from .coercions import excel_compare_key, to_number, to_string
from .sumproduct import sumproduct_operand
from .types import CellValue, FormulaValue, XlError

_BLANK_KEY_FOR_RANK: tuple[float, str, bool] = (0.0, "", False)
_SNAP_TO_ZERO_EXPONENT_GAP = 50


def _snap_close_to_zero(result: float, left: float) -> float:
    """Snap top-level +/- cancellation residue to exact 0.0 (Excel KB 78113).

    When the outermost operation of an Excel formula is unparenthesized `+` or
    `-` and its non-zero result's binary exponent is at least 50 below the
    left operand's binary exponent, Excel replaces the residue with exact
    `0.0`.
    """
    if result == 0.0:
        return 0.0
    if left == 0.0 or not math.isfinite(result) or not math.isfinite(left):
        return result
    if math.frexp(left)[1] - math.frexp(result)[1] >= _SNAP_TO_ZERO_EXPONENT_GAP:
        return 0.0
    return result


def _apply_cmp(op: str, cmp: int) -> bool:
    if op == "=":
        return cmp == 0
    if op == "<>":
        return cmp != 0
    if op == "<":
        return cmp < 0
    if op == ">":
        return cmp > 0
    if op == "<=":
        return cmp <= 0
    if op == ">=":
        return cmp >= 0
    raise ValueError(f"Unknown comparison operator: {op}")


def compare_scalars(op: str, left: FormulaValue, right: FormulaValue) -> bool | XlError:
    """Compare two scalar cell values using Excel type-rank and blank coercion rules.

    Non-blank operands follow Excel's `number < text < logical` order without
    cross-type coercion. A blank (`None`) operand coerces to match the other
    operand's type (`0.0` against numbers, `""` against text, `False` against
    booleans); two blanks compare equal.
    """
    if isinstance(left, XlError):
        return left
    if isinstance(right, XlError):
        return right

    if left is None and right is None:
        return _apply_cmp(op, 0)
    if left is None:
        right_rank, right_key = excel_compare_key(right)
        left_rank, left_key = right_rank, _BLANK_KEY_FOR_RANK[right_rank]
    elif right is None:
        left_rank, left_key = excel_compare_key(left)
        right_rank, right_key = left_rank, _BLANK_KEY_FOR_RANK[left_rank]
    else:
        left_rank, left_key = excel_compare_key(left)
        right_rank, right_key = excel_compare_key(right)

    if left_rank != right_rank:
        cmp = -1 if left_rank < right_rank else 1
    elif left_key == right_key:
        cmp = 0
    elif left_rank == 0:
        cmp = -1 if float(left_key) < float(right_key) else 1
    elif left_rank == 1:
        cmp = -1 if str(left_key) < str(right_key) else 1
    else:
        cmp = -1 if bool(left_key) < bool(right_key) else 1
    return _apply_cmp(op, cmp)


def concat_scalars(left: CellValue, right: CellValue) -> str:
    return to_string(left) + to_string(right)


def apply_arithmetic(
    op: str,
    ln: float,
    rn: float,
    *,
    snap_near_zero: bool = False,
) -> float | XlError:
    """Apply an Excel arithmetic operator to two coerced numbers."""
    if op == "+":
        result = ln + rn
        return _snap_close_to_zero(result, ln) if snap_near_zero else result
    if op == "-":
        result = ln - rn
        return _snap_close_to_zero(result, ln) if snap_near_zero else result
    if op == "*":
        return ln * rn
    if op == "/":
        if rn == 0:
            return XlError.DIV
        return ln / rn
    if op == "^":
        try:
            value = ln**rn
        except (ValueError, OverflowError):
            return XlError.NUM
        if isinstance(value, complex):
            return XlError.NUM
        return value
    raise ValueError(f"Unknown arithmetic operator: {op}")


def reference_compare_array(
    op: str,
    arr_left: Any,
    arr_right: Any,
) -> Any | XlError:
    """Element-wise comparison over broadcast object ndarrays (C-order, fail-fast)."""
    import numpy as np

    result = np.empty(arr_left.shape, dtype=object)
    for indices in np.ndindex(arr_left.shape):
        cell = compare_scalars(op, arr_left[indices], arr_right[indices])
        if isinstance(cell, XlError):
            return cell
        result[indices] = cell
    return result


def reference_arithmetic_array(
    op: str,
    arr_left: Any,
    arr_right: Any,
    *,
    snap_near_zero: bool = False,
) -> Any | XlError:
    """Element-wise arithmetic over broadcast object ndarrays.

    Per-element errors (operand sentinels, coercion failures, ``#DIV/0!``,
    ``#NUM!``) are embedded in the result array rather than collapsing the
    whole operation to a scalar error (Excel array arithmetic).
    """
    import numpy as np

    result = np.empty(arr_left.shape, dtype=object)
    for indices in np.ndindex(arr_left.shape):
        left_cell = arr_left[indices]
        right_cell = arr_right[indices]
        if isinstance(left_cell, XlError):
            result[indices] = left_cell
            continue
        if isinstance(right_cell, XlError):
            result[indices] = right_cell
            continue
        ln = to_number(left_cell)
        rn = to_number(right_cell)
        if isinstance(ln, XlError):
            result[indices] = ln
            continue
        if isinstance(rn, XlError):
            result[indices] = rn
            continue
        result[indices] = apply_arithmetic(op, ln, rn, snap_near_zero=snap_near_zero)
    return result


def reference_concat_array(
    arr_left: Any,
    arr_right: Any,
) -> Any:
    """Element-wise string concatenation over broadcast object ndarrays."""
    import numpy as np

    result = np.empty(arr_left.shape, dtype=object)
    for indices in np.ndindex(arr_left.shape):
        result[indices] = concat_scalars(arr_left[indices], arr_right[indices])
    return result


def reference_sumproduct_arrays(arrays: list[Any]) -> float | XlError:
    """Element-wise product reduction (C-order, fail-fast on ``XlError``).

    Elements coerce via `sumproduct_operand` (text and booleans are 0).
    """
    import numpy as np

    if not arrays:
        return 0.0
    shape = arrays[0].shape
    result = 0.0
    for indices in np.ndindex(shape):
        product = 1.0
        for arr in arrays:
            number = sumproduct_operand(arr[indices])
            if isinstance(number, XlError):
                return number
            product *= number
        result += product
    return result
