"""Shared math worksheet function implementations."""

from __future__ import annotations

import math
import numbers
from collections.abc import Iterator
from datetime import date, time
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal
from typing import cast

from .coercions import (
    excel_casefold,
    flatten,
    to_bool,
    to_number,
    to_string,
    try_coerce_string_to_float,
    wildcard_regex,
)
from .grid import Grid
from .operators_reference import compare_numbers, snap_close_to_zero
from .types import CellValue, XlError

__all__ = [
    "abs_number",
    "average_cells",
    "averagea_cells",
    "averageif_cells",
    "count_cells",
    "counta_cells",
    "countif_cells",
    "exp_number",
    "large_kth",
    "max_cells",
    "min_cells",
    "normdist_value",
    "npv_cells",
    "rank_number",
    "round_number",
    "rounddown_number",
    "stdev_cells",
    "sum_cells",
    "sumif_cells",
    "sumifs_cells",
]


def _iter_aggregate_numbers(*args: CellValue) -> Iterator[float | XlError]:
    """Yield numbers for SUM/AVERAGE/MIN/MAX/NPV/STDEV with Excel arg semantics.

    Range/array arguments keep only numeric cells: blanks, text, and booleans
    are skipped; `XlError` values propagate. Direct scalar arguments coerce via
    `to_number` (so `SUM(1, "2", TRUE)` is 4).
    """
    for arg in args:
        grid = Grid.wrap(arg)
        if grid is not None:
            for cell in grid.iter_raw():
                if isinstance(cell, XlError):
                    yield cell
                    return
                if cell is None or isinstance(cell, (bool, str)):
                    continue
                if isinstance(cell, numbers.Real):
                    yield float(cell)
            continue
        number = to_number(arg)
        if isinstance(number, XlError):
            yield number
            return
        yield float(number)


def _sum_and_count(*args: CellValue) -> tuple[float, int] | XlError:
    """Accumulate numeric values for `SUM`/`AVERAGE` with KB 78113 zero snapping.

    Saves `prev = total` before every numeric addend (whether from a range,
    cell reference, or coerced direct scalar) and snaps the final total against
    `prev` via `snap_close_to_zero`. A trailing zero addend of any kind (`0`,
    `FALSE`, `"0"`, an omitted argument, or a `0` cell) leaves `prev` equal to
    the residue so the residue survives, matching live Excel.
    """
    total = 0.0
    prev = 0.0
    count = 0
    for value in _iter_aggregate_numbers(*args):
        if isinstance(value, XlError):
            return value
        prev = total
        total += value
        count += 1
    return snap_close_to_zero(total, prev), count


def sum_cells(*args: CellValue) -> float | XlError:
    """Return the sum of numeric cells with Excel KB 78113 zero snapping.

    Range and cell-reference arguments ignore blanks, text, and booleans;
    direct scalar arguments coerce via `to_number`. If the last numeric
    addition cancels the running total within Excel's 50-bit KB 78113
    threshold, the residue snaps to exact `0.0`.
    """
    acc = _sum_and_count(*args)
    if isinstance(acc, XlError):
        return acc
    return acc[0]


def average_cells(*args: CellValue) -> float | XlError:
    """Return the arithmetic mean of numeric cells with KB 78113 zero snapping.

    Uses the same last-addition accumulation and close-to-zero snapping as
    `sum_cells` before dividing by the numeric count. Returns `#DIV/0!` when no
    numeric values are present.
    """
    acc = _sum_and_count(*args)
    if isinstance(acc, XlError):
        return acc
    total, count = acc
    if count == 0:
        return XlError.DIV
    return float(total / count)


def averagea_cells(*args: CellValue) -> float | XlError:
    """Return the arithmetic mean including text and logicals (Excel `AVERAGEA`).

    Range and cell-reference arguments count numbers and date/time values at
    their Excel numeric/serial value, `TRUE` as `1`, `FALSE` as `0`, and text
    (including `""`) as `0`; empty cells are ignored and errors propagate.
    Direct scalar arguments coerce via `to_number`. Applies Excel KB 78113
    close-to-zero snapping to the running total before dividing by the count:
    numeric/date addends, reference `TRUE` cells, and coerced direct arguments
    update the last-addition reference total, whereas reference `FALSE` and
    text cells increment the count without performing a trailing `+ 0.0`
    addition (matching live Excel). Returns `#DIV/0!` when no values are
    counted.
    """
    total = 0.0
    prev = 0.0
    count = 0
    for arg in args:
        grid = Grid.wrap(arg)
        if grid is not None:
            for cell in grid.iter_raw():
                if isinstance(cell, XlError):
                    return cell
                if cell is None:
                    continue
                if isinstance(cell, bool):
                    if cell:
                        prev = total
                        total += 1.0
                    count += 1
                elif isinstance(cell, str):
                    count += 1
                elif isinstance(cell, numbers.Real):
                    prev = total
                    total += float(cell)
                    count += 1
                elif isinstance(cell, (date, time)):
                    number = to_number(cell)
                    if isinstance(number, XlError):
                        return number
                    prev = total
                    total += float(number)
                    count += 1
            continue
        number = to_number(arg)
        if isinstance(number, XlError):
            return number
        prev = total
        total += float(number)
        count += 1
    if count == 0:
        return XlError.DIV
    return float(snap_close_to_zero(total, prev) / count)


def min_cells(*args: CellValue) -> float | XlError:
    """Return the minimum of numeric cells."""
    found = False
    current = 0.0
    for value in _iter_aggregate_numbers(*args):
        if isinstance(value, XlError):
            return value
        if not found or value < current:
            current = value
            found = True
    if not found:
        return 0.0
    return current


def max_cells(*args: CellValue) -> float | XlError:
    """Return the maximum of numeric cells."""
    found = False
    current = 0.0
    for value in _iter_aggregate_numbers(*args):
        if isinstance(value, XlError):
            return value
        if not found or value > current:
            current = value
            found = True
    if not found:
        return 0.0
    return current


def count_cells(*args: CellValue) -> int:
    """Count numbers (Excel `COUNT`).

    Range/array arguments count only numeric cells. Direct arguments also count
    booleans and numeric text (`COUNT(1, "2", TRUE)` is 3). Errors and omitted
    arguments are never counted, and never propagate.
    """
    count = 0
    for arg in args:
        grid = Grid.wrap(arg)
        if grid is not None:
            count += sum(
                1
                for cell in grid.iter_raw()
                if isinstance(cell, numbers.Real) and not isinstance(cell, bool)
            )
        elif arg is not None and not isinstance(arg, XlError):
            count += not isinstance(to_number(arg), XlError)
    return count


def counta_cells(*args: CellValue) -> int:
    """Count non-empty values (Excel `COUNTA`).

    Errors and empty text (`""`) count; only blank cells and omitted arguments
    do not.
    """
    count = 0
    for arg in args:
        grid = Grid.wrap(arg)
        if grid is not None:
            count += sum(1 for cell in grid.iter_raw() if cell is not None)
        elif arg is not None:
            count += 1
    return count


def _round_decimal(number: float, digits: int, rounding: str) -> float:
    """Round `number` to `digits` places after Excel 15-significant-digit normalization."""
    normalized = Decimal(format(number, ".15g"))
    if not normalized.is_finite() or digits > 308:
        return number
    if digits < -308:
        return 0.0
    factor = Decimal(10) ** digits
    shifted = normalized * factor
    result = float(shifted.to_integral_value(rounding=rounding) / factor)
    return 0.0 if result == 0.0 else result


def round_number(number: CellValue, num_digits: CellValue) -> float | XlError:
    """Round a number to the given number of digits (Excel `ROUND`).

    Normalizes to 15 significant digits first (matching Excel's rounding
    precision) and rounds halfway cases away from zero (`ROUND(2.5, 0)` is `3`)
    rather than Python's ties-to-even `round`.
    """
    n = to_number(number)
    if isinstance(n, XlError):
        return n
    d = to_number(num_digits)
    if isinstance(d, XlError):
        return d
    return _round_decimal(n, int(d), ROUND_HALF_UP)


def rounddown_number(number: CellValue, num_digits: CellValue) -> float | XlError:
    """Round a number down toward zero to the given number of digits (Excel `ROUNDDOWN`).

    Normalizes to 15 significant digits before truncating toward zero so binary
    floating-point residue slightly below a decimal boundary (such as
    `1.005 * 100`) does not drop an extra unit.
    """
    n = to_number(number)
    if isinstance(n, XlError):
        return n
    d = to_number(num_digits)
    if isinstance(d, XlError):
        return d
    return _round_decimal(n, int(d), ROUND_DOWN)


def npv_cells(rate: CellValue, *values: CellValue) -> float | XlError:
    """Return net present value for a rate and cash flows (Excel `NPV`).

    Cash flows follow `SUM` argument semantics: text, booleans and blanks inside
    references are skipped (they do not occupy a period); direct arguments coerce.
    Ranges with no numeric cells evaluate to `0.0`; omitting cash-flow arguments
    entirely returns `#VALUE!`. After scanning cash-flow arguments for errors,
    a rate of `-1` returns `#DIV/0!` even when every cash-flow cell is skipped.
    """
    r = to_number(rate)
    if isinstance(r, XlError):
        return r
    if not values:
        return XlError.VALUE
    if r == -1:
        for n in _iter_aggregate_numbers(*values):
            if isinstance(n, XlError):
                return n
        return XlError.DIV
    result = 0.0
    for period, n in enumerate(_iter_aggregate_numbers(*values), start=1):
        if isinstance(n, XlError):
            return n
        result += n / ((1 + r) ** period)
    return result


def stdev_cells(*args: CellValue) -> float | XlError:
    """Return sample standard deviation of numeric cells."""
    nums: list[float] = []
    for value in _iter_aggregate_numbers(*args):
        if isinstance(value, XlError):
            return value
        nums.append(value)
    if len(nums) < 2:
        return XlError.DIV
    mean = sum(nums) / len(nums)
    variance = sum((x - mean) ** 2 for x in nums) / (len(nums) - 1)
    return float(variance**0.5)


def _parse_countif_criteria(criteria: str) -> tuple[str | None, str]:
    s = criteria.strip()
    for op in (">=", "<=", "<>", ">", "<", "="):
        if s.startswith(op):
            return (op, s[len(op) :].strip())
    return (None, s)


def _criteria_operand(text: str) -> float | bool | str:
    """Type a criteria operand: a number, a logical (`TRUE`/`FALSE`), else text."""
    number = try_coerce_string_to_float(text)
    if number is not None:
        return number
    upper = text.upper()
    if upper in ("TRUE", "FALSE"):
        return upper == "TRUE"
    return text


def _criteria_equals(cell_value: CellValue, target: float | bool | str) -> bool:
    """Equality criterion: numbers also match numeric text; text honours wildcards."""
    if isinstance(target, str):
        if not isinstance(cell_value, str):
            return False
        if any(ch in target for ch in "*?~"):
            return wildcard_regex(target, anchored=True).match(cell_value) is not None
        return excel_casefold(cell_value) == excel_casefold(target)
    if isinstance(target, bool):
        return isinstance(cell_value, bool) and cell_value == target
    if isinstance(cell_value, bool) or cell_value is None:
        return False
    if isinstance(cell_value, numbers.Real):
        return compare_numbers(float(cell_value), target) == 0
    if isinstance(cell_value, str):
        parsed = try_coerce_string_to_float(cell_value)
        return parsed is not None and compare_numbers(parsed, target) == 0
    return False


def _criteria_orders(cell_value: CellValue, op: str, target: float | bool | str) -> bool:
    """Ordering criterion (`<`, `>`, `<=`, `>=`); never compares across types."""
    if isinstance(target, str):
        if not isinstance(cell_value, str):
            return False
        left_text, right_text = excel_casefold(cell_value), excel_casefold(target)
        cmp = (left_text > right_text) - (left_text < right_text)
    elif isinstance(target, bool):
        if not isinstance(cell_value, bool):
            return False
        cmp = int(cell_value) - int(target)
    else:
        if isinstance(cell_value, bool) or not isinstance(cell_value, numbers.Real):
            return False
        cmp = compare_numbers(float(cell_value), float(target))
    if op == ">":
        return cmp > 0
    if op == "<":
        return cmp < 0
    if op == ">=":
        return cmp >= 0
    return cmp <= 0


def _value_matches_criteria(cell_value: CellValue, criteria: CellValue) -> bool:
    """Excel COUNTIF/AVERAGEIF/SUMIF/SUMIFS criteria matching.

    Equality coerces numeric text (`10` matches `"10"`); ordering never crosses
    types; `"<>x"` is the complement of `"=x"` (so it matches blanks and text);
    `"="` matches only blank cells while `""` also matches empty text. Error
    cells match only an explicit matching error criterion (or `"<>..."`).
    """
    if isinstance(criteria, XlError):
        return cell_value is criteria
    if not isinstance(criteria, str):
        if isinstance(cell_value, XlError):
            return False
        if criteria is None:
            return cell_value is None
        if isinstance(criteria, bool):
            return _criteria_equals(cell_value, criteria)
        if isinstance(criteria, numbers.Real):
            return _criteria_equals(cell_value, float(criteria))
        return _criteria_equals(cell_value, to_string(criteria))

    op, rhs = _parse_countif_criteria(criteria)
    if isinstance(cell_value, XlError):
        rhs_err = XlError.from_text(rhs)
        if op in (None, "="):
            return rhs_err is cell_value
        if op == "<>":
            return rhs_err is not cell_value
        return False

    if op is None or op == "=":
        if rhs == "":
            return cell_value is None or (op is None and cell_value == "")
        return _criteria_equals(cell_value, _criteria_operand(rhs))
    if op == "<>":
        if rhs == "":
            return cell_value is not None
        return not _criteria_equals(cell_value, _criteria_operand(rhs))
    return _criteria_orders(cell_value, op, _criteria_operand(rhs))


def _iter_arg_cells(value: CellValue) -> Iterator[CellValue]:
    """Yield cells from a range/array arg without raising on error sentinels.

    Prefer this over `flatten` for criteria consumers (`COUNTIF` / `AVERAGEIF`)
    so embedded exports still skip Excel error cells when `export_runtime.values.flatten`
    raises at the shared `flatten` name.
    """
    grid = Grid.wrap(value)
    if grid is not None:
        for cell in grid.iter_raw():
            yield cast(CellValue, cell)
        return
    yield value


def countif_cells(range_values: CellValue, criteria: CellValue) -> int | XlError:
    """Count cells matching criteria.

    Error cells in the range are skipped (Excel COUNTIF semantics), not
    propagated. Criteria that are themselves an `XlError` propagate.
    """
    if isinstance(criteria, XlError):
        return criteria
    return sum(1 for v in _iter_arg_cells(range_values) if _value_matches_criteria(v, criteria))


def averageif_cells(
    range_values: CellValue,
    criteria: CellValue,
    average_range: CellValue | None = None,
) -> float | XlError:
    """Return the average of `average_range` cells whose `range_values` cell matches `criteria`.

    Follows Excel AVERAGEIF: `average_range` defaults to `range_values`; only
    numbers are included in the average (text, booleans, and blanks in matched
    cells are skipped, not coerced); errors in rows that do not match are
    ignored, while an error in a matched average cell propagates. Returns
    `#DIV/0!` when no matched cell is numeric. An `XlError` criteria propagates.

    Args:
        range_values: Cells tested against `criteria`.
        criteria: Value or criteria string, as for `COUNTIF`.
        average_range: Cells to average. Must have the same shape as `range_values`.

    Returns:
        The arithmetic mean of matched numeric cells, `#DIV/0!` if none, or
        the first error found in a matched average cell.

    Raises:
        NotImplementedError: If `average_range` has a different shape from
            `range_values`. Excel resizes it from its top-left cell, which
            changes the formula's precedents; that is not supported.
    """
    if isinstance(criteria, XlError):
        return criteria
    crit_grid = _as_grid(range_values)
    avg_grid = crit_grid if average_range is None else _as_grid(average_range)
    crit_shape = (crit_grid.nrows, crit_grid.ncols)
    avg_shape = (avg_grid.nrows, avg_grid.ncols)
    if crit_shape != avg_shape:
        raise NotImplementedError(
            f"AVERAGEIF average_range shape {avg_shape} differs from range shape {crit_shape}; "
            "Excel's average_range resizing is not supported"
        )
    total = 0.0
    count = 0
    for index0 in range(crit_grid.size):
        crit_val = cast(CellValue, crit_grid.at_flat(index0))
        if not _value_matches_criteria(crit_val, criteria):
            continue
        value = crit_val if average_range is None else cast(CellValue, avg_grid.at_flat(index0))
        if isinstance(value, XlError):
            return value
        if isinstance(value, numbers.Real) and not isinstance(value, bool):
            total += float(value)
            count += 1
    if count == 0:
        return XlError.DIV
    return total / count


def sumif_cells(
    range_values: CellValue,
    criteria: CellValue,
    sum_range: CellValue | None = None,
) -> float | XlError:
    """Return the sum of `sum_range` cells whose `range_values` cell matches `criteria`.

    Follows Excel SUMIF: `sum_range` defaults to `range_values`; only numbers are
    added (text, booleans and blanks in matched cells are skipped, not
    coerced); errors in rows that do not match are ignored, while an error in a
    matched sum cell propagates. An `XlError` criteria propagates.

    Args:
        range_values: Cells tested against `criteria`.
        criteria: Value or criteria string, as for `COUNTIF`.
        sum_range: Cells to add. Must have the same shape as `range_values`.

    Returns:
        The sum, or the first error found in a matched sum cell.

    Raises:
        NotImplementedError: If `sum_range` has a different shape from
            `range_values`. Excel resizes it from its top-left cell, which
            changes the formula's precedents; that is not supported.
    """
    if isinstance(criteria, XlError):
        return criteria
    crit_grid = _as_grid(range_values)
    sum_grid = crit_grid if sum_range is None else _as_grid(sum_range)
    crit_shape = (crit_grid.nrows, crit_grid.ncols)
    sum_shape = (sum_grid.nrows, sum_grid.ncols)
    if crit_shape != sum_shape:
        raise NotImplementedError(
            f"SUMIF sum_range shape {sum_shape} differs from range shape {crit_shape}; "
            "Excel's sum_range resizing is not supported"
        )
    total = 0.0
    for index0 in range(crit_grid.size):
        crit_val = cast(CellValue, crit_grid.at_flat(index0))
        if not _value_matches_criteria(crit_val, criteria):
            continue
        value = crit_val if sum_range is None else cast(CellValue, sum_grid.at_flat(index0))
        added = _add_matched_sum_cell(total, value)
        if isinstance(added, XlError):
            return added
        total = added
    return total


def sumifs_cells(sum_range: CellValue, *criteria_pairs: CellValue) -> float | XlError:
    """Return the sum of `sum_range` cells whose position matches every criteria pair.

    Follows Excel SUMIFS: a cell is added only when each `criteria_range` cell
    at the same position matches its criteria. Only numbers are added (text,
    booleans and blanks are skipped); errors in unmatched positions are
    ignored, while an error in a matched sum cell propagates. An error-valued
    criterion matches cells holding that same error rather than propagating.
    Unlike SUMIF, ranges whose shape differs from `sum_range` give `#VALUE!`:
    Excel does not resize them.

    Cells are read lazily: criteria ranges stop at the first pair that fails
    for a position, and the sum cell is read only for matching positions.

    Args:
        sum_range: Cells to add.
        *criteria_pairs: Alternating `criteria_range, criteria` arguments, at
            least one pair.

    Returns:
        The sum, the first error found in a matched sum cell, or `#VALUE!` for
        bad arity or mismatched shapes.
    """
    if not criteria_pairs or len(criteria_pairs) % 2:
        return XlError.VALUE
    criteria = criteria_pairs[1::2]
    sum_grid = _as_grid(sum_range)
    shape = (sum_grid.nrows, sum_grid.ncols)
    crit_grids = [_as_grid(rng) for rng in criteria_pairs[0::2]]
    if any((grid.nrows, grid.ncols) != shape for grid in crit_grids):
        return XlError.VALUE
    pairs = list(zip(crit_grids, criteria, strict=True))
    total = 0.0
    for index0 in _positions_matching_all(sum_grid.size, pairs):
        added = _add_matched_sum_cell(total, cast(CellValue, sum_grid.at_flat(index0)))
        if isinstance(added, XlError):
            return added
        total = added
    return total


def _positions_matching_all(
    size: int,
    pairs: list[tuple[Grid, CellValue]],
) -> Iterator[int]:
    """Yield flat positions where every `(grid, criteria)` pair matches.

    Stops checking a position at the first pair that fails, so later criteria
    ranges are not read for rejected positions.
    """
    for index0 in range(size):
        if all(
            _value_matches_criteria(cast(CellValue, grid.at_flat(index0)), criterion)
            for grid, criterion in pairs
        ):
            yield index0


def _add_matched_sum_cell(total: float, value: CellValue) -> float | XlError:
    """Add a matched SUMIF/SUMIFS cell: numbers add, errors propagate, others skip."""
    if isinstance(value, XlError):
        return value
    if isinstance(value, numbers.Real) and not isinstance(value, bool):
        return total + float(value)
    return total


def _as_grid(value: CellValue) -> Grid:
    """Wrap a range/array argument, treating a scalar as a 1x1 grid."""
    grid = Grid.wrap(value)
    return grid if grid is not None else Grid(1, 1, None, [[value]])


def large_kth(array: CellValue, k: CellValue) -> float | XlError:
    """Return the k-th largest numeric value."""
    kk = to_number(k)
    if isinstance(kk, XlError):
        return kk
    kth = int(kk)
    if kth < 1:
        return XlError.NUM
    nums: list[float] = []
    for v in flatten(array):
        if isinstance(v, XlError):
            return v
        if v is None or isinstance(v, bool):
            continue
        if isinstance(v, numbers.Real) and not isinstance(v, bool):
            nums.append(float(v))
    if kth > len(nums):
        return XlError.NUM
    nums.sort(reverse=True)
    return float(nums[kth - 1])


def rank_number(number: CellValue, ref: CellValue, order: CellValue = 0) -> int | XlError:
    """Return the rank of a number within a reference range."""
    nn = to_number(number)
    if isinstance(nn, XlError):
        return nn
    oo = to_number(order)
    if isinstance(oo, XlError):
        return oo
    ascending = int(oo) != 0
    nums: list[float] = []
    for v in flatten(ref):
        if isinstance(v, XlError):
            return v
        if v is None or isinstance(v, bool):
            continue
        if isinstance(v, numbers.Real) and not isinstance(v, bool):
            nums.append(float(v))
    if nn not in nums:
        return XlError.NA
    if ascending:
        return 1 + sum(1 for v in nums if v < nn)
    return 1 + sum(1 for v in nums if v > nn)


def normdist_value(
    x: CellValue,
    mean: CellValue,
    standard_dev: CellValue,
    cumulative: CellValue,
) -> float | XlError:
    """Return the normal distribution value."""
    xx = to_number(x)
    if isinstance(xx, XlError):
        return xx
    mm = to_number(mean)
    if isinstance(mm, XlError):
        return mm
    sd = to_number(standard_dev)
    if isinstance(sd, XlError):
        return sd
    if sd <= 0:
        return XlError.NUM
    cc = to_bool(cumulative)
    if isinstance(cc, XlError):
        return cc
    z = (xx - mm) / sd
    if cc:
        return 0.5 * (1.0 + math.erf(z / math.sqrt(2.0)))
    return (1.0 / (sd * math.sqrt(2.0 * math.pi))) * math.exp(-0.5 * z * z)


def abs_number(*args: CellValue) -> float | XlError:
    """Return the absolute value of a number (Excel ``ABS``)."""
    if len(args) != 1:
        return XlError.VALUE
    n = to_number(args[0])
    if isinstance(n, XlError):
        return n
    return float(abs(n))


def exp_number(*args: CellValue) -> float | XlError:
    """Return e raised to the power of a number (Excel ``EXP``)."""
    if len(args) != 1:
        return XlError.VALUE
    n = to_number(args[0])
    if isinstance(n, XlError):
        return n
    try:
        return float(math.exp(n))
    except OverflowError:
        return XlError.NUM
