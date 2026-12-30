"""Static, symbolic, constraint-based, and cached `HLOOKUP`/`VLOOKUP` index narrowing.

`HLOOKUP` and `VLOOKUP` only ever read the lookup table's key line (first row
or column) and the 1-based result line(s) selected by argument 3
(`row_index_num` / `col_index_num`). This module resolves non-literal index
arguments to small finite sets of positive integer line indices so table
extraction can skip unread lines before materializing cells (#1171).

Three resolution tiers are applied in order, with a sound conservative fallback
(`None` -> keep the full table) whenever an index cannot be bounded:

1. **Tier A (purely static / symbolic):** numeric literals, constant folding,
   address/shape intrinsics (`ROW`/`COLUMN`/`ROWS`/`COLUMNS`), exact rational
   affine cancellation across formula chains (e.g. `F$4 - Existing_Debt!$B$8 + 4`
   where both trace to `Existing_Debt!$B$7 + k`), and finite branch value sets
   (`IF`, `IFS`, `CHOOSE`, `SWITCH`, `IFERROR`, `IFNA`). Always sound without
   user constraints and mirrored directly by `graph_consistency.py`.
2. **Tier B (`dynamic_refs`):** when Tier A leaves unresolved cell variables
   or non-affine constructs (such as `MATCH`), substitutes leaf constraints
   from `DynamicRefConfig.cell_type_env` (and `blank_rects`) or delegates to
   `dynamic_refs` numeric domain inference without ever raising
   `DynamicRefError`.
3. **Tier C (`use_cached_dynamic_refs`):** when enabled and earlier tiers did
   not bound the index, evaluates the symbolic form or AST against cached
   workbook values.
"""

from __future__ import annotations

import contextlib
import math
import re
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from decimal import ROUND_UP
from fractions import Fraction
from itertools import product
from typing import TYPE_CHECKING, Protocol, cast

from fastpyxl.utils.cell import column_index_from_string, coordinate_from_string

from excel_grapher.core.address_keys import format_key, normalize_key, parse_address
from excel_grapher.core.addressing import EXCEL_MAX_COL, EXCEL_MAX_ROW
from excel_grapher.core.cell_types import CellType, leaves_missing_cell_type_constraints
from excel_grapher.core.coercions import to_number, try_coerce_string_to_float
from excel_grapher.core.excel_function_names import normalize_excel_function_name
from excel_grapher.core.expr_eval import Unsupported, evaluate_expr
from excel_grapher.core.formula_ast import (
    AstNode,
    BinaryOpNode,
    BoolNode,
    CellRefNode,
    EmptyArgNode,
    ErrorNode,
    FormulaParseError,
    FunctionCallNode,
    NumberNode,
    RangeNode,
    StringNode,
    UnaryOpNode,
    WholeColumnNode,
    WholeRowNode,
    bind_axes,
    resolve_cell_ref,
    resolve_whole_column_ref,
    resolve_whole_row_ref,
)
from excel_grapher.core.formula_ast import (
    parse as parse_ast,
)
from excel_grapher.core.grid import Grid
from excel_grapher.core.lookup_funcs import match_cells
from excel_grapher.core.math_funcs import _round_decimal, round_number, rounddown_number
from excel_grapher.core.types import CellValue, FormulaValue, XlError

from .blank_ranges import BlankRangeRect, address_in_blank_ranges
from .parser import (
    _LOOKUP_LINE_FN_NAMES,
    _POSITIVE_NUMBER_LITERAL_RE,
    DEFAULT_MAX_RANGE_CELLS,
    FormulaNormalizer,
    _find_function_calls_with_spans,
    _strip_wrapping_paren_span,
    _top_level_arg_spans,
)

if TYPE_CHECKING:
    from .dynamic_refs import DynamicRefConfig
    from .type_analysis_cache import TypeAnalysisCache

MAX_LOOKUP_INDEX_BRANCHES = 32
"""Default cap on distinct symbolic branches or resolved lookup line indices."""

_MAX_AFFINE_TERMS = 16
"""Maximum distinct cell variables tracked in a single affine expression."""

_MAX_AST_DEPTH = 64
"""Maximum AST recursion depth inside one formula's symbolic evaluation."""

_MAX_CELL_CHAIN_WALK = 2000
"""Maximum cells pre-walked along a formula chain before bailing out."""

_POS_SENSITIVE_RE = re.compile(r"\b(?:ROW|COLUMN)\s*\(\s*\)", re.IGNORECASE)
_ZERO = Fraction(0)
_ONE = Fraction(1)
_HUNDRED = Fraction(100)


@dataclass(frozen=True, slots=True)
class LookupIndexContext:
    """Build-time lookup narrowing configuration stored on `DependencyGraph`.

    Enables `graph_consistency.py` to re-resolve `HLOOKUP`/`VLOOKUP` index
    arguments using the exact same tiers and expansion budget that
    `create_dependency_graph` used during extraction.
    """

    dynamic_refs: DynamicRefConfig | None = None
    use_cached_dynamic_refs: bool = False
    blank_rects: tuple[BlankRangeRect, ...] = ()
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS
    cached_formula_values: Mapping[str, object] = field(default_factory=dict)


class _LookupRefWalkProtocol(Protocol):
    """Minimal ref-walk interface shared by `DynamicRefWalkContext` and graph replay."""

    shared_cell_type_cache: dict[str, CellType]

    def cell_formula(self, addr: str) -> str | None: ...

    def cell_ast(self, addr: str) -> AstNode | None: ...

    def refs_in_formula_without_dynamic(self, formula_str: str, sheet_of_cell: str) -> set[str]: ...

    def argument_subgraph_refs(
        self, argument_addrs: Iterable[str]
    ) -> tuple[set[str], set[str]]: ...


@dataclass(frozen=True, slots=True)
class _AffineExpr:
    """Exact rational affine form `const + sum(coeff_i * cell_i)`."""

    const: Fraction
    terms: tuple[tuple[str, Fraction], ...] = ()

    @property
    def is_const(self) -> bool:
        return not self.terms

    @staticmethod
    def constant(value: Fraction) -> _AffineExpr:
        return _AffineExpr(const=value)

    @staticmethod
    def var(addr: str) -> _AffineExpr:
        return _AffineExpr(const=_ZERO, terms=((addr, _ONE),))

    def neg(self) -> _AffineExpr:
        return _AffineExpr(
            const=-self.const,
            terms=tuple((k, -c) for k, c in self.terms),
        )

    def scale(self, factor: Fraction) -> _AffineExpr:
        if factor == _ZERO:
            return _AFFINE_ZERO
        return _AffineExpr(
            const=self.const * factor,
            terms=tuple((k, c * factor) for k, c in self.terms),
        )

    def add(self, other: _AffineExpr, *, sign: int = 1) -> _AffineExpr | None:
        if not self.terms and not other.terms:
            return _AffineExpr(const=self.const + sign * other.const)
        merged: dict[str, Fraction] = dict(self.terms)
        for k, c in other.terms:
            nv = merged.get(k, _ZERO) + (c if sign == 1 else -c)
            if nv == _ZERO:
                merged.pop(k, None)
            else:
                merged[k] = nv
        if len(merged) > _MAX_AFFINE_TERMS:
            return None
        return _AffineExpr(
            const=self.const + sign * other.const,
            terms=tuple(sorted(merged.items())),
        )

    def mul(self, other: _AffineExpr) -> _AffineExpr | None:
        if self.is_const:
            return other.scale(self.const)
        if other.is_const:
            return self.scale(other.const)
        return None

    def div(self, other: _AffineExpr) -> _AffineExpr | None:
        if not other.is_const or other.const == _ZERO:
            return None
        return self.scale(_ONE / other.const)


_AFFINE_ZERO = _AffineExpr(const=_ZERO)
_AFFINE_ONE = _AffineExpr(const=_ONE)
_SymbolicSet = frozenset[_AffineExpr]


def _number_to_fraction(value: object) -> Fraction | None:
    if isinstance(value, bool):
        return _ONE if value else _ZERO
    if isinstance(value, int):
        return Fraction(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return None
        return Fraction(str(value))
    return None


def _ast_has_cell_or_range_ref(node: AstNode) -> bool:
    """Return True if `node` contains any cell, range, or volatile call."""
    match node:
        case CellRefNode() | RangeNode() | WholeColumnNode() | WholeRowNode():
            return True
        case UnaryOpNode(operand=operand):
            return _ast_has_cell_or_range_ref(operand)
        case BinaryOpNode(left=left, right=right):
            return _ast_has_cell_or_range_ref(left) or _ast_has_cell_or_range_ref(right)
        case FunctionCallNode(args=args):
            name = normalize_excel_function_name(node.name)
            if name in {"ROW", "COLUMN", "ROWS", "COLUMNS"}:
                return False
            if name in {"RAND", "RANDBETWEEN", "RANDARRAY", "NOW", "TODAY", "OFFSET", "INDIRECT"}:
                return True
            return any(_ast_has_cell_or_range_ref(arg) for arg in args)
        case _:
            return False


def _collect_direct_cell_refs_for_chain(node: AstNode, *, anchor: str) -> list[str]:
    """Collect cell addresses needed to evaluate `node` along linear arithmetic chains.

    Skips `IF`/`IFS`/`CHOOSE`/`SWITCH` condition arguments so pre-walking never
    traverses unrelated condition subgraphs.
    """
    out: list[str] = []
    stack: list[AstNode] = [node]
    while stack:
        cur = stack.pop()
        match cur:
            case CellRefNode():
                with contextlib.suppress(ValueError):
                    out.append(normalize_key(resolve_cell_ref(cur, anchor)))
            case UnaryOpNode(operand=operand):
                stack.append(operand)
            case BinaryOpNode(left=left, right=right):
                if cur.op in {"+", "-", "*", "/"}:
                    stack.append(right)
                    stack.append(left)
            case FunctionCallNode(args=args):
                name = normalize_excel_function_name(cur.name)
                if name == "IF" and len(args) in (2, 3):
                    stack.append(args[1])
                    if len(args) == 3:
                        stack.append(args[2])
                elif name == "IFS" and len(args) >= 2 and len(args) % 2 == 0:
                    for i in range(1, len(args), 2):
                        stack.append(args[i])
                elif name == "CHOOSE" and len(args) >= 2:
                    for arg in args[1:]:
                        stack.append(arg)
                elif name == "SWITCH" and len(args) >= 3:
                    pair_args = args[1:]
                    if len(pair_args) % 2 == 1:
                        stack.append(pair_args[-1])
                        pair_args = pair_args[:-1]
                    for i in range(1, len(pair_args), 2):
                        stack.append(pair_args[i])
                elif name in {"IFERROR", "IFNA"} and len(args) == 2:
                    stack.append(args[0])
                    stack.append(args[1])
                elif name == "SUM":
                    if all(
                        not isinstance(a, RangeNode | WholeColumnNode | WholeRowNode) for a in args
                    ):
                        stack.extend(args)
            case _:
                pass
    return out


def _round_half_away_from_zero(value: Fraction, digits: int) -> Fraction | None:
    res = round_number(float(value), digits)
    return None if isinstance(res, XlError) else _number_to_fraction(res)


def _round_toward_zero(value: Fraction, digits: int) -> Fraction | None:
    res = rounddown_number(float(value), digits)
    return None if isinstance(res, XlError) else _number_to_fraction(res)


def _round_away_from_zero(value: Fraction, digits: int) -> Fraction | None:
    return _number_to_fraction(_round_decimal(float(value), digits, ROUND_UP))


def _cached_eval_match(args: list[CellValue]) -> FormulaValue:
    if len(args) not in (2, 3):
        return XlError.VALUE
    match_type: CellValue = args[2] if len(args) == 3 else 1
    return match_cells(args[0], args[1], match_type)


def _cached_eval_choose(args: list[CellValue]) -> FormulaValue:
    if len(args) < 2:
        return XlError.VALUE
    idx_num = to_number(args[0])
    if isinstance(idx_num, XlError):
        return idx_num
    idx = int(idx_num)
    if idx < 1 or idx >= len(args):
        return XlError.VALUE
    return args[idx]


def _cached_eval_iferror(args: list[CellValue]) -> FormulaValue:
    if len(args) != 2:
        return XlError.VALUE
    return args[1] if isinstance(args[0], XlError) else args[0]


def _cached_eval_ifna(args: list[CellValue]) -> FormulaValue:
    if len(args) != 2:
        return XlError.VALUE
    return args[1] if args[0] is XlError.NA else args[0]


def _cached_eval_int(args: list[CellValue]) -> FormulaValue:
    if len(args) != 1:
        return XlError.VALUE
    n = to_number(args[0])
    return n if isinstance(n, XlError) else float(math.floor(n))


def _cached_eval_trunc(args: list[CellValue]) -> FormulaValue:
    if len(args) not in (1, 2):
        return XlError.VALUE
    digits: CellValue = args[1] if len(args) == 2 else 0
    return rounddown_number(args[0], digits)


def _cached_eval_round(args: list[CellValue]) -> FormulaValue:
    if len(args) != 2:
        return XlError.VALUE
    return round_number(args[0], args[1])


def _cached_eval_rounddown(args: list[CellValue]) -> FormulaValue:
    if len(args) != 2:
        return XlError.VALUE
    return rounddown_number(args[0], args[1])


def _cached_eval_roundup(args: list[CellValue]) -> FormulaValue:
    if len(args) != 2:
        return XlError.VALUE
    n = to_number(args[0])
    if isinstance(n, XlError):
        return n
    d = to_number(args[1])
    if isinstance(d, XlError):
        return d
    return _round_decimal(n, int(d), ROUND_UP)


def _cached_eval_mod(args: list[CellValue]) -> FormulaValue:
    if len(args) != 2:
        return XlError.VALUE
    a = to_number(args[0])
    if isinstance(a, XlError):
        return a
    b = to_number(args[1])
    if isinstance(b, XlError):
        return b
    if b == 0:
        return XlError.DIV
    return a - b * math.floor(a / b)


def _cached_eval_rows(args: list[CellValue]) -> FormulaValue:
    if len(args) != 1:
        return XlError.VALUE
    grid = Grid.wrap(args[0])
    return 1 if grid is None else grid.nrows


def _cached_eval_columns(args: list[CellValue]) -> FormulaValue:
    if len(args) != 1:
        return XlError.VALUE
    grid = Grid.wrap(args[0])
    return 1 if grid is None else grid.ncols


_CACHED_EVAL_FUNCTIONS: dict[str, Callable[[list[CellValue]], FormulaValue]] = {
    "MATCH": _cached_eval_match,
    "CHOOSE": _cached_eval_choose,
    "IFERROR": _cached_eval_iferror,
    "IFNA": _cached_eval_ifna,
    "INT": _cached_eval_int,
    "TRUNC": _cached_eval_trunc,
    "ROUND": _cached_eval_round,
    "ROUNDDOWN": _cached_eval_rounddown,
    "ROUNDUP": _cached_eval_roundup,
    "MOD": _cached_eval_mod,
    "ROWS": _cached_eval_rows,
    "COLUMNS": _cached_eval_columns,
}


def _combine_binary(
    left: _SymbolicSet,
    right: _SymbolicSet,
    op: str,
    *,
    max_branches: int,
) -> _SymbolicSet | None:
    if not left or not right:
        return frozenset()
    if len(left) * len(right) > max_branches:
        return None
    out: set[_AffineExpr] = set()
    for a in left:
        for b in right:
            res: _AffineExpr | None
            if op == "+":
                res = a.add(b, sign=1)
            elif op == "-":
                res = a.add(b, sign=-1)
            elif op == "*":
                res = a.mul(b)
            elif op == "/":
                res = a.div(b)
            elif op == "^":
                if not a.is_const or not b.is_const:
                    return None
                if b.const.denominator == 1 and abs(b.const.numerator) <= 32:
                    if a.const == _ZERO and b.const < _ZERO:
                        return None
                    res = _AffineExpr.constant(a.const**b.const.numerator)
                else:
                    try:
                        val = float(a.const) ** float(b.const)
                    except (OverflowError, ValueError, ZeroDivisionError):
                        return None
                    frac = _number_to_fraction(val)
                    if frac is None:
                        return None
                    res = _AffineExpr.constant(frac)
            elif op in {"=", "<>", "<", "<=", ">", ">="}:
                if not a.is_const or not b.is_const:
                    return None
                if op == "=":
                    ok = a.const == b.const
                elif op == "<>":
                    ok = a.const != b.const
                elif op == "<":
                    ok = a.const < b.const
                elif op == "<=":
                    ok = a.const <= b.const
                elif op == ">":
                    ok = a.const > b.const
                else:
                    ok = a.const >= b.const
                res = _AFFINE_ONE if ok else _AFFINE_ZERO
            else:
                return None
            if res is None:
                return None
            out.add(res)
            if len(out) > max_branches:
                return None
    return frozenset(out)


def _positive_ints_from_symbolic(
    sym: _SymbolicSet,
    *,
    max_branches: int,
) -> tuple[frozenset[int] | None, bool]:
    """Extract positive integer indices if every affine element is constant.

    Returns:
        `(indices, is_statically_determined)`. When every element in `sym` is
        constant, `is_statically_determined` is `True`; if there are no
        positive integers (e.g. literal `0` or `-1`), `indices` is `None` so
        callers keep the conservative full table.
    """
    if not sym:
        return None, True
    if not all(expr.is_const for expr in sym):
        return None, False
    indices = frozenset(int(expr.const) for expr in sym if int(expr.const) >= 1)
    if not indices or len(indices) > max_branches:
        return None, True
    return indices, True


def _finite_fractions_from_cell_type(
    ct: CellType,
    *,
    max_branches: int,
) -> list[Fraction] | None:
    """Return finite numeric values allowed by `ct`, or `None` if unbounded."""
    if ct.real_interval is not None:
        return None
    if ct.enum is None and ct.interval is None:
        return None

    out: list[Fraction] = []
    seen: set[Fraction] = set()

    if ct.enum is not None:
        for raw in ct.enum.values:
            if raw is None:
                frac: Fraction | None = _ZERO
            elif isinstance(raw, str):
                num = try_coerce_string_to_float(raw)
                frac = _number_to_fraction(num) if num is not None else None
                if frac is None:
                    # Non-numeric string raises #VALUE! in lookup index arithmetic.
                    continue
            else:
                frac = _number_to_fraction(raw)
                if frac is None:
                    return None
            if frac not in seen:
                seen.add(frac)
                out.append(frac)
                if len(out) > max_branches:
                    return None

    if ct.interval is not None:
        lo = ct.interval.min
        hi = ct.interval.max
        if lo is None or hi is None or hi < lo or (hi - lo + 1) > max_branches:
            return None
        for v in range(lo, hi + 1):
            frac_v = Fraction(v)
            if frac_v not in seen:
                seen.add(frac_v)
                out.append(frac_v)
                if len(out) > max_branches:
                    return None

    return out


class LookupIndexResolver:
    """Memoized resolver for `HLOOKUP`/`VLOOKUP` index expressions.

    Instantiate once per dependency-graph build (or consistency check) so
    per-cell symbolic affine forms and repeated index expressions are cached
    across all formulas.
    """

    def __init__(
        self,
        *,
        get_cell_ast: Callable[[str], AstNode | None] | None = None,
        is_formula_cell: Callable[[str], bool] | None = None,
        dynamic_refs: DynamicRefConfig | None = None,
        use_cached_dynamic_refs: bool = False,
        resolve_cached_value: Callable[[str, str], object | None] | None = None,
        ref_walk: _LookupRefWalkProtocol | None = None,
        normalizer: FormulaNormalizer | None = None,
        named_ranges: Mapping[str, tuple[str, str]] | None = None,
        named_range_ranges: Mapping[str, tuple[str, str, str]] | None = None,
        max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
        type_analysis_cache: TypeAnalysisCache | None = None,
        workbook_sha256: str | None = None,
        blank_rects: Sequence[BlankRangeRect] | None = None,
        max_branches: int = MAX_LOOKUP_INDEX_BRANCHES,
    ) -> None:
        self._get_cell_ast = get_cell_ast
        self._is_formula_cell = is_formula_cell
        self._dynamic_refs = dynamic_refs
        self._use_cached_dynamic_refs = use_cached_dynamic_refs
        self._resolve_cached_value = resolve_cached_value
        self._ref_walk = ref_walk
        self._normalizer = normalizer
        self._named_ranges = named_ranges
        self._named_range_ranges = named_range_ranges
        self._max_range_cells = max_range_cells
        self._type_analysis_cache = type_analysis_cache
        self._workbook_sha256 = workbook_sha256
        self._blank_rects = blank_rects
        self._max_branches = max_branches

        # Memoized cell symbolic forms (None = cyclic / unresolvable).
        self._cell_cache: dict[str, _SymbolicSet | None] = {}
        self._visiting: set[str] = set()
        # Memoized resolved positive index sets by (index_text, sheet, pos_key).
        self._expr_cache: dict[tuple[str, str, str], frozenset[int] | None] = {}
        # Non-None cached formula values observed during Tier C resolution so
        # graph_consistency can replay Tier C even when load_values=False.
        self.cached_formula_values: dict[str, object] = {}

    def resolve_table_arg_spans(
        self,
        formula: str,
        *,
        current_sheet: str,
        current_a1: str,
    ) -> dict[tuple[int, int], tuple[str, frozenset[int]]]:
        """Map qualifying `HLOOKUP`/`VLOOKUP` table spans to `(fn, indices)`.

        Table arguments whose index expression resolves to a small finite set
        of positive integers are included; all others are omitted so callers
        fall back conservatively to expanding the full table.
        """
        if "LOOKUP(" not in formula.upper():
            return {}
        out: dict[tuple[int, int], tuple[str, frozenset[int]]] = {}
        anchor: str | None = None
        for fn, inner, (_call_start, call_end) in _find_function_calls_with_spans(
            formula, _LOOKUP_LINE_FN_NAMES, include_nested=True
        ):
            inner_end = call_end - 1
            inner_start = inner_end - len(inner)
            arg_spans = _top_level_arg_spans(formula, inner_start, inner_end)
            if arg_spans is None or len(arg_spans) not in (3, 4):
                continue
            idx_a, idx_b = arg_spans[2]
            if idx_a >= idx_b:
                continue
            index_text = formula[idx_a:idx_b]

            # Fast path: bare positive numeric literal (zero AST parsing).
            if _POSITIVE_NUMBER_LITERAL_RE.match(index_text):
                idx = int(float(index_text))
                if idx >= 1:
                    out[_strip_wrapping_paren_span(formula, arg_spans[1])] = (
                        fn,
                        frozenset({idx}),
                    )
                continue

            pos_key = current_a1 if _POS_SENSITIVE_RE.search(index_text) else ""
            cache_key = (index_text, current_sheet, pos_key)
            if cache_key in self._expr_cache:
                indices = self._expr_cache[cache_key]
            else:
                if anchor is None:
                    anchor = format_key(current_sheet, current_a1)
                indices = self._resolve_index_text(
                    index_text,
                    current_sheet=current_sheet,
                    anchor=anchor,
                )
                self._expr_cache[cache_key] = indices

            if indices is not None:
                out[_strip_wrapping_paren_span(formula, arg_spans[1])] = (fn, indices)
        return out

    def resolve_static_index_ast(
        self,
        node: AstNode,
        *,
        anchor: str,
    ) -> tuple[frozenset[int] | None, bool]:
        """Resolve an index AST using Tier A (static/symbolic) only.

        Returns:
            `(indices, is_statically_determined)` where `is_statically_determined`
            is `True` if every possible outcome reduced to constants (even if
            all were non-positive like `0` or `-1`, in which case `indices` is
            `None`).
        """
        sym = self._eval_ast(node, anchor=anchor, depth=0)
        if sym is None:
            return None, False
        return _positive_ints_from_symbolic(sym, max_branches=self._max_branches)

    def resolve_index_ast(
        self,
        node: AstNode,
        *,
        anchor: str,
    ) -> frozenset[int] | None:
        """Resolve an index AST through Tiers A, B (`dynamic_refs`), and C (cached)."""
        sym = self._eval_ast(node, anchor=anchor, depth=0)
        if sym is not None:
            indices, is_static = _positive_ints_from_symbolic(sym, max_branches=self._max_branches)
            if is_static:
                return indices

        # Tier B: dynamic_refs constraints (never raises DynamicRefError).
        if self._dynamic_refs is not None:
            if sym is not None:
                from_sym = self._resolve_symbolic_with_dynamic_refs(sym)
                if from_sym is not None:
                    return from_sym
            from_domain = self._resolve_ast_with_dynamic_refs(node, anchor=anchor)
            if from_domain is not None:
                return from_domain

        # Tier C: cached workbook values.
        if self._use_cached_dynamic_refs and self._resolve_cached_value is not None:
            if sym is not None:
                from_cached_sym = self._resolve_symbolic_with_cached_values(sym)
                if from_cached_sym is not None:
                    return from_cached_sym
            return self._resolve_ast_with_cached_values(node, anchor=anchor)

        return None

    def _resolve_index_text(
        self,
        index_text: str,
        *,
        current_sheet: str,
        anchor: str,
    ) -> frozenset[int] | None:
        try:
            ast_node = parse_ast("=" + index_text, anchor=anchor)
        except FormulaParseError:
            if self._normalizer is None:
                return None
            try:
                normalized = self._normalizer.normalize("=" + index_text, current_sheet)
                ast_node = parse_ast(normalized, anchor=anchor)
            except FormulaParseError:
                return None
        return self.resolve_index_ast(ast_node, anchor=anchor)

    # ------------------------------------------------------------------
    # Tier A: Symbolic affine + finite-branch evaluator
    # ------------------------------------------------------------------

    def _prewarm_cell_chain(self, root_addr: str) -> None:
        """Iteratively populate `_cell_cache` bottom-up for deep arithmetic chains."""
        if root_addr in self._cell_cache or self._get_cell_ast is None:
            return
        order: list[str] = []
        seen: set[str] = set()
        # (addr, expanded_children)
        stack: list[tuple[str, bool]] = [(root_addr, False)]
        while stack and len(seen) < _MAX_CELL_CHAIN_WALK:
            addr, expanded = stack.pop()
            if addr in self._cell_cache:
                continue
            if expanded:
                order.append(addr)
                continue
            if addr in seen:
                continue
            seen.add(addr)
            ast = self._get_cell_ast(addr)
            if ast is None:
                continue
            children = _collect_direct_cell_refs_for_chain(ast, anchor=addr)
            if not children:
                order.append(addr)
                continue
            stack.append((addr, True))
            for child in children:
                if child not in self._cell_cache and child not in seen:
                    stack.append((child, False))
        # Evaluate in bottom-up order so deep chains stay O(1) recursion depth.
        for addr in order:
            if addr not in self._cell_cache:
                self._eval_cell(addr)

    def _eval_cell(self, addr: str) -> _SymbolicSet | None:
        if addr in self._cell_cache:
            return self._cell_cache[addr]
        if addr in self._visiting:
            return None
        if self._get_cell_ast is None:
            res: _SymbolicSet = frozenset({_AffineExpr.var(addr)})
            self._cell_cache[addr] = res
            return res

        cell_ast = self._get_cell_ast(addr)
        if cell_ast is None:
            res = frozenset({_AffineExpr.var(addr)})
            self._cell_cache[addr] = res
            return res

        self._visiting.add(addr)
        try:
            evaluated = self._eval_ast(cell_ast, anchor=addr, depth=0)
            saw_cycle = evaluated is None and self._has_cycle_in_refs(cell_ast, anchor=addr)
        finally:
            self._visiting.discard(addr)

        if evaluated is None:
            # If the failure came from hitting a cycle back-edge, do NOT turn
            # `addr` into a cancellable variable.
            if saw_cycle:
                self._cell_cache[addr] = None
                return None
            # Otherwise it's a deterministic non-affine formula cell (e.g. SQRT(A1));
            # represent as its own opaque variable so `B1 - B1 + 3` cancels safely
            # while standalone `B1` still falls back conservatively.
            fallback: _SymbolicSet = frozenset({_AffineExpr.var(addr)})
            self._cell_cache[addr] = fallback
            return fallback

        self._cell_cache[addr] = evaluated
        return evaluated

    def _has_cycle_in_refs(self, node: AstNode, *, anchor: str) -> bool:
        """Return True if any direct reference in `node` is currently active or cyclic."""
        for ref in _collect_direct_cell_refs_for_chain(node, anchor=anchor):
            if ref in self._visiting:
                return True
            if ref in self._cell_cache and self._cell_cache[ref] is None:
                return True
        return False

    def _eval_ast(self, node: AstNode, *, anchor: str, depth: int) -> _SymbolicSet | None:
        if depth > _MAX_AST_DEPTH:
            return None

        match node:
            case NumberNode(value=value):
                frac = _number_to_fraction(value)
                return None if frac is None else frozenset({_AffineExpr.constant(frac)})
            case BoolNode(value=value):
                return frozenset({_AFFINE_ONE if value else _AFFINE_ZERO})
            case StringNode(value=value):
                num = try_coerce_string_to_float(value)
                if num is None:
                    # Non-numeric string raises #VALUE! in lookup index / arithmetic.
                    return frozenset()
                frac = _number_to_fraction(num)
                return None if frac is None else frozenset({_AffineExpr.constant(frac)})
            case ErrorNode():
                return frozenset()
            case EmptyArgNode():
                return frozenset({_AFFINE_ZERO})
            case CellRefNode():
                try:
                    addr = normalize_key(resolve_cell_ref(node, anchor))
                except ValueError:
                    return None
                if addr not in self._cell_cache and not self._visiting:
                    self._prewarm_cell_chain(addr)
                return self._eval_cell(addr)
            case UnaryOpNode(op=op, operand=operand):
                inner = self._eval_ast(operand, anchor=anchor, depth=depth + 1)
                if inner is None:
                    return None
                if op == "+":
                    return inner
                if op == "-":
                    return frozenset(e.neg() for e in inner)
                if op == "%":
                    return frozenset(e.scale(_ONE / _HUNDRED) for e in inner)
                return None
            case BinaryOpNode(op=op, left=left, right=right):
                lv = self._eval_ast(left, anchor=anchor, depth=depth + 1)
                if lv is None:
                    return None
                rv = self._eval_ast(right, anchor=anchor, depth=depth + 1)
                if rv is None:
                    return None
                return _combine_binary(lv, rv, op, max_branches=self._max_branches)
            case FunctionCallNode():
                return self._eval_function(node, anchor=anchor, depth=depth)
            case _:
                return None

    def _eval_function(
        self,
        node: FunctionCallNode,
        *,
        anchor: str,
        depth: int,
    ) -> _SymbolicSet | None:
        name = normalize_excel_function_name(node.name)
        args = node.args

        if name == "NA":
            return frozenset()

        if name == "ROW":
            if len(args) == 0:
                try:
                    _sh, a1 = parse_address(anchor)
                    _col, row = coordinate_from_string(a1)
                except ValueError:
                    return None
                return frozenset({_AffineExpr.constant(Fraction(int(row)))})
            if len(args) == 1 and isinstance(args[0], CellRefNode):
                try:
                    resolved = resolve_cell_ref(args[0], anchor)
                    _sh, a1 = parse_address(resolved)
                    _col, row = coordinate_from_string(a1)
                except ValueError:
                    return None
                return frozenset({_AffineExpr.constant(Fraction(int(row)))})
            return None

        if name == "COLUMN":
            if len(args) == 0:
                try:
                    _sh, a1 = parse_address(anchor)
                    col_s, _row = coordinate_from_string(a1)
                except ValueError:
                    return None
                return frozenset({_AffineExpr.constant(Fraction(column_index_from_string(col_s)))})
            if len(args) == 1 and isinstance(args[0], CellRefNode):
                try:
                    resolved = resolve_cell_ref(args[0], anchor)
                    _sh, a1 = parse_address(resolved)
                    col_s, _row = coordinate_from_string(a1)
                except ValueError:
                    return None
                return frozenset({_AffineExpr.constant(Fraction(column_index_from_string(col_s)))})
            return None

        if name in {"ROWS", "COLUMNS"}:
            if len(args) != 1:
                return None
            return self._eval_shape_intrinsic(name, args[0], anchor=anchor)

        if name == "IF":
            if len(args) not in (2, 3):
                return None
            if not _ast_has_cell_or_range_ref(args[0]):
                cond_val = self._eval_ast(args[0], anchor=anchor, depth=depth + 1)
                if cond_val is not None and cond_val and all(e.is_const for e in cond_val):
                    if all(e.const != _ZERO for e in cond_val):
                        return self._eval_ast(args[1], anchor=anchor, depth=depth + 1)
                    if all(e.const == _ZERO for e in cond_val):
                        if len(args) == 3:
                            return self._eval_ast(args[2], anchor=anchor, depth=depth + 1)
                        return frozenset({_AFFINE_ZERO})
            then_val = self._eval_ast(args[1], anchor=anchor, depth=depth + 1)
            if then_val is None:
                return None
            else_val = (
                self._eval_ast(args[2], anchor=anchor, depth=depth + 1)
                if len(args) == 3
                else frozenset({_AFFINE_ZERO})
            )
            if else_val is None:
                return None
            merged = then_val | else_val
            return merged if len(merged) <= self._max_branches else None

        if name == "IFS":
            if len(args) < 2 or len(args) % 2 != 0:
                return None
            merged_ifs: set[_AffineExpr] = set()
            for i in range(1, len(args), 2):
                val = self._eval_ast(args[i], anchor=anchor, depth=depth + 1)
                if val is None:
                    return None
                merged_ifs.update(val)
                if len(merged_ifs) > self._max_branches:
                    return None
            return frozenset(merged_ifs)

        if name == "CHOOSE":
            if len(args) < 2:
                return None
            choices = args[1:]
            idx_val = (
                self._eval_ast(args[0], anchor=anchor, depth=depth + 1)
                if not _ast_has_cell_or_range_ref(args[0])
                else None
            )
            if idx_val is not None and all(e.is_const for e in idx_val):
                picked: set[_AffineExpr] = set()
                for e in idx_val:
                    k = int(e.const)
                    if 1 <= k <= len(choices):
                        cv = self._eval_ast(choices[k - 1], anchor=anchor, depth=depth + 1)
                        if cv is None:
                            return None
                        picked.update(cv)
                        if len(picked) > self._max_branches:
                            return None
                return frozenset(picked)
            merged_choose: set[_AffineExpr] = set()
            for choice in choices:
                cv = self._eval_ast(choice, anchor=anchor, depth=depth + 1)
                if cv is None:
                    return None
                merged_choose.update(cv)
                if len(merged_choose) > self._max_branches:
                    return None
            return frozenset(merged_choose)

        if name == "SWITCH":
            if len(args) < 3:
                return None
            pair_args = args[1:]
            result_nodes: list[AstNode] = []
            if len(pair_args) % 2 == 1:
                result_nodes.append(pair_args[-1])
                pair_args = pair_args[:-1]
            for i in range(1, len(pair_args), 2):
                result_nodes.append(pair_args[i])
            merged_sw: set[_AffineExpr] = set()
            for res_node in result_nodes:
                rv = self._eval_ast(res_node, anchor=anchor, depth=depth + 1)
                if rv is None:
                    return None
                merged_sw.update(rv)
                if len(merged_sw) > self._max_branches:
                    return None
            return frozenset(merged_sw)

        if name in {"IFERROR", "IFNA"}:
            if len(args) != 2:
                return None
            primary = self._eval_ast(args[0], anchor=anchor, depth=depth + 1)
            if primary is None:
                return None
            fallback = self._eval_ast(args[1], anchor=anchor, depth=depth + 1)
            if fallback is None:
                return None
            merged_err = primary | fallback
            return merged_err if len(merged_err) <= self._max_branches else None

        if name == "SUM":
            if not args:
                return frozenset({_AFFINE_ZERO})
            acc: _SymbolicSet = frozenset({_AFFINE_ZERO})
            for arg in args:
                if isinstance(arg, RangeNode | WholeColumnNode | WholeRowNode):
                    return None
                av = self._eval_ast(arg, anchor=anchor, depth=depth + 1)
                if av is None:
                    return None
                combined = _combine_binary(acc, av, "+", max_branches=self._max_branches)
                if combined is None:
                    return None
                acc = combined
            return acc

        if name in {"ABS", "INT", "TRUNC", "ROUND", "ROUNDDOWN", "ROUNDUP", "MOD", "MIN", "MAX"}:
            return self._eval_constant_math_function(name, args, anchor=anchor, depth=depth)

        return None

    def _eval_shape_intrinsic(
        self,
        name: str,
        arg: AstNode,
        *,
        anchor: str,
    ) -> _SymbolicSet | None:
        try:
            match arg:
                case CellRefNode():
                    return frozenset({_AFFINE_ONE})
                case RangeNode():
                    s1 = resolve_cell_ref(arg.start_ref, anchor)
                    s2 = resolve_cell_ref(arg.end_ref, anchor)
                    sh1, a1 = parse_address(s1)
                    sh2, a2 = parse_address(s2)
                    if sh1 != sh2:
                        return None
                    c1_s, r1 = coordinate_from_string(a1)
                    c2_s, r2 = coordinate_from_string(a2)
                    if name == "ROWS":
                        count = abs(int(r2) - int(r1)) + 1
                    else:
                        count = (
                            abs(column_index_from_string(c2_s) - column_index_from_string(c1_s)) + 1
                        )
                    return frozenset({_AffineExpr.constant(Fraction(count))})
                case WholeColumnNode():
                    _sh, c1_s, c2_s = resolve_whole_column_ref(arg, anchor)
                    if name == "ROWS":
                        count = EXCEL_MAX_ROW
                    else:
                        count = (
                            abs(column_index_from_string(c2_s) - column_index_from_string(c1_s)) + 1
                        )
                    return frozenset({_AffineExpr.constant(Fraction(count))})
                case WholeRowNode():
                    _sh, r1, r2 = resolve_whole_row_ref(arg, anchor)
                    count = abs(r2 - r1) + 1 if name == "ROWS" else EXCEL_MAX_COL
                    return frozenset({_AffineExpr.constant(Fraction(count))})
                case _:
                    return None
        except ValueError:
            return None

    def _eval_constant_math_function(
        self,
        name: str,
        args: Sequence[AstNode],
        *,
        anchor: str,
        depth: int,
    ) -> _SymbolicSet | None:
        arg_vals: list[list[Fraction]] = []
        total_combos = 1
        for arg in args:
            if isinstance(arg, RangeNode | WholeColumnNode | WholeRowNode):
                return None
            sv = self._eval_ast(arg, anchor=anchor, depth=depth + 1)
            if sv is None:
                return None
            if not sv:
                return frozenset()
            if not all(e.is_const for e in sv):
                return None
            consts = [e.const for e in sv]
            total_combos *= len(consts)
            if total_combos > self._max_branches:
                return None
            arg_vals.append(consts)

        out: set[_AffineExpr] = set()
        if name == "ABS":
            if len(arg_vals) != 1:
                return None
            for v in arg_vals[0]:
                out.add(_AffineExpr.constant(abs(v)))
        elif name == "INT":
            if len(arg_vals) != 1:
                return None
            for v in arg_vals[0]:
                out.add(_AffineExpr.constant(Fraction(math.floor(v))))
        elif name == "TRUNC":
            if len(arg_vals) not in (1, 2):
                return None
            digits_list = arg_vals[1] if len(arg_vals) == 2 else [_ZERO]
            for v, d in product(arg_vals[0], digits_list):
                di = int(d)
                if abs(di) > 15:
                    return None
                rt = _round_toward_zero(v, di)
                if rt is None:
                    return None
                out.add(_AffineExpr.constant(rt))
        elif name in {"ROUND", "ROUNDDOWN", "ROUNDUP"}:
            if len(arg_vals) != 2:
                return None
            for v, d in product(arg_vals[0], arg_vals[1]):
                di = int(d)
                if abs(di) > 15:
                    return None
                if name == "ROUND":
                    r = _round_half_away_from_zero(v, di)
                elif name == "ROUNDDOWN":
                    r = _round_toward_zero(v, di)
                else:
                    r = _round_away_from_zero(v, di)
                if r is None:
                    return None
                out.add(_AffineExpr.constant(r))
        elif name == "MOD":
            if len(arg_vals) != 2:
                return None
            for a, b in product(arg_vals[0], arg_vals[1]):
                if b == _ZERO:
                    return None
                out.add(_AffineExpr.constant(a - b * math.floor(a / b)))
        elif name in {"MIN", "MAX"}:
            if not arg_vals:
                return None
            for combo in product(*arg_vals):
                out.add(_AffineExpr.constant(min(combo) if name == "MIN" else max(combo)))
        else:
            return None

        return frozenset(out) if len(out) <= self._max_branches else None

    # ------------------------------------------------------------------
    # Tier B: dynamic_refs constraint integration
    # ------------------------------------------------------------------

    def _resolve_symbolic_with_dynamic_refs(self, sym: _SymbolicSet) -> frozenset[int] | None:
        assert self._dynamic_refs is not None
        from .dynamic_refs import _lookup_cell_type

        env = self._dynamic_refs.cell_type_env
        var_addrs = sorted({addr for expr in sym for addr, _ in expr.terms})
        if not var_addrs:
            return None

        var_domains: list[list[Fraction]] = []
        total_combos = len(sym)
        for addr in var_addrs:
            ct = _lookup_cell_type(env, addr)
            if ct is None:
                if self._blank_rects and address_in_blank_ranges(addr, self._blank_rects):
                    vals: list[Fraction] | None = [_ZERO]
                else:
                    return None
            else:
                vals = _finite_fractions_from_cell_type(ct, max_branches=self._max_branches)
            if vals is None:
                return None
            if not vals:
                continue
            total_combos *= len(vals)
            if total_combos > self._max_branches * 4:
                return None
            var_domains.append(vals)

        if len(var_domains) != len(var_addrs):
            return None

        indices: set[int] = set()
        for assignment in product(*var_domains):
            binding = dict(zip(var_addrs, assignment, strict=True))
            for expr in sym:
                val = expr.const
                for addr, coeff in expr.terms:
                    val += coeff * binding[addr]
                idx = int(val)
                if idx >= 1:
                    indices.add(idx)
                    if len(indices) > self._max_branches:
                        return None
        return frozenset(indices) if indices else None

    def _resolve_ast_with_dynamic_refs(
        self,
        node: AstNode,
        *,
        anchor: str,
    ) -> frozenset[int] | None:
        assert self._dynamic_refs is not None
        from .dynamic_refs import (
            DynamicRefError,
            _blank_rects_for_exact_match,
            _collect_static_addresses_from_ast,
            _FiniteInts,
            _infer_numeric_domain_result,
            expand_leaf_env_to_argument_env,
        )

        try:
            sheet, a1 = parse_address(anchor)
            col_s, row = coordinate_from_string(a1)
            ctx = {"row": int(row), "column": column_index_from_string(col_s)}
            bound_ast = bind_axes(node, anchor)
        except ValueError:
            return None

        env = self._dynamic_refs.cell_type_env
        if self._ref_walk is not None:
            try:
                arg_addrs = _collect_static_addresses_from_ast(
                    bound_ast, max_range_cells=self._max_range_cells
                )
            except (DynamicRefError, ValueError):
                return None
            if arg_addrs:
                all_refs, leaves = self._ref_walk.argument_subgraph_refs(arg_addrs)
                missing_leaves = leaves_missing_cell_type_constraints(leaves, env)
                if self._blank_rects:
                    missing_leaves = {
                        a
                        for a in missing_leaves
                        if not address_in_blank_ranges(a, self._blank_rects)
                    }
                if missing_leaves:
                    return None
                shared = self._ref_walk.shared_cell_type_cache
                if all_refs and all(addr in shared for addr in all_refs):
                    env = shared
                else:
                    try:
                        env = expand_leaf_env_to_argument_env(
                            all_refs,
                            self._ref_walk.cell_formula,
                            self._ref_walk.refs_in_formula_without_dynamic,
                            env,
                            self._dynamic_refs.limits,
                            named_ranges=self._named_ranges,
                            named_range_ranges=self._named_range_ranges,
                            max_range_cells=self._max_range_cells,
                            shared_cell_type_cache=shared,
                            type_analysis_cache=self._type_analysis_cache,
                            workbook_sha256=self._workbook_sha256,
                            get_cell_ast=self._ref_walk.cell_ast,
                            blank_rects=self._blank_rects or None,
                        )
                    except DynamicRefError:
                        return None

        try:
            with _blank_rects_for_exact_match(self._blank_rects):
                inferred = _infer_numeric_domain_result(
                    bound_ast,
                    env,
                    self._dynamic_refs.limits,
                    context=ctx,
                    current_sheet=sheet,
                )
        except DynamicRefError:
            return None

        if inferred.diagnostic is not None or inferred.domain is None:
            return None

        dom = inferred.domain
        if isinstance(dom, _FiniteInts):
            pos = frozenset(v for v in dom.values if v >= 1)
            return pos if pos and len(pos) <= self._max_branches else None

        lo = max(1, dom.lo)
        hi = dom.hi
        if hi < lo or (hi - lo + 1) > self._max_branches:
            return None
        return frozenset(range(lo, hi + 1))

    # ------------------------------------------------------------------
    # Tier C: use_cached_dynamic_refs evaluation
    # ------------------------------------------------------------------

    def _cached_fraction_for_addr(self, addr: str) -> Fraction | None:
        assert self._resolve_cached_value is not None
        try:
            sheet, a1 = parse_address(addr)
        except ValueError:
            return None
        raw = self._resolve_cached_value(sheet, a1)
        if raw is None:
            # Fail closed if we cannot confirm `addr` is a non-formula leaf:
            # a missing formula cache must never be silently coerced to 0.
            if self._is_formula_cell is None or self._is_formula_cell(addr):
                return None
            return _ZERO
        if self._is_formula_cell is not None and self._is_formula_cell(addr):
            self.cached_formula_values[addr] = raw
        if isinstance(raw, str):
            num = try_coerce_string_to_float(raw)
            return _number_to_fraction(num) if num is not None else None
        return _number_to_fraction(raw)

    def _resolve_symbolic_with_cached_values(self, sym: _SymbolicSet) -> frozenset[int] | None:
        var_addrs = {addr for expr in sym for addr, _ in expr.terms}
        if not var_addrs:
            return None
        binding: dict[str, Fraction] = {}
        for addr in var_addrs:
            frac = self._cached_fraction_for_addr(addr)
            if frac is None:
                return None
            binding[addr] = frac
        indices: set[int] = set()
        for expr in sym:
            val = expr.const
            for addr, coeff in expr.terms:
                val += coeff * binding[addr]
            idx = int(val)
            if idx >= 1:
                indices.add(idx)
                if len(indices) > self._max_branches:
                    return None
        return frozenset(indices) if indices else None

    def _resolve_ast_with_cached_values(
        self,
        node: AstNode,
        *,
        anchor: str,
    ) -> frozenset[int] | None:
        assert self._resolve_cached_value is not None
        resolve_cached = self._resolve_cached_value
        is_formula = self._is_formula_cell
        cached_formula_values = self.cached_formula_values
        try:
            _sheet, a1 = parse_address(anchor)
            col_s, row = coordinate_from_string(a1)
            ctx = {"row": int(row), "column": column_index_from_string(col_s)}
            bound_ast = bind_axes(node, anchor)
        except ValueError:
            return None

        missing_cache = False

        def _get_val(addr: str) -> CellValue:
            nonlocal missing_cache
            sh, cell_a1 = parse_address(addr)
            val = resolve_cached(sh, cell_a1)
            norm = normalize_key(addr)
            if val is None:
                if is_formula is None or is_formula(norm):
                    missing_cache = True
            elif is_formula is not None and is_formula(norm):
                cached_formula_values[norm] = val
            return cast(CellValue, val)

        result = evaluate_expr(
            bound_ast,
            get_cell_value=_get_val,
            functions=_CACHED_EVAL_FUNCTIONS,
            max_depth=16,
            context=ctx,
        )
        if missing_cache or isinstance(result, (Unsupported, XlError)):
            return None
        frac = _number_to_fraction(result)
        if frac is None:
            return None
        idx = int(frac)
        return frozenset({idx}) if idx >= 1 else None
