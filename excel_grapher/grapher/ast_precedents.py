"""R1C1 shape-level static precedent compilation and offset instantiation (#1180).

Compiles an axis-preserving formula AST (`excel_grapher.core.formula_ast.AstNode`)
once per interned `(id(formula_ast), sheet, is_array_formula)` into a reusable,
domain-free `ShapePrecedentTemplate`, then instantiates direct cell edges,
compact static range edges, and domain-sensitive conditional guards per cell
instance using pure integer offset arithmetic.

Shared by both `builder.py` (graph extraction) and `graph_consistency.py`
(formula/edge validation) so static precedent semantics have a single source of
truth.
"""

from __future__ import annotations

import math
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from functools import lru_cache
from typing import TYPE_CHECKING, Any
from typing import Literal as TypingLiteral

from fastpyxl.utils.cell import get_column_letter

from excel_grapher.core.address_keys import (
    CellKey,
    RangeKey,
    format_key,
    format_range_key,
    quote_sheet_if_needed,
)
from excel_grapher.core.addressing import (
    EXCEL_MAX_COL,
    EXCEL_MAX_ROW,
    resize_criteria_target_range,
)
from excel_grapher.core.cell_types import CellTypeEnv, normalize_cell_type_env_key
from excel_grapher.core.excel_function_meta import ref_only_function_names
from excel_grapher.core.excel_function_names import normalize_excel_function_name
from excel_grapher.core.formula_ast import (
    AbsoluteAxis,
    AstNode,
    AxisRef,
    BinaryOpNode,
    BoolNode,
    CellRefNode,
    EmptyArgNode,
    FunctionCallNode,
    NumberNode,
    RangeNode,
    StringNode,
    UnaryOpNode,
    WholeColumnNode,
    WholeRowNode,
)
from excel_grapher.core.formula_ast import CellRef as AstCellRef
from excel_grapher.core.range_shorthand import SheetBounds, sheet_used_extent
from excel_grapher.core.types import ExcelRange

from .dependency_provenance import DependencyCause, EdgeProvenance
from .guard import (
    And,
    Arith,
    Compare,
    GuardExpr,
    Literal,
    Neg,
    Not,
    Or,
    and_guard,
    intern_guard,
    or_guard,
)
from .guard import CellRef as GuardCellRef
from .parser import (
    DEFAULT_MAX_RANGE_CELLS,
    _find_function_calls_with_spans,
    criteria_resized_ranges,
    mask_ref_only_function_calls,
    mask_spans,
    mask_string_literals,
    parse_standalone_cell_refs_with_spans,
)

if TYPE_CHECKING:
    from .lookup_index import LookupIndexResolver

# Shared interned provenance singletons for compact range edges and span-free direct refs.
STATIC_RANGE_PROVENANCE = EdgeProvenance(causes=DependencyCause.static_range)
DIRECT_REF_PROVENANCE = EdgeProvenance(causes=DependencyCause.direct_ref)

_REF_ONLY_FN_NAMES = ref_only_function_names()
_DYNAMIC_REF_FN_NAMES = frozenset({"OFFSET", "INDIRECT", "INDEX"})
_LOOKUP_LINE_FN_NAMES = frozenset({"HLOOKUP", "VLOOKUP"})
_CRITERIA_RESIZE_FN_NAMES = frozenset({"SUMIF", "AVERAGEIF"})
_COMPARISON_OPS = frozenset({"<>", "<=", ">=", "=", "<", ">"})
_GUARD_LOGICAL_FNS = frozenset({"AND", "OR", "NOT"})

# Functions that impose array evaluation context on nested conditionals (issue #483).
ARRAY_CONSUMING_FN_NAMES = frozenset(
    {
        "AGGREGATE",
        "AVEDEV",
        "AVERAGE",
        "AVERAGEA",
        "CONCAT",
        "COUNT",
        "COUNTA",
        "DEVSQ",
        "GEOMEAN",
        "HARMEAN",
        "LARGE",
        "MAX",
        "MAXA",
        "MEDIAN",
        "MIN",
        "MINA",
        "MMULT",
        "MODE",
        "MODE.MULT",
        "MODE.SNGL",
        "PERCENTILE",
        "PERCENTILE.EXC",
        "PERCENTILE.INC",
        "PRODUCT",
        "QUARTILE",
        "QUARTILE.EXC",
        "QUARTILE.INC",
        "SMALL",
        "STDEV",
        "STDEV.P",
        "STDEV.S",
        "STDEVA",
        "STDEVP",
        "SUM",
        "SUMPRODUCT",
        "SUMSQ",
        "TEXTJOIN",
        "TRANSPOSE",
        "VAR",
        "VAR.P",
        "VAR.S",
        "VARA",
        "VARP",
    }
)

StaticRangeKind = TypingLiteral[
    "range",
    "whole_column",
    "whole_row",
    "criteria_resized",
    "lookup_lines",
    "lookup_dynamic",
]
DynamicCallKind = TypingLiteral["offset", "indirect", "index_dynamic", "index_literal"]
AddressLeaf = CellRefNode | RangeNode | WholeColumnNode | WholeRowNode


@lru_cache(maxsize=2048)
def _col_letter(col_idx: int) -> str:
    """Cached 1-based column index to uppercase Excel column letter."""
    return str(get_column_letter(col_idx))


@lru_cache(maxsize=512)
def _quoted_sheet(sheet: str) -> str:
    """Cached sheet name quoting for canonical key formatting."""
    return quote_sheet_if_needed(sheet)


def _format_canonical_cell(sheet: str, row: int, col: int) -> CellKey:
    return CellKey(f"{_quoted_sheet(sheet)}!{_col_letter(col)}{row}")


def _format_canonical_range(sheet: str, r1: int, c1: int, r2: int, c2: int) -> RangeKey:
    return RangeKey(f"{_quoted_sheet(sheet)}!{_col_letter(c1)}{r1}:{_col_letter(c2)}{r2}")


# ---------------------------------------------------------------------------
# Relative guard AST (domain-free structural templates)
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class RelativeGuardExpr:
    """Base type for relative, domain-free guard templates."""


@dataclass(frozen=True, slots=True)
class RelativeCellRef(RelativeGuardExpr):
    """Cell reference with per-axis relative/absolute intent."""

    ref: AstCellRef


@dataclass(frozen=True, slots=True)
class RelativeLiteral(RelativeGuardExpr):
    """Literal value preserving exact Python type (`bool` distinct from `int`)."""

    value: Any

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, RelativeLiteral):
            return NotImplemented
        return type(self.value) is type(other.value) and self.value == other.value

    def __hash__(self) -> int:
        return hash((type(self.value), self.value))


@dataclass(frozen=True, slots=True)
class RelativeArith(RelativeGuardExpr):
    """Additive arithmetic (`+` or `-`) inside a comparison operand."""

    left: RelativeGuardExpr
    op: str
    right: RelativeGuardExpr


@dataclass(frozen=True, slots=True)
class RelativeNeg(RelativeGuardExpr):
    """Unary minus inside a comparison operand."""

    operand: RelativeGuardExpr


@dataclass(frozen=True, slots=True)
class RelativeCompare(RelativeGuardExpr):
    """Scalar comparison `left op right`."""

    left: RelativeGuardExpr
    op: str
    right: RelativeGuardExpr


@dataclass(frozen=True, slots=True)
class RelativeNot(RelativeGuardExpr):
    """Logical negation."""

    operand: RelativeGuardExpr


@dataclass(frozen=True, slots=True)
class RelativeAnd(RelativeGuardExpr):
    """Logical conjunction (non-flattening, matching `And` in `IFS`/`SWITCH`)."""

    operands: tuple[RelativeGuardExpr, ...]


@dataclass(frozen=True, slots=True)
class RelativeOr(RelativeGuardExpr):
    """Logical disjunction."""

    operands: tuple[RelativeGuardExpr, ...]


@dataclass(frozen=True, slots=True)
class RelativeConjoin(RelativeGuardExpr):
    """Flattening conjunction (`and_guard(outer, inner)`) applied at instantiation."""

    outer: RelativeGuardExpr
    inner: RelativeGuardExpr


@dataclass(frozen=True, slots=True)
class RelativeDisjoin(RelativeGuardExpr):
    """Flattening disjunction (`or_guard(left, right)`) applied at instantiation."""

    left: RelativeGuardExpr
    right: RelativeGuardExpr


@dataclass(frozen=True, slots=True)
class RelativeChooseBranchGuard(RelativeGuardExpr):
    """Deferred `CHOOSE` branch guard resolved per instance against `cell_type_env`."""

    selector: RelativeGuardExpr
    branch_index: int


# ---------------------------------------------------------------------------
# Template & instantiation records
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class DirectCellTemplate:
    """Precompiled direct cell precedent entry."""

    ref: AstCellRef
    guard: RelativeGuardExpr | None = None


@dataclass(frozen=True, slots=True)
class StaticRangeTemplate:
    """Precompiled static range precedent entry."""

    kind: StaticRangeKind
    leaf: AddressLeaf
    guard: RelativeGuardExpr | None = None
    criteria_leaf: AddressLeaf | None = None
    lookup_selection: tuple[str, int] | None = None
    lookup_dynamic_spec: tuple[str, AstNode] | None = None


@dataclass(frozen=True, slots=True)
class DynamicCallTemplate:
    """Outermost `OFFSET`, `INDIRECT`, or `INDEX` call found in a formula shape."""

    call: FunctionCallNode
    kind: DynamicCallKind
    guard: RelativeGuardExpr | None = None
    arg_cell_refs: tuple[AstCellRef, ...] = ()
    static_subtemplate: ShapePrecedentTemplate | None = None


@dataclass(frozen=True, slots=True)
class ShapePrecedentTemplate:
    """Reusable, domain-free precedent template compiled from an interned AST."""

    direct_cells: tuple[DirectCellTemplate, ...]
    static_ranges: tuple[StaticRangeTemplate, ...]
    dynamic_calls: tuple[DynamicCallTemplate, ...]
    has_dynamic_calls: bool
    has_literal_index: bool
    has_array_if_guards: bool
    has_non_literal_lookup: bool
    has_ref_only_calls: bool
    has_criteria_resize: bool
    is_top_level_conditional: bool


@dataclass(frozen=True, slots=True)
class InstantiatedPrecedents:
    """Per-cell instantiated static direct and compact range precedents."""

    direct_edges: dict[CellKey, tuple[GuardExpr | None, DependencyCause]]
    range_edges: dict[RangeKey, tuple[GuardExpr | None, ExcelRange]]


# ---------------------------------------------------------------------------
# Guard helpers (shared domain check for CHOOSE)
# ---------------------------------------------------------------------------


def is_integer_valued_guard_expr(expr: GuardExpr, cell_type_env: CellTypeEnv | None) -> bool:
    """Return whether `expr` provably holds only (non-bool) integers."""
    if isinstance(expr, Literal):
        return isinstance(expr.value, int) and not isinstance(expr.value, bool)
    if not isinstance(expr, GuardCellRef) or cell_type_env is None:
        return False
    cell_type = cell_type_env.get(normalize_cell_type_env_key(str(expr.key)))
    if cell_type is None or cell_type.real_interval is not None:
        return False
    if cell_type.enum is not None and not all(
        isinstance(v, int) and not isinstance(v, bool) for v in cell_type.enum.values
    ):
        return False
    return cell_type.interval is not None or cell_type.enum is not None


def choose_branch_guard(
    index_expr: GuardExpr,
    branch_index: int,
    cell_type_env: CellTypeEnv | None,
) -> GuardExpr:
    """Return the `CHOOSE` branch guard for 1-based `branch_index`.

    Provably integer selectors keep exact `index = i`; otherwise the truncation
    window `index >= i AND index < i + 1` stays sound for fractional values.
    """
    if is_integer_valued_guard_expr(index_expr, cell_type_env):
        return intern_guard(Compare(left=index_expr, op="=", right=Literal(branch_index)))
    return intern_guard(
        And(
            (
                Compare(left=index_expr, op=">=", right=Literal(branch_index)),
                Compare(left=index_expr, op="<", right=Literal(branch_index + 1)),
            )
        )
    )


# ---------------------------------------------------------------------------
# AST compilation to RelativeGuardExpr
# ---------------------------------------------------------------------------


def _number_to_guard_literal(value: float, *, negate: bool = False) -> int | float | None:
    """Convert an AST float literal to the exact int/float `parse_guard_expr` produces."""
    as_float = float(-value if negate else value)
    if not math.isfinite(as_float):
        return None
    if float.is_integer(as_float) and abs(as_float) < 1e15:
        return int(as_float)
    text = format(as_float, ".15g")
    if "e" in text or "E" in text:
        return None
    if "." in text:
        return float(text)
    return int(text)


def _is_rel_numeric_operand(expr: RelativeGuardExpr) -> bool:
    if isinstance(expr, RelativeLiteral):
        return isinstance(expr.value, (int, float)) and not isinstance(expr.value, bool)
    return True


def _compile_rel_guard_atom(node: AstNode) -> RelativeGuardExpr | None:
    match node:
        case CellRefNode(ref=ref):
            return RelativeCellRef(ref)
        case BoolNode(value=v):
            return RelativeLiteral(v)
        case NumberNode(value=v):
            lit = _number_to_guard_literal(v)
            return None if lit is None else RelativeLiteral(lit)
        case UnaryOpNode(op="-", operand=NumberNode(value=v)):
            lit = _number_to_guard_literal(v, negate=True)
            return None if lit is None else RelativeLiteral(lit)
        case StringNode(value=v):
            return RelativeLiteral(v)
        case _:
            return None


def _compile_rel_guard_operand(node: AstNode) -> RelativeGuardExpr | None:
    match node:
        case BinaryOpNode(op=op, left=left, right=right) if op in ("+", "-"):
            left_g = _compile_rel_guard_operand(left)
            right_g = _compile_rel_guard_operand(right)
            if (
                left_g is None
                or right_g is None
                or not _is_rel_numeric_operand(left_g)
                or not _is_rel_numeric_operand(right_g)
            ):
                return None
            return RelativeArith(left=left_g, op=op, right=right_g)
        case UnaryOpNode(op="-", operand=NumberNode(value=v)):
            lit = _number_to_guard_literal(v, negate=True)
            return None if lit is None else RelativeLiteral(lit)
        case UnaryOpNode(op="-", operand=operand):
            inner = _compile_rel_guard_operand(operand)
            if inner is None or not _is_rel_numeric_operand(inner):
                return None
            return RelativeNeg(operand=inner)
        case _:
            return _compile_rel_guard_atom(node)


def _compile_rel_guard_expr(node: AstNode) -> RelativeGuardExpr | None:
    """Compile a scalar guard AST condition into a `RelativeGuardExpr`, or `None`."""
    match node:
        case FunctionCallNode(name=name, args=args):
            fn = normalize_excel_function_name(name)
            if fn == "NOT":
                if len(args) != 1:
                    return None
                inner = _compile_rel_guard_expr(args[0])
                return None if inner is None else RelativeNot(inner)
            if fn in ("AND", "OR"):
                if not args:
                    return None
                ops: list[RelativeGuardExpr] = []
                for arg in args:
                    ge = _compile_rel_guard_expr(arg)
                    if ge is None:
                        return None
                    ops.append(ge)
                return RelativeAnd(tuple(ops)) if fn == "AND" else RelativeOr(tuple(ops))
            return None
        case BinaryOpNode(op=op, left=left, right=right) if op in _COMPARISON_OPS:
            left_g = _compile_rel_guard_operand(left)
            right_g = _compile_rel_guard_operand(right)
            if left_g is None or right_g is None:
                return None
            return RelativeCompare(left=left_g, op=op, right=right_g)
        case _:
            return _compile_rel_guard_atom(node)


def _array_guard_operand_has_range(node: AstNode) -> tuple[bool, bool]:
    """Return `(valid_as_array_guard_operand, contains_range)` mirroring `allow_ranges=True`."""
    match node:
        case RangeNode():
            return True, True
        case BinaryOpNode(op=op, left=left, right=right) if op in ("+", "-"):
            l_ok, l_rng = _array_guard_operand_has_range(left)
            r_ok, r_rng = _array_guard_operand_has_range(right)
            if not (l_ok and r_ok):
                return False, False
            if isinstance(left, (StringNode, BoolNode)) or isinstance(
                right, (StringNode, BoolNode)
            ):
                return False, False
            return True, l_rng or r_rng
        case UnaryOpNode(op="-", operand=NumberNode(value=v)):
            return _number_to_guard_literal(v, negate=True) is not None, False
        case UnaryOpNode(op="-", operand=operand):
            ok, has_rng = _array_guard_operand_has_range(operand)
            if not ok or isinstance(operand, (StringNode, BoolNode)):
                return False, False
            return True, has_rng
        case _:
            return _compile_rel_guard_atom(node) is not None, False


def _ast_condition_is_array_if_guard(node: AstNode) -> bool:
    """Return True if `node` can parse as a range-bearing array-`IF` condition."""
    match node:
        case FunctionCallNode(name=name, args=args):
            fn = normalize_excel_function_name(name)
            if fn == "NOT" and len(args) == 1:
                return _ast_condition_is_array_if_guard(args[0])
            # AND/OR reduce arrays to a single boolean, so ranges inside them are rejected.
            return False
        case BinaryOpNode(op=op, left=left, right=right) if op in _COMPARISON_OPS:
            l_ok, l_rng = _array_guard_operand_has_range(left)
            r_ok, r_rng = _array_guard_operand_has_range(right)
            return l_ok and r_ok and (l_rng or r_rng)
        case RangeNode():
            return True
        case _:
            return False


def _conjoin_rel_guards(
    outer: RelativeGuardExpr | None,
    inner: RelativeGuardExpr | None,
) -> RelativeGuardExpr | None:
    if outer is None:
        return inner
    if inner is None:
        return outer
    return RelativeConjoin(outer=outer, inner=inner)


def _rel_sequential_default_guard(negations: list[RelativeGuardExpr]) -> RelativeGuardExpr:
    if not negations:
        return RelativeLiteral(True)
    if len(negations) == 1:
        return negations[0]
    return RelativeAnd(tuple(negations))


# ---------------------------------------------------------------------------
# AST helpers for ref-only, lookup, and dynamic calls
# ---------------------------------------------------------------------------


def _contains_function_call(node: AstNode) -> bool:
    match node:
        case FunctionCallNode():
            return True
        case BinaryOpNode(left=left, right=right):
            return _contains_function_call(left) or _contains_function_call(right)
        case UnaryOpNode(operand=operand):
            return _contains_function_call(operand)
        case _:
            return False


def _is_numeric_literal_ast(node: AstNode) -> bool:
    match node:
        case NumberNode():
            return True
        case UnaryOpNode(op=op, operand=operand) if op in ("+", "-"):
            return _is_numeric_literal_ast(operand)
        case _:
            return False


def _index_is_non_literal(node: FunctionCallNode) -> bool:
    if len(node.args) < 2:
        return False
    return any(not _is_numeric_literal_ast(arg) for arg in node.args[1:])


def _dynamic_call_kind(node: FunctionCallNode) -> DynamicCallKind | None:
    fn = normalize_excel_function_name(node.name)
    if fn == "OFFSET":
        return "offset"
    if fn == "INDIRECT":
        return "indirect"
    if fn == "INDEX":
        return "index_dynamic" if _index_is_non_literal(node) else "index_literal"
    return None


def _lookup_literal_selection(node: FunctionCallNode) -> tuple[str, int] | None:
    """Return `(fn_name, index)` for a literal-index HLOOKUP/VLOOKUP, else `None`."""
    fn = normalize_excel_function_name(node.name)
    if fn not in _LOOKUP_LINE_FN_NAMES or len(node.args) not in (3, 4):
        return None
    idx_arg = node.args[2]
    if isinstance(idx_arg, UnaryOpNode) and idx_arg.op == "+":
        idx_arg = idx_arg.operand
    if not isinstance(idx_arg, NumberNode):
        return None
    idx = int(idx_arg.value)
    if idx < 1:
        return None
    return fn, idx


def _is_non_literal_lookup_call(node: FunctionCallNode) -> bool:
    fn = normalize_excel_function_name(node.name)
    if fn not in _LOOKUP_LINE_FN_NAMES or len(node.args) not in (3, 4):
        return False
    idx_arg = node.args[2]
    if isinstance(idx_arg, UnaryOpNode) and idx_arg.op in ("+", "-"):
        idx_arg = idx_arg.operand
    return not isinstance(idx_arg, NumberNode)


def _is_top_level_conditional_ast(node: AstNode) -> bool:
    if not isinstance(node, FunctionCallNode):
        return False
    fn = normalize_excel_function_name(node.name)
    args = node.args
    if fn == "IF":
        return (
            len(args) == 3
            and not isinstance(args[0], EmptyArgNode)
            and not isinstance(args[1], EmptyArgNode)
        )
    if fn == "IFS":
        return len(args) >= 2
    if fn == "CHOOSE":
        return len(args) >= 2
    if fn == "SWITCH":
        return len(args) >= 3
    return False


def _collect_arg_cell_refs_inside_dynamic(node: AstNode, out: list[AstCellRef]) -> None:
    """Collect value-read argument `CellRefNode`s inside a dynamic call.

    Skips ref-only function calls and the bare reference anchor/table (`args[0]`)
    of `OFFSET`/`INDEX`, whose target cells come from dynamic resolution rather
    than reading the anchor cell's value.
    """
    match node:
        case CellRefNode(ref=ref):
            out.append(ref)
        case RangeNode() | WholeColumnNode() | WholeRowNode():
            return
        case BinaryOpNode(left=left, right=right):
            _collect_arg_cell_refs_inside_dynamic(left, out)
            _collect_arg_cell_refs_inside_dynamic(right, out)
        case UnaryOpNode(operand=operand):
            _collect_arg_cell_refs_inside_dynamic(operand, out)
        case FunctionCallNode(name=name, args=args):
            fn = normalize_excel_function_name(name)
            if fn in _REF_ONLY_FN_NAMES and not any(_contains_function_call(a) for a in args):
                return
            for i, arg in enumerate(args):
                if (
                    i == 0
                    and fn in ("OFFSET", "INDEX")
                    and isinstance(arg, (CellRefNode, RangeNode, WholeColumnNode, WholeRowNode))
                ):
                    continue
                _collect_arg_cell_refs_inside_dynamic(arg, out)
        case _:
            return


# ---------------------------------------------------------------------------
# Template compiler
# ---------------------------------------------------------------------------


def compile_shape_precedents(
    formula_ast: AstNode,
    *,
    is_array_formula: bool = False,
) -> ShapePrecedentTemplate:
    """Compile an axis-preserving `AstNode` into a reusable `ShapePrecedentTemplate`.

    This performs a single structural walk over `formula_ast` with no host-cell
    coordinates, no `sheet_bounds`, and no `cell_type_env` lookups, so the
    resulting template can be cached once per `(id(formula_ast), sheet, is_array_formula)`.
    """
    return _compile_ast_node(
        formula_ast,
        is_array_formula=is_array_formula,
        allow_conditionals=True,
        skip_root_dynamic_mask=False,
    )


_RangeKeySpec = tuple[
    StaticRangeKind,
    AddressLeaf,
    AddressLeaf | None,
    tuple[str, int] | None,
    tuple[str, AstNode] | None,
]


def _merge_rel_guard(
    existing: RelativeGuardExpr | None,
    incoming: RelativeGuardExpr | None,
) -> RelativeGuardExpr | None:
    if existing is None or incoming is None:
        return None
    if existing == incoming:
        return existing
    return RelativeDisjoin(left=existing, right=incoming)


def _merge_direct_entry(
    out: dict[AstCellRef, RelativeGuardExpr | None],
    ref: AstCellRef,
    guard: RelativeGuardExpr | None,
) -> None:
    if ref not in out:
        out[ref] = guard
    else:
        out[ref] = _merge_rel_guard(out[ref], guard)


def _merge_range_entry(
    out: dict[_RangeKeySpec, RelativeGuardExpr | None],
    spec: _RangeKeySpec,
    guard: RelativeGuardExpr | None,
) -> None:
    if spec not in out:
        out[spec] = guard
    else:
        out[spec] = _merge_rel_guard(out[spec], guard)


def _compile_ast_node(
    formula_ast: AstNode,
    *,
    is_array_formula: bool,
    allow_conditionals: bool,
    skip_root_dynamic_mask: bool,
) -> ShapePrecedentTemplate:
    has_dynamic_calls = False
    has_literal_index = False
    has_array_if_guards = False
    has_non_literal_lookup = False
    has_ref_only_calls = False
    has_criteria_resize = False

    def collect_into(
        node: AstNode,
        *,
        out_direct: dict[AstCellRef, RelativeGuardExpr | None],
        out_ranges: dict[_RangeKeySpec, RelativeGuardExpr | None],
        out_dyns: list[DynamicCallTemplate],
        array_context: bool,
        conditionals_enabled: bool,
    ) -> None:
        nonlocal has_dynamic_calls, has_literal_index, has_array_if_guards
        nonlocal has_non_literal_lookup, has_ref_only_calls, has_criteria_resize

        def add_branch(
            branch_node: AstNode,
            branch_guard: RelativeGuardExpr | None,
            *,
            branch_array_context: bool,
            branch_conditionals: bool,
        ) -> None:
            if isinstance(branch_node, EmptyArgNode):
                return
            sub_direct: dict[AstCellRef, RelativeGuardExpr | None] = {}
            sub_ranges: dict[_RangeKeySpec, RelativeGuardExpr | None] = {}
            sub_dyns: list[DynamicCallTemplate] = []
            collect_into(
                branch_node,
                out_direct=sub_direct,
                out_ranges=sub_ranges,
                out_dyns=sub_dyns,
                array_context=branch_array_context,
                conditionals_enabled=branch_conditionals,
            )
            for ref, inner_g in sub_direct.items():
                _merge_direct_entry(out_direct, ref, _conjoin_rel_guards(branch_guard, inner_g))
            for spec, inner_g in sub_ranges.items():
                _merge_range_entry(out_ranges, spec, _conjoin_rel_guards(branch_guard, inner_g))
            for dyn in sub_dyns:
                out_dyns.append(
                    DynamicCallTemplate(
                        call=dyn.call,
                        kind=dyn.kind,
                        guard=_conjoin_rel_guards(branch_guard, dyn.guard),
                        arg_cell_refs=dyn.arg_cell_refs,
                        static_subtemplate=dyn.static_subtemplate,
                    )
                )

        match node:
            case CellRefNode(ref=ref):
                _merge_direct_entry(out_direct, ref, None)
                return
            case RangeNode():
                _merge_range_entry(out_ranges, ("range", node, None, None, None), None)
                return
            case WholeColumnNode():
                _merge_range_entry(out_ranges, ("whole_column", node, None, None, None), None)
                return
            case WholeRowNode():
                _merge_range_entry(out_ranges, ("whole_row", node, None, None, None), None)
                return
            case BinaryOpNode(left=left, right=right):
                collect_into(
                    left,
                    out_direct=out_direct,
                    out_ranges=out_ranges,
                    out_dyns=out_dyns,
                    array_context=array_context,
                    conditionals_enabled=conditionals_enabled,
                )
                collect_into(
                    right,
                    out_direct=out_direct,
                    out_ranges=out_ranges,
                    out_dyns=out_dyns,
                    array_context=array_context,
                    conditionals_enabled=conditionals_enabled,
                )
                return
            case UnaryOpNode(operand=operand):
                collect_into(
                    operand,
                    out_direct=out_direct,
                    out_ranges=out_ranges,
                    out_dyns=out_dyns,
                    array_context=array_context,
                    conditionals_enabled=conditionals_enabled,
                )
                return
            case FunctionCallNode(name=name, args=args):
                fn = normalize_excel_function_name(name)

                # 1) Ref-only functions (`ROW`/`COLUMN`/`ROWS`/`COLUMNS`) without nested calls.
                if fn in _REF_ONLY_FN_NAMES and not any(_contains_function_call(a) for a in args):
                    has_ref_only_calls = True
                    return

                # 2) Dynamic calls (`OFFSET`, `INDIRECT`, `INDEX`).
                if not (skip_root_dynamic_mask and node is formula_ast):
                    dyn_kind = _dynamic_call_kind(node)
                    if dyn_kind is not None:
                        if dyn_kind == "index_literal":
                            has_literal_index = True
                        else:
                            has_dynamic_calls = True
                        arg_refs: list[AstCellRef] = []
                        _collect_arg_cell_refs_inside_dynamic(node, arg_refs)
                        sub_tpl: ShapePrecedentTemplate | None = None
                        if dyn_kind in ("index_literal", "index_dynamic"):
                            sub_tpl = _compile_ast_node(
                                node,
                                is_array_formula=False,
                                allow_conditionals=False,
                                skip_root_dynamic_mask=True,
                            )
                            if sub_tpl.has_dynamic_calls:
                                has_dynamic_calls = True
                            if sub_tpl.has_literal_index:
                                has_literal_index = True
                            if sub_tpl.has_non_literal_lookup:
                                has_non_literal_lookup = True
                            if sub_tpl.has_ref_only_calls:
                                has_ref_only_calls = True
                            if sub_tpl.has_criteria_resize:
                                has_criteria_resize = True
                            if sub_tpl.has_array_if_guards:
                                has_array_if_guards = True
                        out_dyns.append(
                            DynamicCallTemplate(
                                call=node,
                                kind=dyn_kind,
                                guard=None,
                                arg_cell_refs=tuple(arg_refs),
                                static_subtemplate=sub_tpl,
                            )
                        )
                        return

                # 3) Conditionals (`IF`, `IFS`, `CHOOSE`, `SWITCH`) when enabled.
                if conditionals_enabled:
                    if fn == "IF":
                        if (
                            array_context
                            and len(args) in (2, 3)
                            and not isinstance(args[0], EmptyArgNode)
                            and not isinstance(args[1], EmptyArgNode)
                            and _ast_condition_is_array_if_guard(args[0])
                        ):
                            has_array_if_guards = True
                        if (
                            len(args) == 3
                            and not isinstance(args[0], EmptyArgNode)
                            and not isinstance(args[1], EmptyArgNode)
                        ):
                            cond_g = _compile_rel_guard_expr(args[0])
                            collect_into(
                                args[0],
                                out_direct=out_direct,
                                out_ranges=out_ranges,
                                out_dyns=out_dyns,
                                array_context=array_context,
                                conditionals_enabled=False,
                            )
                            add_branch(
                                args[1],
                                cond_g,
                                branch_array_context=array_context,
                                branch_conditionals=True,
                            )
                            if not isinstance(args[2], EmptyArgNode):
                                else_g = None if cond_g is None else RelativeNot(cond_g)
                                add_branch(
                                    args[2],
                                    else_g,
                                    branch_array_context=array_context,
                                    branch_conditionals=True,
                                )
                            return

                    elif fn == "IFS" and len(args) >= 2:
                        pairs: Sequence[AstNode] = args
                        default_node: AstNode | None = None
                        if len(pairs) % 2 == 1:
                            default_node = pairs[-1]
                            pairs = pairs[:-1]
                        for idx in range(0, len(pairs), 2):
                            collect_into(
                                pairs[idx],
                                out_direct=out_direct,
                                out_ranges=out_ranges,
                                out_dyns=out_dyns,
                                array_context=array_context,
                                conditionals_enabled=False,
                            )
                        prev_negs: list[RelativeGuardExpr] = []
                        for idx in range(0, len(pairs), 2):
                            cond_g = _compile_rel_guard_expr(pairs[idx])
                            branch_g: RelativeGuardExpr | None
                            if cond_g is None:
                                branch_g = None
                            else:
                                ops = [cond_g, *prev_negs]
                                branch_g = ops[0] if len(ops) == 1 else RelativeAnd(tuple(ops))
                                prev_negs.append(RelativeNot(cond_g))
                            add_branch(
                                pairs[idx + 1],
                                branch_g,
                                branch_array_context=array_context,
                                branch_conditionals=True,
                            )
                        if default_node is not None:
                            add_branch(
                                default_node,
                                _rel_sequential_default_guard(prev_negs),
                                branch_array_context=array_context,
                                branch_conditionals=True,
                            )
                        return

                    elif fn == "CHOOSE" and len(args) >= 2:
                        index_g = _compile_rel_guard_expr(args[0])
                        collect_into(
                            args[0],
                            out_direct=out_direct,
                            out_ranges=out_ranges,
                            out_dyns=out_dyns,
                            array_context=array_context,
                            conditionals_enabled=False,
                        )
                        for branch_i, choice_node in enumerate(args[1:], start=1):
                            branch_g = (
                                RelativeChooseBranchGuard(selector=index_g, branch_index=branch_i)
                                if index_g is not None
                                else None
                            )
                            add_branch(
                                choice_node,
                                branch_g,
                                branch_array_context=array_context,
                                branch_conditionals=True,
                            )
                        return

                    elif fn == "SWITCH" and len(args) >= 3:
                        expr_g = _compile_rel_guard_expr(args[0])
                        collect_into(
                            args[0],
                            out_direct=out_direct,
                            out_ranges=out_ranges,
                            out_dyns=out_dyns,
                            array_context=array_context,
                            conditionals_enabled=False,
                        )
                        switch_pairs = args[1:]
                        switch_default: AstNode | None = None
                        if len(switch_pairs) % 2 == 1:
                            switch_default = switch_pairs[-1]
                            switch_pairs = switch_pairs[:-1]
                        match_negs: list[RelativeGuardExpr] = []
                        for idx in range(0, len(switch_pairs), 2):
                            val_node = switch_pairs[idx]
                            res_node = switch_pairs[idx + 1]
                            collect_into(
                                val_node,
                                out_direct=out_direct,
                                out_ranges=out_ranges,
                                out_dyns=out_dyns,
                                array_context=array_context,
                                conditionals_enabled=False,
                            )
                            val_g = _compile_rel_guard_expr(val_node)
                            match_g: RelativeGuardExpr | None = None
                            if expr_g is not None and val_g is not None:
                                match_g = RelativeCompare(left=expr_g, op="=", right=val_g)
                            case_g: RelativeGuardExpr | None = None
                            if match_g is not None:
                                ops2 = [match_g, *match_negs]
                                case_g = ops2[0] if len(ops2) == 1 else RelativeAnd(tuple(ops2))
                                match_negs.append(RelativeNot(match_g))
                            add_branch(
                                res_node,
                                case_g,
                                branch_array_context=array_context,
                                branch_conditionals=True,
                            )
                        if switch_default is not None:
                            add_branch(
                                switch_default,
                                _rel_sequential_default_guard(match_negs),
                                branch_array_context=array_context,
                                branch_conditionals=True,
                            )
                        return

                # 4) SUMIF / AVERAGEIF 3-arg top-left resizing (#1113).
                # Rejected conditional calls (e.g. 2-arg `IF`) do not descend for
                # nested guards, matching `_outermost_embedded_conditional_spans`.
                child_conditionals = (
                    False if fn in ("IF", "IFS", "CHOOSE", "SWITCH") else conditionals_enabled
                )
                nested_array_ctx = array_context or (fn in ARRAY_CONSUMING_FN_NAMES)
                if (
                    fn in _CRITERIA_RESIZE_FN_NAMES
                    and len(args) == 3
                    and isinstance(args[0], (CellRefNode, RangeNode, WholeColumnNode, WholeRowNode))
                    and isinstance(args[2], (CellRefNode, RangeNode, WholeColumnNode, WholeRowNode))
                ):
                    has_criteria_resize = True
                    _merge_range_entry(
                        out_ranges, ("criteria_resized", args[2], args[0], None, None), None
                    )
                    collect_into(
                        args[1],
                        out_direct=out_direct,
                        out_ranges=out_ranges,
                        out_dyns=out_dyns,
                        array_context=nested_array_ctx,
                        conditionals_enabled=child_conditionals,
                    )
                    return

                # 5) VLOOKUP / HLOOKUP literal-index (#1027) and non-literal (#1171) narrowing.
                lookup_sel = _lookup_literal_selection(node)
                is_non_lit_lookup = lookup_sel is None and _is_non_literal_lookup_call(node)
                if is_non_lit_lookup:
                    has_non_literal_lookup = True

                for i, arg in enumerate(args):
                    if (
                        i == 1
                        and lookup_sel is not None
                        and isinstance(arg, (RangeNode, WholeColumnNode, WholeRowNode))
                    ):
                        _merge_range_entry(
                            out_ranges, ("lookup_lines", arg, None, lookup_sel, None), None
                        )
                        continue
                    if (
                        i == 1
                        and is_non_lit_lookup
                        and isinstance(arg, (RangeNode, WholeColumnNode, WholeRowNode))
                    ):
                        _merge_range_entry(
                            out_ranges, ("lookup_dynamic", arg, None, None, (fn, args[2])), None
                        )
                        continue
                    collect_into(
                        arg,
                        out_direct=out_direct,
                        out_ranges=out_ranges,
                        out_dyns=out_dyns,
                        array_context=nested_array_ctx,
                        conditionals_enabled=child_conditionals,
                    )
                return
            case _:
                return

    root_direct: dict[AstCellRef, RelativeGuardExpr | None] = {}
    root_ranges: dict[_RangeKeySpec, RelativeGuardExpr | None] = {}
    root_dyns: list[DynamicCallTemplate] = []
    collect_into(
        formula_ast,
        out_direct=root_direct,
        out_ranges=root_ranges,
        out_dyns=root_dyns,
        array_context=is_array_formula,
        conditionals_enabled=allow_conditionals,
    )

    direct_cells = tuple(DirectCellTemplate(ref=ref, guard=g) for ref, g in root_direct.items())
    static_ranges = tuple(
        StaticRangeTemplate(
            kind=spec[0],
            leaf=spec[1],
            criteria_leaf=spec[2],
            lookup_selection=spec[3],
            lookup_dynamic_spec=spec[4],
            guard=g,
        )
        for spec, g in root_ranges.items()
    )

    return ShapePrecedentTemplate(
        direct_cells=direct_cells,
        static_ranges=static_ranges,
        dynamic_calls=tuple(root_dyns),
        has_dynamic_calls=has_dynamic_calls,
        has_literal_index=has_literal_index,
        has_array_if_guards=has_array_if_guards,
        has_non_literal_lookup=has_non_literal_lookup,
        has_ref_only_calls=has_ref_only_calls,
        has_criteria_resize=has_criteria_resize,
        is_top_level_conditional=_is_top_level_conditional_ast(formula_ast),
    )


# ---------------------------------------------------------------------------
# Pure integer offset instantiation
# ---------------------------------------------------------------------------


def _resolve_axis_int(axis: AxisRef, base: int) -> int:
    if isinstance(axis, AbsoluteAxis):
        return axis.index
    return base + axis.offset


def resolve_cell_ref_coords(ref: AstCellRef, host_row: int, host_col: int) -> tuple[str, int, int]:
    """Resolve `ref` against `(host_row, host_col)` to `(sheet, row, col)` (1-based)."""
    col = _resolve_axis_int(ref.col, host_col)
    row = _resolve_axis_int(ref.row, host_row)
    if col < 1 or row < 1:
        raise ValueError(f"resolved address out of range: col={col} row={row}")
    return ref.sheet, row, col


def resolve_cell_ref_key(ref: AstCellRef, host_row: int, host_col: int) -> CellKey:
    """Resolve `ref` against `(host_row, host_col)` to a canonical `CellKey`."""
    sheet, row, col = resolve_cell_ref_coords(ref, host_row, host_col)
    return _format_canonical_cell(sheet, row, col)


def instantiate_relative_guard(
    expr: RelativeGuardExpr | None,
    *,
    host_row: int,
    host_col: int,
    cell_type_env: CellTypeEnv | None = None,
) -> GuardExpr | None:
    """Instantiate a `RelativeGuardExpr` for a concrete host cell and domain env."""
    if expr is None:
        return None
    return intern_guard(_instantiate_guard_rec(expr, host_row, host_col, cell_type_env))


def _instantiate_guard_rec(
    expr: RelativeGuardExpr,
    host_row: int,
    host_col: int,
    cell_type_env: CellTypeEnv | None,
) -> GuardExpr:
    match expr:
        case RelativeCellRef(ref=ref):
            return GuardCellRef(resolve_cell_ref_key(ref, host_row, host_col))
        case RelativeLiteral(value=v):
            return Literal(v)
        case RelativeArith(left=left, op=op, right=right):
            return Arith(
                left=_instantiate_guard_rec(left, host_row, host_col, cell_type_env),
                op=op,
                right=_instantiate_guard_rec(right, host_row, host_col, cell_type_env),
            )
        case RelativeNeg(operand=operand):
            return Neg(operand=_instantiate_guard_rec(operand, host_row, host_col, cell_type_env))
        case RelativeCompare(left=left, op=op, right=right):
            return Compare(
                left=_instantiate_guard_rec(left, host_row, host_col, cell_type_env),
                op=op,
                right=_instantiate_guard_rec(right, host_row, host_col, cell_type_env),
            )
        case RelativeNot(operand=operand):
            return Not(operand=_instantiate_guard_rec(operand, host_row, host_col, cell_type_env))
        case RelativeAnd(operands=operands):
            return And(
                tuple(
                    _instantiate_guard_rec(o, host_row, host_col, cell_type_env) for o in operands
                )
            )
        case RelativeOr(operands=operands):
            return Or(
                tuple(
                    _instantiate_guard_rec(o, host_row, host_col, cell_type_env) for o in operands
                )
            )
        case RelativeConjoin(outer=outer, inner=inner):
            return and_guard(
                _instantiate_guard_rec(outer, host_row, host_col, cell_type_env),
                _instantiate_guard_rec(inner, host_row, host_col, cell_type_env),
            )
        case RelativeDisjoin(left=left, right=right):
            l_inst = intern_guard(_instantiate_guard_rec(left, host_row, host_col, cell_type_env))
            r_inst = intern_guard(_instantiate_guard_rec(right, host_row, host_col, cell_type_env))
            return l_inst if l_inst == r_inst else or_guard(l_inst, r_inst)
        case RelativeChooseBranchGuard(selector=selector, branch_index=branch_index):
            sel_g = intern_guard(
                _instantiate_guard_rec(selector, host_row, host_col, cell_type_env)
            )
            return choose_branch_guard(sel_g, branch_index, cell_type_env)
        case _:
            raise TypeError(f"Unsupported RelativeGuardExpr: {type(expr).__name__}")


def _merge_guard(existing: GuardExpr | None, incoming: GuardExpr | None) -> GuardExpr | None:
    if existing is None or incoming is None:
        return None
    if existing == incoming:
        return existing
    return or_guard(existing, incoming)


def _check_rect_budget(rng: ExcelRange, max_range_cells: int) -> None:
    n_cells = (rng.end_row - rng.start_row + 1) * (rng.end_col - rng.start_col + 1)
    if n_cells > max_range_cells:
        label = format_range_key(
            rng.sheet,
            f"{_col_letter(rng.start_col)}{rng.start_row}",
            f"{_col_letter(rng.end_col)}{rng.end_row}",
        )
        raise ValueError(
            f"Range {label} has {n_cells} cells, exceeding max_cells={max_range_cells}"
        )


def resolve_address_leaf_rect(
    leaf: AddressLeaf,
    *,
    host_row: int,
    host_col: int,
    sheet_bounds: SheetBounds | None,
    ensure_sheet_bounds: Callable[[str], None] | None = None,
    is_criteria: bool = False,
) -> ExcelRange:
    """Resolve an `AddressLeaf` to its canonical `ExcelRange` in O(1) integer math."""
    match leaf:
        case CellRefNode(ref=ref):
            sheet, r, c = resolve_cell_ref_coords(ref, host_row, host_col)
            return ExcelRange(sheet=sheet, start_row=r, start_col=c, end_row=r, end_col=c)
        case RangeNode(start_ref=s_ref, end_ref=e_ref):
            s_sheet, r1, c1 = resolve_cell_ref_coords(s_ref, host_row, host_col)
            e_sheet, r2, c2 = resolve_cell_ref_coords(e_ref, host_row, host_col)
            if s_sheet != e_sheet:
                raise ValueError(
                    f"Range endpoints must share the same sheet: {s_sheet!r} vs {e_sheet!r}"
                )
            return ExcelRange(
                sheet=s_sheet,
                start_row=r1 if r1 <= r2 else r2,
                start_col=c1 if c1 <= c2 else c2,
                end_row=r2 if r1 <= r2 else r1,
                end_col=c2 if c1 <= c2 else c1,
            )
        case WholeColumnNode(sheet=sheet, start_col=s_axis, end_col=e_axis):
            c1 = _resolve_axis_int(s_axis, host_col)
            c2 = _resolve_axis_int(e_axis, host_col)
            if c1 < 1 or c2 < 1:
                raise ValueError(f"resolved column out of range: {c1}:{c2}")
            if ensure_sheet_bounds is not None:
                ensure_sheet_bounds(sheet)
            bounds = sheet_bounds or {}
            if sheet in bounds:
                max_row, _ = bounds[sheet]
            elif is_criteria:
                raise LookupError(f"whole-column ref on {sheet!r} requires sheet_bounds")
            else:
                max_row, _ = sheet_used_extent(bounds, sheet)
            return ExcelRange(
                sheet=sheet,
                start_row=1,
                start_col=c1 if c1 <= c2 else c2,
                end_row=max_row,
                end_col=c2 if c1 <= c2 else c1,
            )
        case WholeRowNode(sheet=sheet, start_row=s_axis, end_row=e_axis):
            r1 = _resolve_axis_int(s_axis, host_row)
            r2 = _resolve_axis_int(e_axis, host_row)
            if r1 < 1 or r2 < 1:
                raise ValueError(f"resolved row out of range: {r1}:{r2}")
            if ensure_sheet_bounds is not None:
                ensure_sheet_bounds(sheet)
            bounds = sheet_bounds or {}
            if sheet in bounds:
                _, max_col = bounds[sheet]
            elif is_criteria:
                raise LookupError(f"whole-row ref on {sheet!r} requires sheet_bounds")
            else:
                _, max_col = sheet_used_extent(bounds, sheet)
            return ExcelRange(
                sheet=sheet,
                start_row=r1 if r1 <= r2 else r2,
                start_col=1,
                end_row=r2 if r1 <= r2 else r1,
                end_col=max_col,
            )


def _narrow_lookup_rects(rng: ExcelRange, fn_name: str, index: int) -> tuple[ExcelRange, ...]:
    """Return 1 or 2 slim 1D slices for a literal-index HLOOKUP/VLOOKUP table."""
    return _narrow_lookup_rects_multi(rng, fn_name, (index,))


def _narrow_lookup_rects_multi(
    rng: ExcelRange,
    fn_name: str,
    indices: Iterable[int],
) -> tuple[ExcelRange, ...]:
    """Return slim 1D slices for the key line plus all selected HLOOKUP/VLOOKUP lines."""
    if fn_name == "HLOOKUP":
        rows = {rng.start_row}
        for idx in indices:
            if idx >= 1:
                r = rng.start_row + idx - 1
                if rng.start_row <= r <= rng.end_row:
                    rows.add(r)
        return tuple(ExcelRange(rng.sheet, r, rng.start_col, r, rng.end_col) for r in sorted(rows))
    # VLOOKUP
    cols = {rng.start_col}
    for idx in indices:
        if idx >= 1:
            c = rng.start_col + idx - 1
            if rng.start_col <= c <= rng.end_col:
                cols.add(c)
    return tuple(ExcelRange(rng.sheet, rng.start_row, c, rng.end_row, c) for c in sorted(cols))


def _check_narrowed_lookup_budget(
    orig: ExcelRange,
    rects: Sequence[ExcelRange],
    max_range_cells: int,
) -> None:
    """Enforce `max_range_cells` on the narrowed lookup cell count (matching #1171)."""
    n_cells = sum((r.end_row - r.start_row + 1) * (r.end_col - r.start_col + 1) for r in rects)
    if n_cells > max_range_cells:
        label = _format_canonical_range(
            orig.sheet, orig.start_row, orig.start_col, orig.end_row, orig.end_col
        )
        raise ValueError(
            f"Range {label} has {n_cells} narrowed lookup cells, exceeding max_cells={max_range_cells}"
        )


def _expand_cross_sheet_range_rects(
    s_sheet: str,
    r1: int,
    c1: int,
    e_sheet: str,
    r2: int,
    c2: int,
    *,
    sheet_order: Sequence[str] | None,
    max_range_cells: int,
) -> list[ExcelRange] | None:
    """Resolve a 3-D cross-sheet range into per-sheet `ExcelRange` rectangles.

    Returns `None` when `sheet_order` is absent or does not contain both
    endpoint sheets.
    """
    if not sheet_order:
        return None
    try:
        i1 = sheet_order.index(s_sheet)
        i2 = sheet_order.index(e_sheet)
    except ValueError:
        return None
    lo, hi = (i1, i2) if i1 <= i2 else (i2, i1)
    r_lo, r_hi = (r1, r2) if r1 <= r2 else (r2, r1)
    c_lo, c_hi = (c1, c2) if c1 <= c2 else (c2, c1)
    sheets = sheet_order[lo : hi + 1]
    total_cells = len(sheets) * (r_hi - r_lo + 1) * (c_hi - c_lo + 1)
    if max_range_cells > 0 and total_cells > max_range_cells:
        raise ValueError(
            f"3-D range {s_sheet}!{_col_letter(c_lo)}{r_lo}:"
            f"{e_sheet}!{_col_letter(c_hi)}{r_hi} has {total_cells} cells "
            f"(exceeds max_range_cells={max_range_cells})"
        )
    return [ExcelRange(sh, r_lo, c_lo, r_hi, c_hi) for sh in sheets]


def instantiate_shape_precedents(
    template: ShapePrecedentTemplate,
    *,
    host_row: int,
    host_col: int,
    host_sheet: str | None = None,
    expand_ranges: bool = True,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
    sheet_bounds: SheetBounds | None = None,
    ensure_sheet_bounds: Callable[[str], None] | None = None,
    cell_type_env: CellTypeEnv | None = None,
    include_literal_index_as_static: bool = True,
    include_dynamic_index_as_static: bool = False,
    sheet_order: Sequence[str] | None = None,
    lookup_index_resolver: LookupIndexResolver | None = None,
) -> InstantiatedPrecedents:
    """Instantiate a `ShapePrecedentTemplate` at `(host_row, host_col)`.

    Pure integer arithmetic resolves all `AbsoluteAxis` / `RelativeAxis` leaves,
    collapses 1×1 rectangles to direct cell edges (preserving
    `DependencyCause.static_range`), checks explicit rectangular range budgets
    against `max_range_cells` (while whole-column/whole-row shorthands resolve
    to `sheet_bounds` regardless of `max_range_cells`), and resolves `CHOOSE`
    selector domains against `cell_type_env`.
    """
    direct_edges: dict[CellKey, tuple[GuardExpr | None, DependencyCause]] = {}
    range_edges: dict[RangeKey, tuple[GuardExpr | None, ExcelRange]] = {}
    guard_cache: dict[int, GuardExpr | None] = {}

    def resolve_guard(rel_guard: RelativeGuardExpr | None) -> GuardExpr | None:
        if rel_guard is None:
            return None
        gid = id(rel_guard)
        if gid in guard_cache:
            return guard_cache[gid]
        inst = instantiate_relative_guard(
            rel_guard,
            host_row=host_row,
            host_col=host_col,
            cell_type_env=cell_type_env,
        )
        guard_cache[gid] = inst
        return inst

    def add_direct(cell_key: CellKey, guard: GuardExpr | None, cause: DependencyCause) -> None:
        prev = direct_edges.get(cell_key)
        if prev is None:
            direct_edges[cell_key] = (guard, cause)
        else:
            direct_edges[cell_key] = (_merge_guard(prev[0], guard), prev[1] | cause)

    def add_rect(rng: ExcelRange, guard: GuardExpr | None) -> None:
        if rng.start_row == rng.end_row and rng.start_col == rng.end_col:
            ck = _format_canonical_cell(rng.sheet, rng.start_row, rng.start_col)
            add_direct(ck, guard, DependencyCause.static_range)
            return
        rk = _format_canonical_range(
            rng.sheet, rng.start_row, rng.start_col, rng.end_row, rng.end_col
        )
        prev = range_edges.get(rk)
        if prev is None:
            range_edges[rk] = (guard, rng)
        else:
            range_edges[rk] = (_merge_guard(prev[0], guard), rng)

    def emit_normal_leaf(leaf: AddressLeaf, guard: GuardExpr | None) -> None:
        if isinstance(leaf, CellRefNode):
            ck = resolve_cell_ref_key(leaf.ref, host_row, host_col)
            add_direct(ck, guard, DependencyCause.direct_ref)
            return
        if not expand_ranges:
            return
        rng = resolve_address_leaf_rect(
            leaf,
            host_row=host_row,
            host_col=host_col,
            sheet_bounds=sheet_bounds,
            ensure_sheet_bounds=ensure_sheet_bounds,
            is_criteria=False,
        )
        if isinstance(leaf, RangeNode):
            _check_rect_budget(rng, max_range_cells)
        add_rect(rng, guard)

    def instantiate_subtemplate(
        sub: ShapePrecedentTemplate,
        enclosing_guard: GuardExpr | None,
    ) -> None:
        for dc in sub.direct_cells:
            dc_g = resolve_guard(dc.guard)
            if enclosing_guard is None:
                g = dc_g
            elif dc_g is None:
                g = enclosing_guard
            else:
                g = and_guard(enclosing_guard, dc_g)
            ck = resolve_cell_ref_key(dc.ref, host_row, host_col)
            add_direct(ck, g, DependencyCause.direct_ref)

        for sr in sub.static_ranges:
            sr_g = resolve_guard(sr.guard)
            if enclosing_guard is None:
                g = sr_g
            elif sr_g is None:
                g = enclosing_guard
            else:
                g = and_guard(enclosing_guard, sr_g)

            if sr.kind == "criteria_resized":
                assert sr.criteria_leaf is not None
                if not expand_ranges:
                    if isinstance(sr.criteria_leaf, CellRefNode):
                        add_direct(
                            resolve_cell_ref_key(sr.criteria_leaf.ref, host_row, host_col),
                            g,
                            DependencyCause.direct_ref,
                        )
                    if isinstance(sr.leaf, CellRefNode):
                        add_direct(
                            resolve_cell_ref_key(sr.leaf.ref, host_row, host_col),
                            g,
                            DependencyCause.direct_ref,
                        )
                    continue
                try:
                    crit_geom = resolve_address_leaf_rect(
                        sr.criteria_leaf,
                        host_row=host_row,
                        host_col=host_col,
                        sheet_bounds=sheet_bounds,
                        ensure_sheet_bounds=ensure_sheet_bounds,
                        is_criteria=True,
                    )
                    target_geom = resolve_address_leaf_rect(
                        sr.leaf,
                        host_row=host_row,
                        host_col=host_col,
                        sheet_bounds=sheet_bounds,
                        ensure_sheet_bounds=ensure_sheet_bounds,
                        is_criteria=False,
                    )
                    eff_crit, eff_target = resize_criteria_target_range(crit_geom, target_geom)
                except (ValueError, LookupError):
                    emit_normal_leaf(sr.criteria_leaf, g)
                    emit_normal_leaf(sr.leaf, g)
                    continue

                if eff_crit != crit_geom:
                    _check_rect_budget(eff_crit, max_range_cells)
                    add_rect(eff_crit, g)
                else:
                    emit_normal_leaf(sr.criteria_leaf, g)

                target_is_whole = isinstance(sr.leaf, (WholeColumnNode, WholeRowNode))
                if eff_target != target_geom or target_is_whole:
                    _check_rect_budget(eff_target, max_range_cells)
                    add_rect(eff_target, g)
                else:
                    emit_normal_leaf(sr.leaf, g)
                continue

            if not expand_ranges:
                continue

            if sr.kind == "lookup_lines":
                assert sr.lookup_selection is not None
                orig_rng = resolve_address_leaf_rect(
                    sr.leaf,
                    host_row=host_row,
                    host_col=host_col,
                    sheet_bounds=sheet_bounds,
                    ensure_sheet_bounds=ensure_sheet_bounds,
                    is_criteria=False,
                )
                fn_name, idx = sr.lookup_selection
                rects = _narrow_lookup_rects(orig_rng, fn_name, idx)
                if isinstance(sr.leaf, RangeNode):
                    _check_narrowed_lookup_budget(orig_rng, rects, max_range_cells)
                for line_rect in rects:
                    add_rect(line_rect, g)
                continue

            if sr.kind == "lookup_dynamic":
                assert sr.lookup_dynamic_spec is not None
                orig_rng = resolve_address_leaf_rect(
                    sr.leaf,
                    host_row=host_row,
                    host_col=host_col,
                    sheet_bounds=sheet_bounds,
                    ensure_sheet_bounds=ensure_sheet_bounds,
                    is_criteria=False,
                )
                fn_name, idx_ast = sr.lookup_dynamic_spec
                indices: frozenset[int] | None = None
                if lookup_index_resolver is not None and host_sheet is not None:
                    anchor = _format_canonical_cell(host_sheet, host_row, host_col)
                    indices = lookup_index_resolver.resolve_index_ast(idx_ast, anchor=anchor)
                if indices is not None:
                    rects = _narrow_lookup_rects_multi(orig_rng, fn_name, indices)
                    if isinstance(sr.leaf, RangeNode):
                        _check_narrowed_lookup_budget(orig_rng, rects, max_range_cells)
                    for line_rect in rects:
                        add_rect(line_rect, g)
                else:
                    if isinstance(sr.leaf, RangeNode):
                        _check_rect_budget(orig_rng, max_range_cells)
                    add_rect(orig_rng, g)
                continue

            # Standard range / whole_column / whole_row
            if (
                sr.kind == "range"
                and isinstance(sr.leaf, RangeNode)
                and sr.leaf.start_ref.sheet != sr.leaf.end_ref.sheet
            ):
                s_sheet, r1, c1 = resolve_cell_ref_coords(sr.leaf.start_ref, host_row, host_col)
                e_sheet, r2, c2 = resolve_cell_ref_coords(sr.leaf.end_ref, host_row, host_col)
                cross_rects = _expand_cross_sheet_range_rects(
                    s_sheet,
                    r1,
                    c1,
                    e_sheet,
                    r2,
                    c2,
                    sheet_order=sheet_order,
                    max_range_cells=max_range_cells,
                )
                if cross_rects is not None:
                    for rect in cross_rects:
                        add_rect(rect, g)
                else:
                    add_direct(
                        _format_canonical_cell(s_sheet, r1, c1), g, DependencyCause.direct_ref
                    )
                    add_direct(
                        _format_canonical_cell(e_sheet, r2, c2), g, DependencyCause.direct_ref
                    )
                continue

            rng = resolve_address_leaf_rect(
                sr.leaf,
                host_row=host_row,
                host_col=host_col,
                sheet_bounds=sheet_bounds,
                ensure_sheet_bounds=ensure_sheet_bounds,
                is_criteria=False,
            )
            if sr.kind == "range":
                _check_rect_budget(rng, max_range_cells)
            add_rect(rng, g)

        for dyn in sub.dynamic_calls:
            if (dyn.kind == "index_literal" and include_literal_index_as_static) or (
                dyn.kind == "index_dynamic" and include_dynamic_index_as_static
            ):
                assert dyn.static_subtemplate is not None
                dyn_g = resolve_guard(dyn.guard)
                if enclosing_guard is None:
                    nested_g = dyn_g
                elif dyn_g is None:
                    nested_g = enclosing_guard
                else:
                    nested_g = and_guard(enclosing_guard, dyn_g)
                instantiate_subtemplate(dyn.static_subtemplate, nested_g)

    instantiate_subtemplate(template, None)

    return InstantiatedPrecedents(direct_edges=direct_edges, range_edges=range_edges)


def collect_active_dynamic_calls(
    template: ShapePrecedentTemplate,
    *,
    include_literal_index_as_static: bool,
    include_dynamic_index_as_static: bool,
) -> tuple[DynamicCallTemplate, ...]:
    """Return active dynamic calls, descending into statically-expanded `INDEX` calls.

    When an outer `INDEX` is handled statically (e.g. literal `INDEX` under
    `dynamic_refs=None` or any `INDEX` under `use_cached_dynamic_refs=True`),
    any nested `OFFSET`/`INDIRECT`/`INDEX` calls inside its arguments are
    returned with their combined branch guard so they are never silently dropped.
    """
    if not template.dynamic_calls:
        return ()
    active: list[DynamicCallTemplate] = []

    def _walk(sub: ShapePrecedentTemplate, outer_guard: RelativeGuardExpr | None) -> None:
        for dyn in sub.dynamic_calls:
            combined_g = _conjoin_rel_guards(outer_guard, dyn.guard)
            is_static_index = (dyn.kind == "index_literal" and include_literal_index_as_static) or (
                dyn.kind == "index_dynamic" and include_dynamic_index_as_static
            )
            if is_static_index:
                if dyn.static_subtemplate is not None and dyn.static_subtemplate.dynamic_calls:
                    _walk(dyn.static_subtemplate, combined_g)
            else:
                if combined_g == dyn.guard:
                    active.append(dyn)
                else:
                    active.append(
                        DynamicCallTemplate(
                            call=dyn.call,
                            kind=dyn.kind,
                            guard=combined_g,
                            arg_cell_refs=dyn.arg_cell_refs,
                            static_subtemplate=dyn.static_subtemplate,
                        )
                    )

    _walk(template, None)
    return tuple(active)


# ---------------------------------------------------------------------------
# Compact direct-reference span collection (never expands static ranges)
# ---------------------------------------------------------------------------


def collect_direct_ref_spans(
    rendered_formula: str,
    *,
    template: ShapePrecedentTemplate,
    current_sheet: str,
    expand_ranges: bool = True,
    sheet_bounds: SheetBounds | None = None,
    ensure_sheet_bounds: Callable[[str], None] | None = None,
    mask_dynamic_fns: frozenset[str] | None = None,
) -> dict[str, tuple[tuple[int, int], ...]]:
    """Collect `direct_sites_normalized` spans for direct cell refs without expanding ranges.

    Mirrors `_flat_provenance_one_string`'s masking pipeline for direct cell
    references only, completely bypassing static range expansion.
    """
    if not rendered_formula.startswith("="):
        return {}
    masked = rendered_formula
    if mask_dynamic_fns:
        dyn_spans = [
            span for _, _, span in _find_function_calls_with_spans(masked, mask_dynamic_fns)
        ]
        if dyn_spans:
            masked = mask_spans(masked, dyn_spans)
    if template.has_ref_only_calls:
        masked = mask_ref_only_function_calls(masked)
    if '"' in masked:
        masked = mask_string_literals(masked)
    if expand_ranges and template.has_criteria_resize:
        resized = criteria_resized_ranges(
            masked,
            current_sheet=current_sheet,
            sheet_bounds=sheet_bounds,
            ensure_sheet_bounds=ensure_sheet_bounds,
        )
        if resized:
            masked = mask_spans(masked, [span for span, _rng in resized])

    spans_by_key: dict[str, list[tuple[int, int]]] = {}
    for ref, span in parse_standalone_cell_refs_with_spans(masked):
        sh = ref.sheet if ref.sheet is not None else current_sheet
        key = format_key(sh, f"{ref.column}{ref.row}")
        spans_by_key.setdefault(key, []).append(span)
    return {k: tuple(sorted(set(v))) for k, v in spans_by_key.items()}


# ---------------------------------------------------------------------------
# Helpers for graph_consistency.py (single static AST walker)
# ---------------------------------------------------------------------------


def iter_static_consistency_expectations(
    template: ShapePrecedentTemplate,
    *,
    host_row: int,
    host_col: int,
    sheet_bounds: SheetBounds | None,
    max_range_cells: int = DEFAULT_MAX_RANGE_CELLS,
    sheet_order: Sequence[str] | None = None,
    host_sheet: str | None = None,
    lookup_index_resolver: LookupIndexResolver | None = None,
) -> tuple[
    set[CellKey],
    list[tuple[RangeKey, ExcelRange]],
    list[tuple[str, str]],
]:
    """Return expected static direct cells, static ranges, and resolution errors.

    Used by `graph_consistency.py` so consistency validation shares the exact
    same static AST walker as `builder.py` without expanding static ranges into
    member cell sets.

    Returns:
        `(expected_direct_cells, expected_ranges, errors)` where each entry in
        `errors` is `(error_kind, message)` with `error_kind` in
        `{"unresolved_formula_ref", "range_too_large", "unbounded_whole_ref"}`.
    """
    expected_direct: set[CellKey] = set()
    expected_ranges: list[tuple[RangeKey, ExcelRange]] = []
    seen_ranges: set[RangeKey] = set()
    errors: list[tuple[str, str]] = []

    def add_rect(rng: ExcelRange) -> None:
        if rng.start_row == rng.end_row and rng.start_col == rng.end_col:
            expected_direct.add(_format_canonical_cell(rng.sheet, rng.start_row, rng.start_col))
            return
        rk = _format_canonical_range(
            rng.sheet, rng.start_row, rng.start_col, rng.end_row, rng.end_col
        )
        if rk not in seen_ranges:
            seen_ranges.add(rk)
            expected_ranges.append((rk, rng))

    def resolve_leaf_checked(leaf: AddressLeaf, *, enforce_budget: bool) -> ExcelRange | None:
        match leaf:
            case CellRefNode(ref=ref):
                try:
                    s, r, c = resolve_cell_ref_coords(ref, host_row, host_col)
                except ValueError as exc:
                    errors.append(("unresolved_formula_ref", str(exc)))
                    return None
                return ExcelRange(s, r, c, r, c)
            case RangeNode(start_ref=s_ref, end_ref=e_ref):
                try:
                    s1, r1, c1 = resolve_cell_ref_coords(s_ref, host_row, host_col)
                    s2, r2, c2 = resolve_cell_ref_coords(e_ref, host_row, host_col)
                except ValueError as exc:
                    errors.append(("unresolved_formula_ref", str(exc)))
                    return None
                if s1 != s2:
                    errors.append(
                        (
                            "unresolved_formula_ref",
                            f"range spans sheets {s1!r} and {s2!r}",
                        )
                    )
                    return None
                rng = ExcelRange(
                    s1,
                    r1 if r1 <= r2 else r2,
                    c1 if c1 <= c2 else c2,
                    r2 if r1 <= r2 else r1,
                    c2 if c1 <= c2 else c1,
                )
                if enforce_budget:
                    try:
                        _check_rect_budget(rng, max_range_cells)
                    except ValueError as exc:
                        errors.append(("range_too_large", str(exc)))
                        return None
                return rng
            case WholeColumnNode(sheet=sheet, start_col=s_axis, end_col=e_axis):
                c1 = _resolve_axis_int(s_axis, host_col)
                c2 = _resolve_axis_int(e_axis, host_col)
                if c1 < 1 or c2 < 1:
                    errors.append(
                        ("unresolved_formula_ref", f"resolved column out of range: {c1}:{c2}")
                    )
                    return None
                if not sheet_bounds or sheet not in sheet_bounds:
                    errors.append(
                        (
                            "unbounded_whole_ref",
                            f"whole-column ref {format_range_key(sheet, _col_letter(c1), _col_letter(c2))} requires sheet_bounds",
                        )
                    )
                    return None
                max_row, _ = sheet_bounds[sheet]
                return ExcelRange(sheet, 1, min(c1, c2), max_row, max(c1, c2))
            case WholeRowNode(sheet=sheet, start_row=s_axis, end_row=e_axis):
                r1 = _resolve_axis_int(s_axis, host_row)
                r2 = _resolve_axis_int(e_axis, host_row)
                if r1 < 1 or r2 < 1:
                    errors.append(
                        ("unresolved_formula_ref", f"resolved row out of range: {r1}:{r2}")
                    )
                    return None
                if not sheet_bounds or sheet not in sheet_bounds:
                    errors.append(
                        (
                            "unbounded_whole_ref",
                            f"whole-row ref {format_range_key(sheet, str(r1), str(r2))} requires sheet_bounds",
                        )
                    )
                    return None
                _, max_col = sheet_bounds[sheet]
                return ExcelRange(sheet, min(r1, r2), 1, max(r1, r2), max_col)

    def collect_sub(sub: ShapePrecedentTemplate) -> None:
        for dc in sub.direct_cells:
            try:
                expected_direct.add(resolve_cell_ref_key(dc.ref, host_row, host_col))
            except ValueError as exc:
                errors.append(("unresolved_formula_ref", str(exc)))

        for sr in sub.static_ranges:
            if sr.kind == "criteria_resized":
                assert sr.criteria_leaf is not None
                # Match graph_consistency.py: target whole-axis without sheet_bounds falls back
                # to EXCEL_MAX_ROW/COL for resizing, while criteria whole-axis needs sheet_bounds.
                crit_geom: ExcelRange | None = None
                target_geom: ExcelRange | None = None
                try:
                    crit_geom = resolve_address_leaf_rect(
                        sr.criteria_leaf,
                        host_row=host_row,
                        host_col=host_col,
                        sheet_bounds=sheet_bounds,
                        is_criteria=True,
                    )
                    target_geom = resolve_address_leaf_rect(
                        sr.leaf,
                        host_row=host_row,
                        host_col=host_col,
                        sheet_bounds=sheet_bounds,
                        is_criteria=False,
                    )
                except (ValueError, LookupError):
                    crit_geom = None
                    target_geom = None
                if crit_geom is None or target_geom is None:
                    r_crit = resolve_leaf_checked(sr.criteria_leaf, enforce_budget=True)
                    if r_crit is not None:
                        add_rect(r_crit)
                    r_targ = resolve_leaf_checked(sr.leaf, enforce_budget=True)
                    if r_targ is not None:
                        add_rect(r_targ)
                    continue
                try:
                    eff_crit, eff_target = resize_criteria_target_range(
                        crit_geom, target_geom, max_row=EXCEL_MAX_ROW, max_col=EXCEL_MAX_COL
                    )
                except ValueError:
                    r_crit = resolve_leaf_checked(sr.criteria_leaf, enforce_budget=True)
                    if r_crit is not None:
                        add_rect(r_crit)
                    r_targ = resolve_leaf_checked(sr.leaf, enforce_budget=True)
                    if r_targ is not None:
                        add_rect(r_targ)
                    continue
                for eff in (eff_crit, eff_target):
                    try:
                        _check_rect_budget(eff, max_range_cells)
                    except ValueError as exc:
                        errors.append(("range_too_large", str(exc)))
                        continue
                    add_rect(eff)
                continue

            if sr.kind == "lookup_lines":
                assert sr.lookup_selection is not None
                orig = resolve_leaf_checked(sr.leaf, enforce_budget=False)
                if orig is None:
                    continue
                fn_name, idx = sr.lookup_selection
                rects = _narrow_lookup_rects(orig, fn_name, idx)
                if isinstance(sr.leaf, RangeNode):
                    try:
                        _check_narrowed_lookup_budget(orig, rects, max_range_cells)
                    except ValueError as exc:
                        errors.append(("range_too_large", str(exc)))
                        continue
                for line_rect in rects:
                    add_rect(line_rect)
                continue

            if sr.kind == "lookup_dynamic":
                assert sr.lookup_dynamic_spec is not None
                orig = resolve_leaf_checked(sr.leaf, enforce_budget=False)
                if orig is None:
                    continue
                fn_name, idx_ast = sr.lookup_dynamic_spec
                indices: frozenset[int] | None = None
                if lookup_index_resolver is not None and host_sheet is not None:
                    anchor = _format_canonical_cell(host_sheet, host_row, host_col)
                    indices = lookup_index_resolver.resolve_index_ast(idx_ast, anchor=anchor)
                if indices is not None:
                    rects = _narrow_lookup_rects_multi(orig, fn_name, indices)
                    if isinstance(sr.leaf, RangeNode):
                        try:
                            _check_narrowed_lookup_budget(orig, rects, max_range_cells)
                        except ValueError as exc:
                            errors.append(("range_too_large", str(exc)))
                            continue
                    for line_rect in rects:
                        add_rect(line_rect)
                else:
                    if isinstance(sr.leaf, RangeNode):
                        try:
                            _check_rect_budget(orig, max_range_cells)
                        except ValueError as exc:
                            errors.append(("range_too_large", str(exc)))
                            continue
                    add_rect(orig)
                continue

            if (
                sr.kind == "range"
                and isinstance(sr.leaf, RangeNode)
                and sr.leaf.start_ref.sheet != sr.leaf.end_ref.sheet
            ):
                try:
                    s1, r1, c1 = resolve_cell_ref_coords(sr.leaf.start_ref, host_row, host_col)
                    s2, r2, c2 = resolve_cell_ref_coords(sr.leaf.end_ref, host_row, host_col)
                except ValueError as exc:
                    errors.append(("unresolved_formula_ref", str(exc)))
                    continue
                try:
                    cross_rects = _expand_cross_sheet_range_rects(
                        s1,
                        r1,
                        c1,
                        s2,
                        r2,
                        c2,
                        sheet_order=sheet_order,
                        max_range_cells=max_range_cells,
                    )
                except ValueError as exc:
                    errors.append(("range_too_large", str(exc)))
                    continue
                if cross_rects is None:
                    errors.append(
                        ("unresolved_formula_ref", f"range spans sheets {s1!r} and {s2!r}")
                    )
                else:
                    for rect in cross_rects:
                        add_rect(rect)
                continue

            rng = resolve_leaf_checked(sr.leaf, enforce_budget=(sr.kind == "range"))
            if rng is not None:
                add_rect(rng)

        for dyn in sub.dynamic_calls:
            if dyn.kind == "index_literal":
                assert dyn.static_subtemplate is not None
                collect_sub(dyn.static_subtemplate)
            else:
                for ref in dyn.arg_cell_refs:
                    try:
                        expected_direct.add(resolve_cell_ref_key(ref, host_row, host_col))
                    except ValueError as exc:
                        errors.append(("unresolved_formula_ref", str(exc)))

    collect_sub(template)

    return expected_direct, expected_ranges, errors
