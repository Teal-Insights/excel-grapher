"""Memoized static-ref walks over OFFSET / INDEX / INDIRECT argument subgraphs.

`create_dependency_graph` builds one `DynamicRefWalkContext` per graph and
passes it to both dependency extraction and provenance collection so the two
paths share `(formula, sheet)` ref sets, per-address nodes, and argument-subgraph
BFS results.
"""

from __future__ import annotations

from collections.abc import Callable, Collection, Iterable

import fastpyxl.utils.cell

from excel_grapher.core.address_keys import CellKey, parse_address
from excel_grapher.core.cell_types import CellType, CellTypeEnvDict
from excel_grapher.core.formula_ast import AstNode, parse_preserving_axes_optional
from excel_grapher.core.formula_normalization import NamedRangeReplacementState

from .parser import (
    FormulaNormalizer,
    _find_function_calls_with_spans,
    criteria_resized_ranges,
    expand_range,
    format_key,
    mask_ref_only_function_calls,
    mask_spans,
    parse_range_refs_with_spans,
    parse_standalone_cell_refs,
)

DYNAMIC_REF_FUNCTION_NAMES = frozenset({"OFFSET", "INDIRECT", "INDEX"})


class DynamicRefWalkContext:
    """Caches for one graph build's argument-subgraph static-ref walk.

    Returned ref sets are fresh mutable copies so callers that mutate in place
    (for example `expand_leaf_env_to_argument_env`'s `refs |= ...`) cannot
    poison later lookups.
    """

    def __init__(
        self,
        *,
        normalizer: FormulaNormalizer,
        max_range_cells: int,
        get_cell_value: Callable[[str, str], object],
        sheet_names: Collection[str],
        shared_cell_type_cache: dict[str, CellType] | None = None,
        stats: dict[str, int] | None = None,
        named_ranges: dict[str, tuple[str, str]] | None = None,
        named_range_ranges: dict[str, tuple[str, str, str]] | None = None,
        name_state: NamedRangeReplacementState | None = None,
    ) -> None:
        self._normalizer = normalizer
        self._max_range_cells = max_range_cells
        self._get_cell_value = get_cell_value
        self._sheet_names = (
            sheet_names if isinstance(sheet_names, (set, frozenset)) else set(sheet_names)
        )
        self.shared_cell_type_cache: dict[str, CellType] = (
            shared_cell_type_cache if shared_cell_type_cache is not None else CellTypeEnvDict()
        )
        self._stats = stats
        self._named_ranges = named_ranges
        self._named_range_ranges = named_range_ranges
        self._name_state = name_state if name_state is not None else normalizer.name_state
        self._refs_without_dynamic_cache: dict[tuple[str, str], frozenset[str]] = {}
        self._arg_subgraph_cache: dict[frozenset[str], tuple[frozenset[str], frozenset[str]]] = {}
        self._arg_node_cache: dict[str, tuple[frozenset[str], bool]] = {}
        self._ast_cache: dict[str, AstNode | None] = {}

    def refs_in_formula_without_dynamic(self, formula_str: str, sheet_of_cell: str) -> set[str]:
        """Return static (non-dynamic-ref) cell addresses referenced by `formula_str`."""
        f = formula_str if formula_str.startswith("=") else "=" + formula_str
        cache_key = (f, sheet_of_cell)
        cached = self._refs_without_dynamic_cache.get(cache_key)
        if cached is not None:
            return set(cached)
        dyn = _find_function_calls_with_spans(f, DYNAMIC_REF_FUNCTION_NAMES)
        spans = [span for _fn, _inner, span in dyn]
        masked = mask_spans(f, spans)
        masked = mask_ref_only_function_calls(masked)
        norm = self._normalizer.normalize(masked, sheet_of_cell)
        out: set[str] = set()
        resized_criteria = criteria_resized_ranges(
            norm,
            current_sheet=sheet_of_cell,
            named_ranges=self._named_ranges,
            named_range_ranges=self._named_range_ranges,
        )
        if resized_criteria:
            norm = mask_spans(norm, [span for span, _rng in resized_criteria])
            for _span, eff_rng in resized_criteria:
                for dep_sheet, dep_a1 in expand_range(
                    sheet=eff_rng.sheet,
                    start_col=fastpyxl.utils.cell.get_column_letter(eff_rng.start_col),
                    start_row=eff_rng.start_row,
                    end_col=fastpyxl.utils.cell.get_column_letter(eff_rng.end_col),
                    end_row=eff_rng.end_row,
                    max_cells=self._max_range_cells,
                ):
                    out.add(format_key(dep_sheet, dep_a1))
        for ref in parse_standalone_cell_refs(norm):
            sh = ref.sheet if ref.sheet is not None else sheet_of_cell
            out.add(format_key(sh, f"{ref.column}{ref.row}"))
        for start, end, _span in parse_range_refs_with_spans(norm):
            sh = start.sheet if start.sheet is not None else sheet_of_cell
            for dep_sheet, dep_a1 in expand_range(
                sheet=sh,
                start_col=start.column,
                start_row=start.row,
                end_col=end.column,
                end_row=end.row,
                max_cells=self._max_range_cells,
            ):
                out.add(format_key(dep_sheet, dep_a1))
        self._refs_without_dynamic_cache[cache_key] = frozenset(out)
        return out

    def cell_formula(self, addr: str) -> str | None:
        """Return the normalized formula at `addr`, or None if it is not a formula cell."""
        sheet, a1 = parse_address(addr)
        if sheet not in self._sheet_names:
            return None
        value = self._get_cell_value(sheet, a1)
        if not isinstance(value, str) or not value.startswith("="):
            return None
        return self._normalizer.normalize(value, sheet)

    def cell_ast(self, addr: str) -> AstNode | None:
        """Return the axis-preserving formula AST at `addr`, or None."""
        if addr in self._ast_cache:
            return self._ast_cache[addr]
        sheet, a1 = parse_address(addr)
        if sheet not in self._sheet_names:
            self._ast_cache[addr] = None
            return None
        value = self._get_cell_value(sheet, a1)
        if not isinstance(value, str) or not value.startswith("="):
            self._ast_cache[addr] = None
            return None
        ast = parse_preserving_axes_optional(
            value,
            anchor=CellKey(addr),
            named_ranges=self._named_ranges,
            named_range_ranges=self._named_range_ranges,
            name_state=self._name_state,
        )
        self._ast_cache[addr] = ast
        return ast

    def store_cell_ast(self, addr: str, ast: AstNode | None) -> None:
        """Remember an already-parsed axis-preserving AST for `addr`."""
        self._ast_cache[addr] = ast

    def argument_node(self, addr: str) -> tuple[frozenset[str], bool]:
        """Return static child refs and whether `addr` is a non-formula leaf."""
        cached = self._arg_node_cache.get(addr)
        if cached is not None:
            return cached
        children: frozenset[str] = frozenset()
        is_leaf = False
        sheet, a1 = parse_address(addr)
        if sheet in self._sheet_names:
            cell_val = self._get_cell_value(sheet, a1)
            if isinstance(cell_val, str) and cell_val.startswith("="):
                children = frozenset(self.refs_in_formula_without_dynamic(cell_val, sheet))
            else:
                is_leaf = True
        result = (children, is_leaf)
        self._arg_node_cache[addr] = result
        return result

    def argument_subgraph_refs(self, argument_addrs: Iterable[str]) -> tuple[set[str], set[str]]:
        """Return statically reachable refs and leaves feeding dynamic-ref arguments."""
        cache_key = frozenset(argument_addrs)
        cached = self._arg_subgraph_cache.get(cache_key)
        if cached is not None:
            if self._stats is not None:
                self._stats["arg_subgraph_hits"] = self._stats.get("arg_subgraph_hits", 0) + 1
            return set(cached[0]), set(cached[1])
        all_refs: set[str] = set()
        leaves: set[str] = set()
        to_visit = set(argument_addrs)
        while to_visit:
            addr = to_visit.pop()
            if addr in all_refs:
                continue
            all_refs.add(addr)
            children, is_leaf = self.argument_node(addr)
            if is_leaf:
                leaves.add(addr)
            else:
                to_visit.update(children)
        self._arg_subgraph_cache[cache_key] = (frozenset(all_refs), frozenset(leaves))
        return set(all_refs), set(leaves)
