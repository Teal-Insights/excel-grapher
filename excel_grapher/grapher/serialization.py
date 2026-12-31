"""Layer 1 serialization for `DependencyGraph` (dict, JSON, and pickle I/O).

Serialization answers: "save this graph and give it back later" — with no
workbook fingerprinting or cache invalidation policy. For cache policy, see
`excel_grapher.grapher.cache`.

Two formats are supported:

- `"pickle"`: low-peak multipart binary format (`graph_pickle.py`), best as
  the fast local path for large graphs.
- `"json"`: self-describing JSON representation (`DependencyGraph.to_dict` /
  `from_dict`), best for portable inspection, debugging, and diffs.
"""

from __future__ import annotations

import gzip
import json
from collections.abc import Mapping
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import TYPE_CHECKING, Any, Literal, TypedDict, cast

from excel_grapher.core.address_keys import CellKey, parse_node_key
from excel_grapher.core.formula_ast import AstNode
from excel_grapher.core.formula_ast_json import ast_from_json, ast_to_json

from .dependency_provenance import DependencyCause, EdgeProvenance
from .graph_pickle import (
    _GRAPH_BLOB_MAGIC,
    _GZIP_MAGIC,
)
from .graph_pickle import (
    dump_graph as _dump_graph_pickle,
)
from .graph_pickle import (
    load_graph as _load_graph_pickle,
)
from .guard import And, Arith, CellRef, Compare, GuardExpr, Neg, Not, Or, RangeRef, intern_guard
from .guard import Literal as GuardLiteral
from .node import Node, NodeKey

if TYPE_CHECKING:
    from .graph import DependencyGraph

GraphFormat = Literal["pickle", "json"]

GRAPH_JSON_FORMAT = "json"

# 16: embed self-describing `format` and `schema_version` in graph payload;
#     persist `named_ranges` and `named_range_ranges` (matching pickle).
# 15: persist compact range edges in `range_edges` alongside direct `edges`.
# 14: persist `edges_materialized`, `sheet_order`, and `sheet_bounds`.
# 13: persist tri-state `data_validations` (`null` vs list) and drop `validations_extracted`.
# 12: persist extracted worksheet data validations (`data_validations`).
# 11: persist `extracted_keys` and `validations_extracted` for in-place write-back.
# 9: persist `is_array_formula` / `array_formula_ref` for CSE and spill write-back.
# 8: drop stored `normalized_formula`; strings are derived via `render_formula`.
# 7: interned `formula_asts` pool as encoded trees; nodes store `formula_ast_id`.
GRAPH_SCHEMA_VERSION = 16

_VALID_FORMATS: frozenset[str] = frozenset({"pickle", "json"})


class _JsonValue(TypedDict):
    t: Literal["none", "bool", "int", "float", "str", "datetime", "date", "time", "timedelta"]
    v: object


def _value_to_json(v: Any) -> _JsonValue:
    if v is None:
        return {"t": "none", "v": None}
    if isinstance(v, bool):
        return {"t": "bool", "v": v}
    if isinstance(v, int) and not isinstance(v, bool):
        return {"t": "int", "v": v}
    if isinstance(v, float):
        return {"t": "float", "v": v}
    if isinstance(v, str):
        return {"t": "str", "v": v}
    if isinstance(v, datetime):
        return {"t": "datetime", "v": v.isoformat()}
    if isinstance(v, date):
        return {"t": "date", "v": v.isoformat()}
    if isinstance(v, time):
        return {"t": "time", "v": v.isoformat()}
    if isinstance(v, timedelta):
        return {"t": "timedelta", "v": [v.days, v.seconds, v.microseconds]}
    raise ValueError(f"Unsupported node value type for JSON serialization: {type(v)!r}")


def _value_from_json(v: object) -> Any:
    if not isinstance(v, dict):
        raise TypeError("value must be a dict")
    d = cast(dict[str, Any], v)
    t = d.get("t")
    payload = d.get("v")
    if t == "none":
        return None
    if t == "bool":
        if not isinstance(payload, bool):
            raise TypeError("bool payload must be bool")
        return payload
    if t == "int":
        if not isinstance(payload, int) or isinstance(payload, bool):
            raise TypeError("int payload must be int")
        return payload
    if t == "float":
        if not isinstance(payload, (int, float)) or isinstance(payload, bool):
            raise TypeError("float payload must be number")
        return float(payload)
    if t == "str":
        if not isinstance(payload, str):
            raise TypeError("str payload must be str")
        return payload
    if t == "datetime":
        if not isinstance(payload, str):
            raise TypeError("datetime payload must be str")
        return datetime.fromisoformat(payload)
    if t == "date":
        if not isinstance(payload, str):
            raise TypeError("date payload must be str")
        return date.fromisoformat(payload)
    if t == "time":
        if not isinstance(payload, str):
            raise TypeError("time payload must be str")
        return time.fromisoformat(payload)
    if t == "timedelta":
        if (
            not isinstance(payload, list)
            or len(payload) != 3
            or not all(isinstance(part, int) and not isinstance(part, bool) for part in payload)
        ):
            raise TypeError("timedelta payload must be [days, seconds, us]")
        return timedelta(days=payload[0], seconds=payload[1], microseconds=payload[2])
    raise ValueError(f"Unknown JSON value tag: {t!r}")


def _guard_to_json(g: GuardExpr | None) -> object:
    if g is None:
        return None
    if isinstance(g, CellRef):
        return {"type": "cell", "key": g.key}
    if isinstance(g, RangeRef):
        return {"type": "range", "key": g.key}
    if isinstance(g, GuardLiteral):
        return {"type": "lit", "value": _value_to_json(g.value)}
    if isinstance(g, Compare):
        return {
            "type": "cmp",
            "op": g.op,
            "left": _guard_to_json(g.left),
            "right": _guard_to_json(g.right),
        }
    if isinstance(g, Arith):
        return {
            "type": "arith",
            "op": g.op,
            "left": _guard_to_json(g.left),
            "right": _guard_to_json(g.right),
        }
    if isinstance(g, Neg):
        return {"type": "neg", "operand": _guard_to_json(g.operand)}
    if isinstance(g, Not):
        return {"type": "not", "operand": _guard_to_json(g.operand)}
    if isinstance(g, And):
        return {"type": "and", "operands": [_guard_to_json(o) for o in g.operands]}
    if isinstance(g, Or):
        return {"type": "or", "operands": [_guard_to_json(o) for o in g.operands]}
    raise ValueError(f"Unsupported guard type for JSON serialization: {type(g)!r}")


def _guard_from_json(v: object) -> GuardExpr | None:
    if v is None:
        return None
    if not isinstance(v, dict):
        raise TypeError("guard must be dict or null")
    d = cast(dict[str, Any], v)
    typ = d.get("type")
    if typ == "cell":
        key = d.get("key")
        if not isinstance(key, str):
            raise TypeError("cell guard key must be str")
        return intern_guard(CellRef(key=cast(NodeKey, key)))
    if typ == "range":
        key = d.get("key")
        if not isinstance(key, str):
            raise TypeError("range guard key must be str")
        return intern_guard(RangeRef(key=cast(NodeKey, key)))
    if typ == "lit":
        return intern_guard(GuardLiteral(value=_value_from_json(d.get("value"))))
    if typ in ("cmp", "arith"):
        op = d.get("op")
        if not isinstance(op, str):
            raise TypeError(f"{typ} op must be str")
        left = _guard_from_json(d.get("left"))
        right = _guard_from_json(d.get("right"))
        if left is None or right is None:
            raise TypeError(f"{typ} left/right cannot be null")
        node_type = Compare if typ == "cmp" else Arith
        return intern_guard(node_type(left=left, op=op, right=right))
    if typ == "neg":
        operand = _guard_from_json(d.get("operand"))
        if operand is None:
            raise TypeError("neg operand cannot be null")
        return intern_guard(Neg(operand=operand))
    if typ == "not":
        operand = _guard_from_json(d.get("operand"))
        if operand is None:
            raise TypeError("not operand cannot be null")
        return intern_guard(Not(operand=operand))
    if typ == "and":
        ops = d.get("operands")
        if not isinstance(ops, list):
            raise TypeError("and operands must be list")
        parts: list[GuardExpr] = []
        for o in ops:
            g = _guard_from_json(o)
            if g is None:
                raise TypeError("and operands cannot be null")
            parts.append(g)
        return intern_guard(And(tuple(parts)))
    if typ == "or":
        ops = d.get("operands")
        if not isinstance(ops, list):
            raise TypeError("or operands must be list")
        parts_o: list[GuardExpr] = []
        for o in ops:
            g = _guard_from_json(o)
            if g is None:
                raise TypeError("or operands cannot be null")
            parts_o.append(g)
        return intern_guard(Or(tuple(parts_o)))
    raise ValueError(f"Unknown guard JSON type: {typ!r}")


def _edge_provenance_to_json(p: EdgeProvenance) -> dict[str, Any]:
    return {
        "causes": sorted(c.name for c in p.causes),
        "direct_sites_normalized": [list(x) for x in p.direct_sites_normalized],
    }


def _edge_provenance_from_json(v: object) -> EdgeProvenance:
    if not isinstance(v, dict):
        raise TypeError("provenance must be dict")
    d = cast(dict[str, Any], v)
    causes_v = d.get("causes")
    if not isinstance(causes_v, list) or not all(isinstance(x, str) for x in causes_v):
        raise TypeError("provenance.causes must be list[str]")
    causes = DependencyCause(0)
    for name in causes_v:
        try:
            causes |= DependencyCause[name]
        except KeyError as e:
            raise TypeError(f"unknown provenance cause: {name!r}") from e
    # Schema 3 payloads also carry `direct_sites_formula`; it is ignored.
    dsn = d.get("direct_sites_normalized", [])
    if not isinstance(dsn, list):
        raise TypeError("provenance sites must be lists")
    return EdgeProvenance(
        causes=causes,
        direct_sites_normalized=tuple((int(a), int(b)) for a, b in dsn),
    )


def _formula_ast_pool_to_json(graph: DependencyGraph) -> tuple[list[Any], dict[AstNode, int]]:
    """Encode each distinct formula AST once; return `(pool, tree -> id)`."""
    ids: dict[AstNode, int] = {}
    encoded: list[Any] = []
    for key in graph:
        node = graph.get_node(key)
        if node is None or node.formula_ast is None:
            continue
        if node.formula_ast not in ids:
            ids[node.formula_ast] = len(encoded)
            encoded.append(ast_to_json(node.formula_ast))
    return encoded, ids


def _formula_asts_from_json(payload: Mapping[str, Any]) -> list[AstNode]:
    raw = payload.get("formula_asts", [])
    if not isinstance(raw, list):
        raise TypeError("formula_asts must be a list")
    return [ast_from_json(item) for item in raw]


def _formula_ast_from_node_payload(
    node_payload: Mapping[str, Any], pool: list[AstNode]
) -> AstNode | None:
    if "formula_ast_id" not in node_payload:
        return None
    intern_id = node_payload["formula_ast_id"]
    if not isinstance(intern_id, int) or isinstance(intern_id, bool):
        raise TypeError("formula_ast_id must be an int")
    if intern_id < 0 or intern_id >= len(pool):
        raise TypeError("formula_ast_id out of range")
    return pool[intern_id]


def _domain_value_to_json(value: Any) -> Any:
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, datetime):
        return {"__t__": "datetime", "v": value.isoformat()}
    if isinstance(value, date):
        return {"__t__": "date", "v": value.isoformat()}
    if isinstance(value, time):
        return {"__t__": "time", "v": value.isoformat()}
    if isinstance(value, timedelta):
        return {"__t__": "timedelta", "v": [value.days, value.seconds, value.microseconds]}
    raise TypeError(
        f"Unsupported validation domain value type for JSON serialization: {type(value)!r}"
    )


def _domain_value_from_json(value: Any) -> Any:
    if isinstance(value, dict) and "__t__" in value:
        tag = value.get("__t__")
        raw = value.get("v")
        if tag == "timedelta":
            if (
                not isinstance(raw, list)
                or len(raw) != 3
                or not all(isinstance(part, int) and not isinstance(part, bool) for part in raw)
            ):
                raise TypeError("validation domain timedelta payload must be [days, seconds, us]")
            return timedelta(days=raw[0], seconds=raw[1], microseconds=raw[2])
        if not isinstance(raw, str):
            raise TypeError(f"validation domain {tag} payload must be str")
        if tag == "datetime":
            return datetime.fromisoformat(raw)
        if tag == "date":
            return date.fromisoformat(raw)
        if tag == "time":
            return time.fromisoformat(raw)
        raise TypeError(f"Unknown validation domain value tag: {tag!r}")
    return value


def _domain_to_json(domain: dict[str, Any] | None) -> dict[str, Any] | None:
    if domain is None:
        return None
    out: dict[str, Any] = {}
    for key, val in domain.items():
        if key == "enum" and isinstance(val, list):
            out[key] = [_domain_value_to_json(member) for member in val]
        else:
            out[key] = val
    return out


def _domain_from_json(domain: dict[str, Any] | None) -> dict[str, Any] | None:
    if domain is None:
        return None
    out: dict[str, Any] = {}
    for key, val in domain.items():
        if key == "enum" and isinstance(val, list):
            out[key] = [_domain_value_from_json(member) for member in val]
        else:
            out[key] = val
    return out


def _suggestion_to_json(item: Any) -> dict[str, Any]:
    rule = item.validation
    return {
        "address": item.address,
        "rule_id": item.rule_id,
        "status": item.status,
        "domain": _domain_to_json(item.domain),
        "allow_blank": item.allow_blank,
        "reason": item.reason,
        "validation": {
            "type": rule.type,
            "operator": rule.operator,
            "formula1": rule.formula1,
            "formula2": rule.formula2,
            "error_style": rule.error_style,
            "show_error_message": rule.show_error_message,
            "show_input_message": rule.show_input_message,
            "show_drop_down": rule.show_drop_down,
            "error": rule.error,
            "error_title": rule.error_title,
            "prompt": rule.prompt,
            "prompt_title": rule.prompt_title,
            "ime_mode": rule.ime_mode,
        },
    }


def _suggestions_from_json(payload: object) -> tuple[Any, ...] | None:
    if payload is None:
        return None
    if not isinstance(payload, list):
        raise TypeError("data_validations must be a list or null")
    from excel_grapher.series_bindings.validation_domains import (
        UNSUPPORTED_REASONS,
        DataValidationRule,
        ValidationDomainSuggestion,
    )

    suggestions: list[ValidationDomainSuggestion] = []
    for raw_item in payload:
        if not isinstance(raw_item, dict):
            raise TypeError("data validation must be an object")
        item = cast(dict[str, Any], raw_item)
        address = item.get("address")
        rule_id = item.get("rule_id")
        status = item.get("status")
        domain = item.get("domain")
        reason = item.get("reason")
        rule = item.get("validation")
        allow_blank = item.get("allow_blank")
        if not isinstance(address, str) or not isinstance(rule_id, str):
            raise TypeError("data validation address and rule_id must be strings")
        if status not in {"domain", "unsupported"}:
            raise TypeError(f"data validation status must be domain or unsupported, got {status!r}")
        if domain is not None and not isinstance(domain, dict):
            raise TypeError("data validation domain must be an object or null")
        if status == "domain" and domain is None:
            raise TypeError("data validation with status='domain' requires a domain object")
        if status == "domain" and reason is not None:
            raise TypeError("data validation with status='domain' must have null reason")
        if status == "unsupported" and domain is not None:
            raise TypeError("data validation with status='unsupported' must have null domain")
        if status == "unsupported" and reason is None:
            raise TypeError("data validation with status='unsupported' requires a reason")
        if reason is not None and reason not in UNSUPPORTED_REASONS:
            raise TypeError(f"unknown data validation reason {reason!r}")
        if not isinstance(rule, dict):
            raise TypeError("data validation rule must be an object")
        if not isinstance(allow_blank, bool):
            raise TypeError("data validation allow_blank must be a bool")
        rule_payload = cast(dict[str, Any], rule)
        domain_payload = _domain_from_json(cast(dict[str, Any] | None, domain))
        suggestions.append(
            ValidationDomainSuggestion(
                address=address,
                rule_id=rule_id,
                status=cast(Literal["domain", "unsupported"], status),
                domain=domain_payload,
                allow_blank=allow_blank,
                validation=DataValidationRule(
                    type=_optional_str(rule_payload, "type"),
                    operator=_optional_str(rule_payload, "operator"),
                    formula1=_optional_str(rule_payload, "formula1"),
                    formula2=_optional_str(rule_payload, "formula2"),
                    error_style=_optional_str(rule_payload, "error_style"),
                    show_error_message=_optional_bool(rule_payload, "show_error_message"),
                    show_input_message=_optional_bool(rule_payload, "show_input_message"),
                    show_drop_down=_optional_bool(rule_payload, "show_drop_down"),
                    error=_optional_str(rule_payload, "error"),
                    error_title=_optional_str(rule_payload, "error_title"),
                    prompt=_optional_str(rule_payload, "prompt"),
                    prompt_title=_optional_str(rule_payload, "prompt_title"),
                    ime_mode=_optional_str(rule_payload, "ime_mode"),
                ),
                reason=cast(
                    Literal[
                        "list_formula",
                        "list_formula_cells",
                        "list_multi_area",
                        "empty_enum",
                        "non_stop",
                        "unsupported_type",
                        "unsupported_operator",
                        "non_literal_bounds",
                        "unreadable",
                    ]
                    | None,
                    reason,
                ),
            )
        )
    return tuple(suggestions)


def _optional_str(payload: dict[str, Any], key: str) -> str | None:
    value = payload.get(key)
    if value is None:
        return None
    if not isinstance(value, str):
        raise TypeError(f"data validation {key} must be a string or null")
    return value


def _optional_bool(payload: dict[str, Any], key: str) -> bool | None:
    value = payload.get(key)
    if value is None:
        return None
    if not isinstance(value, bool):
        raise TypeError(f"data validation {key} must be a bool or null")
    return value


def _json_domains_handle(graph: DependencyGraph) -> dict[str, str] | None:
    handle = getattr(graph, "_domains_handle", None) or getattr(
        getattr(graph, "domains", None), "handle", None
    )
    to_dict = getattr(handle, "to_dict", None)
    if callable(to_dict):
        payload = to_dict()
        if isinstance(payload, dict):
            return {str(key): str(value) for key, value in payload.items()}
    if isinstance(handle, dict):
        return {str(key): str(value) for key, value in handle.items()}
    return None


def graph_to_dict(graph: DependencyGraph) -> dict[str, Any]:
    """Serialize `graph` to a self-describing JSON-compatible dictionary.

    Runtime `_hooks`, `preparsed_formulas`, and `formula_shapes` are omitted.
    """
    formula_asts, formula_ast_ids = _formula_ast_pool_to_json(graph)
    nodes: list[dict[str, Any]] = []
    for key in graph:
        node = graph.get_node(key)
        if node is None:
            continue
        payload: dict[str, Any] = {
            "key": key,
            "address": key,
            "sheet": node.sheet,
            "column": node.column,
            "row": node.row,
            "min_col": node.min_col,
            "min_row": node.min_row,
            "max_col": node.max_col,
            "max_row": node.max_row,
            "formula": node.formula,
            "value": _value_to_json(node.value),
            "is_leaf": node.is_leaf,
            "is_target": node.is_target,
            "metadata": dict(node.metadata),
        }
        if node.formula_ast is not None:
            payload["formula_ast_id"] = formula_ast_ids[node.formula_ast]
        elif node._unparseable_formula is not None:
            payload["unparseable_formula"] = node._unparseable_formula
        if node.is_array_formula:
            payload["is_array_formula"] = True
            if node.array_formula_ref is not None:
                payload["array_formula_ref"] = node.array_formula_ref
        nodes.append(payload)

    edges: list[dict[str, Any]] = []
    range_edges: list[dict[str, Any]] = []
    if graph.edges_materialized:
        for from_key, to_key, edge in graph.iter_direct_edges():
            attrs: dict[str, Any] = {}
            if edge.provenance is not None:
                attrs["provenance"] = _edge_provenance_to_json(edge.provenance)
            edges.append(
                {
                    "from": from_key,
                    "to": to_key,
                    "guard": _guard_to_json(edge.guard),
                    "attrs": attrs,
                }
            )

        for from_key, range_key, edge in graph.iter_range_edges():
            attrs = {}
            if edge.provenance is not None:
                attrs["provenance"] = _edge_provenance_to_json(edge.provenance)
            range_edges.append(
                {
                    "from": from_key,
                    "to": str(range_key),
                    "guard": _guard_to_json(edge.guard),
                    "attrs": attrs,
                }
            )

    result: dict[str, Any] = {
        "format": GRAPH_JSON_FORMAT,
        "schema_version": GRAPH_SCHEMA_VERSION,
        "nodes": nodes,
        "edges": edges,
        "range_edges": range_edges,
        "leaf_classification": graph.leaf_classification,
        "extracted_keys": (
            sorted(graph.extracted_keys) if graph.extracted_keys is not None else None
        ),
        "data_validations": (
            [_suggestion_to_json(item) for item in graph.data_validations]
            if graph.data_validations is not None
            else None
        ),
        "formula_asts": formula_asts,
        "domains_handle": _json_domains_handle(graph),
    }
    if not graph.edges_materialized:
        result["edges_materialized"] = False
    if graph.sheet_order is not None:
        result["sheet_order"] = list(graph.sheet_order)
    if graph.sheet_bounds is not None:
        result["sheet_bounds"] = {k: [v[0], v[1]] for k, v in graph.sheet_bounds.items()}
    if graph.named_ranges:
        result["named_ranges"] = {k: [v[0], v[1]] for k, v in graph.named_ranges.items()}
    if graph.named_range_ranges:
        result["named_range_ranges"] = {
            k: [v[0], v[1], v[2]] for k, v in graph.named_range_ranges.items()
        }
    return result


def graph_from_dict(payload: Mapping[str, Any]) -> DependencyGraph:
    """Rebuild a `DependencyGraph` from a `graph_to_dict` payload.

    `formula_shapes`, `preparsed_formulas`, and `_hooks` are omitted (`None` /
    empty). Call `warm_formula_shapes` / `warm_preparsed_formulas` after load
    if you want those overlays.
    """
    from .graph import DependencyGraph

    if not isinstance(payload, Mapping):
        raise TypeError("graph payload must be a mapping")

    fmt = payload.get("format")
    if fmt is not None and fmt != GRAPH_JSON_FORMAT:
        raise ValueError(f"Unsupported graph payload format: {fmt!r}")

    schema_version = payload.get("schema_version")
    if schema_version is not None:
        if not isinstance(schema_version, int) or isinstance(schema_version, bool):
            raise TypeError("graph schema_version must be an int")
        if schema_version < 1 or schema_version > GRAPH_SCHEMA_VERSION:
            raise ValueError(
                f"Unsupported graph schema_version: {schema_version} "
                f"(supported: 1..{GRAPH_SCHEMA_VERSION})"
            )

    nodes_v = payload["nodes"]
    edges_v = payload["edges"]
    range_edges_v = payload.get("range_edges")
    leaf_cls = payload.get("leaf_classification")
    if not isinstance(nodes_v, list) or not isinstance(edges_v, list):
        raise TypeError("graph nodes/edges must be lists")
    if range_edges_v is not None and not isinstance(range_edges_v, list):
        raise TypeError("graph range_edges must be a list")

    edges_materialized = payload.get("edges_materialized", True)
    if not isinstance(edges_materialized, bool):
        raise TypeError("edges_materialized must be bool")
    g = DependencyGraph(edges_materialized=edges_materialized)

    sheet_order = payload.get("sheet_order")
    if sheet_order is not None:
        if not isinstance(sheet_order, list) or not all(isinstance(s, str) for s in sheet_order):
            raise TypeError("sheet_order must be list[str] or null")
        g.sheet_order = cast(list[str], list(sheet_order))

    sheet_bounds = payload.get("sheet_bounds")
    if sheet_bounds is not None:
        if not isinstance(sheet_bounds, dict):
            raise TypeError("sheet_bounds must be dict or null")
        parsed_bounds: dict[str, tuple[int, int]] = {}
        for sh, pair in sheet_bounds.items():
            if not isinstance(sh, str) or not isinstance(pair, list) or len(pair) != 2:
                raise TypeError("sheet_bounds entries must map sheet name to [max_row, max_col]")
            parsed_bounds[sh] = (int(pair[0]), int(pair[1]))
        g.sheet_bounds = parsed_bounds

    named_ranges = payload.get("named_ranges")
    if named_ranges is not None:
        if not isinstance(named_ranges, dict):
            raise TypeError("named_ranges must be dict or null")
        parsed_nr: dict[str, tuple[str, str]] = {}
        for name, target in named_ranges.items():
            if (
                not isinstance(name, str)
                or not isinstance(target, (list, tuple))
                or len(target) != 2
                or not all(isinstance(part, str) for part in target)
            ):
                raise TypeError("named_ranges entries must map name to [sheet, cell]")
            parsed_nr[name] = (target[0], target[1])
        g.named_ranges = parsed_nr or None

    named_range_ranges = payload.get("named_range_ranges")
    if named_range_ranges is not None:
        if not isinstance(named_range_ranges, dict):
            raise TypeError("named_range_ranges must be dict or null")
        parsed_nrr: dict[str, tuple[str, str, str]] = {}
        for name, target in named_range_ranges.items():
            if (
                not isinstance(name, str)
                or not isinstance(target, (list, tuple))
                or len(target) != 3
                or not all(isinstance(part, str) for part in target)
            ):
                raise TypeError(
                    "named_range_ranges entries must map name to [sheet, start_cell, end_cell]"
                )
            parsed_nrr[name] = (target[0], target[1], target[2])
        g.named_range_ranges = parsed_nrr or None

    extracted_keys = payload.get("extracted_keys")
    if extracted_keys is not None:
        if not isinstance(extracted_keys, list) or not all(
            isinstance(k, str) for k in extracted_keys
        ):
            raise TypeError("extracted_keys must be list[str] or null")
        g.extracted_keys = frozenset(cast(list[NodeKey], extracted_keys))

    g.data_validations = _suggestions_from_json(payload.get("data_validations"))

    if leaf_cls is not None:
        if not isinstance(leaf_cls, dict) or not all(
            isinstance(k, str) and isinstance(v, str) for k, v in leaf_cls.items()
        ):
            raise TypeError("leaf_classification must be dict[str,str]")
        g.leaf_classification = cast(dict[str, str], leaf_cls)

    formula_asts = _formula_asts_from_json(payload)

    for n in nodes_v:
        if not isinstance(n, dict):
            raise TypeError("node must be dict")
        address = n.get("address")
        if address is None:
            address = n.get("key")
        formula = cast(str | None, n["formula"])
        formula_ast = _formula_ast_from_node_payload(n, formula_asts)
        unparseable = n.get("unparseable_formula")
        if unparseable is not None and not isinstance(unparseable, str):
            raise TypeError("unparseable_formula must be a string")
        fallback = unparseable
        value = _value_from_json(n["value"])
        is_leaf = bool(n["is_leaf"])
        is_target = bool(n.get("is_target", False))
        metadata = cast(dict[str, Any], n.get("metadata", {}))
        is_array_formula = bool(n.get("is_array_formula", False))
        array_formula_ref = n.get("array_formula_ref")
        if array_formula_ref is not None and not isinstance(array_formula_ref, str):
            raise TypeError("array_formula_ref must be a string")
        if address is not None:
            parsed = parse_node_key(cast(str, address))
            if not isinstance(parsed, CellKey):
                raise TypeError(
                    f"Graph nodes must be cells; got {type(parsed).__name__}: {address!r}"
                )
            node = Node(
                sheet=cast(str | None, n.get("sheet")),
                column=cast(str | None, n.get("column")),
                row=None if n.get("row") is None else int(n["row"]),
                formula=formula,
                normalized_formula=fallback,
                value=value,
                is_leaf=is_leaf,
                is_target=is_target,
                metadata=metadata,
                address=parsed,
                formula_ast=formula_ast,
                is_array_formula=is_array_formula,
                array_formula_ref=array_formula_ref,
            )
        else:
            node = Node(
                sheet=cast(str, n["sheet"]),
                column=cast(str, n["column"]),
                row=int(n["row"]),
                formula=formula,
                normalized_formula=fallback,
                value=value,
                is_leaf=is_leaf,
                is_target=is_target,
                metadata=metadata,
                formula_ast=formula_ast,
                is_array_formula=is_array_formula,
                array_formula_ref=array_formula_ref,
            )
        g.add_node(node)

    if g.edges_materialized:
        for e in edges_v:
            if not isinstance(e, dict):
                raise TypeError("edge must be dict")
            from_key = cast(NodeKey, e["from"])
            to_key = cast(NodeKey, e["to"])
            guard = _guard_from_json(e.get("guard"))
            attrs = e.get("attrs", {})
            if not isinstance(attrs, dict):
                raise TypeError("edge attrs must be dict")
            provenance = None
            if "provenance" in attrs:
                provenance = _edge_provenance_from_json(attrs["provenance"])
            g.add_edge(from_key, to_key, guard=guard, provenance=provenance)

        if range_edges_v:
            for re_item in range_edges_v:
                if not isinstance(re_item, dict):
                    raise TypeError("range_edge must be dict")
                from_key = cast(NodeKey, re_item["from"])
                to_range = re_item["to"]
                if not isinstance(to_range, str):
                    raise TypeError("range_edge 'to' must be str")
                guard = _guard_from_json(re_item.get("guard"))
                attrs = re_item.get("attrs", {})
                if not isinstance(attrs, dict):
                    raise TypeError("range_edge attrs must be dict")
                provenance = None
                if "provenance" in attrs:
                    provenance = _edge_provenance_from_json(attrs["provenance"])
                g.add_range_edge(from_key, to_range, guard=guard, provenance=provenance)

        g.rebuild_adjacency()

    handle_payload = payload.get("domains_handle")
    if isinstance(handle_payload, dict):
        from excel_grapher.series_bindings.domains import SeriesDomainHandle, SeriesDomainIndex

        handle = SeriesDomainHandle.from_dict(
            {str(key): value for key, value in handle_payload.items()}
        )
        g._domains_handle = handle
        index = SeriesDomainIndex.from_handle(handle, graph=g)
        if index is not None:
            g.domains = index
            g.cell_type_env = index
    return g


# Backward-compatible aliases during migration from cache.py.
dependency_graph_to_json = graph_to_dict
dependency_graph_from_json = graph_from_dict


def _validate_format(fmt: str) -> GraphFormat:
    if fmt not in _VALID_FORMATS:
        raise ValueError(
            f"Unsupported graph serialization format: {fmt!r} (expected 'pickle' or 'json')"
        )
    return cast(GraphFormat, fmt)


def _infer_format_from_path(path: Path, *, default: GraphFormat) -> GraphFormat:
    suffixes = [s.lower() for s in path.suffixes]
    if suffixes and suffixes[-1] == ".gz":
        suffixes = suffixes[:-1]
    if suffixes and suffixes[-1] == ".json":
        return "json"
    if suffixes and suffixes[-1] in {".pkl", ".pickle"}:
        return "pickle"
    return default


def _is_gzip_file(path: Path) -> bool:
    with path.open("rb") as f:
        return f.read(len(_GZIP_MAGIC)) == _GZIP_MAGIC


def _sniff_graph_format(path: Path) -> GraphFormat:
    opener = gzip.open if _is_gzip_file(path) else open
    with opener(path, "rb") as f:
        head = f.read(64)
    if head.startswith(_GRAPH_BLOB_MAGIC):
        return "pickle"
    stripped = head.lstrip()
    if stripped.startswith(b"{"):
        return "json"
    return "pickle"


def _write_json_file(path: Path, payload: object, *, compress: bool) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    data = json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")
    if compress:
        with gzip.open(tmp, "wb") as f:
            f.write(data)
    else:
        tmp.write_bytes(data)
    tmp.replace(path)


def _read_json_file(path: Path) -> object:
    if _is_gzip_file(path):
        with gzip.open(path, "rb") as f:
            raw = f.read()
    else:
        raw = path.read_bytes()
    return json.loads(raw.decode("utf-8"))


def dump_graph(
    graph: DependencyGraph,
    path: str | Path,
    *,
    format: GraphFormat | None = None,
    compress: bool | None = None,
) -> None:
    """Serialize `graph` to `path` as `"pickle"` (default) or `"json"`.

    Args:
        graph: Graph to serialize.
        path: Destination path. Parent directories are created as needed.
        format: Wire format (`"pickle"` or `"json"`). When omitted, inferred
            from `path` (`.json` / `.json.gz` -> `"json"`, otherwise `"pickle"`).
        compress: Gzip the output when True. When omitted, gzip is used if
            `path` ends with `.gz`.
    """
    dest = Path(path)
    resolved_format = (
        _infer_format_from_path(dest, default="pickle")
        if format is None
        else _validate_format(format)
    )
    use_gzip = dest.suffix.lower() == ".gz" if compress is None else compress
    if resolved_format == "pickle":
        _dump_graph_pickle(graph, dest, compress=use_gzip)
        return
    _write_json_file(dest, graph_to_dict(graph), compress=use_gzip)


def load_graph(
    path: str | Path,
    *,
    format: GraphFormat | None = None,
) -> DependencyGraph:
    """Load a `DependencyGraph` written by `dump_graph` or legacy `pickle`.

    Sniffs gzip compression and wire format automatically when `format` is
    omitted (`EGDG` multipart pickle, `{` JSON, or legacy pickle fallback).

    `formula_shapes`, `preparsed_formulas`, and `_hooks` are omitted (`None` /
    empty). Call `warm_formula_shapes` / `warm_preparsed_formulas` after load
    if you want those overlays.

    Args:
        path: Source file path.
        format: Explicit wire format (`"pickle"` or `"json"`), or `None` to
            auto-detect from file content.
    """
    source = Path(path)
    resolved_format = _sniff_graph_format(source) if format is None else _validate_format(format)
    if resolved_format == "pickle":
        return cast("DependencyGraph", _load_graph_pickle(source))
    payload = _read_json_file(source)
    if not isinstance(payload, dict):
        raise TypeError("JSON graph file must contain a top-level object")
    return graph_from_dict(cast(dict[str, Any], payload))
