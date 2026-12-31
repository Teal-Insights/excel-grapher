"""Shared helpers for inverted-tree shape-unit tests."""

from __future__ import annotations

import contextlib
import copy
import dataclasses
import importlib
import inspect
import re
import sys
import types
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any, cast

import pytest
from fastpyxl.utils.cell import column_index_from_string, get_column_letter

from excel_grapher.core.address_keys import (
    format_key,
    format_range_key,
    parse_address,
    split_address_on_colon,
)
from excel_grapher.exporter.inverted_tree.catalog import (
    BoundSeries,
    SeriesCatalog,
    build_catalog,
    build_schedule_index,
)
from excel_grapher.exporter.inverted_tree.deps import SeriesDeps, collect_all_deps
from excel_grapher.exporter.inverted_tree.emit import generate_inverted_tree_modules
from excel_grapher.grapher import create_dependency_graph
from excel_grapher.grapher.blank_ranges import normalize_blank_range_specs
from excel_grapher.grapher.dynamic_refs import DynamicRefConfig
from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.series_bindings import validate_bindings_document
from excel_grapher.series_bindings.types import WorkbookSeriesBindings
from excel_grapher.series_bindings.workflow import all_series_targets

_CELL_COORD_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_FORMULA_A1_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"(?P<sheet>'(?:[^']|'')+'!|[A-Za-z_][\w.]*!)?"
    r"(?P<coord>\$?[A-Za-z]{1,3}\$?\d+)"
    r"(?![A-Za-z0-9_(])"
)


def make_catalog(
    series: dict[str, BoundSeries],
    order: tuple[str, ...],
    address_to_id: dict[str, str],
) -> SeriesCatalog:
    """Assemble a catalog, computing the schedule index from `series`."""
    return SeriesCatalog(
        series=series,
        order=order,
        address_to_id=address_to_id,
        schedule=build_schedule_index(series),
    )


def plant_formula_caches(
    path: Path,
    cached_values: Mapping[str, Mapping[str, object]],
) -> Path:
    """Populate XML cached values `<v>` on formula cells across named sheets."""
    import xml.etree.ElementTree as ET
    import zipfile
    from xml.sax.saxutils import escape

    with zipfile.ZipFile(path) as archive:
        payloads = {name: archive.read(name) for name in archive.namelist()}

    wb_root = ET.fromstring(payloads["xl/workbook.xml"])
    rels_root = ET.fromstring(payloads["xl/_rels/workbook.xml.rels"])
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    office_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rid_to_target = {
        rel.attrib["Id"]: rel.attrib["Target"].lstrip("/")
        for rel in rels_root.findall(f"{{{rel_ns}}}Relationship")
    }
    sheet_to_path: dict[str, str] = {}
    for sheet_el in wb_root.findall(f".//{{{main_ns}}}sheet"):
        rid = sheet_el.attrib[f"{{{office_rel_ns}}}id"]
        target = rid_to_target[rid]
        if not target.startswith("xl/"):
            target = f"xl/{target}"
        sheet_to_path[sheet_el.attrib["name"]] = target

    for sheet_name, cells in cached_values.items():
        sheet_path = sheet_to_path[sheet_name]
        xml = payloads[sheet_path].decode("utf-8")
        for coord, value in cells.items():
            match = re.search(rf'<c\b[^>]*\br="{re.escape(coord)}"[^>]*>.*?</c>', xml, re.DOTALL)
            if match is None:
                raise AssertionError(f"{sheet_name}!{coord} cell not found")
            cell = match.group(0)
            if "<f" not in cell:
                raise AssertionError(f"{sheet_name}!{coord} is not a formula cell")
            is_str = isinstance(value, str)
            text = (
                escape(value)
                if is_str
                else ("1" if value is True else "0" if value is False else str(value))
            )
            if is_str:
                open_end = cell.find(">")
                open_tag = cell[:open_end]
                if ' t="' in open_tag:
                    open_tag = re.sub(r' t="[^"]*"', ' t="str"', open_tag)
                else:
                    open_tag = open_tag + ' t="str"'
                cell = open_tag + cell[open_end:]
            if re.search(r"<v\s*/>", cell):
                cell = re.sub(r"<v\s*/>", f"<v>{text}</v>", cell, count=1)
            elif "<v>" in cell or "<v " in cell:
                cell = re.sub(r"<v[^>]*>.*?</v>", f"<v>{text}</v>", cell, count=1, flags=re.DOTALL)
            else:
                cell = cell[:-4] + f"<v>{text}</v></c>"
            xml = xml[: match.start()] + cell + xml[match.end() :]
        payloads[sheet_path] = xml.encode("utf-8")

    with zipfile.ZipFile(path, "w") as archive:
        for name, data in payloads.items():
            archive.writestr(name, data)
    return path


def write_workbook(
    path: Path,
    sheets: Mapping[str, Mapping[str, object]],
    *,
    defined_names: Mapping[str, str] | None = None,
    cached_values: Mapping[str, Mapping[str, object]] | None = None,
) -> Path:
    """Write a multi-sheet workbook with `fastpyxl` (formulas as `=...` strings)."""
    from fastpyxl import Workbook
    from fastpyxl.workbook.defined_name import DefinedName

    wb = Workbook()
    default = wb.active
    first = True
    for title, cells in sheets.items():
        if first:
            ws = default
            ws.title = title
            first = False
        else:
            ws = wb.create_sheet(title)
        for addr, value in cells.items():
            ws[addr] = value
    if defined_names:
        for name, attr_text in defined_names.items():
            wb.defined_names.add(DefinedName(name, attr_text=attr_text))
    wb.save(path)
    if cached_values:
        plant_formula_caches(path, cached_values)
    return path


def series_entry(
    series_id: str,
    data_range: str,
    *,
    layout: str = "scalar",
    direction: str = "input",
    dtype: str = "float",
    header_row: int | None = None,
    label_column: str | None = None,
    compute_name: str | None = None,
    key: Sequence[str] | None = None,
    key_concept: str = "TIME_PERIOD",
    key_read: str = "int",
    domain: Mapping[str, Any] | None = None,
    value_map: Mapping[Any, Any] | None = None,
) -> dict[str, Any]:
    """Build a minimal series dict that passes schema validation."""
    sheet = data_range.split("!", 1)[0]
    dimensions: list[dict[str, Any]] = []
    key_fields = list(key) if key is not None else []
    if layout in {"series", "row_series"} and header_row is not None:
        dimensions.append(
            {
                "concept": key_concept,
                "role": "key",
                "scope": "cell",
                "bind": {"kind": "column_header", "header_row": header_row, "read": key_read},
            }
        )
        if key is None:
            key_fields = [key_concept]
    elif layout in {"series", "row_series"} and label_column is not None:
        dimensions.append(
            {
                "concept": key_concept,
                "role": "key",
                "scope": "cell",
                "bind": {"kind": "row_label", "label_column": label_column, "read": key_read},
            }
        )
        if key is None:
            key_fields = [key_concept]
    entry: dict[str, Any] = {
        "id": series_id,
        "sheet": sheet,
        "data_range": data_range,
        "layout": layout,
        "structure": {
            "measure": {
                "concept": "OBS_VALUE",
                "dtype": dtype,
                "bind": {"kind": "data_cell", "read": dtype if dtype != "number" else "float"},
            },
            "dimensions": dimensions,
        },
        "key": key_fields,
    }
    if direction == "input":
        entry["input"] = {}
        if domain is not None:
            entry["input"]["domain"] = dict(domain)
        if value_map is not None:
            entry["input"]["value_map"] = dict(value_map)
    elif direction == "output":
        entry["output"] = {"compute": {"name": compute_name or f"compute_{series_id}"}}
    elif direction == "internal":
        entry["internal"] = {}
    elif direction == "constant":
        entry["constant"] = {}
    else:
        raise ValueError(f"unknown direction {direction!r}")
    return entry


def bindings_document(*series: dict[str, Any], schema_version: str = "1.13.0") -> dict[str, Any]:
    return {
        "schema_version": schema_version,
        "concept_scheme": {
            "id": "inverted_tree_shape",
            "concepts": [
                {"id": "TIME_PERIOD", "dtype": "int"},
                {"id": "OBS_VALUE", "dtype": "number"},
                {"id": "COUNTRY", "dtype": "string"},
                {"id": "SCENARIO", "dtype": "string"},
                {"id": "SHOCK_PARAMETER", "dtype": "string"},
            ],
        },
        "series": list(series),
    }


def inverted_graph_parts(
    workbook: Path,
    document: dict[str, Any],
    *,
    dynamic_refs: DynamicRefConfig | None = None,
    blank_ranges: Sequence[str] | None = None,
) -> tuple[SeriesCatalog, dict[str, SeriesDeps], DependencyGraph]:
    """Return catalog, first-level deps, and graph for inverted-tree emit tests."""
    bindings: WorkbookSeriesBindings = validate_bindings_document(document)
    targets = all_series_targets(bindings, workbook=workbook)
    graph = create_dependency_graph(
        workbook,
        targets,
        load_values=True,
        use_cached_dynamic_refs=dynamic_refs is None,
        dynamic_refs=dynamic_refs,
        capture_dependency_provenance=True,
        blank_ranges=blank_ranges,
    )
    catalog = build_catalog(bindings, workbook=workbook, graph=graph, blank_ranges=blank_ranges)
    return (
        catalog,
        collect_all_deps(catalog, graph, blank_rects=normalize_blank_range_specs(blank_ranges)),
        graph,
    )


def generate_inverted(
    workbook: Path,
    document: dict[str, Any],
    *,
    dynamic_refs: DynamicRefConfig | None = None,
    blank_ranges: Sequence[str] | None = None,
) -> dict[str, str]:
    bindings: WorkbookSeriesBindings = validate_bindings_document(document)
    targets = all_series_targets(bindings, workbook=workbook)
    graph = create_dependency_graph(
        workbook,
        targets,
        load_values=True,
        use_cached_dynamic_refs=dynamic_refs is None,
        dynamic_refs=dynamic_refs,
        capture_dependency_provenance=True,
        blank_ranges=blank_ranges,
    )
    return generate_inverted_tree_modules(
        graph,
        series_bindings=bindings,
        bindings_workbook=workbook,
        blank_ranges=blank_ranges,
    )


def compute_scalar_cases(
    tmp_path: Path,
    cells: dict[str, object],
    formulas: Sequence[str],
    *,
    row: int = 9,
) -> dict[str, object]:
    """Export independent scalar formulas over the same constants in one package.

    Keep outputs on one row for ROW() tests, beyond the input columns A:G.
    Only plain results escape this helper, never imported package state.
    """
    assert len(formulas) == len(set(formulas))
    outputs = {f"{get_column_letter(i)}{row}": formula for i, formula in enumerate(formulas, 8)}
    assert not cells.keys() & outputs.keys()
    workbook = write_workbook(tmp_path / "cases.xlsx", {"Engine": {**cells, **outputs}})
    document = bindings_document(
        *(
            series_entry(f"value_{i}", f"Engine!{cell}", direction="constant")
            for i, cell in enumerate(cells)
        ),
        *(
            series_entry(f"result_{i}", f"Engine!{cell}", direction="output")
            for i, cell in enumerate(outputs)
        ),
    )
    name = "scalar_cases"
    try:
        pkg = load_package(generate_inverted(workbook, document), tmp_path, name=name)
        return {formula: call_compute(pkg, f"result_{i}", {}) for i, formula in enumerate(formulas)}
    finally:
        unload_package(name)


def unload_package(name: str, tmp_path: Path | None = None) -> None:
    """Drop `name` from `sys.modules` and remove `tmp_path` from `sys.path`."""
    for key in list(sys.modules):
        if key == name or key.startswith(name + "."):
            del sys.modules[key]
    if tmp_path is None:
        return
    path_str = str(tmp_path)
    with contextlib.suppress(ValueError):
        sys.path.remove(path_str)


def load_package(
    modules: Mapping[str, str],
    tmp_path: Path,
    name: str = "inv_pkg",
) -> types.ModuleType:
    pkg = tmp_path / name
    pkg.mkdir(parents=True, exist_ok=True)
    for filename, content in modules.items():
        (pkg / filename).write_text(content, encoding="utf-8")
    path_str = str(tmp_path)
    inserted = path_str not in sys.path
    if inserted:
        sys.path.insert(0, path_str)
    try:
        for key in list(sys.modules):
            if key == name or key.startswith(name + "."):
                del sys.modules[key]
        imported = importlib.import_module(name)
        for sub in ("api", "model", "internals", "runtime", "data", "validation"):
            importlib.import_module(f"{name}.{sub}")
        return imported
    finally:
        if inserted:
            with contextlib.suppress(ValueError):
                sys.path.remove(path_str)


def inputs_class_for(pkg: Any, function: Callable[..., object]) -> type:
    """Return the generated Inputs dataclass annotated on `function`."""
    original = getattr(function, "__wrapped__", function)
    annotation = original.__annotations__["inputs"]
    if isinstance(annotation, str):
        return getattr(pkg, annotation)
    return annotation


def bound_inputs(pkg: Any, function: Callable[..., object], **kwargs: object) -> Any:
    """Build the Inputs bundle for `function` from leaf keyword arguments."""
    cls = inputs_class_for(pkg, function)
    accepted = set(input_field_names(pkg, function))
    filtered = {key: value for key, value in kwargs.items() if key in accepted}
    stage1_names = getattr(cls, "STAGE1_INPUTS", ())
    if stage1_names:
        stage1_kwargs = {k: filtered[k] for k in stage1_names if k in filtered}
        stage2_kwargs = {k: v for k, v in filtered.items() if k not in stage1_names}
        return cast(Any, cls).stage(**stage1_kwargs).bind(**stage2_kwargs)
    return cls(**filtered)


def input_field_names(pkg: Any, function: Callable[..., object]) -> tuple[str, ...]:
    """Leaf names declared on the generated Inputs class for `function`."""
    cls = inputs_class_for(pkg, function)
    declared = getattr(cls, "_INPUT_IDS", ())
    if declared:
        return tuple(declared)
    return tuple(field.name for field in dataclasses.fields(cls))


def required_param_names(function: Callable[..., object]) -> tuple[str, ...]:
    """Required parameter names on `function`'s real signature."""
    names: list[str] = []
    for name, parameter in inspect.signature(function).parameters.items():
        if parameter.default is inspect.Parameter.empty:
            names.append(name)
    return tuple(names)


def all_param_names(function: Callable[..., object]) -> tuple[str, ...]:
    """All parameter names on `function`'s real signature."""
    return tuple(inspect.signature(function).parameters)


def transpose_cell_coord(coord: str) -> str:
    """Swap the column and row indexes of an A1 coordinate (`B1` -> `A2`)."""
    match = _CELL_COORD_RE.fullmatch(coord.strip())
    if match is None:
        raise ValueError(f"not an A1 cell coordinate: {coord!r}")
    abs_col, col, abs_row, row = match.groups()
    new_col = get_column_letter(int(row))
    new_row = column_index_from_string(col.upper())
    return f"{abs_row}{new_col}{abs_col}{new_row}"


def _order_cell_pair(start: str, end: str) -> tuple[str, str]:
    start_match = _CELL_COORD_RE.fullmatch(start)
    end_match = _CELL_COORD_RE.fullmatch(end)
    if start_match is None or end_match is None:
        return start, end
    start_col = column_index_from_string(start_match.group(2).upper())
    start_row = int(start_match.group(4))
    end_col = column_index_from_string(end_match.group(2).upper())
    end_row = int(end_match.group(4))
    if (end_col, end_row) < (start_col, start_row):
        return end, start
    return start, end


def transpose_address(address: str) -> str:
    """Transpose a bare, sheet-qualified, or same-sheet range address."""
    split = split_address_on_colon(address)
    if split is None:
        if "!" not in address:
            return transpose_cell_coord(address)
        sheet, cell = parse_address(address)
        return format_key(sheet, transpose_cell_coord(cell))
    left, right = split
    if "!" in left:
        sheet, start = parse_address(left)
    else:
        sheet, start = "", left
    if "!" in right:
        _end_sheet, end = parse_address(right)
    else:
        end = right
    start_t, end_t = _order_cell_pair(transpose_cell_coord(start), transpose_cell_coord(end))
    if not sheet:
        return f"{start_t}:{end_t}"
    return format_range_key(sheet, start_t, end_t)


def transpose_formula(text: str) -> str:
    """Rewrite A1 references in an Excel formula by swapping axes."""
    if not isinstance(text, str) or not text.startswith("="):
        return text
    parts: list[str] = []
    index = 0
    in_string = False
    while index < len(text):
        char = text[index]
        if char == '"':
            in_string = not in_string
            parts.append(char)
            index += 1
            continue
        if not in_string:
            match = _FORMULA_A1_RE.match(text, index)
            if match is not None:
                sheet = match.group("sheet") or ""
                parts.append(sheet + transpose_cell_coord(match.group("coord")))
                index = match.end()
                continue
        parts.append(char)
        index += 1
    return "".join(parts)


def transpose_sheets(
    sheets: Mapping[str, Mapping[str, object]],
) -> dict[str, dict[str, object]]:
    """Transpose every cell and formula reference in a multi-sheet mapping."""
    result: dict[str, dict[str, object]] = {}
    for title, cells in sheets.items():
        moved: dict[str, object] = {}
        for addr, value in cells.items():
            new_value = transpose_formula(value) if isinstance(value, str) else value
            moved[transpose_cell_coord(addr)] = new_value
        result[title] = moved
    return result


def _transpose_bind(bind: dict[str, Any]) -> dict[str, Any]:
    kind = bind.get("kind")
    if kind == "column_header":
        header_row = int(bind["header_row"])
        return {
            key: value
            for key, value in bind.items()
            if key not in {"kind", "header_row", "label_column"}
        } | {
            "kind": "row_label",
            "label_column": get_column_letter(header_row),
        }
    if kind == "row_label":
        label_column = str(bind["label_column"])
        return {
            key: value
            for key, value in bind.items()
            if key not in {"kind", "header_row", "label_column"}
        } | {
            "kind": "column_header",
            "header_row": column_index_from_string(label_column),
        }
    if kind == "row_index":
        return {**bind, "kind": "column_letter"}
    if kind == "column_letter":
        return {**bind, "kind": "row_index"}
    return bind


def _walk_transpose_binds(node: Any) -> Any:
    if isinstance(node, dict):
        if "kind" in node and node["kind"] in {
            "column_header",
            "row_label",
            "row_index",
            "column_letter",
        }:
            return _transpose_bind(
                {key: _walk_transpose_binds(value) for key, value in node.items()}
            )
        return {key: _walk_transpose_binds(value) for key, value in node.items()}
    if isinstance(node, list):
        return [_walk_transpose_binds(item) for item in node]
    return node


def transpose_bindings(document: Mapping[str, Any]) -> dict[str, Any]:
    """Swap row/column binds and transpose `data_range`s."""
    doc = copy.deepcopy(dict(document))
    for series in doc.get("series", []):
        if "data_range" in series:
            series["data_range"] = transpose_address(str(series["data_range"]))
        if "structure" in series:
            series["structure"] = _walk_transpose_binds(series["structure"])
    return doc


def load_workbook_sheets(path: Path) -> dict[str, dict[str, object]]:
    """Read stored cell values (formulas as `=...` strings) from `path`."""
    from fastpyxl import load_workbook

    workbook = load_workbook(path)
    sheets: dict[str, dict[str, object]] = {}
    for worksheet in workbook.worksheets:
        cells: dict[str, object] = {}
        for row in worksheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                value = cell.value
                if isinstance(value, str) and not value.startswith("="):
                    cells[cell.coordinate] = value
                elif getattr(value, "text", None) is not None:
                    text = str(value.text)
                    cells[cell.coordinate] = text if text.startswith("=") else f"={text}"
                else:
                    cells[cell.coordinate] = value
        sheets[worksheet.title] = cells
    return sheets


def write_oriented_workbook(
    path: Path,
    sheets: Mapping[str, Mapping[str, object]],
    *,
    orientation: str,
) -> Path:
    """Write `sheets`, transposing when `orientation` is `vertical`."""
    if orientation == "vertical":
        sheets = transpose_sheets(sheets)
    elif orientation != "horizontal":
        raise ValueError(f"orientation must be horizontal or vertical; got {orientation!r}")
    return write_workbook(path, sheets)


def oriented_document(document: Mapping[str, Any], orientation: str) -> dict[str, Any]:
    """Return `document`, transposed when `orientation` is `vertical`."""
    if orientation == "vertical":
        return transpose_bindings(document)
    if orientation != "horizontal":
        raise ValueError(f"orientation must be horizontal or vertical; got {orientation!r}")
    return dict(document)


def oriented_addresses(addresses: Sequence[str], orientation: str) -> tuple[str, ...]:
    """Transpose sheet-qualified addresses when `orientation` is `vertical`."""
    if orientation == "horizontal":
        return tuple(addresses)
    return tuple(transpose_address(address) for address in addresses)


def _snapshot_domain(domain: object, pkg: Any) -> Any:
    """Materialize a `DomainTemplate` over its snapshot keys for input construction."""
    domain_from_axes = getattr(domain, "domain_from_axes", None)
    axes = getattr(domain, "axes", None)
    if domain_from_axes is None or axes is None:
        return domain
    bound = []
    for axis in axes:
        snapshot = getattr(axis, "snapshot", None)
        if snapshot is None:
            bound.append(axis)
            continue
        bound.append(pkg.Axis(axis.name, snapshot, axis.key_type))
    return domain_from_axes(tuple(bound))


def named_input_kwargs(pkg: Any, catalog: SeriesCatalog, graph: DependencyGraph) -> dict[str, Any]:
    """Supply graph values by coordinate without changing Excel input types."""
    values = {}
    for series in catalog.input_series():
        if series.graph_cells is not None and not series.graph_cells:
            continue
        if series.single_valued:
            node = graph.get_node(series.cells[0])
            values[series.series_id] = None if node is None else node.value
            continue
        domain = _snapshot_domain(getattr(pkg.data, series.series_id.upper()).required, pkg)
        records = []
        cells = series.coordinate_cells
        for coordinate in domain:
            node = graph.get_node(cells[coordinate])
            records.append((coordinate, None if node is None else node.value))
        values[series.series_id] = pkg.Tensor.from_records(domain=domain, records=records)
    return values


def _evaluator_pairs(series: BoundSeries, got: Any) -> list[tuple[str, Any]]:
    """Pair evaluator cells with package values, mapping runtime keys by position."""
    cells_by_coordinate = series.coordinate_cells
    snapshot = [coord for coord in series.tensor_domain if coord in series.required_coordinates]
    runtime = list(got.domain)
    if runtime == snapshot:
        return [(cells_by_coordinate[coord], got[coord]) for coord in runtime]
    if len(runtime) != len(snapshot):
        raise AssertionError(
            f"{series.series_id}: runtime domain {runtime!r} does not align with "
            f"snapshot coordinates {snapshot!r}"
        )
    return [
        (cells_by_coordinate[snapshot_coord], got[runtime_coord])
        for runtime_coord, snapshot_coord in zip(runtime, snapshot, strict=True)
    ]


def invoke_public_compute(
    pkg: types.ModuleType, function: Callable[..., object], kwargs: Mapping[str, object]
) -> Any:
    """Call a public `compute_*` or an internals helper with the accepted kwargs."""
    original = getattr(function, "__wrapped__", function)
    parameters = list(inspect.signature(original).parameters)
    if parameters == ["inputs"]:
        return function(bound_inputs(pkg, function, **dict(kwargs)))
    accepted = set(parameters)
    return function(**{key: value for key, value in kwargs.items() if key in accepted})


def call_compute(pkg: types.ModuleType, series_id: str, kwargs: Mapping[str, object]) -> Any:
    """Call `pkg.compute_<series_id>` with the intersection of `kwargs`."""
    return invoke_public_compute(pkg, getattr(pkg, f"compute_{series_id}"), kwargs)


def assert_package_matches_evaluator(
    workbook: Path,
    document: dict[str, Any],
    tmp_path: Path,
    name: str,
    *,
    dynamic_refs: DynamicRefConfig | None = None,
    blank_ranges: Sequence[str] | None = None,
) -> types.ModuleType:
    """Export `document`, then compare every formula series with the evaluator.

    Formula series are evaluated in statement order; each computed tensor feeds
    later helpers, so the first divergence names the root cause.
    """
    from excel_grapher.evaluator import FormulaEvaluator

    catalog, deps, graph = inverted_graph_parts(
        workbook, document, dynamic_refs=dynamic_refs, blank_ranges=blank_ranges
    )
    modules = generate_inverted_tree_modules(
        graph,
        series_bindings=validate_bindings_document(document),
        bindings_workbook=workbook,
        blank_ranges=blank_ranges,
    )
    pkg = load_package(modules, tmp_path, name=name)
    kwargs = named_input_kwargs(pkg, catalog, graph)
    for series in catalog.constant_series():
        kwargs[series.series_id] = getattr(pkg.data, series.series_id.upper())
    cells = [cell for series in catalog.formula_series() for cell in series.cells]
    expected = FormulaEvaluator(graph).evaluate(cells)

    def _subgraph_size(series_id: str) -> int:
        seen: set[str] = set()
        stack = [series_id]
        while stack:
            current = stack.pop()
            if current in seen:
                continue
            seen.add(current)
            info = deps.get(current)
            if info is None:
                continue
            stack.extend(info.param_ids)
        return len(seen)

    ordered = sorted(catalog.formula_series(), key=lambda series: _subgraph_size(series.series_id))
    for series in ordered:
        function = getattr(pkg, series.compute_name or f"compute_{series.series_id}", None)
        if function is None:
            function = getattr(pkg.internals, series.series_id, None)
        if function is None:
            continue
        got = invoke_public_compute(pkg, function, kwargs)
        kwargs[series.series_id] = got
        pairs = [(series.cells[0], got)] if series.single_valued else _evaluator_pairs(series, got)
        for cell, value in pairs:
            want = expected[cell]
            if isinstance(want, float) and isinstance(value, float):
                assert value == pytest.approx(want), f"{series.series_id} {cell}"
            else:
                assert value == want, f"{series.series_id} {cell}: {value!r} != {want!r}"
    return pkg
