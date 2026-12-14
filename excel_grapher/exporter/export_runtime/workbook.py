"""Read generated input leaves from a populated workbook of this vintage.

Generated packages copy this module so `Model.from_workbook` and
`{Output}Inputs.from_workbook` can bind input-direction cells through authored
provenance without an Excel process. Constants stay on the codegen snapshot in
`data`. Dynamic axis labels are evaluated in Python from Stage-1 inputs rather
than scraped from cached workbook header XML.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any

from .tensor import UNSET, Coordinate, SeriesSpec


def split_cell_address(address: str) -> tuple[str, str]:
    """Split a sheet-qualified A1 address into `(sheet, coord)`.

    Args:
        address: A cell such as `Inputs!A1` or `'My Sheet'!B2`.

    Returns:
        The unquoted sheet title and the A1 coordinate.

    Raises:
        ValueError: `address` is not sheet-qualified.
    """
    if address.startswith("'"):
        index = 1
        while index < len(address):
            if address[index] == "'":
                if index + 1 < len(address) and address[index + 1] == "'":
                    index += 2
                    continue
                break
            index += 1
        sheet = address[1:index].replace("''", "'")
        rest = address[index + 1 :]
        if rest.startswith("!"):
            rest = rest[1:]
        if not rest:
            raise ValueError(f"expected sheet-qualified address, received {address!r}")
        return sheet, rest
    sheet, sep, coord = address.partition("!")
    if not sep or not coord:
        raise ValueError(f"expected sheet-qualified address, received {address!r}")
    return sheet, coord


def _worksheet_cell(book: Any, address: str) -> Any:
    """Return the worksheet cell for a sheet-qualified address."""
    sheet, coord = split_cell_address(address)
    if sheet not in book.sheetnames:
        raise KeyError(f"input cell {address}: sheet {sheet!r} is missing")
    return book[sheet][coord]


def _read_cell(book: Any, address: str) -> object:
    return _worksheet_cell(book, address).value


def _is_formula_cell(cell: Any) -> bool:
    """Return True when `cell` still stores a formula rather than a literal."""
    if getattr(cell, "data_type", None) == "f":
        return True
    value = getattr(cell, "value", None)
    if isinstance(value, str):
        return value.startswith("=")
    return getattr(value, "text", None) is not None


def _read_override_value(cell: Any) -> object:
    """Return `UNSET` for a remaining formula and the literal otherwise."""
    if _is_formula_cell(cell):
        return UNSET
    return cell.value


def _cells_mapping(binding: object) -> Mapping[Coordinate, str]:
    cells = getattr(binding, "cells", None)
    if not isinstance(cells, Mapping):
        raise TypeError(f"expected cell provenance mapping, received {cells!r}")
    return cells


def _scalar_address(cells: object) -> str:
    if isinstance(cells, str):
        return cells
    if isinstance(cells, Mapping) and len(cells) == 1:
        return str(next(iter(cells.values())))
    raise TypeError(f"expected scalar cell provenance, received {cells!r}")


def _read_series(
    book: Any,
    name: str,
    data_module: object,
    spec: SeriesSpec[Any] | None = None,
) -> object:
    if spec is not None:
        records = [
            (coord, _read_cell(book, address)) for coord, address in _cells_mapping(spec).items()
        ]
        return spec.with_records(records)
    default = getattr(data_module, f"{name.upper()}_DEFAULT")
    with_records = getattr(default, "with_records", None)
    if with_records is None:
        cells = getattr(data_module, f"{name.upper()}_CELLS")
        return _read_cell(book, _scalar_address(cells))
    records = [
        (coord, _read_cell(book, address)) for coord, address in _cells_mapping(default).items()
    ]
    return with_records(records)


def _read_override(
    book: Any,
    name: str,
    data_module: object,
    spec: SeriesSpec[Any] | None = None,
) -> object:
    """Read one override series from the cells that still hold formulas.

    A cell that still stores a formula contributes `UNSET`, so evaluation keeps
    the template formula instead of a stale calculated cache. A literal,
    including a blank, displaces that formula. When every cell is still a
    formula, the whole series is `UNSET`.
    """
    binding: object = spec if spec is not None else getattr(data_module, name.upper(), None)
    with_records = getattr(binding, "with_records", None)
    if with_records is not None and getattr(binding, "cells", None) is not None:
        saw_literal = False
        records: list[tuple[Coordinate, object]] = []
        for coord, address in _cells_mapping(binding).items():
            value = _read_override_value(_worksheet_cell(book, address))
            if value is UNSET:
                records.append((coord, UNSET))
            else:
                saw_literal = True
                records.append((coord, value))
        if not saw_literal:
            return UNSET
        return with_records(records)
    cells = getattr(data_module, f"{name.upper()}_CELLS")
    return _read_override_value(_worksheet_cell(book, _scalar_address(cells)))


def _read_names(
    names: Sequence[str],
    *,
    value_book: Any,
    formula_book: Any,
    data_module: object,
    overrides: set[str],
    spec_map: Mapping[str, SeriesSpec[Any]],
) -> dict[str, object]:
    values: dict[str, object] = {}
    for name in names:
        spec = spec_map.get(name)
        if name in overrides:
            assert formula_book is not None
            values[name] = _read_override(formula_book, name, data_module, spec=spec)
        else:
            assert value_book is not None
            values[name] = _read_series(value_book, name, data_module, spec=spec)
    return values


def read_bound_inputs(
    workbook: Path | str,
    names: Sequence[str],
    data_module: object,
    override_names: Sequence[str] = (),
    specs: Mapping[str, SeriesSpec[Any]] | None = None,
) -> dict[str, object]:
    """Read named input-direction cells from `workbook`.

    Only `names` are bound. Constant series stay on `data_module`. Extra sheets
    and unbound cells are ignored. When `specs` provides a concrete Stage-1
    `SeriesSpec` for an input, its materialized provenance and domain are used
    directly without reading cached formula headers from the workbook.

    Args:
        workbook: Path to a populated workbook of this export vintage.
        names: Input series ids to bind.
        data_module: Generated `data` module exposing `*_DEFAULT` and `*_CELLS`.
        override_names: Input ids whose cells may still be template formulas.
        specs: Optional Stage-1 materialized `SeriesSpec`s keyed by series id.

    Returns:
        Mapping from series id to a scalar, tensor, or `UNSET`.

    Raises:
        KeyError: A bound input address names a sheet that is not in `workbook`.
    """
    from fastpyxl import load_workbook

    path = Path(workbook)
    keep_vba = path.suffix.lower() == ".xlsm"
    overrides = set(override_names)
    spec_map = specs or {}
    needs_values = any(name not in overrides for name in names)
    needs_formulas = any(name in overrides for name in names)
    value_book = load_workbook(path, data_only=True, keep_vba=keep_vba) if needs_values else None
    formula_book = (
        load_workbook(path, data_only=False, keep_vba=keep_vba) if needs_formulas else None
    )
    try:
        return _read_names(
            names,
            value_book=value_book,
            formula_book=formula_book,
            data_module=data_module,
            overrides=overrides,
            spec_map=spec_map,
        )
    finally:
        if value_book is not None:
            value_book.close()
        if formula_book is not None:
            formula_book.close()


def read_staged_inputs(
    workbook: Path | str,
    stage1_names: Sequence[str],
    stage2_names: Sequence[str],
    stage_fn: Callable[[Mapping[str, Any]], Any],
    data_module: object,
    *,
    override_names: Sequence[str] = (),
    overrides: Mapping[str, object] | None = None,
    translate: Callable[[str, object], object] | None = None,
) -> tuple[Any, dict[str, object]]:
    """Read Stage-1 and Stage-2 inputs in a single workbook open pass.

    Opens `workbook` once per needed mode (`data_only=True` for regular inputs,
    `data_only=False` for overrides), evaluates Stage 1 in Python via
    `stage_fn`, and reads Stage-2 cells using the materialized Stage-1 specs.

    Args:
        workbook: Path to a populated workbook of this export vintage.
        stage1_names: Stage-1 input series ids.
        stage2_names: Stage-2 input series ids.
        stage_fn: Callable taking Stage-1 values and returning a Stage object
            exposing `_spec_map`.
        data_module: Generated `data` module exposing `*_DEFAULT` and `*_CELLS`.
        override_names: Input ids whose cells may still be template formulas.
        overrides: Optional keyword overrides across Stage-1 and Stage-2 inputs.
        translate: Optional value-map translator applied to raw workbook values
            before caller overrides.

    Returns:
        `(stage, stage2_values)` ready for `stage.bind(**stage2_values)`.

    Raises:
        TypeError: `overrides` contains an unknown input name.
        KeyError: A bound input address names a sheet that is not in `workbook`.
    """
    from fastpyxl import load_workbook

    all_names = (*stage1_names, *stage2_names)
    override_map = dict(overrides or {})
    unknown = override_map.keys() - set(all_names)
    if unknown:
        raise TypeError(f"unknown inputs: {sorted(unknown)}")
    s1_set = set(stage1_names)
    s1_overrides = {k: v for k, v in override_map.items() if k in s1_set}
    s2_overrides = {k: v for k, v in override_map.items() if k not in s1_set}

    path = Path(workbook)
    keep_vba = path.suffix.lower() == ".xlsm"
    ovr_set = set(override_names)
    needs_values = any(name not in ovr_set for name in all_names)
    needs_formulas = any(name in ovr_set for name in all_names)
    value_book = load_workbook(path, data_only=True, keep_vba=keep_vba) if needs_values else None
    formula_book = (
        load_workbook(path, data_only=False, keep_vba=keep_vba) if needs_formulas else None
    )
    try:
        s1_values: dict[str, Any] = _read_names(
            stage1_names,
            value_book=value_book,
            formula_book=formula_book,
            data_module=data_module,
            overrides=ovr_set,
            spec_map={},
        )
        if translate is not None:
            s1_values = {k: translate(k, v) for k, v in s1_values.items()}
        s1_values.update(s1_overrides)
        stage = stage_fn(s1_values)
        concrete_specs = {k: v for k, v in stage._spec_map.items() if v is not None}
        s2_values: dict[str, Any] = _read_names(
            stage2_names,
            value_book=value_book,
            formula_book=formula_book,
            data_module=data_module,
            overrides=ovr_set,
            spec_map=concrete_specs,
        )
        if translate is not None:
            s2_values = {k: translate(k, v) for k, v in s2_values.items()}
        s2_values.update(s2_overrides)
        return stage, s2_values
    finally:
        if value_book is not None:
            value_book.close()
        if formula_book is not None:
            formula_book.close()
