"""Smoke-test generated series-binding compute functions."""

from __future__ import annotations

import dataclasses
import importlib
import inspect
import sys
from collections.abc import Callable
from datetime import date, datetime
from pathlib import Path
from typing import Any

from excel_grapher.grapher.graph import DependencyGraph
from excel_grapher.series_bindings.input_coerce import input_value_map_from_series
from excel_grapher.series_bindings.resolve import resolve_series_binding
from excel_grapher.series_bindings.types import WorkbookSeriesBindings
from excel_grapher.series_bindings.workflow import compute_names


class BindingsSmokeError(RuntimeError):
    """Raised when a generated compute fails a smoke check."""


def _series_for_compute(bindings: WorkbookSeriesBindings, compute_name: str) -> dict[str, Any]:
    for series in bindings["series"]:
        output_block = series.get("output") or {}
        compute = output_block.get("compute")
        if isinstance(compute, dict) and compute.get("name") == compute_name:
            return series
    raise BindingsSmokeError(f"No series declares compute {compute_name!r}")


def _import_generated_package(
    files: dict[str, str],
    *,
    package_name: str,
    output_dir: Path,
) -> Any:
    output_dir.mkdir(parents=True, exist_ok=True)
    for filename, content in files.items():
        (output_dir / filename).write_text(content, encoding="utf-8")

    sys.path.insert(0, str(output_dir.parent))
    try:
        for name in list(sys.modules):
            if name == package_name or name.startswith(f"{package_name}."):
                sys.modules.pop(name, None)
        return importlib.import_module(package_name)
    except Exception:
        sys.path.remove(str(output_dir.parent))
        raise


def _cleanup_generated_package(*, package_name: str, output_dir: Path) -> None:
    parent = str(output_dir.parent)
    if parent in sys.path:
        sys.path.remove(parent)
    for name in list(sys.modules):
        if name == package_name or name.startswith(f"{package_name}."):
            sys.modules.pop(name, None)


def smoke_test_computes(
    pkg: Any,
    compute_function_names: list[str],
    *,
    bindings: WorkbookSeriesBindings,
    graph: DependencyGraph,
    workbook: Path,
) -> None:
    """Call each inverted-tree `compute_*` with workbook-default input leaves."""
    data = importlib.import_module(f"{pkg.__name__}.data")
    concept_scheme = bindings.get("concept_scheme")
    scheme = concept_scheme if isinstance(concept_scheme, dict) else None
    for name in compute_function_names:
        compute = getattr(pkg, name)
        series = _series_for_compute(bindings, name)
        resolved = resolve_series_binding(
            graph,
            workbook,
            series,
            concept_scheme=scheme,
            direction="output",
        )
        if not resolved["ok"]:
            raise BindingsSmokeError(f"Compute {name!r} resolution failed: {resolved['issues']}")
        expected_count = len(resolved["leaves"])
        kwargs = _inverted_tree_default_kwargs(compute, data, bindings)
        try:
            result = _call_compute(pkg, compute, kwargs)
        except Exception as exc:
            raise BindingsSmokeError(
                f"Compute {name!r} raised {type(exc).__name__}: {exc}"
            ) from exc
        if isinstance(result, pkg.Tensor):
            result_count = len(result.domain)
        elif isinstance(result, (int, float, str, bool, date, datetime)) or result is None:
            result_count = 1
        else:
            raise BindingsSmokeError(
                f"Compute {name!r} must return a scalar or Tensor (got {type(result).__name__})"
            )
        if result_count != expected_count:
            raise BindingsSmokeError(
                f"Compute {name!r} returned {result_count} values, expected {expected_count}"
            )


def _public_compute_arg(series: dict[str, Any], workbook_value: object) -> object:
    """Invert `input.value_map` so smoke calls use public keys, not needles."""
    mapping = input_value_map_from_series(series)
    if mapping is None:
        return workbook_value
    for key, needle in mapping.items():
        if needle == workbook_value:
            return key
    return workbook_value


def _compute_input_names(compute: Callable[..., Any]) -> list[str]:
    """Leaf names required by `compute`, including generated Inputs fields."""
    parameters = inspect.signature(compute).parameters
    if list(parameters) == ["inputs"]:
        annotation = compute.__annotations__.get("inputs")
        if isinstance(annotation, str):
            annotation = getattr(compute, "__globals__", {}).get(annotation)
        if annotation is not None:
            if hasattr(annotation, "_INPUT_IDS") and annotation._INPUT_IDS:
                return list(annotation._INPUT_IDS)
            if dataclasses.is_dataclass(annotation):
                return [field.name for field in dataclasses.fields(annotation)]
    names: list[str] = []
    for name, param in parameters.items():
        if param.kind in {inspect.Parameter.VAR_POSITIONAL, inspect.Parameter.VAR_KEYWORD}:
            continue
        if param.default is not inspect.Parameter.empty:
            continue
        names.append(name)
    return names


def _call_compute(pkg: Any, compute: Callable[..., Any], kwargs: dict[str, Any]) -> Any:
    """Call `compute` with a constructed `{Output}Inputs` bundle."""
    annotation = compute.__annotations__.get("inputs")
    if isinstance(annotation, str):
        annotation = getattr(pkg, annotation, None)
    if annotation is None:
        raise TypeError(
            f"{getattr(compute, '__name__', compute)}() expected an Inputs class "
            "with from_defaults() or stage_from_defaults(), not leaf keywords"
        )
    stage1_inputs = getattr(annotation, "STAGE1_INPUTS", ())
    if stage1_inputs:
        s1_set = set(stage1_inputs)
        s1_kwargs = {k: v for k, v in kwargs.items() if k in s1_set}
        s2_kwargs = {k: v for k, v in kwargs.items() if k not in s1_set}
        stage = annotation.stage_from_defaults(**s1_kwargs)
        return compute(stage.from_defaults(**s2_kwargs))
    if not hasattr(annotation, "from_defaults"):
        raise TypeError(
            f"{getattr(compute, '__name__', compute)}() expected an Inputs class "
            "with from_defaults(), not leaf keywords"
        )
    return compute(annotation.from_defaults(**kwargs))


def _inverted_tree_default_kwargs(
    compute: Callable[..., Any],
    data: Any,
    bindings: WorkbookSeriesBindings,
) -> dict[str, Any]:
    """Bind required compute parameters from `data.py` input leaves."""
    series_by_id = {
        str(series["id"]): series
        for series in bindings.get("series", [])
        if isinstance(series, dict) and series.get("id") is not None
    }
    kwargs: dict[str, Any] = {}
    for name in _compute_input_names(compute):
        default_name = f"{name.upper()}_DEFAULT"
        binding_name = name.upper()
        if hasattr(data, default_name):
            workbook_value = getattr(data, default_name)
        elif hasattr(data, binding_name):
            workbook_value = getattr(data, binding_name)
        else:
            compute_name = getattr(compute, "__name__", "compute")
            raise BindingsSmokeError(
                f"Compute {compute_name!r} required argument {name!r} has no "
                f"{binding_name} or {default_name} in data.py"
            )
        series = series_by_id.get(name)
        kwargs[name] = (
            _public_compute_arg(series, workbook_value) if series is not None else workbook_value
        )
    return kwargs


def smoke_test_bindings_module(
    files: dict[str, str],
    *,
    bindings: WorkbookSeriesBindings,
    graph: DependencyGraph,
    workbook: Path,
    module_dir: Path,
    package_name: str,
) -> None:
    """Import generated modules and smoke-test public compute functions."""
    pkg = _import_generated_package(files, package_name=package_name, output_dir=module_dir)
    try:
        smoke_test_computes(
            pkg,
            compute_names(bindings),
            bindings=bindings,
            graph=graph,
            workbook=workbook,
        )
    finally:
        _cleanup_generated_package(package_name=package_name, output_dir=module_dir)
