"""Emit staged input builders (`ModelStage`, `{Output}Stage`, `*Specs`) for `model.py`.

When a workbook has input series whose bound label cells depend on other
inputs, callers supply Stage-1 label-driving inputs first (`cls.stage(...)`
or `cls.stage_from_defaults(...)`), receive concrete `Axis` and `SeriesSpec`
factories on the returned stage object, and then bind Stage-2 data inputs
(`stage.bind(...)` or `stage.from_defaults(...)`).
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from excel_grapher.exporter.inverted_tree.catalog import BoundSeries, SeriesCatalog


def stage_class_name(facade: str) -> str:
    """Return `{Facade}Stage` for a per-output stage class."""
    return f"{facade}Stage"


def specs_class_name(facade: str) -> str:
    """Return `{Facade}Specs` for a per-output specs namespace."""
    return f"{facade}Specs"


def emit_label_runtime_helpers(
    *,
    is_staged: bool,
    translate_workbook_values: bool,
    override_ids: Sequence[str],
) -> str:
    """Emit shared stage/domain-rebind helpers used in `model.py`."""
    lines: list[str] = [
        "_STAGE_UNSET: Any = object()",
        "",
        "",
        "def _to_internal_value(",
        "    series_id: str, value: object, schema: TensorSchema | None = None",
        ") -> Any:",
        '    """Swap a validated runtime-labelled `Series` onto static snapshot coordinates."""',
        "    if not isinstance(value, Series):",
        "        return value",
        "    base = getattr(data, series_id.upper())",
        "    if value.domain == base.domain:",
        "        return value",
        "    if len(value.domain) == len(base.domain) and tuple(",
        "        (ax.name, ax.key_type, len(ax.keys)) for ax in value.domain.axes",
        "    ) == tuple((ax.name, ax.key_type, len(ax.keys)) for ax in base.domain.axes):",
        "        return value.with_domain(base.domain, schema=base.schema, cells=base.cells)",
        "    active = schema.domain if schema is not None else value.domain",
        "    return base.collect(",
        "        [(snap, value[run]) for snap, run in zip(base.required, active, strict=True)]",
        "    )",
    ]
    if not is_staged:
        return "\n".join(lines)

    default_lookup = (
        '_public_workbook_value(sid, getattr(data, f"{sid.upper()}_DEFAULT"))'
        if translate_workbook_values
        else 'getattr(data, f"{sid.upper()}_DEFAULT")'
    )
    override_check = (
        "        if sid in _OVERRIDE_IDS:\n"
        "            val = data.UNSET\n"
        "        else:\n"
        f"            val = {default_lookup}\n"
        if override_ids
        else f"        val = {default_lookup}\n"
    )
    lines.extend(
        [
            "",
            "",
            "def _rekey_default(default: object, spec: SeriesSpec[Any] | None) -> object:",
            '    """Positionally rekey a snapshot default `Series` onto a Stage-1 `SeriesSpec`."""',
            "    if spec is None or not isinstance(default, Series):",
            "        return default",
            "    return default.with_domain(spec.domain, schema=spec.schema, cells=spec.cells)",
            "",
            "",
            "def _unique_stage_axes(specs: Mapping[str, SeriesSpec[Any] | None]) -> dict[str, Axis]:",
            '    """Map axis names with a single unique materialized `Axis` across `specs`."""',
            "    by_name: dict[str, list[Axis]] = {}",
            "    for spec in specs.values():",
            "        if spec is None:",
            "            continue",
            "        for axis in spec.domain.axes:",
            "            bucket = by_name.setdefault(axis.name, [])",
            "            if axis not in bucket:",
            "                bucket.append(axis)",
            "    return {name: bucket[0] for name, bucket in by_name.items() if len(bucket) == 1}",
            "",
            "",
            "def _materialize_stage_specs(",
            "    stage2_ids: tuple[str, ...],",
            "    resolved_axes: Mapping[str, Axis],",
            ") -> dict[str, SeriesSpec[Any] | None]:",
            '    """Build concrete `SeriesSpec`s for Stage-2 tensor inputs whose drivers are bound."""',
            "    specs: dict[str, SeriesSpec[Any] | None] = {}",
            "    for sid in stage2_ids:",
            "        binding = getattr(data, sid.upper(), None)",
            '        if binding is None or not hasattr(binding, "domain"):',
            "            continue",
            "        base_spec = (",
            "            binding",
            "            if isinstance(binding, SeriesSpec)",
            "            else SeriesSpec(schema=binding.schema, domain=binding.domain, cells=binding.cells)",
            "        )",
            "        dyn = labels.SERIES_DYNAMIC_AXES.get(sid)",
            "        if not dyn:",
            "            specs[sid] = base_spec",
            "            continue",
            "        if not all(aid in resolved_axes for aid in dyn.values()):",
            "            specs[sid] = None",
            "            continue",
            "        specs[sid] = labels.relabel_spec_for(sid, base_spec, resolved_axes)",
            "    return specs",
            "",
            "",
            "def _describe_staged_fields(",
            "    field_ids: tuple[str, ...],",
            "    stage1_ids: tuple[str, ...],",
            "    annotations: Mapping[str, Any],",
            "    *,",
            "    resolved_specs: Mapping[str, SeriesSpec[Any] | None] | None = None,",
            ") -> dict[str, InputField]:",
            '    """Build pre-stage or post-stage `InputField` metadata."""',
            "    stage1_set = set(stage1_ids)",
            "    described: dict[str, InputField] = {}",
            "    for sid in field_ids:",
            "        stage_num = 1 if sid in stage1_set else 2",
            "        label_inputs = labels.SERIES_LABEL_INPUTS.get(sid, ())",
            "        binding = getattr(data, sid.upper(), None)",
            '        is_series = binding is not None and hasattr(binding, "domain")',
            "        val_ann = annotations[sid]",
            f"{override_check.rstrip()}",
            "        if not is_series:",
            '            cells = getattr(data, f"{sid.upper()}_CELLS")',
            "            described[sid] = InputField(",
            "                name=sid,",
            "                values=val_ann,",
            "                domain=None,",
            "                default=val,",
            "                cells=cells,",
            "                stage=stage_num,",
            "                label_inputs=(),",
            "                resolved=True,",
            "            )",
            "            continue",
            "        if resolved_specs is None:",
            "            if label_inputs:",
            "                described[sid] = InputField(",
            "                    name=sid,",
            "                    values=val_ann,",
            "                    domain=None,",
            "                    default=None,",
            "                    cells=None,",
            "                    stage=2,",
            "                    label_inputs=label_inputs,",
            "                    resolved=False,",
            "                )",
            "                continue",
            "            described[sid] = InputField(",
            "                name=sid,",
            "                values=val_ann,",
            "                domain=binding.domain,",
            "                default=val,",
            "                cells=binding.cells,",
            "                stage=stage_num,",
            "                label_inputs=(),",
            "                resolved=True,",
            "            )",
            "            continue",
            "        spec = resolved_specs.get(sid)",
            "        if spec is None:",
            "            described[sid] = InputField(",
            "                name=sid,",
            "                values=val_ann,",
            "                domain=None,",
            "                default=None,",
            "                cells=None,",
            "                stage=2,",
            "                label_inputs=label_inputs,",
            "                resolved=False,",
            "            )",
            "            continue",
            "        described[sid] = InputField(",
            "            name=sid,",
            "            values=val_ann,",
            "            domain=spec.domain,",
            "            default=_rekey_default(val, spec),",
            "            cells=spec.cells,",
            "            stage=2,",
            "            label_inputs=label_inputs,",
            "            resolved=True,",
            "        )",
            "    return described",
        ]
    )
    return "\n".join(lines)


def _emit_specs_class(
    name: str,
    stage2_series: Sequence[BoundSeries],
    *,
    allow_partial: bool,
) -> list[str]:
    tensor_fields = [s for s in stage2_series if not s.single_valued]
    lines = [
        "@dataclass(frozen=True, slots=True)",
        f"class {name}:",
        '    """Concrete Stage-2 `SeriesSpec` factories materialized from Stage-1 inputs."""',
        "",
    ]
    if not tensor_fields:
        lines.append("    pass")
        return lines
    for series in tensor_fields:
        ann = "SeriesSpec[Any] | None" if allow_partial else "SeriesSpec[Any]"
        lines.append(f"    {series.series_id}: {ann}")
    lines.extend(
        [
            "",
            "    def __getitem__(self, name: str) -> SeriesSpec[Any] | None:",
            "        return getattr(self, name)",
        ]
    )
    return lines


def _field_value_annotation_expr(
    series: BoundSeries,
    domains: Mapping[str, str],
    value_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    splices: Any,
) -> str:
    return splices.annotation(value_annotation_fn(series, domains))


def _emit_annotations_map_lines(
    var_name: str,
    series_list: Sequence[BoundSeries],
    domains: Mapping[str, str],
    value_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    splices: Any,
    *,
    indent: str = "        ",
) -> list[str]:
    lines = [f"{indent}{var_name} = {{"]
    for series in series_list:
        ann = _field_value_annotation_expr(series, domains, value_annotation_fn, splices)
        lines.append(f"{indent}    {series.series_id!r}: {ann},")
    lines.append(f"{indent}}}")
    return lines


def emit_staged_output_classes(
    *,
    output: BoundSeries,
    class_name: str,
    stage_name: str,
    specs_name: str,
    stage1_ids: tuple[str, ...],
    stage2_ids: tuple[str, ...],
    all_ids: tuple[str, ...],
    catalog: SeriesCatalog,
    domains: Mapping[str, str],
    default_exprs: Mapping[str, str],
    translate_workbook_values: bool,
    override_ids: Sequence[str],
    input_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    value_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    splices: Any,
) -> list[str]:
    """Emit `{Output}Specs`, `{Output}Stage`, and staged `{Output}Inputs`."""
    compute = output.compute_name or f"compute_{output.series_id}"
    s1_series = [catalog.get(sid) for sid in stage1_ids]
    s2_series = [catalog.get(sid) for sid in stage2_ids]
    all_series = [catalog.get(sid) for sid in all_ids]
    s2_tensor_ids = tuple(s.series_id for s in s2_series if not s.single_valued)
    s1_listed = ", ".join(repr(sid) for sid in stage1_ids)
    s1_call_hint = ", ".join(f"{sid}=..." for sid in stage1_ids)
    override_set = set(override_ids)

    lines: list[str] = []
    lines.extend(_emit_specs_class(specs_name, s2_series, allow_partial=False))
    lines.append("")
    lines.append("")

    # Stage class
    lines.extend(
        [
            f"class {stage_name}:",
            f'    """Stage-1 bound context for `{class_name}` with concrete Stage-2 specs."""',
            "",
            f"    specs: {specs_name}",
            "    axes: Mapping[str, Axis]",
        ]
    )
    for series in s1_series:
        lines.append(
            f"    {series.series_id}: {splices.annotation(input_annotation_fn(series, domains))}"
        )
    lines.extend(
        [
            "",
            "    def __init__(",
            "        self,",
            "        stage1_values: Mapping[str, Any],",
            "        resolved_axes: Mapping[str, Axis],",
            "        spec_map: Mapping[str, SeriesSpec[Any]],",
            "    ) -> None:",
            "        self._stage1_values = dict(stage1_values)",
            "        self._resolved_axes = dict(resolved_axes)",
            "        self._spec_map = dict(spec_map)",
            "        for name, value in stage1_values.items():",
            "            setattr(self, name, value)",
            f"        self.specs = {specs_name}(",
            *(f"            {sid}=spec_map[{sid!r}]," for sid in s2_tensor_ids),
            "        )",
            "        self.axes = MappingProxyType(_unique_stage_axes(spec_map))",
            "",
            "    def spec(self, series_id: str) -> SeriesSpec[Any]:",
            '        """Return the concrete Stage-2 `SeriesSpec` for `series_id`."""',
            "        if series_id not in self._spec_map:",
            '            raise KeyError(f"unknown Stage-2 tensor series {series_id!r}")',
            "        return self._spec_map[series_id]",
            "",
        ]
    )

    # stage.bind(...)
    if s2_series:
        lines.append("    def bind(")
        lines.append("        self,")
        lines.append("        *,")
        for series in s2_series:
            ann = splices.annotation(input_annotation_fn(series, domains))
            lines.append(f"        {series.series_id}: {ann},")
        lines.append(f"    ) -> {class_name}:")
    else:
        lines.append(f"    def bind(self) -> {class_name}:")
    lines.extend(
        [
            '        """Validate Stage-2 inputs against materialized schemas and build bundle."""',
            "        values: dict[str, Any] = dict(self._stage1_values)",
            "        schemas: dict[str, TensorSchema] = {}",
        ]
    )
    for series in s2_series:
        sid = series.series_id
        lines.append(f"        _check: Any = validation.CHECKS.get({sid!r})")
        if not series.single_valued:
            lines.extend(
                [
                    f"        _spec = self._spec_map[{sid!r}]",
                    f"        schemas[{sid!r}] = _spec.schema",
                    f"        if {sid!r} in labels.SERIES_DYNAMIC_AXES:",
                    f"            values[{sid!r}] = {sid} if _check is None else _check({sid}, schema=_spec.schema)",
                    "        else:",
                    f"            values[{sid!r}] = {sid} if _check is None else _check({sid})",
                ]
            )
        else:
            lines.append(f"        values[{sid!r}] = {sid} if _check is None else _check({sid})")
    lines.append(f"        return {class_name}._construct(values, self._resolved_axes, schemas)")
    lines.append("")

    # stage.from_defaults(...)
    if s2_series:
        lines.append("    def from_defaults(")
        lines.append("        self,")
        lines.append("        *,")
        for series in s2_series:
            ann = splices.annotation(input_annotation_fn(series, domains))
            lines.append(f"        {series.series_id}: {ann} = _STAGE_UNSET,")
        lines.append(f"    ) -> {class_name}:")
    else:
        lines.append(f"    def from_defaults(self) -> {class_name}:")
    lines.extend(
        [
            '        """Bind Stage-2 defaults positionally rekeyed onto Stage-1 axes, applying overrides."""',
            "        bound: dict[str, Any] = {}",
        ]
    )
    for series in s2_series:
        sid = series.series_id
        default_src = default_exprs.get(sid, f"data.{sid.upper()}_DEFAULT")
        if sid in override_set:
            default_src = "data.UNSET"
        if not series.single_valued:
            lines.extend(
                [
                    f"        if {sid} is _STAGE_UNSET:",
                    f"            bound[{sid!r}] = _rekey_default({default_src}, self._spec_map[{sid!r}])",
                    "        else:",
                    f"            bound[{sid!r}] = {sid}",
                ]
            )
        else:
            lines.extend(
                [
                    f"        bound[{sid!r}] = {default_src} if {sid} is _STAGE_UNSET else {sid}",
                ]
            )
    lines.append("        return self.bind(**bound)")
    lines.append("")

    # stage.describe()
    lines.extend(
        [
            "    def describe(self) -> dict[str, InputField]:",
            '        """Concrete Stage-2 input metadata over the materialized Stage-1 axes."""',
            *_emit_annotations_map_lines("_anns", s2_series, domains, value_annotation_fn, splices),
            "        return _describe_staged_fields(",
            f"            {stage2_ids!r},",
            f"            {stage1_ids!r},",
            "            _anns,",
            "            resolved_specs=self._spec_map,",
            "        )",
        ]
    )

    lines.append("")
    lines.append("")

    # Staged {Output}Inputs class
    lines.extend(
        [
            f"class {class_name}(_BoundInputs):",
            f'    """Staged bound input leaves for `{compute}`.',
            "",
            f"    Call `{class_name}.stage({s1_call_hint}).bind(...)`,",
            f"    `{class_name}.stage_from_defaults(...).from_defaults(...)`, or",
            f"    `{class_name}.from_workbook(path)`.",
            '    """',
            "",
            f"    STAGE1_INPUTS: ClassVar[tuple[str, ...]] = {stage1_ids!r}",
            f"    _STAGE2_INPUTS: ClassVar[tuple[str, ...]] = {stage2_ids!r}",
            f"    _INPUT_IDS: ClassVar[tuple[str, ...]] = {all_ids!r}",
        ]
    )
    for series in all_series:
        lines.append(
            f"    {series.series_id}: {splices.annotation(input_annotation_fn(series, domains))}"
        )
    lines.extend(
        [
            "",
            "    def __init__(self, *args: Any, **kwargs: Any) -> NoReturn:",
            "        raise TypeError(",
            f'            "{class_name} requires a 2-stage workflow because input axis labels "',
            f'            "depend on ({s1_listed}). Call {class_name}.stage({s1_call_hint}).bind(...) "',
            '            "(or .stage_from_defaults(...) / .from_workbook(path))."',
            "        )",
            "",
            "    @classmethod",
            "    def _construct(",
            "        cls,",
            "        values: Mapping[str, Any],",
            "        resolved_axes: Mapping[str, Axis],",
            "        schemas: Mapping[str, TensorSchema],",
            f"    ) -> {class_name}:",
            "        instance = object.__new__(cls)",
            "        for name, value in values.items():",
            "            object.__setattr__(instance, name, value)",
            '        object.__setattr__(instance, "_resolved_axes", dict(resolved_axes))',
            '        object.__setattr__(instance, "_schemas", dict(schemas))',
            "        return instance",
            "",
            "    @classmethod",
            "    def stage(",
            "        cls,",
            "        *,",
            *(
                f"        {s.series_id}: {splices.annotation(input_annotation_fn(s, domains))},"
                for s in s1_series
            ),
            f"    ) -> {stage_name}:",
            '        """Validate Stage-1 inputs and materialize concrete Stage-2 specs."""',
            "        raw_stage1: dict[str, Any] = {",
            *(f"            {s.series_id!r}: {s.series_id}," for s in s1_series),
            "        }",
            "        validated: dict[str, Any] = {}",
            "        for name, value in raw_stage1.items():",
            "            check: Any = validation.CHECKS.get(name)",
            "            validated[name] = value if check is None else check(value)",
            "        axis_ids = tuple(",
            "            dict.fromkeys(",
            "                aid",
            f"                for sid in {stage2_ids!r}",
            "                for aid in labels.SERIES_DYNAMIC_AXES.get(sid, {}).values()",
            "            )",
            "        )",
            "        resolved_axes = labels.evaluate_axes(validated, axis_ids)",
            f"        raw_specs = _materialize_stage_specs({stage2_ids!r}, resolved_axes)",
            "        spec_map = {k: v for k, v in raw_specs.items() if v is not None}",
            f"        return {stage_name}(validated, resolved_axes, spec_map)",
            "",
            "    @classmethod",
            "    def stage_from_defaults(",
            "        cls,",
            "        *,",
            *(
                f"        {s.series_id}: {splices.annotation(input_annotation_fn(s, domains))} = "
                f"{'data.UNSET' if s.series_id in override_set else default_exprs.get(s.series_id, f'data.{s.series_id.upper()}_DEFAULT')},"
                for s in s1_series
            ),
            f"    ) -> {stage_name}:",
            '        """Stage using snapshot defaults for unspecified Stage-1 inputs."""',
            "        return cls.stage(",
            *(f"            {s.series_id}={s.series_id}," for s in s1_series),
            "        )",
            "",
            "    @classmethod",
            f"    def from_workbook(cls, workbook: Path | str, **overrides: object) -> {class_name}:",
            '        """Read Stage-1 and Stage-2 inputs from `workbook`, applying optional overrides."""',
            "        unknown = overrides.keys() - set(cls._INPUT_IDS)",
            "        if unknown:",
            '            raise TypeError(f"unknown inputs: {sorted(unknown)}")',
            "        s1_set = set(cls.STAGE1_INPUTS)",
            "        s1_overrides = {k: v for k, v in overrides.items() if k in s1_set}",
            "        s2_overrides = {k: v for k, v in overrides.items() if k not in s1_set}",
            *(
                [
                    "        s1_values: dict[str, Any] = dict(read_bound_inputs(",
                    "            Path(workbook), cls.STAGE1_INPUTS, data, override_names=data.OVERRIDE_INPUTS",
                    "        ))",
                ]
                if override_ids
                else [
                    "        s1_values: dict[str, Any] = dict(read_bound_inputs(Path(workbook), cls.STAGE1_INPUTS, data))"
                ]
            ),
            *(
                [
                    "        s1_values = {k: _public_workbook_value(k, v) for k, v in s1_values.items()}"
                ]
                if translate_workbook_values
                else []
            ),
            "        s1_values.update(s1_overrides)",
            "        stage = cls.stage(**s1_values)",
            *(
                [
                    "        s2_values: dict[str, Any] = dict(read_bound_inputs(",
                    "            Path(workbook),",
                    "            cls._STAGE2_INPUTS,",
                    "            data,",
                    "            override_names=data.OVERRIDE_INPUTS,",
                    "            specs=stage._spec_map,",
                    "        ))",
                ]
                if override_ids
                else [
                    "        s2_values: dict[str, Any] = dict(read_bound_inputs(",
                    "            Path(workbook), cls._STAGE2_INPUTS, data, specs=stage._spec_map",
                    "        ))",
                ]
            ),
            *(
                [
                    "        s2_values = {k: _public_workbook_value(k, v) for k, v in s2_values.items()}"
                ]
                if translate_workbook_values
                else []
            ),
            "        s2_values.update(s2_overrides)",
            "        return stage.bind(**s2_values)",
            "",
            "    @classmethod",
            "    def describe(cls) -> dict[str, InputField]:",
            '        """Pre-stage input metadata annotated with `stage` and `label_inputs`."""',
            *_emit_annotations_map_lines(
                "_anns", all_series, domains, value_annotation_fn, splices
            ),
            "        return _describe_staged_fields(",
            "            cls._INPUT_IDS,",
            "            cls.STAGE1_INPUTS,",
            "            _anns,",
            "        )",
        ]
    )
    return lines


def emit_model_stage_classes(
    *,
    stage1_ids: tuple[str, ...],
    stage2_ids: tuple[str, ...],
    all_ids: tuple[str, ...],
    catalog: SeriesCatalog,
    domains: Mapping[str, str],
    default_exprs: Mapping[str, str],
    override_ids: Sequence[str],
    input_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    value_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    splices: Any,
) -> list[str]:
    """Emit `ModelSpecs` and `ModelStage` (with partial Stage-1 and Stage-2 binding)."""
    s1_series = [catalog.get(sid) for sid in stage1_ids]
    s2_series = [catalog.get(sid) for sid in stage2_ids]
    s2_tensor_ids = tuple(s.series_id for s in s2_series if not s.single_valued)
    override_set = set(override_ids)

    lines: list[str] = []
    lines.extend(_emit_specs_class("ModelSpecs", s2_series, allow_partial=True))
    lines.append("")
    lines.append("")
    lines.extend(
        [
            "class ModelStage:",
            '    """Stage-1 bound context for `Model` with concrete Stage-2 specs."""',
            "",
            "    specs: ModelSpecs",
            "    axes: Mapping[str, Axis]",
        ]
    )
    for series in s1_series:
        lines.append(
            f"    {series.series_id}: {splices.annotation(input_annotation_fn(series, domains))} | None"
        )
    lines.extend(
        [
            "",
            "    def __init__(",
            "        self,",
            "        stage1_values: Mapping[str, Any],",
            "        resolved_axes: Mapping[str, Axis],",
            "        spec_map: Mapping[str, SeriesSpec[Any] | None],",
            "    ) -> None:",
            "        self._stage1_values = dict(stage1_values)",
            "        self._resolved_axes = dict(resolved_axes)",
            "        self._spec_map = dict(spec_map)",
            f"        for name in {stage1_ids!r}:",
            "            setattr(self, name, stage1_values.get(name))",
            "        self.specs = ModelSpecs(",
            *(f"            {sid}=spec_map.get({sid!r})," for sid in s2_tensor_ids),
            "        )",
            "        self.axes = MappingProxyType(_unique_stage_axes(spec_map))",
            "",
            "    def spec(self, series_id: str) -> SeriesSpec[Any]:",
            '        """Return the concrete Stage-2 `SeriesSpec` for `series_id`."""',
            "        if series_id not in self._spec_map:",
            '            raise KeyError(f"unknown Stage-2 tensor series {series_id!r}")',
            "        found = self._spec_map[series_id]",
            "        if found is None:",
            "            missing = [",
            "                drv",
            "                for drv in labels.SERIES_LABEL_INPUTS.get(series_id, ())",
            "                if drv not in self._stage1_values",
            "            ]",
            "            raise ValueError(",
            '                f"series {series_id!r} cannot be bound before Stage-1 inputs "',
            '                f"{missing!r} are supplied to Model.stage(...)"',
            "            )",
            "        return found",
            "",
        ]
    )

    # ModelStage.bind(...) — partial Stage-2 supported!
    if s2_series:
        lines.append("    def bind(")
        lines.append("        self,")
        lines.append("        *,")
        for series in s2_series:
            ann = splices.annotation(input_annotation_fn(series, domains))
            lines.append(f"        {series.series_id}: {ann} = _STAGE_UNSET,")
        lines.append("    ) -> Model:")
    else:
        lines.append("    def bind(self) -> Model:")
    lines.extend(
        [
            '        """Validate supplied Stage-2 inputs and return a `Model`."""',
            "        values: dict[str, Any] = dict(self._stage1_values)",
            "        schemas: dict[str, TensorSchema] = {}",
        ]
    )
    for series in s2_series:
        sid = series.series_id
        lines.append(f"        if {sid} is not _STAGE_UNSET:")
        lines.append(f"            _check: Any = validation.CHECKS.get({sid!r})")
        if not series.single_valued:
            lines.extend(
                [
                    f"            _spec = self.spec({sid!r})",
                    f"            schemas[{sid!r}] = _spec.schema",
                    f"            if {sid!r} in labels.SERIES_DYNAMIC_AXES:",
                    f"                values[{sid!r}] = {sid} if _check is None else _check({sid}, schema=_spec.schema)",
                    "            else:",
                    f"                values[{sid!r}] = {sid} if _check is None else _check({sid})",
                ]
            )
        else:
            lines.append(
                f"            values[{sid!r}] = {sid} if _check is None else _check({sid})"
            )
    lines.append("        return Model._construct(values, self._resolved_axes, schemas)")
    lines.append("")

    # ModelStage.from_defaults(...)
    if s2_series:
        lines.append("    def from_defaults(")
        lines.append("        self,")
        lines.append("        *,")
        for series in s2_series:
            ann = splices.annotation(input_annotation_fn(series, domains))
            lines.append(f"        {series.series_id}: {ann} = _STAGE_UNSET,")
        lines.append("    ) -> Model:")
    else:
        lines.append("    def from_defaults(self) -> Model:")
    lines.extend(
        [
            '        """Bind Stage-2 defaults for all materialized inputs, applying overrides."""',
            "        bound: dict[str, Any] = {}",
        ]
    )
    for series in s2_series:
        sid = series.series_id
        default_src = default_exprs.get(sid, f"data.{sid.upper()}_DEFAULT")
        if sid in override_set:
            default_src = "data.UNSET"
        if not series.single_valued:
            lines.extend(
                [
                    f"        if {sid} is not _STAGE_UNSET:",
                    f"            bound[{sid!r}] = {sid}",
                    f"        elif self._spec_map.get({sid!r}) is not None:",
                    f"            bound[{sid!r}] = _rekey_default({default_src}, self._spec_map[{sid!r}])",
                ]
            )
        else:
            lines.extend(
                [
                    f"        bound[{sid!r}] = {default_src} if {sid} is _STAGE_UNSET else {sid}",
                ]
            )
    lines.append("        return self.bind(**bound)")
    lines.append("")

    # ModelStage.describe()
    lines.extend(
        [
            "    def describe(self) -> dict[str, InputField]:",
            '        """Concrete Stage-2 input metadata over the materialized Stage-1 axes."""',
            *_emit_annotations_map_lines("_anns", s2_series, domains, value_annotation_fn, splices),
            "        return _describe_staged_fields(",
            f"            {stage2_ids!r},",
            f"            {stage1_ids!r},",
            "            _anns,",
            "            resolved_specs=self._spec_map,",
            "        )",
        ]
    )
    return lines


def emit_staged_model_methods(
    *,
    stage1_ids: tuple[str, ...],
    stage2_ids: tuple[str, ...],
    all_ids: tuple[str, ...],
    catalog: SeriesCatalog,
    domains: Mapping[str, str],
    default_exprs: Mapping[str, str],
    translate_workbook_values: bool,
    override_ids: Sequence[str],
    input_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    value_annotation_fn: Callable[[BoundSeries, Mapping[str, str]], str],
    splices: Any,
) -> list[str]:
    """Emit `__init__`, `_construct`, `stage`, `stage_from_defaults`, `from_workbook`, `describe` on staged `Model`."""
    s1_series = [catalog.get(sid) for sid in stage1_ids]
    all_series = [catalog.get(sid) for sid in all_ids]
    s1_listed = ", ".join(repr(sid) for sid in stage1_ids)
    s1_call_hint = ", ".join(f"{sid}=..." for sid in stage1_ids)
    override_set = set(override_ids)

    lines: list[str] = [
        "",
        "    def __init__(self, bundle: _BoundInputs | None = None, /, **inputs: Any) -> None:",
        "        if bundle is not None:",
        "            if not isinstance(bundle, _BoundInputs):",
        "                raise TypeError(",
        '                    f"Model() bundle must be a bound inputs instance, not {type(bundle).__name__}"',
        "                )",
        "            if inputs:",
        '                raise TypeError("Model() does not accept keyword inputs with a bound bundle")',
        '            declared = getattr(bundle, "_INPUT_IDS", ())',
        "            names = declared if declared else tuple(f.name for f in fields(bundle))",
        "            values = {name: getattr(bundle, name) for name in names}",
        "            _bind_inputs(self, values, validate=False)",
        '            self._resolved_axes: dict[str, Axis] = dict(getattr(bundle, "_resolved_axes", {}))',
        '            self._schemas: dict[str, TensorSchema] = dict(getattr(bundle, "_schemas", {}))',
        "            return",
        "        raise TypeError(",
        '            "Model requires a 2-stage workflow because input axis labels "',
        f'            "depend on ({s1_listed}). Call Model.stage({s1_call_hint}).bind(...) "',
        '            "(or .stage_from_defaults(...) / .from_workbook(path))."',
        "        )",
        "",
        "    @classmethod",
        "    def _construct(",
        "        cls,",
        "        values: Mapping[str, Any],",
        "        resolved_axes: Mapping[str, Axis],",
        "        schemas: Mapping[str, TensorSchema],",
        "    ) -> Model:",
        "        instance = object.__new__(cls)",
        "        _bind_inputs(instance, dict(values), validate=False)",
        "        instance._resolved_axes = dict(resolved_axes)",
        "        instance._schemas = dict(schemas)",
        "        return instance",
        "",
        "    @classmethod",
        "    def stage(",
        "        cls,",
        "        *,",
        *(
            f"        {s.series_id}: {splices.annotation(input_annotation_fn(s, domains))} = _STAGE_UNSET,"
            for s in s1_series
        ),
        "    ) -> ModelStage:",
        '        """Validate supplied Stage-1 inputs and materialize ready Stage-2 specs."""',
        "        supplied: dict[str, Any] = {}",
        *(
            line
            for s in s1_series
            for line in (
                f"        if {s.series_id} is not _STAGE_UNSET:",
                f"            supplied[{s.series_id!r}] = {s.series_id}",
            )
        ),
        "        validated: dict[str, Any] = {}",
        "        for name, value in supplied.items():",
        "            check: Any = validation.CHECKS.get(name)",
        "            validated[name] = value if check is None else check(value)",
        "        ready_axes = tuple(",
        "            aid",
        "            for aid, drivers in labels.AXIS_INPUTS.items()",
        "            if set(drivers) <= validated.keys()",
        "        )",
        "        resolved_axes = labels.evaluate_axes(validated, ready_axes) if ready_axes else {}",
        f"        spec_map = _materialize_stage_specs({stage2_ids!r}, resolved_axes)",
        "        return ModelStage(validated, resolved_axes, spec_map)",
        "",
        "    @classmethod",
        "    def stage_from_defaults(",
        "        cls,",
        "        *,",
        *(
            f"        {s.series_id}: {splices.annotation(input_annotation_fn(s, domains))} = "
            f"{'data.UNSET' if s.series_id in override_set else default_exprs.get(s.series_id, f'data.{s.series_id.upper()}_DEFAULT')},"
            for s in s1_series
        ),
        "    ) -> ModelStage:",
        '        """Stage using snapshot defaults for unspecified Stage-1 inputs."""',
        "        return cls.stage(",
        *(f"            {s.series_id}={s.series_id}," for s in s1_series),
        "        )",
        "",
        "    @classmethod",
        "    def from_workbook(cls, workbook: Path | str, **overrides: object) -> Model:",
        '        """Read Stage-1 and Stage-2 inputs from `workbook`, applying optional overrides."""',
        "        unknown = overrides.keys() - set(cls._INPUT_IDS)",
        "        if unknown:",
        '            raise TypeError(f"unknown inputs: {sorted(unknown)}")',
        "        s1_set = set(cls.STAGE1_INPUTS)",
        "        s1_overrides = {k: v for k, v in overrides.items() if k in s1_set}",
        "        s2_overrides = {k: v for k, v in overrides.items() if k not in s1_set}",
        *(
            [
                "        s1_values: dict[str, Any] = dict(read_bound_inputs(",
                "            Path(workbook), cls.STAGE1_INPUTS, data, override_names=data.OVERRIDE_INPUTS",
                "        ))",
            ]
            if override_ids
            else [
                "        s1_values: dict[str, Any] = dict(read_bound_inputs(Path(workbook), cls.STAGE1_INPUTS, data))"
            ]
        ),
        *(
            ["        s1_values = {k: _public_workbook_value(k, v) for k, v in s1_values.items()}"]
            if translate_workbook_values
            else []
        ),
        "        s1_values.update(s1_overrides)",
        "        stage = cls.stage(**s1_values)",
        "        concrete_specs = {k: v for k, v in stage._spec_map.items() if v is not None}",
        *(
            [
                "        s2_values: dict[str, Any] = dict(read_bound_inputs(",
                "            Path(workbook),",
                "            cls._STAGE2_INPUTS,",
                "            data,",
                "            override_names=data.OVERRIDE_INPUTS,",
                "            specs=concrete_specs,",
                "        ))",
            ]
            if override_ids
            else [
                "        s2_values: dict[str, Any] = dict(read_bound_inputs(",
                "            Path(workbook), cls._STAGE2_INPUTS, data, specs=concrete_specs",
                "        ))",
            ]
        ),
        *(
            ["        s2_values = {k: _public_workbook_value(k, v) for k, v in s2_values.items()}"]
            if translate_workbook_values
            else []
        ),
        "        s2_values.update(s2_overrides)",
        "        return stage.bind(**s2_values)",
        "",
        "    @classmethod",
        "    def describe(cls) -> dict[str, InputField]:",
        '        """Pre-stage input metadata annotated with `stage` and `label_inputs`."""',
        *_emit_annotations_map_lines("_anns", all_series, domains, value_annotation_fn, splices),
        "        return _describe_staged_fields(",
        "            cls._INPUT_IDS,",
        "            cls.STAGE1_INPUTS,",
        "            _anns,",
        "        )",
    ]
    return lines


def emit_model_label_methods(override_ids: Sequence[str]) -> list[str]:
    """Emit `_eval_axes_for` and `cells` on `Model` when any dynamic label exists."""
    lines = [
        "",
        "    def _eval_axes_for(self, series_id: str) -> Mapping[str, Axis]:",
        "        dyn = labels.SERIES_DYNAMIC_AXES.get(series_id)",
        "        if not dyn:",
        "            return {}",
        '        resolved = getattr(self, "_resolved_axes", None)',
        "        if resolved is None:",
        "            resolved = {}",
        "            self._resolved_axes = resolved",
        "        missing = tuple(aid for aid in dyn.values() if aid not in resolved)",
        "        if missing:",
        "            drivers = labels.SERIES_LABEL_INPUTS.get(series_id, ())",
        "            driver_values: dict[str, Any] = {}",
        "            for drv in drivers:",
    ]
    if override_ids:
        lines.extend(
            [
                "                if drv in _OVERRIDE_IDS:",
                '                    raw = getattr(self, f"_{drv}__override", data.UNSET)',
                "                else:",
                "                    raw = getattr(self, drv)",
                "                driver_values[drv] = _to_internal_value(drv, raw, self._schemas.get(drv))",
            ]
        )
    else:
        lines.append(
            "                driver_values[drv] = _to_internal_value(drv, getattr(self, drv), self._schemas.get(drv))"
        )
    lines.extend(
        [
            "            resolved.update(labels.evaluate_axes(driver_values, missing))",
            "        return resolved",
            "",
            "    def cells(self, series_id: str) -> object:",
            '        """Authored worksheet cells of `series_id` over this model\'s labels."""',
            "        binding = getattr(data, series_id.upper(), None)",
            '        cells = getattr(binding, "cells", None) if binding is not None else None',
            "        if cells is None:",
            '            return getattr(data, f"{series_id.upper()}_CELLS")',
            "        if series_id in labels.SERIES_DYNAMIC_AXES:",
            "            return labels.relabel_cells_for(",
            "                series_id, cells, binding.domain, self._eval_axes_for(series_id)",
            "            )",
            "        return cells",
        ]
    )
    return lines
