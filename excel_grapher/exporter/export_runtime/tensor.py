"""Immutable named-coordinate values shared by generated model functions."""

from __future__ import annotations

import hashlib
import json
import re
from collections.abc import Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime
from itertools import product
from types import MappingProxyType
from typing import Any, Generic, Self, TypeVar, cast, overload

T = TypeVar("T")
Coordinate = tuple[str | int, ...]
SCHEMA_VERSION = 1

_TRAILING_UNIT_RE = re.compile(r"\s*\([^)]*\)\s*$")
_XL_ERROR_CODES = frozenset(
    {
        "#VALUE!",
        "#REF!",
        "#DIV/0!",
        "#N/A",
        "#NAME?",
        "#NUM!",
        "#NULL!",
    }
)


class AxisError(ValueError):
    """An axis has invalid identity, type, or keys."""


class DomainError(ValueError):
    """A domain or its supplied records are structurally invalid."""


class CoordinateError(KeyError):
    """A requested model coordinate does not exist."""


class SchemaError(ValueError):
    """A tensor violates a generated series contract."""


class Unset:
    """No typed-over value; the template formula stays in force.

    `input.mode: override` uses the `UNSET` singleton when a caller or a
    case workbook does not displace the cell. A tensor may carry `UNSET`
    at individual coordinates so other coordinates can still be literals.
    """

    def __repr__(self) -> str:
        return "UNSET"


UNSET = Unset()


def _is_tensor_value(value: object) -> bool:
    """Return True for a workbook scalar or an unset override coordinate."""
    return value is UNSET or type(value) in (int, float, str, bool, date, datetime, type(None))


@dataclass(frozen=True, slots=True)
class Axis:
    """An ordered semantic dimension with explicitly typed keys."""

    name: str
    keys: tuple[str | int, ...]
    key_type: type[str] | type[int]
    _index: Mapping[str | int, int] = field(init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        if not isinstance(self.name, str) or not self.name.strip():
            raise AxisError("axis name must be a nonempty string")
        if self.key_type not in (str, int):
            raise AxisError(f"axis {self.name!r}: expected str or int key type")
        keys = tuple(self.keys)
        for key in keys:
            if type(key) is not self.key_type:
                raise AxisError(f"axis {self.name!r}: key {key!r} must be {self.key_type.__name__}")
        if len(set(keys)) != len(keys):
            raise AxisError(f"axis {self.name!r}: duplicate keys")
        object.__setattr__(self, "keys", keys)
        object.__setattr__(self, "_index", MappingProxyType({key: i for i, key in enumerate(keys)}))

    def __contains__(self, key: object) -> bool:
        """True when `key` is a typed member of this axis."""
        return type(key) is self.key_type and key in self._index

    def position(self, key: str | int) -> int:
        """Return the 0-based index of `key` on this axis."""
        if key not in self:
            raise CoordinateError(f"axis {self.name!r}: invalid key {key!r}")
        return self._index[key]


def label_axis(name: str, values: Iterable[object], key_type: type[str] | type[int]) -> Axis:
    """Build an axis from evaluated labels, naming duplicate or mistyped values."""
    keys: list[str | int] = []
    seen: set[object] = set()
    for value in values:
        if type(value) is not key_type:
            raise AxisError(f"axis {name!r}: label {value!r} must be {key_type.__name__}")
        if value in seen:
            raise AxisError(f"axis {name!r}: duplicate label {value!r}")
        seen.add(value)
        keys.append(cast(str | int, value))
    return Axis(name, tuple(keys), key_type)


def _normalize_label_text(text: str, normalize: str) -> str:
    if normalize == "none":
        return text
    if normalize == "strip":
        return text.strip()
    if normalize == "strip_trailing_unit":
        return _TRAILING_UNIT_RE.sub("", text).strip()
    return text


def coerce_axis_label(
    value: object,
    key_type: type[str] | type[int],
    *,
    normalize: str = "strip",
    axis_name: str,
    address: str,
) -> str | int:
    """Coerce and normalize an evaluated label cell value to `key_type`.

    Raises:
        SchemaError: `value` is blank, an Excel error code, or cannot be coerced.
    """
    if value is None or (isinstance(value, str) and value in _XL_ERROR_CODES):
        raise SchemaError(
            f"axis {axis_name!r}: label cell {address} evaluated to invalid value {value!r}"
        )
    if key_type is int:
        if isinstance(value, bool):
            raise SchemaError(
                f"axis {axis_name!r}: label cell {address} value {value!r} must be int"
            )
        if type(value) is int:
            return value
        if isinstance(value, float) and value.is_integer():
            return int(value)
        if isinstance(value, str):
            stripped = value.strip()
            try:
                return int(stripped)
            except ValueError:
                try:
                    parsed = float(stripped)
                except ValueError as exc:
                    raise SchemaError(
                        f"axis {axis_name!r}: label cell {address} value {value!r} must be int"
                    ) from exc
                if parsed.is_integer():
                    return int(parsed)
        raise SchemaError(f"axis {axis_name!r}: label cell {address} value {value!r} must be int")
    if isinstance(value, str):
        text = _normalize_label_text(value, normalize)
    elif isinstance(value, float) and value.is_integer():
        text = _normalize_label_text(str(int(value)), normalize)
    else:
        text = _normalize_label_text(str(value), normalize)
    if not text or (normalize != "none" and not text.strip()):
        raise SchemaError(f"axis {axis_name!r}: label cell {address} evaluated to a blank label")
    return text


def coordinate_runs(
    axis: Axis, runs: Iterable[tuple[Coordinate, object, object]]
) -> tuple[Coordinate, ...]:
    """Expand `(prefix, first, last)` runs along `axis` into coordinates, in order.

    A ragged domain lists one run per prefix instead of every coordinate;
    each run covers the keys of `axis` from `first` through `last`.
    """
    coordinates: list[Coordinate] = []
    keys = axis.keys
    for prefix, first, last in runs:
        start = keys.index(cast(Any, first))
        stop = keys.index(cast(Any, last))
        if start > stop:
            raise DomainError(f"run {prefix!r}: {first!r} follows {last!r} on axis {axis.name!r}")
        coordinates.extend((*prefix, key) for key in keys[start : stop + 1])
    return tuple(coordinates)


@dataclass(frozen=True, slots=True)
class Domain:
    """Ordered axes and exact membership, independent of stored values."""

    axes: tuple[Axis, ...]
    coordinates: tuple[Coordinate, ...] | None = None
    _positions: tuple[Any, ...] = field(init=False, repr=False, compare=False)
    _members: Any = field(init=False, repr=False, compare=False)
    _strides: tuple[int, ...] = field(init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        axes = tuple(self.axes)
        if len({axis.name for axis in axes}) != len(axes):
            raise DomainError("domain axis names must be unique")
        object.__setattr__(self, "axes", axes)
        object.__setattr__(
            self,
            "_positions",
            tuple(MappingProxyType({key: i for i, key in enumerate(axis.keys)}) for axis in axes),
        )
        members = None
        strides: list[int] = []
        extent = 1
        for axis in reversed(axes):
            strides.append(extent)
            extent *= len(axis.keys)
        object.__setattr__(self, "_strides", tuple(reversed(strides)))
        if self.coordinates is not None:
            coords = tuple(tuple(coord) for coord in self.coordinates)
            for coord in coords:
                self._validate_components(coord)
            if len(set(coords)) != len(coords):
                raise DomainError("domain contains duplicate coordinates")
            coords = tuple(
                sorted(
                    coords,
                    key=lambda coord: tuple(
                        pos[key] for pos, key in zip(self._positions, coord, strict=True)
                    ),
                )
            )
            object.__setattr__(self, "coordinates", coords)
            # One membership index per domain, shared by every tensor over it.
            members = MappingProxyType({coord: index for index, coord in enumerate(coords)})
        object.__setattr__(self, "_members", members)

    @classmethod
    def product(cls, *axes: Axis) -> Domain:
        """Construct a Cartesian domain, with the final axis varying fastest."""
        return cls(tuple(axes))

    @classmethod
    def explicit(cls, *, axes: Iterable[Axis], coordinates: Iterable[Coordinate]) -> Domain:
        """Construct sparse membership without enumerating the Cartesian product."""
        return cls(tuple(axes), tuple(coordinates))

    def _validate_components(self, coord: Coordinate) -> None:
        if len(coord) != len(self.axes):
            raise DomainError(f"coordinate {coord!r}: expected rank {len(self.axes)}")
        for axis, positions, key in zip(self.axes, self._positions, coord, strict=True):
            if type(key) is not axis.key_type or key not in positions:
                raise DomainError(
                    f"coordinate {coord!r}: invalid key {key!r} for axis {axis.name!r}"
                )

    def axis(self, name: str) -> Axis:
        """Return the axis named `name`.

        Raises:
            DomainError: No axis has `name`.
        """
        for item in self.axes:
            if item.name == name:
                return item
        raise DomainError(f"domain has no axis {name!r}")

    def relabel(self, **axes: Axis) -> Domain:
        """Return a domain with named axes replaced by position, preserving order.

        Raises:
            SchemaError: A replacement differs in name, key type, or length.
        """
        if not axes:
            return self
        new_axes: list[Axis] = []
        key_maps: list[dict[Any, Any] | None] = []
        changed = False
        for axis in self.axes:
            replacement = axes.get(axis.name)
            if replacement is None:
                new_axes.append(axis)
                key_maps.append(None)
                continue
            if (
                replacement.name != axis.name
                or replacement.key_type is not axis.key_type
                or len(replacement.keys) != len(axis.keys)
            ):
                raise SchemaError(
                    f"axis {axis.name!r}: cannot relabel {axis.keys!r} to "
                    f"{replacement.name!r} {replacement.keys!r}"
                )
            if replacement.keys == axis.keys:
                new_axes.append(axis)
                key_maps.append(None)
                continue
            new_axes.append(replacement)
            key_maps.append(dict(zip(axis.keys, replacement.keys, strict=True)))
            changed = True
        if not changed:
            return self
        if self.coordinates is None:
            return Domain.product(*new_axes)
        new_coords = tuple(
            tuple(
                key if mapping is None else mapping[key]
                for mapping, key in zip(key_maps, coord, strict=True)
            )
            for coord in self.coordinates
        )
        return Domain.explicit(axes=tuple(new_axes), coordinates=new_coords)

    def require(self, coord: Coordinate) -> None:
        """Raise a coordinate error unless the complete coordinate exists."""
        self.position(coord)

    def sparse_get(self, coord: Coordinate) -> int | None:
        """Return the position, or `None` when a sparse domain lacks `coord`.

        Invalid axis keys still raise `CoordinateError`. A missing membership
        in an explicit domain is a blank, not a bad key.
        """
        if self._members is None:
            return self.position(coord)
        position = self._members.get(coord)
        if position is not None:
            return position
        try:
            self._validate_components(coord)
        except DomainError as exc:
            raise CoordinateError(str(exc)) from exc
        return None

    def position(self, coord: Coordinate) -> int:
        """Return the canonical position of `coord`, or raise a coordinate error.

        Product domains compute the position from axis strides; explicit
        domains look it up in the membership index they share with every
        tensor over them.
        """
        if self._members is not None:
            position = self.sparse_get(coord)
            if position is None:
                raise CoordinateError(f"coordinate {coord!r} is absent from domain")
            return position
        if len(coord) != len(self.axes):
            raise CoordinateError(f"coordinate {coord!r}: expected rank {len(self.axes)}")
        position = 0
        for axis, positions, stride, key in zip(
            self.axes, self._positions, self._strides, coord, strict=True
        ):
            if type(key) is not axis.key_type or key not in positions:
                raise CoordinateError(
                    f"coordinate {coord!r}: invalid key {key!r} for axis {axis.name!r}"
                )
            position += positions[key] * stride
        return position

    def __iter__(self) -> Iterator[Coordinate]:
        return (
            iter(self.coordinates)
            if self.coordinates is not None
            else product(*(axis.keys for axis in self.axes))
        )

    def __len__(self) -> int:
        if self.coordinates is not None:
            return len(self.coordinates)
        size = 1
        for axis in self.axes:
            size *= len(axis.keys)
        return size

    def to_dict(self) -> dict[str, Any]:
        """Encode identity and order using JSON-compatible primitives."""
        return {
            "axes": [
                {"name": axis.name, "keys": list(axis.keys), "key_type": axis.key_type.__name__}
                for axis in self.axes
            ],
            "coordinates": None
            if self.coordinates is None
            else [list(coord) for coord in self.coordinates],
        }

    @property
    def fingerprint(self) -> str:
        """Deterministic content identity including axis and coordinate order."""
        return hashlib.sha256(
            json.dumps(self.to_dict(), sort_keys=True, separators=(",", ":")).encode()
        ).hexdigest()


@dataclass(frozen=True, slots=True)
class Tensor(Generic[T]):
    """An eager immutable tensor with complete domain coverage."""

    domain: Domain
    _values: tuple[T, ...]

    def __post_init__(self) -> None:
        values = tuple(self._values)
        if len(values) != len(self.domain):
            raise DomainError(f"expected {len(self.domain)} values, received {len(values)}")
        if any(not _is_tensor_value(value) for value in values):
            raise SchemaError("tensor values must be immutable workbook scalars")
        object.__setattr__(self, "_values", values)

    @classmethod
    def _from_domain(cls, domain: Domain, values: tuple[T, ...]) -> Self:
        instance = object.__new__(cls)
        Tensor.__init__(instance, domain, values)
        return instance

    @classmethod
    def from_records(cls, *, domain: Domain, records: Iterable[tuple[Coordinate, T]]) -> Self:
        """Validate unique records and exact coverage before publication."""
        collected: dict[Coordinate, T] = {}
        for raw_coord, value in records:
            coord = tuple(raw_coord)
            try:
                domain.require(coord)
            except CoordinateError as exc:
                raise DomainError(str(exc)) from exc
            if coord in collected:
                raise DomainError(f"duplicate record coordinate {coord!r}")
            collected[coord] = value
        if len(collected) != len(domain):
            missing = next(coord for coord in domain if coord not in collected)
            raise DomainError(f"missing record coordinate {missing!r}")
        return cls._from_domain(domain, tuple(collected[coord] for coord in domain))

    @classmethod
    def from_nested(cls, *, domain: Domain, values: Any) -> Self:
        """Construct exactly shaped nested product values without padding."""
        if domain.coordinates is not None:
            raise DomainError("nested construction requires a product domain")
        flat: list[T] = []

        def visit(value: Any, depth: int) -> None:
            if depth == len(domain.axes):
                flat.append(value)
                return
            axis = domain.axes[depth]
            if (
                not isinstance(value, Sequence)
                or isinstance(value, str | bytes)
                or len(value) != len(axis.keys)
            ):
                raise DomainError(f"axis {axis.name!r}: expected {len(axis.keys)} nested values")
            for child in value:
                visit(child, depth + 1)

        visit(values, 0)
        return cls._from_domain(domain, tuple(flat))

    def __getitem__(self, key: Any) -> T:
        """Return the value at `key`, or `None` for a valid sparse hole.

        Invalid axis keys still raise `CoordinateError`. A coordinate whose
        components are on the axes but missing from an explicit domain is a
        blank, matching Excel's empty triangle cells.
        """
        coord = key if isinstance(key, tuple) else (key,)
        position = self.domain.sparse_get(coord)
        if position is None:
            return cast(T, None)
        return self._values[position]

    def items(self) -> Iterator[tuple[Coordinate, T]]:
        """Iterate complete coordinates and values in canonical order."""
        return zip(self.domain, self._values, strict=True)

    def sel(self, **selectors: str | int) -> Tensor[T] | T:
        """Select exact named keys, dropping the fixed axes."""
        axes = self.domain.axes
        names = {axis.name for axis in axes}
        if unknown := selectors.keys() - names:
            raise CoordinateError(f"unknown selectors: {sorted(unknown)!r}")
        for axis in axes:
            if axis.name in selectors:
                key = selectors[axis.name]
                if type(key) is not axis.key_type or key not in axis.keys:
                    raise CoordinateError(f"axis {axis.name!r}: invalid key {key!r}")
        keep = [i for i, axis in enumerate(axes) if axis.name not in selectors]
        records = [
            (tuple(coord[i] for i in keep), value)
            for coord, value in self.items()
            if all(
                coord[i] == selectors[axis.name]
                for i, axis in enumerate(axes)
                if axis.name in selectors
            )
        ]
        if not records:
            raise CoordinateError(f"selection {selectors!r} matches no coordinates")
        if not keep:
            return records[0][1]
        selected_axes = tuple(
            Axis(
                axes[i].name,
                tuple(key for key in axes[i].keys if any(coord[j] == key for coord, _ in records)),
                axes[i].key_type,
            )
            for j, i in enumerate(keep)
        )
        domain = Domain.explicit(axes=selected_axes, coordinates=(coord for coord, _ in records))
        return Tensor.from_records(domain=domain, records=records)

    def isel(self, **selectors: int) -> Tensor[T] | T:
        """Select using explicit nonnegative positions along named axes."""
        axes = {axis.name: axis for axis in self.domain.axes}
        keys: dict[str, str | int] = {}
        for name, position in selectors.items():
            if (
                name not in axes
                or type(position) is not int
                or not 0 <= position < len(axes[name].keys)
            ):
                raise CoordinateError(f"axis {name!r}: invalid position {position!r}")
            keys[name] = axes[name].keys[position]
        return self.sel(**keys)

    def to_json(self) -> str:
        """Serialize a versioned scalar value schema and exact domain records."""
        return json.dumps(
            {
                "schema_version": SCHEMA_VERSION,
                "value_schema": "workbook_scalar",
                "domain": self.domain.to_dict(),
                "records": [
                    (
                        coord,
                        {"type": type(value).__name__, "value": value.isoformat()}
                        if isinstance(value, date)
                        else value,
                    )
                    for coord, value in self.items()
                ],
            }
        )

    @classmethod
    def from_json(cls, source: str) -> Self:
        """Restore and validate a versioned serialized tensor."""
        payload = json.loads(source)
        if (
            payload["schema_version"] != SCHEMA_VERSION
            or payload["value_schema"] != "workbook_scalar"
        ):
            raise SchemaError("unsupported tensor schema version or value schema")
        definition = payload["domain"]
        types = {"int": int, "str": str}
        axes = tuple(
            Axis(axis["name"], tuple(axis["keys"]), types[axis["key_type"]])
            for axis in definition["axes"]
        )
        coordinates = definition["coordinates"]
        domain = (
            Domain.product(*axes)
            if coordinates is None
            else Domain.explicit(axes=axes, coordinates=coordinates)
        )
        records = [(tuple(coord), _decode_json_value(value)) for coord, value in payload["records"]]
        return cls.from_records(domain=domain, records=records)


def _decode_json_value(value: Any) -> Any:
    """Restore a date or datetime that `Tensor.to_json` tagged with its type."""
    if not isinstance(value, dict):
        return value
    if value.get("type") == "date":
        return date.fromisoformat(value["value"])
    if value.get("type") == "datetime":
        return datetime.fromisoformat(value["value"])
    raise SchemaError("unsupported serialized workbook value type")


@dataclass(frozen=True, slots=True)
class TensorSchema:
    """Required series coordinates and permitted uncoerced value types."""

    series_id: str
    domain: Domain
    value_types: tuple[type, ...]

    def __post_init__(self) -> None:
        if not self.series_id or not self.domain or not self.value_types:
            raise SchemaError(
                "required series schema needs an identifier, nonempty domain, and value types"
            )
        object.__setattr__(self, "value_types", tuple(self.value_types))

    def validate(self, tensor: object, *, exact: bool = False) -> None:
        """Check semantic axes, required coordinates, and values."""
        if not isinstance(tensor, Tensor):
            raise SchemaError(f"{self.series_id}: expected Tensor")
        expected = tuple((axis.name, axis.key_type) for axis in self.domain.axes)
        actual = tuple((axis.name, axis.key_type) for axis in tensor.domain.axes)
        if actual != expected:
            raise SchemaError(f"{self.series_id}: expected axes {expected!r}, received {actual!r}")
        for expected_axis, actual_axis in zip(self.domain.axes, tensor.domain.axes, strict=True):
            expected_keys = set(expected_axis.keys)
            unknown = tuple(key for key in actual_axis.keys if key not in expected_keys)
            missing = tuple(key for key in expected_axis.keys if key not in set(actual_axis.keys))
            if unknown and missing:
                raise SchemaError(
                    f"{self.series_id}: axis {expected_axis.name!r} has unknown labels "
                    f"{unknown!r}; accepted labels are {expected_axis.keys!r}"
                )
        for coord in self.domain:
            try:
                tensor.domain.require(coord)
            except CoordinateError as exc:
                raise SchemaError(
                    f"{self.series_id}: missing required coordinate {coord!r}"
                ) from exc
        if exact and len(tensor.domain) != len(self.domain):
            raise SchemaError(f"{self.series_id}: result must exactly cover its declared domain")
        for coord, value in tensor.items():
            if value is UNSET:
                continue
            if type(value) not in self.value_types:
                raise SchemaError(
                    f"{self.series_id}: coordinate {coord!r} has invalid value type {type(value).__name__}"
                )

    def coerce_series(
        self,
        tensor: object,
        *,
        cells: Mapping[Coordinate, str] | None = None,
    ) -> Series[Any]:
        """Validate `tensor` and attach this schema as a `Series`."""
        self.validate(tensor)
        assert isinstance(tensor, Tensor)
        if isinstance(tensor, Series):
            effective_cells = tensor.cells if tensor.cells is not None else cells
            if tensor.schema is self and effective_cells is tensor.cells:
                return tensor
            return Series(tensor.domain, tensor._values, schema=self, cells=effective_cells)
        return Series(tensor.domain, tensor._values, schema=self, cells=cells)


@dataclass(frozen=True, slots=True)
class Series(Tensor[T]):
    """A tensor bound to a concrete series schema and optional cell provenance.

    `define_series` constructs instances for inputs and constants. Formula
    series without observations use `SeriesSpec` with the same attributes.
    """

    schema: TensorSchema = field(kw_only=True, repr=False, compare=False)
    cells: Mapping[Coordinate, str] | None = field(
        default=None, kw_only=True, repr=False, compare=False
    )

    def __post_init__(self) -> None:
        # Zero-arg super() closes over the pre-slots class dataclass replaces.
        Tensor.__post_init__(self)
        self.schema.validate(self)

    @property
    def required(self) -> Domain:
        """The schema's required coordinates, which may be a subset of `domain`."""
        return self.schema.domain

    def collect(
        self, records: Iterable[tuple[Coordinate, T]], domain: Domain | None = None
    ) -> Self:
        """Publish coordinate/value records over the series' required domain."""
        return cast(Self, _collect_series(type(self), self.schema, self.cells, records, domain))

    def with_domain(
        self,
        domain: Domain,
        *,
        schema: TensorSchema | None = None,
        cells: Mapping[Coordinate, str] | None = None,
    ) -> Series[T]:
        """Swap the domain wrapper without copying values (O(1) rekeying)."""
        if len(domain) != len(self.domain):
            raise SchemaError(
                f"{self.schema.series_id}: cannot rebind domain of size {len(self.domain)} "
                f"to size {len(domain)}"
            )
        target_schema = (
            schema
            if schema is not None
            else TensorSchema(self.schema.series_id, domain, self.schema.value_types)
        )
        target_cells = self.cells if cells is None else cells
        return Series(domain, self._values, schema=target_schema, cells=target_cells)

    def with_values(self, values: Sequence[T]) -> Self:
        """Return a series over the same domain, schema, and cells."""
        return type(self)(self.domain, tuple(values), schema=self.schema, cells=self.cells)

    def with_nested(self, values: Any) -> Self:
        """Return a series from nested product values over the authored domain."""
        tensor = Tensor.from_nested(domain=self.domain, values=values)
        return type(self)(tensor.domain, tensor._values, schema=self.schema, cells=self.cells)

    def with_records(self, records: Iterable[tuple[Coordinate, T]]) -> Self:
        """Return a series from records over the authored domain."""
        tensor = Tensor.from_records(domain=self.domain, records=records)
        return type(self)(tensor.domain, tensor._values, schema=self.schema, cells=self.cells)


@dataclass(frozen=True, slots=True)
class SeriesSpec(Generic[T]):
    """Concrete schema, bound authored domain, and cell provenance without observations."""

    schema: TensorSchema
    domain: Domain
    cells: Mapping[Coordinate, str] | None

    @property
    def required(self) -> Domain:
        """The schema's required coordinates, which may be a subset of `domain`."""
        return self.schema.domain

    def with_domain(
        self,
        domain: Domain,
        *,
        required: Domain | None = None,
        cells: Mapping[Coordinate, str] | None = None,
    ) -> SeriesSpec[T]:
        """Return a concrete spec over `domain`, `required`, and `cells`."""
        target_required = domain if required is None else required
        schema = TensorSchema(self.schema.series_id, target_required, self.schema.value_types)
        return SeriesSpec(
            schema=schema,
            domain=domain,
            cells=self.cells if cells is None else cells,
        )

    def collect(
        self, records: Iterable[tuple[Coordinate, T]], domain: Domain | None = None
    ) -> Series[T]:
        """Publish coordinate/value records over the series' required domain."""
        return _collect_series(Series, self.schema, self.cells, records, domain)

    def with_values(self, values: Sequence[T]) -> Series[T]:
        """Bind observations over the authored domain."""
        return Series(self.domain, tuple(values), schema=self.schema, cells=self.cells)

    def with_nested(self, values: Any) -> Series[T]:
        """Bind nested product values over the authored domain."""
        tensor = Tensor.from_nested(domain=self.domain, values=values)
        return Series(tensor.domain, tensor._values, schema=self.schema, cells=self.cells)

    def with_records(self, records: Iterable[tuple[Coordinate, T]]) -> Series[T]:
        """Bind records over the authored domain."""
        tensor = Tensor.from_records(domain=self.domain, records=records)
        return Series(tensor.domain, tensor._values, schema=self.schema, cells=self.cells)


def _collect_series(
    series_type: type[Series[T]],
    schema: TensorSchema,
    cells: Mapping[Coordinate, str] | None,
    records: Iterable[tuple[Coordinate, T]],
    domain: Domain | None,
) -> Series[T]:
    target = schema.domain if domain is None else domain
    tensor = Tensor.from_records(domain=target, records=records)
    bound_schema = (
        schema
        if target == schema.domain
        else TensorSchema(schema.series_id, target, schema.value_types)
    )
    return series_type(tensor.domain, tensor._values, schema=bound_schema, cells=cells)


@overload
def define_series(
    series_id: str,
    domain: Domain,
    values: Sequence[T],
    *,
    cells: Mapping[Coordinate, str] | None,
    value_types: tuple[type, ...],
    required: Domain | None = None,
) -> Series[T]: ...


@overload
def define_series(
    series_id: str,
    domain: Domain,
    values: None = None,
    *,
    cells: Mapping[Coordinate, str] | None,
    value_types: tuple[type, ...],
    required: Domain | None = None,
) -> SeriesSpec[Any]: ...


def define_series(
    series_id: str,
    domain: Domain,
    values: Sequence[T] | None = None,
    *,
    cells: Mapping[Coordinate, str] | None,
    value_types: tuple[type, ...],
    required: Domain | None = None,
) -> Series[T] | SeriesSpec[Any]:
    """Bind a concrete series schema, provenance, and optional default observations.

    `required` defaults to `domain`. Pass it only when the required
    coordinates are a proper subset of the authored domain.
    """
    schema_domain = domain if required is None else required
    schema = TensorSchema(series_id, schema_domain, value_types)
    if values is None:
        return SeriesSpec(schema=schema, domain=domain, cells=cells)
    return Series(domain, tuple(values), schema=schema, cells=cells)


def relabel_series(series: Series[T], **axes: Axis) -> Series[T]:
    """Return `series` with named axes replaced, keeping values by position.

    Each replacement lists new keys in the same order as the axis it replaces.
    Axes omitted from `axes` stay as they are. An identical replacement is a
    no-op.

    Args:
        series: Series whose coordinates are rewritten.
        **axes: Replacement axes keyed by axis name.

    Returns:
        `series` when no axis changes, otherwise a series on the new domain.

    Raises:
        SchemaError: A replacement differs in name, key type, or length.
    """
    if not axes:
        return series
    new_domain = series.domain.relabel(**axes)
    if new_domain is series.domain:
        return series
    new_required = series.schema.domain.relabel(**axes)
    new_schema = TensorSchema(series.schema.series_id, new_required, series.schema.value_types)
    new_cells = series.cells
    if new_cells is not None:
        from .provenance import relabel_cells

        new_cells = relabel_cells(new_cells, series.domain, new_domain)
    return Series(new_domain, series._values, schema=new_schema, cells=new_cells)
