"""Session-local reuse of standalone runtime sources during export tests."""

from collections.abc import Callable
from functools import lru_cache

Builder = Callable[[str, str], dict[str, str]]


def cached_builder(builder: Builder) -> Builder:
    """Cache source strings, leaving each export its own mutable file mapping."""
    cached = lru_cache(maxsize=4)(builder)

    def build(runtime_source: str, excel_source: str) -> dict[str, str]:
        return cached(runtime_source, excel_source).copy()

    return build
