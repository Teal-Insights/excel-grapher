"""Regression checks for the test suite's standalone source cache."""

from collections.abc import Callable
from types import SimpleNamespace

import pytest

from tests import conftest as root_conftest
from tests.utils.runtime_cache import cached_builder


def test_runtime_cache_keys_both_sources_and_isolates_callers() -> None:
    calls = []

    def build(runtime: str, excel: str) -> dict[str, str]:
        calls.append((runtime, excel))
        return {"runtime.py": runtime, "excel.py": excel}

    cached = cached_builder(build)
    cached("one", "two").clear()
    assert cached("one", "two") == {"runtime.py": "one", "excel.py": "two"}
    assert cached("three", "two")["runtime.py"] == "three"
    assert cached("one", "four")["excel.py"] == "four"
    assert calls == [("one", "two"), ("three", "two"), ("one", "four")]


def test_conftest_collection_finish_installs_and_restores_runtime_cache(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from excel_grapher.exporter.inverted_tree import standalone

    calls: list[tuple[str, str]] = []

    def fake_build(runtime: str, excel: str) -> dict[str, str]:
        calls.append((runtime, excel))
        return {"runtime.py": runtime, "excel.py": excel}

    monkeypatch.setattr(standalone, "build_runtime_modules", fake_build)

    cleanups: list[Callable[[], None]] = []
    disabled_session = SimpleNamespace(
        config=SimpleNamespace(
            getoption=lambda name: name == "--no-runtime-cache",
            add_cleanup=cleanups.append,
        )
    )
    root_conftest.pytest_collection_finish(disabled_session)  # type: ignore[arg-type]
    assert standalone.build_runtime_modules is fake_build
    assert cleanups == []

    enabled_session = SimpleNamespace(
        config=SimpleNamespace(
            getoption=lambda name: False,
            add_cleanup=cleanups.append,
        )
    )
    root_conftest.pytest_collection_finish(enabled_session)  # type: ignore[arg-type]
    assert standalone.build_runtime_modules is not fake_build
    assert standalone.build_runtime_modules("r", "e") == {"runtime.py": "r", "excel.py": "e"}
    assert standalone.build_runtime_modules("r", "e") == {"runtime.py": "r", "excel.py": "e"}
    assert calls == [("r", "e")]

    for cleanup in reversed(cleanups):
        cleanup()
    assert standalone.build_runtime_modules is fake_build
