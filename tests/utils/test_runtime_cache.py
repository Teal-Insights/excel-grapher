"""Regression checks for the test suite's standalone source cache."""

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
