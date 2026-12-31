"""Shared pytest configuration and fixtures."""

from __future__ import annotations

import subprocess
import sys
import warnings
from pathlib import Path

import pytest

from tests.paths import (
    FIXTURES_ROOT,
    OPERATORS_BASELINE_FIXTURES,
    SERIES_BINDINGS_FIXTURES,
    TEST_SHEETS_FIXTURES,
    TESTS_ROOT,
)
from tests.utils.runtime_cache import cached_builder
from tests.utils.selection import affected_tests, changed_paths


def pytest_addoption(parser: pytest.Parser) -> None:
    parser.addoption(
        "--changed-since",
        metavar="REV",
        help="Select affected tests for known changes since a Git revision.",
    )
    parser.addoption(
        "--no-runtime-cache",
        action="store_true",
        help="Rebuild the standalone runtime from disk for every export.",
    )


def pytest_collection_finish(session: pytest.Session) -> None:
    # Avoid importing the application for unrelated tests or pytest --help.
    # Embedded files must stay stable for this process. Never cache workbook output.
    config = session.config
    if config.getoption("--no-runtime-cache") or "excel_grapher" not in sys.modules:
        return
    from excel_grapher.exporter.inverted_tree import standalone

    patch = pytest.MonkeyPatch()
    patch.setattr(
        standalone, "build_runtime_modules", cached_builder(standalone.build_runtime_modules)
    )
    config.add_cleanup(patch.undo)


def pytest_collection_modifyitems(config: pytest.Config, items: list[pytest.Item]) -> None:
    base = config.getoption("--changed-since")
    if not base:
        return
    try:
        prefixes = affected_tests(changed_paths(config.rootpath, base))
    except (OSError, subprocess.CalledProcessError, UnicodeError) as exc:
        warnings.warn(
            pytest.PytestWarning(f"Cannot determine changes, running all tests: {exc}"),
            stacklevel=2,
        )
        return
    if not prefixes:
        return
    keep, drop = [], []
    for item in items:
        if item.nodeid.startswith(prefixes):
            keep.append(item)
        else:
            drop.append(item)
    if keep and drop:
        config.hook.pytest_deselected(items=drop)
        items[:] = keep


@pytest.fixture(scope="session")
def tests_root() -> Path:
    return TESTS_ROOT


@pytest.fixture(scope="session")
def fixtures_root() -> Path:
    return FIXTURES_ROOT


@pytest.fixture(scope="session")
def series_bindings_fixtures() -> Path:
    return SERIES_BINDINGS_FIXTURES


@pytest.fixture(scope="session")
def operators_baseline_fixtures() -> Path:
    return OPERATORS_BASELINE_FIXTURES


@pytest.fixture(scope="session")
def test_sheets_fixtures() -> Path:
    return TEST_SHEETS_FIXTURES
