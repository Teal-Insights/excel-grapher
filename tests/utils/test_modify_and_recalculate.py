"""Excel recalculation helper: platform guards and automation entry points (integration).

Asserts `modify_and_recalculate_workbook` fails clearly when Excel backends are
unavailable (e.g. Linux CI); full COM/xlwings runs remain opt-in outside this file.
"""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from tests.utils.modify_and_recalculate import (
    ExcelRecalculationError,
    modify_and_recalculate_workbook,
)


def test_native_linux_without_wsl_raises() -> None:
    """Recalc requires Windows Excel (xlwings/COM); there is no Linux headless fallback."""
    with (
        patch("tests.utils.modify_and_recalculate.is_wsl", return_value=False),
        patch("tests.utils.modify_and_recalculate.sys.platform", "linux"),
        pytest.raises(RuntimeError, match="Excel automation backend"),
    ):
        modify_and_recalculate_workbook(Path("in.xlsm"), Path("out.xlsm"), {})


def test_xlwings_app_launch_error_raises_recalculation_error() -> None:
    """Startup failures (e.g. COM Access Denied) wrap into ExcelRecalculationError."""

    class _FakeComError(Exception):
        pass

    def _fail_app(*_args: object, **_kwargs: object) -> object:
        raise _FakeComError("(-2147024891, 'Access is denied.', None, None)")

    fake_xlwings = SimpleNamespace(App=_fail_app)
    with (
        patch("tests.utils.modify_and_recalculate.is_wsl", return_value=False),
        patch("tests.utils.modify_and_recalculate.sys.platform", "win32"),
        patch("importlib.import_module", return_value=fake_xlwings),
        pytest.raises(ExcelRecalculationError, match="Access is denied"),
    ):
        modify_and_recalculate_workbook(Path("in.xlsx"), Path("out.xlsx"), {})
