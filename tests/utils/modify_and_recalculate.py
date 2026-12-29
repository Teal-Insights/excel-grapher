"""Excel modification and recalculation utilities.

Supports Windows Excel automation only (xlwings on Windows/macOS, PowerShell/COM
from WSL). LibreOffice is not used: its results diverge from Excel.
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path
from textwrap import dedent

from tests.utils._helpers import is_wsl, parse_cell_ref


class ExcelRecalculationError(Exception):
    """Raised when Excel recalculation fails."""

    pass


def _modify_and_recalculate_with_powershell(
    input_path: Path,
    output_path: Path,
    cell_modifications: dict[str, float],
) -> None:
    """Use Windows Excel via PowerShell/COM from WSL.

    Args:
        input_path: Path to the source Excel workbook.
        output_path: Path to save the modified workbook.
        cell_modifications: Dict mapping cell references to new values.

    Raises:
        ExcelRecalculationError: If PowerShell execution fails.
    """
    from tests.utils._helpers import wsl_path_to_windows_unc

    # Convert WSL paths to Windows UNC paths
    input_unc = wsl_path_to_windows_unc(input_path)
    output_unc = wsl_path_to_windows_unc(output_path)

    # Build cell modification PowerShell statements
    modifications = []
    for cell_ref, value in cell_modifications.items():
        sheet_name, cell_address = parse_cell_ref(cell_ref)
        # Escape single quotes in sheet names
        sheet_name_escaped = sheet_name.replace("'", "''")
        modifications.append(
            f'$wb.Worksheets.Item("{sheet_name_escaped}").Range("{cell_address}").Value2 = {value}'
        )

    modifications_script = "\n".join(modifications)

    script = dedent(f"""\
        $ErrorActionPreference = "Stop"
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        try {{
            $wb = $excel.Workbooks.Open("{input_unc}")

            # Modify cells
            {modifications_script}

            # Recalculate
            $wb.RefreshAll()
            foreach($ws in $wb.Worksheets) {{ $ws.Calculate() }}
            $excel.CalculateUntilAsyncQueriesDone()

            # Save as new file
            $wb.SaveAs("{output_unc}")
            $wb.Close($false)
        }} finally {{
            $excel.Quit()
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
        }}
    """)

    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-Command", script],
        capture_output=True,
        text=True,
        timeout=120,
    )

    if result.returncode != 0:
        raise ExcelRecalculationError(
            f"PowerShell Excel recalculation failed:\n"
            f"stdout: {result.stdout}\n"
            f"stderr: {result.stderr}"
        )


def _modify_and_recalculate_with_xlwings(
    input_path: Path,
    output_path: Path,
    cell_modifications: dict[str, float],
) -> None:
    """Use xlwings for Windows/macOS Excel automation.

    Args:
        input_path: Path to the source Excel workbook.
        output_path: Path to save the modified workbook.
        cell_modifications: Dict mapping cell references to new values.

    Raises:
        ImportError: If xlwings is not installed.
        ExcelRecalculationError: If Excel automation fails.
    """
    import importlib
    from typing import Any, cast

    try:
        xw = importlib.import_module("xlwings")
        xw_any = cast(Any, xw)
    except ImportError as e:
        raise ImportError(
            "xlwings is required for Excel automation on Windows/macOS. "
            "Install with: pip install xlwings"
        ) from e

    app: Any = None
    try:
        app = xw_any.App(visible=False, add_book=False)
        wb = app.books.open(str(input_path))

        for cell_ref, value in cell_modifications.items():
            sheet_name, cell_address = parse_cell_ref(cell_ref)
            sheet = wb.sheets[sheet_name]
            sheet.range(cell_address).value = value

        # Recalculate (Workbook COM object has no Calculate; use Application)
        wb.app.api.CalculateFull()

        # Save to output path
        wb.save(str(output_path))
        wb.close()
    except Exception as e:
        raise ExcelRecalculationError(f"xlwings Excel recalculation failed: {e}") from e
    finally:
        if app is not None:
            app.quit()


def modify_and_recalculate_workbook(
    input_path: Path,
    output_path: Path,
    cell_modifications: dict[str, float],
) -> None:
    """Modify cell values in an Excel workbook and recalculate all formulas.

    Auto-selects the appropriate backend based on the platform:
    - WSL: PowerShell/COM to Windows Excel
    - Windows/macOS: xlwings

    Args:
        input_path: Path to the source Excel workbook.
        output_path: Path to save the modified and recalculated workbook.
        cell_modifications: Dict mapping cell references to new values.
            Keys should be in format "'Sheet Name'!$A$1" or "Sheet!A1".
            Values should be numeric.

    Raises:
        ExcelRecalculationError: If recalculation fails.
        RuntimeError: If no suitable Excel automation backend is available.

    Example:
        >>> modify_and_recalculate_workbook(
        ...     input_path=Path("input.xlsx"),
        ...     output_path=Path("output.xlsx"),
        ...     cell_modifications={"'Data'!$A$1": 123.45, "Sheet1!B2": 67.89},
        ... )
    """
    if is_wsl():
        _modify_and_recalculate_with_powershell(input_path, output_path, cell_modifications)
    elif sys.platform in ("win32", "darwin"):
        _modify_and_recalculate_with_xlwings(input_path, output_path, cell_modifications)
    else:
        raise RuntimeError(
            "No Excel automation backend available (need Windows/macOS with xlwings, "
            "or WSL with Excel via PowerShell/COM)."
        )
