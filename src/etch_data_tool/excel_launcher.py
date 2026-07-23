from __future__ import annotations

from pathlib import Path
import base64
import os
import subprocess


def _powershell_literal(value: str) -> str:
    """Escape a string for a single-quoted PowerShell literal."""
    return value.replace("'", "''")


def open_excel_at_cell(source_path: Path, sheet_name: str, cell_coordinate: str) -> None:
    """Open desktop Excel on the Streamlit host and select one source cell."""
    if os.name != "nt":
        raise OSError("直接定位目前只支援執行介面主機上的 Windows Excel。")
    resolved = source_path.resolve()
    if not resolved.exists():
        raise FileNotFoundError(resolved)
    if resolved.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
        raise ValueError("直接定位只支援 Excel 活頁簿。")
    path_literal = _powershell_literal(str(resolved))
    sheet_literal = _powershell_literal(sheet_name)
    cell_literal = _powershell_literal(cell_coordinate)
    script = f"""
$ErrorActionPreference = 'Stop'
$path = '{path_literal}'
$sheetName = '{sheet_literal}'
$cell = '{cell_literal}'
try {{
    $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
}} catch {{
    $excel = New-Object -ComObject Excel.Application
}}
$excel.Visible = $true
$workbook = $null
foreach ($candidate in $excel.Workbooks) {{
    if ($candidate.FullName -eq $path) {{
        $workbook = $candidate
        break
    }}
}}
if ($null -eq $workbook) {{
    $workbook = $excel.Workbooks.Open($path)
}}
$worksheet = $workbook.Worksheets.Item($sheetName)
$worksheet.Activate()
$excel.Goto($worksheet.Range($cell), $true)
"""
    encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    subprocess.Popen(  # noqa: S603
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-EncodedCommand",
            encoded,
        ],
        creationflags=creation_flags,
    )
