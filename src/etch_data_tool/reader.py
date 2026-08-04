from __future__ import annotations
from datetime import date, datetime
from pathlib import Path
from typing import Any
import hashlib
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from .models import ImageInfo, SheetProfile

def file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()

def read_workbook(path: Path) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    """Read xlsx cells, formulas, merges and image metadata without changing input."""
    before = file_hash(path)
    sheets: list[dict[str, Any]] = []
    issues: list[dict[str, str]] = []
    try:
        formulas_wb = load_workbook(path, data_only=False, read_only=False)
        values_wb = load_workbook(path, data_only=True, read_only=False)
        for fws, vws in zip(formulas_wb.worksheets, values_wb.worksheets):
            matrix = [[cell.value for cell in row] for row in vws.iter_rows()]
            formula_cells = {cell.coordinate: cell.value for row in fws.iter_rows() for cell in row
                             if isinstance(cell.value, str) and cell.value.startswith("=")}
            hyperlinks: dict[str, dict[str, str | None]] = {}
            for row in fws.iter_rows():
                for cell in row:
                    if cell.hyperlink is None:
                        continue
                    hyperlinks[cell.coordinate] = {
                        "target": cell.hyperlink.target,
                        "location": cell.hyperlink.location,
                        "display": cell.hyperlink.display,
                    }
            images: list[ImageInfo] = []
            for image in getattr(vws, "_images", []):
                marker = getattr(getattr(image, "anchor", None), "_from", None)
                row = marker.row + 1 if marker else None
                column = marker.col + 1 if marker else None
                images.append(ImageInfo(
                    f"{get_column_letter(column)}{row}" if row and column else "unknown", row, column,
                    float(image.width), float(image.height), str(getattr(image, "format", "unknown"))))
            sheets.append({"name": vws.title, "matrix": matrix, "formulas": formula_cells,
                           "merged_ranges": [str(r) for r in vws.merged_cells.ranges],
                           "hyperlinks": hyperlinks, "images": images})
    except Exception as exc:
        issues.append({"type": "workbook_read_error", "message": str(exc), "file": path.name})
    if file_hash(path) != before:
        raise RuntimeError(f"Source workbook changed while reading: {path.name}")
    return sheets, issues

def profile_sheet(file_name: str, sheet: dict[str, Any]) -> SheetProfile:
    matrix = sheet["matrix"]
    max_row = len(matrix)
    max_col = max((len(row) for row in matrix), default=0)
    values = [value for row in matrix for value in row if value not in (None, "")]
    total = max(1, max_row * max_col)
    numeric = sum(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values)
    dates = sum(isinstance(v, (date, datetime)) for v in values)
    text = sum(isinstance(v, str) for v in values)
    headers = []
    for index, row in enumerate(matrix[:30], 1):
        nonempty = [v for v in row if v not in (None, "")]
        if len(nonempty) >= 2 and sum(isinstance(v, str) for v in nonempty) / len(nonempty) >= .65:
            headers.append(index)
    return SheetProfile(file_name, sheet["name"], max_row, max_col, len(values),
                        round(1 - len(values) / total, 4), round(numeric / max(1, len(values)), 4),
                        round(text / max(1, len(values)), 4), round(dates / max(1, len(values)), 4),
                        len(sheet["formulas"]), len(sheet["merged_ranges"]), len(sheet["images"]), headers[:5])
