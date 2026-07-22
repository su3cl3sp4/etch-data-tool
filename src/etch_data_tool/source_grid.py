from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries


@dataclass
class SourceWindow:
    """A compact Excel-oriented view around one or more matched source cells."""

    frame: pd.DataFrame
    focus_cells: set[str]
    note: str = ""


def _selected_rows(block_start: int, block_end: int, source_row: int) -> list[int | str]:
    local_start = max(block_start, source_row - 2)
    local_end = min(block_end, source_row + 2)
    rows: list[int | str] = list(range(local_start, local_end + 1))
    if block_start < local_start:
        rows = [block_start, "…", *rows]
    return rows


def _selected_columns(
    block_start: int,
    block_end: int,
    focus_columns: list[int],
    maximum: int = 14,
) -> list[int | str]:
    if block_end - block_start + 1 <= maximum:
        return list(range(block_start, block_end + 1))
    focus = focus_columns or [block_start]
    local_start = max(block_start, min(focus) - 3)
    local_end = min(block_end, max(focus) + 3)
    leading = list(range(block_start, min(block_start + 3, block_end + 1)))
    local = list(range(local_start, local_end + 1))
    combined: list[int | str] = []
    for column in [*leading, *local]:
        if column not in combined:
            if combined and isinstance(combined[-1], int) and column > combined[-1] + 1:
                combined.append("…")
            combined.append(column)
    return combined


def source_window(
    source_path: Path,
    sheet_name: str,
    source_row: int,
    focus_cells: list[str],
    block_start_row: int,
    block_end_row: int,
    block_start_column: int,
    block_end_column: int,
) -> SourceWindow:
    """Read a small source window without modifying the workbook or changing orientation."""
    if source_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("目前原始網格預覽支援 .xlsx 與 .xlsm")
    if not source_path.exists():
        raise FileNotFoundError(source_path)

    values_workbook = load_workbook(source_path, data_only=True, read_only=False)
    formulas_workbook = load_workbook(source_path, data_only=False, read_only=False)
    try:
        if sheet_name not in values_workbook.sheetnames:
            raise KeyError(f"找不到工作表：{sheet_name}")
        values_sheet = values_workbook[sheet_name]
        formulas_sheet = formulas_workbook[sheet_name]

        merge_origins: dict[tuple[int, int], tuple[int, int]] = {}
        for merged_range in values_sheet.merged_cells.ranges:
            min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
            for merged_row in range(min_row, max_row + 1):
                for merged_column in range(min_col, max_col + 1):
                    merge_origins[(merged_row, merged_column)] = (min_row, min_col)

        parsed_focus = []
        for coordinate in focus_cells:
            if re.fullmatch(r"[A-Z]+\d+", str(coordinate)):
                parsed_focus.append(coordinate_to_tuple(str(coordinate)))
        focus_columns = [column for _, column in parsed_focus]
        rows = _selected_rows(block_start_row, block_end_row, source_row)
        columns = _selected_columns(block_start_column, block_end_column, focus_columns)

        column_labels = [
            get_column_letter(column) if isinstance(column, int) else str(column)
            for column in columns
        ]
        data: list[list[Any]] = []
        row_labels: list[int | str] = []
        for display_row in rows:
            row_labels.append(display_row)
            if not isinstance(display_row, int):
                data.append(["" for _ in columns])
                continue
            output_row: list[Any] = []
            for display_column in columns:
                if not isinstance(display_column, int):
                    output_row.append("…")
                    continue
                origin_row, origin_column = merge_origins.get(
                    (display_row, display_column), (display_row, display_column)
                )
                value = values_sheet.cell(origin_row, origin_column).value
                if value is None:
                    value = formulas_sheet.cell(origin_row, origin_column).value
                output_row.append(value)
            data.append(output_row)
        frame = pd.DataFrame(data, index=row_labels, columns=column_labels)
        frame.index.name = "Excel 列"
        note = "合併儲存格的分類文字會在預覽中重複顯示，方便辨識每列脈絡；原始檔未修改。"
        return SourceWindow(frame=frame, focus_cells=set(focus_cells), note=note)
    finally:
        values_workbook.close()
        formulas_workbook.close()


def style_source_window(window: SourceWindow) -> pd.io.formats.style.Styler:
    """Highlight only exact matches while keeping an Excel-like row/column grid."""
    def highlight(data: pd.DataFrame) -> pd.DataFrame:
        styles = pd.DataFrame("", index=data.index, columns=data.columns)
        for row in data.index:
            if not str(row).isdigit():
                continue
            row_number = int(row)
            for column in data.columns:
                coordinate = f"{column}{row_number}"
                if coordinate in window.focus_cells:
                    styles.loc[row, column] = "background-color: #fff2a8; font-weight: 700"
        return styles

    display_frame = window.frame.map(lambda value: "" if value is None else str(value))
    display_frame.index = display_frame.index.map(str)
    return display_frame.style.apply(highlight, axis=None)
