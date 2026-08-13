from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import json
import re
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

from .database import connect_database
from .reader import file_hash


@dataclass
class SourceWindow:
    """A compact Excel-oriented view around one or more matched source cells."""

    frame: pd.DataFrame
    focus_cells: set[str]
    note: str = ""


@dataclass
class SourceSyncState:
    """Describe whether the live workbook still matches the imported immutable version."""

    status: str
    message: str


def source_sync_state(source_path: Path, imported_sha256: str) -> SourceSyncState:
    """Compare a live source workbook with its imported hash without changing either."""
    if not source_path.exists():
        return SourceSyncState(
            "missing",
            "找不到原始 Excel；以下仍顯示資料庫中已匯入的快照。",
        )
    try:
        current_sha256 = file_hash(source_path)
    except OSError as exc:
        return SourceSyncState(
            "unavailable",
            f"目前無法檢查原始 Excel：{exc}。以下顯示資料庫快照。",
        )
    if current_sha256 != imported_sha256:
        return SourceSyncState(
            "changed",
            "原始 Excel 已在匯入後變更。以下預覽仍固定顯示資料庫版本；"
            "請重新匯入後再核對或開啟定位。",
        )
    return SourceSyncState("synchronized", "原始 Excel 與目前資料庫版本一致。")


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


def _compact_axis(
    start: int,
    end: int,
    focus: list[int],
    maximum: int,
    radius: int,
) -> list[int | str]:
    """Keep headers and neighborhoods around all matches, inserting visual gaps."""
    if end < start:
        return []
    if end - start + 1 <= maximum:
        return list(range(start, end + 1))
    chosen: list[int] = []
    candidates = [
        *range(start, min(end + 1, start + 4)),
        *(
            number
            for center in sorted(set(focus))
            for number in range(max(start, center - radius), min(end, center + radius) + 1)
        ),
    ]
    if not focus:
        candidates.extend(range(start, min(end + 1, start + maximum)))
    for number in candidates:
        if number not in chosen:
            chosen.append(number)
        if len(chosen) >= maximum:
            break
    ordered = sorted(chosen)
    compact: list[int | str] = []
    gap_number = 0
    for number in ordered:
        if compact and isinstance(compact[-1], int) and number > compact[-1] + 1:
            gap_number += 1
            compact.append(f"…{gap_number}")
        compact.append(number)
    if ordered and ordered[-1] < end:
        gap_number += 1
        compact.append(f"…{gap_number}")
    return compact


def database_sheet_window(
    database: Path,
    relative_path: str,
    version_number: int,
    sheet_name: str,
    focus_cells: list[str],
    maximum_rows: int = 60,
    maximum_columns: int = 24,
) -> SourceWindow:
    """Rebuild a worksheet-oriented preview only from the immutable imported snapshot."""
    sql = """
    SELECT sh.snapshot_json,db.start_row,db.end_row,db.start_column,db.end_column,db.data_json
    FROM sheets sh
    LEFT JOIN detected_blocks db ON db.sheet_id=sh.id
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    WHERE sf.relative_path=? AND wv.version_number=? AND sh.sheet_name=?
    ORDER BY COALESCE(db.start_row,1),COALESCE(db.start_column,1)
    """
    with connect_database(database, readonly=True) as connection:
        blocks = connection.execute(
            sql, (relative_path, version_number, sheet_name)
        ).fetchall()
    if not blocks:
        raise KeyError(f"資料庫中找不到工作表快照：{relative_path} / {sheet_name}")

    cells: dict[tuple[int, int], Any] = {}
    snapshot_matrix: list[list[Any]] | None = None
    snapshot = json.loads(blocks[0][0] or "null")
    if isinstance(snapshot, list):
        snapshot_matrix = [row if isinstance(row, list) else [row] for row in snapshot]
        min_row = 1
        max_row = max(1, len(snapshot_matrix))
        min_column = 1
        max_column = max(
            1,
            max((len(row) for row in snapshot_matrix), default=0),
        )
    else:
        legacy_blocks = [block for block in blocks if block[1] is not None]
        if not legacy_blocks:
            raise KeyError(f"資料庫中找不到工作表快照：{relative_path} / {sheet_name}")
        min_row = min(int(block[1]) for block in legacy_blocks)
        max_row = max(int(block[2]) for block in legacy_blocks)
        min_column = min(int(block[3]) for block in legacy_blocks)
        max_column = max(int(block[4]) for block in legacy_blocks)
        for _snapshot, start_row, _end_row, start_column, _end_column, data_json in legacy_blocks:
            matrix = json.loads(data_json or "[]")
            if isinstance(matrix, dict):
                matrix = matrix.get("matrix", [])
            for row_offset, row in enumerate(matrix):
                for column_offset, value in enumerate(row):
                    cells[(int(start_row) + row_offset, int(start_column) + column_offset)] = value

    parsed_focus = [
        coordinate_to_tuple(str(coordinate))
        for coordinate in focus_cells
        if re.fullmatch(r"[A-Z]+\d+", str(coordinate))
    ]
    focus_rows = [row for row, _ in parsed_focus]
    focus_columns = [column for _, column in parsed_focus]
    rows = _compact_axis(min_row, max_row, focus_rows, maximum_rows, radius=4)
    columns = _compact_axis(
        min_column, max_column, focus_columns, maximum_columns, radius=4
    )
    data: list[list[Any]] = []
    for axis_row in rows:
        if not isinstance(axis_row, int):
            data.append(["" if isinstance(column, int) else "…" for column in columns])
            continue
        output_row: list[Any] = []
        for column in columns:
            if not isinstance(column, int):
                output_row.append("…")
            elif snapshot_matrix is not None:
                row_index = axis_row - 1
                column_index = column - 1
                output_row.append(
                    snapshot_matrix[row_index][column_index]
                    if 0 <= row_index < len(snapshot_matrix)
                    and 0 <= column_index < len(snapshot_matrix[row_index])
                    else ""
                )
            else:
                output_row.append(cells.get((axis_row, column), ""))
        data.append(output_row)
    frame = pd.DataFrame(
        data,
        index=rows,
        columns=[
            get_column_letter(column) if isinstance(column, int) else str(column)
            for column in columns
        ],
    )
    frame.index.name = "Excel 列"
    return SourceWindow(
        frame=frame,
        focus_cells=set(focus_cells),
        note=(
            f"顯示資料庫版本 {version_number} 的匯入快照；不會讀取尚未重新匯入的"
            " Excel 變更。黃色是搜尋命中的儲存格。"
        ),
    )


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
