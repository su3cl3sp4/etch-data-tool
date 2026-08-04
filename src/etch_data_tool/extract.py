from __future__ import annotations

from datetime import date, datetime
import re
import unicodedata
from typing import Any

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

from .config import load_yaml
from .models import Block, ExtractedField

UNIT = re.compile(r"(?:\(([^)]+)\)|\[([^]]+)\]|_([a-zA-Z簞弮]+))\s*$")
UNIT_TOKEN = (
    r"(?:nm|um|\u03bcm|mm|cm|ms|sec|s|min|h|sccm|slm|mTorr|Torr|Pa|kPa|"
    r"W|kW|mV|V|mA|A|\u00b0C|C|degree|deg|\u00b0|%|rpm)"
)
SAFE_UNIT = re.compile(
    rf"(?:\(({UNIT_TOKEN})\)|\[({UNIT_TOKEN})\]|_({UNIT_TOKEN}))\s*$",
    re.IGNORECASE,
)
NUMBER_TEXT = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
IDENTIFIER_NAME = re.compile(
    r"(?:^|[\s_\-/])(id|no|number|index|lot|wafer|sample|run|step)(?:$|[\s_\-/])|"
    r"編號|序號|號碼|批號|晶圓|樣品",
    re.IGNORECASE,
)
NOTE_NAME = re.compile(
    r"instruction|procedure|description|detail|operation|comment|note|remark|"
    r"expected result|expected observation|說明|操作|內容|條件|備註|目的|結論|預期",
    re.IGNORECASE,
)


def _clean(name: Any) -> tuple[str, str | None]:
    text = unicodedata.normalize("NFKC", str(name)).strip().replace("\n", " ")
    match = SAFE_UNIT.search(text)
    unit = next((group for group in match.groups() if group), None) if match else None
    if match:
        text = text[: match.start()].strip(" _-")
    return re.sub(r"[\s/_-]+", " ", text).strip(), unit


def _dictionary(config_dir=None) -> dict[str, dict[str, Any]]:
    return load_yaml("field_dictionary.yaml", config_dir).get("fields", {})


def _mapping(name: str, config_dir=None) -> str:
    dictionary = _dictionary(config_dir)
    key = re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", name.lower())
    for standard, spec in dictionary.items():
        candidates = [standard, *spec.get("aliases", [])]
        normalized_candidates = {
            re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", str(candidate).lower())
            for candidate in candidates
        }
        if key in normalized_candidates:
            return standard
    return name.lower().replace(" ", "_")


def normalize_field_name(name: Any, config_dir=None) -> tuple[str, str | None]:
    """Return a configuration-driven field name and an optional unit from its label."""
    cleaned, unit = _clean(name)
    return _mapping(cleaned, config_dir), unit


def _is_configured_field(name: str, config_dir=None) -> bool:
    return _mapping(name, config_dir) in _dictionary(config_dir)


def _is_number_like(value: Any) -> bool:
    if isinstance(value, bool) or value in (None, "", "N/A", "-"):
        return False
    if isinstance(value, (int, float)):
        return True
    return bool(NUMBER_TEXT.fullmatch(str(value).strip().replace(",", "")))


def _dtype(value: Any) -> str:
    if value in (None, "", "N/A", "-"):
        return "missing"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return "number"
    if isinstance(value, (date, datetime)):
        return "date"
    if _is_number_like(value):
        return "number_text"
    return "text"


def _nonempty(values: list[Any]) -> list[Any]:
    return [value for value in values if value not in (None, "")]


def _row_profile(row: list[Any]) -> tuple[int, float, float]:
    values = _nonempty(row)
    if not values:
        return 0, 0.0, 0.0
    numeric_ratio = sum(_is_number_like(value) for value in values) / len(values)
    text_ratio = sum(isinstance(value, str) and not _is_number_like(value) for value in values) / len(values)
    return len(values), text_ratio, numeric_ratio


def _looks_like_key_value(matrix: list[list[Any]], config_dir=None) -> bool:
    width = max((len(row) for row in matrix), default=0)
    pairs = [row for row in matrix if len(row) >= 2 and row[0] not in (None, "")]
    if width != 2 or len(pairs) < 2:
        return False
    first_two_are_headers = len(matrix[0]) >= 2 and all(
        _is_configured_field(_clean(value)[0], config_dir) for value in matrix[0][:2]
    )
    if first_two_are_headers:
        return False
    left_text_ratio = sum(isinstance(row[0], str) for row in pairs) / len(pairs)
    configured_ratio = sum(
        _is_configured_field(_clean(row[0])[0], config_dir) for row in pairs
    ) / len(pairs)
    right_numeric_ratio = sum(_is_number_like(row[1]) for row in pairs) / len(pairs)
    return left_text_ratio >= 0.75 and (configured_ratio >= 0.25 or right_numeric_ratio >= 0.4)


def _header_depth(matrix: list[list[Any]]) -> int:
    """Return zero, one or two header rows without treating the first data row as a header."""
    if len(matrix) < 2:
        return 0
    nonempty, text_ratio, numeric_ratio = _row_profile(matrix[0])
    if nonempty < 2 or text_ratio < 0.55 or numeric_ratio > 0.4:
        return 0
    depth = 1
    if len(matrix) >= 3:
        second_nonempty, second_text, second_numeric = _row_profile(matrix[1])
        _, _, third_numeric = _row_profile(matrix[2])
        if (
            second_nonempty >= 2
            and second_text >= 0.75
            and second_numeric <= 0.25
            and third_numeric >= second_numeric + 0.25
        ):
            depth = 2
    return depth


def _data_start(matrix: list[list[Any]], config_dir=None) -> int:
    """Skip synthetic markers or a small title preamble before a recognizable table header."""
    for index, row in enumerate(matrix[:10]):
        if any("SYNTHETIC TEST DATA" in str(value) for value in row if value not in (None, "")):
            return index + 1
    for index, row in enumerate(matrix[:5]):
        nonempty, text_ratio, _ = _row_profile(row)
        if nonempty < 2 or text_ratio < 0.6:
            continue
        configured = sum(
            _is_configured_field(_clean(value)[0], config_dir)
            for value in row
            if value not in (None, "")
        )
        next_numeric = _row_profile(matrix[index + 1])[2] if index + 1 < len(matrix) else 0.0
        if configured >= 2 or next_numeric >= 0.2:
            return index
    return 0


def _filled_merged_matrix(
    block: Block, matrix: list[list[Any]], row_offset: int
) -> tuple[list[list[Any]], dict[tuple[int, int], str]]:
    """Fill merged ranges for logical row context while retaining each value's real origin."""
    width = max((len(row) for row in matrix), default=0)
    filled = [list(row) + [None] * (width - len(row)) for row in matrix]
    origins: dict[tuple[int, int], str] = {}
    for merged_range in block.merged_ranges:
        min_col, min_row, max_col, max_row = range_boundaries(merged_range)
        top_row = min_row - block.start_row - row_offset
        top_col = min_col - block.start_column
        if not (0 <= top_row < len(filled) and 0 <= top_col < width):
            continue
        value = filled[top_row][top_col]
        origin = f"{get_column_letter(min_col)}{min_row}"
        for absolute_row in range(min_row, max_row + 1):
            relative_row = absolute_row - block.start_row - row_offset
            if not 0 <= relative_row < len(filled):
                continue
            for absolute_col in range(min_col, max_col + 1):
                relative_col = absolute_col - block.start_column
                if 0 <= relative_col < width:
                    filled[relative_row][relative_col] = value
                    origins[(relative_row, relative_col)] = origin
    return filled, origins


def _column_role(
    raw_name: str,
    normalized_name: str,
    values: list[Any],
    config_dir=None,
) -> str:
    """Classify columns as dimensions, measurements or notes without changing their data."""
    dictionary = _dictionary(config_dir)
    expected_type = dictionary.get(normalized_name, {}).get("expected_type")
    if expected_type == "number":
        return "measure"
    if NOTE_NAME.search(raw_name):
        return "note"
    if raw_name.startswith("unnamed_column_") or IDENTIFIER_NAME.search(raw_name):
        return "dimension"
    populated = _nonempty(values)
    if not populated:
        return "unknown"
    numeric_ratio = sum(_is_number_like(value) for value in populated) / len(populated)
    if numeric_ratio >= 0.6:
        return "measure"
    text_values = [str(value) for value in populated if isinstance(value, str)]
    if text_values and sum(len(value) for value in text_values) / len(text_values) >= 40:
        return "note"
    return "dimension"


def extract_fields(block: Block, config_dir=None) -> list[ExtractedField]:
    """Extract traceable fields while separating categorical hierarchy from measurements."""
    matrix = block.matrix
    row_offset = _data_start(matrix, config_dir) if matrix else 0
    matrix = matrix[row_offset:]
    if not matrix:
        return []

    matrix, merged_origins = _filled_merged_matrix(block, matrix, row_offset)
    records: list[ExtractedField] = []

    def add(
        raw_name: Any,
        value: Any,
        row: int,
        column: int,
        rule: str,
        role: str,
        confidence: float = 0.82,
    ) -> None:
        name, unit = _clean(raw_name)
        normalized = _mapping(name, config_dir)
        absolute_row = block.start_row + row + row_offset
        absolute_column = block.start_column + column
        coordinate = f"{get_column_letter(absolute_column)}{absolute_row}"
        origin = merged_origins.get((row, column), coordinate)
        records.append(
            ExtractedField(
                str(raw_name),
                normalized,
                value,
                None if value in ("N/A", "-") else value,
                unit,
                unit,
                _dtype(value),
                role,
                block.file_name,
                block.sheet_name,
                block.block_id,
                coordinate,
                origin,
                absolute_row,
                rule,
                confidence,
                "review"
                if normalized == name.lower().replace(" ", "_") or value in ("N/A", "-")
                else "suggested",
            )
        )

    if _looks_like_key_value(matrix, config_dir):
        for row_index, row in enumerate(matrix):
            if len(row) < 2 or row[0] in (None, ""):
                continue
            name, _ = _clean(row[0])
            normalized = _mapping(name, config_dir)
            role = _column_role(name, normalized, [row[1]], config_dir)
            add(row[0], row[1], row_index, 1, "key_value", role)
        return records

    header_depth = _header_depth(matrix)
    width = max((len(row) for row in matrix), default=0)
    body = matrix[header_depth:]
    headers: list[Any] = []
    for column in range(width):
        labels = [
            matrix[row][column]
            for row in range(header_depth)
            if column < len(matrix[row]) and matrix[row][column] not in (None, "")
        ]
        headers.append(labels[-1] if labels else f"unnamed_column_{column + 1}")

    roles: list[str] = []
    for column, header in enumerate(headers):
        name, _ = _clean(header)
        normalized = _mapping(name, config_dir)
        values = [row[column] if column < len(row) else None for row in body]
        roles.append(_column_role(name, normalized, values, config_dir))

    has_dimensions = "dimension" in roles
    has_measures = "measure" in roles
    if header_depth == 2:
        rule = "multi_level_header"
    elif has_dimensions and has_measures:
        rule = "hierarchical_table"
    else:
        rule = "header_row"
    first_header = [str(value).lower() for value in matrix[0] if value not in (None, "")]
    if any("before" in value for value in first_header) and any("after" in value for value in first_header):
        rule = "before_after"

    for relative_row, row in enumerate(body, header_depth):
        for column, header in enumerate(headers):
            value = row[column] if column < len(row) else None
            add(header, value, relative_row, column, rule, roles[column])
    return records
