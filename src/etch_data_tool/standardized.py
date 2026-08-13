from __future__ import annotations

from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
import re
from typing import Any

from openpyxl.utils import get_column_letter

from .extract import normalize_field_name
from .config import load_yaml
from .cross_file import (
    find_recipe_code_cells,
    normalize_recipe_code,
    split_recipe_codes,
)


REQUIRED_SHEETS = {"main", "tool model", "tool rcp", "data"}
MAIN_IDENTITY_FIELDS = {
    "experiment_id",
    "lot_id",
    "wafer_id",
    "part_id",
    "node",
    "stage",
    "layer",
    "operation_no",
    "tool_model",
    "tool_id",
    "chamber",
}
CONTEXT_LABELS = {
    "trm",
    "trm rcp",
    "note",
    "site",
    "dist",
    "pov",
    "image no",
    "image number",
}
PLACEHOLDER_VALUES = {
    "link",
    "async(link)",
    "yyyy/mm/dd hh:mm:ss",
    "yyyy-mm-dd hh:mm:ss",
}
NUMBER = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
UNIT_AT_END = re.compile(r"(?:\s|^)(mTorr|Torr|Pa|sccm|kW|W|ms|sec|s|nm|um|μm|°C|C|V|%)\s*$", re.I)
STRICT_RANGE = re.compile(
    r"^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*"
    r"(?:~|to)\s*"
    r"([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*"
    r"(?:[([]?\s*(mTorr|Torr|Pa|sccm|kW|W|ms|sec|s|nm|um|μm|°C|C|V|%)\s*[)\]]?)?\s*$",
    re.IGNORECASE,
)


def _key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().lower())


def _sheet_map(sheets: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    return {str(sheet["name"]).strip().lower(): sheet for sheet in sheets}


def is_standardized_workbook(sheets: list[dict[str, Any]]) -> bool:
    """Return whether the workbook contains the expected standardized worksheet set."""
    mapped = _sheet_map(sheets)
    if not REQUIRED_SHEETS <= set(mapped):
        return False
    main_headers = {_key(value) for value in (mapped["main"]["matrix"][:1] or [[]])[0]}
    recipe_matrix = mapped["tool rcp"]["matrix"]
    recipe_headers = {_key(value) for value in (recipe_matrix[1] if len(recipe_matrix) > 1 else [])}
    has_step = any(value.startswith("step") for value in recipe_headers)
    has_pressure = any(value.startswith("press") for value in recipe_headers)
    return {"rcpcode", "toolmodel"} <= main_headers and has_step and has_pressure


def _cell(matrix: list[list[Any]], row: int, column: int) -> Any:
    if row < 1 or column < 1 or row > len(matrix):
        return None
    values = matrix[row - 1]
    return values[column - 1] if column <= len(values) else None


def _coordinate(row: int, column: int) -> str:
    return f"{get_column_letter(column)}{row}"


def _serialize(value: Any) -> Any:
    return value.isoformat() if isinstance(value, (date, datetime)) else value


def _usable(value: Any) -> Any:
    serialized = _serialize(value)
    if isinstance(serialized, str) and serialized.strip().lower() in PLACEHOLDER_VALUES:
        return None
    return serialized


def _number(value: Any) -> float | None:
    if isinstance(value, bool) or value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    return float(text) if NUMBER.fullmatch(text) else None


def _expects_number(normalized_name: str, config_dir: Path | None) -> bool:
    dictionary = load_yaml("field_dictionary.yaml", config_dir).get("fields", {})
    return dictionary.get(normalized_name, {}).get("expected_type") == "number"


def _range(value: Any) -> tuple[float | None, float | None, str | None]:
    """Parse an explicit two-ended capability range without guessing one-sided rules."""
    if value in (None, ""):
        return None, None, None
    text = str(value).strip().replace(",", "")
    normalized_text = re.sub(
        r"(?<=\d)\s*[-\u2013\u2014]\s*(?=\d)", "~", text
    ).replace("\uFF5E", "~")
    match = STRICT_RANGE.fullmatch(normalized_text)
    if match is None:
        unit_match = UNIT_AT_END.search(text)
        return None, None, unit_match.group(1) if unit_match else None
    lower, upper = float(match.group(1)), float(match.group(2))
    return min(lower, upper), max(lower, upper), match.group(3)


def _header_index(headers: list[Any]) -> dict[str, int]:
    aliases = {
        "node": {"node"},
        "experiment_id": {
            "experimentid", "runid", "doeid", "testid", "trackingkey",
            "experimentno", "experimentnumber", "實驗編號", "實驗代碼",
        },
        "lot_id": {"lot", "lotid"},
        "wafer_id": {"wafer", "waferid"},
        "part_id": {"part", "partid"},
        "stage": {"stage"},
        "layer": {"layer"},
        "operation_no": {"openo", "operationno", "operationnumber", "operno"},
        "tv": {"tv", "tvno", "tvnumber"},
        "recipe_code": {
            "rcp", "recipe", "rcpcode", "recipecode", "rcpid", "recipeid",
            "recipename", "配方", "配方代碼", "配方編號",
        },
        "recipe_purpose": {"purposeofrcp", "recipepurpose", "purpose"},
        "por_start": {"porstart"},
        "por_end": {"porend"},
        "tool_brand": {"toolbrand", "vendor", "toolvendor"},
        "tool_model": {"toolmodel", "model"},
        "tool_version": {"toolversion", "modelversion", "generation", "toolgeneration"},
        "process_start_time": {"processstarttime", "starttime"},
        "process_end_time": {"processendtime", "endtime"},
        "tool_id": {"toolid", "tool"},
        "chamber": {"chamber", "chamberid"},
    }
    keyed = {_key(header): index for index, header in enumerate(headers, 1)}
    result: dict[str, int] = {}
    for standard, candidates in aliases.items():
        match = next((keyed[candidate] for candidate in candidates if candidate in keyed), None)
        if match is not None:
            result[standard] = match
    return result


def _main_header_row(
    sheet: dict[str, Any],
    *,
    workbook_name: str | None = None,
) -> int | None:
    """Find a conservative Main-index header within the first twenty rows."""
    sheet_is_main = _key(sheet.get("name")) == "main"
    workbook_is_main = _key(Path(workbook_name or "").stem) in {
        "main",
        "mainindex",
        "recipeindex",
        "experimentindex",
    }
    for row_number, headers in enumerate(sheet.get("matrix", [])[:20], 1):
        indexes = _header_index(headers)
        if "recipe_code" not in indexes:
            continue
        # A generic experiment table often contains only Experiment ID and
        # Recipe Name.  Treating that as the Main directory would duplicate
        # ordinary rows as directory entries.  A sheet/file explicitly named
        # Main may use that compact shape; all other names need both a record
        # identity and an additional process/tool context column.
        identity_fields = MAIN_IDENTITY_FIELDS.intersection(indexes)
        context_fields = identity_fields - {"experiment_id"}
        if sheet_is_main or workbook_is_main:
            return row_number
        if "experiment_id" in indexes and context_fields:
            return row_number
    return None


def find_main_index_sheet(
    sheets: list[dict[str, Any]],
    *,
    workbook_name: str | None = None,
) -> tuple[dict[str, Any], int] | None:
    """Return a Main-like sheet even when detail data lives in other workbooks."""
    candidates: list[tuple[int, int, dict[str, Any]]] = []
    for sheet in sheets:
        header_row = _main_header_row(sheet, workbook_name=workbook_name)
        if header_row is None:
            continue
        name_priority = 0 if _key(sheet.get("name")) == "main" else 1
        candidates.append((name_priority, header_row, sheet))
    if not candidates:
        return None
    _priority, header_row, sheet = min(candidates, key=lambda item: (item[0], item[1]))
    return sheet, header_row


def _main_runs(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    header_row: int = 1,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    matrix = sheet["matrix"]
    if not matrix or header_row < 1 or header_row > len(matrix):
        return [], []
    headers = matrix[header_row - 1]
    indexes = _header_index(headers)
    runs: list[dict[str, Any]] = []
    issues: list[dict[str, Any]] = []
    for row_number, row in enumerate(matrix[header_row:], header_row + 1):
        if not any(value not in (None, "") for value in row):
            continue
        values = {
            name: _usable(_cell(matrix, row_number, column))
            for name, column in indexes.items()
        }
        external = values.get("experiment_id")
        metadata = {
            str(header): _serialize(_cell(matrix, row_number, column))
            for column, header in enumerate(headers, 1)
            if header not in (None, "")
        }
        explicit_recipe_codes = split_recipe_codes(values.get("recipe_code"))
        recipe_codes: list[str | None] = (
            list(explicit_recipe_codes) if explicit_recipe_codes else [None]
        )
        for code_index, recipe_code in enumerate(recipe_codes, 1):
            item_values = dict(values)
            item_values["recipe_code"] = recipe_code
            run_key = (
                f"{relative_path}|{external or 'generated'}|main|row:{row_number}"
                f"|recipe:{code_index}:{normalize_recipe_code(recipe_code)}"
            )
            runs.append(
                {
                    "file_name": file_name,
                    "relative_path": relative_path,
                    "run_key": run_key,
                    "external_run_id": external,
                    "source_sheet": sheet["name"],
                    "source_row": row_number,
                    "source_cell": f"A{row_number}",
                    **item_values,
                    "metadata": metadata,
                }
            )
    if runs and "experiment_id" not in indexes:
        issues.append(
            {
                "type": "standardized_missing_run_id",
                "file": file_name,
                "sheet": sheet["name"],
                "message": "main 缺少 Experiment ID / Run ID；已建立可追溯的暫時 run key。",
                "severity": "warning",
            }
        )
    external_ids = list(
        {
            (str(item["external_run_id"]), int(item["source_row"]))
            for item in runs
            if item.get("external_run_id") not in (None, "")
        }
    )
    duplicate_ids = sorted(
        identifier
        for identifier, count in Counter(identifier for identifier, _row in external_ids).items()
        if count > 1
    )
    if duplicate_ids:
        issues.append(
            {
                "type": "standardized_duplicate_external_run_id",
                "file": file_name,
                "sheet": sheet["name"],
                "message": (
                    "main 有重複 Run ID："
                    + ", ".join(duplicate_ids)
                    + "；已保留外部 ID，並以來源列建立唯一內部 key。"
                ),
                "severity": "warning",
            }
        )
    if runs and "tool_version" not in indexes:
        issues.append(
            {
                "type": "standardized_missing_tool_version",
                "file": file_name,
                "sheet": sheet["name"],
                "message": "main 缺少 tool version / generation；跨機台版本比較前需要補上。",
                "severity": "warning",
            }
        )
    return runs, issues


def _looks_like_recipe_code(value: Any) -> bool:
    """Return whether a value is plausible enough for Main-directory discovery."""
    text = str(value or "").strip()
    if not text or len(text) > 160 or " " in text:
        return False
    return bool(
        re.search(r"[A-Za-z\u4e00-\u9fff]", text)
        and (re.search(r"\d", text) or re.search(r"[-_./]", text))
    )


def _folder_main_runs(
    file_name: str,
    relative_path: str,
    sheets: list[dict[str, Any]],
    known_recipe_codes: dict[str, str] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Build a sparse Main catalog without requiring any fixed worksheet schema.

    Folder placement is the user's declaration that the workbook is a Main
    source.  Parsing only discovers Recipe-code locations; failure to discover
    one never prevents the immutable worksheet snapshot from being imported.
    """
    occurrences: list[dict[str, Any]] = []
    known_recipe_codes = known_recipe_codes or {}
    for sheet in sheets:
        matrix = sheet.get("matrix", [])
        if not matrix:
            continue
        # Label/value and inline forms, for example ``Recipe Code | ABC-01`` or
        # ``Recipe Code: ABC-01``.
        for raw_code, cell in find_recipe_code_cells(matrix, 1, 1):
            match = re.search(r"(\d+)$", cell)
            row_number = int(match.group(1)) if match else 1
            occurrences.append(
                {
                    "code": raw_code,
                    "cell": cell,
                    "row": row_number,
                    "sheet": sheet,
                    "metadata": {},
                }
            )

        # Folder filenames form a safe exact-code dictionary.  This catches a
        # Main layout whose Recipe column has an unfamiliar header without
        # guessing that arbitrary text is a code.
        if known_recipe_codes:
            for row_number, row in enumerate(matrix, 1):
                for column_number, value in enumerate(row, 1):
                    for candidate in split_recipe_codes(value):
                        key = normalize_recipe_code(candidate)
                        if key not in known_recipe_codes:
                            continue
                        occurrences.append(
                            {
                                "code": candidate,
                                "cell": _coordinate(row_number, column_number),
                                "row": row_number,
                                "sheet": sheet,
                                "metadata": {},
                            }
                        )

        # Table form.  The header can be anywhere in the worksheet and every
        # nonblank value below the Recipe-code column is considered, not just
        # the first row.
        for header_row, headers in enumerate(matrix, 1):
            indexes = _header_index(headers)
            code_column = indexes.get("recipe_code")
            if code_column is None:
                continue
            adjacent = _cell(matrix, header_row, code_column + 1)
            # A code immediately to the right is a key/value row, already
            # handled above; it is not a table header.
            if _looks_like_recipe_code(adjacent):
                continue
            blank_streak = 0
            for row_number in range(header_row + 1, len(matrix) + 1):
                raw_value = _cell(matrix, row_number, code_column)
                row_values = matrix[row_number - 1]
                if not any(value not in (None, "") for value in row_values):
                    blank_streak += 1
                    if blank_streak >= 2:
                        break
                    continue
                blank_streak = 0
                if raw_value in (None, ""):
                    continue
                if _key(raw_value) in {
                    "rcp", "recipe", "rcpcode", "recipecode", "recipeid",
                    "配方", "配方代碼", "配方編號",
                }:
                    break
                codes = split_recipe_codes(raw_value)
                if not codes:
                    continue
                metadata = {
                    str(header): _serialize(_cell(matrix, row_number, column))
                    for column, header in enumerate(headers, 1)
                    if header not in (None, "")
                }
                external_column = indexes.get("experiment_id")
                external = (
                    _usable(_cell(matrix, row_number, external_column))
                    if external_column is not None
                    else None
                )
                for raw_code in codes:
                    candidate_key = normalize_recipe_code(raw_code)
                    if (
                        candidate_key not in known_recipe_codes
                        and not _looks_like_recipe_code(raw_code)
                    ):
                        continue
                    occurrences.append(
                        {
                            "code": raw_code,
                            "cell": _coordinate(row_number, code_column),
                            "row": row_number,
                            "sheet": sheet,
                            "metadata": metadata,
                            "external_run_id": external,
                        }
                    )

    unique: dict[tuple[str, str, str], dict[str, Any]] = {}
    for item in occurrences:
        for raw_code in split_recipe_codes(item.get("code")):
            code_key = normalize_recipe_code(raw_code)
            if not code_key:
                continue
            occurrence_key = (
                str(item["sheet"]["name"]),
                str(item["cell"]),
                code_key,
            )
            unique[occurrence_key] = {**item, "code": raw_code}

    runs: list[dict[str, Any]] = []
    for ordinal, item in enumerate(unique.values(), 1):
        sheet = item["sheet"]
        row_number = int(item["row"])
        recipe_code = str(item["code"])
        metadata = dict(item.get("metadata") or {})
        if not metadata:
            # Preserve nearby human context without pretending it is a fixed
            # schema.  The full sheet remains available separately as a grid.
            matrix_row = sheet.get("matrix", [])[row_number - 1]
            metadata = {
                f"column_{column}": _serialize(value)
                for column, value in enumerate(matrix_row, 1)
                if value not in (None, "")
            }
        run_key = (
            f"{relative_path}|folder-main|{sheet['name']}|{item['cell']}|"
            f"{ordinal}:{normalize_recipe_code(recipe_code)}"
        )
        runs.append(
            {
                "file_name": file_name,
                "relative_path": relative_path,
                "run_key": run_key,
                "external_run_id": item.get("external_run_id"),
                "source_sheet": sheet["name"],
                "source_row": row_number,
                "source_cell": item["cell"],
                "recipe_code": recipe_code,
                "metadata": metadata,
            }
        )
    issues: list[dict[str, Any]] = []
    if not runs:
        issues.append(
            {
                "type": "main_recipe_code_not_found",
                "file": file_name,
                "message": (
                    "這份 Main Excel 已完整保存，但目前找不到 Recipe/RCP code；"
                    "可稍後修正來源格式再重新匯入。"
                ),
                "severity": "warning",
            }
        )
    return runs, issues


def _links(
    file_name: str,
    relative_path: str,
    main: dict[str, Any],
    run_key: str,
    source_row: int,
) -> list[dict[str, Any]]:
    matrix = main["matrix"]
    headers = matrix[0] if matrix else []
    destinations = {
        "toolrcp": ("tool_recipe", "tool RCP", "A1"),
        "log": ("log", "log", "A1"),
        "data": ("data", "data", "A1"),
    }
    records: list[dict[str, Any]] = []
    for column, header in enumerate(headers, 1):
        destination = destinations.get(_key(header))
        if destination is None:
            continue
        link_type, target_sheet, target_cell = destination
        source_cell = _coordinate(source_row, column)
        hyperlink = main.get("hyperlinks", {}).get(source_cell, {})
        raw_value = _cell(matrix, source_row, column)
        records.append(
            {
                "file_name": file_name,
                "relative_path": relative_path,
                "run_key": run_key,
                "link_type": link_type,
                "label": str(raw_value or header),
                "source_sheet": main["name"],
                "source_cell": source_cell,
                "target_sheet": target_sheet,
                "target_cell": target_cell,
                "hyperlink_target": hyperlink.get("target"),
                "hyperlink_location": hyperlink.get("location"),
                "generated": not bool(hyperlink),
            }
        )
    return records


def _tool_capabilities(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    config_dir: Path | None,
) -> list[dict[str, Any]]:
    matrix = sheet["matrix"]
    if len(matrix) < 2:
        return []
    width = max((len(row) for row in matrix), default=0)
    records: list[dict[str, Any]] = []
    for column in range(2, width + 1):
        model_name = _cell(matrix, 1, column)
        tool_version = _cell(matrix, 2, column)
        if model_name in (None, ""):
            continue
        for row in range(3, len(matrix) + 1):
            raw_name = _cell(matrix, row, 1)
            if raw_name in (None, ""):
                continue
            raw_value = _cell(matrix, row, column)
            if raw_value in (None, ""):
                continue
            concept_name = re.sub(r"\s+range\s*$", "", str(raw_name), flags=re.I)
            normalized, header_unit = normalize_field_name(concept_name, config_dir)
            minimum, maximum, value_unit = _range(raw_value)
            records.append(
                {
                    "file_name": file_name,
                    "relative_path": relative_path,
                    "tool_model": str(model_name),
                    "tool_version": None if tool_version in (None, "") else str(tool_version),
                    "raw_parameter_name": str(raw_name),
                    "normalized_parameter_name": normalized,
                    "raw_value": _serialize(raw_value),
                    "numeric_min": minimum,
                    "numeric_max": maximum,
                    "unit": value_unit or header_unit,
                    "source_sheet": sheet["name"],
                    "source_cell": _coordinate(row, column),
                }
            )
    return records


def _recipe_parameters(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    run_key: str,
    fallback_recipe: Any,
    config_dir: Path | None,
) -> tuple[list[dict[str, Any]], str | None]:
    matrix = sheet["matrix"]
    if len(matrix) < 2:
        return [], None
    sheet_recipe = _cell(matrix, 1, 2)
    recipe_code = str(sheet_recipe or fallback_recipe or "").strip() or None
    headers = matrix[1]
    records: list[dict[str, Any]] = []
    for row in range(3, len(matrix) + 1):
        step_name = _cell(matrix, row, 1)
        if step_name in (None, "") and not any(
            _cell(matrix, row, column) not in (None, "") for column in range(2, len(headers) + 1)
        ):
            continue
        for column, raw_name in enumerate(headers[1:], 2):
            if raw_name in (None, ""):
                continue
            raw_value = _cell(matrix, row, column)
            if raw_value in (None, ""):
                continue
            normalized, unit = normalize_field_name(raw_name, config_dir)
            records.append(
                {
                    "file_name": file_name,
                    "relative_path": relative_path,
                    "run_key": run_key,
                    "recipe_code": recipe_code,
                    "step_index": row - 2,
                    "step_name": None if step_name in (None, "") else str(step_name),
                    "raw_parameter_name": str(raw_name),
                    "normalized_parameter_name": normalized,
                    "raw_value": _serialize(raw_value),
                    "numeric_value": _number(raw_value),
                    "unit": unit,
                    "source_sheet": sheet["name"],
                    "source_cell": _coordinate(row, column),
                }
            )
    return records, recipe_code


def _recipe_steps(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    run_key: str,
    recipe_code: str | None,
) -> list[dict[str, Any]]:
    """Preserve ordered Recipe steps separately from sparse parameter values."""
    matrix = sheet["matrix"]
    records: list[dict[str, Any]] = []
    for row in range(3, len(matrix) + 1):
        step_name = _cell(matrix, row, 1)
        if step_name in (None, ""):
            continue
        records.append(
            {
                "file_name": file_name,
                "relative_path": relative_path,
                "run_key": run_key,
                "recipe_code": recipe_code,
                "step_index": row - 2,
                "step_name": str(step_name),
                "source_sheet": sheet["name"],
                "source_cell": _coordinate(row, 1),
            }
        )
    return records


def _measurements(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    run_key: str,
    config_dir: Path | None,
) -> list[dict[str, Any]]:
    matrix = sheet["matrix"]
    width = max((len(row) for row in matrix), default=0)
    labels = [_cell(matrix, row, 1) for row in range(2, len(matrix) + 1)]
    normalized_labels = [re.sub(r"[.\s_-]+", " ", str(value or "").strip().lower()).strip() for value in labels]
    context_rows = {
        row + 2
        for row, label in enumerate(normalized_labels)
        if label in CONTEXT_LABELS
    }
    metric_rows = [
        row
        for row in range(2, len(matrix) + 1)
        if _cell(matrix, row, 1) not in (None, "") and row not in context_rows
    ]
    occurrences: Counter[str] = Counter()
    row_replicate: dict[int, int] = {}
    for row in metric_rows:
        normalized, _ = normalize_field_name(_cell(matrix, row, 1), config_dir)
        occurrences[normalized] += 1
        row_replicate[row] = occurrences[normalized]
    records: list[dict[str, Any]] = []
    for column in range(2, width + 1):
        sample_id = _cell(matrix, 1, column)
        if sample_id in (None, "") and not any(_cell(matrix, row, column) not in (None, "") for row in metric_rows):
            continue
        context = {
            str(_cell(matrix, row, 1)): _serialize(_cell(matrix, row, column))
            for row in sorted(context_rows)
            if _cell(matrix, row, 1) not in (None, "")
        }
        for row in metric_rows:
            raw_name = _cell(matrix, row, 1)
            raw_value = _cell(matrix, row, column)
            if raw_value in (None, ""):
                continue
            normalized, unit = normalize_field_name(raw_name, config_dir)
            records.append(
                {
                    "file_name": file_name,
                    "relative_path": relative_path,
                    "run_key": run_key,
                    "sample_id": None if sample_id in (None, "") else str(sample_id),
                    "sample_column": column,
                    "context": context,
                    "raw_metric_name": str(raw_name),
                    "normalized_metric_name": normalized,
                    "replicate_index": row_replicate[row],
                    "raw_value": _serialize(raw_value),
                    "numeric_value": _number(raw_value),
                    "unit": unit,
                    "source_sheet": sheet["name"],
                    "source_cell": _coordinate(row, column),
                }
            )
    return records


def _log_values(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    run_key: str,
    config_dir: Path | None,
) -> list[dict[str, Any]]:
    matrix = sheet["matrix"]
    if len(matrix) < 4:
        return []
    records: list[dict[str, Any]] = []
    width = max((len(row) for row in matrix), default=0)
    for row in range(4, len(matrix) + 1):
        signal = _cell(matrix, row, 1)
        if signal in (None, ""):
            continue
        normalized, unit = normalize_field_name(signal, config_dir)
        rule_text = _cell(matrix, row, 2)
        for column in range(3, width + 1):
            raw_value = _cell(matrix, row, column)
            if raw_value in (None, ""):
                continue
            records.append(
                {
                    "file_name": file_name,
                    "relative_path": relative_path,
                    "run_key": run_key,
                    "log_run_label": _serialize(_cell(matrix, 1, 1)),
                    "tool_chamber": _serialize(_cell(matrix, 2, 2)),
                    "raw_signal_name": str(signal),
                    "normalized_signal_name": normalized,
                    "rule_text": _serialize(rule_text),
                    "time_index": column - 3,
                    "time_label": _serialize(_cell(matrix, 3, column)),
                    "raw_value": _serialize(raw_value),
                    "numeric_value": _number(raw_value),
                    "unit": unit,
                    "source_sheet": sheet["name"],
                    "source_cell": _coordinate(row, column),
                }
            )
    return records


def _log_signals(
    file_name: str,
    relative_path: str,
    sheet: dict[str, Any],
    run_key: str,
    config_dir: Path | None,
) -> list[dict[str, Any]]:
    """Preserve each log signal and its validation rule once, even without time points."""
    matrix = sheet["matrix"]
    records: list[dict[str, Any]] = []
    for row in range(4, len(matrix) + 1):
        signal = _cell(matrix, row, 1)
        if signal in (None, ""):
            continue
        normalized, unit = normalize_field_name(signal, config_dir)
        records.append(
            {
                "file_name": file_name,
                "relative_path": relative_path,
                "run_key": run_key,
                "raw_signal_name": str(signal),
                "normalized_signal_name": normalized,
                "rule_text": _serialize(_cell(matrix, row, 2)),
                "unit": unit,
                "source_sheet": sheet["name"],
                "source_cell": _coordinate(row, 1),
                "rule_source_cell": _coordinate(row, 2),
            }
        )
    return records


def parse_standardized_workbook(
    file_name: str,
    relative_path: str,
    sheets: list[dict[str, Any]],
    config_dir: Path | None = None,
    *,
    folder_role: str = "unclassified",
    known_recipe_codes: dict[str, str] | None = None,
) -> dict[str, list[dict[str, Any]]]:
    """Parse an integrated template or a stand-alone Main index into traceable runs."""
    output: dict[str, list[dict[str, Any]]] = {
        "standardized_runs": [],
        "standardized_links": [],
        "tool_model_capabilities": [],
        "standardized_recipe_steps": [],
        "standardized_recipe_parameters": [],
        "standardized_measurements": [],
        "standardized_log_signals": [],
        "standardized_log_values": [],
        "issues": [],
    }
    if folder_role == "main":
        runs, issues = _folder_main_runs(
            file_name,
            relative_path,
            sheets,
            known_recipe_codes,
        )
        output["standardized_runs"].extend(runs)
        output["issues"].extend(issues)
        return output
    mapped = _sheet_map(sheets)
    integrated_workbook = is_standardized_workbook(sheets)
    main_candidate = find_main_index_sheet(sheets, workbook_name=file_name)
    if main_candidate is None:
        if REQUIRED_SHEETS <= set(mapped):
            output["issues"].append(
                {
                    "type": "standardized_signature_mismatch",
                    "file": file_name,
                    "message": "分頁名稱符合標準格式，但必要標題不符；已保留給通用解析器並要求人工確認。",
                    "severity": "warning",
                }
            )
        return output
    main_sheet, main_header_row = main_candidate
    if not integrated_workbook and REQUIRED_SHEETS <= set(mapped):
        output["issues"].append(
            {
                "type": "standardized_signature_mismatch",
                "file": file_name,
                "message": (
                    "偵測到 Main 索引，但同檔詳細分頁不符合標準模板；"
                    "Main 仍會匯入，其他內容保留為一般原始資料。"
                ),
                "severity": "warning",
            }
        )
    runs, issues = _main_runs(
        file_name,
        relative_path,
        main_sheet,
        header_row=main_header_row,
    )
    output["issues"].extend(issues)
    if not runs:
        output["issues"].append(
            {
                "type": "standardized_missing_main_record",
                "file": file_name,
                "sheet": main_sheet["name"],
                "message": "偵測到標準格式，但 main 沒有可匯入的資料列。",
                "severity": "warning",
            }
        )
        return output
    output["standardized_runs"].extend(runs)
    if not integrated_workbook:
        output["issues"].append(
            {
                "type": "main_index_without_embedded_details",
                "file": file_name,
                "sheet": main_sheet["name"],
                "message": (
                    f"已將 {len(runs)} 筆 Recipe code 建立為 Main 目錄；"
                    "系統會在整批匯入完成後尋找同 code 的單頁 Excel。"
                ),
                "severity": "info",
            }
        )
        return output
    output["tool_model_capabilities"].extend(
        _tool_capabilities(file_name, relative_path, mapped["tool model"], config_dir)
    )
    if len(runs) > 1:
        output["issues"].append(
            {
                "type": "standardized_ambiguous_detail_assignment",
                "file": file_name,
                "sheet": main_sheet["name"],
                "message": "main 有多筆 run，但同檔明細分頁沒有逐筆識別碼；明細暫不自動連結，請補 Run ID。",
                "severity": "warning",
            }
        )
        return output
    run = runs[0]
    recipe_parameters, recipe_code = _recipe_parameters(
        file_name,
        relative_path,
        mapped["tool rcp"],
        run["run_key"],
        run.get("recipe_code"),
        config_dir,
    )
    main_recipe = str(run.get("recipe_code") or "").strip()
    sheet_recipe = str(recipe_code or "").strip()
    if main_recipe and sheet_recipe and main_recipe != sheet_recipe:
        output["issues"].append(
            {
                "type": "standardized_recipe_code_conflict",
                "file": file_name,
                "sheet": mapped["tool rcp"]["name"],
                "message": f"main Recipe={main_recipe}，但 tool RCP Recipe={sheet_recipe}；兩個原值均保留，請確認。",
                "severity": "warning",
            }
        )
    if not run.get("recipe_code") and recipe_code:
        run["recipe_code"] = recipe_code
        run["metadata"]["resolved recipe code"] = recipe_code
    for parameter in recipe_parameters:
        if (
            parameter.get("raw_value") not in (None, "")
            and parameter.get("numeric_value") is None
            and _expects_number(parameter["normalized_parameter_name"], config_dir)
        ):
            output["issues"].append(
                {
                    "type": "standardized_type_mismatch",
                    "file": file_name,
                    "sheet": parameter["source_sheet"],
                    "cell_coordinate": parameter["source_cell"],
                    "message": (
                        f"{parameter['raw_parameter_name']} 預期為數字但收到文字；"
                        "原始文字仍照常匯入，numeric_value 保持空白。"
                    ),
                    "severity": "warning",
                }
            )
    approved_ranges = {
        (
            item["normalized_parameter_name"],
            str(item.get("unit") or "").casefold(),
        ): (item["numeric_min"], item["numeric_max"])
        for item in output["tool_model_capabilities"]
        if item["tool_model"] == run.get("tool_model")
        and item.get("tool_version") == run.get("tool_version")
        and item.get("numeric_min") is not None
        and item.get("numeric_max") is not None
    }
    for parameter in recipe_parameters:
        limits = approved_ranges.get(
            (
                parameter["normalized_parameter_name"],
                str(parameter.get("unit") or "").casefold(),
            )
        )
        value = parameter.get("numeric_value")
        if limits is None or value is None or limits[0] <= value <= limits[1]:
            continue
        output["issues"].append(
            {
                "type": "standardized_parameter_out_of_range",
                "file": file_name,
                "sheet": parameter["source_sheet"],
                "cell_coordinate": parameter["source_cell"],
                "message": (
                    f"{parameter['raw_parameter_name']}={value} 超出機台表記錄範圍 "
                    f"{limits[0]}–{limits[1]}；原值仍照常匯入。"
                ),
                "severity": "warning",
            }
        )
    output["standardized_links"].extend(
        _links(
            file_name,
            relative_path,
            mapped["main"],
            run["run_key"],
            int(run["source_row"]),
        )
    )
    output["standardized_recipe_steps"].extend(
        _recipe_steps(
            file_name, relative_path, mapped["tool rcp"], run["run_key"], recipe_code
        )
    )
    output["standardized_recipe_parameters"].extend(recipe_parameters)
    measurements = _measurements(
        file_name, relative_path, mapped["data"], run["run_key"], config_dir
    )
    output["standardized_measurements"].extend(measurements)
    for measurement in measurements:
        if measurement.get("numeric_value") is None:
            output["issues"].append(
                {
                    "type": "standardized_measurement_non_numeric",
                    "file": file_name,
                    "sheet": measurement["source_sheet"],
                    "cell_coordinate": measurement["source_cell"],
                    "message": (
                        f"{measurement['raw_metric_name']} 的值不是數字；"
                        "原始內容仍照常匯入，請在介面確認。"
                    ),
                    "severity": "warning",
                }
            )
    if "log" in mapped:
        output["standardized_log_signals"].extend(
            _log_signals(file_name, relative_path, mapped["log"], run["run_key"], config_dir)
        )
        output["standardized_log_values"].extend(
            _log_values(file_name, relative_path, mapped["log"], run["run_key"], config_dir)
        )
    if not run.get("tool_version"):
        matching_versions = {
            item["tool_version"]
            for item in output["tool_model_capabilities"]
            if item["tool_model"] == run.get("tool_model") and item["tool_version"]
        }
        if len(matching_versions) == 1:
            run["tool_version"] = next(iter(matching_versions))
            run["metadata"]["tool version inference"] = "unique matching tool model capability column"
    return output
