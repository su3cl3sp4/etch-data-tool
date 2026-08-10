from __future__ import annotations

from collections import Counter, defaultdict
from io import BytesIO
from pathlib import Path
from typing import Any, Iterable
from zipfile import ZIP_DEFLATED, ZipFile
import json
import re
import sqlite3

import pandas as pd

from .database import connect_database


LATEST_VERSION = """
wv.version_number=(
  SELECT MAX(wv2.version_number) FROM workbook_versions wv2
  WHERE wv2.source_file_id=wv.source_file_id
)
"""

MAIN_TEMPLATE_FIELDS: tuple[tuple[str, str], ...] = (
    ("node", "node"),
    ("external_run_id", "Experiment ID"),
    ("lot_id", "lot ID"),
    ("wafer_id", "wafer ID"),
    ("part_id", "part ID"),
    ("stage", "stage"),
    ("layer", "layer"),
    ("operation_no", "ope_no"),
    ("tv", "TV#"),
    ("recipe_code", "RCP code"),
    ("recipe_purpose", "purpose of RCP"),
    ("por_start", "POR(start)"),
    ("por_end", "POR(end)"),
    ("tool_brand", "tool brand"),
    ("tool_model", "tool model"),
    ("tool_version", "tool version"),
    ("tool_recipe_link", "tool RCP"),
    ("process_start_time", "process start time"),
    ("process_end_time", "process end time"),
    ("tool_id", "tool ID"),
    ("chamber", "chamber"),
    ("log_link", "log"),
    ("data_link", "data"),
)

DETAIL_TABS = ("main", "tool model", "tool RCP", "log", "data")
Y_AGGREGATIONS = {
    "median": "中位數",
    "mean": "平均值",
    "min": "最小值",
    "max": "最大值",
}


def _rows(connection: sqlite3.Connection, sql: str, values: Iterable[Any] = ()) -> list[dict[str, Any]]:
    connection.row_factory = sqlite3.Row
    return [dict(row) for row in connection.execute(sql, tuple(values))]


def _like_value(token: str) -> str:
    escaped = token.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
    return f"%{escaped}%"


def _run_select() -> str:
    return """
    SELECT sr.id AS _run_id, sr.external_run_id, sr.node, sr.lot_id, sr.wafer_id,
           sr.part_id, sr.stage, sr.layer, sr.operation_no, sr.tv, sr.recipe_code,
           sr.recipe_purpose, sr.por_start, sr.por_end, sr.tool_brand, sr.tool_model,
           sr.tool_version, sr.process_start_time, sr.process_end_time, sr.tool_id,
           sr.chamber, sr.source_sheet, sr.source_row, sr.source_cell,
           sf.file_name, sf.relative_path, ir.input_path, wv.sha256 AS _sha256
    FROM standardized_runs sr
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    """


def _search_expression() -> str:
    fields = (
        "sr.external_run_id",
        "sr.node",
        "sr.lot_id",
        "sr.wafer_id",
        "sr.part_id",
        "sr.stage",
        "sr.layer",
        "sr.operation_no",
        "sr.tv",
        "sr.recipe_code",
        "sr.recipe_purpose",
        "sr.tool_brand",
        "sr.tool_model",
        "sr.tool_version",
        "sr.tool_id",
        "sr.chamber",
        "sf.file_name",
        "sf.relative_path",
    )
    return "LOWER(" + " || ' ' || ".join(f"COALESCE({field}, '')" for field in fields) + ")"


def _search_where(text: str) -> tuple[list[str], list[Any]]:
    tokens = [token for token in re.split(r"\s+", text.strip()) if token]
    clauses = [LATEST_VERSION]
    values: list[Any] = []
    expression = _search_expression()
    for token in tokens:
        clauses.append(f"{expression} LIKE LOWER(?) ESCAPE '\\'")
        values.append(_like_value(token))
    return clauses, values


def _public_run(record: dict[str, Any]) -> dict[str, Any]:
    """Return a run record with private trace fields clearly separated from display fields."""
    result = dict(record)
    result["experiment_id"] = result.pop("external_run_id", None)
    input_path = Path(str(result.get("input_path") or ""))
    relative_path = str(result.get("relative_path") or result.get("file_name") or "")
    result["_source_path"] = str(input_path / relative_path)
    result.pop("input_path", None)
    return result


def search_standardized_runs(
    database: Path,
    text: str = "",
    limit: int = 200,
    offset: int = 0,
) -> list[dict[str, Any]]:
    """Search latest standard-template runs using the fields engineers see on ``main``."""
    limit = max(1, min(int(limit), 1000))
    offset = max(0, int(offset))
    clauses, values = _search_where(text)
    sql = f"""
    {_run_select()}
    WHERE {' AND '.join(clauses)}
    ORDER BY COALESCE(sr.process_start_time, '') DESC, sr.recipe_code, sr.external_run_id, sr.id
    LIMIT ? OFFSET ?
    """
    values.extend([limit, offset])
    with connect_database(database, readonly=True) as connection:
        return [_public_run(row) for row in _rows(connection, sql, values)]


def standardized_run_count(database: Path, text: str = "") -> int:
    """Count latest standard-template runs matching the same human-facing search."""
    clauses, values = _search_where(text)
    sql = f"""
    SELECT COUNT(*)
    FROM standardized_runs sr
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    WHERE {' AND '.join(clauses)}
    """
    with connect_database(database, readonly=True) as connection:
        return int(connection.execute(sql, values).fetchone()[0])


def _links_by_type(links: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    return {str(item.get("link_type")): item for item in links}


def main_template_row(detail: dict[str, Any]) -> dict[str, Any]:
    """Build one row in the same visible order as the standard ``main`` template."""
    run = detail["_run"]
    links = _links_by_type(detail.get("links", []))
    link_values = {
        "tool_recipe_link": "查看" if "tool_recipe" in links else "",
        "log_link": "查看" if "log" in links else "",
        "data_link": "查看" if "data" in links else "",
    }
    return {
        label: link_values.get(
            field,
            "" if run.get("experiment_id" if field == "external_run_id" else field) is None
            else run.get("experiment_id" if field == "external_run_id" else field),
        )
        for field, label in MAIN_TEMPLATE_FIELDS
    }


def standardized_run_detail(database: Path, run_id: int) -> dict[str, Any]:
    """Load one immutable selected run and all five human-facing template sections."""
    run_sql = f"""
    {_run_select()}
    WHERE sr.id=?
    """
    with connect_database(database, readonly=True) as connection:
        run_rows = _rows(connection, run_sql, [int(run_id)])
        if not run_rows:
            raise KeyError(f"找不到選取的實驗：{run_id}")
        run = _public_run(run_rows[0])
        stored_links = _rows(
            connection,
            "SELECT link_type,label,source_sheet,source_cell,target_sheet,target_cell,generated "
            "FROM standardized_links "
            "WHERE run_id=? ORDER BY id",
            [int(run_id)],
        )
        capabilities = _rows(
            connection,
            "SELECT raw_parameter_name,normalized_parameter_name,raw_value,numeric_min,"
            "numeric_max,unit,source_sheet,source_cell FROM tool_model_capabilities "
            "WHERE workbook_version_id=(SELECT workbook_version_id FROM standardized_runs WHERE id=?) "
            "AND tool_model IS ? AND tool_version IS ? ORDER BY id",
            [int(run_id), run.get("tool_model"), run.get("tool_version")],
        )
        steps = _rows(
            connection,
            "SELECT step_index,step_name,source_sheet,source_cell FROM standardized_recipe_steps "
            "WHERE run_id=? ORDER BY step_index,id",
            [int(run_id)],
        )
        parameters = _rows(
            connection,
            "SELECT step_index,step_name,raw_parameter_name,normalized_parameter_name,raw_value,"
            "numeric_value,unit,source_sheet,source_cell FROM standardized_recipe_parameters "
            "WHERE run_id=? ORDER BY step_index,id",
            [int(run_id)],
        )
        measurements = _rows(
            connection,
            "SELECT sample_id,sample_column,context_json,raw_metric_name,normalized_metric_name,"
            "replicate_index,raw_value,numeric_value,unit,source_sheet,source_cell "
            "FROM standardized_measurements WHERE run_id=? "
            "ORDER BY sample_column,replicate_index,id",
            [int(run_id)],
        )
        logs = _rows(
            connection,
            "SELECT log_run_label,tool_chamber,raw_signal_name,normalized_signal_name,rule_text,"
            "time_index,time_label,raw_value,numeric_value,unit,source_sheet,source_cell "
            "FROM standardized_log_values WHERE run_id=? "
            "ORDER BY normalized_signal_name,time_index,id",
            [int(run_id)],
        )
    public_main_fields = (
        "node", "experiment_id", "lot_id", "wafer_id", "part_id", "stage", "layer",
        "operation_no", "tv", "recipe_code", "recipe_purpose", "por_start", "por_end",
        "tool_brand", "tool_model", "tool_version", "process_start_time",
        "process_end_time", "tool_id", "chamber",
    )
    links = [
        {
            "link_type": "main",
            "label": "main",
            "source_sheet": str(run.get("source_sheet") or "main"),
            "source_cell": str(run.get("source_cell") or "A1"),
            "target_sheet": str(run.get("source_sheet") or "main"),
            "target_cell": str(run.get("source_cell") or "A1"),
            "generated": False,
        },
        *stored_links,
    ]
    detail = {
        "main": {field: run.get(field) for field in public_main_fields},
        "links": links,
        "counts": {
            "recipe_steps": len(steps),
            "numeric_x": sum(item.get("numeric_value") is not None for item in parameters),
            "numeric_y_points": sum(item.get("numeric_value") is not None for item in measurements),
            "log_points": len(logs),
        },
        "_run": run,
        "tool_model": capabilities,
        "recipe_steps": steps,
        "recipe_parameters": parameters,
        "measurements": measurements,
        "logs": logs,
    }
    detail["main_row"] = main_template_row(detail)
    return detail


def detail_source_location(detail: dict[str, Any], tab: str) -> dict[str, str] | None:
    """Resolve a UI tab to its original workbook sheet and cell."""
    if tab not in DETAIL_TABS:
        raise ValueError(f"不支援的分頁：{tab}")
    run = detail["_run"]
    if tab == "main":
        return {
            "sheet": str(run.get("source_sheet") or "main"),
            "cell": str(run.get("source_cell") or "A1"),
        }
    if tab == "tool model":
        rows = detail.get("tool_model") or []
        return {
            "sheet": str(rows[0].get("source_sheet") if rows else "tool model"),
            "cell": str(rows[0].get("source_cell") if rows else "A1"),
        }
    link_type = {"tool RCP": "tool_recipe", "log": "log", "data": "data"}[tab]
    link = _links_by_type(detail.get("links", [])).get(link_type)
    if link is None:
        return None
    return {
        "sheet": str(link.get("target_sheet") or tab),
        "cell": str(link.get("target_cell") or "A1"),
    }


def _safe_context(value: Any) -> dict[str, Any]:
    if not value:
        return {}
    try:
        parsed = json.loads(str(value))
    except (TypeError, ValueError, json.JSONDecodeError):
        return {}
    return parsed if isinstance(parsed, dict) else {}


def detail_grid(detail: dict[str, Any], tab: str) -> list[dict[str, Any]]:
    """Rebuild a compact, original-like grid for one standard workbook section."""
    if tab == "main":
        return [detail["main_row"]]
    if tab == "tool model":
        return [
            {
                "機台參數": row.get("raw_parameter_name"),
                "記錄值／合理範圍": row.get("raw_value"),
                "單位": row.get("unit") or "",
            }
            for row in detail.get("tool_model", [])
        ]
    if tab == "tool RCP":
        recipe_by_step: dict[tuple[Any, Any], dict[str, Any]] = {}
        for step in detail.get("recipe_steps", []):
            step_key = (step.get("step_index"), step.get("step_name"))
            recipe_by_step[step_key] = {
                "Step": step.get("step_index"),
                "步驟名稱": step.get("step_name"),
            }
        for row in detail.get("recipe_parameters", []):
            step_key = (row.get("step_index"), row.get("step_name"))
            target = recipe_by_step.setdefault(
                step_key,
                {"Step": row.get("step_index"), "步驟名稱": row.get("step_name")},
            )
            label = str(row.get("raw_parameter_name") or row.get("normalized_parameter_name") or "參數")
            if label in target:
                suffix = 2
                while f"{label} ({suffix})" in target:
                    suffix += 1
                label = f"{label} ({suffix})"
            target[label] = row.get("raw_value")
        return [
            recipe_by_step[step_key]
            for step_key in sorted(
                recipe_by_step,
                key=lambda item: (item[0] is None, item[0] or 0),
            )
        ]
    if tab == "log":
        logs_by_signal: dict[tuple[str, str, str, str], dict[str, Any]] = {}
        for row in detail.get("logs", []):
            log_key = (
                str(row.get("log_run_label") or ""),
                str(row.get("tool_chamber") or ""),
                str(row.get("raw_signal_name") or ""),
                str(row.get("unit") or ""),
            )
            target = logs_by_signal.setdefault(
                log_key,
                {
                    "Log run": row.get("log_run_label") or "",
                    "Chamber": row.get("tool_chamber") or "",
                    "訊號": row.get("raw_signal_name"),
                    "規則／說明": row.get("rule_text") or "",
                    "單位": row.get("unit") or "",
                },
            )
            base_label = str(row.get("time_label") or f"t{row.get('time_index', '')}")
            time_label = base_label
            suffix = 2
            while time_label in target:
                time_label = f"{base_label} ({suffix})"
                suffix += 1
            target[time_label] = row.get("raw_value")
        return list(logs_by_signal.values())
    if tab == "data":
        measurements = detail.get("measurements", [])
        sample_bases = {
            row.get("sample_column"): str(
                row.get("sample_id") or f"Sample {row.get('sample_column', '')}"
            )
            for row in measurements
        }
        base_counts = Counter(sample_bases.values())
        sample_labels = {
            column: (
                base if base_counts[base] == 1 else f"{base} [欄 {column}]"
            )
            for column, base in sample_bases.items()
        }
        samples: list[str] = []
        context_rows: dict[str, dict[str, Any]] = {}
        metric_rows: dict[tuple[str, str, Any], dict[str, Any]] = {}
        for row in measurements:
            sample = sample_labels[row.get("sample_column")]
            if sample not in samples:
                samples.append(sample)
            for label, value in _safe_context(row.get("context_json")).items():
                context_rows.setdefault(str(label), {"欄位": label})[sample] = value
            metric = str(row.get("raw_metric_name") or row.get("normalized_metric_name") or "量測")
            unit = str(row.get("unit") or "")
            replicate = row.get("replicate_index")
            metric_key = (metric, unit, replicate)
            label = metric
            if unit and unit.casefold() not in metric.casefold():
                label = f"{metric} ({unit})"
            if replicate not in (None, 1):
                label = f"{label} #{replicate}"
            metric_rows.setdefault(metric_key, {"欄位": label})[sample] = row.get("raw_value")
        return [*context_rows.values(), *metric_rows.values()]
    raise ValueError(f"不支援的分頁：{tab}")


def _encode_key(role: str, *parts: Any) -> str:
    return json.dumps([role, *parts], ensure_ascii=False, separators=(",", ":"))


def xy_variable_catalog(database: Path, run_ids: list[int]) -> dict[str, Any]:
    """List numeric Recipe inputs (X) and TEM outputs (Y) for selected latest runs."""
    unique_ids = list(dict.fromkeys(int(value) for value in run_ids))
    if not unique_ids:
        return {"x": [], "y": [], "warnings": []}
    placeholders = ",".join("?" for _ in unique_ids)
    x_sql = f"""
    SELECT srp.step_index, srp.step_name, srp.normalized_parameter_name, srp.unit,
           GROUP_CONCAT(DISTINCT srp.raw_parameter_name) AS raw_names,
           COUNT(DISTINCT srp.run_id) AS run_count, COUNT(srp.numeric_value) AS numeric_points
    FROM standardized_recipe_parameters srp
    JOIN standardized_runs sr ON sr.id=srp.run_id
    WHERE srp.run_id IN ({placeholders}) AND srp.numeric_value IS NOT NULL
    GROUP BY srp.step_index,srp.step_name,srp.normalized_parameter_name,srp.unit
    ORDER BY srp.step_index,srp.step_name,srp.normalized_parameter_name,srp.unit
    """
    y_sql = f"""
    SELECT sm.normalized_metric_name, sm.unit,
           GROUP_CONCAT(DISTINCT sm.raw_metric_name) AS raw_names,
           COUNT(DISTINCT sm.run_id) AS run_count, COUNT(sm.numeric_value) AS numeric_points
    FROM standardized_measurements sm
    JOIN standardized_runs sr ON sr.id=sm.run_id
    WHERE sm.run_id IN ({placeholders}) AND sm.numeric_value IS NOT NULL
    GROUP BY sm.normalized_metric_name,sm.unit
    ORDER BY sm.normalized_metric_name,sm.unit
    """
    with connect_database(database, readonly=True) as connection:
        x_rows = _rows(connection, x_sql, unique_ids)
        y_rows = _rows(connection, y_sql, unique_ids)
    for row in x_rows:
        row["normalized_name"] = row.get("normalized_parameter_name")
        row["numeric_value_count"] = row.get("numeric_points", 0)
        row["key"] = _encode_key(
            "X", row.get("step_index"), row.get("step_name"),
            row.get("normalized_parameter_name"), row.get("unit"),
        )
        raw_name = str(row.get("raw_names") or row.get("normalized_parameter_name") or "參數")
        step = row.get("step_name") or f"Step {row.get('step_index', '')}"
        unit = f" ({row['unit']})" if row.get("unit") else ""
        row["label"] = f"{step}｜{raw_name}{unit}｜{row['run_count']}/{len(unique_ids)} runs"
        row["role"] = "X"
    for row in y_rows:
        row["normalized_name"] = row.get("normalized_metric_name")
        row["numeric_value_count"] = row.get("numeric_points", 0)
        row["key"] = _encode_key("Y", row.get("normalized_metric_name"), row.get("unit"))
        raw_name = str(row.get("raw_names") or row.get("normalized_metric_name") or "量測")
        unit = f" ({row['unit']})" if row.get("unit") else ""
        row["label"] = f"{raw_name}{unit}｜{row['run_count']}/{len(unique_ids)} runs"
        row["role"] = "Y"
    return {"x": x_rows, "y": y_rows, "warnings": []}


def _slug(value: Any, fallback: str) -> str:
    text = re.sub(r"[^\w]+", "_", str(value or "").strip(), flags=re.UNICODE).strip("_")
    return text or fallback


def _column_names(records: list[dict[str, Any]], role: str, aggregation: str) -> dict[str, str]:
    names: dict[str, str] = {}
    used: set[str] = set()
    for record in records:
        if role == "X":
            base = (
                f"X__step_{int(record.get('step_index') or 0):02d}__"
                f"{_slug(record.get('step_name'), 'unnamed')}__"
                f"{_slug(record.get('normalized_parameter_name'), 'parameter')}__"
                f"{_slug(record.get('unit'), 'unit_unknown')}"
            )
        else:
            base = (
                f"Y__{_slug(record.get('normalized_metric_name'), 'measurement')}__"
                f"{_slug(record.get('unit'), 'unit_unknown')}__{aggregation}"
            )
        name = base
        suffix = 2
        while name in used:
            name = f"{base}__{suffix}"
            suffix += 1
        used.add(name)
        names[str(record["key"])] = name
    return names


def _aggregate(values: list[float], method: str) -> float | None:
    if not values:
        return None
    series = pd.Series(values, dtype=float)
    if method == "median":
        return float(series.median())
    if method == "mean":
        return float(series.mean())
    if method == "min":
        return float(series.min())
    if method == "max":
        return float(series.max())
    raise ValueError(f"不支援的 Y 聚合方式：{method}")


def _latest_selected_runs(database: Path, run_ids: list[int]) -> list[dict[str, Any]]:
    unique_ids = list(dict.fromkeys(int(value) for value in run_ids))
    if not unique_ids:
        return []
    placeholders = ",".join("?" for _ in unique_ids)
    sql = f"""
    {_run_select()}
    WHERE {LATEST_VERSION} AND sr.id IN ({placeholders})
    ORDER BY sr.recipe_code,sr.external_run_id,sr.id
    """
    with connect_database(database, readonly=True) as connection:
        return [_public_run(row) for row in _rows(connection, sql, unique_ids)]


def selected_standardized_runs(database: Path, run_ids: list[int]) -> list[dict[str, Any]]:
    """Return selected runs that still belong to the latest source-file versions."""
    return _latest_selected_runs(database, run_ids)


def _csv_bytes(records: list[dict[str, Any]]) -> bytes:
    return pd.DataFrame(records).to_csv(index=False).encode("utf-8-sig")


def build_xy_export(
    database: Path,
    run_ids: list[int],
    x_keys: list[str],
    y_keys: list[str],
    y_aggregation: str = "median",
) -> dict[str, Any]:
    """Create a traceable X/Y package without imputation or internal database metadata."""
    if y_aggregation not in Y_AGGREGATIONS:
        raise ValueError(f"不支援的 Y 聚合方式：{y_aggregation}")
    runs = _latest_selected_runs(database, run_ids)
    if not runs:
        raise ValueError("尚未選取目前版本的實驗")
    catalog = xy_variable_catalog(database, [int(run["_run_id"]) for run in runs])
    available_x = {str(item["key"]): item for item in catalog["x"]}
    available_y = {str(item["key"]): item for item in catalog["y"]}
    selected_x = [available_x[key] for key in dict.fromkeys(x_keys) if key in available_x]
    selected_y = [available_y[key] for key in dict.fromkeys(y_keys) if key in available_y]
    if not selected_x:
        raise ValueError("請至少選擇一個 X（Recipe 參數）")
    if not selected_y:
        raise ValueError("請至少選擇一個 Y（TEM／量測結果）")

    x_columns = _column_names(selected_x, "X", "median")
    y_columns = _column_names(selected_y, "Y", y_aggregation)
    run_by_id = {int(run["_run_id"]): run for run in runs}
    wide_by_run: dict[int, dict[str, Any]] = {}
    all_value_columns = [*x_columns.values(), *y_columns.values()]
    for run_id, run in run_by_id.items():
        wide_by_run[run_id] = {
            "META__experiment_id": run.get("experiment_id"),
            "META__recipe_code": run.get("recipe_code"),
            "META__node": run.get("node"),
            "META__lot_ID": run.get("lot_id"),
            "META__wafer_ID": run.get("wafer_id"),
            "META__part_ID": run.get("part_id"),
            "META__stage": run.get("stage"),
            "META__layer": run.get("layer"),
            "META__ope_no": run.get("operation_no"),
            "META__tool_brand": run.get("tool_brand"),
            "META__tool_model": run.get("tool_model"),
            "META__tool_version": run.get("tool_version"),
            "META__tool_ID": run.get("tool_id"),
            "META__chamber": run.get("chamber"),
            "META__source_file": run.get("relative_path"),
            **{column: None for column in all_value_columns},
        }

    run_id_list = list(run_by_id)
    placeholders = ",".join("?" for _ in run_id_list)
    x_sql = f"""
    SELECT srp.run_id,srp.step_index,srp.step_name,srp.raw_parameter_name,
           srp.normalized_parameter_name,srp.raw_value,srp.numeric_value,srp.unit,
           srp.source_sheet,srp.source_cell,sf.relative_path
    FROM standardized_recipe_parameters srp
    JOIN standardized_runs sr ON sr.id=srp.run_id
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    WHERE srp.run_id IN ({placeholders})
    ORDER BY srp.run_id,srp.step_index,srp.id
    """
    y_sql = f"""
    SELECT sm.run_id,sm.sample_id,sm.sample_column,sm.context_json,sm.raw_metric_name,
           sm.normalized_metric_name,sm.replicate_index,sm.raw_value,sm.numeric_value,
           sm.unit,sm.source_sheet,sm.source_cell,sf.relative_path
    FROM standardized_measurements sm
    JOIN standardized_runs sr ON sr.id=sm.run_id
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    WHERE sm.run_id IN ({placeholders})
    ORDER BY sm.run_id,sm.sample_column,sm.replicate_index,sm.id
    """
    with connect_database(database, readonly=True) as connection:
        x_rows = _rows(connection, x_sql, run_id_list)
        y_rows = _rows(connection, y_sql, run_id_list)

    selected_x_by_identity = {
        (
            item.get("step_index"), item.get("step_name"),
            item.get("normalized_parameter_name"), item.get("unit"),
        ): item
        for item in selected_x
    }
    selected_y_by_identity = {
        (item.get("normalized_metric_name"), item.get("unit")): item for item in selected_y
    }
    x_values: defaultdict[tuple[int, str], list[float]] = defaultdict(list)
    y_values: defaultdict[tuple[int, str], list[float]] = defaultdict(list)
    x_numeric_counts: Counter[tuple[int, str]] = Counter()
    raw_rows: list[dict[str, Any]] = []

    for row in x_rows:
        x_identity = (
            row.get("step_index"), row.get("step_name"),
            row.get("normalized_parameter_name"), row.get("unit"),
        )
        feature = selected_x_by_identity.get(x_identity)
        if feature is None:
            continue
        key = str(feature["key"])
        run_id = int(row["run_id"])
        if row.get("numeric_value") is not None:
            x_values[(run_id, key)].append(float(row["numeric_value"]))
            x_numeric_counts[(run_id, key)] += 1
        run = run_by_id[run_id]
        raw_rows.append(
            {
                "role": "X",
                "experiment_id": run.get("experiment_id"),
                "recipe_code": run.get("recipe_code"),
                "variable": row.get("normalized_parameter_name"),
                "original_variable": row.get("raw_parameter_name"),
                "step_index": row.get("step_index"),
                "step_name": row.get("step_name"),
                "sample_ID": "",
                "sample_column": "",
                "replicate": "",
                "context": "",
                "raw_value": row.get("raw_value"),
                "numeric_value": row.get("numeric_value"),
                "unit": row.get("unit"),
                "source_file": row.get("relative_path"),
                "source_sheet": row.get("source_sheet"),
                "source_cell": row.get("source_cell"),
            }
        )

    for row in y_rows:
        y_identity = (row.get("normalized_metric_name"), row.get("unit"))
        feature = selected_y_by_identity.get(y_identity)
        if feature is None:
            continue
        key = str(feature["key"])
        run_id = int(row["run_id"])
        if row.get("numeric_value") is not None:
            y_values[(run_id, key)].append(float(row["numeric_value"]))
        run = run_by_id[run_id]
        raw_rows.append(
            {
                "role": "Y",
                "experiment_id": run.get("experiment_id"),
                "recipe_code": run.get("recipe_code"),
                "variable": row.get("normalized_metric_name"),
                "original_variable": row.get("raw_metric_name"),
                "step_index": "",
                "step_name": "",
                "sample_ID": row.get("sample_id"),
                "sample_column": row.get("sample_column"),
                "replicate": row.get("replicate_index"),
                "context": row.get("context_json"),
                "raw_value": row.get("raw_value"),
                "numeric_value": row.get("numeric_value"),
                "unit": row.get("unit"),
                "source_file": row.get("relative_path"),
                "source_sheet": row.get("source_sheet"),
                "source_cell": row.get("source_cell"),
            }
        )

    conflicting_x: set[tuple[int, str]] = set()
    for (run_id, key), values in x_values.items():
        unique_values = set(values)
        if len(unique_values) == 1:
            wide_by_run[run_id][x_columns[key]] = values[0]
        else:
            conflicting_x.add((run_id, key))
    for (run_id, key), values in y_values.items():
        wide_by_run[run_id][y_columns[key]] = _aggregate(values, y_aggregation)

    dictionary_rows: list[dict[str, Any]] = []
    for item in selected_x:
        item_key = str(item["key"])
        duplicate_runs = sum(
            count > 1
            for (_run_id, key), count in x_numeric_counts.items()
            if key == item_key
        )
        conflict_runs = sum(key == item_key for _run_id, key in conflicting_x)
        dictionary_rows.append(
            {
                "role": "X",
                "export_column": x_columns[item_key],
                "normalized_variable": item.get("normalized_parameter_name"),
                "original_variable_examples": item.get("raw_names"),
                "step_index": item.get("step_index"),
                "step_name": item.get("step_name"),
                "unit": item.get("unit"),
                "run_coverage": f"{item.get('run_count', 0)}/{len(runs)}",
                "aggregation": "identical duplicates collapsed; conflicting duplicates left blank",
                "duplicate_run_count": duplicate_runs,
                "conflicting_duplicate_run_count": conflict_runs,
                "source_section": "tool RCP",
            }
        )
    for item in selected_y:
        dictionary_rows.append(
            {
                "role": "Y",
                "export_column": y_columns[str(item["key"])],
                "normalized_variable": item.get("normalized_metric_name"),
                "original_variable_examples": item.get("raw_names"),
                "step_index": "",
                "step_name": "",
                "unit": item.get("unit"),
                "run_coverage": f"{item.get('run_count', 0)}/{len(runs)}",
                "aggregation": f"{y_aggregation} within each independent run",
                "duplicate_run_count": "",
                "conflicting_duplicate_run_count": "",
                "source_section": "data",
            }
        )

    warnings = list(catalog.get("warnings", []))
    machine_groups = {
        (
            run.get("node"), run.get("stage"), run.get("layer"), run.get("tool_brand"),
            run.get("tool_model"), run.get("tool_version"), run.get("tool_id"), run.get("chamber"),
        )
        for run in runs
    }
    if len(machine_groups) > 1:
        warnings.append(
            "選取內容包含不同站點或機台群組；匯出仍保留，但建模前請先確認是否應分開分析。"
        )
    identical_duplicate_runs = sum(
        count > 1 and key not in conflicting_x
        for key, count in x_numeric_counts.items()
    )
    if identical_duplicate_runs:
        warnings.append(
            f"有 {identical_duplicate_runs} 個 run／X 組合出現相同重複值；寬表只保留一次，原始列仍完整保留。"
        )
    if conflicting_x:
        warnings.append(
            f"有 {len(conflicting_x)} 個 run／X 組合出現互相衝突的重複值；寬表保持空白，請從原始長表回查。"
        )
    if len(runs) < len(set(int(value) for value in run_ids)):
        warnings.append("部分選取項目已不是來源檔的最新版本，因此未匯出。")
    return {
        "wide": list(wide_by_run.values()),
        "raw_long": raw_rows,
        "dictionary": dictionary_rows,
        "warnings": warnings,
    }


def xy_export_zip(package: dict[str, Any]) -> bytes:
    """Pack the human-readable wide, raw and dictionary CSV files into one download."""
    stream = BytesIO()
    y_methods = sorted(
        {
            str(row.get("aggregation") or "")
            for row in package.get("dictionary", [])
            if row.get("role") == "Y"
        }
    )
    readme = (
        "此資料包由 Etch Data Tool 產生。\n"
        "ml_xy_wide.csv：每個獨立實驗 run 一列；META__ 是識別資訊，X__ 是 Recipe 輸入，"
        "Y__ 是 TEM／量測輸出。\n"
        f"Y 的同一 run 多點聚合方式：{', '.join(y_methods) or 'median'}。沒有補值，缺值保持空白。\n"
        "selected_raw_long.csv：所有被選取的 X/Y 原始列，含原始值與 Excel 來源位置。\n"
        "variable_dictionary.csv：匯出欄位、X/Y 身分、單位、來源分頁與聚合方式。\n"
        "本匯出用於後續分析；資料關聯不代表因果。\n"
    )
    warnings = [str(value) for value in package.get("warnings", []) if value]
    if warnings:
        readme += "\n本次匯出提醒：\n" + "\n".join(f"- {value}" for value in warnings) + "\n"
    with ZipFile(stream, "w", ZIP_DEFLATED) as archive:
        archive.writestr("ml_xy_wide.csv", _csv_bytes(package.get("wide", [])))
        archive.writestr("selected_raw_long.csv", _csv_bytes(package.get("raw_long", [])))
        archive.writestr(
            "variable_dictionary.csv",
            _csv_bytes(package.get("dictionary", [])),
        )
        archive.writestr("README.txt", readme.encode("utf-8-sig"))
    return stream.getvalue()
