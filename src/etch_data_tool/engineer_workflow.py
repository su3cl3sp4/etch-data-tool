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
from openpyxl.utils import get_column_letter

from .database import connect_database
from .recipe_directory import lookup_recipe_code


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
           sf.file_name, sf.relative_path, sf.folder_role, ir.input_path,
           wv.version_number, wv.sha256 AS _sha256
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
        recipe_pattern = rf"(?<![A-Za-z0-9]){re.escape(token)}(?![A-Za-z0-9])"
        clauses.append(
            f"({expression} LIKE LOWER(?) ESCAPE '\\' OR sr.recipe_code REGEXP ?)"
        )
        values.extend([_like_value(token), recipe_pattern])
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


def _source_search_where(text: str) -> tuple[list[str], list[Any]]:
    """Build a sheet-level search that never depends on successful field extraction."""
    clauses = [LATEST_VERSION]
    values: list[Any] = []
    source_text = (
        "LOWER(COALESCE(sf.file_name,'') || ' ' || COALESCE(sf.relative_path,'') || ' ' || "
        "COALESCE(sh.sheet_name,''))"
    )
    for token in (value for value in re.split(r"\s+", text.strip()) if value):
        field_text = (
            "COALESCE(ef2.raw_field_name,'') || ' ' || COALESCE(ef2.raw_value,'') || ' ' || "
            "COALESCE(ef2.normalized_field_name,'') || ' ' || "
            "COALESCE(ef2.normalized_value,'')"
        )
        if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._/\-]*", token):
            pattern = rf"(?<![A-Za-z0-9]){re.escape(token)}(?![A-Za-z0-9])"
            clauses.append(
                f"({source_text} REGEXP ? OR COALESCE(sh.snapshot_json,'') REGEXP ? OR EXISTS ("
                "SELECT 1 FROM detected_blocks db2 "
                "JOIN extracted_fields ef2 ON ef2.block_id=db2.id "
                f"WHERE db2.sheet_id=sh.id AND ({field_text}) REGEXP ?))"
            )
            values.extend([pattern, pattern, pattern])
        else:
            pattern = _like_value(token)
            clauses.append(
                f"({source_text} LIKE LOWER(?) ESCAPE '\\' OR "
                "LOWER(COALESCE(sh.snapshot_json,'')) LIKE LOWER(?) ESCAPE '\\' OR EXISTS ("
                "SELECT 1 FROM detected_blocks db2 "
                "JOIN extracted_fields ef2 ON ef2.block_id=db2.id "
                f"WHERE db2.sheet_id=sh.id AND LOWER({field_text}) "
                "LIKE LOWER(?) ESCAPE '\\'))"
            )
            values.extend([pattern, pattern, pattern])
    return clauses, values


def source_sheet_count(database: Path, text: str = "") -> int:
    """Count latest worksheets matching a filename, sheet name, field or raw value."""
    clauses, values = _source_search_where(text)
    sql = f"""
    SELECT COUNT(*)
    FROM sheets sh
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    WHERE {' AND '.join(clauses)}
    """
    with connect_database(database, readonly=True) as connection:
        return int(connection.execute(sql, values).fetchone()[0])


def search_source_sheets(
    database: Path,
    text: str = "",
    limit: int = 100,
    offset: int = 0,
) -> list[dict[str, Any]]:
    """Search every imported worksheet, including unlinked and unrecognized layouts."""
    limit = max(1, min(int(limit), 1000))
    offset = max(0, int(offset))
    clauses, values = _source_search_where(text)
    sql = f"""
    SELECT sh.id AS _sheet_id,sf.file_name,sf.relative_path,sh.sheet_name,
           wv.version_number,wv.sha256 AS _sha256,ir.input_path,
           COALESCE((
             SELECT ef.cell_coordinate
             FROM detected_blocks db
             JOIN extracted_fields ef ON ef.block_id=db.id
             WHERE db.sheet_id=sh.id
             ORDER BY ef.id LIMIT 1
           ),'A1') AS first_cell,
           (SELECT COUNT(*) FROM detected_blocks db WHERE db.sheet_id=sh.id) AS block_count,
           (SELECT COUNT(*) FROM detected_blocks db JOIN extracted_fields ef ON ef.block_id=db.id
            WHERE db.sheet_id=sh.id) AS field_count
    FROM sheets sh
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    WHERE {' AND '.join(clauses)}
    ORDER BY sf.relative_path,sh.sheet_name
    LIMIT ? OFFSET ?
    """
    values.extend([limit, offset])
    with connect_database(database, readonly=True) as connection:
        records = _rows(connection, sql, values)
    for record in records:
        root = Path(str(record.pop("input_path", "") or ""))
        record["_source_path"] = str(root / str(record.get("relative_path") or ""))
    return records


def _links_by_type(links: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    return {str(item.get("link_type")): item for item in links}


def _group_related_sources(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Present several block-level artifacts from one worksheet as one human page."""
    grouped: dict[tuple[str, str, int], dict[str, Any]] = {}
    for row in rows:
        key = (
            str(row.get("relative_path") or ""),
            str(row.get("source_sheet") or ""),
            int(row.get("version_number") or 0),
        )
        target = grouped.get(key)
        if target is None:
            target = dict(row)
            target["artifact_ids"] = [int(row["artifact_id"])]
            target["artifact_types"] = [str(row.get("artifact_type") or "unknown")]
            target["relation_types"] = [str(row.get("relation_type") or "supporting")]
            grouped[key] = target
            continue
        target["artifact_ids"].append(int(row["artifact_id"]))
        target["artifact_types"].append(str(row.get("artifact_type") or "unknown"))
        target["relation_types"].append(str(row.get("relation_type") or "supporting"))
        if row.get("review_status") not in {"confirmed", "approved"}:
            target["review_status"] = row.get("review_status")
        target["start_row"] = min(
            int(target.get("start_row") or row.get("start_row") or 1),
            int(row.get("start_row") or target.get("start_row") or 1),
        )
        target["end_row"] = max(
            int(target.get("end_row") or row.get("end_row") or 1),
            int(row.get("end_row") or target.get("end_row") or 1),
        )
        target["start_column"] = min(
            int(target.get("start_column") or row.get("start_column") or 1),
            int(row.get("start_column") or target.get("start_column") or 1),
        )
        target["end_column"] = max(
            int(target.get("end_column") or row.get("end_column") or 1),
            int(row.get("end_column") or target.get("end_column") or 1),
        )
    for target in grouped.values():
        artifact_types = sorted(set(target["artifact_types"]))
        relation_types = sorted(set(target["relation_types"]))
        target["artifact_type"] = artifact_types[0] if len(artifact_types) == 1 else "mixed"
        target["relation_type"] = relation_types[0] if len(relation_types) == 1 else "mixed"
    return list(grouped.values())


def main_template_row(detail: dict[str, Any]) -> dict[str, Any]:
    """Build one row in the same visible order as the standard ``main`` template."""
    run = detail["_run"]
    links = _links_by_type(detail.get("links", []))
    confirmed_related = [
        item
        for item in detail.get("related_sources", [])
        if item.get("review_status") in {"confirmed", "approved"}
    ]
    related_types = {
        str(relation)
        for item in confirmed_related
        for relation in (
            item.get("relation_types")
            or [item.get("relation_type") or item.get("artifact_type")]
        )
    }
    link_values = {
        "tool_recipe_link": (
            "查看"
            if "tool_recipe" in links
            or related_types.intersection({"recipe_definition", "recipe"})
            else ""
        ),
        "log_link": "查看" if "log" in links else "",
        "data_link": (
            "查看"
            if "data" in links
            or related_types.intersection({"data_result", "data"})
            else ""
        ),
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
        related_sources = _rows(
            connection,
            "SELECT ra.id AS artifact_id,ra.artifact_type,ra.raw_recipe_code,"
            "ra.recipe_code_key,ra.code_source,ra.source_sheet,ra.source_cell,"
            "ra.confidence AS artifact_confidence,ra.review_status AS artifact_status,"
            "ral.relation_type,ral.match_method,ral.confidence AS match_confidence,"
            "ral.review_status,ral.match_reason,sf.file_name,sf.relative_path,"
            "wv.version_number,wv.sha256 AS _sha256,ir.input_path,db.block_key,"
            "db.start_row,db.end_row,db.start_column,db.end_column "
            "FROM run_artifact_links ral "
            "JOIN recipe_artifacts ra ON ra.id=ral.artifact_id "
            "JOIN workbook_versions wv ON wv.id=ra.workbook_version_id "
            "JOIN source_files sf ON sf.id=wv.source_file_id "
            "LEFT JOIN import_runs ir ON ir.id=wv.import_run_id "
            "LEFT JOIN detected_blocks db ON db.id=ra.block_id "
            "WHERE ral.run_id=? "
            "ORDER BY CASE ral.review_status WHEN 'confirmed' THEN 0 WHEN 'approved' THEN 0 "
            "ELSE 1 END,sf.relative_path,ra.source_sheet,"
            "COALESCE(db.start_row,999999),COALESCE(db.start_column,999999),ra.id",
            [int(run_id)],
        )
    related_sources = _group_related_sources(related_sources)
    for source in related_sources:
        root = Path(str(source.pop("input_path", "") or ""))
        source["_source_path"] = str(root / str(source.get("relative_path") or ""))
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
            "related_sources": len(related_sources),
        },
        "_run": run,
        "tool_model": capabilities,
        "recipe_steps": steps,
        "recipe_parameters": parameters,
        "measurements": measurements,
        "logs": logs,
        "related_sources": related_sources,
    }
    detail["main_row"] = main_template_row(detail)
    return detail


def detail_source_location(detail: dict[str, Any], tab: str) -> dict[str, Any] | None:
    """Resolve a UI tab to its original workbook sheet and cell."""
    if tab.startswith("related:"):
        try:
            artifact_id = int(tab.split(":", 1)[1])
        except ValueError as exc:
            raise ValueError(f"不支援的相關資料：{tab}") from exc
        source = next(
            (
                item
                for item in detail.get("related_sources", [])
                if int(item.get("artifact_id", -1)) == artifact_id
            ),
            None,
        )
        if source is None:
            return None
        return {
            "sheet": str(source.get("source_sheet") or "Sheet1"),
            "cell": str(source.get("source_cell") or "A1"),
            "source_path": str(source.get("_source_path") or ""),
            "sha256": str(source.get("_sha256") or ""),
            "relative_path": str(source.get("relative_path") or ""),
            "version_number": int(source.get("version_number") or 1),
        }
    if tab not in DETAIL_TABS:
        raise ValueError(f"不支援的分頁：{tab}")
    run = detail["_run"]
    common = {
        "source_path": str(run.get("_source_path") or ""),
        "sha256": str(run.get("_sha256") or ""),
        "relative_path": str(run.get("relative_path") or ""),
        "version_number": int(run.get("version_number") or 1),
    }
    if tab == "main":
        return {
            "sheet": str(run.get("source_sheet") or "main"),
            "cell": str(run.get("source_cell") or "A1"),
            **common,
        }
    if tab == "tool model":
        rows = detail.get("tool_model") or []
        return {
            "sheet": str(rows[0].get("source_sheet") if rows else "tool model"),
            "cell": str(rows[0].get("source_cell") if rows else "A1"),
            **common,
        }
    link_type = {"tool RCP": "tool_recipe", "log": "log", "data": "data"}[tab]
    link = _links_by_type(detail.get("links", [])).get(link_type)
    if link is None:
        return None
    return {
        "sheet": str(link.get("target_sheet") or tab),
        "cell": str(link.get("target_cell") or "A1"),
        **common,
    }


def detail_sections(detail: dict[str, Any]) -> list[dict[str, Any]]:
    """List only sections that have content, followed by cross-file related sources."""
    sections: list[dict[str, Any]] = [{"key": "main", "label": "Main 目錄"}]
    if detail.get("tool_model"):
        sections.append({"key": "tool model", "label": "機台規格"})
    if detail.get("recipe_steps") or detail.get("recipe_parameters"):
        sections.append({"key": "tool RCP", "label": "Recipe"})
    if detail.get("logs"):
        sections.append({"key": "log", "label": "Log"})
    if detail.get("measurements"):
        sections.append({"key": "data", "label": "Data / TEM"})
    for source in detail.get("related_sources", []):
        relation = str(source.get("relation_type") or source.get("artifact_type") or "related")
        role_label = {
            "recipe_definition": "Recipe",
            "data_result": "Data / TEM",
            "supporting": "相關資料",
            "recipe": "Recipe",
            "data": "Data / TEM",
            "mixed": "Recipe / Data",
        }.get(relation, relation)
        status = str(source.get("review_status") or "review")
        status_label = "已連結" if status in {"confirmed", "approved"} else "待確認"
        sections.append(
            {
                "key": f"related:{source['artifact_id']}",
                "label": f"{role_label}｜{source.get('file_name')}｜{status_label}",
                "status": status,
            }
        )
    return sections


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


def _numeric_value(value: Any) -> float | None:
    """Parse a stored numeric cell without altering its original text."""
    if value in (None, "") or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).strip().replace(",", ""))
    except ValueError:
        return None


def xy_variable_catalog(database: Path, run_ids: list[int]) -> dict[str, Any]:
    """List numeric X/Y from integrated sheets and confirmed cross-file artifacts."""
    unique_ids = list(dict.fromkeys(int(value) for value in run_ids))
    if not unique_ids:
        return {"x": [], "y": [], "warnings": []}
    placeholders = ",".join("?" for _ in unique_ids)
    x_sql = f"""
    SELECT srp.run_id,srp.step_index,srp.step_name,srp.normalized_parameter_name,srp.unit,
           srp.raw_parameter_name,srp.numeric_value
    FROM standardized_recipe_parameters srp
    WHERE srp.run_id IN ({placeholders}) AND srp.numeric_value IS NOT NULL
    """
    y_sql = f"""
    SELECT sm.run_id,sm.normalized_metric_name,sm.unit,sm.raw_metric_name,sm.numeric_value
    FROM standardized_measurements sm
    WHERE sm.run_id IN ({placeholders}) AND sm.numeric_value IS NOT NULL
    """
    artifact_sql = f"""
    SELECT ral.run_id,ra.artifact_type,dn.source_row,dn.label AS node_label,
           ef.raw_field_name,ef.normalized_field_name,ef.normalized_value,
           COALESCE(ef.normalized_unit,ef.raw_unit) AS unit
    FROM run_artifact_links ral
    JOIN recipe_artifacts ra ON ra.id=ral.artifact_id
    JOIN extracted_fields ef ON ef.block_id=ra.block_id
    LEFT JOIN data_nodes dn ON dn.id=ef.node_id
    WHERE ral.run_id IN ({placeholders})
      AND ral.review_status IN ('confirmed','approved')
      AND ef.field_role='measure' AND ef.data_type IN ('number','number_text')
    """
    with connect_database(database, readonly=True) as connection:
        standard_x = _rows(connection, x_sql, unique_ids)
        standard_y = _rows(connection, y_sql, unique_ids)
        artifact_rows = _rows(connection, artifact_sql, unique_ids)

    x_groups: dict[tuple[Any, ...], dict[str, Any]] = {}
    y_groups: dict[tuple[Any, ...], dict[str, Any]] = {}

    def add_x(
        run_id: int,
        step_index: Any,
        step_name: Any,
        normalized_name: Any,
        unit: Any,
        raw_name: Any,
    ) -> None:
        identity = (step_index, step_name, normalized_name, unit)
        group = x_groups.setdefault(
            identity,
            {
                "step_index": step_index,
                "step_name": step_name,
                "normalized_parameter_name": normalized_name,
                "unit": unit,
                "_run_ids": set(),
                "_raw_names": set(),
                "numeric_points": 0,
            },
        )
        group["_run_ids"].add(int(run_id))
        group["_raw_names"].add(str(raw_name or normalized_name or "參數"))
        group["numeric_points"] += 1

    def add_y(run_id: int, normalized_name: Any, unit: Any, raw_name: Any) -> None:
        identity = (normalized_name, unit)
        group = y_groups.setdefault(
            identity,
            {
                "normalized_metric_name": normalized_name,
                "unit": unit,
                "_run_ids": set(),
                "_raw_names": set(),
                "numeric_points": 0,
            },
        )
        group["_run_ids"].add(int(run_id))
        group["_raw_names"].add(str(raw_name or normalized_name or "量測"))
        group["numeric_points"] += 1

    for row in standard_x:
        add_x(
            int(row["run_id"]), row.get("step_index"), row.get("step_name"),
            row.get("normalized_parameter_name"), row.get("unit"),
            row.get("raw_parameter_name"),
        )
    for row in standard_y:
        add_y(
            int(row["run_id"]), row.get("normalized_metric_name"), row.get("unit"),
            row.get("raw_metric_name"),
        )
    for row in artifact_rows:
        if _numeric_value(row.get("normalized_value")) is None:
            continue
        artifact_type = str(row.get("artifact_type") or "")
        if artifact_type in {"recipe", "mixed"}:
            add_x(
                int(row["run_id"]), row.get("source_row"), row.get("node_label"),
                row.get("normalized_field_name"), row.get("unit"), row.get("raw_field_name"),
            )
        if artifact_type in {"data", "mixed"}:
            add_y(
                int(row["run_id"]), row.get("normalized_field_name"), row.get("unit"),
                row.get("raw_field_name"),
            )

    x_rows = sorted(
        x_groups.values(),
        key=lambda row: (
            row.get("step_index") is None,
            row.get("step_index") or 0,
            str(row.get("step_name") or ""),
            str(row.get("normalized_parameter_name") or ""),
            str(row.get("unit") or ""),
        ),
    )
    y_rows = sorted(
        y_groups.values(),
        key=lambda row: (
            str(row.get("normalized_metric_name") or ""),
            str(row.get("unit") or ""),
        ),
    )
    for row in x_rows:
        row["run_count"] = len(row.pop("_run_ids"))
        row["raw_names"] = ", ".join(sorted(row.pop("_raw_names")))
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
        row["run_count"] = len(row.pop("_run_ids"))
        row["raw_names"] = ", ".join(sorted(row.pop("_raw_names")))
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
    artifact_sql = f"""
    SELECT ral.run_id,ra.id AS artifact_id,ra.artifact_type,dn.id AS node_id,
           dn.source_row,dn.label AS node_label,ef.raw_field_name,
           ef.normalized_field_name,ef.raw_value,ef.normalized_value,
           COALESCE(ef.normalized_unit,ef.raw_unit) AS unit,ef.data_type,
           ef.field_role,ef.cell_coordinate AS source_cell,ra.source_sheet,
           sf.relative_path
    FROM run_artifact_links ral
    JOIN recipe_artifacts ra ON ra.id=ral.artifact_id
    JOIN workbook_versions wv ON wv.id=ra.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    JOIN extracted_fields ef ON ef.block_id=ra.block_id
    LEFT JOIN data_nodes dn ON dn.id=ef.node_id
    WHERE ral.run_id IN ({placeholders})
      AND ral.review_status IN ('confirmed','approved')
    ORDER BY ral.run_id,ra.id,dn.source_row,ef.id
    """
    with connect_database(database, readonly=True) as connection:
        x_rows = _rows(connection, x_sql, run_id_list)
        y_rows = _rows(connection, y_sql, run_id_list)
        artifact_rows = _rows(connection, artifact_sql, run_id_list)

    artifact_contexts: defaultdict[tuple[int, int, int], dict[str, Any]] = defaultdict(dict)
    for row in artifact_rows:
        if row.get("field_role") == "measure":
            continue
        context_key = (
            int(row["run_id"]),
            int(row["artifact_id"]),
            int(row.get("node_id") or 0),
        )
        artifact_contexts[context_key][str(row.get("raw_field_name") or "欄位")] = row.get(
            "raw_value"
        )
    for row in artifact_rows:
        if row.get("field_role") != "measure":
            continue
        numeric = _numeric_value(row.get("normalized_value"))
        if numeric is None:
            continue
        common = {
            "run_id": row.get("run_id"),
            "raw_value": row.get("raw_value"),
            "numeric_value": numeric,
            "unit": row.get("unit"),
            "source_sheet": row.get("source_sheet"),
            "source_cell": row.get("source_cell"),
            "relative_path": row.get("relative_path"),
        }
        artifact_type = str(row.get("artifact_type") or "")
        if artifact_type in {"recipe", "mixed"}:
            x_rows.append(
                {
                    **common,
                    "step_index": row.get("source_row"),
                    "step_name": row.get("node_label"),
                    "raw_parameter_name": row.get("raw_field_name"),
                    "normalized_parameter_name": row.get("normalized_field_name"),
                }
            )
        if artifact_type in {"data", "mixed"}:
            context_key = (
                int(row["run_id"]),
                int(row["artifact_id"]),
                int(row.get("node_id") or 0),
            )
            context = artifact_contexts.get(context_key, {})
            sample_id = next(
                (
                    value
                    for label, value in context.items()
                    if re.search(r"sample|specimen|試片", label, re.IGNORECASE)
                ),
                None,
            )
            y_rows.append(
                {
                    **common,
                    "sample_id": sample_id,
                    "sample_column": row.get("source_row"),
                    "context_json": json.dumps(context, ensure_ascii=False, default=str),
                    "raw_metric_name": row.get("raw_field_name"),
                    "normalized_metric_name": row.get("normalized_field_name"),
                    "replicate_index": row.get("source_row"),
                }
            )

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


# Folder-role Recipe/Data workbooks deliberately keep their original one-sheet
# layout.  These identifiers describe row/column context and must never become
# candidate model features merely because they contain numbers.
_CODE_IDENTITY_LABELS = {
    "code",
    "id",
    "index",
    "no",
    "number",
    "recipe",
    "recipecode",
    "recipeid",
    "rcp",
    "rcpcode",
    "sample",
    "sampleid",
    "site",
    "siteid",
    "point",
    "pointid",
    "location",
    "step",
    "stepid",
    "stepno",
    "stepnumber",
    "sequence",
    "sequenceno",
    "row",
    "column",
    "lot",
    "lotid",
    "wafer",
    "waferid",
    "die",
    "dieid",
    "runid",
    "experimentid",
    "timeindex",
    "imageno",
    "樣品",
    "樣品編號",
    "位置",
    "站點",
    "序號",
    "編號",
    "步驟",
    "步驟編號",
    "配方",
    "配方編號",
}
_CODE_TABLE_AXES = {
    "step",
    "stepno",
    "stepnumber",
    "phase",
    "stage",
    "sample",
    "sampleid",
    "site",
    "index",
    "parameter",
    "parametername",
    "variable",
    "variablename",
    "metric",
    "measurement",
    "步驟",
    "樣品",
    "位置",
    "參數",
    "變數",
    "量測",
}
_CODE_PARAMETER_AXES = {
    "parameter",
    "parametername",
    "variable",
    "variablename",
    "metric",
    "measurement",
    "參數",
    "變數",
    "量測",
}
_CODE_VALUE_AXES = {
    "value",
    "setting",
    "setpoint",
    "recipevalue",
    "parametervalue",
    "數值",
    "設定值",
}
_CODE_UNIT_SUFFIX = re.compile(r"\s*[\(\[]\s*([^\)\]]+?)\s*[\)\]]\s*$")


def _code_label_key(value: Any) -> str:
    """Return a compact comparison key for a human worksheet label."""
    return re.sub(r"[\W_]+", "", str(value or "").strip(), flags=re.UNICODE).casefold()


def _code_header_parts(value: Any) -> tuple[str, str, str]:
    """Split one worksheet header into raw label, normalized name and unit."""
    raw = str(value or "").strip()
    match = _CODE_UNIT_SUFFIX.search(raw)
    unit = match.group(1).strip() if match else ""
    name = raw[: match.start()].strip() if match else raw
    return raw, _slug(name, "variable").casefold(), unit


def _code_is_identifier(value: Any) -> bool:
    return _code_label_key(_code_header_parts(value)[1]) in _CODE_IDENTITY_LABELS


def _code_nonempty(row: list[Any]) -> list[tuple[int, Any]]:
    return [(index, value) for index, value in enumerate(row) if value not in (None, "")]


def _code_table_header(matrix: list[list[Any]], row_index: int) -> bool:
    """Detect a likely table header without requiring any fixed workbook template."""
    row = matrix[row_index]
    populated = _code_nonempty(row)
    if len(populated) < 2:
        return False
    string_headers = [value for _column, value in populated if isinstance(value, str)]
    if len(string_headers) < 2:
        return False
    header_keys = [_code_label_key(value) for _column, value in populated]
    non_identity = sum(key not in _CODE_IDENTITY_LABELS for key in header_keys)
    if not any(key in _CODE_TABLE_AXES for key in header_keys) and non_identity < 2:
        return False

    for candidate in matrix[row_index + 1 : row_index + 13]:
        if not _code_nonempty(candidate):
            break
        for column, value in enumerate(candidate):
            if column >= len(row) or row[column] in (None, ""):
                continue
            if _code_is_identifier(row[column]):
                continue
            if _numeric_value(value) is not None:
                return True
    return False


def _code_feature_point(
    *,
    role: str,
    recipe_code: str,
    raw_name: Any,
    raw_value: Any,
    step_name: Any,
    row_label: Any,
    relative_path: str,
    sheet_name: str,
    row_number: int,
    column_number: int,
    context: dict[str, Any] | None = None,
) -> dict[str, Any] | None:
    if raw_name in (None, "") or raw_value in (None, "") or _code_is_identifier(raw_name):
        return None
    raw_header, normalized_name, unit = _code_header_parts(raw_name)
    if not normalized_name or _code_label_key(normalized_name) in _CODE_VALUE_AXES:
        return None
    step = str(step_name or "").strip() if role == "X" else ""
    key = _encode_key(
        f"CODE_{role}",
        _slug(step, "").casefold() if step else "",
        normalized_name,
        unit.casefold(),
    )
    return {
        "role": role,
        "recipe_code": recipe_code,
        "key": key,
        "normalized_name": normalized_name,
        "original_variable": raw_header,
        "step_name": step,
        "row_label": "" if row_label in (None, "") else str(row_label),
        "context": dict(context or {}),
        "raw_value": raw_value,
        "numeric_value": _numeric_value(raw_value),
        "unit": unit,
        "source_file": relative_path,
        "source_sheet": sheet_name,
        "source_cell": f"{get_column_letter(column_number)}{row_number}",
    }


def _code_snapshot_points(
    matrix: list[list[Any]],
    *,
    role: str,
    recipe_code: str,
    relative_path: str,
    sheet_name: str,
) -> list[dict[str, Any]]:
    """Extract permissive feature candidates from one immutable sheet snapshot.

    Both ordinary header tables and vertical key/value sheets are supported.
    Text values are retained here; the public catalog later exposes only
    variables having at least one numeric point.
    """
    rows = [row if isinstance(row, list) else [row] for row in matrix]
    regions: list[tuple[int, int]] = []
    scan_index = 0
    while scan_index < len(rows):
        if not _code_table_header(rows, scan_index):
            scan_index += 1
            continue
        end_index = len(rows)
        for candidate_index in range(scan_index + 1, len(rows)):
            if not _code_nonempty(rows[candidate_index]):
                end_index = candidate_index
                break
        regions.append((scan_index, end_index))
        scan_index = max(scan_index + 1, end_index + 1)
    consumed: set[int] = set()
    points: list[dict[str, Any]] = []

    for header_index, end_index in regions:
        if end_index <= header_index + 1:
            continue
        header = rows[header_index]
        data_rows = rows[header_index + 1 : end_index]
        consumed.update(range(header_index, end_index))
        first_key = _code_label_key(header[0] if header else "")
        second_key = _code_label_key(header[1] if len(header) > 1 else "")

        # ``Parameter | Value`` is a key/value list with an explicit header.
        if first_key in _CODE_PARAMETER_AXES and second_key in _CODE_VALUE_AXES:
            for offset, data_row in enumerate(data_rows, header_index + 2):
                if len(data_row) < 2:
                    continue
                point = _code_feature_point(
                    role=role,
                    recipe_code=recipe_code,
                    raw_name=data_row[0],
                    raw_value=data_row[1],
                    step_name="",
                    row_label=data_row[0],
                    relative_path=relative_path,
                    sheet_name=sheet_name,
                    row_number=offset,
                    column_number=2,
                )
                if point is not None:
                    points.append(point)
            continue

        # Data commonly puts sample IDs across the top and metric names down
        # the first column.  Recipe sheets sometimes use the same shape for
        # step names across columns.
        transposed = first_key in _CODE_PARAMETER_AXES or (
            (not header or header[0] in (None, "")) and len(_code_nonempty(header)) >= 2
        )
        if transposed:
            for row_offset, data_row in enumerate(data_rows, header_index + 2):
                raw_name = data_row[0] if data_row else None
                for column_index in range(1, min(len(header), len(data_row))):
                    point = _code_feature_point(
                        role=role,
                        recipe_code=recipe_code,
                        raw_name=raw_name,
                        raw_value=data_row[column_index],
                        step_name=header[column_index] if role == "X" else "",
                        row_label=header[column_index],
                        relative_path=relative_path,
                        sheet_name=sheet_name,
                        row_number=row_offset,
                        column_number=column_index + 1,
                        context={"column_label": header[column_index]},
                    )
                    if point is not None:
                        points.append(point)
            continue

        step_column = next(
            (
                column
                for column, value in enumerate(header)
                if _code_label_key(value) in {"step", "stepno", "stepnumber", "phase", "步驟"}
            ),
            None,
        )
        for row_offset, data_row in enumerate(data_rows, header_index + 2):
            step_name = (
                data_row[step_column]
                if role == "X" and step_column is not None and step_column < len(data_row)
                else ""
            )
            row_label = data_row[0] if data_row else ""
            context = {
                str(raw_name): data_row[column_index]
                for column_index, raw_name in enumerate(header)
                if column_index < len(data_row)
                and raw_name not in (None, "")
                and _code_is_identifier(raw_name)
            }
            for column_index, raw_name in enumerate(header):
                if column_index >= len(data_row):
                    continue
                point = _code_feature_point(
                    role=role,
                    recipe_code=recipe_code,
                    raw_name=raw_name,
                    raw_value=data_row[column_index],
                    step_name=step_name,
                    row_label=row_label,
                    relative_path=relative_path,
                    sheet_name=sheet_name,
                    row_number=row_offset,
                    column_number=column_index + 1,
                    context=context,
                )
                if point is not None:
                    points.append(point)

    # Remaining two-cell records are interpreted as vertical key/value pairs.
    for row_index, row in enumerate(rows, 1):
        if row_index - 1 in consumed:
            continue
        populated = _code_nonempty(row)
        if len(populated) != 2:
            continue
        (name_column, raw_name), (value_column, raw_value) = populated
        if not isinstance(raw_name, str):
            continue
        point = _code_feature_point(
            role=role,
            recipe_code=recipe_code,
            raw_name=raw_name,
            raw_value=raw_value,
            step_name="",
            row_label=raw_name,
            relative_path=relative_path,
            sheet_name=sheet_name,
            row_number=row_index,
            column_number=value_column + 1,
        )
        if point is not None:
            points.append(point)
    return points


def _code_snapshot_matrix(
    database: Path,
    source: dict[str, Any],
) -> list[list[Any]] | None:
    """Load one exact immutable snapshot selected by the recipe directory."""
    with connect_database(database, readonly=True) as connection:
        row = connection.execute(
            "SELECT sh.snapshot_json FROM sheets sh "
            "JOIN workbook_versions wv ON wv.id=sh.workbook_version_id "
            "JOIN source_files sf ON sf.id=wv.source_file_id "
            "WHERE sf.relative_path=? AND wv.version_number=? AND sh.sheet_name=?",
            (
                str(source.get("relative_path") or ""),
                int(source.get("_version_number") or 0),
                str(source.get("sheet_name") or ""),
            ),
        ).fetchone()
    if row is None:
        return None
    try:
        matrix = json.loads(row[0] or "null")
    except (TypeError, ValueError, json.JSONDecodeError):
        return None
    if not isinstance(matrix, list):
        return None
    return [item if isinstance(item, list) else [item] for item in matrix]


def _collect_code_xy_points(
    database: Path,
    recipe_codes: list[str],
) -> tuple[list[dict[str, str]], list[dict[str, Any]], list[str]]:
    """Resolve unique role pages and parse their snapshots without leaking internals."""
    code_rows: list[dict[str, str]] = []
    points: list[dict[str, Any]] = []
    warnings: list[str] = []
    seen: set[str] = set()
    for requested in recipe_codes:
        display_code = str(requested or "").strip()
        result = lookup_recipe_code(database, display_code, include_private=True)
        key = str(result.get("recipe_code_key") or "")
        if not key or key in seen:
            continue
        seen.add(key)
        code_rows.append({"recipe_code": display_code, "recipe_code_key": key})
        sources = list(result.get("sources", []))
        for folder_role, role in (("recipe", "X"), ("data", "Y")):
            role_sources = [
                source for source in sources if source.get("folder_role") == folder_role
            ]
            if not role_sources:
                warnings.append(f"{display_code}: 找不到 {folder_role.title()} 來源，該角色留白。")
                continue
            if len(role_sources) > 1:
                warnings.append(
                    f"{display_code}: {folder_role.title()} 有 {len(role_sources)} 個同編號來源，"
                    "為避免誤合併已排除。"
                )
                continue
            source = role_sources[0]
            if source.get("review_status") == "review_required":
                warnings.append(
                    f"{display_code}: {folder_role.title()} 來源需要人工確認，已排除。"
                )
                continue
            matrix = _code_snapshot_matrix(database, source)
            if matrix is None:
                warnings.append(
                    f"{display_code}: {folder_role.title()} 的匯入快照無法讀取，已排除。"
                )
                continue
            points.extend(
                _code_snapshot_points(
                    matrix,
                    role=role,
                    recipe_code=display_code,
                    relative_path=str(source.get("relative_path") or ""),
                    sheet_name=str(source.get("sheet_name") or ""),
                )
            )
    return code_rows, points, list(dict.fromkeys(warnings))


def _code_catalog(
    code_rows: list[dict[str, str]],
    points: list[dict[str, Any]],
    warnings: list[str],
) -> dict[str, Any]:
    grouped: dict[str, dict[str, Any]] = {}
    for point in points:
        key = str(point["key"])
        target = grouped.setdefault(
            key,
            {
                "key": key,
                "role": point["role"],
                "normalized_name": point["normalized_name"],
                "step_name": point["step_name"],
                "unit": point["unit"],
                "_raw_names": set(),
                "_numeric_codes": set(),
                "numeric_value_count": 0,
            },
        )
        target["_raw_names"].add(str(point["original_variable"]))
        if point.get("numeric_value") is not None:
            target["_numeric_codes"].add(str(point["recipe_code"]))
            target["numeric_value_count"] += 1

    x: list[dict[str, Any]] = []
    y: list[dict[str, Any]] = []
    for target in grouped.values():
        if not target["numeric_value_count"]:
            continue
        target["raw_names"] = ", ".join(sorted(target.pop("_raw_names")))
        target["code_count"] = len(target.pop("_numeric_codes"))
        unit = (
            f" ({target['unit']})"
            if target.get("unit")
            and str(target["unit"]).casefold() not in str(target["raw_names"]).casefold()
            else ""
        )
        step = f"{target['step_name']} · " if target.get("step_name") else ""
        target["label"] = (
            f"{step}{target['raw_names']}{unit} · "
            f"{target['code_count']}/{len(code_rows)} codes"
        )
        (x if target["role"] == "X" else y).append(target)
    ordering = lambda item: (
        str(item.get("step_name") or ""),
        str(item.get("normalized_name") or ""),
        str(item.get("unit") or ""),
    )
    return {
        "x": sorted(x, key=ordering),
        "y": sorted(y, key=ordering),
        "warnings": list(warnings),
    }


def code_xy_variable_catalog(database: Path, recipe_codes: list[str]) -> dict[str, Any]:
    """List numeric X/Y variables found in unique folder-role Recipe/Data snapshots.

    Recipe code selection is exact.  The catalog is the union across requested
    codes; a variable may therefore be absent from some exported rows.
    """
    code_rows, points, warnings = _collect_code_xy_points(database, recipe_codes)
    return _code_catalog(code_rows, points, warnings)


def _code_export_columns(features: list[dict[str, Any]], role: str) -> dict[str, str]:
    names: dict[str, str] = {}
    used: set[str] = set()
    for feature in features:
        pieces = [role]
        if role == "X" and feature.get("step_name"):
            pieces.append(_slug(feature["step_name"], "step").casefold())
        pieces.append(_slug(feature.get("normalized_name"), "variable").casefold())
        base = "_".join(pieces)
        name = base
        suffix = 2
        while name in used:
            name = f"{base}_{suffix}"
            suffix += 1
        used.add(name)
        names[str(feature["key"])] = name
    return names


def build_code_xy_export(
    database: Path,
    recipe_codes: list[str],
    x_keys: list[str],
    y_keys: list[str],
    y_aggregation: str = "median",
) -> dict[str, Any]:
    """Build one wide row per Recipe code plus traceable raw and dictionary rows."""
    if y_aggregation not in Y_AGGREGATIONS:
        raise ValueError(f"Unsupported Y aggregation: {y_aggregation}")
    code_rows, points, warnings = _collect_code_xy_points(database, recipe_codes)
    if not code_rows:
        raise ValueError("At least one Recipe code is required.")
    catalog = _code_catalog(code_rows, points, warnings)
    available_x = {str(item["key"]): item for item in catalog["x"]}
    available_y = {str(item["key"]): item for item in catalog["y"]}
    selected_x = [available_x[key] for key in dict.fromkeys(x_keys) if key in available_x]
    selected_y = [available_y[key] for key in dict.fromkeys(y_keys) if key in available_y]
    if not selected_x:
        raise ValueError("Select at least one numeric Recipe variable for X.")
    if not selected_y:
        raise ValueError("Select at least one numeric Data variable for Y.")

    x_columns = _code_export_columns(selected_x, "X")
    y_columns = _code_export_columns(selected_y, "Y")
    selected_keys = set(x_columns) | set(y_columns)
    value_columns = [*x_columns.values(), *y_columns.values()]
    wide_by_code: dict[str, dict[str, Any]] = {
        row["recipe_code_key"]: {
            "recipe_code": row["recipe_code"],
            **{column: None for column in value_columns},
        }
        for row in code_rows
    }
    point_groups: defaultdict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    raw_long: list[dict[str, Any]] = []
    code_keys_by_display = {row["recipe_code"]: row["recipe_code_key"] for row in code_rows}
    for point in points:
        feature_key = str(point["key"])
        if feature_key not in selected_keys:
            continue
        code_key = code_keys_by_display.get(str(point["recipe_code"]))
        if not code_key:
            continue
        point_groups[(code_key, feature_key)].append(point)
        raw_long.append(
            {
                "role": point["role"],
                "recipe_code": point["recipe_code"],
                "variable": point["normalized_name"],
                "original_variable": point["original_variable"],
                "step": point["step_name"],
                "row_label": point["row_label"],
                "context": json.dumps(
                    point.get("context", {}), ensure_ascii=False, default=str
                ),
                "raw_value": point["raw_value"],
                "numeric_value": point["numeric_value"],
                "unit": point["unit"],
                "source_file": point["source_file"],
                "source_sheet": point["source_sheet"],
                "source_cell": point["source_cell"],
            }
        )

    conflict_count = 0
    for (code_key, feature_key), group in point_groups.items():
        numeric = [float(item["numeric_value"]) for item in group if item["numeric_value"] is not None]
        if feature_key in x_columns:
            unique = set(numeric)
            if len(unique) == 1:
                wide_by_code[code_key][x_columns[feature_key]] = numeric[0]
            elif len(unique) > 1:
                conflict_count += 1
        elif feature_key in y_columns:
            wide_by_code[code_key][y_columns[feature_key]] = _aggregate(numeric, y_aggregation)
    if conflict_count:
        warnings.append(
            f"{conflict_count} 個 Recipe code／X 變數有互相衝突的數值，wide 已留白；raw_long 全數保留。"
        )

    dictionary: list[dict[str, Any]] = []
    for feature in selected_x:
        dictionary.append(
            {
                "role": "X",
                "export_column": x_columns[str(feature["key"])],
                "normalized_variable": feature["normalized_name"],
                "original_variable_examples": feature["raw_names"],
                "step": feature["step_name"],
                "unit": feature["unit"],
                "code_coverage": f"{feature['code_count']}/{len(code_rows)}",
                "aggregation": "one value; conflicting duplicates left blank",
                "source_section": "Recipe folder snapshot",
            }
        )
    for feature in selected_y:
        dictionary.append(
            {
                "role": "Y",
                "export_column": y_columns[str(feature["key"])],
                "normalized_variable": feature["normalized_name"],
                "original_variable_examples": feature["raw_names"],
                "step": "",
                "unit": feature["unit"],
                "code_coverage": f"{feature['code_count']}/{len(code_rows)}",
                "aggregation": f"{y_aggregation} within each Recipe code",
                "source_section": "Data folder snapshot",
            }
        )
    return {
        "wide": list(wide_by_code.values()),
        "raw_long": raw_long,
        "dictionary": dictionary,
        "warnings": list(dict.fromkeys(warnings)),
    }


def code_xy_export_zip(package: dict[str, Any]) -> bytes:
    """Pack a code-based X/Y package using the same public CSV contract."""
    stream = BytesIO()
    readme = (
        "Etch Data Tool：Recipe-code X/Y 匯出\n"
        "ml_xy_wide.csv：每個 Recipe code 一列；X_ 是 Recipe 數值，Y_ 是 Data 數值。\n"
        "selected_raw_long.csv：保留所選變數的原始文字、數值、單位與 Excel 相對位置。\n"
        "variable_dictionary.csv：說明輸出欄名、來源名稱、step、單位、涵蓋率與聚合方式。\n"
        "Y 同一 metric 有多點時依匯出設定聚合；預設為 median。缺少的變數維持空白，不補值。\n"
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
