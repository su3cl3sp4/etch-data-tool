from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any
import sqlite3

from .cross_file import normalize_recipe_code
from .database import connect_database


ACTIVE_VERSIONS = """
active_versions AS (
  SELECT irf.workbook_version_id AS id
  FROM import_run_files irf
  WHERE irf.import_run_id=(
    SELECT MAX(id) FROM import_runs WHERE status='completed'
  )
    AND irf.workbook_version_id IS NOT NULL
    AND irf.scan_status NOT IN ('duplicate_content_conflict','failed')
  UNION
  SELECT wv.id
  FROM workbook_versions wv
  WHERE NOT EXISTS (SELECT 1 FROM import_run_files)
    AND wv.version_number=(
      SELECT MAX(wv2.version_number) FROM workbook_versions wv2
      WHERE wv2.source_file_id=wv.source_file_id
    )
)
"""


def _rows(
    connection: sqlite3.Connection,
    sql: str,
    values: tuple[Any, ...] = (),
) -> list[dict[str, Any]]:
    connection.row_factory = sqlite3.Row
    return [dict(row) for row in connection.execute(sql, values)]


def _source_status(statuses: set[str], duplicate_pages: bool) -> str:
    """Return a human-facing availability state without claiming a false link."""
    if duplicate_pages:
        return "review_required"
    if statuses.intersection({"conflict", "ambiguous", "review_required"}):
        return "review_required"
    if statuses.intersection({"matched", "confirmed", "approved"}):
        return "linked"
    return "available"


def _group_sources(
    rows: list[dict[str, Any]],
    *,
    include_private: bool,
) -> list[dict[str, Any]]:
    grouped: dict[tuple[str, str, int], dict[str, Any]] = {}
    internal: defaultdict[tuple[str, str, int], dict[str, Any]] = defaultdict(
        lambda: {
            "statuses": set(),
            "types": set(),
            "code_sources": set(),
            "artifact_ids": [],
            "block_ids": [],
        }
    )
    for row in rows:
        key = (
            str(row.get("relative_path") or ""),
            str(row.get("sheet_name") or ""),
            int(row.get("version_number") or 0),
        )
        details = internal[key]
        details["statuses"].add(str(row.get("review_status") or "unmatched"))
        details["types"].add(str(row.get("artifact_type") or "unknown"))
        details["code_sources"].add(str(row.get("code_source") or "unknown"))
        details["artifact_ids"].append(int(row["artifact_id"]))
        if row.get("block_id") is not None:
            details["block_ids"].append(int(row["block_id"]))
        target = grouped.get(key)
        if target is None:
            target = {
                "recipe_code": row.get("raw_recipe_code") or Path(key[0]).stem,
                "file_name": row.get("file_name"),
                "relative_path": key[0],
                "sheet_name": key[1],
                "source_cell": row.get("source_cell") or "A1",
                "artifact_type": row.get("artifact_type") or "unknown",
                "artifact_types": [],
                "review_status": "available",
                "confidence": float(row.get("confidence") or 0.0),
                "code_sources": [],
                "block_count": 0,
                "start_row": row.get("start_row"),
                "end_row": row.get("end_row"),
                "start_column": row.get("start_column"),
                "end_column": row.get("end_column"),
            }
            if include_private:
                root = Path(str(row.get("input_path") or ""))
                target.update(
                    {
                        "_source_path": str(root / key[0]),
                        "_sha256": row.get("sha256"),
                        "_version_number": key[2],
                    }
                )
            grouped[key] = target
        else:
            target["confidence"] = max(
                float(target.get("confidence") or 0.0),
                float(row.get("confidence") or 0.0),
            )
            for field, operation in (
                ("start_row", min),
                ("start_column", min),
                ("end_row", max),
                ("end_column", max),
            ):
                current = target.get(field)
                incoming = row.get(field)
                if incoming is not None:
                    target[field] = incoming if current is None else operation(int(current), int(incoming))

    duplicate_pages = len(grouped) > 1
    for key, target in grouped.items():
        details = internal[key]
        artifact_types = sorted(details["types"])
        target["artifact_types"] = artifact_types
        target["artifact_type"] = (
            artifact_types[0] if len(artifact_types) == 1 else "mixed"
        )
        target["code_sources"] = sorted(details["code_sources"])
        target["block_count"] = len(set(details["block_ids"]))
        target["review_status"] = _source_status(
            set(details["statuses"]),
            duplicate_pages,
        )
        if include_private:
            target["_artifact_ids"] = sorted(set(details["artifact_ids"]))
            target["_block_ids"] = sorted(set(details["block_ids"]))
    return sorted(
        grouped.values(),
        key=lambda item: (str(item["relative_path"]), str(item["sheet_name"])),
    )


def lookup_recipe_code(
    database: Path,
    recipe_code: str,
    *,
    include_private: bool = False,
) -> dict[str, Any]:
    """Look up one exact Recipe code without requiring a standardized Main sheet.

    The two equality predicates use indexed ``recipe_code_key`` columns.  Main
    rows only enrich the result; code-named source pages remain first-class
    results when Main is absent or cannot be parsed.
    """
    key = normalize_recipe_code(recipe_code)
    empty = {
        "query": recipe_code,
        "recipe_code_key": key,
        "found": False,
        "source_count": 0,
        "main_entry_count": 0,
        "sources": [],
        "main_entries": [],
    }
    if not key:
        return empty
    artifact_sql = f"""
    WITH {ACTIVE_VERSIONS}
    SELECT ra.id AS artifact_id,ra.block_id,ra.artifact_type,ra.raw_recipe_code,
           ra.code_source,ra.source_sheet AS sheet_name,ra.source_cell,ra.confidence,
           ra.review_status,sf.file_name,sf.relative_path,wv.version_number,wv.sha256,
           ir.input_path,db.start_row,db.end_row,db.start_column,db.end_column
    FROM recipe_artifacts ra INDEXED BY idx_recipe_artifacts_code
    JOIN active_versions av ON av.id=ra.workbook_version_id
    JOIN workbook_versions wv ON wv.id=ra.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    LEFT JOIN detected_blocks db ON db.id=ra.block_id
    WHERE ra.recipe_code_key=?
    ORDER BY sf.relative_path,ra.source_sheet,COALESCE(db.start_row,999999),ra.id
    """
    main_sql = f"""
    WITH {ACTIVE_VERSIONS}
    SELECT sr.id AS run_id,sr.recipe_code,sr.external_run_id AS experiment_id,
           sr.node,sr.lot_id,sr.wafer_id,sr.stage,sr.layer,sr.operation_no,
           sr.recipe_purpose AS purpose,sr.tool_brand,sr.tool_model,sr.tool_version,
           sr.tool_id,sr.chamber,sf.file_name,sf.relative_path,
           sr.source_sheet AS sheet_name,sr.source_cell,wv.version_number,wv.sha256,
           ir.input_path
    FROM standardized_runs sr INDEXED BY idx_standard_runs_recipe_key
    JOIN active_versions av ON av.id=sr.workbook_version_id
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    WHERE sr.recipe_code_key=?
    ORDER BY sr.external_run_id,sr.id
    """
    with connect_database(database, readonly=True) as connection:
        artifact_rows = _rows(connection, artifact_sql, (key,))
        main_rows = _rows(connection, main_sql, (key,))
    sources = _group_sources(artifact_rows, include_private=include_private)
    main_entries: list[dict[str, Any]] = []
    for row in main_rows:
        entry = {
            "recipe_code": row.get("recipe_code"),
            "experiment_id": row.get("experiment_id"),
            "node": row.get("node"),
            "lot_id": row.get("lot_id"),
            "wafer_id": row.get("wafer_id"),
            "stage": row.get("stage"),
            "layer": row.get("layer"),
            "operation_no": row.get("operation_no"),
            "purpose": row.get("purpose"),
            "tool_brand": row.get("tool_brand"),
            "tool_model": row.get("tool_model"),
            "tool_version": row.get("tool_version"),
            "tool_id": row.get("tool_id"),
            "chamber": row.get("chamber"),
            "file_name": row.get("file_name"),
            "relative_path": row.get("relative_path"),
            "sheet_name": row.get("sheet_name"),
            "source_cell": row.get("source_cell") or "A1",
        }
        if include_private:
            root = Path(str(row.get("input_path") or ""))
            entry.update(
                {
                    "_run_id": int(row["run_id"]),
                    "_source_path": str(root / str(row.get("relative_path") or "")),
                    "_sha256": row.get("sha256"),
                    "_version_number": int(row.get("version_number") or 0),
                }
            )
        main_entries.append(entry)
    return {
        "query": recipe_code,
        "recipe_code_key": key,
        "found": bool(sources or main_entries),
        "source_count": len(sources),
        "main_entry_count": len(main_entries),
        "sources": sources,
        "main_entries": main_entries,
    }


def suggest_recipe_codes(
    database: Path,
    prefix: str,
    limit: int = 20,
) -> list[dict[str, Any]]:
    """Return a small indexed prefix list for navigating a very large code catalog."""
    key = normalize_recipe_code(prefix)
    if not key:
        return []
    limit = max(1, min(int(limit), 100))
    upper = key + "\U0010ffff"
    sql = f"""
    WITH {ACTIVE_VERSIONS},
    source_codes AS (
      SELECT ra.recipe_code_key,MIN(COALESCE(ra.raw_recipe_code,ra.recipe_code_key)) recipe_code,
             COUNT(DISTINCT sf.relative_path || CHAR(31) || ra.source_sheet) source_count
      FROM recipe_artifacts ra INDEXED BY idx_recipe_artifacts_code
      JOIN active_versions av ON av.id=ra.workbook_version_id
      JOIN workbook_versions wv ON wv.id=ra.workbook_version_id
      JOIN source_files sf ON sf.id=wv.source_file_id
      WHERE ra.recipe_code_key>=? AND ra.recipe_code_key<?
      GROUP BY ra.recipe_code_key
    ),
    main_codes AS (
      SELECT sr.recipe_code_key,MIN(COALESCE(sr.recipe_code,sr.recipe_code_key)) recipe_code,
             COUNT(*) main_entry_count
      FROM standardized_runs sr INDEXED BY idx_standard_runs_recipe_key
      JOIN active_versions av ON av.id=sr.workbook_version_id
      WHERE sr.recipe_code_key>=? AND sr.recipe_code_key<?
      GROUP BY sr.recipe_code_key
    ),
    code_keys AS (
      SELECT recipe_code_key FROM source_codes
      UNION
      SELECT recipe_code_key FROM main_codes
    )
    SELECT ck.recipe_code_key,COALESCE(sc.recipe_code,mc.recipe_code,ck.recipe_code_key) recipe_code,
           COALESCE(sc.source_count,0) source_count,
           COALESCE(mc.main_entry_count,0) main_entry_count
    FROM code_keys ck
    LEFT JOIN source_codes sc ON sc.recipe_code_key=ck.recipe_code_key
    LEFT JOIN main_codes mc ON mc.recipe_code_key=ck.recipe_code_key
    ORDER BY ck.recipe_code_key
    LIMIT ?
    """
    with connect_database(database, readonly=True) as connection:
        return _rows(connection, sql, (key, upper, key, upper, limit))
