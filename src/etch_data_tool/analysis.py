from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any
import csv
import json
import re
import sqlite3

from .database import connect_database, initialize_database

CELL_ROW = re.compile(r"[A-Z]+(\d+)$")


def _source_row(coordinate: Any) -> int | None:
    match = CELL_ROW.search(str(coordinate))
    return int(match.group(1)) if match else None


def available_variables(database: Path) -> list[str]:
    """List normalized variables available for filtering and analysis."""
    initialize_database(database)
    with connect_database(database, readonly=True) as connection:
        return [row[0] for row in connection.execute(
            "SELECT DISTINCT normalized_field_name FROM extracted_fields "
            "WHERE normalized_field_name IS NOT NULL ORDER BY normalized_field_name"
        )]


def query_fields(
    database: Path,
    text: str = "",
    variables: list[str] | None = None,
    process_classes: list[str] | None = None,
    limit: int = 10000,
) -> list[dict[str, Any]]:
    """Query traceable long-form fields using parameterized filters."""
    initialize_database(database)
    sql = """
    SELECT ef.id, sf.file_name, sf.relative_path, ir.input_path,
           wv.sha256, wv.version_number,
           sh.sheet_name, db.block_key, db.predicted_type, pc.process_class,
           ef.raw_field_name, ef.normalized_field_name, ef.raw_value,
           ef.normalized_value, ef.normalized_unit, ef.data_type,
           ef.cell_coordinate, ef.confidence, ef.review_status,
           dn.id AS node_id, dn.source_row, dn.hierarchy_level
    FROM extracted_fields ef
    JOIN detected_blocks db ON db.id=ef.block_id
    JOIN sheets sh ON sh.id=db.sheet_id
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN data_nodes dn ON dn.id=ef.node_id
    LEFT JOIN process_classifications pc ON pc.sheet_id=sh.id
    WHERE 1=1
    """
    params: list[Any] = []
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        has_legacy_rows = connection.execute(
            "SELECT 1 FROM extracted_fields WHERE node_id IS NULL LIMIT 1"
        ).fetchone() is not None
        if process_classes:
            sql += (
                f" AND COALESCE(pc.process_class,'Unknown') IN "
                f"({','.join('?' for _ in process_classes)})"
            )
            params.extend(process_classes)
        if text and not has_legacy_rows:
            sql += """
            AND ef.node_id IN (
              SELECT DISTINCT node_id FROM extracted_fields
              WHERE node_id IS NOT NULL
                AND (raw_field_name LIKE ? OR raw_value LIKE ? OR normalized_field_name LIKE ?)
            )
            """
            token = f"%{text}%"
            params.extend([token, token, token])
        if variables:
            sql += f" AND ef.normalized_field_name IN ({','.join('?' for _ in variables)})"
            params.extend(variables)
        sql += " ORDER BY sf.file_name, sh.sheet_name, db.block_key, dn.source_row, ef.cell_coordinate"
        if not has_legacy_rows:
            sql += " LIMIT ?"
            params.append(limit)
        records = [dict(row) for row in connection.execute(sql, params)]
    if text and has_legacy_rows:
        token = text.casefold()
        matched_rows = set()
        for record in records:
            haystack = " ".join(str(record.get(key, "")) for key in
                                ("raw_field_name", "raw_value", "normalized_field_name")).casefold()
            if token in haystack:
                matched_rows.add((record["relative_path"], record["version_number"],
                                  record["sheet_name"], record["block_key"],
                                  record["source_row"] or _source_row(record["cell_coordinate"])))
        records = [record for record in records if (
            record["relative_path"], record["version_number"], record["sheet_name"],
            record["block_key"], record["source_row"] or _source_row(record["cell_coordinate"]))
            in matched_rows]
    if variables and has_legacy_rows:
        records = [record for record in records if record["normalized_field_name"] in variables]
    return records[:limit]


def pivot_records(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Pivot long fields into source-row records for multivariable comparisons."""
    grouped: dict[tuple[Any, ...], dict[str, Any]] = defaultdict(dict)
    for record in records:
        source_row = record.get("source_row") or _source_row(record["cell_coordinate"])
        key = (record["relative_path"], record["version_number"], record["sheet_name"],
               record["block_key"], source_row)
        target = grouped[key]
        target.update({"source_file": key[0], "version_number": key[1], "sheet_name": key[2],
                       "block_id": key[3], "source_row": key[4],
                       "process_class": record.get("process_class") or "Unknown"})
        name = record["normalized_field_name"]
        value: Any = record["normalized_value"]
        try:
            value = float(value)
        except (TypeError, ValueError):
            pass
        if name in target:
            suffix = 2
            while f"{name}__{suffix}" in target:
                suffix += 1
            name = f"{name}__{suffix}"
        target[name] = value
    return list(grouped.values())


def export_review(database: Path, output: Path, text: str = "") -> Path:
    """Export an editable review sheet while preserving immutable raw columns."""
    records = query_fields(database, text=text)
    columns = ["field_id", "file_name", "version_number", "sha256", "sheet_name", "block_key",
               "cell_coordinate", "raw_field_name", "raw_value", "current_normalized_name",
               "current_normalized_value", "current_unit", "proposed_normalized_name",
               "proposed_normalized_value", "proposed_unit", "action", "reviewer_note"]
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=columns)
        writer.writeheader()
        for item in records:
            writer.writerow({"field_id": item["id"], "file_name": item["file_name"],
                             "version_number": item["version_number"], "sha256": item["sha256"],
                             "sheet_name": item["sheet_name"], "block_key": item["block_key"],
                             "cell_coordinate": item["cell_coordinate"],
                             "raw_field_name": item["raw_field_name"], "raw_value": item["raw_value"],
                             "current_normalized_name": item["normalized_field_name"],
                             "current_normalized_value": item["normalized_value"],
                             "current_unit": item["normalized_unit"],
                             "proposed_normalized_name": item["normalized_field_name"],
                             "proposed_normalized_value": item["normalized_value"],
                             "proposed_unit": item["normalized_unit"], "action": "keep", "reviewer_note": ""})
    return output


def apply_review(database: Path, review_file: Path, reviewer: str = "local_user") -> dict[str, int]:
    """Apply reviewed CSV edits transactionally and retain before/after audit history."""
    summary = {"updated": 0, "approved": 0, "skipped": 0, "invalid": 0}
    with review_file.open("r", encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))
    initialize_database(database)
    with connect_database(database) as connection:
        connection.execute("BEGIN IMMEDIATE")
        for row in rows:
            action = row.get("action", "keep").strip().lower()
            if action not in {"update", "approve"}:
                summary["skipped"] += 1
                continue
            try:
                field_id = int(row["field_id"])
            except (KeyError, TypeError, ValueError):
                summary["invalid"] += 1
                continue
            current = connection.execute(
                "SELECT ef.normalized_field_name,ef.normalized_value,ef.normalized_unit,ef.review_status,"
                "sf.file_name,wv.sha256,wv.version_number,sh.sheet_name,db.block_key,ef.cell_coordinate,"
                "ef.raw_field_name,ef.raw_value FROM extracted_fields ef "
                "JOIN detected_blocks db ON db.id=ef.block_id JOIN sheets sh ON sh.id=db.sheet_id "
                "JOIN workbook_versions wv ON wv.id=sh.workbook_version_id "
                "JOIN source_files sf ON sf.id=wv.source_file_id WHERE ef.id=?", (field_id,)).fetchone()
            if current is None:
                summary["invalid"] += 1
                continue
            immutable = ("file_name", "sha256", "version_number", "sheet_name", "block_key",
                         "cell_coordinate", "raw_field_name", "raw_value")
            expected = tuple(str(value) for value in current[4:])
            supplied = tuple(str(row.get(name, "")) for name in immutable)
            if supplied != expected:
                summary["invalid"] += 1
                continue
            after = {"normalized_field_name": row.get("proposed_normalized_name") or current[0],
                     "normalized_value": row.get("proposed_normalized_value") or current[1],
                     "normalized_unit": row.get("proposed_unit") or current[2],
                     "review_status": "approved"}
            before = {"normalized_field_name": current[0], "normalized_value": current[1],
                      "normalized_unit": current[2], "review_status": current[3]}
            connection.execute(
                "UPDATE extracted_fields SET normalized_field_name=?,normalized_value=?,"
                "normalized_unit=?,review_status=? WHERE id=?",
                (after["normalized_field_name"], after["normalized_value"], after["normalized_unit"],
                 after["review_status"], field_id))
            connection.execute(
                "INSERT INTO field_edit_history(field_id,reviewer,action,before_json,after_json,reviewer_note) "
                "VALUES(?,?,?,?,?,?)",
                (field_id, reviewer, action, json.dumps(before, ensure_ascii=False),
                 json.dumps(after, ensure_ascii=False), row.get("reviewer_note", "")))
            summary["approved" if action == "approve" else "updated"] += 1
    return summary
