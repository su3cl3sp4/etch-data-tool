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
MEANINGFUL_NAME = re.compile(r"[A-Za-z\u4e00-\u9fff]")


def _source_row(coordinate: Any) -> int | None:
    match = CELL_ROW.search(str(coordinate))
    return int(match.group(1)) if match else None


def _meaningful_variable_name(name: Any) -> bool:
    text = str(name or "").strip()
    return bool(text and not text.startswith("unnamed_column_") and MEANINGFUL_NAME.search(text))


def _search_pattern(text: str) -> str:
    """Match ASCII words at token boundaries while keeping natural CJK substring search."""
    token = text.strip()
    if re.fullmatch(r"[A-Za-z0-9]+(?:[ _\-/]+[A-Za-z0-9]+)*", token):
        pieces = [re.escape(piece) for piece in re.split(r"[ _\-/]+", token) if piece]
        joined = r"[^A-Za-z0-9]+".join(pieces)
        return rf"(?<![A-Za-z0-9]){joined}(?![A-Za-z0-9])"
    return re.escape(token)


def available_variables(database: Path) -> list[str]:
    """List human-meaningful normalized variables available for filtering."""
    initialize_database(database)
    with connect_database(database, readonly=True) as connection:
        return [row[0] for row in connection.execute(
            "SELECT DISTINCT normalized_field_name FROM extracted_fields "
            "WHERE normalized_field_name IS NOT NULL ORDER BY normalized_field_name"
        ) if _meaningful_variable_name(row[0])]


def variable_statistics(
    database: Path,
    text: str = "",
    numeric_only: bool = True,
    cooccurs_with: str | None = None,
) -> list[dict[str, Any]]:
    """Return numeric variables from current worksheet context, with real record counts."""
    initialize_database(database)
    sql = """
    SELECT ef.normalized_field_name AS name,
           COUNT(DISTINCT ef.node_id) AS record_count,
           SUM(CASE WHEN ef.data_type IN ('number','number_text') THEN 1 ELSE 0 END) AS numeric_count
    FROM extracted_fields ef
    JOIN detected_blocks db ON db.id=ef.block_id
    JOIN sheets sh ON sh.id=db.sheet_id
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    WHERE ef.node_id IS NOT NULL AND ef.normalized_field_name IS NOT NULL
      AND wv.version_number=(
        SELECT MAX(wv2.version_number)
        FROM workbook_versions wv2
        WHERE wv2.source_file_id=wv.source_file_id
      )
    """
    params: list[Any] = []
    if numeric_only:
        sql += """
        AND (
          ef.field_role='measure'
          OR (COALESCE(ef.field_role,'unknown')='unknown'
              AND ef.data_type IN ('number','number_text'))
        )
        AND ef.data_type IN ('number','number_text')
        """
    if text:
        sql += """
        AND db.sheet_id IN (
          SELECT DISTINCT db2.sheet_id
          FROM extracted_fields ef2
          JOIN detected_blocks db2 ON db2.id=ef2.block_id
          JOIN sheets sh2 ON sh2.id=db2.sheet_id
          JOIN workbook_versions wv2 ON wv2.id=sh2.workbook_version_id
          JOIN source_files sf2 ON sf2.id=wv2.source_file_id
          WHERE raw_field_name REGEXP ? OR raw_value REGEXP ?
             OR normalized_field_name REGEXP ? OR normalized_value REGEXP ?
             OR sh2.sheet_name REGEXP ? OR sf2.file_name REGEXP ?
        )
        """
        pattern = _search_pattern(text)
        params.extend([pattern, pattern, pattern, pattern, pattern, pattern])
    if cooccurs_with:
        sql += """
        AND ef.node_id IN (
          SELECT DISTINCT node_id FROM extracted_fields
          WHERE node_id IS NOT NULL AND normalized_field_name=?
            AND data_type IN ('number','number_text')
        )
        """
        params.append(cooccurs_with)
    sql += " GROUP BY ef.normalized_field_name ORDER BY record_count DESC, name"
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        rows = [dict(row) for row in connection.execute(sql, params)]
    return [row for row in rows if _meaningful_variable_name(row["name"])]


def query_fields(
    database: Path,
    text: str = "",
    variables: list[str] | None = None,
    process_classes: list[str] | None = None,
    related_text: str = "",
    latest_only: bool = True,
    limit: int = 10000,
) -> list[dict[str, Any]]:
    """Query fields, optionally requiring another term anywhere on the same worksheet."""
    initialize_database(database)
    sql = """
    SELECT ef.id, sf.file_name, sf.relative_path, ir.input_path,
           wv.sha256, wv.version_number, wv.imported_at,
           sh.sheet_name, db.block_key, db.predicted_type, pc.process_class,
           db.start_row AS block_start_row, db.end_row AS block_end_row,
           db.start_column AS block_start_column, db.end_column AS block_end_column,
           ef.raw_field_name, ef.normalized_field_name, ef.raw_value,
           ef.normalized_value, ef.normalized_unit, ef.data_type,
           ef.field_role, ef.cell_coordinate, ef.value_origin_coordinate,
           ef.confidence, ef.review_status,
           dn.id AS node_id, dn.parent_node_id, dn.node_type, dn.label AS node_label,
           dn.flexible_json AS node_details_json,
           COALESCE(dn.source_row,ef.source_row) AS source_row, dn.hierarchy_level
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
        if latest_only:
            sql += """
            AND wv.version_number=(
              SELECT MAX(wv2.version_number)
              FROM workbook_versions wv2
              WHERE wv2.source_file_id=wv.source_file_id
            )
            """
        if text and not has_legacy_rows:
            sql += """
            AND (
              ef.node_id IN (
                SELECT DISTINCT node_id FROM extracted_fields
                WHERE node_id IS NOT NULL
                  AND (raw_field_name REGEXP ? OR raw_value REGEXP ?
                       OR normalized_field_name REGEXP ? OR normalized_value REGEXP ?)
              )
              OR sf.file_name REGEXP ?
              OR sh.sheet_name REGEXP ?
            )
            """
            pattern = _search_pattern(text)
            params.extend([pattern, pattern, pattern, pattern, pattern, pattern])
        if related_text and not has_legacy_rows:
            sql += """
            AND sh.id IN (
              SELECT DISTINCT db2.sheet_id
              FROM extracted_fields ef2
              JOIN detected_blocks db2 ON db2.id=ef2.block_id
              JOIN sheets sh2 ON sh2.id=db2.sheet_id
              JOIN workbook_versions wv2 ON wv2.id=sh2.workbook_version_id
              JOIN source_files sf2 ON sf2.id=wv2.source_file_id
              WHERE ef2.raw_field_name REGEXP ? OR ef2.raw_value REGEXP ?
                 OR ef2.normalized_field_name REGEXP ? OR ef2.normalized_value REGEXP ?
                 OR sh2.sheet_name REGEXP ? OR sf2.file_name REGEXP ?
            )
            """
            pattern = _search_pattern(related_text)
            params.extend([pattern, pattern, pattern, pattern, pattern, pattern])
        if variables:
            sql += f" AND ef.normalized_field_name IN ({','.join('?' for _ in variables)})"
            params.extend(variables)
        sql += " ORDER BY sf.file_name, sh.sheet_name, db.block_key, dn.source_row, ef.cell_coordinate"
        if not has_legacy_rows:
            sql += " LIMIT ?"
            params.append(limit)
        records = [dict(row) for row in connection.execute(sql, params)]
    if text and has_legacy_rows:
        pattern = _search_pattern(text)
        matched_rows = set()
        for record in records:
            haystack = " ".join(str(record.get(key, "")) for key in
                                ("raw_field_name", "raw_value", "normalized_field_name")).casefold()
            if re.search(pattern, haystack, re.IGNORECASE):
                matched_rows.add((record["relative_path"], record["version_number"],
                                  record["sheet_name"], record["block_key"],
                                  record["source_row"] or _source_row(record["cell_coordinate"])))
        records = [record for record in records if (
            record["relative_path"], record["version_number"], record["sheet_name"],
            record["block_key"], record["source_row"] or _source_row(record["cell_coordinate"]))
            in matched_rows]
    if related_text and has_legacy_rows:
        pattern = _search_pattern(related_text)
        matching_sheets = {
            (record["relative_path"], record["version_number"], record["sheet_name"])
            for record in records
            if any(
                re.search(pattern, str(record.get(key, "")), re.IGNORECASE) is not None
                for key in (
                    "file_name",
                    "sheet_name",
                    "raw_field_name",
                    "raw_value",
                    "normalized_field_name",
                    "normalized_value",
                )
            )
        }
        records = [
            record
            for record in records
            if (record["relative_path"], record["version_number"], record["sheet_name"])
            in matching_sheets
        ]
    if variables and has_legacy_rows:
        records = [record for record in records if record["normalized_field_name"] in variables]
    return records[:limit]


def recipe_steps_for_block(
    database: Path,
    relative_path: str,
    version_number: int,
    sheet_name: str,
    block_key: str,
) -> list[dict[str, Any]]:
    """Return all ordered step nodes and their complete fields for one source block."""
    initialize_database(database)
    sql = """
    SELECT dn.id AS node_id, dn.label AS node_label, dn.source_row,
           dn.flexible_json AS node_details_json,
           ef.raw_field_name, ef.normalized_field_name, ef.raw_value,
           ef.normalized_value, ef.normalized_unit, ef.data_type, ef.field_role,
           ef.cell_coordinate, ef.value_origin_coordinate
    FROM data_nodes dn
    JOIN detected_blocks db ON db.id=dn.block_id
    JOIN sheets sh ON sh.id=db.sheet_id
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    JOIN extracted_fields ef ON ef.node_id=dn.id
    WHERE dn.node_type='recipe_step' AND sf.relative_path=? AND wv.version_number=?
      AND sh.sheet_name=? AND db.block_key=?
    ORDER BY dn.source_row, ef.cell_coordinate
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        records = [
            dict(row)
            for row in connection.execute(
                sql, (relative_path, version_number, sheet_name, block_key)
            )
        ]
    grouped: dict[int, dict[str, Any]] = {}
    for record in records:
        node_id = int(record["node_id"])
        step = grouped.setdefault(
            node_id,
            {
                "node_id": node_id,
                "node_label": record["node_label"],
                "source_row": record["source_row"],
                "details": json.loads(record["node_details_json"] or "{}"),
                "fields": [],
            },
        )
        step["fields"].append(
            {
                key: record[key]
                for key in (
                    "raw_field_name",
                    "normalized_field_name",
                    "raw_value",
                    "normalized_value",
                    "normalized_unit",
                    "data_type",
                    "field_role",
                    "cell_coordinate",
                    "value_origin_coordinate",
                )
            }
        )
    return list(grouped.values())


def field_matches_text(record: dict[str, Any], text: str) -> bool:
    """Return whether this exact field, rather than merely a sibling, matched a search."""
    if not text:
        return True
    pattern = _search_pattern(text)
    return any(
        re.search(pattern, str(record.get(key, "")), re.IGNORECASE) is not None
        for key in ("raw_field_name", "raw_value", "normalized_field_name", "normalized_value")
    )


def sheet_fields(
    database: Path,
    relative_path: str,
    version_number: int,
    sheet_name: str,
    limit: int = 50000,
) -> list[dict[str, Any]]:
    """Return all imported fields for one immutable workbook-version worksheet."""
    initialize_database(database)
    sql = """
    SELECT ef.id, sf.file_name, sf.relative_path, ir.input_path,
           wv.sha256, wv.version_number, wv.imported_at,
           sh.sheet_name, db.block_key, db.predicted_type,
           db.start_row AS block_start_row, db.end_row AS block_end_row,
           db.start_column AS block_start_column, db.end_column AS block_end_column,
           ef.raw_field_name, ef.normalized_field_name, ef.raw_value,
           ef.normalized_value, ef.normalized_unit, ef.data_type,
           ef.field_role, ef.cell_coordinate, ef.value_origin_coordinate,
           ef.confidence, ef.review_status,
           dn.id AS node_id, dn.parent_node_id, dn.node_type, dn.label AS node_label,
           dn.flexible_json AS node_details_json,
           COALESCE(dn.source_row,ef.source_row) AS source_row, dn.hierarchy_level
    FROM extracted_fields ef
    JOIN detected_blocks db ON db.id=ef.block_id
    JOIN sheets sh ON sh.id=db.sheet_id
    JOIN workbook_versions wv ON wv.id=sh.workbook_version_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN data_nodes dn ON dn.id=ef.node_id
    WHERE sf.relative_path=? AND wv.version_number=? AND sh.sheet_name=?
    ORDER BY db.start_row, dn.source_row, ef.cell_coordinate
    LIMIT ?
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        return [
            dict(row)
            for row in connection.execute(
                sql, (relative_path, version_number, sheet_name, limit)
            )
        ]


def apply_inline_edits(
    database: Path,
    edits: list[dict[str, Any]],
    reviewer: str,
) -> dict[str, int]:
    """Apply human-readable in-app edits with optimistic concurrency and audit history."""
    summary = {"updated": 0, "unchanged": 0, "conflicts": 0, "invalid": 0}
    initialize_database(database)
    with connect_database(database) as connection:
        connection.execute("BEGIN IMMEDIATE")
        for edit in edits:
            try:
                field_id = int(edit["field_id"])
            except (KeyError, TypeError, ValueError):
                summary["invalid"] += 1
                continue
            current = connection.execute(
                "SELECT normalized_field_name,normalized_value,normalized_unit,review_status "
                "FROM extracted_fields WHERE id=?",
                (field_id,),
            ).fetchone()
            if current is None:
                summary["invalid"] += 1
                continue
            expected = (
                str(edit.get("expected_name") or ""),
                str(edit.get("expected_value") or ""),
                str(edit.get("expected_unit") or ""),
            )
            actual = tuple(str(value or "") for value in current[:3])
            if expected != actual:
                summary["conflicts"] += 1
                continue
            proposed_name = edit.get("normalized_name")
            proposed_value = edit.get("normalized_value")
            proposed_unit = edit.get("normalized_unit")
            after = (
                str(current[0] or "") if proposed_name is None else str(proposed_name),
                str(current[1] or "") if proposed_value is None else str(proposed_value),
                str(current[2] or "") if proposed_unit is None else str(proposed_unit),
                "approved",
            )
            if after[:3] == actual and current[3] == "approved":
                summary["unchanged"] += 1
                continue
            before_json = json.dumps(
                {
                    "normalized_field_name": current[0],
                    "normalized_value": current[1],
                    "normalized_unit": current[2],
                    "review_status": current[3],
                },
                ensure_ascii=False,
            )
            after_json = json.dumps(
                {
                    "normalized_field_name": after[0],
                    "normalized_value": after[1],
                    "normalized_unit": after[2],
                    "review_status": after[3],
                },
                ensure_ascii=False,
            )
            connection.execute(
                "UPDATE extracted_fields SET normalized_field_name=?,normalized_value=?,"
                "normalized_unit=?,review_status=? WHERE id=?",
                (*after, field_id),
            )
            connection.execute(
                "INSERT INTO field_edit_history(field_id,reviewer,action,before_json,after_json,"
                "reviewer_note) VALUES(?,?,?,?,?,?)",
                (
                    field_id,
                    reviewer,
                    "inline_update",
                    before_json,
                    after_json,
                    str(edit.get("reviewer_note") or ""),
                ),
            )
            summary["updated"] += 1
    return summary


def display_field_name(record: dict[str, Any]) -> str:
    """Give blank hierarchy columns a readable label without inventing process meaning."""
    raw_name = str(record.get("raw_field_name") or "")
    if raw_name.startswith("unnamed_column_") and record.get("field_role") == "dimension":
        coordinate = str(record.get("cell_coordinate") or "")
        column = re.match(r"[A-Z]+", coordinate)
        return f"分類欄 {column.group(0) if column else raw_name.rsplit('_', 1)[-1]}"
    return str(record.get("normalized_field_name") or raw_name)


def pivot_records(
    records: list[dict[str, Any]], required_variables: list[str] | None = None
) -> list[dict[str, Any]]:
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
    rows = list(grouped.values())
    if required_variables:
        rows = [row for row in rows if all(name in row for name in required_variables)]
    return rows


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
