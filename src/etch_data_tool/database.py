from __future__ import annotations

from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
import json
import re
import sqlite3
import time

CELL_ROW = re.compile(r"[A-Z]+(\d+)$")
STEP_VALUE = re.compile(r"^\s*(?:step|步驟|階段)\s*[-:#：]?\s*([0-9]+(?:\.[0-9]+)*)", re.IGNORECASE)


def _regexp(pattern: str, value: Any) -> int:
    try:
        return int(re.search(pattern, str(value or ""), re.IGNORECASE) is not None)
    except re.error:
        return 0

SCHEMA = """
CREATE TABLE IF NOT EXISTS import_runs(
  id INTEGER PRIMARY KEY, started_at TEXT, completed_at TEXT, status TEXT,
  input_path TEXT, report_json TEXT
);
CREATE TABLE IF NOT EXISTS source_files(
  id INTEGER PRIMARY KEY, relative_path TEXT, file_name TEXT, UNIQUE(relative_path)
);
CREATE TABLE IF NOT EXISTS workbook_versions(
  id INTEGER PRIMARY KEY, source_file_id INTEGER, sha256 TEXT UNIQUE,
  version_number INTEGER, file_size INTEGER, imported_at TEXT,
  import_run_id INTEGER, processing_status TEXT
);
CREATE TABLE IF NOT EXISTS sheets(
  id INTEGER PRIMARY KEY, workbook_version_id INTEGER, sheet_name TEXT, profile_json TEXT
);
CREATE TABLE IF NOT EXISTS detected_blocks(
  id INTEGER PRIMARY KEY, sheet_id INTEGER, block_key TEXT, start_row INTEGER,
  end_row INTEGER, start_column INTEGER, end_column INTEGER, predicted_type TEXT,
  confidence REAL, data_json TEXT, rule_version TEXT
);
CREATE TABLE IF NOT EXISTS data_nodes(
  id INTEGER PRIMARY KEY, block_id INTEGER, parent_node_id INTEGER, hierarchy_level INTEGER,
  node_type TEXT, label TEXT, source_row INTEGER, source_coordinate TEXT, flexible_json TEXT
);
CREATE TABLE IF NOT EXISTS experiments(
  id INTEGER PRIMARY KEY, workbook_version_id INTEGER, external_id TEXT,
  process_class TEXT, flexible_json TEXT
);
CREATE TABLE IF NOT EXISTS recipes(
  id INTEGER PRIMARY KEY, experiment_id INTEGER, recipe_id TEXT, version TEXT, flexible_json TEXT
);
CREATE TABLE IF NOT EXISTS recipe_steps(
  id INTEGER PRIMARY KEY, recipe_id INTEGER, step_name TEXT,
  sequence_number INTEGER, flexible_json TEXT
);
CREATE TABLE IF NOT EXISTS extracted_fields(
  id INTEGER PRIMARY KEY, block_id INTEGER, node_id INTEGER, raw_field_name TEXT,
  normalized_field_name TEXT, raw_value TEXT, normalized_value TEXT,
  raw_unit TEXT, normalized_unit TEXT, data_type TEXT, cell_coordinate TEXT,
  value_origin_coordinate TEXT, source_row INTEGER, field_role TEXT,
  extraction_rule TEXT, confidence REAL, review_status TEXT
);
CREATE TABLE IF NOT EXISTS measurements(
  id INTEGER PRIMARY KEY, experiment_id INTEGER, field_id INTEGER,
  measurement_type TEXT, value TEXT, unit TEXT, flexible_json TEXT
);
CREATE TABLE IF NOT EXISTS comments(
  id INTEGER PRIMARY KEY, experiment_id INTEGER, field_id INTEGER, comment_text TEXT
);
CREATE TABLE IF NOT EXISTS image_metadata(
  id INTEGER PRIMARY KEY, sheet_id INTEGER, anchor TEXT, row_number INTEGER,
  column_number INTEGER, width_px REAL, height_px REAL, image_format TEXT
);
CREATE TABLE IF NOT EXISTS field_mappings(
  id INTEGER PRIMARY KEY, alias TEXT, normalized_name TEXT,
  confidence REAL, approval_status TEXT
);
CREATE TABLE IF NOT EXISTS process_classifications(
  id INTEGER PRIMARY KEY, sheet_id INTEGER UNIQUE, process_class TEXT,
  confidence REAL, matched_keywords_json TEXT, requires_review INTEGER
);
CREATE TABLE IF NOT EXISTS field_edit_history(
  id INTEGER PRIMARY KEY, field_id INTEGER, edited_at TEXT DEFAULT CURRENT_TIMESTAMP,
  reviewer TEXT, action TEXT, before_json TEXT, after_json TEXT, reviewer_note TEXT
);
CREATE TABLE IF NOT EXISTS validation_issues(
  id INTEGER PRIMARY KEY, import_run_id INTEGER, issue_type TEXT, file_name TEXT,
  message TEXT, details_json TEXT, severity TEXT DEFAULT 'warning', resolved_at TEXT
);
"""

INDEXES = """
CREATE INDEX IF NOT EXISTS idx_versions_source ON workbook_versions(source_file_id, version_number);
CREATE INDEX IF NOT EXISTS idx_sheets_version ON sheets(workbook_version_id);
CREATE INDEX IF NOT EXISTS idx_blocks_sheet ON detected_blocks(sheet_id);
CREATE INDEX IF NOT EXISTS idx_nodes_block_row ON data_nodes(block_id, source_row);
CREATE INDEX IF NOT EXISTS idx_fields_block ON extracted_fields(block_id);
CREATE INDEX IF NOT EXISTS idx_fields_node ON extracted_fields(node_id);
CREATE INDEX IF NOT EXISTS idx_fields_name ON extracted_fields(normalized_field_name);
CREATE INDEX IF NOT EXISTS idx_fields_role_name ON extracted_fields(field_role, normalized_field_name);
CREATE INDEX IF NOT EXISTS idx_issues_run ON validation_issues(import_run_id, issue_type);
"""


def connect_database(database: Path, readonly: bool = False) -> sqlite3.Connection:
    """Open a configured SQLite connection for concurrent readers and one writer."""
    if readonly:
        uri = f"file:{database.resolve().as_posix()}?mode=ro"
        connection = sqlite3.connect(uri, uri=True, timeout=30)
        connection.execute("PRAGMA query_only=ON")
    else:
        database.parent.mkdir(parents=True, exist_ok=True)
        connection = sqlite3.connect(database, timeout=30)
        connection.execute("PRAGMA journal_mode=WAL")
        connection.execute("PRAGMA synchronous=NORMAL")
    connection.execute("PRAGMA foreign_keys=ON")
    connection.execute("PRAGMA busy_timeout=30000")
    connection.create_function("REGEXP", 2, _regexp, deterministic=True)
    return connection


def _ensure_column(connection: sqlite3.Connection, table: str, column: str, definition: str) -> None:
    columns = {row[1] for row in connection.execute(f'PRAGMA table_info("{table}")')}
    if column not in columns:
        connection.execute(f'ALTER TABLE "{table}" ADD COLUMN "{column}" {definition}')


def initialize_database(database: Path) -> None:
    """Create schema and apply additive migrations for older local databases."""
    with connect_database(database) as connection:
        connection.executescript(SCHEMA)
        _ensure_column(connection, "import_runs", "completed_at", "TEXT")
        _ensure_column(connection, "import_runs", "status", "TEXT")
        _ensure_column(connection, "workbook_versions", "processing_status", "TEXT")
        _ensure_column(connection, "extracted_fields", "node_id", "INTEGER")
        _ensure_column(connection, "extracted_fields", "value_origin_coordinate", "TEXT")
        _ensure_column(connection, "extracted_fields", "source_row", "INTEGER")
        _ensure_column(connection, "extracted_fields", "field_role", "TEXT DEFAULT 'unknown'")
        _ensure_column(connection, "validation_issues", "severity", "TEXT DEFAULT 'warning'")
        _ensure_column(connection, "validation_issues", "resolved_at", "TEXT")
        connection.executescript(INDEXES)


def existing_hashes(database: Path) -> set[str]:
    """Return hashes already imported, without creating a missing database."""
    if not database.exists():
        return set()
    initialize_database(database)
    with connect_database(database, readonly=True) as connection:
        return {row[0] for row in connection.execute("SELECT sha256 FROM workbook_versions")}


def _source_row(coordinate: str) -> int | None:
    match = CELL_ROW.search(coordinate)
    return int(match.group(1)) if match else None


def _node_metadata(
    fields: list[dict[str, Any]], source_row: int | None
) -> tuple[str, str, dict[str, Any]]:
    """Describe a source row as a generic record or an ordered recipe step."""
    step_value: Any = None
    for field in fields:
        if field.get("normalized_field_name") == "step_name" and field.get("raw_value") not in (
            None,
            "",
        ):
            step_value = field["raw_value"]
            break
    if step_value is None:
        for field in fields:
            value = str(field.get("raw_value") or "").strip()
            if field.get("field_role") == "dimension" and STEP_VALUE.match(value):
                step_value = value
                break
    roles = sorted({str(field.get("field_role") or "unknown") for field in fields})
    if step_value is None:
        return "source_row", f"Row {source_row}", {"field_roles": roles}
    step_text = str(step_value).strip()
    match = STEP_VALUE.match(step_text)
    sequence = match.group(1) if match else next(iter(re.findall(r"\d+(?:\.\d+)*", step_text)), None)
    label = step_text if re.search(r"step|步驟|階段", step_text, re.IGNORECASE) else f"Step {step_text}"
    return "recipe_step", label, {"field_roles": roles, "sequence": sequence}


def import_result(result: dict[str, Any], database: Path, input_path: Path) -> dict[str, Any]:
    """Batch-import one discovery result atomically while readers keep their snapshot."""
    started = time.perf_counter()
    initialize_database(database)
    report: dict[str, Any] = {
        "new_files": 0,
        "skipped_files": 0,
        "new_versions": 0,
        "sheets": 0,
        "blocks": 0,
        "fields": 0,
        "step_nodes": 0,
        "low_confidence": 0,
        "warnings": len(result["issues"]),
    }
    sheets_by_file: dict[str, list[dict[str, Any]]] = defaultdict(list)
    blocks_by_sheet: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    fields_by_block: dict[tuple[str, str, str], list[dict[str, Any]]] = defaultdict(list)
    images_by_sheet: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    classifications: dict[tuple[str, str], dict[str, Any]] = {}
    for item in result["sheets"]:
        sheets_by_file[item["relative_path"]].append(item)
    for item in result["blocks"]:
        blocks_by_sheet[(item["relative_path"], item["sheet_name"])].append(item)
    for item in result["fields"]:
        fields_by_block[(item["relative_path"], item["sheet_name"], item["block_id"])].append(item)
    for item in result["images"]:
        images_by_sheet[(item["relative_path"], item["sheet_name"])].append(item)
    for item in result["classifications"]:
        classifications[(item["relative_path"], item["sheet_name"])] = item

    now = datetime.now(timezone.utc).isoformat()
    connection = connect_database(database)
    try:
        connection.execute("BEGIN IMMEDIATE")
        run_id = connection.execute(
            "INSERT INTO import_runs(started_at,status,input_path,report_json) VALUES(?,?,?,?)",
            (now, "running", str(input_path), "{}"),
        ).lastrowid
        for file_record in result["files"]:
            existing = connection.execute(
                "SELECT id FROM workbook_versions WHERE sha256=?", (file_record["sha256"],)
            ).fetchone()
            if existing:
                report["skipped_files"] += 1
                continue
            source = connection.execute(
                "SELECT id FROM source_files WHERE relative_path=?",
                (file_record["relative_path"],),
            ).fetchone()
            if source:
                source_id = source[0]
            else:
                source_id = connection.execute(
                    "INSERT INTO source_files(relative_path,file_name) VALUES(?,?)",
                    (file_record["relative_path"], file_record["file_name"]),
                ).lastrowid
                report["new_files"] += 1
            version = connection.execute(
                "SELECT COALESCE(MAX(version_number),0)+1 FROM workbook_versions "
                "WHERE source_file_id=?",
                (source_id,),
            ).fetchone()[0]
            version_id = connection.execute(
                "INSERT INTO workbook_versions(source_file_id,sha256,version_number,file_size,"
                "imported_at,import_run_id,processing_status) VALUES(?,?,?,?,?,?,?)",
                (source_id, file_record["sha256"], version, file_record["size"], now,
                 run_id, file_record["status"]),
            ).lastrowid
            report["new_versions"] += 1
            for profile in sheets_by_file[file_record["relative_path"]]:
                sheet_id = connection.execute(
                    "INSERT INTO sheets(workbook_version_id,sheet_name,profile_json) VALUES(?,?,?)",
                    (version_id, profile["sheet_name"], json.dumps(profile, ensure_ascii=False)),
                ).lastrowid
                report["sheets"] += 1
                key = (file_record["relative_path"], profile["sheet_name"])
                classification = classifications.get(key)
                if classification:
                    connection.execute(
                        "INSERT INTO process_classifications(sheet_id,process_class,confidence,"
                        "matched_keywords_json,requires_review) VALUES(?,?,?,?,?)",
                        (sheet_id, classification["process_class"], classification["confidence"],
                         json.dumps(classification["matched_keywords"], ensure_ascii=False),
                         int(classification["requires_review"])),
                    )
                images = images_by_sheet[key]
                connection.executemany(
                    "INSERT INTO image_metadata(sheet_id,anchor,row_number,column_number,width_px,"
                    "height_px,image_format) VALUES(?,?,?,?,?,?,?)",
                    [(sheet_id, image["anchor"], image["row"], image["column"],
                      image["width_px"], image["height_px"], image["format"])
                     for image in images],
                )
                for block in blocks_by_sheet[key]:
                    block_id = connection.execute(
                        "INSERT INTO detected_blocks(sheet_id,block_key,start_row,end_row,"
                        "start_column,end_column,predicted_type,confidence,data_json,rule_version) "
                        "VALUES(?,?,?,?,?,?,?,?,?,?)",
                        (sheet_id, block["block_id"], block["start_row"], block["end_row"],
                         block["start_column"], block["end_column"], block["predicted_type"],
                         block["confidence_score"], json.dumps(block["matrix"], ensure_ascii=False,
                                                               default=str), "0.5"),
                    ).lastrowid
                    report["blocks"] += 1
                    report["low_confidence"] += int(block["requires_review"])
                    root_node_id = connection.execute(
                        "INSERT INTO data_nodes(block_id,parent_node_id,hierarchy_level,node_type,"
                        "label,source_row,source_coordinate,flexible_json) VALUES(?,?,?,?,?,?,?,?)",
                        (block_id, None, 1, "block", block["block_id"], None,
                         f"block:{block['block_id']}", json.dumps({"predicted_type": block["predicted_type"]})),
                    ).lastrowid
                    row_groups: dict[int | None, list[dict[str, Any]]] = defaultdict(list)
                    for field in fields_by_block[(key[0], key[1], block["block_id"])]:
                        row_groups[field.get("source_row") or _source_row(field["cell_coordinate"])].append(field)
                    for source_row, fields in row_groups.items():
                        node_type, node_label, node_details = _node_metadata(fields, source_row)
                        node_id = connection.execute(
                            "INSERT INTO data_nodes(block_id,parent_node_id,hierarchy_level,node_type,"
                            "label,source_row,source_coordinate,flexible_json) VALUES(?,?,?,?,?,?,?,?)",
                            (block_id, root_node_id, 2, node_type, node_label, source_row,
                             f"row:{source_row}", json.dumps(node_details, ensure_ascii=False)),
                        ).lastrowid
                        report["step_nodes"] += int(node_type == "recipe_step")
                        connection.executemany(
                            "INSERT INTO extracted_fields(block_id,node_id,raw_field_name,"
                            "normalized_field_name,raw_value,normalized_value,raw_unit,normalized_unit,"
                            "data_type,cell_coordinate,value_origin_coordinate,source_row,field_role,"
                            "extraction_rule,confidence,review_status) "
                            "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                            [(block_id, node_id, field["raw_field_name"],
                              field["normalized_field_name"], str(field["raw_value"]),
                              str(field["normalized_value"]), field["raw_unit"],
                              field["normalized_unit"], field["data_type"],
                              field["cell_coordinate"], field.get("value_origin_coordinate"),
                              field.get("source_row"), field.get("field_role", "unknown"),
                              field["extraction_rule"],
                              field["confidence_score"], field["review_status"])
                             for field in fields],
                        )
                        report["fields"] += len(fields)
        connection.executemany(
            "INSERT INTO validation_issues(import_run_id,issue_type,file_name,message,details_json,"
            "severity) VALUES(?,?,?,?,?,?)",
            [(run_id, issue.get("type"), issue.get("file"), issue.get("message"),
              json.dumps(issue, ensure_ascii=False), issue.get("severity", "warning"))
             for issue in result["issues"]],
        )
        report["elapsed_seconds"] = round(time.perf_counter() - started, 3)
        completed = datetime.now(timezone.utc).isoformat()
        connection.execute(
            "UPDATE import_runs SET completed_at=?,status='completed',report_json=? WHERE id=?",
            (completed, json.dumps(report, ensure_ascii=False), run_id),
        )
        connection.commit()
        return report
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()
