from __future__ import annotations

from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
import json
import os
import re
import sqlite3
import time

from .cross_file import (
    ensure_recipe_search_index,
    loose_recipe_code_key,
    normalize_recipe_code,
    refresh_cross_file_directory,
    refresh_recipe_search_index,
    source_folder_role,
)

CELL_ROW = re.compile(r"[A-Z]+(\d+)$")
STANDARDIZED_IMPORT_SECTIONS = (
    "standardized_runs",
    "standardized_links",
    "tool_model_capabilities",
    "standardized_recipe_steps",
    "standardized_recipe_parameters",
    "standardized_measurements",
    "standardized_log_signals",
    "standardized_log_values",
)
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
  id INTEGER PRIMARY KEY, relative_path TEXT, file_name TEXT,
  folder_role TEXT NOT NULL DEFAULT 'unclassified', UNIQUE(relative_path)
);
CREATE TABLE IF NOT EXISTS workbook_versions(
  id INTEGER PRIMARY KEY, source_file_id INTEGER, sha256 TEXT,
  version_number INTEGER, file_size INTEGER, imported_at TEXT,
  import_run_id INTEGER, processing_status TEXT, UNIQUE(source_file_id,sha256)
);
CREATE TABLE IF NOT EXISTS import_run_files(
  import_run_id INTEGER NOT NULL, source_file_id INTEGER NOT NULL,
  workbook_version_id INTEGER, relative_path TEXT NOT NULL, scan_status TEXT NOT NULL,
  PRIMARY KEY(import_run_id, relative_path)
);
CREATE TABLE IF NOT EXISTS sheets(
  id INTEGER PRIMARY KEY, workbook_version_id INTEGER, sheet_name TEXT,
  profile_json TEXT, snapshot_json TEXT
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
CREATE TABLE IF NOT EXISTS recipe_code_index_state(
  id INTEGER PRIMARY KEY CHECK(id=1), generation TEXT NOT NULL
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
CREATE TABLE IF NOT EXISTS standardized_runs(
  id INTEGER PRIMARY KEY, workbook_version_id INTEGER, run_key TEXT,
  external_run_id TEXT, source_sheet TEXT, source_row INTEGER, source_cell TEXT,
  node TEXT, lot_id TEXT, wafer_id TEXT, part_id TEXT, stage TEXT, layer TEXT,
  operation_no TEXT, tv TEXT, recipe_code TEXT, recipe_code_key TEXT, recipe_purpose TEXT,
  recipe_code_search_key TEXT,
  por_start TEXT, por_end TEXT, tool_brand TEXT, tool_model TEXT, tool_version TEXT,
  process_start_time TEXT, process_end_time TEXT, tool_id TEXT, chamber TEXT,
  metadata_json TEXT, UNIQUE(workbook_version_id, run_key)
);
CREATE TABLE IF NOT EXISTS recipe_artifacts(
  id INTEGER PRIMARY KEY, workbook_version_id INTEGER NOT NULL, block_id INTEGER,
  artifact_type TEXT NOT NULL, raw_recipe_code TEXT, recipe_code_key TEXT,
  recipe_code_search_key TEXT,
  code_source TEXT, source_sheet TEXT NOT NULL, source_cell TEXT,
  confidence REAL NOT NULL, review_status TEXT NOT NULL, metadata_json TEXT,
  UNIQUE(workbook_version_id, block_id, artifact_type)
);
CREATE TABLE IF NOT EXISTS run_artifact_links(
  id INTEGER PRIMARY KEY, run_id INTEGER NOT NULL, artifact_id INTEGER NOT NULL,
  relation_type TEXT NOT NULL, match_method TEXT NOT NULL, confidence REAL NOT NULL,
  review_status TEXT NOT NULL, match_reason TEXT, created_import_run_id INTEGER,
  UNIQUE(run_id, artifact_id, relation_type)
);
CREATE TABLE IF NOT EXISTS run_artifact_link_history(
  id INTEGER PRIMARY KEY, original_link_id INTEGER NOT NULL,
  run_id INTEGER NOT NULL, artifact_id INTEGER NOT NULL,
  relation_type TEXT NOT NULL, match_method TEXT NOT NULL, confidence REAL NOT NULL,
  review_status TEXT NOT NULL, match_reason TEXT, created_import_run_id INTEGER,
  archived_import_run_id INTEGER NOT NULL, archived_at TEXT NOT NULL,
  UNIQUE(original_link_id, archived_import_run_id)
);
CREATE TABLE IF NOT EXISTS standardized_links(
  id INTEGER PRIMARY KEY, run_id INTEGER, link_type TEXT, label TEXT,
  source_sheet TEXT, source_cell TEXT, target_sheet TEXT, target_cell TEXT,
  hyperlink_target TEXT, hyperlink_location TEXT, generated INTEGER
);
CREATE TABLE IF NOT EXISTS tool_model_capabilities(
  id INTEGER PRIMARY KEY, workbook_version_id INTEGER, tool_model TEXT,
  tool_version TEXT, raw_parameter_name TEXT, normalized_parameter_name TEXT,
  raw_value TEXT, numeric_min REAL, numeric_max REAL, unit TEXT,
  source_sheet TEXT, source_cell TEXT
);
CREATE TABLE IF NOT EXISTS standardized_recipe_parameters(
  id INTEGER PRIMARY KEY, run_id INTEGER, recipe_code TEXT, step_index INTEGER,
  step_name TEXT, raw_parameter_name TEXT, normalized_parameter_name TEXT,
  raw_value TEXT, numeric_value REAL, unit TEXT, source_sheet TEXT, source_cell TEXT
);
CREATE TABLE IF NOT EXISTS standardized_recipe_steps(
  id INTEGER PRIMARY KEY, run_id INTEGER, recipe_code TEXT, step_index INTEGER,
  step_name TEXT, source_sheet TEXT, source_cell TEXT
);
CREATE TABLE IF NOT EXISTS standardized_measurements(
  id INTEGER PRIMARY KEY, run_id INTEGER, sample_id TEXT, sample_column INTEGER,
  context_json TEXT, raw_metric_name TEXT, normalized_metric_name TEXT,
  replicate_index INTEGER, raw_value TEXT, numeric_value REAL, unit TEXT,
  source_sheet TEXT, source_cell TEXT
);
CREATE TABLE IF NOT EXISTS standardized_log_values(
  id INTEGER PRIMARY KEY, run_id INTEGER, log_run_label TEXT, tool_chamber TEXT,
  raw_signal_name TEXT, normalized_signal_name TEXT, rule_text TEXT,
  time_index INTEGER, time_label TEXT, raw_value TEXT, numeric_value REAL,
  unit TEXT, source_sheet TEXT, source_cell TEXT
);
CREATE TABLE IF NOT EXISTS standardized_log_signals(
  id INTEGER PRIMARY KEY, run_id INTEGER, raw_signal_name TEXT,
  normalized_signal_name TEXT, rule_text TEXT, unit TEXT,
  source_sheet TEXT, source_cell TEXT, rule_source_cell TEXT
);
"""

INDEXES = """
CREATE INDEX IF NOT EXISTS idx_versions_source ON workbook_versions(source_file_id, version_number);
CREATE INDEX IF NOT EXISTS idx_source_files_role ON source_files(folder_role);
CREATE INDEX IF NOT EXISTS idx_import_run_files_version ON import_run_files(workbook_version_id);
CREATE INDEX IF NOT EXISTS idx_sheets_version ON sheets(workbook_version_id);
CREATE INDEX IF NOT EXISTS idx_blocks_sheet ON detected_blocks(sheet_id);
CREATE INDEX IF NOT EXISTS idx_nodes_block_row ON data_nodes(block_id, source_row);
CREATE INDEX IF NOT EXISTS idx_fields_block ON extracted_fields(block_id);
CREATE INDEX IF NOT EXISTS idx_fields_node ON extracted_fields(node_id);
CREATE INDEX IF NOT EXISTS idx_fields_name ON extracted_fields(normalized_field_name);
CREATE INDEX IF NOT EXISTS idx_fields_role_name ON extracted_fields(field_role, normalized_field_name);
CREATE INDEX IF NOT EXISTS idx_issues_run ON validation_issues(import_run_id, issue_type);
CREATE INDEX IF NOT EXISTS idx_standard_runs_tool ON standardized_runs(
  tool_brand, tool_model, tool_version, tool_id, chamber, recipe_code
);
CREATE INDEX IF NOT EXISTS idx_standard_runs_version ON standardized_runs(workbook_version_id);
CREATE INDEX IF NOT EXISTS idx_standard_runs_recipe ON standardized_runs(recipe_code);
CREATE INDEX IF NOT EXISTS idx_standard_runs_recipe_key ON standardized_runs(recipe_code_key);
CREATE INDEX IF NOT EXISTS idx_standard_runs_recipe_search ON standardized_runs(recipe_code_search_key);
CREATE INDEX IF NOT EXISTS idx_standard_runs_external ON standardized_runs(external_run_id);
CREATE INDEX IF NOT EXISTS idx_standard_runs_lot_wafer ON standardized_runs(lot_id, wafer_id);
CREATE INDEX IF NOT EXISTS idx_standard_links_run ON standardized_links(run_id, link_type);
CREATE INDEX IF NOT EXISTS idx_capabilities_model ON tool_model_capabilities(
  tool_model, tool_version, normalized_parameter_name
);
CREATE INDEX IF NOT EXISTS idx_recipe_params_run ON standardized_recipe_parameters(
  run_id, normalized_parameter_name, step_name
);
CREATE INDEX IF NOT EXISTS idx_recipe_steps_run ON standardized_recipe_steps(run_id, step_index);
CREATE INDEX IF NOT EXISTS idx_standard_measurements_run ON standardized_measurements(
  run_id, normalized_metric_name
);
CREATE INDEX IF NOT EXISTS idx_standard_logs_run ON standardized_log_values(
  run_id, normalized_signal_name, time_index
);
CREATE INDEX IF NOT EXISTS idx_standard_log_signals_run ON standardized_log_signals(
  run_id, normalized_signal_name
);
CREATE INDEX IF NOT EXISTS idx_recipe_artifacts_code ON recipe_artifacts(
  recipe_code_key, artifact_type, workbook_version_id
);
CREATE INDEX IF NOT EXISTS idx_recipe_artifacts_version ON recipe_artifacts(workbook_version_id);
CREATE INDEX IF NOT EXISTS idx_recipe_artifacts_search ON recipe_artifacts(recipe_code_search_key);
CREATE INDEX IF NOT EXISTS idx_run_artifact_links_run ON run_artifact_links(
  run_id, relation_type, review_status
);
CREATE INDEX IF NOT EXISTS idx_run_artifact_links_artifact ON run_artifact_links(
  artifact_id, review_status
);
CREATE INDEX IF NOT EXISTS idx_run_artifact_history_run ON run_artifact_link_history(
  run_id, archived_import_run_id
);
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


def _canonical_input_root(value: str | Path) -> str:
    """Return a stable local identity for the directory represented by one database."""
    return os.path.normcase(str(Path(value).expanduser().resolve(strict=False)))


def _validate_input_root(connection: sqlite3.Connection, input_path: Path) -> None:
    """Prevent equal relative paths from different roots being merged as one source."""
    current = _canonical_input_root(input_path)
    stored = {
        _canonical_input_root(str(row[0]))
        for row in connection.execute(
            "SELECT DISTINCT input_path FROM import_runs "
            "WHERE status='completed' AND COALESCE(input_path,'')<>''"
        )
    }
    if stored and stored != {current}:
        raise ValueError(
            "這個資料庫已綁定另一個 Excel 根目錄。為避免不同資料夾中相同相對路徑"
            "被誤認為同一來源，請改用原根目錄、選擇兩者的共同上層重新建立資料庫，"
            "或為這個資料夾使用另一個資料庫。"
        )


def _ensure_column(connection: sqlite3.Connection, table: str, column: str, definition: str) -> None:
    columns = {row[1] for row in connection.execute(f'PRAGMA table_info("{table}")')}
    if column not in columns:
        connection.execute(f'ALTER TABLE "{table}" ADD COLUMN "{column}" {definition}')


def _migrate_workbook_hash_uniqueness(connection: sqlite3.Connection) -> None:
    """Replace the legacy global SHA uniqueness with per-source uniqueness.

    Byte-identical files in ``Recipe/`` and ``Data/`` are still distinct raw
    sources.  SQLite cannot drop a table-level UNIQUE constraint, so the one
    legacy table is rebuilt once while preserving every primary key.
    """
    unique_sha_only = False
    for index in connection.execute("PRAGMA index_list('workbook_versions')"):
        if not int(index[2]):
            continue
        columns = [
            str(row[2])
            for row in connection.execute(f"PRAGMA index_info('{index[1]}')")
        ]
        if columns == ["sha256"]:
            unique_sha_only = True
            break
    if not unique_sha_only:
        return
    connection.execute("DROP TABLE IF EXISTS workbook_versions__folder_migration")
    connection.execute(
        "CREATE TABLE workbook_versions__folder_migration("
        "id INTEGER PRIMARY KEY,source_file_id INTEGER,sha256 TEXT,"
        "version_number INTEGER,file_size INTEGER,imported_at TEXT,"
        "import_run_id INTEGER,processing_status TEXT,"
        "UNIQUE(source_file_id,sha256))"
    )
    connection.execute(
        "INSERT INTO workbook_versions__folder_migration("
        "id,source_file_id,sha256,version_number,file_size,imported_at,import_run_id,"
        "processing_status) SELECT id,source_file_id,sha256,version_number,file_size,"
        "imported_at,import_run_id,processing_status FROM workbook_versions"
    )
    connection.execute("DROP TABLE workbook_versions")
    connection.execute(
        "ALTER TABLE workbook_versions__folder_migration RENAME TO workbook_versions"
    )


def initialize_database(database: Path) -> None:
    """Create schema and apply additive migrations for older local databases."""
    with connect_database(database) as connection:
        connection.executescript(SCHEMA)
        _ensure_column(connection, "workbook_versions", "processing_status", "TEXT")
        _migrate_workbook_hash_uniqueness(connection)
        _ensure_column(connection, "import_runs", "completed_at", "TEXT")
        _ensure_column(connection, "import_runs", "status", "TEXT")
        _ensure_column(connection, "extracted_fields", "node_id", "INTEGER")
        _ensure_column(connection, "extracted_fields", "value_origin_coordinate", "TEXT")
        _ensure_column(connection, "extracted_fields", "source_row", "INTEGER")
        _ensure_column(connection, "extracted_fields", "field_role", "TEXT DEFAULT 'unknown'")
        _ensure_column(connection, "validation_issues", "severity", "TEXT DEFAULT 'warning'")
        _ensure_column(connection, "validation_issues", "resolved_at", "TEXT")
        _ensure_column(
            connection,
            "source_files",
            "folder_role",
            "TEXT NOT NULL DEFAULT 'unclassified'",
        )
        _ensure_column(connection, "sheets", "snapshot_json", "TEXT")
        _ensure_column(connection, "standardized_runs", "recipe_code_key", "TEXT")
        _ensure_column(connection, "standardized_runs", "recipe_code_search_key", "TEXT")
        _ensure_column(connection, "recipe_artifacts", "recipe_code_search_key", "TEXT")
        for source_id, relative_path, current_role in connection.execute(
            "SELECT id,relative_path,folder_role FROM source_files"
        ):
            role = source_folder_role(str(relative_path))
            if str(current_role or "") in {"", "other", "unclassified"} or role != "unclassified":
                connection.execute(
                    "UPDATE source_files SET folder_role=? WHERE id=?",
                    (role, int(source_id)),
                )
        for row_id, recipe_code in connection.execute(
            "SELECT id,recipe_code FROM standardized_runs "
            "WHERE recipe_code IS NOT NULL AND COALESCE(recipe_code_key,'')=''"
        ):
            connection.execute(
                "UPDATE standardized_runs SET recipe_code_key=? WHERE id=?",
                (normalize_recipe_code(recipe_code), int(row_id)),
            )
        for row_id, recipe_code in connection.execute(
            "SELECT id,recipe_code FROM standardized_runs "
            "WHERE recipe_code IS NOT NULL AND COALESCE(recipe_code_search_key,'')=''"
        ):
            connection.execute(
                "UPDATE standardized_runs SET recipe_code_search_key=? WHERE id=?",
                (loose_recipe_code_key(recipe_code), int(row_id)),
            )
        for row_id, raw_recipe_code in connection.execute(
            "SELECT id,raw_recipe_code FROM recipe_artifacts "
            "WHERE raw_recipe_code IS NOT NULL AND COALESCE(recipe_code_search_key,'')=''"
        ):
            connection.execute(
                "UPDATE recipe_artifacts SET recipe_code_search_key=? WHERE id=?",
                (loose_recipe_code_key(raw_recipe_code), int(row_id)),
            )
        connection.executescript(INDEXES)
        if ensure_recipe_search_index(connection):
            latest_completed = connection.execute(
                "SELECT MAX(id) FROM import_runs WHERE status='completed'"
            ).fetchone()[0]
            version_ids = [
                int(row[0])
                for row in connection.execute(
                    "SELECT irf.workbook_version_id FROM import_run_files irf "
                    "WHERE irf.import_run_id=("
                    "SELECT MAX(id) FROM import_runs WHERE status='completed'"
                    ") AND irf.workbook_version_id IS NOT NULL "
                    "UNION SELECT wv.id FROM workbook_versions wv "
                    "WHERE NOT EXISTS(SELECT 1 FROM import_run_files) "
                    "AND wv.version_number=(SELECT MAX(wv2.version_number) "
                    "FROM workbook_versions wv2 "
                    "WHERE wv2.source_file_id=wv.source_file_id)"
                )
            ]
            generation = (
                f"import:{int(latest_completed)}"
                if latest_completed is not None
                else f"legacy:{max(version_ids, default=0)}:{len(version_ids)}"
            )
            stored_generation = connection.execute(
                "SELECT generation FROM recipe_code_index_state WHERE id=1"
            ).fetchone()
            if stored_generation is None or str(stored_generation[0]) != generation:
                refresh_recipe_search_index(
                    connection,
                    version_ids,
                    generation=generation,
                )


def existing_hashes(database: Path) -> set[tuple[str, str]]:
    """Return ``(relative path, hash)`` pairs safe to skip on this scan.

    Databases created before Main-only parsing may already contain the raw
    worksheet snapshot but no ``standardized_runs``.  An explicitly named Main
    workbook/sheet is intentionally left out once so the current parser can
    populate the directory against that same immutable workbook version.
    """
    if not database.exists():
        return set()
    initialize_database(database)
    with connect_database(database, readonly=True) as connection:
        rows = connection.execute(
            "SELECT sf.relative_path,wv.sha256,sf.file_name,sf.folder_role,"
            "EXISTS(SELECT 1 FROM standardized_runs sr WHERE sr.workbook_version_id=wv.id),"
            "EXISTS(SELECT 1 FROM sheets sh WHERE sh.workbook_version_id=wv.id "
            "AND LOWER(TRIM(sh.sheet_name))='main'),"
            "EXISTS(SELECT 1 FROM sheets sh WHERE sh.workbook_version_id=wv.id "
            "AND sh.snapshot_json IS NULL) "
            "FROM workbook_versions wv JOIN source_files sf ON sf.id=wv.source_file_id"
        )
        skippable: set[tuple[str, str]] = set()
        for (
            relative_path,
            digest,
            file_name,
            folder_role,
            has_runs,
            has_main_sheet,
            missing_snapshot,
        ) in rows:
            stem_key = re.sub(
                r"[^a-z0-9]+",
                "",
                normalize_recipe_code(Path(str(file_name)).stem),
            )
            explicitly_main = str(folder_role) == "main" or bool(has_main_sheet) or stem_key in {
                "main",
                "mainindex",
                "recipeindex",
                "experimentindex",
            }
            recognized_role = str(folder_role) in {
                "main", "recipe", "data", "tool_model", "log"
            }
            needs_upgrade = (explicitly_main and not bool(has_runs)) or (
                recognized_role and bool(missing_snapshot)
            )
            if not needs_upgrade:
                skippable.add((str(relative_path), str(digest)))
        return skippable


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


def _raw_text(value: Any) -> str | None:
    return None if value is None else str(value)


def _import_standardized(
    connection: sqlite3.Connection,
    records: dict[str, list[dict[str, Any]]],
    version_id: int,
    report: dict[str, Any],
) -> None:
    """Insert the domain-specific workbook view while preserving the generic raw view."""
    selected = lambda section: records.get(section, [])
    run_ids: dict[str, int] = {}
    for item in selected("standardized_runs"):
        run_id = connection.execute(
            "INSERT INTO standardized_runs(workbook_version_id,run_key,external_run_id,"
            "source_sheet,source_row,source_cell,node,lot_id,wafer_id,part_id,stage,layer,"
            "operation_no,tv,recipe_code,recipe_code_key,recipe_code_search_key,recipe_purpose,"
            "por_start,por_end,tool_brand,tool_model,"
            "tool_version,process_start_time,process_end_time,tool_id,chamber,metadata_json) "
            "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                version_id,
                item["run_key"],
                _raw_text(item.get("external_run_id")),
                item.get("source_sheet"),
                item.get("source_row"),
                item.get("source_cell"),
                _raw_text(item.get("node")),
                _raw_text(item.get("lot_id")),
                _raw_text(item.get("wafer_id")),
                _raw_text(item.get("part_id")),
                _raw_text(item.get("stage")),
                _raw_text(item.get("layer")),
                _raw_text(item.get("operation_no")),
                _raw_text(item.get("tv")),
                _raw_text(item.get("recipe_code")),
                normalize_recipe_code(item.get("recipe_code")) or None,
                loose_recipe_code_key(item.get("recipe_code")) or None,
                _raw_text(item.get("recipe_purpose")),
                _raw_text(item.get("por_start")),
                _raw_text(item.get("por_end")),
                _raw_text(item.get("tool_brand")),
                _raw_text(item.get("tool_model")),
                _raw_text(item.get("tool_version")),
                _raw_text(item.get("process_start_time")),
                _raw_text(item.get("process_end_time")),
                _raw_text(item.get("tool_id")),
                _raw_text(item.get("chamber")),
                json.dumps(item.get("metadata", {}), ensure_ascii=False, default=str),
            ),
        ).lastrowid
        assert run_id is not None
        run_ids[str(item["run_key"])] = int(run_id)
        report["standardized_runs"] += 1
    for item in selected("standardized_links"):
        run_id = run_ids.get(str(item.get("run_key")))
        if run_id is None:
            continue
        connection.execute(
            "INSERT INTO standardized_links(run_id,link_type,label,source_sheet,source_cell,"
            "target_sheet,target_cell,hyperlink_target,hyperlink_location,generated) "
            "VALUES(?,?,?,?,?,?,?,?,?,?)",
            (
                run_id,
                item.get("link_type"),
                item.get("label"),
                item.get("source_sheet"),
                item.get("source_cell"),
                item.get("target_sheet"),
                item.get("target_cell"),
                item.get("hyperlink_target"),
                item.get("hyperlink_location"),
                int(bool(item.get("generated"))),
            ),
        )
        report["standardized_links"] += 1
    connection.executemany(
        "INSERT INTO tool_model_capabilities(workbook_version_id,tool_model,tool_version,"
        "raw_parameter_name,normalized_parameter_name,raw_value,numeric_min,numeric_max,unit,"
        "source_sheet,source_cell) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
        [
            (
                version_id,
                item.get("tool_model"),
                item.get("tool_version"),
                item.get("raw_parameter_name"),
                item.get("normalized_parameter_name"),
                _raw_text(item.get("raw_value")),
                item.get("numeric_min"),
                item.get("numeric_max"),
                item.get("unit"),
                item.get("source_sheet"),
                item.get("source_cell"),
            )
            for item in selected("tool_model_capabilities")
        ],
    )
    report["tool_model_capabilities"] += len(selected("tool_model_capabilities"))
    for item in selected("standardized_recipe_steps"):
        run_id = run_ids.get(str(item.get("run_key")))
        if run_id is None:
            continue
        connection.execute(
            "INSERT INTO standardized_recipe_steps(run_id,recipe_code,step_index,step_name,"
            "source_sheet,source_cell) VALUES(?,?,?,?,?,?)",
            (
                run_id,
                item.get("recipe_code"),
                item.get("step_index"),
                item.get("step_name"),
                item.get("source_sheet"),
                item.get("source_cell"),
            ),
        )
        report["standardized_recipe_steps"] += 1
    for item in selected("standardized_recipe_parameters"):
        run_id = run_ids.get(str(item.get("run_key")))
        if run_id is None:
            continue
        connection.execute(
            "INSERT INTO standardized_recipe_parameters(run_id,recipe_code,step_index,step_name,"
            "raw_parameter_name,normalized_parameter_name,raw_value,numeric_value,unit,source_sheet,"
            "source_cell) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
            (
                run_id,
                item.get("recipe_code"),
                item.get("step_index"),
                item.get("step_name"),
                item.get("raw_parameter_name"),
                item.get("normalized_parameter_name"),
                _raw_text(item.get("raw_value")),
                item.get("numeric_value"),
                item.get("unit"),
                item.get("source_sheet"),
                item.get("source_cell"),
            ),
        )
        report["standardized_recipe_parameters"] += 1
    for item in selected("standardized_measurements"):
        run_id = run_ids.get(str(item.get("run_key")))
        if run_id is None:
            continue
        connection.execute(
            "INSERT INTO standardized_measurements(run_id,sample_id,sample_column,context_json,"
            "raw_metric_name,normalized_metric_name,replicate_index,raw_value,numeric_value,unit,"
            "source_sheet,source_cell) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                run_id,
                item.get("sample_id"),
                item.get("sample_column"),
                json.dumps(item.get("context", {}), ensure_ascii=False, default=str),
                item.get("raw_metric_name"),
                item.get("normalized_metric_name"),
                item.get("replicate_index"),
                _raw_text(item.get("raw_value")),
                item.get("numeric_value"),
                item.get("unit"),
                item.get("source_sheet"),
                item.get("source_cell"),
            ),
        )
        report["standardized_measurements"] += 1
    for item in selected("standardized_log_values"):
        run_id = run_ids.get(str(item.get("run_key")))
        if run_id is None:
            continue
        connection.execute(
            "INSERT INTO standardized_log_values(run_id,log_run_label,tool_chamber,raw_signal_name,"
            "normalized_signal_name,rule_text,time_index,time_label,raw_value,numeric_value,unit,"
            "source_sheet,source_cell) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                run_id,
                _raw_text(item.get("log_run_label")),
                _raw_text(item.get("tool_chamber")),
                item.get("raw_signal_name"),
                item.get("normalized_signal_name"),
                _raw_text(item.get("rule_text")),
                item.get("time_index"),
                _raw_text(item.get("time_label")),
                _raw_text(item.get("raw_value")),
                item.get("numeric_value"),
                item.get("unit"),
                item.get("source_sheet"),
                item.get("source_cell"),
            ),
        )
        report["standardized_log_values"] += 1
    for item in selected("standardized_log_signals"):
        run_id = run_ids.get(str(item.get("run_key")))
        if run_id is None:
            continue
        connection.execute(
            "INSERT INTO standardized_log_signals(run_id,raw_signal_name,normalized_signal_name,"
            "rule_text,unit,source_sheet,source_cell,rule_source_cell) VALUES(?,?,?,?,?,?,?,?)",
            (
                run_id,
                item.get("raw_signal_name"),
                item.get("normalized_signal_name"),
                _raw_text(item.get("rule_text")),
                item.get("unit"),
                item.get("source_sheet"),
                item.get("source_cell"),
                item.get("rule_source_cell"),
            ),
        )
        report["standardized_log_signals"] += 1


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
        "standardized_runs": 0,
        "standardized_links": 0,
        "tool_model_capabilities": 0,
        "standardized_recipe_steps": 0,
        "standardized_recipe_parameters": 0,
        "standardized_measurements": 0,
        "standardized_log_signals": 0,
        "standardized_log_values": 0,
        "cross_file_artifacts": 0,
        "cross_file_source_pages": 0,
        "cross_file_confirmed_links": 0,
        "cross_file_review_links": 0,
        "reprocessed_files": 0,
    }
    sheets_by_file: dict[str, list[dict[str, Any]]] = defaultdict(list)
    blocks_by_sheet: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    fields_by_block: dict[tuple[str, str, str], list[dict[str, Any]]] = defaultdict(list)
    images_by_sheet: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    classifications: dict[tuple[str, str], dict[str, Any]] = {}
    standardized_by_file: defaultdict[str, dict[str, list[dict[str, Any]]]] = defaultdict(
        lambda: defaultdict(list)
    )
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
    for section in STANDARDIZED_IMPORT_SECTIONS:
        for item in result.get(section, []):
            standardized_by_file[str(item["relative_path"])][section].append(item)

    now = datetime.now(timezone.utc).isoformat()
    import_issues = list(result["issues"])
    connection = connect_database(database)
    try:
        _validate_input_root(connection, input_path)
        connection.execute("BEGIN IMMEDIATE")
        run_id = connection.execute(
            "INSERT INTO import_runs(started_at,status,input_path,report_json) VALUES(?,?,?,?)",
            (now, "running", str(input_path), "{}"),
        ).lastrowid
        assert run_id is not None
        for file_record in result["files"]:
            relative_path = str(file_record["relative_path"])
            folder_role = str(file_record.get("folder_role") or "unclassified")
            source = connection.execute(
                "SELECT id FROM source_files WHERE relative_path=?",
                (relative_path,),
            ).fetchone()
            if source:
                source_id = int(source[0])
                connection.execute(
                    "UPDATE source_files SET file_name=?,folder_role=? WHERE id=?",
                    (file_record["file_name"], folder_role, source_id),
                )
            else:
                inserted_source_id = connection.execute(
                    "INSERT INTO source_files(relative_path,file_name,folder_role) VALUES(?,?,?)",
                    (relative_path, file_record["file_name"], folder_role),
                ).lastrowid
                assert inserted_source_id is not None
                source_id = int(inserted_source_id)
                report["new_files"] += 1
            existing = connection.execute(
                "SELECT id FROM workbook_versions WHERE source_file_id=? AND sha256=?",
                (source_id, file_record["sha256"]),
            ).fetchone()
            if existing:
                sections = standardized_by_file.get(relative_path, {})
                has_existing_runs = bool(
                    connection.execute(
                        "SELECT 1 FROM standardized_runs WHERE workbook_version_id=? LIMIT 1",
                        (int(existing[0]),),
                    ).fetchone()
                )
                should_reprocess = bool(
                    file_record.get("status") != "unchanged"
                    and sections.get("standardized_runs")
                    and not has_existing_runs
                )
                needs_snapshot_upgrade = bool(
                    file_record.get("status") != "unchanged"
                    and connection.execute(
                        "SELECT 1 FROM sheets WHERE workbook_version_id=? "
                        "AND snapshot_json IS NULL LIMIT 1",
                        (int(existing[0]),),
                    ).fetchone()
                )
                connection.execute(
                    "INSERT INTO import_run_files(import_run_id,source_file_id,"
                    "workbook_version_id,relative_path,scan_status) VALUES(?,?,?,?,?)",
                    (
                        int(run_id),
                        source_id,
                        int(existing[0]),
                        relative_path,
                        (
                            "reprocessed"
                            if should_reprocess or needs_snapshot_upgrade
                            else "unchanged"
                        ),
                    ),
                )
                if needs_snapshot_upgrade:
                    for profile in sheets_by_file.get(relative_path, []):
                        snapshot = profile.get("snapshot_matrix", [])
                        profile_payload = {
                            key: value
                            for key, value in profile.items()
                            if key != "snapshot_matrix"
                        }
                        connection.execute(
                            "UPDATE sheets SET profile_json=?,snapshot_json=? "
                            "WHERE workbook_version_id=? AND sheet_name=?",
                            (
                                json.dumps(
                                    profile_payload,
                                    ensure_ascii=False,
                                    default=str,
                                ),
                                json.dumps(snapshot, ensure_ascii=False, default=str),
                                int(existing[0]),
                                profile["sheet_name"],
                            ),
                        )
                if should_reprocess:
                    _import_standardized(
                        connection,
                        sections,
                        int(existing[0]),
                        report,
                    )
                if should_reprocess or needs_snapshot_upgrade:
                    report["reprocessed_files"] += 1
                else:
                    report["skipped_files"] += 1
                continue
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
            assert version_id is not None
            connection.execute(
                "INSERT INTO import_run_files(import_run_id,source_file_id,workbook_version_id,"
                "relative_path,scan_status) VALUES(?,?,?,?,?)",
                (
                    int(run_id),
                    source_id,
                    int(version_id),
                    relative_path,
                    str(file_record.get("status") or "unknown"),
                ),
            )
            report["new_versions"] += 1
            for profile in sheets_by_file[file_record["relative_path"]]:
                snapshot = profile.get("snapshot_matrix", [])
                profile_payload = {
                    key: value
                    for key, value in profile.items()
                    if key != "snapshot_matrix"
                }
                sheet_id = connection.execute(
                    "INSERT INTO sheets(workbook_version_id,sheet_name,profile_json,snapshot_json) "
                    "VALUES(?,?,?,?)",
                    (
                        version_id,
                        profile["sheet_name"],
                        json.dumps(profile_payload, ensure_ascii=False, default=str),
                        json.dumps(snapshot, ensure_ascii=False, default=str),
                    ),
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
                              field["normalized_field_name"], _raw_text(field["raw_value"]),
                              _raw_text(field["normalized_value"]), field["raw_unit"],
                              field["normalized_unit"], field["data_type"],
                              field["cell_coordinate"], field.get("value_origin_coordinate"),
                              field.get("source_row"), field.get("field_role", "unknown"),
                              field["extraction_rule"],
                              field["confidence_score"], field["review_status"])
                             for field in fields],
                        )
                        report["fields"] += len(fields)
            _import_standardized(
                connection,
                standardized_by_file[file_record["relative_path"]],
                int(version_id),
                report,
            )
        cross_file_report = refresh_cross_file_directory(connection, int(run_id))
        report["cross_file_artifacts"] = cross_file_report["artifacts"]
        report["cross_file_source_pages"] = cross_file_report["source_pages"]
        report["cross_file_confirmed_links"] = cross_file_report["confirmed_links"]
        report["cross_file_review_links"] = cross_file_report["review_links"]
        report["cross_file_unmatched_artifacts"] = cross_file_report["unmatched_artifacts"]
        report["cross_file_conflict_artifacts"] = cross_file_report["conflict_artifacts"]
        report["warnings"] = len(import_issues)
        connection.executemany(
            "INSERT INTO validation_issues(import_run_id,issue_type,file_name,message,details_json,"
            "severity) VALUES(?,?,?,?,?,?)",
            [(run_id, issue.get("type"), issue.get("file"), issue.get("message"),
              json.dumps(issue, ensure_ascii=False), issue.get("severity", "warning"))
             for issue in import_issues],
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
