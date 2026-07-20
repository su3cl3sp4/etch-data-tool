from __future__ import annotations
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
import json, sqlite3

SCHEMA="""
PRAGMA foreign_keys=ON;
CREATE TABLE IF NOT EXISTS import_runs(id INTEGER PRIMARY KEY, started_at TEXT, input_path TEXT, report_json TEXT);
CREATE TABLE IF NOT EXISTS source_files(id INTEGER PRIMARY KEY, relative_path TEXT, file_name TEXT, UNIQUE(relative_path));
CREATE TABLE IF NOT EXISTS workbook_versions(id INTEGER PRIMARY KEY, source_file_id INTEGER, sha256 TEXT UNIQUE, version_number INTEGER, file_size INTEGER, imported_at TEXT, import_run_id INTEGER);
CREATE TABLE IF NOT EXISTS sheets(id INTEGER PRIMARY KEY, workbook_version_id INTEGER, sheet_name TEXT, profile_json TEXT);
CREATE TABLE IF NOT EXISTS detected_blocks(id INTEGER PRIMARY KEY, sheet_id INTEGER, block_key TEXT, start_row INTEGER, end_row INTEGER, start_column INTEGER, end_column INTEGER, predicted_type TEXT, confidence REAL, data_json TEXT, rule_version TEXT);
CREATE TABLE IF NOT EXISTS experiments(id INTEGER PRIMARY KEY, workbook_version_id INTEGER, external_id TEXT, process_class TEXT, flexible_json TEXT);
CREATE TABLE IF NOT EXISTS recipes(id INTEGER PRIMARY KEY, experiment_id INTEGER, recipe_id TEXT, version TEXT, flexible_json TEXT);
CREATE TABLE IF NOT EXISTS recipe_steps(id INTEGER PRIMARY KEY, recipe_id INTEGER, step_name TEXT, sequence_number INTEGER, flexible_json TEXT);
CREATE TABLE IF NOT EXISTS extracted_fields(id INTEGER PRIMARY KEY, block_id INTEGER, raw_field_name TEXT, normalized_field_name TEXT, raw_value TEXT, normalized_value TEXT, raw_unit TEXT, normalized_unit TEXT, data_type TEXT, cell_coordinate TEXT, extraction_rule TEXT, confidence REAL, review_status TEXT);
CREATE TABLE IF NOT EXISTS measurements(id INTEGER PRIMARY KEY, experiment_id INTEGER, field_id INTEGER, measurement_type TEXT, value TEXT, unit TEXT, flexible_json TEXT);
CREATE TABLE IF NOT EXISTS comments(id INTEGER PRIMARY KEY, experiment_id INTEGER, field_id INTEGER, comment_text TEXT);
CREATE TABLE IF NOT EXISTS image_metadata(id INTEGER PRIMARY KEY, sheet_id INTEGER, anchor TEXT, row_number INTEGER, column_number INTEGER, width_px REAL, height_px REAL, image_format TEXT);
CREATE TABLE IF NOT EXISTS field_mappings(id INTEGER PRIMARY KEY, alias TEXT, normalized_name TEXT, confidence REAL, approval_status TEXT);
CREATE TABLE IF NOT EXISTS process_classifications(id INTEGER PRIMARY KEY, sheet_id INTEGER UNIQUE, process_class TEXT, confidence REAL, matched_keywords_json TEXT, requires_review INTEGER);
CREATE TABLE IF NOT EXISTS field_edit_history(id INTEGER PRIMARY KEY, field_id INTEGER, edited_at TEXT DEFAULT CURRENT_TIMESTAMP, reviewer TEXT, action TEXT, before_json TEXT, after_json TEXT, reviewer_note TEXT);
CREATE TABLE IF NOT EXISTS validation_issues(id INTEGER PRIMARY KEY, import_run_id INTEGER, issue_type TEXT, file_name TEXT, message TEXT, details_json TEXT);
"""

def import_result(result: dict[str,Any],db_path: Path,input_path: Path) -> dict[str,Any]:
    db_path.parent.mkdir(parents=True,exist_ok=True); report={"new_files":0,"skipped_files":0,"new_versions":0,"sheets":0,"blocks":0,"low_confidence":0,"issues":len(result["issues"])}
    with sqlite3.connect(db_path) as con:
        con.executescript(SCHEMA); now=datetime.now(timezone.utc).isoformat()
        run=con.execute("INSERT INTO import_runs(started_at,input_path,report_json) VALUES(?,?,?)",(now,str(input_path),"{}")).lastrowid
        for file in result["files"]:
            existing=con.execute("SELECT id FROM workbook_versions WHERE sha256=?",(file["sha256"],)).fetchone()
            if existing:
                report["skipped_files"]+=1
                continue
            row=con.execute("SELECT id FROM source_files WHERE relative_path=?",(file["relative_path"],)).fetchone()
            if row: source_id=row[0]
            else:
                source_id=con.execute("INSERT INTO source_files(relative_path,file_name) VALUES(?,?)",(file["relative_path"],file["file_name"])).lastrowid; report["new_files"]+=1
            version=con.execute("SELECT COALESCE(MAX(version_number),0)+1 FROM workbook_versions WHERE source_file_id=?",(source_id,)).fetchone()[0]
            wid=con.execute("INSERT INTO workbook_versions(source_file_id,sha256,version_number,file_size,imported_at,import_run_id) VALUES(?,?,?,?,?,?)",(source_id,file["sha256"],version,file["size"],now,run)).lastrowid; report["new_versions"]+=1
            for profile in [s for s in result["sheets"] if s["file_name"]==file["file_name"]]:
                sid=con.execute("INSERT INTO sheets(workbook_version_id,sheet_name,profile_json) VALUES(?,?,?)",(wid,profile["sheet_name"],json.dumps(profile,ensure_ascii=False))).lastrowid; report["sheets"]+=1
                classification = next((item for item in result["classifications"]
                                       if item["file_name"] == file["file_name"]
                                       and item["sheet_name"] == profile["sheet_name"]), None)
                if classification:
                    con.execute("INSERT INTO process_classifications(sheet_id,process_class,confidence,matched_keywords_json,requires_review) VALUES(?,?,?,?,?)",
                                (sid, classification["process_class"], classification["confidence"],
                                 json.dumps(classification["matched_keywords"], ensure_ascii=False),
                                 int(classification["requires_review"])))
                for image in [i for i in result["images"] if i["file_name"]==file["file_name"] and i["sheet_name"]==profile["sheet_name"]]:
                    con.execute("INSERT INTO image_metadata(sheet_id,anchor,row_number,column_number,width_px,height_px,image_format) VALUES(?,?,?,?,?,?,?)",(sid,image["anchor"],image["row"],image["column"],image["width_px"],image["height_px"],image["format"]))
                for block in [b for b in result["blocks"] if b["file_name"]==file["file_name"] and b["sheet_name"]==profile["sheet_name"]]:
                    bid=con.execute("INSERT INTO detected_blocks(sheet_id,block_key,start_row,end_row,start_column,end_column,predicted_type,confidence,data_json,rule_version) VALUES(?,?,?,?,?,?,?,?,?,?)",(sid,block["block_id"],block["start_row"],block["end_row"],block["start_column"],block["end_column"],block["predicted_type"],block["confidence_score"],json.dumps(block["matrix"],ensure_ascii=False,default=str),"0.1")).lastrowid; report["blocks"]+=1; report["low_confidence"]+=int(block["requires_review"])
                    for field in [f for f in result["fields"] if f["file_name"]==file["file_name"] and f["sheet_name"]==profile["sheet_name"] and f["block_id"]==block["block_id"]]:
                        con.execute("INSERT INTO extracted_fields(block_id,raw_field_name,normalized_field_name,raw_value,normalized_value,raw_unit,normalized_unit,data_type,cell_coordinate,extraction_rule,confidence,review_status) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",(bid,field["raw_field_name"],field["normalized_field_name"],str(field["raw_value"]),str(field["normalized_value"]),field["raw_unit"],field["normalized_unit"],field["data_type"],field["cell_coordinate"],field["extraction_rule"],field["confidence_score"],field["review_status"]))
        for issue in result["issues"]: con.execute("INSERT INTO validation_issues(import_run_id,issue_type,file_name,message,details_json) VALUES(?,?,?,?,?)",(run,issue.get("type"),issue.get("file"),issue.get("message"),json.dumps(issue,ensure_ascii=False)))
        con.execute("UPDATE import_runs SET report_json=? WHERE id=?",(json.dumps(report,ensure_ascii=False),run))
    return report
