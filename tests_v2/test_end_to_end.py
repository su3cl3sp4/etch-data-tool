from pathlib import Path
import csv, hashlib, json, sqlite3
from openpyxl import load_workbook
from etch_data_tool.blocks import detect_blocks
from etch_data_tool.database import import_result
from etch_data_tool.analysis import apply_review, export_review, pivot_records, query_fields
from etch_data_tool.extract import extract_fields
from etch_data_tool.generate_samples import generate_samples
from etch_data_tool.pipeline import inspect_directory
from etch_data_tool.reader import file_hash, read_workbook
from etch_data_tool.reports import export_tcad, write_reports

def test_generate_required_synthetic_cases(tmp_path):
    made=generate_samples(tmp_path); assert len(made)>=25
    assert all("SYNTHETIC" in p.read_bytes().decode("latin1",errors="ignore") or p.suffix==".xlsx" for p in made)

def test_multi_sheet_and_images(tmp_path):
    generate_samples(tmp_path); result=inspect_directory(tmp_path)
    assert sum(s["file_name"]=="multi_sheet.xlsx" for s in result["sheets"])==2
    assert any(i["file_name"]=="with_image.xlsx" for i in result["images"])

def test_multi_block_detection(tmp_path):
    generate_samples(tmp_path); result=inspect_directory(tmp_path)
    assert sum(b["file_name"]=="multi_block.xlsx" for b in result["blocks"])>=2

def test_key_value_and_header_extraction(tmp_path):
    generate_samples(tmp_path); result=inspect_directory(tmp_path)
    rules={f["extraction_rule"] for f in result["fields"]}
    assert "key_value" in rules and "header_row" in rules
    assert all(f["cell_coordinate"] for f in result["fields"])

def test_process_classification_and_unknown(tmp_path):
    generate_samples(tmp_path); result=inspect_directory(tmp_path)
    classes={x["file_name"]:x["process_class"] for x in result["classifications"]}
    assert classes["ftv_example.xlsx"]=="FTV" and classes["vb_example.xlsx"]=="VB"
    assert classes["unknown_example.xlsx"]=="Unknown"
    assert any(b["predicted_type"]=="unknown" for b in result["blocks"])

def test_alias_unit_missing_and_duplicate_fields(tmp_path):
    generate_samples(tmp_path); result=inspect_directory(tmp_path)
    fields=result["fields"]
    assert any(f["normalized_field_name"]=="chamber_pressure" for f in fields)
    assert any(f["raw_unit"]=="nm" for f in fields)
    assert any(f["data_type"]=="missing" for f in fields)
    duplicates=[f for f in fields if f["file_name"]=="duplicate_fields.xlsx" and f["normalized_field_name"]=="top_cd"]
    assert len(duplicates)>=2

def test_corrupt_file_does_not_stop_batch_and_sources_unchanged(tmp_path):
    generate_samples(tmp_path); before={p.name:file_hash(p) for p in tmp_path.glob("*.xlsx")}
    result=inspect_directory(tmp_path)
    assert len(result["issues"])>=1 and len(result["sheets"])>=24
    assert before=={p.name:file_hash(p) for p in tmp_path.glob("*.xlsx")}

def test_incremental_import_and_versioning(tmp_path):
    data=tmp_path/"data"; generate_samples(data); db=tmp_path/"test.db"
    first=inspect_directory(data); r1=import_result(first,db,data); r2=import_result(first,db,data)
    assert r1["new_versions"]>0 and r2["new_versions"]==0 and r2["skipped_files"]==len(first["files"])
    path=data/"clean_table.xlsx"; wb=load_workbook(path); wb.active["A3"]="SYN-CHANGED"; wb.save(path)
    r3=import_result(inspect_directory(data),db,data); assert r3["new_versions"]==1
    with sqlite3.connect(db) as con:
        source=con.execute("SELECT id FROM source_files WHERE file_name='clean_table.xlsx'").fetchone()[0]
        assert con.execute("SELECT COUNT(*) FROM workbook_versions WHERE source_file_id=?",(source,)).fetchone()[0]==2

def test_reports_and_tcad_export(tmp_path):
    data=tmp_path/"data"; generate_samples(data); result=inspect_directory(data)
    reports=write_reports(result,tmp_path/"reports",{"new_versions":1}); exports=export_tcad(result,tmp_path/"tcad")
    assert all(p.exists() for p in reports+exports)
    payload=json.loads((tmp_path/"tcad"/"tcad_inputs.json").read_text(encoding="utf-8"))
    assert payload["records"] and all("source" in row and "is_estimated" in row for row in payload["records"])

def test_database_required_tables(tmp_path):
    data=tmp_path/"data"; generate_samples(data); db=tmp_path/"test.db"; import_result(inspect_directory(data),db,data)
    required={"source_files","workbook_versions","sheets","detected_blocks","experiments","recipes","recipe_steps","extracted_fields","measurements","comments","image_metadata","field_mappings","import_runs","validation_issues","process_classifications","field_edit_history"}
    with sqlite3.connect(db) as con: tables={r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    assert required<=tables

def test_leading_blank_header_is_not_treated_as_multilevel(tmp_path):
    from openpyxl import Workbook
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); sheet=workbook.active; sheet.title="Complex"
    sheet.append([None,"qwa","qwef","qef"]); sheet.append(["sample-a",6,"a/v/h/w","reaction+N2"])
    workbook.save(data/"bilingual_complex.xlsx")
    result=inspect_directory(data); fields=result["fields"]
    assert any(f["raw_field_name"]=="unnamed_column_1" and f["raw_value"]=="sample-a" for f in fields)
    assert any(f["raw_field_name"]=="qwa" and f["raw_value"]==6 and f["cell_coordinate"]=="B2" for f in fields)
    assert all(f["extraction_rule"]=="header_row" for f in fields)

def test_search_returns_sibling_variables_and_review_round_trip(tmp_path):
    from openpyxl import Workbook
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); sheet=workbook.active
    sheet.append([None,"qwa","qef"]); sheet.append(["sample-a",6,"reaction+N2"]); workbook.save(data/"complex.xlsx")
    database=tmp_path/"analysis.db"; import_result(inspect_directory(data),database,data)
    records=query_fields(database,text="N2")
    assert {record["raw_field_name"] for record in records}>={"unnamed_column_1","qwa","qef"}
    assert pivot_records(records)[0]["qwa"]==6.0
    review=export_review(database,tmp_path/"review.csv",text="N2")
    content=review.read_text(encoding="utf-8-sig")
    rows=list(csv.DictReader(content.splitlines())); target=next(row for row in rows if row["raw_field_name"]=="qwa")
    target["proposed_normalized_name"]="response_score"; target["action"]="update"
    with review.open("w",encoding="utf-8-sig",newline="") as stream:
        writer=csv.DictWriter(stream,fieldnames=rows[0].keys()); writer.writeheader(); writer.writerows(rows)
    summary=apply_review(database,review,"tester"); assert summary["updated"]==1
    assert any(record["normalized_field_name"]=="response_score" for record in query_fields(database,text="N2"))
    with sqlite3.connect(database) as connection: assert connection.execute("SELECT COUNT(*) FROM field_edit_history").fetchone()[0]==1
