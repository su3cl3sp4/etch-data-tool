from pathlib import Path
import csv, hashlib, json, sqlite3
from openpyxl import load_workbook
from etch_data_tool.blocks import detect_blocks
from etch_data_tool.database import connect_database, import_result
from etch_data_tool.analysis import (
    apply_inline_edits,
    apply_review,
    export_review,
    pivot_records,
    query_fields,
    recipe_steps_for_block,
    variable_statistics,
)
from etch_data_tool.extract import extract_fields
from etch_data_tool.generate_samples import generate_samples, _standardized_recipe_sample
from etch_data_tool.pipeline import inspect_directory
from etch_data_tool.import_service import import_directory
from etch_data_tool.reader import file_hash, read_workbook
from etch_data_tool.reports import export_tcad, write_reports
from etch_data_tool.source_grid import source_window
from etch_data_tool.source_grid import database_sheet_window, source_sync_state
from etch_data_tool.recipe_analysis import (
    analysis_ready_long,
    analysis_ready_wide,
    available_machines,
    available_metrics,
    available_recipes,
    compare_recipes,
)
from etch_data_tool.engineer_workflow import search_standardized_runs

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
    assert "key_value" in rules and ({"header_row", "hierarchical_table"} & rules)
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
    required={"source_files","workbook_versions","sheets","detected_blocks","data_nodes","experiments","recipes","recipe_steps","extracted_fields","measurements","comments","image_metadata","field_mappings","import_runs","validation_issues","process_classifications","field_edit_history"}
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
    assert all(f["extraction_rule"]!="multi_level_header" for f in fields)

def test_merged_hierarchy_is_not_mistaken_for_variable_names(tmp_path):
    from openpyxl import Workbook
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); sheet=workbook.active; sheet.title="Hierarchy"
    for column,name in enumerate(["國","英","數","自","社"],4): sheet.cell(1,column,name)
    sheet.merge_cells("A2:A7"); sheet["A2"]="一年級"
    sheet.merge_cells("B2:B4"); sheet["B2"]="A班"
    sheet.merge_cells("B5:B7"); sheet["B5"]="B班"
    for row in range(2,8):
        sheet.cell(row,3,f"{row-1}號")
        for column in range(4,9): sheet.cell(row,column,(row-2)*5+column-3)
    path=data/"hierarchy.xlsx"; workbook.save(path)
    result=inspect_directory(data); fields=result["fields"]
    assert not any(field["raw_field_name"] in {"一年級","A班","B班"} for field in fields)
    assert {field["raw_field_name"] for field in fields if field["field_role"]=="measure"}=={"國","英","數","自","社"}
    class_at_row_6=next(field for field in fields if field["cell_coordinate"]=="B6")
    assert class_at_row_6["raw_field_name"]=="unnamed_column_2"
    assert class_at_row_6["raw_value"]=="B班" and class_at_row_6["field_role"]=="dimension"
    assert class_at_row_6["value_origin_coordinate"]=="B5"

def test_relationship_options_only_show_numeric_cooccurring_variables(tmp_path):
    from openpyxl import Workbook
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); sheet=workbook.active
    sheet.append([None,None,"樣品","X量測","Y量測"])
    sheet.append(["第一層","A班","S1",1,10])
    sheet.append(["第一層","B班","S2",2,20])
    path=data/"relations.xlsx"; workbook.save(path)
    database=tmp_path/"relations.db"; import_result(inspect_directory(data),database,data)
    all_options={item["name"] for item in variable_statistics(database,numeric_only=True)}
    y_options={item["name"] for item in variable_statistics(database,numeric_only=True,cooccurs_with="x量測")}
    assert all_options=={"x量測","y量測"}
    assert y_options=={"x量測","y量測"}
    records=query_fields(database,variables=["x量測","y量測"])
    assert len(pivot_records(records,required_variables=["x量測","y量測"]))==2

def test_source_window_keeps_excel_grid_orientation_and_merged_context(tmp_path):
    from openpyxl import Workbook
    workbook=Workbook(); sheet=workbook.active; sheet.title="Grid"
    sheet.append([None,None,"樣品","X","Y"])
    sheet.merge_cells("A2:A4"); sheet["A2"]="第一層"
    sheet.merge_cells("B2:B3"); sheet["B2"]="A班"; sheet["B4"]="B班"
    for row in range(2,5): sheet.cell(row,3,f"S{row-1}"); sheet.cell(row,4,row); sheet.cell(row,5,row*10)
    path=tmp_path/"grid.xlsx"; workbook.save(path)
    window=source_window(path,"Grid",3,["D3"],1,4,1,5)
    assert list(window.frame.columns)==["A","B","C","D","E"]
    assert window.frame.loc[3,"A"]=="第一層" and window.frame.loc[3,"B"]=="A班"
    assert window.frame.loc[3,"D"]==3 and "D3" in window.focus_cells

def test_step_recipe_preserves_long_text_and_builds_ordered_step_nodes(tmp_path):
    data=tmp_path/"data"; generate_samples(data)
    result=inspect_directory(data)
    fields=[field for field in result["fields"] if field["file_name"]=="step_recipe_long_text.xlsx"]
    instruction=next(field for field in fields if field["cell_coordinate"]=="C5")
    assert instruction["field_role"]=="note"
    assert "synthetic surface indicator becomes amber" in instruction["raw_value"]
    assert "\n" in instruction["raw_value"]
    assert any(field["normalized_field_name"]=="process_time" and field["field_role"]=="measure" for field in fields)

    database=tmp_path/"steps.db"; import_result(result,database,data)
    records=query_fields(database,text="amber")
    assert {record["file_name"] for record in records}=={"step_recipe_long_text.xlsx"}
    matched=[record for record in records if "amber" in str(record["raw_value"])]
    assert len(matched)==2 and {record["node_id"] for record in matched}=={matched[0]["node_id"]}
    assert matched[0]["node_type"]=="recipe_step"
    assert matched[0]["node_label"]=="Step 2" and matched[0]["hierarchy_level"]==2
    assert matched[0]["parent_node_id"] is not None
    assert {record["normalized_field_name"] for record in records}>={"recipe_id","step_name","step_instruction","process_time"}

    first=records[0]
    steps=recipe_steps_for_block(
        database,first["relative_path"],first["version_number"],first["sheet_name"],first["block_key"]
    )
    assert [step["node_label"] for step in steps]==["Step 1","Step 2","Step 3","Step 4"]
    assert "amber" in next(
        field["raw_value"]
        for field in steps[1]["fields"]
        if field["normalized_field_name"]=="step_instruction"
    )
    numeric={item["name"] for item in variable_statistics(database,text="amber",numeric_only=True)}
    assert numeric=={"process_time"}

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

def test_unchanged_incremental_import_does_not_reopen_workbook(tmp_path, monkeypatch):
    from openpyxl import Workbook
    from etch_data_tool import pipeline
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); workbook.active.append(["Pressure (mTorr)","Top CD (nm)"]); workbook.active.append([10,100]); workbook.save(data/"one.xlsx")
    database=tmp_path/"incremental.db"; import_directory(data,database)
    calls=0; original=pipeline.read_workbook
    def tracked(path):
        nonlocal calls; calls+=1; return original(path)
    monkeypatch.setattr(pipeline,"read_workbook",tracked)
    _,report=import_directory(data,database)
    assert calls==0 and report["skipped_files"]==1 and report["new_versions"]==0

def test_type_mismatch_is_warned_but_raw_text_is_imported(tmp_path):
    from openpyxl import Workbook
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); workbook.active.append(["Pressure (mTorr)","Top CD (nm)"]); workbook.active.append(["operator-note",100]); workbook.save(data/"mixed.xlsx")
    result=inspect_directory(data)
    assert any(issue["type"]=="type_mismatch" and issue["cell_coordinate"]=="A2" for issue in result["issues"])
    database=tmp_path/"mixed.db"; import_result(result,database,data)
    with connect_database(database,readonly=True) as connection:
        row=connection.execute("SELECT raw_value,data_type FROM extracted_fields WHERE normalized_field_name='chamber_pressure'").fetchone()
        warning=connection.execute("SELECT issue_type FROM validation_issues WHERE issue_type='type_mismatch'").fetchone()
    assert row==("operator-note","text") and warning is not None

def test_wal_reader_is_not_blocked_by_atomic_import_and_nodes_are_linked(tmp_path):
    from openpyxl import Workbook
    data=tmp_path/"data"; data.mkdir(); workbook=Workbook(); workbook.active.append(["Pressure (mTorr)","Top CD (nm)"]); workbook.active.append([10,100]); workbook.save(data/"one.xlsx")
    database=tmp_path/"wal.db"; first=inspect_directory(data); import_result(first,database,data)
    reader=connect_database(database,readonly=True); reader.execute("BEGIN"); assert reader.execute("SELECT COUNT(*) FROM extracted_fields").fetchone()[0]==2
    workbook.active["A2"]=11; workbook.save(data/"one.xlsx"); report=import_result(inspect_directory(data),database,data)
    assert report["new_versions"]==1
    assert reader.execute("SELECT COUNT(*) FROM extracted_fields").fetchone()[0]==2
    reader.rollback(); reader.close()
    with connect_database(database,readonly=True) as connection:
        assert connection.execute("SELECT COUNT(*) FROM extracted_fields WHERE node_id IS NULL").fetchone()[0]==0
        assert connection.execute("SELECT COUNT(*) FROM data_nodes WHERE hierarchy_level=1").fetchone()[0]>=2


def test_database_preview_stays_on_imported_snapshot_until_reimport(tmp_path):
    from openpyxl import Workbook

    data = tmp_path / "data"
    data.mkdir()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Results"
    sheet.append(["Sample", "Gas", "Response"])
    sheet.append(["S1", "N2", 10])
    path = data / "snapshot.xlsx"
    workbook.save(path)
    database = tmp_path / "snapshot.db"
    import_directory(data, database)

    records = query_fields(database, text="N2")
    first = records[0]
    original = database_sheet_window(
        database, "snapshot.xlsx", 1, "Results", ["C2"], maximum_rows=20
    )
    assert original.frame.loc[2, "C"] == 10
    assert source_sync_state(path, first["sha256"]).status == "synchronized"

    workbook = load_workbook(path)
    workbook["Results"]["C2"] = 99
    workbook.save(path)
    assert source_sync_state(path, first["sha256"]).status == "changed"
    unchanged_preview = database_sheet_window(
        database, "snapshot.xlsx", 1, "Results", ["C2"], maximum_rows=20
    )
    assert unchanged_preview.frame.loc[2, "C"] == 10

    _, report = import_directory(data, database)
    assert report["new_versions"] == 1
    latest = query_fields(database, text="N2")
    assert {record["version_number"] for record in latest} == {2}
    assert next(
        record["normalized_value"]
        for record in latest
        if record["normalized_field_name"] == "response"
    ) == "99"


def test_related_text_requires_both_terms_on_same_worksheet(tmp_path):
    from openpyxl import Workbook

    data = tmp_path / "data"
    data.mkdir()
    workbook = Workbook()
    first = workbook.active
    first.title = "CD Results"
    first.append(["Gas", "Top CD"])
    first.append(["N2", 100])
    second = workbook.create_sheet("Depth Results")
    second.append(["Gas", "Depth"])
    second.append(["N2", 200])
    workbook.save(data / "related.xlsx")
    database = tmp_path / "related.db"
    import_directory(data, database)

    records = query_fields(database, text="N2", related_text="Top CD")
    assert {record["sheet_name"] for record in records} == {"CD Results"}
    assert {record["normalized_field_name"] for record in records} >= {"gas_name", "top_cd"}


def test_inline_review_updates_only_normalized_data_and_keeps_audit(tmp_path):
    from openpyxl import Workbook

    data = tmp_path / "data"
    data.mkdir()
    workbook = Workbook()
    workbook.active.append(["Sample", "Gas", "Response"])
    workbook.active.append(["S1", "N2", 10])
    workbook.save(data / "review.xlsx")
    database = tmp_path / "review.db"
    import_directory(data, database)
    target = next(
        record
        for record in query_fields(database, text="N2")
        if record["normalized_field_name"] == "response"
    )
    summary = apply_inline_edits(
        database,
        [
            {
                "field_id": target["id"],
                "expected_name": target["normalized_field_name"],
                "expected_value": target["normalized_value"],
                "expected_unit": target["normalized_unit"] or "",
                "normalized_name": "response_score",
                "normalized_value": "11",
                "normalized_unit": "score",
                "reviewer_note": "confirmed in app",
            }
        ],
        "tester",
    )
    assert summary["updated"] == 1
    with connect_database(database, readonly=True) as connection:
        field = connection.execute(
            "SELECT raw_field_name,raw_value,normalized_field_name,normalized_value,"
            "normalized_unit FROM extracted_fields WHERE id=?",
            (target["id"],),
        ).fetchone()
        history = connection.execute(
            "SELECT reviewer,action,reviewer_note FROM field_edit_history WHERE field_id=?",
            (target["id"],),
        ).fetchone()
    assert field == ("Response", "10", "response_score", "11", "score")
    assert history == ("tester", "inline_update", "confirmed in app")


def test_streamlit_search_groups_sheet_and_uses_database_snapshot(tmp_path):
    from openpyxl import Workbook
    from streamlit.testing.v1 import AppTest

    data = tmp_path / "data"
    data.mkdir()
    workbook = Workbook()
    workbook.active.title = "Research Results"
    workbook.active.append(["Sample", "Gas", "Top CD"])
    workbook.active.append(["S1", "N2", 100])
    path = data / "app.xlsx"
    workbook.save(path)
    database = tmp_path / "app.db"
    import_directory(data, database)
    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"

    app = AppTest.from_file(str(app_path), default_timeout=15).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    next(item for item in app.text_input if item.label == "想找什麼？").set_value("N2").run()
    assert not app.exception
    assert any(item.value == "同分頁資料庫快照" for item in app.subheader)
    assert any("找到 1 個相關工作表" in item.value for item in app.success)

    workbook = load_workbook(path)
    workbook["Research Results"]["C2"] = 999
    workbook.save(path)
    app.run()
    assert not app.exception
    assert any("原始 Excel 已在匯入後變更" in item.value for item in app.warning)


def test_standardized_five_sheet_adapter_preserves_domain_grain(tmp_path):
    data = tmp_path / "data"
    generate_samples(data)
    result = inspect_directory(data)

    runs = result["standardized_runs"]
    assert len(runs) == 9
    assert {item["recipe_code"] for item in runs} == {
        "FAKE-RCP-A",
        "FAKE-RCP-B",
        "FAKE-RCP-C",
    }
    assert all(item["tool_version"] == "Gen-1" for item in runs)
    assert len(result["standardized_recipe_steps"]) == 27
    assert len(result["standardized_measurements"]) == 36
    assert len(result["standardized_log_values"]) == 54
    assert all(
        item["raw_value"] is not None
        for item in result["standardized_recipe_parameters"]
    )
    assert all(
        item["raw_value"] is not None for item in result["standardized_measurements"]
    )
    pressure = next(
        item
        for item in result["standardized_recipe_parameters"]
        if item["raw_parameter_name"] == "pressure (mTorr)"
    )
    assert pressure["normalized_parameter_name"] == "chamber_pressure"
    assert pressure["source_cell"] == "B3"
    measurement = result["standardized_measurements"][0]
    assert measurement["normalized_metric_name"] == "wdc_bottom_cd"
    assert measurement["source_sheet"] == "data"
    assert measurement["source_cell"].startswith("B")
    assert all(item["generated"] is False for item in result["standardized_links"])


def test_same_machine_recipe_comparison_uses_independent_runs(tmp_path):
    data = tmp_path / "data"
    generate_samples(data)
    database = tmp_path / "standardized.db"
    import_result(inspect_directory(data), database, data)

    machine = available_machines(database)[0]
    recipes = available_recipes(database, machine)
    metric = available_metrics(database, machine)[0]["metric"]
    package = compare_recipes(database, machine, recipes, metric)

    assert package["evidence_level"] == "探索性"
    assert {item["independent_run_count"] for item in package["summary"]} == {3}
    assert {item["raw_point_count"] for item in package["summary"]} == {12}
    assert package["summary"][0]["run_median"] == 52.05
    target = next(
        item
        for item in package["parameter_differences"]
        if item["step_name"] == "fictional main"
        and item["parameter"] == "chamber_pressure"
    )
    assert target["raw_delta"] == 30.0
    assert target["operating_range_shift"] == 0.3
    assert target["ranking_eligible"] is True
    assert package["candidate_relations"]
    assert all("不代表因果" in note or "run" in note for note in package["notes"])

    long_rows = analysis_ready_long(database, machine, recipes, metric)
    wide_rows = analysis_ready_wide(database, machine, recipes, metric)
    assert len(long_rows) == 36
    assert len(wide_rows) == 9
    assert all(row["source_cell"] for row in long_rows)
    assert all(f"outcome__{metric}__run_median" in row for row in wide_rows)


def test_capability_range_parser_rejects_multi_range_notes():
    from etch_data_tool.standardized import _range

    assert _range("0-100 mTorr") == (0.0, 100.0, "mTorr")
    assert _range("0-100 W (normal 20-80)") == (None, None, None)


def test_capability_range_is_not_applied_across_incompatible_units(tmp_path):
    data = tmp_path / "data"
    data.mkdir()
    first = _standardized_recipe_sample(data, 1, "FAKE-RCP-A", 20, 40, 52)
    second = _standardized_recipe_sample(data, 2, "FAKE-RCP-B", 35, 65, 58)
    for path in (first, second):
        workbook = load_workbook(path)
        workbook["tool RCP"]["B2"] = "pressure (Pa)"
        workbook.save(path)
    result = inspect_directory(data)
    assert not any(
        issue["type"] == "standardized_parameter_out_of_range"
        for issue in result["issues"]
    )
    database = tmp_path / "unit_mismatch.db"
    import_result(result, database, data)
    machine = available_machines(database)[0]
    recipes = available_recipes(database, machine)
    metric = available_metrics(database, machine)[0]["metric"]
    package = compare_recipes(database, machine, recipes, metric)
    target = next(
        item
        for item in package["parameter_differences"]
        if item["step_name"] == "fictional main"
        and item["parameter"] == "chamber_pressure"
    )
    assert target["unit"] == "Pa"
    assert target["operating_range_shift"] is None
    assert target["ranking_eligible"] is False


def test_standardized_numeric_text_error_is_imported_with_warning(tmp_path):
    data = tmp_path / "data"
    generate_samples(data)
    path = data / "standardized_run_01.xlsx"
    workbook = load_workbook(path)
    workbook["tool RCP"]["B4"] = "operator-note"
    workbook.save(path)

    result = inspect_directory(data)
    field = next(
        item
        for item in result["standardized_recipe_parameters"]
        if item["relative_path"] == "standardized_run_01.xlsx"
        and item["source_cell"] == "B4"
    )
    assert field["raw_value"] == "operator-note"
    assert field["numeric_value"] is None
    assert any(
        issue["type"] == "standardized_type_mismatch"
        and issue.get("cell_coordinate") == "B4"
        for issue in result["issues"]
    )
    database = tmp_path / "text_value.db"
    import_result(result, database, data)
    with connect_database(database, readonly=True) as connection:
        stored = connection.execute(
            "SELECT raw_value,numeric_value FROM standardized_recipe_parameters "
            "WHERE source_cell='B4' AND raw_value='operator-note'"
        ).fetchone()
    assert stored == ("operator-note", None)


def test_standardized_multiple_main_rows_fail_closed(tmp_path):
    data = tmp_path / "data"
    generate_samples(data)
    path = data / "standardized_run_01.xlsx"
    workbook = load_workbook(path)
    main = workbook["main"]
    main.append(list(main.iter_rows(min_row=2, max_row=2, values_only=True))[0])
    workbook.save(path)

    result = inspect_directory(data)
    records = [
        item
        for item in result["standardized_runs"]
        if item["relative_path"] == "standardized_run_01.xlsx"
    ]
    assert len(records) == 2
    assert not any(
        item["relative_path"] == "standardized_run_01.xlsx"
        for item in result["standardized_recipe_parameters"]
    )
    assert any(
        item["relative_path"] == "standardized_run_01.xlsx"
        for item in result["fields"]
    )
    assert any(
        issue["type"] == "standardized_ambiguous_detail_assignment"
        and issue["file"] == "standardized_run_01.xlsx"
        for issue in result["issues"]
    )
    assert any(
        issue["type"] == "standardized_duplicate_external_run_id"
        for issue in result["issues"]
    )
    database = tmp_path / "duplicate_run.db"
    report = import_result(result, database, data)
    assert report["standardized_runs"] == 10


def test_streamlit_standardized_search_uses_three_step_navigation(tmp_path):
    from streamlit.testing.v1 import AppTest

    data = tmp_path / "data"
    data.mkdir()
    _standardized_recipe_sample(data, 1, "FAKE-RCP-A", 20, 40, 52)
    _standardized_recipe_sample(data, 2, "FAKE-RCP-B", 35, 65, 58)
    database = tmp_path / "recipe_app.db"
    import_directory(data, database)
    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"

    app = AppTest.from_file(str(app_path), default_timeout=30).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    assert not app.exception
    assert app.sidebar.radio[0].options == ["搜尋實驗", "選取與匯出", "匯入資料"]
    assert any(item.value == "搜尋實驗" for item in app.header)
    search_input = next(
        item for item in app.text_input if item.label == "搜尋 Recipe code 或 main 資訊"
    )
    search_input.set_value("FAKE-RCP-A")
    next(item for item in app.button if item.label == "搜尋").click().run()
    assert not app.exception
    assert any(item.value == "Main 實驗目錄" for item in app.subheader)
    assert any(item.value == "同一份 Excel 的其他分頁" for item in app.subheader)
    detail_radios = [item for item in app.radio if item.label == "查看資料頁面"]
    assert len(detail_radios) == 1
    assert detail_radios[0].options == ["機台規格", "Recipe", "Log", "Data / TEM"]


def test_streamlit_xy_selection_page_loads_only_numeric_x_y_choices(tmp_path):
    from streamlit.testing.v1 import AppTest

    data = tmp_path / "data"
    data.mkdir()
    _standardized_recipe_sample(data, 1, "FAKE-RCP-A", 20, 40, 52)
    database = tmp_path / "xy_app.db"
    import_directory(data, database)
    run_id = int(search_standardized_runs(database, "SYN-RUN-01")[0]["_run_id"])
    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"

    app = AppTest.from_file(str(app_path), default_timeout=30).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    app.session_state["selection_database"] = (
        f"{database.resolve()}|{database.stat().st_ctime_ns}"
    )
    app.session_state["selected_standardized_runs"] = [run_id]
    app.sidebar.radio[0].set_value("選取與匯出").run()

    assert not app.exception
    assert any(item.value == "選取與匯出" for item in app.header)
    assert [item.label for item in app.multiselect] == [
        "X：Recipe 輸入參數",
        "Y：TEM／量測結果",
    ]
    assert all(item.options for item in app.multiselect)


def test_streamlit_hides_database_management_pages_from_primary_navigation(tmp_path):
    from openpyxl import Workbook
    from streamlit.testing.v1 import AppTest

    data = tmp_path / "data"
    data.mkdir()
    workbook = Workbook()
    workbook.active.append(["Sample", "Gas", "Response"])
    workbook.active.append(["S1", "N2", 10])
    workbook.save(data / "review_app.xlsx")
    database = tmp_path / "review_app.db"
    import_directory(data, database)
    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"

    app = AppTest.from_file(str(app_path), default_timeout=15).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    assert not app.exception
    assert app.sidebar.radio[0].options == ["搜尋實驗", "選取與匯出", "匯入資料"]
    for hidden in ("變數關係", "Recipe 比較", "確認與修正", "系統資訊"):
        assert hidden not in app.sidebar.radio[0].options
