from __future__ import annotations
from pathlib import Path
from typing import Any
import csv, json

SECTIONS={
    "workbook_summary":"files",
    "sheet_summary":"sheets",
    "block_summary":"blocks",
    "extracted_fields":"fields",
    "process_classification":"classifications",
    "image_metadata":"images",
    "data_quality":"issues",
    "standardized_runs":"standardized_runs",
    "standardized_links":"standardized_links",
    "tool_model_capabilities":"tool_model_capabilities",
    "standardized_recipe_steps":"standardized_recipe_steps",
    "standardized_recipe_parameters":"standardized_recipe_parameters",
    "standardized_measurements":"standardized_measurements",
    "standardized_log_signals":"standardized_log_signals",
    "standardized_log_values":"standardized_log_values",
}

def _csv(path: Path, records: list[dict[str,Any]]) -> None:
    if not records: path.write_text("",encoding="utf-8"); return
    keys=sorted({key for row in records for key in row if key not in {"matrix"}})
    with path.open("w",newline="",encoding="utf-8-sig") as stream:
        writer=csv.DictWriter(stream,fieldnames=keys); writer.writeheader()
        for row in records: writer.writerow({key:json.dumps(row.get(key),ensure_ascii=False,default=str) if isinstance(row.get(key),(list,dict)) else row.get(key) for key in keys})

def write_reports(result: dict[str,Any], output: Path, import_report: dict[str,Any]|None=None) -> list[Path]:
    output.mkdir(parents=True,exist_ok=True); made=[]
    for filename,key in SECTIONS.items():
        path=output/f"{filename}.csv"; _csv(path,result[key]); made.append(path)
    unknown=[b for b in result["blocks"] if b["predicted_type"]=="unknown"]
    low=[b for b in result["blocks"] if b["requires_review"]]
    for filename,records in (("unknown_fields",unknown),("low_confidence_results",low),("recipe_summary",[b for b in result["blocks"] if b["predicted_type"] in {"recipe","recipe_step"}]),("measurement_summary",[b for b in result["blocks"] if b["predicted_type"]=="measurement"])):
        path=output/f"{filename}.csv"; _csv(path,records); made.append(path)
    payload={**result,"import_report":import_report or {}}; json_path=output/"inspection.json"; json_path.write_text(json.dumps(payload,ensure_ascii=False,indent=2,default=str),encoding="utf-8"); made.append(json_path)
    md=output/"IMPORT_REPORT.md"; md.write_text("# Import Report\n\n"+"\n".join(f"- {k}: {v}" for k,v in (import_report or {}).items())+f"\n- validation issues: {len(result['issues'])}\n",encoding="utf-8"); made.append(md)
    return made

def export_tcad(result: dict[str,Any],output: Path) -> list[Path]:
    output.mkdir(parents=True,exist_ok=True); rows=[]
    for field in result["fields"]:
        rows.append({"category":"measurement_target" if any(x in field["normalized_field_name"] for x in ("cd","depth","angle","rate")) else "process_input","field":field["normalized_field_name"],"value":field["normalized_value"],"unit":field["normalized_unit"],"source":f"{field['file_name']}|{field['sheet_name']}|{field['block_id']}|{field['cell_coordinate']}","confidence":field["confidence_score"],"is_missing":field["data_type"]=="missing","is_estimated":False,"is_human_verified":field["review_status"]=="approved"})
    csv_path=output/"tcad_inputs.csv"; _csv(csv_path,rows)
    json_path=output/"tcad_inputs.json"; json_path.write_text(json.dumps({"disclaimer":"Generic preprocessing export; no TCAD vendor format assumed.","records":rows},ensure_ascii=False,indent=2,default=str),encoding="utf-8")
    return [csv_path,json_path]
