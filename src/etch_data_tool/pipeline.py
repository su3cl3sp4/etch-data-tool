from __future__ import annotations
from dataclasses import asdict
from pathlib import Path
from typing import Any
from .blocks import detect_blocks
from .config import load_yaml
from .extract import extract_fields
from .reader import file_hash, profile_sheet, read_workbook

def classify_process(file_name: str, sheet_name: str, text: str, config_dir: Path | None=None) -> dict[str, Any]:
    classes=load_yaml("process_keywords.yaml",config_dir).get("process_classes",{})
    haystack=f"{file_name} {sheet_name} {text}".lower(); matched={}
    for name,keywords in classes.items():
        hits=[word for word in keywords if word.lower() in haystack]
        if hits: matched[name]=hits
    if len(matched)!=1: return {"process_class":"Unknown","confidence":.25,"matched_keywords":sum(matched.values(),[]),"requires_review":True}
    name=next(iter(matched)); return {"process_class":name,"confidence":.85,"matched_keywords":matched[name],"requires_review":False}

def inspect_directory(input_dir: Path, config_dir: Path | None=None) -> dict[str, Any]:
    result: dict[str, Any]={"files":[],"sheets":[],"blocks":[],"fields":[],"images":[],"issues":[],"classifications":[]}
    for path in sorted(input_dir.rglob("*.xlsx")):
        digest=file_hash(path); sheets,issues=read_workbook(path)
        result["files"].append({"file_name":path.name,"relative_path":str(path.relative_to(input_dir)),"sha256":digest,"size":path.stat().st_size,"status":"failed" if issues else "success"})
        result["issues"].extend(issues)
        for sheet in sheets:
            profile=profile_sheet(path.name,sheet)
            blocks=detect_blocks(path.name,sheet["name"],sheet["matrix"],sheet["images"],config_dir)
            profile.likely_block_count=len(blocks); result["sheets"].append(asdict(profile))
            result["blocks"].extend(asdict(b) for b in blocks)
            for block in blocks: result["fields"].extend(asdict(f) for f in extract_fields(block,config_dir))
            result["images"].extend({"file_name":path.name,"sheet_name":sheet["name"],**asdict(img)} for img in sheet["images"])
            text=" ".join(str(v) for row in sheet["matrix"] for v in row if v not in (None,""))
            result["classifications"].append({"file_name":path.name,"sheet_name":sheet["name"],**classify_process(path.name,sheet["name"],text,config_dir)})
    for path in sorted(input_dir.iterdir()):
        if path.is_file() and path.suffix.lower() in {".xlsx",".xlsm"} and not any(f["file_name"]==path.name for f in result["files"]):
            result["issues"].append({"type":"unsupported_or_unread","message":"file was not inspected","file":path.name})
    return result

