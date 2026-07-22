from __future__ import annotations

from dataclasses import asdict
from pathlib import Path
from typing import Any

from .blocks import detect_blocks
from .config import load_yaml
from .extract import extract_fields
from .reader import file_hash, profile_sheet, read_workbook


def classify_process(
    file_name: str, sheet_name: str, text: str, config_dir: Path | None = None
) -> dict[str, Any]:
    """Classify a sheet conservatively using configurable keywords."""
    classes = load_yaml("process_keywords.yaml", config_dir).get("process_classes", {})
    haystack = f"{file_name} {sheet_name} {text}".lower()
    matched: dict[str, list[str]] = {}
    for name, keywords in classes.items():
        hits = [word for word in keywords if word.lower() in haystack]
        if hits:
            matched[name] = hits
    if len(matched) != 1:
        return {
            "process_class": "Unknown",
            "confidence": 0.25,
            "matched_keywords": sum(matched.values(), []),
            "requires_review": True,
        }
    name = next(iter(matched))
    return {
        "process_class": name,
        "confidence": 0.85,
        "matched_keywords": matched[name],
        "requires_review": False,
    }


def _type_issues(fields: list[dict[str, Any]], config_dir: Path | None) -> list[dict[str, Any]]:
    """Flag expected-type mismatches without rejecting or changing raw values."""
    dictionary = load_yaml("field_dictionary.yaml", config_dir).get("fields", {})
    issues: list[dict[str, Any]] = []
    for field in fields:
        expected = dictionary.get(field["normalized_field_name"], {}).get("expected_type")
        if expected == "number" and field["data_type"] not in {"number", "missing"}:
            issues.append(
                {
                    "type": "type_mismatch",
                    "file": field["file_name"],
                    "sheet": field["sheet_name"],
                    "block_id": field["block_id"],
                    "cell_coordinate": field["cell_coordinate"],
                    "field_name": field["normalized_field_name"],
                    "expected_type": "number",
                    "actual_type": field["data_type"],
                    "message": "Expected a number but received text; raw value was retained unchanged.",
                    "severity": "warning",
                }
            )
    return issues


def inspect_directory(
    input_dir: Path,
    config_dir: Path | None = None,
    skip_hashes: set[str] | None = None,
) -> dict[str, Any]:
    """Inspect workbooks, optionally avoiding unchanged workbook parsing."""
    result: dict[str, Any] = {
        "files": [],
        "sheets": [],
        "blocks": [],
        "fields": [],
        "images": [],
        "issues": [],
        "classifications": [],
    }
    known = skip_hashes or set()
    for path in sorted(input_dir.rglob("*.xlsx")):
        digest = file_hash(path)
        file_record = {
            "file_name": path.name,
            "relative_path": str(path.relative_to(input_dir)),
            "sha256": digest,
            "size": path.stat().st_size,
            "status": "unchanged" if digest in known else "pending",
        }
        result["files"].append(file_record)
        if digest in known:
            continue
        sheets, issues = read_workbook(path)
        file_record["status"] = "failed" if issues else "success"
        result["issues"].extend(issues)
        for sheet in sheets:
            relative_path = str(path.relative_to(input_dir))
            profile = profile_sheet(path.name, sheet)
            blocks = detect_blocks(
                path.name,
                sheet["name"],
                sheet["matrix"],
                sheet["images"],
                config_dir,
                sheet["merged_ranges"],
            )
            profile.likely_block_count = len(blocks)
            profile_record = asdict(profile)
            profile_record["relative_path"] = relative_path
            result["sheets"].append(profile_record)
            block_records = []
            for block in blocks:
                block_record = asdict(block)
                block_record["relative_path"] = relative_path
                block_records.append(block_record)
            result["blocks"].extend(block_records)
            sheet_fields: list[dict[str, Any]] = []
            for block in blocks:
                for field in extract_fields(block, config_dir):
                    field_record = asdict(field)
                    field_record["relative_path"] = relative_path
                    sheet_fields.append(field_record)
            result["fields"].extend(sheet_fields)
            result["issues"].extend(_type_issues(sheet_fields, config_dir))
            result["images"].extend(
                {"file_name": path.name, "relative_path": relative_path,
                 "sheet_name": sheet["name"], **asdict(image)}
                for image in sheet["images"]
            )
            text = " ".join(
                str(value)
                for row in sheet["matrix"]
                for value in row
                if value not in (None, "")
            )
            result["classifications"].append(
                {
                    "file_name": path.name,
                    "relative_path": relative_path,
                    "sheet_name": sheet["name"],
                    **classify_process(path.name, sheet["name"], text, config_dir),
                }
            )
    return result
