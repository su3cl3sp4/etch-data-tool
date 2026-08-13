from __future__ import annotations

from dataclasses import asdict
from pathlib import Path
from typing import Any

from .blocks import detect_blocks
from .config import load_yaml
from .extract import extract_fields
from .models import Block
from .reader import file_hash, profile_sheet, read_workbook
from .cross_file import (
    normalize_recipe_code,
    recipe_code_from_filename,
    source_folder_role,
)
from .standardized import is_standardized_workbook, parse_standardized_workbook


STANDARDIZED_SECTIONS = (
    "standardized_runs",
    "standardized_links",
    "tool_model_capabilities",
    "standardized_recipe_steps",
    "standardized_recipe_parameters",
    "standardized_measurements",
    "standardized_log_signals",
    "standardized_log_values",
)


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
    skip_file_hashes: set[tuple[str, str]] | None = None,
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
        **{section: [] for section in STANDARDIZED_SECTIONS},
    }
    known = skip_hashes or set()
    known_files = skip_file_hashes or set()
    paths = sorted(
        {
            *input_dir.rglob("*.xlsx"),
            *input_dir.rglob("*.xlsm"),
        }
    )
    known_folder_codes: dict[str, str] = {}
    for path in paths:
        role = source_folder_role(str(path.relative_to(input_dir)), input_dir.name)
        if role not in {"recipe", "data"}:
            continue
        filename_code = recipe_code_from_filename(path.name, role)
        code_key = normalize_recipe_code(filename_code)
        if code_key:
            known_folder_codes.setdefault(code_key, filename_code)
    for path in paths:
        digest = file_hash(path)
        relative_path = str(path.relative_to(input_dir))
        folder_role = source_folder_role(relative_path, input_dir.name)
        unchanged = (relative_path, digest) in known_files or (
            not known_files and digest in known
        )
        file_record = {
            "file_name": path.name,
            "relative_path": relative_path,
            "folder_role": folder_role,
            "sha256": digest,
            "size": path.stat().st_size,
            "status": "unchanged" if unchanged else "pending",
        }
        result["files"].append(file_record)
        if unchanged:
            continue
        sheets, issues = read_workbook(path)
        file_record["status"] = "failed" if issues else "success"
        result["issues"].extend(issues)
        standardized = parse_standardized_workbook(
            path.name,
            relative_path,
            sheets,
            config_dir,
            folder_role=folder_role,
            known_recipe_codes=known_folder_codes,
        )
        for section in STANDARDIZED_SECTIONS:
            result[section].extend(standardized[section])
        result["issues"].extend(standardized["issues"])
        standardized_detected = (
            is_standardized_workbook(sheets)
            and bool(standardized["standardized_runs"])
            and not any(
                issue.get("type") == "standardized_ambiguous_detail_assignment"
                for issue in standardized["issues"]
            )
        )
        for sheet in sheets:
            profile = profile_sheet(path.name, sheet)
            role_snapshot_only = folder_role in {
                "main", "recipe", "data", "tool_model", "log"
            }
            if standardized_detected:
                matrix = sheet["matrix"]
                width = max((len(row) for row in matrix), default=0)
                blocks = (
                    [
                        Block(
                            f"{sheet['name']}-STANDARD",
                            path.name,
                            sheet["name"],
                            1,
                            len(matrix),
                            1,
                            width,
                            matrix,
                            (
                                "standardized_full_sheet_snapshot"
                            ),
                            (
                                f"standardized_{str(sheet['name']).lower().replace(' ', '_')}"
                            ),
                            0.99,
                            classification_reason="validated standardized workbook signature",
                            merged_ranges=sheet["merged_ranges"],
                        )
                    ]
                    if matrix and width
                    else []
                )
            elif role_snapshot_only:
                # Folder-role pages use one immutable worksheet value snapshot
                # as their raw layer.  Duplicating the full matrix as a block
                # and eagerly extracting every cell made large Recipe/Data
                # imports slower without improving code-based browsing.
                blocks = []
            else:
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
            profile_record["folder_role"] = folder_role
            # This immutable worksheet snapshot is the primary preservation
            # layer.  Detection and field extraction may fail without making
            # the page disappear from search or preview.
            profile_record["snapshot_matrix"] = sheet["matrix"]
            result["sheets"].append(profile_record)
            block_records = []
            for block in blocks:
                block_record = asdict(block)
                block_record["relative_path"] = relative_path
                block_records.append(block_record)
            result["blocks"].extend(block_records)
            sheet_fields: list[dict[str, Any]] = []
            if not standardized_detected:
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
            if not standardized_detected and not role_snapshot_only:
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
