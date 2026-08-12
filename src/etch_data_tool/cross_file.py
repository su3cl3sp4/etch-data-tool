from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any
import json
import re
import sqlite3
import unicodedata


CODE_LABELS = {
    "rcp",
    "rcpcode",
    "recipe",
    "recipecode",
    "recipeid",
    "recipename",
    "配方",
    "配方代碼",
    "配方編號",
}
CODE_SEPARATORS = re.compile(r"[,;|\n\r、，；]+")
HYPHENS = str.maketrans(
    {
        "\u2010": "-",
        "\u2011": "-",
        "\u2012": "-",
        "\u2013": "-",
        "\u2014": "-",
        "\u2015": "-",
        "\u2212": "-",
        "\ufe58": "-",
        "\ufe63": "-",
        "\uff0d": "-",
    }
)
RECIPE_SIGNALS = (
    "step",
    "步驟",
    "pressure",
    "press (",
    "power",
    "gas flow",
    "sccm",
    "mtorr",
    "recipe parameter",
    "process time",
)
DATA_SIGNALS = (
    "tem",
    "sem",
    "measurement",
    "critical dimension",
    "top cd",
    "bottom cd",
    "width",
    "depth",
    "sample",
    "site",
    "image no",
    "量測",
)
INTEGRATED_SHEETS = {"main", "tool model", "tool rcp", "data"}


def normalize_recipe_code(value: Any) -> str:
    """Return a conservative comparison key without erasing meaningful separators.

    Only Unicode width, case, whitespace and visually equivalent hyphens are
    normalized.  Characters such as ``/``, ``_`` and ``.`` are deliberately
    retained so codes like ``A-1`` and ``A1`` never become an automatic match.
    """
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value)).translate(HYPHENS)
    text = text.replace("\u200b", "").replace("\ufeff", "")
    return re.sub(r"\s+", "", text.strip()).casefold()


def split_recipe_codes(value: Any) -> list[str]:
    """Split an explicit multi-code cell while preserving code punctuation.

    Commas, semicolons, pipes and line breaks are accepted separators.  A slash
    is not split because it can be part of a real Recipe code.  Results retain
    readable spelling and are de-duplicated by :func:`normalize_recipe_code`.
    """
    if value is None:
        return []
    if isinstance(value, (list, tuple, set)):
        candidates = [item for part in value for item in split_recipe_codes(part)]
    else:
        normalized_text = unicodedata.normalize("NFKC", str(value)).strip()
        candidates = CODE_SEPARATORS.split(normalized_text)
    result: list[str] = []
    seen: set[str] = set()
    for candidate in candidates:
        text = str(candidate).strip().strip("'\"")
        key = normalize_recipe_code(text)
        if not key or key in {"none", "null", "nan", "n/a"} or key in seen:
            continue
        seen.add(key)
        result.append(text)
    return result


def _label_key(value: Any) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", text)


def _column_name(number: int) -> str:
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _coordinate(start_row: int, start_column: int, row: int, column: int) -> str:
    return f"{_column_name(start_column + column)}{start_row + row}"


def _matrix(value: Any) -> list[list[Any]]:
    try:
        parsed = json.loads(str(value or "[]"))
    except (TypeError, ValueError, json.JSONDecodeError):
        return []
    if isinstance(parsed, dict):
        parsed = parsed.get("matrix", [])
    if not isinstance(parsed, list):
        return []
    return [row if isinstance(row, list) else [row] for row in parsed]


def _explicit_codes(
    matrix: list[list[Any]], start_row: int, start_column: int
) -> list[tuple[str, str]]:
    """Find explicit label/value Recipe codes and their original coordinates."""
    found: list[tuple[str, str]] = []
    for row_index, row in enumerate(matrix):
        nonempty = sum(value not in (None, "") for value in row)
        for column_index, value in enumerate(row):
            text = str(value or "").strip()
            label = _label_key(text.rstrip(":"))
            if label not in CODE_LABELS:
                inline = re.fullmatch(
                    r"\s*(?:rcp|recipe)(?:\s*(?:code|id|name))?\s*[:=]　?\s*(.+?)\s*",
                    text,
                    re.IGNORECASE,
                )
                if inline:
                    for code in split_recipe_codes(inline.group(1)):
                        found.append(
                            (
                                code,
                                _coordinate(start_row, start_column, row_index, column_index),
                            )
                        )
                continue

            choices: list[tuple[Any, int, int]] = []
            # A two-cell or explicit ``Recipe: value`` row is a key/value record.
            adjacent = row[column_index + 1] if column_index + 1 < len(row) else None
            adjacent_key = _label_key(adjacent)
            adjacent_looks_like_code = bool(
                adjacent not in (None, "")
                and (
                    nonempty <= 2
                    or re.search(r"[-_./\d]", str(adjacent))
                    or adjacent_key.startswith(("rcp", "recipe"))
                )
            )
            if adjacent_looks_like_code and adjacent_key not in CODE_LABELS:
                choices.append((row[column_index + 1], row_index, column_index + 1))
            # A label within a header row commonly has its value immediately below.
            elif row_index + 1 < len(matrix) and column_index < len(matrix[row_index + 1]):
                choices.append((matrix[row_index + 1][column_index], row_index + 1, column_index))
            for candidate, value_row, value_column in choices:
                if candidate in (None, "") or _label_key(candidate) in CODE_LABELS:
                    continue
                for code in split_recipe_codes(candidate):
                    found.append(
                        (
                            code,
                            _coordinate(start_row, start_column, value_row, value_column),
                        )
                    )
    unique: dict[tuple[str, str], tuple[str, str]] = {}
    for raw_code, cell in found:
        unique[(normalize_recipe_code(raw_code), cell)] = (raw_code, cell)
    return list(unique.values())


def _artifact_type(predicted_type: Any, sheet_name: str, matrix: list[list[Any]]) -> str:
    predicted = str(predicted_type or "").strip().casefold()
    if predicted in {"recipe", "recipe_step"}:
        return "recipe"
    if predicted in {"measurement", "before_after_comparison"}:
        return "data"
    text = " ".join(
        str(value).casefold()
        for row in matrix
        for value in row
        if value not in (None, "")
    )
    text = f"{sheet_name.casefold()} {text}"
    recipe_score = sum(signal in text for signal in RECIPE_SIGNALS)
    data_score = sum(signal in text for signal in DATA_SIGNALS)
    if recipe_score >= 2 and data_score >= 2:
        return "mixed"
    if recipe_score >= 2:
        return "recipe"
    if data_score >= 2:
        return "data"
    return "unknown"


def _relation_type(artifact_type: str) -> str:
    return {
        "recipe": "recipe_definition",
        "data": "data_result",
    }.get(artifact_type, "supporting")


def _current_versions(
    connection: sqlite3.Connection, import_run_id: int
) -> list[sqlite3.Row]:
    connection.row_factory = sqlite3.Row
    return list(
        connection.execute(
            "SELECT irf.workbook_version_id,sf.file_name,sf.relative_path "
            "FROM import_run_files irf "
            "JOIN source_files sf ON sf.id=irf.source_file_id "
            "WHERE irf.import_run_id=? AND irf.workbook_version_id IS NOT NULL "
            "AND irf.scan_status NOT IN ('duplicate_content_conflict','failed')",
            (import_run_id,),
        )
    )


def _run_code_map(
    connection: sqlite3.Connection,
    version_ids: list[int],
) -> dict[str, list[dict[str, Any]]]:
    if not version_ids:
        return {}
    placeholders = ",".join("?" for _ in version_ids)
    grouped: defaultdict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in connection.execute(
        f"SELECT id,recipe_code,recipe_code_key,tool_brand,tool_model,tool_version,"
        f"tool_id,chamber FROM standardized_runs "
        f"WHERE workbook_version_id IN ({placeholders})",
        version_ids,
    ):
        (
            run_id,
            raw_code,
            stored_key,
            tool_brand,
            tool_model,
            tool_version,
            tool_id,
            chamber,
        ) = row
        codes = split_recipe_codes(raw_code)
        keys = [normalize_recipe_code(code) for code in codes]
        if not keys and stored_key:
            keys = [str(stored_key)]
        for key in dict.fromkeys(key for key in keys if key):
            grouped[key].append(
                {
                    "id": int(run_id),
                    "machine_signature": tuple(
                        normalize_recipe_code(value)
                        for value in (
                            tool_brand,
                            tool_model,
                            tool_version,
                            tool_id,
                            chamber,
                        )
                    ),
                }
            )
    return dict(grouped)


def _insert_artifacts(
    connection: sqlite3.Connection,
    current: list[sqlite3.Row],
    run_codes: dict[str, list[dict[str, Any]]],
) -> list[dict[str, Any]]:
    version_ids = [int(row["workbook_version_id"]) for row in current]
    if not version_ids:
        return []
    placeholders = ",".join("?" for _ in version_ids)
    # Existing five-sheet workbooks keep using their established specialized tables.
    sheet_sets: defaultdict[int, set[str]] = defaultdict(set)
    for version_id, sheet_name in connection.execute(
        f"SELECT workbook_version_id,sheet_name FROM sheets "
        f"WHERE workbook_version_id IN ({placeholders})",
        version_ids,
    ):
        sheet_sets[int(version_id)].add(str(sheet_name).strip().casefold())
    integrated = {
        version_id
        for version_id, names in sheet_sets.items()
        if INTEGRATED_SHEETS <= names
    }
    main_sheets: defaultdict[int, set[str]] = defaultdict(set)
    for version_id, source_sheet in connection.execute(
        f"SELECT workbook_version_id,source_sheet FROM standardized_runs "
        f"WHERE workbook_version_id IN ({placeholders})",
        version_ids,
    ):
        main_sheets[int(version_id)].add(str(source_sheet or "main").strip().casefold())

    file_by_version = {
        int(row["workbook_version_id"]): (str(row["file_name"]), str(row["relative_path"]))
        for row in current
    }
    blocks = connection.execute(
        f"SELECT db.id,db.start_row,db.start_column,db.predicted_type,db.data_json,"
        f"sh.workbook_version_id,sh.sheet_name "
        f"FROM detected_blocks db JOIN sheets sh ON sh.id=db.sheet_id "
        f"WHERE sh.workbook_version_id IN ({placeholders}) ORDER BY db.id",
        version_ids,
    ).fetchall()
    output: list[dict[str, Any]] = []
    for block_id, start_row, start_column, predicted, data_json, version_id, sheet_name in blocks:
        version_id = int(version_id)
        if version_id in integrated:
            continue
        if str(sheet_name).strip().casefold() in main_sheets.get(version_id, set()):
            continue
        matrix = _matrix(data_json)
        if not matrix:
            continue
        file_name, relative_path = file_by_version[version_id]
        filename_code = Path(file_name).stem.strip()
        filename_key = normalize_recipe_code(filename_code)
        explicit = _explicit_codes(matrix, int(start_row), int(start_column))
        explicit_by_key: defaultdict[str, list[tuple[str, str]]] = defaultdict(list)
        for raw_code, cell in explicit:
            explicit_by_key[normalize_recipe_code(raw_code)].append((raw_code, cell))
        artifact_type = _artifact_type(predicted, str(sheet_name), matrix)

        status = "unmatched"
        source_cell = _coordinate(int(start_row), int(start_column), 0, 0)
        raw_code = filename_code
        code_key = filename_key
        code_source = "filename"
        confidence = 0.9
        if len(explicit_by_key) == 1:
            code_key, occurrences = next(iter(explicit_by_key.items()))
            raw_code, source_cell = occurrences[0]
            code_source = "cell"
            confidence = 0.96
            if filename_key:
                if filename_key == code_key:
                    code_source = "filename_and_cell"
                    confidence = 0.99
                else:
                    status = "conflict"
                    code_source = "filename_cell_conflict"
        elif len(explicit_by_key) > 1:
            raw_code = " / ".join(
                occurrences[0][0] for occurrences in explicit_by_key.values()
            )
            code_key = ""
            code_source = "multiple_cells_conflict"
            confidence = 0.0
            status = "conflict"

        # Even an unknown one-sheet layout remains addressable by its filename
        # code.  Its role stays unknown and therefore cannot silently enter X/Y.
        metadata = {
            "relative_path": relative_path,
            "filename_code": filename_code,
            "filename_code_key": filename_key,
            "explicit_codes": [
                {"raw": raw, "key": normalize_recipe_code(raw), "cell": cell}
                for raw, cell in explicit
            ],
            "predicted_type": predicted,
            "block_start_row": int(start_row),
            "block_start_column": int(start_column),
        }
        artifact_id = connection.execute(
            "INSERT INTO recipe_artifacts(workbook_version_id,block_id,artifact_type,"
            "raw_recipe_code,recipe_code_key,code_source,source_sheet,source_cell,confidence,"
            "review_status,metadata_json) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
            (
                version_id,
                int(block_id),
                artifact_type,
                raw_code or None,
                code_key or None,
                code_source,
                str(sheet_name),
                source_cell,
                confidence,
                status,
                json.dumps(metadata, ensure_ascii=False, default=str),
            ),
        ).lastrowid
        assert artifact_id is not None
        output.append(
            {
                "id": int(artifact_id),
                "workbook_version_id": version_id,
                "source_sheet": str(sheet_name),
                "artifact_type": artifact_type,
                "recipe_code_key": code_key,
                "candidate_code_keys": sorted(
                    {
                        key
                        for key in [filename_key, *explicit_by_key]
                        if key
                    }
                ),
                "confidence": confidence,
                "review_status": status,
                "relative_path": relative_path,
            }
        )
    return output


def _link_artifacts(
    connection: sqlite3.Connection,
    import_run_id: int,
    artifacts: list[dict[str, Any]],
    run_codes: dict[str, list[dict[str, Any]]],
) -> None:
    grouped: defaultdict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for artifact in artifacts:
        keys = artifact.get("candidate_code_keys") or [artifact.get("recipe_code_key")]
        for raw_key in keys:
            key = str(raw_key or "")
            if not key:
                continue
            grouped[(key, _relation_type(str(artifact["artifact_type"])))].append(artifact)

    for (code_key, relation_type), candidates in grouped.items():
        run_records = run_codes.get(code_key, [])
        runs = list(dict.fromkeys(int(item["id"]) for item in run_records))
        if not runs:
            continue
        # Several blocks on one worksheet are sections of the same human-facing
        # page, not competing source files.  Ambiguity starts only when the same
        # code and role appear on more than one current workbook/worksheet.
        source_pages = {
            (int(item["workbook_version_id"]), str(item["source_sheet"]))
            for item in candidates
        }
        duplicate_artifacts = len(source_pages) != 1
        machine_signatures = {
            tuple(item["machine_signature"])
            for item in run_records
        }
        shared_machine_context = bool(
            len(machine_signatures) == 1
            and next(iter(machine_signatures), ())
            and any(next(iter(machine_signatures)))
        )
        ambiguous_recipe_runs = bool(
            relation_type == "recipe_definition"
            and len(runs) > 1
            and not shared_machine_context
        )
        ambiguous_data_runs = relation_type != "recipe_definition" and len(runs) != 1
        for artifact in candidates:
            artifact_conflict = artifact["review_status"] == "conflict"
            unknown_role = artifact["artifact_type"] == "unknown"
            confirmed = not (
                duplicate_artifacts
                or ambiguous_recipe_runs
                or ambiguous_data_runs
                or artifact_conflict
                or unknown_role
            )
            review_status = "confirmed" if confirmed else "conflict"
            reason_parts = ["exact conservative Recipe-code match"]
            if duplicate_artifacts:
                reason_parts.append("multiple current source pages share this code and role")
            if ambiguous_data_runs:
                reason_parts.append("result/supporting artifact matches multiple Main runs")
            if ambiguous_recipe_runs:
                reason_parts.append(
                    "recipe artifact matches Main runs with different or missing machine context"
                )
            if artifact_conflict:
                reason_parts.append("artifact filename and in-cell codes conflict")
            if unknown_role:
                reason_parts.append("source layout role is unknown")
            reason = "; ".join(reason_parts)
            for run_id in runs:
                connection.execute(
                    "INSERT INTO run_artifact_links(run_id,artifact_id,relation_type,match_method,"
                    "confidence,review_status,match_reason,created_import_run_id) "
                    "VALUES(?,?,?,?,?,?,?,?)",
                    (
                        int(run_id),
                        int(artifact["id"]),
                        relation_type,
                        "recipe_code_exact",
                        float(artifact["confidence"]) if confirmed else 0.0,
                        review_status,
                        reason,
                        import_run_id,
                    ),
                )
            if confirmed:
                connection.execute(
                    "UPDATE recipe_artifacts SET review_status='matched' WHERE id=?",
                    (int(artifact["id"]),),
                )


def refresh_cross_file_directory(
    connection: sqlite3.Connection, import_run_id: int
) -> dict[str, int]:
    """Rebuild exact-code artifact relationships for one atomic directory snapshot.

    The caller must provide an open writable transaction after all files in the
    scan have been recorded in ``import_run_files``.  Only files present in that
    snapshot participate, so deleting or renaming a detail file cannot silently
    leave a current relationship pointing to an older workbook.
    """
    current = _current_versions(connection, int(import_run_id))
    connection.execute(
        "INSERT OR IGNORE INTO run_artifact_link_history("
        "original_link_id,run_id,artifact_id,relation_type,match_method,confidence,"
        "review_status,match_reason,created_import_run_id,archived_import_run_id,archived_at) "
        "SELECT id,run_id,artifact_id,relation_type,match_method,confidence,review_status,"
        "match_reason,created_import_run_id,?,CURRENT_TIMESTAMP FROM run_artifact_links",
        (int(import_run_id),),
    )
    version_ids = [int(row["workbook_version_id"]) for row in current]
    if version_ids:
        placeholders = ",".join("?" for _ in version_ids)
        current_artifacts = [
            int(row[0])
            for row in connection.execute(
                f"SELECT id FROM recipe_artifacts WHERE workbook_version_id IN ({placeholders})",
                version_ids,
            )
        ]
        if current_artifacts:
            artifact_placeholders = ",".join("?" for _ in current_artifacts)
            connection.execute(
                f"DELETE FROM run_artifact_links WHERE artifact_id IN ({artifact_placeholders})",
                current_artifacts,
            )
        connection.execute(
            f"DELETE FROM recipe_artifacts WHERE workbook_version_id IN ({placeholders})",
            version_ids,
        )
    # Links are a materialized view of the most recent complete scan, not a
    # historical claim.  Artifact/version rows remain available for audit.
    connection.execute("DELETE FROM run_artifact_links")
    run_codes = _run_code_map(connection, version_ids)
    artifacts = _insert_artifacts(connection, current, run_codes)
    _link_artifacts(connection, int(import_run_id), artifacts, run_codes)

    link_pages: defaultdict[str, set[tuple[int, int, str]]] = defaultdict(set)
    for status, run_id, version_id, source_sheet in connection.execute(
        "SELECT ral.review_status,ral.run_id,ra.workbook_version_id,ra.source_sheet "
        "FROM run_artifact_links ral JOIN recipe_artifacts ra ON ra.id=ral.artifact_id "
        "WHERE ral.created_import_run_id=?",
        (int(import_run_id),),
    ):
        link_pages[str(status)].add(
            (int(run_id), int(version_id), str(source_sheet))
        )
    # Status values may have changed from unmatched to matched during linking.
    current_statuses: defaultdict[str, set[tuple[int, str]]] = defaultdict(set)
    for status, version_id, source_sheet in connection.execute(
        "SELECT review_status,workbook_version_id,source_sheet FROM recipe_artifacts "
        "WHERE workbook_version_id IN ("
        "SELECT workbook_version_id FROM import_run_files "
        "WHERE import_run_id=? AND workbook_version_id IS NOT NULL"
        ")",
        (int(import_run_id),),
    ):
        current_statuses[str(status)].add((int(version_id), str(source_sheet)))
    return {
        "artifacts": len(artifacts),
        "source_pages": len(
            {
                (int(item["workbook_version_id"]), str(item["source_sheet"]))
                for item in artifacts
            }
        ),
        "confirmed_links": len(link_pages.get("confirmed", set())),
        "review_links": len(link_pages.get("conflict", set())),
        "matched_artifacts": len(current_statuses.get("matched", set())),
        "unmatched_artifacts": len(current_statuses.get("unmatched", set())),
        "conflict_artifacts": len(current_statuses.get("conflict", set())),
    }
