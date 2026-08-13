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
FOLDER_ROLE_ALIASES = {
    "main": "main",
    "mains": "main",
    "index": "main",
    "recipe": "recipe",
    "recipes": "recipe",
    "rcp": "recipe",
    "data": "data",
    "datas": "data",
    "result": "data",
    "results": "data",
    "log": "log",
    "logs": "log",
    "toolmodel": "tool_model",
    "toolmodels": "tool_model",
}
FILENAME_ROLE_SUFFIXES = {
    "recipe": ("recipe", "rcp"),
    "data": ("data", "result", "results"),
}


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


def loose_recipe_code_key(value: Any) -> str:
    """Return a forgiving search-only key; never use it to create links.

    Engineers often omit spaces or hyphens while searching.  Those marks are
    removed here solely for candidate discovery.  Exact Recipe/Data linking
    continues to use :func:`normalize_recipe_code`, where meaningful
    separators remain intact.
    """
    return re.sub(r"[\s\-_.]+", "", normalize_recipe_code(value))


def source_folder_role(relative_path: str, root_name: str | None = None) -> str:
    """Classify a source by its top-level folder, independent of Excel layout."""
    del root_name  # The selected common root is not itself a source role.
    portable = str(relative_path or "").replace("\\", "/").strip("/")
    parts = [part for part in portable.split("/") if part]
    # Only an explicit first-level child folder is a role signal.  A common
    # input root is often named simply ``data``; treating that root name as a
    # Data role would disable the existing generic parser for every direct
    # workbook.  The UI therefore asks users to select the common parent.
    candidates = parts[:1] if len(parts) > 1 else []
    for candidate in candidates:
        key = re.sub(
            r"[^a-z0-9\u4e00-\u9fff]+",
            "",
            unicodedata.normalize("NFKC", candidate).casefold(),
        )
        if key in FOLDER_ROLE_ALIASES:
            return FOLDER_ROLE_ALIASES[key]
        if key in {"主目錄", "主檔", "實驗目錄"}:
            return "main"
        if key in {"配方", "製程配方"}:
            return "recipe"
        if key in {"數據", "資料", "量測", "結果"}:
            return "data"
        if key in {"機台", "機台規格"}:
            return "tool_model"
        if key in {"紀錄", "記錄"}:
            return "log"
    return "unclassified"


def recipe_code_from_filename(file_name: str, folder_role: str) -> str:
    """Return the code-bearing part of a role-folder workbook filename.

    Some teams keep the role visible in filenames such as
    ``ABC123 recipe.xlsx`` or ``ABC123_data.xlsx``.  A trailing marker is
    removed only when it agrees with the explicit parent-folder role and is
    separated from the code by whitespace or punctuation.  This keeps a Data
    workbook named ``ABC123 recipe.xlsx`` unchanged instead of guessing that
    ``recipe`` is disposable there.
    """
    stem = unicodedata.normalize("NFKC", Path(str(file_name)).stem).translate(HYPHENS)
    stem = stem.strip()
    suffixes = FILENAME_ROLE_SUFFIXES.get(str(folder_role or "").casefold())
    if not stem or not suffixes:
        return stem
    marker = "|".join(re.escape(value) for value in suffixes)
    match = re.fullmatch(
        rf"(?P<code>.+?)[\s._-]+(?:{marker})",
        stem,
        flags=re.IGNORECASE,
    )
    if match is None:
        return stem
    code = match.group("code").rstrip(" ._-")
    return code if normalize_recipe_code(code) else stem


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


def find_recipe_code_cells(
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


# Backward-compatible private name used by the artifact importer.
_explicit_codes = find_recipe_code_cells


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
            "SELECT irf.workbook_version_id,sf.file_name,sf.relative_path,sf.folder_role "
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
        int(row["workbook_version_id"]): (
            str(row["file_name"]),
            str(row["relative_path"]),
            str(row["folder_role"] or "unclassified"),
        )
        for row in current
    }
    blocks = connection.execute(
        f"SELECT db.id,COALESCE(db.start_row,1),COALESCE(db.start_column,1),"
        f"db.predicted_type,COALESCE(db.data_json,sh.snapshot_json),"
        f"sh.workbook_version_id,sh.sheet_name "
        f"FROM sheets sh LEFT JOIN detected_blocks db ON db.sheet_id=sh.id "
        f"WHERE sh.workbook_version_id IN ({placeholders}) "
        f"ORDER BY sh.id,COALESCE(db.id,0)",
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
        file_name, relative_path, folder_role = file_by_version[version_id]
        if folder_role == "main":
            continue
        filename_stem = Path(file_name).stem.strip()
        filename_code = recipe_code_from_filename(file_name, folder_role)
        filename_key = normalize_recipe_code(filename_code)
        explicit = _explicit_codes(matrix, int(start_row), int(start_column))
        explicit_by_key: defaultdict[str, list[tuple[str, str]]] = defaultdict(list)
        for raw_code, cell in explicit:
            explicit_by_key[normalize_recipe_code(raw_code)].append((raw_code, cell))
        artifact_type = (
            folder_role
            if folder_role in {"recipe", "data", "log", "tool_model"}
            else _artifact_type(predicted, str(sheet_name), matrix)
        )

        status = "unmatched"
        source_cell = _coordinate(int(start_row), int(start_column), 0, 0)
        raw_code = filename_code
        code_key = filename_key
        code_source = "filename"
        confidence = 0.9
        filename_is_authoritative = folder_role in {"recipe", "data"}
        if filename_is_authoritative:
            # In the explicit Recipe/Data folders the agreed contract is one
            # code-named workbook per source page.  A page can legitimately
            # mention parent/child/previous codes in its cells, so those values
            # must never erase the filename lookup key.
            if len(explicit_by_key) == 1:
                explicit_key, occurrences = next(iter(explicit_by_key.items()))
                source_cell = occurrences[0][1]
                if explicit_key == filename_key:
                    code_source = "filename_and_cell"
                    confidence = 0.99
                else:
                    status = "conflict"
                    code_source = "filename_cell_conflict"
                    confidence = 0.7
            elif len(explicit_by_key) > 1:
                status = "conflict"
                code_source = "filename_multiple_cells_conflict"
                confidence = 0.6
        elif len(explicit_by_key) == 1:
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
            "folder_role": folder_role,
            "filename_stem": filename_stem,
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
            "raw_recipe_code,recipe_code_key,recipe_code_search_key,code_source,source_sheet,"
            "source_cell,confidence,review_status,metadata_json) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                version_id,
                int(block_id) if block_id is not None else None,
                artifact_type,
                raw_code or None,
                code_key or None,
                loose_recipe_code_key(raw_code) or loose_recipe_code_key(filename_code) or None,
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
                "candidate_code_keys": (
                    [filename_key]
                    if filename_is_authoritative and filename_key
                    else sorted(
                        {
                            candidate_key
                            for candidate_key in [filename_key, *explicit_by_key]
                            if candidate_key
                        }
                    )
                ),
                "confidence": confidence,
                "review_status": status,
                "relative_path": relative_path,
                "folder_role": folder_role,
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
    refresh_recipe_search_index(
        connection,
        version_ids,
        generation=f"import:{int(import_run_id)}",
    )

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


def ensure_recipe_search_index(connection: sqlite3.Connection) -> bool:
    """Create the optional trigram Recipe-code index when SQLite supports FTS5."""
    try:
        connection.execute(
            "CREATE VIRTUAL TABLE IF NOT EXISTS recipe_code_fts USING fts5("
            "recipe_code_key UNINDEXED,recipe_code_search_key,tokenize='trigram')"
        )
    except sqlite3.OperationalError:
        return False
    return True


def refresh_recipe_search_index(
    connection: sqlite3.Connection,
    version_ids: list[int],
    *,
    generation: str | None = None,
) -> None:
    """Refresh the bounded substring index for the current directory snapshot."""
    if not ensure_recipe_search_index(connection):
        return
    connection.execute("DELETE FROM recipe_code_fts")
    if version_ids:
        placeholders = ",".join("?" for _ in version_ids)
        connection.execute(
            "INSERT INTO recipe_code_fts(recipe_code_key,recipe_code_search_key) "
            "SELECT recipe_code_key,MIN(recipe_code_search_key) FROM ("
            f"SELECT recipe_code_key,recipe_code_search_key FROM recipe_artifacts "
            f"WHERE workbook_version_id IN ({placeholders}) "
            "UNION ALL "
            f"SELECT recipe_code_key,recipe_code_search_key FROM standardized_runs "
            f"WHERE workbook_version_id IN ({placeholders})"
            ") WHERE COALESCE(recipe_code_key,'')<>'' "
            "AND COALESCE(recipe_code_search_key,'')<>'' GROUP BY recipe_code_key",
            (*version_ids, *version_ids),
        )
    if generation is not None:
        connection.execute(
            "INSERT INTO recipe_code_index_state(id,generation) VALUES(1,?) "
            "ON CONFLICT(id) DO UPDATE SET generation=excluded.generation",
            (generation,),
        )
