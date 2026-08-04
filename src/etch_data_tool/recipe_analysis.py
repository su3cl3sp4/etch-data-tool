from __future__ import annotations

from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path
from typing import Any
import json
import sqlite3
import re

import pandas as pd

from .database import connect_database, initialize_database


MACHINE_FIELDS = (
    "node",
    "stage",
    "layer",
    "tool_brand",
    "tool_model",
    "tool_version",
    "tool_id",
    "chamber",
)
LATEST_VERSION = """
wv.version_number=(
  SELECT MAX(wv2.version_number) FROM workbook_versions wv2
  WHERE wv2.source_file_id=wv.source_file_id
)
"""


def _machine_where(machine: dict[str, Any], prefix: str = "sr") -> tuple[str, list[Any]]:
    clauses: list[str] = []
    values: list[Any] = []
    for field in MACHINE_FIELDS:
        clauses.append(f"{prefix}.{field} IS ?")
        values.append(machine.get(field))
    return " AND ".join(clauses), values


def available_machines(database: Path) -> list[dict[str, Any]]:
    """List exact comparison groups from the newest version of every workbook."""
    initialize_database(database)
    columns = ",".join(f"sr.{field}" for field in MACHINE_FIELDS)
    sql = f"""
    SELECT {columns}, COUNT(DISTINCT sr.id) AS run_count,
           COUNT(DISTINCT sr.recipe_code) AS recipe_count
    FROM standardized_runs sr
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    WHERE {LATEST_VERSION}
    GROUP BY {columns}
    ORDER BY run_count DESC, recipe_count DESC
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        return [dict(row) for row in connection.execute(sql)]


def machine_label(machine: dict[str, Any]) -> str:
    """Build a concise label for one exact machine and process group."""
    labels = [
        ("站點", machine.get("node")),
        ("層別", machine.get("layer")),
        ("廠牌", machine.get("tool_brand")),
        ("型號", machine.get("tool_model")),
        ("版本", machine.get("tool_version")),
        ("機台", machine.get("tool_id")),
        ("腔體", machine.get("chamber")),
    ]
    text = "｜".join(f"{label}:{value}" for label, value in labels if value not in (None, ""))
    return (
        f"{text or '尚未填寫機台識別'}"
        f"（{machine.get('run_count', 0)} runs / {machine.get('recipe_count', 0)} recipes）"
    )


def available_recipes(database: Path, machine: dict[str, Any]) -> list[str]:
    """Return Recipe codes inside an exact comparison group."""
    where, values = _machine_where(machine)
    sql = f"""
    SELECT DISTINCT sr.recipe_code
    FROM standardized_runs sr
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    WHERE {LATEST_VERSION} AND {where} AND sr.recipe_code IS NOT NULL
    ORDER BY sr.recipe_code
    """
    with connect_database(database, readonly=True) as connection:
        return [str(row[0]) for row in connection.execute(sql, values)]


def available_metrics(database: Path, machine: dict[str, Any]) -> list[dict[str, Any]]:
    """Return measurement variables having at least one numeric point in a group."""
    where, values = _machine_where(machine)
    sql = f"""
    SELECT sm.normalized_metric_name AS metric, sm.raw_metric_name AS raw_metric,
           sm.unit, COUNT(sm.numeric_value) AS numeric_points,
           COUNT(DISTINCT sm.run_id) AS run_count
    FROM standardized_measurements sm
    JOIN standardized_runs sr ON sr.id=sm.run_id
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    WHERE {LATEST_VERSION} AND {where} AND sm.numeric_value IS NOT NULL
    GROUP BY sm.normalized_metric_name, sm.raw_metric_name, sm.unit
    ORDER BY run_count DESC, numeric_points DESC, metric
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        return [dict(row) for row in connection.execute(sql, values)]


def _selected_runs(
    database: Path, machine: dict[str, Any], recipe_codes: list[str]
) -> list[dict[str, Any]]:
    if not recipe_codes:
        return []
    where, values = _machine_where(machine)
    placeholders = ",".join("?" for _ in recipe_codes)
    sql = f"""
    SELECT sr.*, sf.file_name, sf.relative_path, wv.version_number, wv.sha256,
           ir.input_path, wv.imported_at
    FROM standardized_runs sr
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    WHERE {LATEST_VERSION} AND {where} AND sr.recipe_code IN ({placeholders})
    ORDER BY sr.recipe_code, sr.id
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        return [dict(row) for row in connection.execute(sql, [*values, *recipe_codes])]


def _measurement_rows(
    database: Path, run_ids: list[int], metric: str
) -> list[dict[str, Any]]:
    if not run_ids:
        return []
    placeholders = ",".join("?" for _ in run_ids)
    sql = f"""
    SELECT sm.*, sr.recipe_code, sr.external_run_id, sr.run_key,
           sr.lot_id, sr.wafer_id, sr.part_id, sr.node, sr.stage, sr.layer,
           sr.tool_brand, sr.tool_model, sr.tool_version, sr.tool_id, sr.chamber,
           sf.file_name, sf.relative_path, wv.version_number, wv.sha256, ir.input_path
    FROM standardized_measurements sm
    JOIN standardized_runs sr ON sr.id=sm.run_id
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    WHERE sm.run_id IN ({placeholders}) AND sm.normalized_metric_name=?
    ORDER BY sr.recipe_code, sm.run_id, sm.sample_column, sm.replicate_index
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        return [dict(row) for row in connection.execute(sql, [*run_ids, metric])]


def _run_outcomes(measurements: list[dict[str, Any]]) -> dict[int, float]:
    grouped: defaultdict[int, list[float]] = defaultdict(list)
    for item in measurements:
        if item.get("numeric_value") is not None:
            grouped[int(item["run_id"])].append(float(item["numeric_value"]))
    return {
        run_id: float(pd.Series(values, dtype=float).median())
        for run_id, values in grouped.items()
        if values
    }


def _summary(
    measurements: list[dict[str, Any]], runs: list[dict[str, Any]]
) -> tuple[list[dict[str, Any]], dict[int, float]]:
    run_recipe = {int(run["id"]): str(run.get("recipe_code") or "") for run in runs}
    all_counts: Counter[str] = Counter()
    numeric_counts: Counter[str] = Counter()
    for item in measurements:
        recipe = str(item.get("recipe_code") or "")
        all_counts[recipe] += 1
        numeric_counts[recipe] += int(item.get("numeric_value") is not None)
    outcomes = _run_outcomes(measurements)
    result: list[dict[str, Any]] = []
    for recipe in sorted(set(run_recipe.values())):
        run_ids = [run_id for run_id, value in run_recipe.items() if value == recipe]
        values = [outcomes[run_id] for run_id in run_ids if run_id in outcomes]
        series = pd.Series(values, dtype=float)
        result.append(
            {
                "recipe_code": recipe,
                "independent_run_count": len(run_ids),
                "runs_with_numeric_data": len(values),
                "raw_point_count": all_counts[recipe],
                "numeric_point_count": numeric_counts[recipe],
                "non_numeric_rate": round(
                    1 - numeric_counts[recipe] / max(1, all_counts[recipe]), 4
                ),
                "run_median": None if series.empty else float(series.median()),
                "q1": None if series.empty else float(series.quantile(0.25)),
                "q3": None if series.empty else float(series.quantile(0.75)),
                "minimum": None if series.empty else float(series.min()),
                "maximum": None if series.empty else float(series.max()),
            }
        )
    return result, outcomes


def _capability_ranges(
    database: Path, machine: dict[str, Any], runs: list[dict[str, Any]]
) -> dict[tuple[str, str], tuple[float, float, str | None]]:
    model = machine.get("tool_model")
    version = machine.get("tool_version")
    version_ids = sorted({int(run["workbook_version_id"]) for run in runs})
    if not model or not version_ids:
        return {}
    placeholders = ",".join("?" for _ in version_ids)
    sql = f"""
    SELECT tmc.normalized_parameter_name, tmc.numeric_min, tmc.numeric_max, tmc.unit
    FROM tool_model_capabilities tmc
    JOIN workbook_versions wv ON wv.id=tmc.workbook_version_id
    WHERE {LATEST_VERSION} AND tmc.workbook_version_id IN ({placeholders})
      AND tmc.tool_model IS ? AND tmc.tool_version IS ?
      AND tmc.numeric_min IS NOT NULL AND tmc.numeric_max IS NOT NULL
    """
    candidates: defaultdict[
        tuple[str, str], set[tuple[float, float, str | None]]
    ] = defaultdict(set)
    with connect_database(database, readonly=True) as connection:
        for name, minimum, maximum, unit in connection.execute(
            sql, [*version_ids, model, version]
        ):
            candidates[(str(name), str(unit or "").casefold())].add(
                (float(minimum), float(maximum), unit)
            )
    return {
        key: next(iter(values))
        for key, values in candidates.items()
        if len(values) == 1
    }


def _parameter_differences(
    database: Path,
    runs: list[dict[str, Any]],
    machine: dict[str, Any],
) -> list[dict[str, Any]]:
    run_ids = [int(run["id"]) for run in runs]
    if not run_ids:
        return []
    placeholders = ",".join("?" for _ in run_ids)
    sql = f"""
    SELECT sr.recipe_code, srp.step_index, srp.step_name,
           srp.raw_parameter_name, srp.normalized_parameter_name,
           srp.numeric_value, srp.unit
    FROM standardized_recipe_parameters srp
    JOIN standardized_runs sr ON sr.id=srp.run_id
    WHERE srp.run_id IN ({placeholders}) AND srp.numeric_value IS NOT NULL
    """
    with connect_database(database, readonly=True) as connection:
        rows = connection.execute(sql, run_ids).fetchall()
    grouped: defaultdict[tuple[Any, ...], defaultdict[str, list[float]]] = defaultdict(
        lambda: defaultdict(list)
    )
    raw_names: defaultdict[tuple[Any, ...], set[str]] = defaultdict(set)
    for recipe, step_index, step_name, raw_name, normalized, value, unit in rows:
        feature = (step_index, step_name, normalized, unit)
        grouped[feature][str(recipe)].append(float(value))
        raw_names[feature].add(str(raw_name))
    ranges = _capability_ranges(database, machine, runs)
    selected_recipe_count = len({str(run.get("recipe_code")) for run in runs})
    result: list[dict[str, Any]] = []
    for feature, recipe_values in grouped.items():
        if len(recipe_values) < 2:
            continue
        medians = {
            recipe: float(pd.Series(values, dtype=float).median())
            for recipe, values in recipe_values.items()
        }
        lowest_recipe = min(medians, key=lambda recipe: medians[recipe])
        highest_recipe = max(medians, key=lambda recipe: medians[recipe])
        delta = medians[highest_recipe] - medians[lowest_recipe]
        name = str(feature[2])
        capability = ranges.get((name, str(feature[3] or "").casefold()))
        range_shift = None
        if capability and capability[1] > capability[0]:
            range_shift = delta / (capability[1] - capability[0])
        result.append(
            {
                "step_index": feature[0],
                "step_name": feature[1],
                "parameter": name,
                "raw_names": " / ".join(sorted(raw_names[feature])),
                "unit": feature[3] or (capability[2] if capability else None),
                "recipe_medians": medians,
                "lowest_recipe": lowest_recipe,
                "highest_recipe": highest_recipe,
                "raw_delta": delta,
                "capability_min": capability[0] if capability else None,
                "capability_max": capability[1] if capability else None,
                "operating_range_shift": range_shift,
                "recipe_coverage": len(recipe_values) / max(1, selected_recipe_count),
                "ranking_eligible": range_shift is not None,
            }
        )
    return sorted(
        result,
        key=lambda row: (
            not row["ranking_eligible"],
            -(
                abs(row["operating_range_shift"])
                if row["operating_range_shift"] is not None
                else 0
            ),
            -abs(row["raw_delta"]),
        ),
    )


def _candidate_relations(
    database: Path,
    runs: list[dict[str, Any]],
    outcomes: dict[int, float],
) -> tuple[list[dict[str, Any]], list[str]]:
    notes: list[str] = []
    run_ids = [int(run["id"]) for run in runs]
    recipe_by_run = {int(run["id"]): str(run.get("recipe_code") or "") for run in runs}
    recipe_counts = Counter(
        recipe_by_run[run_id] for run_id in outcomes if run_id in recipe_by_run
    )
    if len(outcomes) < 8 or not recipe_counts or min(recipe_counts.values()) < 2:
        notes.append(
            "獨立 run 不足：至少需要 8 個有結果的 run，且每個 Recipe 至少 2 個 run，才顯示趨勢關聯。"
        )
        return [], notes
    if len(set(outcomes.values())) < 2:
        notes.append("所有 run 的結果相同，沒有可估計的趨勢方向。")
        return [], notes
    placeholders = ",".join("?" for _ in run_ids)
    sql = f"""
    SELECT run_id, step_index, step_name, normalized_parameter_name, unit, numeric_value
    FROM standardized_recipe_parameters
    WHERE run_id IN ({placeholders}) AND numeric_value IS NOT NULL
    """
    features: defaultdict[tuple[Any, ...], defaultdict[int, list[float]]] = defaultdict(
        lambda: defaultdict(list)
    )
    with connect_database(database, readonly=True) as connection:
        for run_id, step_index, step_name, name, unit, value in connection.execute(
            sql, run_ids
        ):
            features[(step_index, step_name, name, unit)][int(run_id)].append(float(value))
    result: list[dict[str, Any]] = []
    for feature, values_by_run in features.items():
        points = [
            (run_id, float(pd.Series(values).median()), outcomes[run_id])
            for run_id, values in values_by_run.items()
            if run_id in outcomes
        ]
        coverage = len(points) / max(1, len(outcomes))
        feature_recipe_counts = Counter(recipe_by_run[point[0]] for point in points)
        if (
            len(points) < 8
            or coverage < 0.6
            or len({point[1] for point in points}) < 4
            or len(feature_recipe_counts) < 2
            or min(feature_recipe_counts.values()) < 2
        ):
            continue
        frame = pd.DataFrame(points, columns=["run_id", "x", "y"])
        frame["recipe"] = frame["run_id"].map(recipe_by_run)
        fixed_within_recipe = all(
            group["x"].nunique() <= 1 for _, group in frame.groupby("recipe")
        )
        recipe_confounded = (
            fixed_within_recipe and frame.groupby("recipe")["x"].first().nunique() > 1
        )
        correlation = None
        stable = None
        if not recipe_confounded:
            correlation = float(frame["x"].rank().corr(frame["y"].rank()))
            signs: list[int] = []
            for index in frame.index:
                reduced = frame.drop(index)
                value = reduced["x"].rank().corr(reduced["y"].rank())
                if pd.notna(value) and value != 0:
                    signs.append(1 if value > 0 else -1)
            stable = bool(signs) and len(set(signs)) == 1
        result.append(
            {
                "step_index": feature[0],
                "step_name": feature[1],
                "parameter": feature[2],
                "unit": feature[3],
                "paired_run_count": len(points),
                "coverage": coverage,
                "spearman": correlation,
                "direction_stable_leave_one_out": stable,
                "recipe_confounded": recipe_confounded,
                "note": (
                    "參數與 Recipe 身分完全重疊，無法區分個別參數效果。"
                    if recipe_confounded
                    else "探索性關聯，不代表因果。"
                ),
            }
        )
    result.sort(
        key=lambda row: -(
            abs(row["spearman"]) if row["spearman"] is not None else -1
        )
    )
    if not result:
        notes.append("沒有參數同時滿足成對完整率、run 數與不同數值數量門檻。")
    return result, notes


def _pair_contrasts(summary: list[dict[str, Any]]) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    for left, right in combinations(summary, 2):
        left_value = left.get("run_median")
        right_value = right.get("run_median")
        result.append(
            {
                "recipe_a": left["recipe_code"],
                "recipe_b": right["recipe_code"],
                "recipe_a_run_count": left["independent_run_count"],
                "recipe_b_run_count": right["independent_run_count"],
                "median_difference_b_minus_a": (
                    None
                    if left_value is None or right_value is None
                    else right_value - left_value
                ),
            }
        )
    return result


def compare_recipes(
    database: Path,
    machine: dict[str, Any],
    recipe_codes: list[str],
    metric: str,
) -> dict[str, Any]:
    """Build a conservative same-machine, run-level Recipe comparison package."""
    runs = _selected_runs(database, machine, recipe_codes)
    measurements = _measurement_rows(
        database, [int(run["id"]) for run in runs], metric
    )
    summary, outcomes = _summary(measurements, runs)
    minimum_runs = min((row["independent_run_count"] for row in summary), default=0)
    evidence = "僅供查看" if minimum_runs < 2 else "探索性" if minimum_runs < 5 else "初步線索"
    relations, relation_notes = _candidate_relations(database, runs, outcomes)
    notes = [
        "本結果是已記錄條件下的探索性關聯，不代表因果；上游製程與未記錄條件可能共同造成差異。",
        "TEM 原始點不視為獨立實驗；統計先在每個 run 內取中位數，再比較 Recipe。",
        *relation_notes,
    ]
    if not machine.get("tool_version"):
        notes.append("機台版本尚未填寫；目前無法確認不同 generation 是否混在同一比較群組。")
    return {
        "machine": machine,
        "recipes": recipe_codes,
        "metric": metric,
        "evidence_level": evidence,
        "runs": runs,
        "measurements": measurements,
        "run_outcomes": outcomes,
        "summary": summary,
        "pair_contrasts": _pair_contrasts(summary),
        "parameter_differences": _parameter_differences(database, runs, machine),
        "candidate_relations": relations,
        "notes": notes,
    }


def analysis_ready_long(
    database: Path,
    machine: dict[str, Any] | None = None,
    recipe_codes: list[str] | None = None,
    metric: str | None = None,
) -> list[dict[str, Any]]:
    """Export one traceable TEM observation per row without filling missing values."""
    initialize_database(database)
    clauses = [LATEST_VERSION]
    values: list[Any] = []
    if machine is not None:
        where, machine_values = _machine_where(machine)
        clauses.append(where)
        values.extend(machine_values)
    if recipe_codes:
        clauses.append(f"sr.recipe_code IN ({','.join('?' for _ in recipe_codes)})")
        values.extend(recipe_codes)
    if metric:
        clauses.append("sm.normalized_metric_name=?")
        values.append(metric)
    sql = f"""
    SELECT sr.run_key, sr.external_run_id, sr.node, sr.stage, sr.layer,
           sr.lot_id, sr.wafer_id, sr.part_id, sr.recipe_code, sr.recipe_purpose,
           sr.tool_brand, sr.tool_model, sr.tool_version, sr.tool_id, sr.chamber,
           sm.sample_id, sm.sample_column, sm.context_json,
           sm.raw_metric_name, sm.normalized_metric_name, sm.replicate_index,
           sm.raw_value, sm.numeric_value, sm.unit, sm.source_sheet, sm.source_cell,
           sf.file_name, sf.relative_path, wv.version_number, wv.sha256,
           ir.input_path, wv.imported_at
    FROM standardized_measurements sm
    JOIN standardized_runs sr ON sr.id=sm.run_id
    JOIN workbook_versions wv ON wv.id=sr.workbook_version_id
    JOIN source_files sf ON sf.id=wv.source_file_id
    LEFT JOIN import_runs ir ON ir.id=wv.import_run_id
    WHERE {' AND '.join(clauses)}
    ORDER BY sr.recipe_code, sr.id, sm.sample_column, sm.replicate_index
    """
    with connect_database(database, readonly=True) as connection:
        connection.row_factory = sqlite3.Row
        return [dict(row) for row in connection.execute(sql, values)]


def analysis_ready_wide(
    database: Path,
    machine: dict[str, Any],
    recipe_codes: list[str],
    metric: str,
) -> list[dict[str, Any]]:
    """Export one independent run per row with inputs and run-level outcome medians."""
    package = compare_recipes(database, machine, recipe_codes, metric)
    rows: dict[int, dict[str, Any]] = {}
    for run in package["runs"]:
        rows[int(run["id"])] = {
            "run_key": run["run_key"],
            "external_run_id": run.get("external_run_id"),
            "node": run.get("node"),
            "stage": run.get("stage"),
            "layer": run.get("layer"),
            "lot_id": run.get("lot_id"),
            "wafer_id": run.get("wafer_id"),
            "part_id": run.get("part_id"),
            "recipe_code": run.get("recipe_code"),
            "tool_brand": run.get("tool_brand"),
            "tool_model": run.get("tool_model"),
            "tool_version": run.get("tool_version"),
            "tool_id": run.get("tool_id"),
            "chamber": run.get("chamber"),
            "source_file": run.get("relative_path"),
            "source_version": run.get("version_number"),
        }
    for run_id, value in package["run_outcomes"].items():
        rows[run_id][f"outcome__{metric}__run_median"] = value
        rows[run_id][f"outcome__{metric}__raw_point_count"] = sum(
            1
            for item in package["measurements"]
            if int(item["run_id"]) == run_id and item.get("numeric_value") is not None
        )
    run_ids = list(rows)
    if run_ids:
        placeholders = ",".join("?" for _ in run_ids)
        sql = f"""
        SELECT run_id, step_index, step_name, normalized_parameter_name,
               numeric_value, unit
        FROM standardized_recipe_parameters
        WHERE run_id IN ({placeholders}) AND numeric_value IS NOT NULL
        """
        values_by_feature: defaultdict[tuple[int, str], list[float]] = defaultdict(list)
        with connect_database(database, readonly=True) as connection:
            for run_id, step_index, step_name, name, value, unit in connection.execute(
                sql, run_ids
            ):
                step_slug = re.sub(r"[^\w]+", "_", str(step_name or "unnamed")).strip("_")
                label = f"step_{step_index:02d}__{step_slug}__{name}"
                values_by_feature[(int(run_id), label)].append(float(value))
        for (run_id, label), values in values_by_feature.items():
            rows[run_id][label] = float(pd.Series(values, dtype=float).median())
    return list(rows.values())


def csv_bytes(records: list[dict[str, Any]]) -> bytes:
    """Serialize records into a spreadsheet-friendly UTF-8 CSV."""
    frame = pd.DataFrame(records)
    for column in frame.columns:
        if frame[column].map(lambda value: isinstance(value, (dict, list))).any():
            frame[column] = frame[column].map(
                lambda value: (
                    json.dumps(value, ensure_ascii=False)
                    if isinstance(value, (dict, list))
                    else value
                )
            )
    return frame.to_csv(index=False).encode("utf-8-sig")
