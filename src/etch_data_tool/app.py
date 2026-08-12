from __future__ import annotations

from pathlib import Path
import inspect
import json
import tempfile
from typing import Any, cast

import pandas as pd
import streamlit as st

from etch_data_tool.analysis import (
    apply_inline_edits,
    apply_review,
    display_field_name,
    export_review,
    field_matches_text,
    pivot_records,
    query_fields,
    recipe_steps_for_block,
    sheet_fields,
    variable_statistics,
)
from etch_data_tool.database import connect_database, initialize_database
from etch_data_tool.excel_launcher import open_excel_at_cell
from etch_data_tool.engineer_workflow import (
    Y_AGGREGATIONS,
    build_xy_export,
    detail_grid,
    detail_sections,
    detail_source_location,
    search_source_sheets,
    search_standardized_runs,
    selected_standardized_runs,
    source_sheet_count,
    standardized_run_count,
    standardized_run_detail,
    xy_export_zip,
    xy_variable_catalog,
)
from etch_data_tool.import_service import import_directory
from etch_data_tool.recipe_directory import lookup_recipe_code, suggest_recipe_codes
from etch_data_tool.recipe_analysis import (
    analysis_ready_long,
    analysis_ready_wide,
    available_machines,
    available_metrics,
    available_recipes,
    compare_recipes,
    csv_bytes,
    machine_label,
)
from etch_data_tool.source_grid import (
    SourceSyncState,
    database_sheet_window,
    source_sync_state,
    style_source_window,
)


@st.cache_resource(show_spinner=False)
def _prepare_database(database_path: str) -> bool:
    """Apply schema migrations once per database path, not on every UI query rerun."""
    initialize_database(Path(database_path))
    return True


def _stretch_kwargs(element: Any) -> dict[str, object]:
    """Use the non-deprecated full-width argument supported by this Streamlit version."""
    try:
        width = inspect.signature(element).parameters["width"]
    except (KeyError, TypeError, ValueError):
        return {"use_container_width": True}
    return {"width": "stretch"} if isinstance(width.default, str) else {"use_container_width": True}


@st.cache_data(show_spinner=False, max_entries=256)
def _cached_source_sync(
    source_path: str,
    imported_sha256: str,
    file_size: int | None,
    modified_ns: int | None,
) -> SourceSyncState:
    """Hash a source workbook only when its path, size or modified time changes."""
    del file_size, modified_ns
    return source_sync_state(Path(source_path), imported_sha256)


def _source_sync(source_path: Path, imported_sha256: str) -> SourceSyncState:
    try:
        stat = source_path.stat()
        size, modified_ns = stat.st_size, stat.st_mtime_ns
    except OSError:
        size, modified_ns = None, None
    return _cached_source_sync(str(source_path), imported_sha256, size, modified_ns)


def _count(database: Path, table: str) -> int:
    allowed = {
        "workbook_versions",
        "sheets",
        "detected_blocks",
        "extracted_fields",
        "image_metadata",
        "standardized_runs",
        "recipe_artifacts",
    }
    if table not in allowed:
        raise ValueError("Unsupported table")
    with connect_database(database, readonly=True) as connection:
        return int(connection.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0])


def _record_key(record: dict[str, object]) -> tuple[object, ...]:
    return (
        record["relative_path"],
        record["version_number"],
        record["sheet_name"],
        record["block_key"],
        record["source_row"],
        record.get("node_type"),
        record.get("node_label"),
    )


def _record_label(key: tuple[object, ...]) -> str:
    if len(key) >= 7 and key[5] == "recipe_step":
        return f"{key[0]}  ›  {key[2]}  ›  {key[6]}（第 {key[4]} 列）"
    return f"{key[0]}  ›  {key[2]}  ›  第 {key[4]} 列"


def _sheet_key(record: dict[str, object]) -> tuple[object, ...]:
    return record["relative_path"], record["version_number"], record["sheet_name"]


def _preview_value(value: object, maximum: int = 180) -> str:
    text = str(value or "").replace("\r\n", "\n").strip()
    return text if len(text) <= maximum else f"{text[: maximum - 1]}…"


def _render_step_card(step: dict[str, object]) -> None:
    fields = cast(list[dict[str, object]], step.get("fields") or [])
    with st.container(border=True):
        st.markdown(f"#### {step.get('node_label') or '未命名步驟'}")
        st.caption(f"原始 Excel 第 {step.get('source_row')} 列")
        dimensions = [
            field
            for field in fields
            if field.get("field_role") == "dimension"
            and field.get("normalized_field_name") != "step_name"
            and field.get("raw_value") not in (None, "", "None")
        ]
        if dimensions:
            st.caption(
                " ｜ ".join(
                    f"{display_field_name(field)}：{field['raw_value']}" for field in dimensions
                )
            )
        notes = [
            field
            for field in fields
            if field.get("field_role") == "note"
            and field.get("raw_value") not in (None, "", "None")
        ]
        for field in notes:
            st.markdown(f"**{display_field_name(field)}**")
            st.write(str(field["raw_value"]))
        measurements = [
            field
            for field in fields
            if field.get("field_role") == "measure"
            and field.get("raw_value") not in (None, "", "None")
        ]
        if measurements:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            display_field_name(field): field["normalized_value"]
                            for field in measurements
                        }
                    ]
                ),
                **_stretch_kwargs(st.dataframe),
                hide_index=True,
            )


def _search_page(database: Path) -> None:
    st.header("搜尋歷史資料")
    text = st.text_input(
        "想找什麼？",
        placeholder="例如：N2、H2、Recipe 名稱、站點、量測名稱或結論文字",
    )
    if not text.strip():
        st.info("輸入一個變數、站點、工作表名稱或文字；結果會以工作表分組。")
        return
    related_text = st.text_input(
        "同分頁相關字（可留空）",
        placeholder="例如先搜尋 N2，再填入 Top CD，只保留同一分頁同時包含兩者的結果",
    )
    records = query_fields(
        database,
        text=text,
        related_text=related_text,
        limit=50000,
    )
    if not records:
        if _count(database, "standardized_runs"):
            st.info(
                "通用搜尋中沒有結果。標準五分頁資料請使用側欄的「Recipe 比較」；"
                "該頁會直接查詢跨分頁的 Recipe、機台與 TEM 專用表。"
            )
        else:
            st.info("目前沒有符合的工作表。可嘗試縮短關鍵字或清除同分頁相關字。")
        return
    sheet_keys = list(dict.fromkeys(_sheet_key(record) for record in records))
    sheet_counts = {
        key: len(
            {
                record["cell_coordinate"]
                for record in records
                if _sheet_key(record) == key and field_matches_text(record, text)
            }
        )
        for key in sheet_keys
    }
    st.success(f"找到 {len(sheet_keys)} 個相關工作表。")
    selected_sheet_key = st.selectbox(
        "選擇工作表查看",
        sheet_keys,
        format_func=lambda key: (
            f"{key[0]}  ›  {key[2]}（資料庫 v{key[1]}，"
            f"{sheet_counts.get(key, 0)} 個直接命中）"
        ),
    )
    selected_query = [
        record for record in records if _sheet_key(record) == selected_sheet_key
    ]
    first = selected_query[0]
    selected = sheet_fields(
        database,
        str(first["relative_path"]),
        int(first["version_number"]),
        str(first["sheet_name"]),
    )
    primary_matches = [
        record for record in selected if field_matches_text(record, text)
    ]
    related_matches = [
        record
        for record in selected
        if related_text and field_matches_text(record, related_text)
    ]
    source_path = Path(str(first.get("input_path") or "")) / str(first["relative_path"])
    sync = _source_sync(source_path, str(first["sha256"]))
    if sync.status == "synchronized":
        st.caption(sync.message)
    else:
        st.warning(sync.message)
        input_path = Path(str(first.get("input_path") or ""))
        if st.button(
            "重新匯入這個來源資料夾",
            disabled=not input_path.is_dir(),
            type="primary",
        ):
            with st.spinner("正在建立新版本並更新資料庫……"):
                _result, report = import_directory(input_path, database)
            st.success(
                f"匯入完成：新增 {report['new_versions']} 個版本，"
                f"跳過 {report['skipped_files']} 個未變更檔案。"
            )
            st.rerun()

    st.subheader("原始位置")
    c1, c2, c3, c4 = st.columns([3, 2, 1, 1])
    c1.text_input("原始 Excel", str(source_path), disabled=True)
    c2.text_input("工作表", str(first["sheet_name"]), disabled=True)
    first_match = next(iter(primary_matches or related_matches), None)
    first_coordinate = str(first_match["cell_coordinate"]) if first_match else "A1"
    c3.text_input("定位儲存格", first_coordinate, disabled=True)
    if c4.button(
        "在 Excel 開啟",
        disabled=sync.status != "synchronized",
        help="在執行此介面的 Windows 主機開啟 Excel 並定位；來源已變更時需先匯入。",
    ):
        try:
            open_excel_at_cell(source_path, str(first["sheet_name"]), first_coordinate)
            st.toast(f"正在開啟 {first['sheet_name']}!{first_coordinate}")
        except (FileNotFoundError, OSError, ValueError) as exc:
            st.error(f"無法開啟 Excel：{exc}")

    st.subheader("真正符合搜尋的欄位")
    match_rows: list[dict[str, object]] = []
    for item in primary_matches:
        match_rows.append(
            {
                "符合": "主要關鍵字",
                "Excel 列": item["source_row"],
                "欄位": display_field_name(item),
                "值": _preview_value(item["normalized_value"]),
                "單位": item["normalized_unit"],
                "儲存格": item["cell_coordinate"],
                "資料角色": (
                    "量測數值" if item.get("field_role") == "measure" else "分類／說明"
                ),
            }
        )
    primary_ids = {int(item["id"]) for item in primary_matches}
    for item in related_matches:
        if int(item["id"]) in primary_ids:
            continue
        match_rows.append(
            {
                "符合": "同分頁相關字",
                "Excel 列": item["source_row"],
                "欄位": display_field_name(item),
                "值": _preview_value(item["normalized_value"]),
                "單位": item["normalized_unit"],
                "儲存格": item["cell_coordinate"],
                "資料角色": (
                    "量測數值" if item.get("field_role") == "measure" else "分類／說明"
                ),
            }
        )
    display = pd.DataFrame(
        match_rows
    )
    if display.empty:
        st.info("關鍵字符合檔名或工作表名稱；沒有特定儲存格需要標示。")
    else:
        st.dataframe(display, **_stretch_kwargs(st.dataframe), hide_index=True, height=280)

    matched_step_nodes = list(
        dict.fromkeys(
            int(item["node_id"])
            for item in [*primary_matches, *related_matches]
            if item.get("node_type") == "recipe_step" and item.get("node_id") is not None
        )
    )
    if matched_step_nodes:
        st.subheader("命中的步驟內容")
        for node_id in matched_step_nodes[:10]:
            node_fields = [item for item in selected if item.get("node_id") == node_id]
            step_first = node_fields[0]
            _render_step_card(
                {
                    "node_label": step_first.get("node_label"),
                    "source_row": step_first.get("source_row"),
                    "fields": node_fields,
                }
            )
        step_first = next(
            item for item in selected if item.get("node_id") == matched_step_nodes[0]
        )
        steps = recipe_steps_for_block(
            database,
            str(step_first["relative_path"]),
            int(step_first["version_number"]),
            str(step_first["sheet_name"]),
            str(step_first["block_key"]),
        )
        if len(steps) > 1:
            with st.expander(f"查看同一流程的全部 {len(steps)} 個步驟"):
                for step in steps:
                    _render_step_card(step)

    st.subheader("同分頁資料庫快照")
    maximum_rows = st.slider(
        "一次顯示的資料列上限",
        min_value=20,
        max_value=120,
        value=60,
        step=20,
        help="資料很多時會保留表頭與命中位置附近資料，中間以 … 表示。",
    )
    focus_cells = list(
        dict.fromkeys(
            str(item["cell_coordinate"]) for item in [*primary_matches, *related_matches]
        )
    )
    try:
        window = database_sheet_window(
            database=database,
            relative_path=str(first["relative_path"]),
            version_number=int(first["version_number"]),
            sheet_name=str(first["sheet_name"]),
            focus_cells=focus_cells,
            maximum_rows=maximum_rows,
            maximum_columns=30,
        )
        st.dataframe(
            style_source_window(window),
            **_stretch_kwargs(st.dataframe),
            height=min(820, 120 + len(window.frame) * 34),
        )
        st.caption(window.note)
    except (KeyError, OSError, ValueError) as exc:
        st.warning(f"目前無法建立資料庫快照：{exc}")

    numeric_names = sorted(
        {
            display_field_name(item)
            for item in selected
            if item.get("field_role") == "measure"
            and item.get("data_type") in {"number", "number_text"}
        }
    )
    if numeric_names:
        with st.expander(f"這個工作表可分析的數值變數（{len(numeric_names)} 個）"):
            st.write("、".join(numeric_names))


def _relationship_page(database: Path) -> None:
    st.header("比較變數關係與趨勢")
    keyword = st.text_input(
        "同分頁相關字（可留空）",
        placeholder="例如 N2 或某個站點；會列出包含此字的工作表內數值變數",
    )
    x_stats = variable_statistics(database, text=keyword, numeric_only=True)
    if not x_stats:
        st.info("目前情境中沒有可作圖的數值欄位。")
        return
    x_counts = {item["name"]: item["record_count"] for item in x_stats}
    x = st.selectbox(
        "橫軸（X）",
        list(x_counts),
        format_func=lambda name: f"{name}（{x_counts[name]} 筆）",
    )
    y_stats = [
        item
        for item in variable_statistics(
            database, text=keyword, numeric_only=True, cooccurs_with=x
        )
        if item["name"] != x
    ]
    if not y_stats:
        st.info("這個橫軸目前沒有可共同比較的其他數值欄位。")
        return
    y_counts = {item["name"]: item["record_count"] for item in y_stats}
    y = st.selectbox(
        "縱軸（Y）",
        list(y_counts),
        format_func=lambda name: f"{name}（與 X 同列 {y_counts[name]} 筆）",
    )
    selected = [x, y]
    records = query_fields(database, variables=selected, related_text=keyword)
    frame = pd.DataFrame(pivot_records(records, required_variables=selected))
    if frame.empty:
        st.info("這兩個欄位目前沒有實際交集。")
        return
    chart = frame.copy()
    chart[x] = pd.to_numeric(chart[x], errors="coerce")
    chart[y] = pd.to_numeric(chart[y], errors="coerce")
    chart = chart.dropna(subset=[x, y])
    st.success(f"找到 {len(chart)} 筆 X／Y 都有數值的交集資料。")
    st.dataframe(
        frame[[name for name in ["source_file", "sheet_name", "source_row", *selected]
               if name in frame]],
        **_stretch_kwargs(st.dataframe),
        hide_index=True,
    )
    if len(chart) < 2:
        st.warning("交集少於兩筆，先顯示資料表；至少兩筆才能判讀趨勢。")
        return
    chart_type = st.radio("圖表", ["散佈圖", "折線趨勢"], horizontal=True)
    if chart_type == "散佈圖":
        st.scatter_chart(chart, x=x, y=y)
    else:
        st.line_chart(chart.sort_values(x), x=x, y=y)
    st.caption("圖表表示資料關係與趨勢，不代表因果關係。")


def _recipe_comparison_page(database: Path) -> None:
    """Render a conservative, same-machine Recipe comparison workflow."""
    st.header("Recipe 比較")
    st.caption("同一精確機台群組內比較多個 Recipe；介面以可追溯的原始 TEM 資料為主。")
    st.warning(
        "此頁只做描述性、探索性比較，不證明因果。上游站點與未觀測條件可能同時影響結果；"
        "請把趨勢視為下一輪實驗或公司內部分析的候選方向。"
    )

    machines = available_machines(database)
    if not machines:
        st.info("尚無可比較的標準化 Recipe/TEM 資料。請先匯入含 main、tool RCP 與 data 分頁的檔案。")
        return

    machine = st.selectbox(
        "精確機台群組",
        machines,
        format_func=machine_label,
        help="只比較 node、stage、layer、機台廠牌／型號／版本、tool ID 與 chamber 都相同的資料。",
    )
    recipes = available_recipes(database, machine)
    selected_recipes = st.multiselect(
        "選擇至少兩個 Recipe",
        recipes,
        default=recipes[:2],
        help="Recipe 以完全相同的機台群組篩選，避免不同機台的差異混入比較。",
    )
    metrics = available_metrics(database, machine)
    if not metrics:
        st.info("此機台群組尚無可用的數值 TEM 指標。")
        return
    metric_by_name = {
        f"{item['metric']} ({item.get('unit') or 'unit 未知'})": item
        for item in metrics
    }
    chosen_metric_label = st.selectbox("TEM 指標", list(metric_by_name))
    metric = str(metric_by_name[chosen_metric_label]["metric"])
    if len(selected_recipes) < 2:
        st.info("請至少選兩個 Recipe 後再比較。")
        return

    package = compare_recipes(database, machine, selected_recipes, metric)
    st.subheader("證據強度")
    st.info(f"{package['evidence_level']}：以每個獨立 run 為樣本單位；TEM 多個量測點不會被當成多次獨立實驗。")
    for note in package["notes"]:
        st.caption(f"• {note}")

    st.subheader("結果摘要")
    summary = pd.DataFrame(package["summary"])
    if summary.empty:
        st.info("所選 Recipe 沒有此 TEM 指標的數值資料。")
        return
    summary = summary.rename(
        columns={
            "recipe_code": "Recipe",
            "independent_run_count": "獨立 run 數",
            "runs_with_numeric_data": "有數值的 run",
            "raw_point_count": "TEM 原始點數",
            "numeric_point_count": "數值點數",
            "non_numeric_rate": "非數字比例",
            "run_median": "每 run 中位數",
            "q1": "Q1",
            "q3": "Q3",
            "minimum": "最小值",
            "maximum": "最大值",
        }
    )
    st.dataframe(summary, **_stretch_kwargs(st.dataframe), hide_index=True)

    run_rows: list[dict[str, object]] = []
    runs_by_id = {int(item["id"]): item for item in package["runs"]}
    for run_id, outcome in package["run_outcomes"].items():
        run = runs_by_id[int(run_id)]
        run_rows.append(
            {
                "Recipe": run.get("recipe_code"),
                "run": run.get("external_run_id") or run.get("run_key"),
                "每 run TEM 中位數": outcome,
                "原始 TEM 數值點": sum(
                    1
                    for item in package["measurements"]
                    if int(item["run_id"]) == int(run_id)
                    and item.get("numeric_value") is not None
                ),
            }
        )
    st.subheader("run 層級原始趨勢")
    if run_rows:
        run_frame = pd.DataFrame(run_rows)
        st.bar_chart(
            run_frame,
            x="run",
            y="每 run TEM 中位數",
            color="Recipe",
            horizontal=False,
        )
        st.dataframe(run_frame, **_stretch_kwargs(st.dataframe), hide_index=True)
    else:
        st.info("選取資料中沒有可計算的 run 層級數值。")

    st.subheader("Recipe 參數差異")
    differences = pd.DataFrame(package["parameter_differences"])
    if differences.empty:
        st.info("所選 Recipe 沒有可比較的數值機台參數。")
    else:
        differences["排名依據"] = differences["ranking_eligible"].map(
            lambda value: "可依機台能力範圍排名" if value else "僅原始差異（缺能力範圍）"
        )
        differences["Recipe 中位數"] = differences["recipe_medians"].map(
            lambda value: "; ".join(f"{key}: {number:g}" for key, number in value.items())
        )
        differences = differences.rename(
            columns={
                "step_index": "步驟序號",
                "step_name": "步驟名稱",
                "parameter": "標準化參數",
                "raw_names": "原始欄位名稱",
                "unit": "單位",
                "raw_delta": "最大原始差異",
                "capability_min": "能力下限",
                "capability_max": "能力上限",
                "operating_range_shift": "能力範圍位移比例",
                "recipe_coverage": "Recipe 覆蓋率",
            }
        )
        visible_columns = [
            "排名依據", "步驟序號", "步驟名稱", "標準化參數", "原始欄位名稱", "單位",
            "Recipe 中位數", "最大原始差異", "能力下限", "能力上限", "能力範圍位移比例", "Recipe 覆蓋率",
        ]
        st.dataframe(differences[visible_columns], **_stretch_kwargs(st.dataframe), hide_index=True)

    st.subheader("候選關係（探索性）")
    relations = pd.DataFrame(package["candidate_relations"])
    if relations.empty:
        st.info("資料不足以建立候選關係；仍可使用上方差異表規劃下一輪驗證實驗。")
    else:
        relations = relations.rename(
            columns={
                "step_index": "步驟序號",
                "step_name": "步驟名稱",
                "parameter": "參數",
                "unit": "單位",
                "paired_run_count": "配對 run 數",
                "coverage": "覆蓋率",
                "spearman": "Spearman 相關",
                "direction_stable_leave_one_out": "留一驗證方向一致",
                "recipe_confounded": "與 Recipe 混雜",
                "note": "說明",
            }
        )
        st.dataframe(relations, **_stretch_kwargs(st.dataframe), hide_index=True)

    st.subheader("來源明細與匯出")
    source_rows = [
        {
            "Recipe": item.get("recipe_code"),
            "run": item.get("external_run_id") or item.get("run_key"),
            "sample": item.get("sample_id"),
            "原始指標": item.get("raw_metric_name"),
            "原始值": item.get("raw_value"),
            "數值": item.get("numeric_value"),
            "單位": item.get("unit"),
            "檔案": item.get("relative_path"),
            "分頁": item.get("source_sheet"),
            "儲存格": item.get("source_cell"),
            "_input_path": item.get("input_path"),
            "_sha256": item.get("sha256"),
        }
        for item in package["measurements"]
    ]
    source_frame = pd.DataFrame(source_rows)
    if source_frame.empty:
        st.info("沒有可顯示的來源明細。")
    else:
        st.dataframe(
            source_frame.drop(columns=["_input_path", "_sha256"]),
            **_stretch_kwargs(st.dataframe),
            hide_index=True,
            height=320,
        )
        selected_source_index = st.selectbox(
            "選擇一筆來源後開啟 Excel",
            list(source_frame.index),
            format_func=lambda index: (
                f"{source_frame.loc[index, '檔案']} | {source_frame.loc[index, '分頁']}!"
                f"{source_frame.loc[index, '儲存格']} | {source_frame.loc[index, 'Recipe']}"
            ),
        )
        selected_source = source_frame.loc[selected_source_index]
        source_path = Path(str(selected_source["_input_path"] or "")) / str(selected_source["檔案"])
        sync = _source_sync(source_path, str(selected_source["_sha256"] or ""))
        if sync.status == "synchronized":
            st.caption(sync.message)
        else:
            st.warning(f"{sync.message} 請先重新匯入，再開啟來源，避免資料庫與 Excel 顯示不同版本。")
        if st.button(
            "開啟 Excel 到原始儲存格",
            disabled=sync.status != "synchronized",
        ):
            try:
                open_excel_at_cell(
                    source_path,
                    str(selected_source["分頁"]),
                    str(selected_source["儲存格"]),
                )
                st.toast(f"已開啟 {selected_source['分頁']}!{selected_source['儲存格']}")
            except (FileNotFoundError, OSError, ValueError) as exc:
                st.error(f"無法開啟 Excel：{exc}")

    long_rows = analysis_ready_long(database, machine, selected_recipes, metric)
    wide_rows = analysis_ready_wide(database, machine, selected_recipes, metric)
    export_columns = st.columns(2)
    export_columns[0].download_button(
        "下載分析長表 CSV（每個 TEM 原始點）",
        csv_bytes(long_rows),
        file_name="recipe_comparison_long.csv",
        mime="text/csv",
    )
    export_columns[1].download_button(
        "下載分析寬表 CSV（每個 run 一列）",
        csv_bytes(wide_rows),
        file_name="recipe_comparison_wide.csv",
        mime="text/csv",
    )


def _database_identity(database: Path) -> str:
    try:
        created_ns = database.stat().st_ctime_ns
    except OSError:
        created_ns = 0
    return f"{database.resolve()}|{created_ns}"


def _selection_state(database: Path) -> set[int]:
    """Return the selected latest-run IDs, resetting them when the database changes."""
    database_key = _database_identity(database)
    if st.session_state.get("selection_database") != database_key:
        st.session_state["selection_database"] = database_key
        st.session_state["selected_standardized_runs"] = []
    return {
        int(value)
        for value in st.session_state.get("selected_standardized_runs", [])
    }


def _save_selection(database: Path, run_ids: set[int]) -> None:
    st.session_state["selection_database"] = _database_identity(database)
    st.session_state["selected_standardized_runs"] = sorted(run_ids)


def _run_label(run: dict[str, object]) -> str:
    return (
        f"{run.get('recipe_code') or '無 Recipe'} ｜ "
        f"{run.get('experiment_id') or '無 Experiment ID'} ｜ "
        f"{run.get('tool_id') or '無機台'} / {run.get('chamber') or '無腔體'}"
    )


def _open_selected_source(detail: dict[str, object], tab: str, button_key: str) -> None:
    location = detail_source_location(detail, tab)
    run = cast(dict[str, object], detail["_run"])
    if location is None:
        st.info("這份實驗沒有記錄此分頁的來源連結。")
        return
    source_path = Path(
        str(location.get("source_path") or run.get("_source_path") or "")
    )
    imported_sha256 = str(location.get("sha256") or run.get("_sha256") or "")
    sync = _source_sync(source_path, imported_sha256)
    relative_path = str(location.get("relative_path") or run.get("relative_path") or "")
    st.caption(
        f"原始位置：{relative_path} › {location['sheet']}!{location['cell']}"
    )
    with st.expander("複製原始 Excel 路徑"):
        st.code(str(source_path), language=None)
    if sync.status != "synchronized":
        st.warning(f"{sync.message} 請重新匯入後再開啟，避免看到不同版本。")
    if st.button(
        f"在原始 Excel 開啟 {tab}",
        key=button_key,
        disabled=sync.status != "synchronized",
    ):
        try:
            open_excel_at_cell(source_path, location["sheet"], location["cell"])
            st.toast(f"已開啟 {location['sheet']}!{location['cell']}")
        except (FileNotFoundError, OSError, ValueError) as exc:
            st.error(f"無法開啟 Excel：{exc}")


def _render_other_source_results(database: Path, query: str) -> None:
    """Show a raw-search fallback for every layout that was successfully imported."""
    if not query.strip():
        return
    total = source_sheet_count(database, query)
    if not total:
        return
    st.divider()
    st.subheader("同分頁資料庫快照")
    st.success(f"找到 {total} 個相關工作表。")
    st.caption(
        "這裡保留非標準格式、尚未配對或只有單一分頁的資料。"
        "找到來源不代表已自動放進 X/Y 分析。"
    )
    sources = search_source_sheets(database, query, limit=200)
    st.dataframe(
        pd.DataFrame(
            [
                {
                    "檔案": item.get("relative_path"),
                    "分頁": item.get("sheet_name"),
                    "資料區塊": item.get("block_count"),
                    "已辨識欄位值": item.get("field_count"),
                }
                for item in sources
            ]
        ),
        **_stretch_kwargs(st.dataframe),
        hide_index=True,
        height=min(420, 84 + len(sources) * 35),
    )
    if total > len(sources):
        st.caption(f"共有 {total} 個分頁；目前先顯示前 {len(sources)} 個，請增加關鍵字縮小範圍。")
    by_sheet = {int(item["_sheet_id"]): item for item in sources}
    sheet_id = st.selectbox(
        "查看一份其他來源",
        list(by_sheet),
        format_func=lambda value: (
            f"{by_sheet[int(value)]['relative_path']} › {by_sheet[int(value)]['sheet_name']}"
        ),
        key="other_source_sheet",
    )
    source = by_sheet[int(sheet_id)]
    try:
        window = database_sheet_window(
            database,
            str(source["relative_path"]),
            int(source["version_number"]),
            str(source["sheet_name"]),
            [str(source.get("first_cell") or "A1")],
            maximum_rows=80,
            maximum_columns=30,
        )
        st.dataframe(
            style_source_window(window),
            **_stretch_kwargs(st.dataframe),
            height=min(760, 120 + len(window.frame) * 34),
        )
        st.caption(window.note)
    except (KeyError, OSError, ValueError) as exc:
        st.info(f"此分頁沒有可重建的資料區塊，但仍可開啟原始 Excel：{exc}")
    source_path = Path(str(source.get("_source_path") or ""))
    sync = _source_sync(source_path, str(source.get("_sha256") or ""))
    st.caption(
        f"原始位置：{source.get('relative_path')} › "
        f"{source.get('sheet_name')}!{source.get('first_cell') or 'A1'}"
    )
    if sync.status != "synchronized":
        st.warning(f"{sync.message} 請重新匯入後再開啟，避免看到不同版本。")
    if st.button("在原始 Excel 開啟這份資料", disabled=sync.status != "synchronized"):
        try:
            open_excel_at_cell(
                source_path,
                str(source["sheet_name"]),
                str(source.get("first_cell") or "A1"),
            )
        except (FileNotFoundError, OSError, ValueError) as exc:
            st.error(f"無法開啟 Excel：{exc}")


def _render_code_source_page(
    database: Path,
    source: dict[str, Any],
    *,
    key_prefix: str,
) -> None:
    """Render one indexed source page without exposing internal trace fields."""
    status = str(source.get("review_status") or "available")
    if status == "linked":
        st.success("此來源已和 Main 關係連結。")
    elif status == "review_required":
        st.warning("同一 code 有多個來源或內容衝突；全部保留供核對，目前不自動選定。")
    else:
        st.info("已由 Recipe code 找到來源；沒有 Main 也可以直接查看。")
    relative_path = str(source.get("relative_path") or "")
    sheet_name = str(source.get("sheet_name") or "")
    source_cell = str(source.get("source_cell") or "A1")
    st.caption(f"原始位置：{relative_path} › {sheet_name}!{source_cell}")
    try:
        window = database_sheet_window(
            database,
            relative_path,
            int(source.get("_version_number") or 0),
            sheet_name,
            [source_cell],
            maximum_rows=120,
            maximum_columns=35,
        )
        st.dataframe(
            style_source_window(window),
            **_stretch_kwargs(st.dataframe),
            height=min(820, 120 + len(window.frame) * 34),
        )
        st.caption(window.note)
    except (KeyError, OSError, ValueError) as exc:
        st.info(f"此頁仍可開啟原始 Excel，但目前沒有可重建的網格：{exc}")
    source_path = Path(str(source.get("_source_path") or ""))
    with st.expander("複製原始 Excel 路徑"):
        st.code(str(source_path), language=None)
    if st.button("檢查同步並在 Excel 開啟", key=f"{key_prefix}_open"):
        sync = _source_sync(source_path, str(source.get("_sha256") or ""))
        if sync.status != "synchronized":
            st.warning(f"{sync.message} 請重新匯入後再開啟，避免看到不同版本。")
        else:
            try:
                open_excel_at_cell(source_path, sheet_name, source_cell)
                st.toast(f"已開啟 {sheet_name}!{source_cell}")
            except (FileNotFoundError, OSError, ValueError) as exc:
                st.error(f"無法開啟 Excel：{exc}")


def _render_code_main_detail(
    database: Path,
    main_entries: list[dict[str, Any]],
    *,
    recipe_code_key: str,
) -> None:
    """Show optional Main enrichment while keeping it out of the lookup prerequisite."""
    st.subheader("Main 補充資訊（有資料才顯示）")
    st.dataframe(
        pd.DataFrame(
            [
                {
                    "Experiment ID": item.get("experiment_id"),
                    "RCP code": item.get("recipe_code"),
                    "node": item.get("node"),
                    "lot ID": item.get("lot_id"),
                    "wafer ID": item.get("wafer_id"),
                    "stage": item.get("stage"),
                    "layer": item.get("layer"),
                    "tool model": item.get("tool_model"),
                    "tool version": item.get("tool_version"),
                    "tool ID": item.get("tool_id"),
                    "chamber": item.get("chamber"),
                }
                for item in main_entries
            ]
        ),
        **_stretch_kwargs(st.dataframe),
        hide_index=True,
        height=min(420, 84 + len(main_entries) * 35),
    )
    by_run = {int(item["_run_id"]): item for item in main_entries}
    run_id = int(
        st.selectbox(
            "查看一筆 Main 實驗",
            list(by_run),
            format_func=lambda value: (
                f"{by_run[int(value)].get('experiment_id') or '無 Experiment ID'} ｜ "
                f"{by_run[int(value)].get('tool_id') or '無機台'} / "
                f"{by_run[int(value)].get('chamber') or '無腔體'}"
            ),
            key=f"code_main_{recipe_code_key}",
        )
    )
    selected = _selection_state(database)
    if st.button(
        "加入 X/Y 選取清單" if run_id not in selected else "已在 X/Y 選取清單",
        disabled=run_id in selected,
        key=f"code_add_run_{recipe_code_key}_{run_id}",
    ):
        _save_selection(database, selected | {run_id})
        st.rerun()
    detail = standardized_run_detail(database, run_id)
    sections = detail_sections(detail)
    labels = {str(item["key"]): str(item["label"]) for item in sections}
    for integrated_key in ("main", "tool model", "tool RCP", "log", "data"):
        if integrated_key in labels:
            labels[integrated_key] = integrated_key
    st.subheader("標準模板內容")
    tab = st.radio(
        "查看分頁",
        list(labels),
        format_func=lambda value: labels[str(value)],
        horizontal=True,
        key=f"code_detail_{recipe_code_key}_{run_id}",
    )
    if str(tab).startswith("related:"):
        location = detail_source_location(detail, str(tab))
        if location is not None:
            window = database_sheet_window(
                database,
                str(location["relative_path"]),
                int(location["version_number"]),
                str(location["sheet"]),
                [str(location["cell"])],
                maximum_rows=100,
                maximum_columns=35,
            )
            st.dataframe(
                style_source_window(window),
                **_stretch_kwargs(st.dataframe),
                height=min(820, 120 + len(window.frame) * 34),
            )
    else:
        grid = detail_grid(detail, str(tab))
        if grid:
            st.dataframe(
                pd.DataFrame(grid),
                **_stretch_kwargs(st.dataframe),
                hide_index=True,
                height=min(700, 86 + len(grid) * 35),
            )
    _open_selected_source(
        detail,
        str(tab),
        f"code_open_main_{recipe_code_key}_{run_id}_{tab}",
    )


def _recipe_code_directory_page(database: Path) -> None:
    """Render the scalable Recipe-code-first workflow for heterogeneous Excel."""
    if not _count(database, "recipe_artifacts") and not _count(database, "standardized_runs"):
        _search_page(database)
        return
    st.header("搜尋實驗")
    st.caption(
        "先用完整 Recipe code 走索引查詢；不要求標準 Main，也不需要所有 Excel 格式一致。"
    )
    entered = st.text_input(
        "搜尋 Recipe code 或 main 資訊",
        value=str(st.session_state.get("recipe_code_input", "")),
        placeholder="輸入完整 code，例如 RCP-A-001",
    )
    if entered.strip() != str(st.session_state.get("recipe_code_input", "")).strip():
        st.session_state["recipe_code_input"] = entered.strip()
        st.session_state.pop("recipe_code_suggestions", None)

    with st.expander("只記得 code 開頭，列出少量候選"):
        with st.form("recipe_prefix_form"):
            prefix = st.text_input(
                "Recipe code 開頭",
                placeholder="至少輸入可縮小範圍的前綴",
            )
            find_prefix = st.form_submit_button("找候選 code")
        if find_prefix:
            st.session_state["recipe_code_suggestions"] = suggest_recipe_codes(
                database,
                prefix,
                limit=30,
            )
        suggestions = st.session_state.get("recipe_code_suggestions", [])
        if suggestions:
            by_key = {str(item["recipe_code_key"]): item for item in suggestions}
            suggestion_key = st.selectbox(
                "候選 Recipe code",
                list(by_key),
                format_func=lambda key: (
                    f"{by_key[key]['recipe_code']} ｜ {by_key[key]['source_count']} 個來源"
                ),
            )
            if st.button("查詢這個候選 code"):
                st.session_state["recipe_code_input"] = str(
                    by_key[str(suggestion_key)]["recipe_code"]
                )
                st.rerun()
        elif find_prefix:
            st.info("找不到此前綴；請確認拼字，或使用下方一般關鍵字搜尋。")

    query = entered.strip()
    if query:
        result = lookup_recipe_code(database, query, include_private=True)
        if not result["found"]:
            st.warning("找不到完全相同的 Recipe code。系統沒有用相似字串替你猜配對。")
        else:
            metrics = st.columns(2)
            metrics[0].metric("相關來源頁", int(result["source_count"]))
            metrics[1].metric("Main 補充紀錄", int(result["main_entry_count"]))
            sources = cast(list[dict[str, Any]], result["sources"])
            if sources:
                st.subheader("Recipe code 相關來源")
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "檔案": item.get("relative_path"),
                                "分頁": item.get("sheet_name"),
                                "內容角色": item.get("artifact_type"),
                                "狀態": {
                                    "linked": "已連結",
                                    "review_required": "待確認",
                                    "available": "可查看",
                                }.get(str(item.get("review_status")), "可查看"),
                                "資料區塊": item.get("block_count"),
                            }
                            for item in sources
                        ]
                    ),
                    **_stretch_kwargs(st.dataframe),
                    hide_index=True,
                    height=min(420, 84 + len(sources) * 35),
                )
                source_index = int(
                    st.selectbox(
                        "查看一份來源",
                        list(range(len(sources))),
                        format_func=lambda index: (
                            f"{sources[int(index)].get('relative_path')} › "
                            f"{sources[int(index)].get('sheet_name')}"
                        ),
                        key=f"code_source_{result['recipe_code_key']}",
                    )
                )
                _render_code_source_page(
                    database,
                    sources[source_index],
                    key_prefix=f"code_source_{result['recipe_code_key']}_{source_index}",
                )
            else:
                st.info("此 code 目前只有 Main 索引，尚未找到獨立來源頁。")
            main_entries = cast(list[dict[str, Any]], result["main_entries"])
            if main_entries:
                _render_code_main_detail(
                    database,
                    main_entries,
                    recipe_code_key=str(result["recipe_code_key"]),
                )
            else:
                st.caption("沒有 Main 不影響來源查詢；Main 僅在存在時補充實驗與機台資訊。")

    with st.expander("沒有完整 Recipe code：改用檔名、分頁或內容關鍵字"):
        fallback = st.text_input("想找什麼？", key="code_fallback_keyword")
        if fallback.strip():
            _render_other_source_results(database, fallback)


def _standardized_search_page(database: Path) -> None:
    """Render the Main directory and a non-standard worksheet fallback together."""
    if standardized_run_count(database) == 0:
        _search_page(database)
        return
    st.header("搜尋實驗")
    st.caption(
        "Main 會成為 Recipe code 目錄；相關 Recipe／Data 可以位於其他單頁 Excel。"
    )
    query = st.text_input(
        "搜尋 Recipe code 或 main 資訊",
        placeholder="例如 RCP-A、實驗編號、Lot、Wafer、機台或單頁 Excel 檔名",
    )
    result_count = standardized_run_count(database, query)
    results: list[dict[str, Any]] = []
    if result_count:
        page_size = 300
        page_count = (result_count + page_size - 1) // page_size
        page_number = 1
        if page_count > 1:
            page_number = int(
                st.number_input(
                    "結果頁",
                    min_value=1,
                    max_value=page_count,
                    value=1,
                    step=1,
                    help=f"共有 {result_count} 筆；每頁顯示 {page_size} 筆。",
                )
            )
        results = search_standardized_runs(
            database,
            query,
            limit=page_size,
            offset=(page_number - 1) * page_size,
        )
        selected_ids = _selection_state(database)
        table_rows = [
            {
                "選取": int(item["_run_id"]) in selected_ids,
                "Experiment ID": item.get("experiment_id") or "",
                "RCP code": item.get("recipe_code") or "",
                "node": item.get("node") or "",
                "lot ID": item.get("lot_id") or "",
                "wafer ID": item.get("wafer_id") or "",
                "stage": item.get("stage") or "",
                "layer": item.get("layer") or "",
                "tool model": item.get("tool_model") or "",
                "tool version": item.get("tool_version") or "",
                "tool ID": item.get("tool_id") or "",
                "chamber": item.get("chamber") or "",
                "_run_id": int(item["_run_id"]),
            }
            for item in results
        ]
        page_note = f"；目前第 {page_number}/{page_count} 頁" if page_count > 1 else ""
        st.success(
            f"Main 目錄找到 {result_count} 個 code／實驗{page_note}；"
            f"已選 {len(selected_ids)} 筆準備匯出。"
        )
        edited = st.data_editor(
            pd.DataFrame(table_rows),
            **_stretch_kwargs(st.data_editor),
            height=min(560, 84 + len(table_rows) * 35),
            hide_index=True,
            disabled=[
                "Experiment ID", "RCP code", "node", "lot ID", "wafer ID", "stage",
                "layer", "tool model", "tool version", "tool ID", "chamber",
            ],
            column_config={
                "選取": st.column_config.CheckboxColumn("選取", help="勾選後加入 X/Y 匯出清單"),
                "_run_id": None,
            },
            key="standardized_search_results",
        )
        action_columns = st.columns([1, 1, 3])
        if action_columns[0].button("更新選取清單", type="primary"):
            visible_ids = {int(row["_run_id"]) for row in table_rows}
            checked_ids = {
                int(row["_run_id"])
                for _, row in edited.iterrows()
                if bool(row["選取"])
            }
            _save_selection(database, (selected_ids - visible_ids) | checked_ids)
            st.rerun()
        if action_columns[1].button("清空全部選取", disabled=not selected_ids):
            _save_selection(database, set())
            st.rerun()

        by_id = {int(item["_run_id"]): item for item in results}
        run_id = st.selectbox(
            "查看一個 Recipe code／實驗",
            list(by_id),
            format_func=lambda value: _run_label(by_id[int(value)]),
        )
        detail = standardized_run_detail(database, int(run_id))
        counts = cast(dict[str, int], detail["counts"])
        summary_columns = st.columns(4)
        summary_columns[0].metric("Recipe steps", counts["recipe_steps"])
        summary_columns[1].metric("可用 Recipe 數值", counts["numeric_x"])
        summary_columns[2].metric("TEM 原始數值點", counts["numeric_y_points"])
        summary_columns[3].metric("跨檔相關來源", counts.get("related_sources", 0))

        st.subheader("標準模板內容")
        st.caption("從 Main 目錄查看同檔分頁或已配對的單頁 Recipe／Data Excel。")
        sections = detail_sections(detail)
        labels = {str(item["key"]): str(item["label"]) for item in sections}
        for integrated_key in ("main", "tool model", "tool RCP", "log", "data"):
            if integrated_key in labels:
                labels[integrated_key] = integrated_key
        tab = st.radio(
            "查看分頁",
            list(labels),
            format_func=lambda value: labels[str(value)],
            horizontal=True,
            key=f"detail_tab_{run_id}",
        )
        if str(tab).startswith("related:"):
            location = detail_source_location(detail, str(tab))
            source = next(
                item
                for item in detail.get("related_sources", [])
                if int(item["artifact_id"]) == int(str(tab).split(":", 1)[1])
            )
            if source.get("review_status") in {"confirmed", "approved"}:
                st.success(f"已連結：{source.get('match_reason') or 'Recipe code 精確相符'}")
            else:
                st.warning(
                    "這是待確認候選，不會自動進入 X/Y 匯出。"
                    f"原因：{source.get('match_reason') or '配對證據不足'}"
                )
            if location is not None:
                try:
                    window = database_sheet_window(
                        database,
                        str(location["relative_path"]),
                        int(location["version_number"]),
                        str(location["sheet"]),
                        [str(location["cell"])],
                        maximum_rows=100,
                        maximum_columns=35,
                    )
                    st.dataframe(
                        style_source_window(window),
                        **_stretch_kwargs(st.dataframe),
                        height=min(820, 120 + len(window.frame) * 34),
                    )
                    st.caption(window.note)
                except (KeyError, OSError, ValueError) as exc:
                    st.info(f"無法重建此資料區塊的網格：{exc}")
        else:
            grid = detail_grid(detail, str(tab))
            if grid:
                st.dataframe(
                    pd.DataFrame(grid),
                    **_stretch_kwargs(st.dataframe),
                    hide_index=True,
                    height=min(700, 86 + len(grid) * 35),
                )
            else:
                st.info("這個資料角色目前沒有內容；系統不會用附近數值補成假資料。")
        _open_selected_source(detail, str(tab), f"open_source_{run_id}_{tab}")
        st.caption("畫面固定顯示資料庫匯入版本；原始 Excel 修改後必須重新匯入。")
    elif query.strip():
        st.info("Main 目錄沒有符合項目；正在下方搜尋所有非標準與單頁 Excel。")

    _render_other_source_results(database, query)
    if not result_count and query.strip() and not source_sheet_count(database, query):
        st.info("找不到符合資料。請縮短關鍵字，或先到『匯入資料』重新匯入。")
    elif not result_count and not query.strip():
        st.info("請輸入 Recipe code、檔名或資料中的關鍵字，搜尋所有已匯入 Excel。")


def _xy_export_page(database: Path) -> None:
    """Render the selected-run X/Y workflow and one-click ML package export."""
    st.header("選取與匯出")
    st.caption("選實驗、指定 Recipe 輸入為 X、TEM／量測結果為 Y，再下載一個分析資料包。")
    selected_ids = _selection_state(database)
    current_runs = selected_standardized_runs(database, sorted(selected_ids))
    current_by_id = {int(item["_run_id"]): item for item in current_runs}
    valid_ids = selected_ids & set(current_by_id)
    if valid_ids != selected_ids:
        _save_selection(database, valid_ids)
    if not valid_ids:
        st.info("尚未選取實驗。請先到『搜尋實驗』勾選要交給分析軟體的原始資料。")
        return

    selected_runs = [current_by_id[run_id] for run_id in sorted(valid_ids)]
    st.subheader(f"1. 已選實驗（{len(selected_runs)} 筆）")
    st.dataframe(
        pd.DataFrame(
            [
                {
                    "Experiment ID": item.get("experiment_id"),
                    "RCP code": item.get("recipe_code"),
                    "node": item.get("node"),
                    "lot ID": item.get("lot_id"),
                    "wafer ID": item.get("wafer_id"),
                    "tool model": item.get("tool_model"),
                    "tool version": item.get("tool_version"),
                    "tool ID": item.get("tool_id"),
                    "chamber": item.get("chamber"),
                }
                for item in selected_runs
            ]
        ),
        **_stretch_kwargs(st.dataframe),
        hide_index=True,
        height=min(420, 84 + len(selected_runs) * 35),
    )
    if st.button("清空並重新選擇"):
        _save_selection(database, set())
        st.session_state["main_navigation"] = "搜尋實驗"
        st.rerun()

    catalog = xy_variable_catalog(database, sorted(valid_ids))
    x_items = {str(item["key"]): item for item in catalog["x"]}
    y_items = {str(item["key"]): item for item in catalog["y"]}
    if not x_items or not y_items:
        st.warning("所選實驗尚未同時具備數值 Recipe 參數與數值 TEM／量測結果。")
        return

    st.subheader("2. 指定 X 與 Y")
    selectors = st.columns(2)
    selected_x = selectors[0].multiselect(
        "X：Recipe 輸入參數",
        list(x_items),
        format_func=lambda key: x_items[str(key)]["label"],
        help="同一參數在不同 step 或不同單位會維持不同欄位。",
    )
    selected_y = selectors[1].multiselect(
        "Y：TEM／量測結果",
        list(y_items),
        format_func=lambda key: y_items[str(key)]["label"],
        help="TEM 多個點會保留在原始長表；機器學習寬表則先在每個 run 內聚合。",
    )
    method = st.selectbox(
        "同一實驗有多個 Y 點時",
        list(Y_AGGREGATIONS),
        format_func=lambda value: Y_AGGREGATIONS[str(value)],
        help="預設中位數較不容易被單一極端點拉動；原始點不會被刪除。",
    )
    if not selected_x or not selected_y:
        st.info("請至少選一個 X 和一個 Y。系統不補值、不猜測修正，也不把 TEM 點誤當成獨立實驗。")
        return

    package_signature = (
        str(database.resolve()),
        tuple(sorted(valid_ids)),
        tuple(str(value) for value in selected_x),
        tuple(str(value) for value in selected_y),
        str(method),
    )
    if st.button("建立預覽與下載", type="primary"):
        with st.spinner("正在整理所選原始資料與 X/Y 寬表……"):
            package = build_xy_export(
                database,
                sorted(valid_ids),
                [str(value) for value in selected_x],
                [str(value) for value in selected_y],
                y_aggregation=str(method),
            )
            st.session_state["xy_export_signature"] = package_signature
            st.session_state["xy_export_package"] = package
            st.session_state["xy_export_zip"] = xy_export_zip(package)
    if st.session_state.get("xy_export_signature") != package_signature:
        st.info("選好後按『建立預覽與下載』；系統只會在這時整理大量原始點。")
        return
    package = cast(dict[str, Any], st.session_state["xy_export_package"])
    for warning in package["warnings"]:
        st.warning(str(warning))
    st.subheader("3. 預覽並下載")
    st.dataframe(
        pd.DataFrame(package["wide"]),
        **_stretch_kwargs(st.dataframe),
        hide_index=True,
        height=min(500, 84 + len(package["wide"]) * 35),
    )
    st.caption(
        "META__ 是識別欄位；X__ 是 Recipe 輸入；Y__ 是每個獨立 run 的量測結果。"
        "缺值保持空白。"
    )
    with st.expander("核對被選取的 X/Y 原始點"):
        raw_rows = cast(list[dict[str, object]], package["raw_long"])
        st.dataframe(
            pd.DataFrame(raw_rows[:500]),
            **_stretch_kwargs(st.dataframe),
            hide_index=True,
            height=min(520, 84 + min(len(raw_rows), 500) * 35),
        )
        if len(raw_rows) > 500:
            st.caption(f"畫面先顯示前 500／{len(raw_rows)} 筆；下載檔仍包含全部原始點。")
        st.caption("同一 Y 的所有 sample／site 會依所選方式在每個 run 內聚合；原始脈絡完整保留於下載長表。")
    st.download_button(
        "下載 X/Y 分析資料包 (.zip)",
        st.session_state["xy_export_zip"],
        file_name="selected_experiment_xy_package.zip",
        mime="application/zip",
        type="primary",
    )
    with st.expander("資料包內容"):
        st.write(
            "ml_xy_wide.csv：公司機器學習軟體使用的一 run 一列資料；"
            "selected_raw_long.csv：所有被選 X/Y 的原始值與 Excel 位置；"
            "variable_dictionary.csv：欄位、單位與聚合方式；README.txt：使用說明。"
        )


def _import_page(database: Path) -> None:
    st.header("匯入 Excel")
    st.write("選擇資料夾後按一次匯入即可。已匯入且內容未改變的檔案會自動跳過。")
    folder = Path(st.text_input("Excel 資料夾", "internal_input"))
    if st.button("開始匯入", type="primary"):
        if not folder.exists() or not folder.is_dir():
            st.error("找不到資料夾，請確認路徑。")
            return
        try:
            with st.spinner("正在檢查與匯入，其他使用者仍可查詢既有資料……"):
                result, report = import_directory(folder, database)
        except (OSError, ValueError) as exc:
            st.error(f"匯入未執行：{exc}")
            return
        _save_selection(database, set())
        st.success("匯入完成")
        columns = st.columns(4)
        columns[0].metric("Recipe code 來源頁", report.get("cross_file_source_pages", 0))
        columns[1].metric("Main 補充紀錄", report.get("standardized_runs", 0))
        columns[2].metric("已確認關聯", report.get("cross_file_confirmed_links", 0))
        columns[3].metric("待確認關聯", report.get("cross_file_review_links", 0))
        technical = st.columns(4)
        technical[0].metric("新增檔案版本", report["new_versions"])
        technical[1].metric("未變更、已跳過", report["skipped_files"])
        technical[2].metric("保留的欄位值", report["fields"])
        technical[3].metric("資料提醒", report["warnings"])
        if report.get("reprocessed_files"):
            st.info(
                f"已替 {report['reprocessed_files']} 份舊版 Main 快照建立新版目錄解析；"
                "原始檔內容與版本沒有被改寫。"
            )
        type_warnings = [issue for issue in result["issues"] if issue.get("type") == "type_mismatch"]
        if type_warnings:
            st.warning(
                f"有 {len(type_warnings)} 個欄位原本預期是數字，但實際為文字。"
                "資料已保留並匯入，沒有自動修改。"
            )
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "檔案": issue.get("file"),
                            "工作表": issue.get("sheet"),
                            "儲存格": issue.get("cell_coordinate"),
                            "變數": issue.get("field_name"),
                            "提醒": "預期數字，實際為文字；原始值已保留",
                        }
                        for issue in type_warnings
                    ]
                ),
                **_stretch_kwargs(st.dataframe),
                hide_index=True,
            )


def _review_page(database: Path) -> None:
    st.header("直接確認或修正")
    st.write(
        "先搜尋並選擇工作表，再直接修改標準欄位、標準值或單位。"
        "原始欄位與原始值只供核對，永遠不會被這裡覆蓋。"
    )
    search = st.text_input(
        "先找要修正的欄位或內容",
        placeholder="例如 N2、Top CD、Recipe 名稱或結論文字",
    )
    if not search.strip():
        st.info("請先輸入關鍵字，避免一次載入太多資料。")
        return
    related_text = st.text_input(
        "同分頁相關字（可留空）",
        placeholder="只保留同一工作表同時含有此字的資料",
        key="review_related_text",
    )
    records = query_fields(
        database,
        text=search,
        related_text=related_text,
        limit=20000,
    )
    if not records:
        if _count(database, "standardized_runs"):
            st.info(
                "標準五分頁資料目前以來源 Excel 為正式來源：請在「Recipe 比較」開啟原始儲存格，"
                "修正 Excel 後重新匯入；系統會建立新版本並保留舊版追溯紀錄。"
            )
        else:
            st.info("找不到符合的工作表。")
        return
    sheet_keys = list(dict.fromkeys(_sheet_key(record) for record in records))
    selected_key = st.selectbox(
        "選擇要修正的工作表",
        sheet_keys,
        format_func=lambda key: f"{key[0]}  ›  {key[2]}（資料庫 v{key[1]}）",
        key="review_sheet",
    )
    selected = [record for record in records if _sheet_key(record) == selected_key]
    st.caption(
        "表格保留同一命中資料列的上下文。只勾選「儲存」的列才會寫回資料庫。"
    )

    editor_rows = []
    for item in selected[:1000]:
        editor_rows.append(
            {
                "儲存": False,
                "field_id": int(item["id"]),
                "Excel 列": item["source_row"],
                "儲存格": item["cell_coordinate"],
                "原始欄位": item["raw_field_name"],
                "原始值": item["raw_value"],
                "標準欄位": item["normalized_field_name"],
                "標準值": item["normalized_value"],
                "單位": item["normalized_unit"] or "",
                "備註": "",
                "_expected_name": item["normalized_field_name"] or "",
                "_expected_value": item["normalized_value"] or "",
                "_expected_unit": item["normalized_unit"] or "",
            }
        )
    editor = st.data_editor(
        pd.DataFrame(editor_rows),
        **_stretch_kwargs(st.data_editor),
        height=540,
        hide_index=True,
        disabled=["Excel 列", "儲存格", "原始欄位", "原始值"],
        column_config={
            "儲存": st.column_config.CheckboxColumn(
                "儲存",
                help="只有勾選的列會套用修改",
                default=False,
            ),
            "field_id": None,
            "_expected_name": None,
            "_expected_value": None,
            "_expected_unit": None,
            "Excel 列": st.column_config.NumberColumn(width="small"),
            "儲存格": st.column_config.TextColumn(width="small"),
            "原始欄位": st.column_config.TextColumn(width="medium"),
            "原始值": st.column_config.TextColumn(width="large"),
            "標準欄位": st.column_config.TextColumn(width="medium"),
            "標準值": st.column_config.TextColumn(width="large"),
            "單位": st.column_config.TextColumn(width="small"),
            "備註": st.column_config.TextColumn(width="medium"),
        },
        key=f"inline_review_{selected_key}",
    )
    reviewer = st.text_input("確認者姓名或代號", "local_user")
    chosen = editor[editor["儲存"]]
    if st.button(
        f"儲存勾選的 {len(chosen)} 筆修改",
        type="primary",
        disabled=chosen.empty or not reviewer.strip(),
    ):
        edits = [
            {
                "field_id": row["field_id"],
                "expected_name": row["_expected_name"],
                "expected_value": row["_expected_value"],
                "expected_unit": row["_expected_unit"],
                "normalized_name": row["標準欄位"],
                "normalized_value": row["標準值"],
                "normalized_unit": row["單位"],
                "reviewer_note": row["備註"],
            }
            for _, row in chosen.iterrows()
        ]
        summary = apply_inline_edits(database, edits, reviewer.strip())
        st.success(
            f"完成：更新 {summary['updated']}、未變更 {summary['unchanged']}、"
            f"資料已被他人更新 {summary['conflicts']}、無效 {summary['invalid']}。"
        )

    with st.expander("大量離線校正 CSV（進階）"):
        st.caption("只有一次需要處理大量欄位時才使用；一般更正不需要下載 CSV。")
        if st.button("準備確認表", key="prepare_review_csv"):
            review_path = export_review(
                database, Path("output/review_export.csv"), search
            )
            st.session_state["review_bytes"] = review_path.read_bytes()
        if "review_bytes" in st.session_state:
            st.download_button(
                "下載確認表 CSV",
                st.session_state["review_bytes"],
                "review_export.csv",
                "text/csv",
            )
        uploaded = st.file_uploader(
            "上傳修改完成的確認表",
            type=["csv"],
            key="advanced_review_upload",
        )
        confirmed = st.checkbox(
            "我確認要將 CSV 修改寫入資料庫",
            key="advanced_review_confirmed",
        )
        if st.button(
            "套用 CSV 修改",
            disabled=uploaded is None or not confirmed,
            key="apply_review_csv",
        ):
            assert uploaded is not None
            with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as stream:
                stream.write(uploaded.getvalue())
                temporary = Path(stream.name)
            try:
                summary = apply_review(database, temporary, reviewer)
                st.success(
                    f"完成：更新 {summary['updated']}、確認 {summary['approved']}、"
                    f"略過 {summary['skipped']}、無效 {summary['invalid']}。"
                )
            finally:
                temporary.unlink(missing_ok=True)


def _system_page(database: Path) -> None:
    st.header("系統資訊")
    columns = st.columns(5)
    for column, (label, table) in zip(
        columns,
        [("檔案版本", "workbook_versions"), ("工作表", "sheets"),
         ("資料區塊", "detected_blocks"), ("欄位值", "extracted_fields"),
         ("圖片", "image_metadata")],
    ):
        column.metric(label, _count(database, table))
    with connect_database(database, readonly=True) as connection:
        imports = pd.read_sql_query(
            "SELECT started_at AS 開始時間,completed_at AS 完成時間,status AS 狀態,"
            "input_path AS 資料夾,report_json FROM import_runs ORDER BY id DESC LIMIT 20",
            connection,
        )
        issues = pd.read_sql_query(
            "SELECT issue_type AS 類型,file_name AS 檔案,message AS 說明,severity AS 等級 "
            "FROM validation_issues WHERE resolved_at IS NULL ORDER BY id DESC LIMIT 200",
            connection,
        )
    st.subheader("最近匯入")
    if not imports.empty:
        imports["摘要"] = imports["report_json"].map(
            lambda value: json.loads(value) if value else {}
        )
        st.dataframe(
            imports.drop(columns=["report_json"]),
            **_stretch_kwargs(st.dataframe),
            hide_index=True,
        )
    st.subheader("尚未處理的提醒")
    st.dataframe(issues, **_stretch_kwargs(st.dataframe), hide_index=True)
    with st.expander("多人使用與技術設定"):
        st.markdown(
            "目前使用 SQLite WAL：多位使用者可同時查詢，匯入採單一寫入交易。"
            "請由一台固定電腦執行本服務，其他同事透過瀏覽器使用；不要讓每台電腦直接開啟"
            "網路磁碟上的 SQLite。當寫入頻繁或需要多台服務主機時，應升級 PostgreSQL。"
        )


def main() -> None:
    st.set_page_config(page_title="Recipe 實驗資料查詢", layout="wide")
    st.title("Recipe 實驗資料查詢")
    st.caption("匯入各種版面的 Excel、先依 Recipe code 找原始資料；有可靠 run 關係時再選 X/Y 交給分析軟體。")
    with st.sidebar.expander("設定（通常不用改）"):
        database = Path(st.text_input("資料庫位置", "data/etch_data.db"))
    page = st.sidebar.radio(
        "功能",
        ["搜尋實驗", "選取與匯出", "匯入資料"],
        key="main_navigation",
    )
    if page == "匯入資料":
        _import_page(database)
        return
    if not database.exists():
        st.warning("目前還沒有資料庫。請先到『匯入資料』完成第一次匯入。")
        return
    _prepare_database(str(database.resolve()))
    if page == "搜尋實驗":
        _recipe_code_directory_page(database)
    else:
        _xy_export_page(database)


if __name__ == "__main__":
    main()
