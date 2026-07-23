from __future__ import annotations

from pathlib import Path
import json
import tempfile
from typing import cast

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
from etch_data_tool.import_service import import_directory
from etch_data_tool.source_grid import (
    database_sheet_window,
    source_sync_state,
    style_source_window,
)


def _count(database: Path, table: str) -> int:
    allowed = {"workbook_versions", "sheets", "detected_blocks", "extracted_fields", "image_metadata"}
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
                width="stretch",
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
    sync = source_sync_state(source_path, str(first["sha256"]))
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
        st.dataframe(display, width="stretch", hide_index=True, height=280)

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
            width="stretch",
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
    with st.expander("進階技術資訊"):
        st.json(
            {
                "file_hash": first["sha256"],
                "file_version": first["version_number"],
                "imported_at": first.get("imported_at"),
                "source_sync": sync.status,
                "matched_blocks": sorted(
                    {str(item["block_key"]) for item in selected_query}
                ),
            }
        )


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
        width="stretch",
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


def _import_page(database: Path) -> None:
    st.header("匯入 Excel")
    st.write("選擇資料夾後按一次匯入即可。已匯入且內容未改變的檔案會自動跳過。")
    folder = Path(st.text_input("Excel 資料夾", "internal_input"))
    if st.button("開始匯入", type="primary"):
        if not folder.exists() or not folder.is_dir():
            st.error("找不到資料夾，請確認路徑。")
            return
        with st.spinner("正在檢查與匯入，其他使用者仍可查詢既有資料……"):
            result, report = import_directory(folder, database)
        st.success("匯入完成")
        columns = st.columns(4)
        columns[0].metric("新增版本", report["new_versions"])
        columns[1].metric("未變更、已跳過", report["skipped_files"])
        columns[2].metric("匯入欄位值", report["fields"])
        columns[3].metric("提醒", report["warnings"])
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
                width="stretch",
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
        width="stretch",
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
        st.dataframe(imports.drop(columns=["report_json"]), width="stretch", hide_index=True)
    st.subheader("尚未處理的提醒")
    st.dataframe(issues, width="stretch", hide_index=True)
    with st.expander("多人使用與技術設定"):
        st.markdown(
            "目前使用 SQLite WAL：多位使用者可同時查詢，匯入採單一寫入交易。"
            "請由一台固定電腦執行本服務，其他同事透過瀏覽器使用；不要讓每台電腦直接開啟"
            "網路磁碟上的 SQLite。當寫入頻繁或需要多台服務主機時，應升級 PostgreSQL。"
        )


def main() -> None:
    st.set_page_config(page_title="研發實驗資料查詢", layout="wide")
    st.title("研發實驗資料查詢")
    st.caption("簡單搜尋、查看相關變數、回到原始 Excel。")
    database = Path(st.sidebar.text_input("資料庫位置", "data/etch_data.db"))
    page = st.sidebar.radio(
        "功能",
        ["搜尋資料", "變數關係", "匯入資料", "確認與修正", "系統資訊"],
    )
    if page == "匯入資料":
        _import_page(database)
        return
    if not database.exists():
        st.warning("目前還沒有資料庫。請先到『匯入資料』完成第一次匯入。")
        return
    initialize_database(database)
    if page == "搜尋資料":
        _search_page(database)
    elif page == "變數關係":
        _relationship_page(database)
    elif page == "確認與修正":
        _review_page(database)
    else:
        _system_page(database)


if __name__ == "__main__":
    main()
