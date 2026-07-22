from __future__ import annotations

from pathlib import Path
import json
import tempfile
from typing import cast

import pandas as pd
import streamlit as st

from etch_data_tool.analysis import (
    apply_review,
    display_field_name,
    export_review,
    field_matches_text,
    pivot_records,
    query_fields,
    recipe_steps_for_block,
    variable_statistics,
)
from etch_data_tool.database import connect_database, initialize_database
from etch_data_tool.import_service import import_directory
from etch_data_tool.source_grid import source_window, style_source_window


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
        st.info("輸入一個變數、分類、站點或文字；結果只會顯示真正命中的欄位。")
        return
    processes: list[str] | None = None
    with st.expander("縮小製程範圍（通常不需要）"):
        processes = st.multiselect("製程分類", ["FTV", "VB", "Unknown"]) or None
    records = query_fields(database, text=text, process_classes=processes)
    if not records:
        st.info("目前沒有符合的資料。可嘗試縮短關鍵字或取消製程篩選。")
        return
    matched = [record for record in records if field_matches_text(record, text)]
    keys = list(dict.fromkeys(_record_key(record) for record in matched))
    st.success(f"找到 {len(keys)} 筆來源列、{len(matched)} 個直接符合的儲存格。")
    selected_key = st.selectbox("選擇一筆資料查看", keys, format_func=_record_label)
    selected = [record for record in records if _record_key(record) == selected_key]
    selected_matches = [record for record in selected if field_matches_text(record, text)]
    first = selected[0]
    source_path = Path(str(first.get("input_path") or "")) / str(first["relative_path"])
    st.subheader("原始位置")
    c1, c2, c3 = st.columns(3)
    c1.text_input("原始 Excel", str(source_path), disabled=True)
    c2.text_input("工作表", str(first["sheet_name"]), disabled=True)
    c3.text_input("資料列", str(first["source_row"]), disabled=True)
    st.subheader("真正符合搜尋的欄位")
    display = pd.DataFrame(
        [
            {
                "欄位": display_field_name(item),
                "值": _preview_value(item["normalized_value"]),
                "單位": item["normalized_unit"],
                "原始儲存格": item["cell_coordinate"],
                "資料角色": "量測數值" if item.get("field_role") == "measure" else "分類／說明",
            }
            for item in selected_matches
        ]
    )
    st.dataframe(display, width="stretch", hide_index=True)
    if first.get("node_type") == "recipe_step":
        st.subheader("步驟內容")
        _render_step_card(
            {
                "node_label": first.get("node_label"),
                "source_row": first.get("source_row"),
                "fields": selected,
            }
        )
        steps = recipe_steps_for_block(
            database,
            str(first["relative_path"]),
            int(first["version_number"]),
            str(first["sheet_name"]),
            str(first["block_key"]),
        )
        if len(steps) > 1:
            with st.expander(f"查看同一流程的全部 {len(steps)} 個步驟"):
                for step in steps:
                    _render_step_card(step)
    st.subheader("原始 Excel 網格")
    try:
        window = source_window(
            source_path=source_path,
            sheet_name=str(first["sheet_name"]),
            source_row=int(first["source_row"]),
            focus_cells=[str(item["cell_coordinate"]) for item in selected_matches],
            block_start_row=int(first["block_start_row"]),
            block_end_row=int(first["block_end_row"]),
            block_start_column=int(first["block_start_column"]),
            block_end_column=int(first["block_end_column"]),
        )
        st.dataframe(style_source_window(window), width="stretch")
        st.caption(f"黃色是直接符合的儲存格。{window.note}")
    except (FileNotFoundError, KeyError, OSError, ValueError) as exc:
        st.warning(f"目前無法開啟原始 Excel 網格：{exc}")
        horizontal = {
            display_field_name(item): item["normalized_value"]
            for item in selected
            if item.get("field_role") == "measure"
        }
        if horizontal:
            st.dataframe(pd.DataFrame([horizontal]), width="stretch", hide_index=True)
    with st.expander("進階技術資訊"):
        st.json(
            {
                "file_hash": first["sha256"],
                "file_version": first["version_number"],
                "block_id": first["block_key"],
                "block_type": first["predicted_type"],
                "hierarchy_level": first["hierarchy_level"],
                "process_class": first.get("process_class") or "Unknown",
            }
        )


def _relationship_page(database: Path) -> None:
    st.header("比較變數關係與趨勢")
    keyword = st.text_input("先限定一個情境（可留空）", placeholder="例如 N2 或某個站點")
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
    records = query_fields(database, text=keyword, variables=selected)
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
        st.scatter_chart(chart, x=x, y=y, color="process_class")
    else:
        st.line_chart(chart.sort_values(x), x=x, y=y, color="process_class")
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
    st.header("確認或修正欄位")
    search = st.text_input("只處理含有此文字的資料（可留空）")
    if st.button("準備確認表"):
        review_path = export_review(database, Path("output/review_export.csv"), search)
        st.session_state["review_bytes"] = review_path.read_bytes()
    if "review_bytes" in st.session_state:
        st.download_button(
            "下載確認表 CSV", st.session_state["review_bytes"], "review_export.csv", "text/csv"
        )
    uploaded = st.file_uploader("上傳修改完成的確認表", type=["csv"])
    reviewer = st.text_input("確認者姓名或代號", "local_user")
    confirmed = st.checkbox("我確認要將這些修改寫入資料庫")
    if st.button("套用修改", disabled=uploaded is None or not confirmed):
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
