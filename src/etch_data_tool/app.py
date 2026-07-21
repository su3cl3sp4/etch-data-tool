from __future__ import annotations

from pathlib import Path
import json
import tempfile

import pandas as pd
import streamlit as st

from etch_data_tool.analysis import (
    apply_review,
    available_variables,
    export_review,
    pivot_records,
    query_fields,
)
from etch_data_tool.database import connect_database, initialize_database
from etch_data_tool.import_service import import_directory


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
    )


def _record_label(key: tuple[object, ...]) -> str:
    return f"{key[0]}  ›  {key[2]}  ›  第 {key[4]} 列"


def _search_page(database: Path) -> None:
    st.header("搜尋歷史資料")
    text = st.text_input(
        "想找什麼？",
        placeholder="例如：N2、H2、Recipe 名稱、站點、量測名稱或結論文字",
    )
    variables: list[str] | None = None
    processes: list[str] | None = None
    with st.expander("更多篩選條件"):
        variable_options = available_variables(database)
        variables = st.multiselect("只顯示這些變數", variable_options) or None
        processes = st.multiselect("製程分類", ["FTV", "VB", "Unknown"]) or None
    records = query_fields(database, text=text, variables=variables, process_classes=processes)
    if not records:
        st.info("目前沒有符合的資料。可嘗試縮短關鍵字或取消篩選條件。")
        return
    keys = list(dict.fromkeys(_record_key(record) for record in records))
    st.success(f"找到 {len(keys)} 筆相關來源列，共 {len(records)} 個欄位值。")
    selected_key = st.selectbox("選擇一筆資料查看", keys, format_func=_record_label)
    selected = [record for record in records if _record_key(record) == selected_key]
    first = selected[0]
    source_path = Path(str(first.get("input_path") or "")) / str(first["relative_path"])
    st.subheader("原始位置")
    c1, c2, c3 = st.columns(3)
    c1.text_input("原始 Excel", str(source_path), disabled=True)
    c2.text_input("工作表", str(first["sheet_name"]), disabled=True)
    c3.text_input("資料列", str(first["source_row"]), disabled=True)
    st.subheader("同一筆資料的相關變數")
    display = pd.DataFrame(
        [
            {
                "變數": item["normalized_field_name"],
                "原始欄名": item["raw_field_name"],
                "值": item["normalized_value"],
                "單位": item["normalized_unit"],
                "原始儲存格": item["cell_coordinate"],
                "狀態": "已確認" if item["review_status"] == "approved" else "待確認",
            }
            for item in selected
        ]
    )
    st.dataframe(display, width="stretch", hide_index=True)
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
    options = available_variables(database)
    selected = st.multiselect("選擇要比較的變數", options)
    if len(selected) < 2:
        st.info("請至少選擇兩個變數。")
        return
    records = query_fields(database, text=keyword, variables=selected)
    frame = pd.DataFrame(pivot_records(records))
    if frame.empty:
        st.info("這些變數目前沒有可共同比較的來源列。")
        return
    numeric = [
        name for name in selected
        if name in frame and pd.to_numeric(frame[name], errors="coerce").notna().sum() >= 2
    ]
    st.dataframe(
        frame[[name for name in ["source_file", "sheet_name", "source_row", *selected]
               if name in frame]],
        width="stretch",
        hide_index=True,
    )
    if len(numeric) < 2:
        st.warning("至少需要兩個具有兩筆以上數值的變數才能畫圖；文字與錯誤值仍保留在表格中。")
        return
    c1, c2, c3 = st.columns(3)
    x = c1.selectbox("X 軸", numeric)
    y = c2.selectbox("Y 軸", numeric, index=1)
    chart_type = c3.selectbox("圖表", ["散佈圖", "折線趨勢"])
    chart = frame.copy()
    chart[x] = pd.to_numeric(chart[x], errors="coerce")
    chart[y] = pd.to_numeric(chart[y], errors="coerce")
    chart = chart.dropna(subset=[x, y])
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
