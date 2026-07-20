from __future__ import annotations

from pathlib import Path
import sqlite3
import tempfile
import pandas as pd
import streamlit as st
from etch_data_tool.analysis import apply_review, available_variables, export_review, pivot_records, query_fields


def _table_count(database: Path, table: str) -> int:
    with sqlite3.connect(database) as connection:
        return int(connection.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0])


def _history(database: Path) -> pd.DataFrame:
    with sqlite3.connect(database) as connection:
        return pd.read_sql_query(
            "SELECT h.edited_at,h.reviewer,h.action,h.reviewer_note,ef.raw_field_name,"
            "ef.normalized_field_name,ef.cell_coordinate FROM field_edit_history h "
            "JOIN extracted_fields ef ON ef.id=h.field_id ORDER BY h.id DESC LIMIT 500", connection)


def main() -> None:
    st.set_page_config(page_title="Etch Data Explorer", layout="wide")
    st.title("實驗資料多維查詢與審查")
    st.caption("完全本機執行；圖片不做 OCR。任何自動欄位對應均需人工確認。")
    database = Path(st.sidebar.text_input("SQLite 資料庫", "data/etch_data.db"))
    if not database.exists():
        st.warning("找不到資料庫。請先執行 import 指令。")
        return
    page = st.sidebar.radio("功能", ["資料總覽", "多維搜尋與趨勢", "人工確認與回寫", "修改歷史"])
    if page == "資料總覽":
        columns = st.columns(5)
        for column, (label, table) in zip(columns, [("檔案版本","workbook_versions"),("工作表","sheets"),("區塊","detected_blocks"),("欄位值","extracted_fields"),("圖片","image_metadata")]):
            column.metric(label, _table_count(database, table))
        st.info("查詢單位是『來源檔案版本＋工作表＋區塊＋原始資料列』，可以追溯回 Excel。")
    elif page == "多維搜尋與趨勢":
        variables = available_variables(database)
        text = st.text_input("全文搜尋", placeholder="例如 N2、H2、站點名稱、Recipe 或結論關鍵字")
        selected = st.multiselect("限定變數（可多選）", variables)
        processes = st.multiselect("製程分類", ["FTV", "VB", "Unknown"])
        records = query_fields(database, text=text, variables=selected or None,
                               process_classes=processes or None)
        st.write(f"找到 {len(records)} 個欄位值")
        long_df = pd.DataFrame(records)
        st.dataframe(long_df, use_container_width=True, hide_index=True)
        wide_df = pd.DataFrame(pivot_records(records))
        if not wide_df.empty:
            st.subheader("同一來源列的多變數關係")
            st.dataframe(wide_df, use_container_width=True, hide_index=True)
            numeric = [name for name in wide_df.columns
                       if pd.to_numeric(wide_df[name], errors="coerce").notna().sum() >= 2]
            if len(numeric) >= 2:
                c1, c2, c3 = st.columns(3)
                x = c1.selectbox("X 變數", numeric)
                y = c2.selectbox("Y 變數", numeric, index=1)
                chart_type = c3.selectbox("圖表", ["散佈圖", "折線趨勢"])
                chart = wide_df.copy()
                chart[x] = pd.to_numeric(chart[x], errors="coerce")
                chart[y] = pd.to_numeric(chart[y], errors="coerce")
                chart = chart.dropna(subset=[x, y])
                if chart_type == "散佈圖": st.scatter_chart(chart, x=x, y=y, color="process_class")
                else: st.line_chart(chart.sort_values(x), x=x, y=y, color="process_class")
            else:
                st.warning("目前篩選結果不足兩個可比較的數值變數。先完成人工欄位映射，圖表會更有意義。")
    elif page == "人工確認與回寫":
        search = st.text_input("只匯出符合此關鍵字的欄位（留空代表全部）")
        review_path = Path("output/review_export.csv")
        export_review(database, review_path, search)
        st.download_button("下載人工確認 CSV", review_path.read_bytes(), "review_export.csv", "text/csv")
        st.markdown("請只修改 `proposed_*`、`action`、`reviewer_note`。action 使用 `keep`、`approve` 或 `update`。原始欄位不可修改。")
        uploaded = st.file_uploader("上傳修改完成的 review CSV", type=["csv"])
        reviewer = st.text_input("確認者", "local_user")
        confirmed = st.checkbox("我已確認這些修改應寫入資料庫，且保留原始值與修改紀錄")
        if st.button("套用修改", disabled=uploaded is None or not confirmed):
            assert uploaded is not None
            with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as stream:
                stream.write(uploaded.getvalue())
                temp_path = Path(stream.name)
            try:
                summary = apply_review(database, temp_path, reviewer)
                st.success(f"完成：{summary}")
            finally:
                temp_path.unlink(missing_ok=True)
    else:
        st.dataframe(_history(database), use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
