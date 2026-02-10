import pandas as pd
import re
import streamlit as st
from io import BytesIO

st.set_page_config(page_title="Excel 提取电话人名", page_icon="📄")

st.title("📄 Excel 提取工具")
st.write("从 Excel 第4列提取：`人名：电话` 或 `部门：人名：电话`（支持多个用逗号/分号分隔）")

uploaded_file = st.file_uploader("上传 Excel 文件（.xlsx）", type=["xlsx"])


# ================== 解析单条（核心逻辑：从右往左） ==================
def parse_item(item: str):
    if not item:
        return None

    s = item.strip().replace("：", ":")
    if not s:
        return None

    parts = [p.strip() for p in s.split(":") if p.strip()]
    if len(parts) < 2:
        return None

    phone = parts[-1]
    name = parts[-2]

    return name, phone


# ================== 从第4列提取 ==================
def extract_from_series(series: pd.Series) -> pd.DataFrame:
    rows = []

    for cell in series.dropna().astype(str):
        text = cell.strip()
        if not text:
            continue

        # 支持多个条目：逗号/分号（中英文）
        items = re.split(r"[，,；;]\s*", text)

        for item in items:
            item = item.strip()
            if not item:
                continue

            parsed = parse_item(item)
            if not parsed:
                continue

            name, phone = parsed
            rows.append({"电话": phone, "人名": name})

    out_df = pd.DataFrame(rows, columns=["电话", "人名"])

    # 去重（按 电话 + 人名）
    if not out_df.empty:
        out_df = out_df.drop_duplicates(subset=["电话", "人名"])

    return out_df


if uploaded_file:
    try:
        df = pd.read_excel(uploaded_file)

        if df.shape[1] < 4:
            st.error(f"该文件只有 {df.shape[1]} 列，无法读取第4列。")
            st.stop()

        result_df = extract_from_series(df.iloc[:, 3])

        st.success(f"处理完成：提取到 {len(result_df)} 条（已去重）。")
        st.dataframe(result_df, use_container_width=True)

        # 导出 Excel 到内存
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            result_df.to_excel(writer, index=False, sheet_name="结果")
        buffer.seek(0)

        st.download_button(
            label="⬇️ 下载结果 Excel",
            data=buffer,
            file_name="提取电话人名_去重.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        st.error(f"处理失败：{e}")
