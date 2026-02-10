import pandas as pd
import re
import streamlit as st
from io import BytesIO

st.set_page_config(page_title="Excel 提取电话人名", page_icon="📄")

st.title("📄 Excel 提取工具")
st.write("从 Excel 第4列提取：`人名：电话` 或 `人名：电话,人名：电话`")

uploaded_file = st.file_uploader("上传 Excel 文件（.xlsx）", type=["xlsx"])

def extract_data(series):
    rows = []

    for v in series.dropna().astype(str):
        text = v.strip()
        if not text:
            continue

        parts = re.split(r"[，,；;]\s*", text)

        for part in parts:
            part = part.strip()
            if not part:
                continue

            if "：" in part:
                name, phone = part.split("：", 1)
            elif ":" in part:
                name, phone = part.split(":", 1)
            else:
                continue

            name = name.strip()
            phone = phone.strip()

            if name and phone:
                rows.append({"电话": phone, "人名": name})

    df_out = pd.DataFrame(rows, columns=["电话", "人名"])

    if not df_out.empty:
        df_out = df_out.drop_duplicates(subset=["电话", "人名"])

    return df_out


if uploaded_file:
    try:
        df = pd.read_excel(uploaded_file)

        if df.shape[1] < 4:
            st.error("Excel 列数不足，无法读取第4列")
            st.stop()

        result_df = extract_data(df.iloc[:, 3])

        st.success(f"处理完成，共 {len(result_df)} 条数据（已去重）")
        st.dataframe(result_df, use_container_width=True)

        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            result_df.to_excel(writer, index=False)
        buffer.seek(0)

        st.download_button(
            label="⬇️ 下载结果 Excel",
            data=buffer,
            file_name="提取电话人名_去重.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"处理失败：{e}")
