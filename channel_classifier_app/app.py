from __future__ import annotations

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from classifier import (
    DEFAULT_SUFFIXES,
    make_output_filename,
    process_workbook,
    workbook_metadata,
)


st.set_page_config(page_title="渠道名称自动归类", page_icon="🧩", layout="wide")

st.title("渠道名称自动归类")
st.caption("上传 Excel，自动提取共同主体名称，并生成一个只含文本值的新列。")

with st.expander("归类规则", expanded=False):
    st.markdown(
        """
        1. 去掉 `_Indirect Retailer`、`_BRA`、`_HSC` 等渠道后缀；
        2. 公司名称保留到“有限公司 / 有限责任公司 / 股份有限公司”为止，分公司和门店归入主体；
        3. 开启增强匹配后，名称中存在足够长的连续相同片段时，会归入同一主体；
        4. 通讯、科技、有限公司等通用词不会单独作为匹配依据。
        """
    )

uploaded_file = st.file_uploader("上传 Excel 文件", type=["xlsx", "xlsm"])

if uploaded_file is None:
    st.info("请上传一个 .xlsx 或 .xlsm 文件开始处理。")
    st.stop()

file_bytes = uploaded_file.getvalue()
if len(file_bytes) > 30 * 1024 * 1024:
    st.error("文件超过 30 MB，请拆分后再上传。")
    st.stop()

try:
    metadata = workbook_metadata(file_bytes)
except Exception as exc:
    st.error(f"无法读取该 Excel：{exc}")
    st.stop()

left, right = st.columns(2)
with left:
    sheet_name = st.selectbox("选择工作表", list(metadata))
with right:
    headers = metadata[sheet_name]
    default_index = next(
        (
            index
            for index, header in enumerate(headers)
            if "channel" in header.lower() or "渠道" in header
        ),
        min(1, len(headers) - 1),
    )
    column_options = [
        f"{get_column_letter(index)} · {header}"
        for index, header in enumerate(headers, start=1)
    ]
    selected_column = st.selectbox(
        "选择渠道名称列",
        column_options,
        index=default_index,
    )

with st.expander("高级设置", expanded=False):
    output_column_name = st.text_input("新列名称", value="渠道归类（主体名）")
    suffix_text = st.text_input(
        "需要去掉的渠道后缀（英文逗号分隔）",
        value=", ".join(DEFAULT_SUFFIXES),
    )
    fuzzy_match = st.toggle("启用连续相同片段增强匹配", value=True)
    min_chars = st.slider(
        "最少连续相同字符数",
        min_value=3,
        max_value=10,
        value=4,
        disabled=not fuzzy_match,
        help="数值越小，合并越积极，也越容易误归类；建议使用 4–6。",
    )

if not output_column_name.strip():
    st.warning("请填写新列名称。")
    st.stop()

source_column_index = column_options.index(selected_column) + 1
suffixes = [item.strip() for item in suffix_text.split(",") if item.strip()]

try:
    with st.spinner("正在归类，请稍候……"):
        output_bytes, preview, stats = process_workbook(
            file_bytes,
            sheet_name=sheet_name,
            source_column_index=source_column_index,
            output_column_name=output_column_name.strip(),
            suffixes=suffixes,
            fuzzy_match=fuzzy_match,
            min_chars=min_chars,
            keep_vba=uploaded_file.name.lower().endswith(".xlsm"),
        )
except Exception as exc:
    st.error(f"处理失败：{exc}")
    st.stop()

metric_columns = st.columns(4)
metric_columns[0].metric("数据行", f"{stats.rows:,}")
metric_columns[1].metric("非空渠道名", f"{stats.non_empty_rows:,}")
metric_columns[2].metric("唯一名称", f"{stats.unique_names:,}")
metric_columns[3].metric("归类后主体", f"{stats.category_count:,}")

st.subheader("结果预览（前 100 行）")
st.dataframe(pd.DataFrame(preview), use_container_width=True, hide_index=True)

st.download_button(
    "下载归类后的 Excel",
    data=output_bytes,
    file_name=make_output_filename(uploaded_file.name),
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
    use_container_width=True,
)

st.caption("文件仅在当前页面会话中处理，不会由本工具主动保存到服务器。")
