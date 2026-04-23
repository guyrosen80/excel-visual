import io
import os
import tempfile
from pathlib import Path

import streamlit as st

from styler import restyle_workbook
from dashboards import add_dashboard_to_file

st.set_page_config(page_title="Excel Visual Upgrader", page_icon="📊", layout="centered")

st.markdown(
    """
    <style>
    .title { font-family: Arial, sans-serif; font-size: 34px; font-weight: 700; color: #1B3A5C; margin-bottom: 0; }
    .subtitle { font-family: Arial, sans-serif; font-size: 14px; color: #666; margin-top: 4px; margin-bottom: 24px; }
    .card { background: #F5F8FB; border: 1px solid #D6E4F0; border-radius: 8px; padding: 18px; }
    .stButton>button, .stDownloadButton>button {
        background-color: #1B3A5C; color: white; border: none; border-radius: 6px;
        padding: 10px 22px; font-weight: 600;
    }
    .stButton>button:hover, .stDownloadButton>button:hover { background-color: #2A5080; color: white; }
    </style>
    <div class="title">Excel Visual Upgrader</div>
    <div class="subtitle">Upload a spreadsheet → get back a professionally designed version. Data and number formats are preserved.</div>
    """,
    unsafe_allow_html=True,
)

uploaded = st.file_uploader("Upload an Excel file (.xlsx)", type=["xlsx"])

with st.container():
    st.markdown("#### Options")
    report_title = st.text_input("Report title (optional)", value="", placeholder="Leave blank to use sheet names")
    add_dash = st.checkbox("Add a Dashboard sheet with charts", value=False)
    chart_choices = []
    if add_dash:
        cols = st.columns(3)
        with cols[0]:
            if st.checkbox("Bar chart", value=True):
                chart_choices.append("bar")
        with cols[1]:
            if st.checkbox("Line chart", value=True):
                chart_choices.append("line")
        with cols[2]:
            if st.checkbox("Pie chart", value=True):
                chart_choices.append("pie")

go = st.button("Generate designed spreadsheet", disabled=uploaded is None)

if go and uploaded is not None:
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        src = tmp / uploaded.name
        src.write_bytes(uploaded.getvalue())
        out_name = Path(uploaded.name).stem + " — designed.xlsx"
        out = tmp / out_name

        with st.spinner("Restyling workbook…"):
            restyle_workbook(src, out, report_title=report_title.strip() or None)
            if add_dash and chart_choices:
                add_dashboard_to_file(out, chart_types=tuple(chart_choices))

        data = out.read_bytes()

    st.success("Done. Your designed workbook is ready.")
    st.download_button(
        label="⬇ Download designed spreadsheet",
        data=data,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

st.markdown(
    "<div class='subtitle' style='margin-top:40px'>Design: Arial, navy section bands (#1B3A5C), light-blue headers (#D6E4F0), "
    "banded rows, number formats preserved.</div>",
    unsafe_allow_html=True,
)
