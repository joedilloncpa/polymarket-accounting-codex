#!/usr/bin/env python3
"""Streamlit UI for Polymarket accounting workbook generation."""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
from datetime import datetime
from io import BytesIO

import openpyxl
import streamlit as st


def previous_month(today: datetime) -> str:
    year = today.year
    month = today.month - 1
    if month == 0:
        year -= 1
        month = 12
    return f"{year:04d}-{month:02d}"


def valid_cutoff(value: str) -> bool:
    if not re.fullmatch(r"\d{4}-\d{2}", value):
        return False
    year = int(value[:4])
    month = int(value[5:])
    return 2000 <= year <= 2100 and 1 <= month <= 12


def get_sheet_options(xlsx_bytes: bytes) -> list[str]:
    wb = openpyxl.load_workbook(filename=BytesIO(xlsx_bytes), read_only=True, data_only=True)
    preferred = [name for name in wb.sheetnames if name.startswith("wallet-history-")]
    return preferred if preferred else wb.sheetnames


def run_builder(input_path: str, output_path: str, wallet: str, cutoff: str, sheet_name: str) -> tuple[int, str]:
    script_path = os.path.join(os.path.dirname(__file__), "build_polymarket_accounting.py")
    cmd = [
        sys.executable,
        script_path,
        input_path,
        "-o",
        output_path,
        "--wallet",
        wallet,
        "--cutoff",
        cutoff,
        "--sheet",
        sheet_name,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True)
    output = (result.stdout or "") + ("\n" + result.stderr if result.stderr else "")
    return result.returncode, output.strip()


st.set_page_config(page_title="Polymarket Accounting", page_icon="📊", layout="centered")

st.title("Polymarket Accounting Workbook Builder")
st.write("Upload a Polymarket trade export (`.xlsx`) to generate a formula-linked accounting workbook.")

uploaded_file = st.file_uploader("PTL Trades file", type=["xlsx"])

if uploaded_file:
    file_bytes = uploaded_file.getvalue()
    try:
        sheet_options = get_sheet_options(file_bytes)
    except Exception as exc:
        st.error(f"Could not read workbook: {exc}")
        st.stop()

    col1, col2 = st.columns(2)
    with col1:
        selected_sheet = st.selectbox("Input sheet", sheet_options, index=0)
        cutoff = st.text_input("Reporting cutoff (YYYY-MM)", value=previous_month(datetime.utcnow()))
    with col2:
        wallet = st.text_input(
            "Wallet address",
            value="0xb25f907E5819C16416F4168500f698AA9b61A460",
            help="Displayed in report headers.",
        )
        output_name = st.text_input("Output filename", value="Polymarket_Analysis_generated.xlsx")

    if st.button("Generate workbook", type="primary"):
        if not valid_cutoff(cutoff):
            st.error("Cutoff must be in YYYY-MM format, e.g. 2026-01")
            st.stop()

        if not output_name.lower().endswith(".xlsx"):
            output_name += ".xlsx"

        with tempfile.TemporaryDirectory() as tmpdir:
            input_path = os.path.join(tmpdir, "input.xlsx")
            output_path = os.path.join(tmpdir, output_name)

            with open(input_path, "wb") as f:
                f.write(file_bytes)

            with st.spinner("Building workbook..."):
                code, logs = run_builder(input_path, output_path, wallet, cutoff, selected_sheet)

            if code != 0:
                st.error("Workbook generation failed")
                if logs:
                    st.code(logs)
                st.stop()

            with open(output_path, "rb") as f:
                out_bytes = f.read()

        st.success("Workbook generated successfully")
        if logs:
            st.caption(logs)
        st.download_button(
            label="Download workbook",
            data=out_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
else:
    st.info("Upload a PTL Trades workbook to begin.")
