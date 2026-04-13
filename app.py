"""Streamlit web application for XLSX operations extraction."""

import tempfile
from pathlib import Path

import streamlit as st

from xlsx_processor import process_workbook, write_output

st.set_page_config(
    page_title="Operations Extractor",
    page_icon="📊",
)

st.title("📊 Operations Extractor")
st.write("Upload your XLSX file to extract and summarize operations by date")

uploaded_file = st.file_uploader("Choose an XLSX file", type="xlsx")

if uploaded_file is not None:
    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = Path(tmpdir) / "input.xlsx"
        output_path = Path(tmpdir) / "output.xlsx"

        # Write uploaded file to temp disk so processor can load it
        input_path.write_bytes(uploaded_file.getvalue())

        try:
            results = process_workbook(input_path)
            write_output(results, output_path)

            st.success(f"Successfully processed {len(results)} days of operations!")

            st.download_button(
                label="Download Summary Report",
                data=output_path.read_bytes(),
                file_name="operations_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as e:
            st.error(f"Error processing file: {e}")
