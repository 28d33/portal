"""Operations Extractor - Single File Streamlit App."""

import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

import openpyxl
import streamlit as st
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet



def run_cli() -> None:
    """Run extraction via command line."""
    if len(sys.argv) < 2:
        return
    results = process_workbook(sys.argv[1])
    for day in results:
        print(f"{day.date}: {day.count} operations")


def main() -> None:
    """Run the Streamlit application logic."""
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


if __name__ == "__main__":
    import sys

    if len(sys.argv) >= 2 and str(sys.argv[1]).endswith(".xlsx"):
        run_cli()
    else:
        main()
