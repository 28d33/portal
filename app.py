"""Operations Extractor - Single File Streamlit App."""

import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

import openpyxl
import streamlit as st
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

DATE_ROW = 3
DATA_START_ROW = 6
OPERATION_COL = 7


@dataclass
class DayOperations:
    """Operations data for a single date."""

    date: str
    operations: list[str]

    @property
    def count(self) -> int:
        """Return the total number of operations."""
        return len(self.operations)


def _parse_date(sheet: Worksheet) -> str | None:
    """Extract the date string from row 3, column A."""
    value = sheet.cell(row=DATE_ROW, column=1).value
    if not isinstance(value, str):
        return None
    stripped = value.strip()
    if not stripped:
        return None
    return stripped


def _is_valid_name(value: object) -> bool:
    """Check if a cell value is a non-empty string."""
    if not isinstance(value, str):
        return False
    return bool(value.strip())


def _extract_operations(sheet: Worksheet) -> list[str]:
    """Extract operation names from column G, row 6 onward."""
    names: list[str] = []
    for row in sheet.iter_rows(
        min_row=DATA_START_ROW,
        min_col=OPERATION_COL,
        max_col=OPERATION_COL,
        values_only=True,
    ):
        if _is_valid_name(row[0]):
            names.append(str(row[0]).strip())
    return names


def _process_sheet(sheet: Worksheet) -> DayOperations | None:
    """Process a single worksheet into a DayOperations record."""
    date = _parse_date(sheet)
    if date is None:
        return None
    operations = _extract_operations(sheet)
    if not operations:
        return None
    return DayOperations(date=date, operations=operations)


def process_workbook(input_path: str | Path) -> list[DayOperations]:
    """Load and process all sheets in an XLSX workbook."""
    wb = openpyxl.load_workbook(str(input_path))
    results: list[DayOperations] = []
    for name in wb.sheetnames:
        result = _process_sheet(wb[name])
        if result is not None:
            results.append(result)
    wb.close()
    return results


def _cleanup_default_sheet(wb: Workbook) -> None:
    """Remove the default 'Sheet' created by Workbook()."""
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]


def write_output(
    results: list[DayOperations],
    output_path: str | Path,
) -> None:
    """Write extracted results to a new XLSX file."""
    wb = Workbook()
    ws = wb.create_sheet("Summary", 0)
    ws.append(["Date", "Number of Operations", "Operation Names"])
    for day in results:
        unique = ", ".join(sorted(set(day.operations)))
        ws.append([day.date, day.count, unique])
    _cleanup_default_sheet(wb)
    wb.save(str(output_path))
    wb.close()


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
