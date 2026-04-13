"""XLSX operations extraction module."""

from dataclasses import dataclass
from pathlib import Path

import openpyxl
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
