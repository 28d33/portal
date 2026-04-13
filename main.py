"""CLI entry point for processing the sample XLSX file."""

from xlsx_processor import process_workbook


def main() -> None:
    """Process OperationsByDay.xlsx and print a summary."""
    results = process_workbook("OperationsByDay.xlsx")
    for day in results:
        print(f"{day.date}: {day.count} operations")


if __name__ == "__main__":
    main()
