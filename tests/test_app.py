"""Tests for Streamlit application and core logic."""

import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from app import (
    DayOperations,
    _cleanup_default_sheet,
    _extract_operations,
    _is_valid_name,
    _parse_date,
    _process_sheet,
    process_workbook,
    run_cli,
    write_output,
)

_MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class TestDayOperations(unittest.TestCase):
    def test_count_returns_length(self):
        day = DayOperations(date="01-01-2026", operations=["A", "B"])
        self.assertEqual(day.count, 2)

    def test_count_empty(self):
        day = DayOperations(date="01-01-2026", operations=[])
        self.assertEqual(day.count, 0)


class TestParseDate(unittest.TestCase):
    def _sheet(self, value):
        sheet = MagicMock()
        cell = MagicMock()
        cell.value = value
        sheet.cell.return_value = cell
        return sheet

    def test_valid_date(self):
        self.assertEqual(_parse_date(self._sheet("22-02-2026")), "22-02-2026")

    def test_none_value(self):
        self.assertIsNone(_parse_date(self._sheet(None)))

    def test_empty_string(self):
        self.assertIsNone(_parse_date(self._sheet("")))

    def test_whitespace(self):
        self.assertIsNone(_parse_date(self._sheet("   ")))

    def test_integer_value(self):
        self.assertIsNone(_parse_date(self._sheet(42)))


class TestIsValidName(unittest.TestCase):
    def test_valid_name(self):
        self.assertTrue(_is_valid_name("Turning"))

    def test_empty_string(self):
        self.assertFalse(_is_valid_name(""))

    def test_none(self):
        self.assertFalse(_is_valid_name(None))

    def test_integer(self):
        self.assertFalse(_is_valid_name(42))

    def test_whitespace(self):
        self.assertFalse(_is_valid_name("   "))


class TestExtractOperations(unittest.TestCase):
    def _sheet(self, values):
        sheet = MagicMock()
        sheet.iter_rows.return_value = [(v,) for v in values]
        return sheet

    def test_mixed_values(self):
        values = ["Turning", "", None, 42, "Milling"]
        result = _extract_operations(self._sheet(values))
        self.assertEqual(result, ["Turning", "Milling"])

    def test_empty(self):
        self.assertEqual(_extract_operations(self._sheet([])), [])


class TestProcessSheet(unittest.TestCase):
    def _sheet(self, date_val, operations):
        sheet = MagicMock()
        cell = MagicMock()
        cell.value = date_val
        sheet.cell.return_value = cell
        sheet.iter_rows.return_value = [(v,) for v in operations]
        return sheet

    def test_valid_sheet(self):
        result = _process_sheet(self._sheet("22-02-2026", ["Turning"]))
        self.assertIsNotNone(result)
        if result is not None:
            self.assertEqual(result.date, "22-02-2026")
            self.assertEqual(result.operations, ["Turning"])

    def test_no_date(self):
        self.assertIsNone(_process_sheet(self._sheet(None, ["Turning"])))

    def test_no_operations(self):
        self.assertIsNone(_process_sheet(self._sheet("22-02-2026", [])))


class TestProcessWorkbook(unittest.TestCase):
    def test_with_sample_file(self):
        results = process_workbook("OperationsByDay.xlsx")
        self.assertGreater(len(results), 0)
        for day in results:
            self.assertTrue(day.date)
            self.assertGreater(day.count, 0)


class TestWriteOutput(unittest.TestCase):
    def test_write_results(self):
        results = [DayOperations("01-01-2026", ["A", "B", "A"])]
        with tempfile.TemporaryDirectory() as tmpdir:
            path = Path(tmpdir) / "out.xlsx"
            write_output(results, path)
            self.assertTrue(path.exists())
            wb = load_workbook(str(path))
            ws = wb["Summary"]
            self.assertEqual(ws.cell(row=1, column=1).value, "Date")
            self.assertEqual(ws.cell(row=2, column=1).value, "01-01-2026")
            self.assertEqual(ws.cell(row=2, column=2).value, 3)
            self.assertEqual(ws.cell(row=2, column=3).value, "A, B")
            wb.close()


class TestCleanupDefaultSheet(unittest.TestCase):
    def test_removes_default(self):
        wb = Workbook()
        self.assertIn("Sheet", wb.sheetnames)
        _cleanup_default_sheet(wb)
        self.assertNotIn("Sheet", wb.sheetnames)
        wb.close()


class TestAppUI(unittest.TestCase):
    def test_app_title(self):
        at = AppTest.from_file("app.py").run()
        self.assertFalse(at.exception)
        self.assertEqual(at.title[0].value, "📊 Operations Extractor")

    def test_app_upload_valid_file(self):
        at = AppTest.from_file("app.py").run()

        # Create a valid excel file in memory
        wb = Workbook()
        ws = wb.active
        ws.cell(row=3, column=1, value="22-02-2026")
        ws.cell(row=6, column=7, value="Turning")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        # Streamlit testing: tuple of (filename, content, mime_type)
        file_tuple = ("test.xlsx", buf.read(), _MIME_XLSX)
        at.file_uploader[0].set_value(file_tuple).run()

        self.assertFalse(at.exception)
        self.assertTrue(at.success)
        self.assertIn("Successfully processed", at.success[0].value)

    def test_app_upload_error(self):
        at = AppTest.from_file("app.py").run()

        # Provide an invalid XLSX byte structure to trigger openpyxl exception
        file_tuple = (
            "test.xlsx",
            b"Corrupted bytes that openpyxl will fail on",
            _MIME_XLSX,
        )
        at.file_uploader[0].set_value(file_tuple).run()

        # Streamlit didn't crash because we caught the Exception
        self.assertFalse(at.exception)
        self.assertTrue(at.error)
        self.assertIn("Error processing file", at.error[0].value)


class TestCli(unittest.TestCase):
    @patch("app.process_workbook")
    @patch("sys.stdout", new_callable=io.StringIO)
    def test_cli_execution(self, mock_stdout, mock_process):
        mock_process.return_value = [
            DayOperations("01-01-2026", ["A", "B"]),
            DayOperations("02-01-2026", ["C"]),
        ]
        with patch.object(sys, "argv", ["app.py", "dummy.xlsx"]):
            run_cli()

        output = mock_stdout.getvalue()
        self.assertIn("01-01-2026: 2 operations", output)
        self.assertIn("02-01-2026: 1 operations", output)

    @patch("sys.stdout", new_callable=io.StringIO)
    def test_cli_execution_no_args(self, mock_stdout):
        with patch.object(sys, "argv", ["app.py"]):
            run_cli()
        output = mock_stdout.getvalue()
        self.assertEqual(output, "")
