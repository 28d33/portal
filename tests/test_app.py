"""Tests for Streamlit application and core logic without mocks."""

import io
import sys
import tempfile
import unittest
from pathlib import Path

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
    def _create_sheet_with_date(self, value):
        wb = Workbook()
        ws = wb.active
        ws.cell(row=3, column=1, value=value)
        return ws

    def test_valid_date(self):
        ws = self._create_sheet_with_date("22-02-2026")
        self.assertEqual(_parse_date(ws), "22-02-2026")

    def test_none_value(self):
        ws = self._create_sheet_with_date(None)
        self.assertIsNone(_parse_date(ws))

    def test_empty_string(self):
        ws = self._create_sheet_with_date("")
        self.assertIsNone(_parse_date(ws))

    def test_whitespace(self):
        ws = self._create_sheet_with_date("   ")
        self.assertIsNone(_parse_date(ws))

    def test_integer_value(self):
        ws = self._create_sheet_with_date(42)
        self.assertIsNone(_parse_date(ws))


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
    def _create_sheet_with_ops(self, values):
        wb = Workbook()
        ws = wb.active
        for idx, val in enumerate(values):
            ws.cell(row=6 + idx, column=7, value=val)
        return ws

    def test_mixed_values(self):
        values = ["Turning", "", None, 42, "Milling"]
        ws = self._create_sheet_with_ops(values)
        result = _extract_operations(ws)
        self.assertEqual(result, ["Turning", "Milling"])

    def test_empty(self):
        ws = self._create_sheet_with_ops([])
        self.assertEqual(_extract_operations(ws), [])


class TestProcessSheet(unittest.TestCase):
    def _create_sheet(self, date_val, operations):
        wb = Workbook()
        ws = wb.active
        ws.cell(row=3, column=1, value=date_val)
        for idx, val in enumerate(operations):
            ws.cell(row=6 + idx, column=7, value=val)
        return ws

    def test_valid_sheet(self):
        ws = self._create_sheet("22-02-2026", ["Turning"])
        result = _process_sheet(ws)
        self.assertIsNotNone(result)
        if result is not None:
            self.assertEqual(result.date, "22-02-2026")
            self.assertEqual(result.operations, ["Turning"])

    def test_no_date(self):
        ws = self._create_sheet(None, ["Turning"])
        self.assertIsNone(_process_sheet(ws))

    def test_no_operations(self):
        ws = self._create_sheet("22-02-2026", [])
        self.assertIsNone(_process_sheet(ws))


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

        wb = Workbook()
        ws = wb.active
        ws.cell(row=3, column=1, value="22-02-2026")
        ws.cell(row=6, column=7, value="Turning")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        file_tuple = ("test.xlsx", buf.read(), _MIME_XLSX)
        at.file_uploader[0].set_value(file_tuple).run()

        self.assertFalse(at.exception)
        self.assertTrue(at.success)
        self.assertIn("Successfully processed", at.success[0].value)

    def test_app_upload_error(self):
        at = AppTest.from_file("app.py").run()

        file_tuple = (
            "test.xlsx",
            b"Corrupted bytes that openpyxl will fail on",
            _MIME_XLSX,
        )
        at.file_uploader[0].set_value(file_tuple).run()

        self.assertFalse(at.exception)
        self.assertTrue(at.error)
        self.assertIn("Error processing file", at.error[0].value)


class TestCli(unittest.TestCase):
    def setUp(self):
        self.original_stdout = sys.stdout
        self.original_argv = sys.argv
        sys.stdout = io.StringIO()

    def tearDown(self):
        sys.stdout = self.original_stdout
        sys.argv = self.original_argv

    def test_cli_execution(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            test_file = Path(tmpdir) / "test_cli.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.cell(row=3, column=1, value="01-01-2026")
            ws.cell(row=6, column=7, value="A")
            ws.cell(row=7, column=7, value="B")
            wb.save(test_file)

            sys.argv = ["app.py", str(test_file)]
            run_cli()

            output = sys.stdout.getvalue()
            self.assertIn("01-01-2026: 2 operations", output)

    def test_cli_execution_no_args(self):
        sys.argv = ["app.py"]
        run_cli()
        output = sys.stdout.getvalue()
        self.assertEqual(output, "")
