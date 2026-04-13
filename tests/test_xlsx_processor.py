"""Tests for xlsx_processor module."""

import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock

from openpyxl import Workbook, load_workbook

from xlsx_processor import (
    DayOperations,
    _cleanup_default_sheet,
    _extract_operations,
    _is_valid_name,
    _parse_date,
    _process_sheet,
    process_workbook,
    write_output,
)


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

    def test_no_default_sheet(self):
        wb = Workbook()
        del wb["Sheet"]
        wb.create_sheet("Other")
        _cleanup_default_sheet(wb)
        self.assertIn("Other", wb.sheetnames)
        wb.close()
