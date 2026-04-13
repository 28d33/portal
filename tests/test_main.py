"""Tests for main module."""

import unittest
from io import StringIO
from unittest.mock import patch

from xlsx_processor import DayOperations

from main import main


class TestMain(unittest.TestCase):
    @patch("main.process_workbook")
    @patch("sys.stdout", new_callable=StringIO)
    def test_main_prints_summary(self, mock_stdout, mock_process):
        mock_process.return_value = [
            DayOperations("01-01-2026", ["A", "B"]),
            DayOperations("02-01-2026", ["C"]),
        ]
        main()
        output = mock_stdout.getvalue()
        self.assertIn("01-01-2026: 2 operations", output)
        self.assertIn("02-01-2026: 1 operations", output)
