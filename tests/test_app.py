"""Tests for Streamlit application."""

import io
import unittest

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest

_MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class TestApp(unittest.TestCase):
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
