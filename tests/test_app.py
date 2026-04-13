"""Tests for Flask application."""

import io
import unittest

from openpyxl import Workbook
from werkzeug.datastructures import FileStorage

from app import _process_upload, _validate_file, create_app


class TestValidateFile(unittest.TestCase):
    def test_none_file(self):
        self.assertEqual(_validate_file(None), "No file selected")

    def test_no_filename(self):
        fs = FileStorage(filename="")
        self.assertEqual(_validate_file(fs), "No file selected")

    def test_wrong_extension(self):
        fs = FileStorage(filename="report.txt")
        self.assertEqual(_validate_file(fs), "Only .xlsx files are accepted")

    def test_valid_file(self):
        fs = FileStorage(filename="data.xlsx")
        self.assertIsNone(_validate_file(fs))


class TestProcessUpload(unittest.TestCase):
    def test_process_valid_xlsx(self):
        wb = Workbook()
        ws = wb.active
        ws.cell(row=3, column=1, value="22-02-2026")
        ws.cell(row=6, column=7, value="Turning")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        wb.close()
        fs = FileStorage(stream=buf, filename="test.xlsx")
        result = _process_upload(fs)
        self.assertTrue(result[:2] == b"PK")


class TestApp(unittest.TestCase):
    def setUp(self):
        self.app = create_app()
        self.app.config["TESTING"] = True
        self.client = self.app.test_client()

    def test_index_page(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Operations Extractor", response.data)

    def test_upload_no_file(self):
        response = self.client.post("/upload")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"No file selected", response.data)

    def test_upload_wrong_extension(self):
        data = {"file": (io.BytesIO(b"dummy"), "report.txt")}
        response = self.client.post(
            "/upload",
            data=data,
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Only .xlsx", response.data)

    def test_upload_valid_xlsx(self):
        wb = Workbook()
        ws = wb.active
        ws.cell(row=3, column=1, value="22-02-2026")
        ws.cell(row=6, column=7, value="Turning")
        ws.cell(row=7, column=7, value="Milling")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        wb.close()
        data = {"file": (buf, "operations.xlsx")}
        response = self.client.post(
            "/upload",
            data=data,
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.data[:2] == b"PK")
