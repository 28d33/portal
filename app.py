"""Flask web application for XLSX operations extraction."""

import io
import tempfile
from pathlib import Path

from flask import Flask, Response, render_template, request, send_file
from werkzeug.datastructures import FileStorage

from xlsx_processor import process_workbook, write_output

_MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_MAX_UPLOAD = 16 * 1024 * 1024


def _validate_file(file: FileStorage | None) -> str | None:
    """Return an error message if the upload is invalid, else None."""
    if not file or not file.filename:
        return "No file selected"
    if not file.filename.lower().endswith(".xlsx"):
        return "Only .xlsx files are accepted"
    return None


def _process_upload(file: FileStorage) -> bytes:
    """Process the uploaded XLSX and return output bytes."""
    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = Path(tmpdir) / "input.xlsx"
        output_path = Path(tmpdir) / "output.xlsx"
        file.save(input_path)
        results = process_workbook(input_path)
        write_output(results, output_path)
        return output_path.read_bytes()


def create_app() -> Flask:
    """Create and configure the Flask application."""
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = _MAX_UPLOAD

    @app.route("/", methods=["GET"])
    def index() -> str:
        return render_template("index.html")

    @app.route("/upload", methods=["POST"])
    def upload() -> str | Response:
        file = request.files.get("file")
        error = _validate_file(file)
        if error:
            return render_template("index.html", error=error)
        return send_file(
            io.BytesIO(_process_upload(file)),  # type: ignore[arg-type]
            as_attachment=True,
            download_name="operations_summary.xlsx",
            mimetype=_MIME_XLSX,
        )

    return app
