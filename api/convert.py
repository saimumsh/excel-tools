import io
import os

from flask import Blueprint, current_app, jsonify, request, send_file

from config import EXCEL_EXTENSIONS, PDF_EXTENSIONS
from services.excel_to_pdf import convert_excel_to_pdf
from services.pdf_to_excel import convert_pdf_to_excel
from services.pdf_to_word import convert_pdf_to_word
from utils.file_handling import allowed_file, output_path_for, save_upload, unique_download_name

convert_bp = Blueprint("convert", __name__, url_prefix="/api/v1/convert")

XLSX_MIMETYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DOCX_MIMETYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def _run_conversion(extensions, error_message, convert_fn, output_ext, output_mimetype):
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400

    if not allowed_file(file.filename, extensions):
        return jsonify({"error": error_message}), 400

    download_name = unique_download_name(file.filename, output_ext)

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    output_folder = current_app.config["OUTPUT_FOLDER"]

    upload_path = save_upload(file, upload_folder)
    output_path = output_path_for(upload_path, output_folder, output_ext)

    try:
        convert_fn(upload_path, output_path)
        with open(output_path, "rb") as f:
            output_bytes = f.read()
    except Exception as exc:
        return jsonify({"error": f"Conversion failed: {exc}"}), 500
    finally:
        if os.path.exists(upload_path):
            os.remove(upload_path)
        if os.path.exists(output_path):
            os.remove(output_path)

    return send_file(
        io.BytesIO(output_bytes),
        as_attachment=True,
        download_name=download_name,
        mimetype=output_mimetype,
    )


@convert_bp.route("/excel-to-pdf", methods=["POST"])
def excel_to_pdf():
    return _run_conversion(
        extensions=EXCEL_EXTENSIONS,
        error_message="Only .xlsx and .xls files are supported",
        convert_fn=convert_excel_to_pdf,
        output_ext="pdf",
        output_mimetype="application/pdf",
    )


@convert_bp.route("/pdf-to-excel", methods=["POST"])
def pdf_to_excel():
    return _run_conversion(
        extensions=PDF_EXTENSIONS,
        error_message="Only .pdf files are supported",
        convert_fn=convert_pdf_to_excel,
        output_ext="xlsx",
        output_mimetype=XLSX_MIMETYPE,
    )


@convert_bp.route("/pdf-to-word", methods=["POST"])
def pdf_to_word():
    return _run_conversion(
        extensions=PDF_EXTENSIONS,
        error_message="Only .pdf files are supported",
        convert_fn=convert_pdf_to_word,
        output_ext="docx",
        output_mimetype=DOCX_MIMETYPE,
    )
