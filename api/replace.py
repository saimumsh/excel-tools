import datetime
import io
import json
import os

from flask import Blueprint, current_app, jsonify, request, send_file

from config import EXCEL_EXTENSIONS
from services.excel_replace import (
    apply_replacements,
    build_replacement_map,
    build_replacement_map_from_pairs,
    build_sample_mapping_workbook,
    compute_replacements,
)
from utils.file_handling import allowed_file, output_path_for, save_upload, unique_download_name

replace_bp = Blueprint("replace", __name__, url_prefix="/api/v1/replace")

XLSX_MIMETYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
SAMPLE_LIMIT = 10


def _stringify(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.isoformat()
    return str(value)


def _load_mapping():
    mapping_file = request.files.get("mapping_file")
    if mapping_file and mapping_file.filename:
        if not allowed_file(mapping_file.filename, EXCEL_EXTENSIONS):
            raise ValueError("Mapping file must be .xlsx or .xls")
        upload_folder = current_app.config["UPLOAD_FOLDER"]
        mapping_path = save_upload(mapping_file, upload_folder)
        try:
            return build_replacement_map(mapping_path)
        finally:
            if os.path.exists(mapping_path):
                os.remove(mapping_path)

    mapping_json = request.form.get("mapping_json")
    if mapping_json:
        try:
            pairs = json.loads(mapping_json)
        except (TypeError, ValueError):
            raise ValueError("Invalid mapping data")
        return build_replacement_map_from_pairs(pairs)

    raise ValueError("Provide a mapping file or type mappings manually")


def _load_main_file():
    if "main_file" not in request.files:
        raise ValueError("No main file provided")
    main_file = request.files["main_file"]
    if main_file.filename == "":
        raise ValueError("No main file selected")
    if not allowed_file(main_file.filename, EXCEL_EXTENSIONS):
        raise ValueError("Main file must be .xlsx or .xls")
    return main_file


@replace_bp.route("/sample-mapping", methods=["GET"])
def sample_mapping():
    wb = build_sample_mapping_workbook()
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="mapping_template.xlsx",
        mimetype=XLSX_MIMETYPE,
    )


@replace_bp.route("/preview", methods=["POST"])
def preview():
    try:
        mapping, warnings = _load_mapping()
        main_file = _load_main_file()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    if not mapping:
        return jsonify({"error": "No usable mappings found"}), 400

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    main_path = save_upload(main_file, upload_folder)

    try:
        plan, total, per_sheet = compute_replacements(main_path, mapping)
    except Exception as exc:
        return jsonify({"error": f"Preview failed: {exc}"}), 500
    finally:
        if os.path.exists(main_path):
            os.remove(main_path)

    sample = [
        {
            "sheet": change["sheet"],
            "cell": change["cell"],
            "old": _stringify(change["old"]),
            "new": _stringify(change["new"]),
        }
        for change in plan[:SAMPLE_LIMIT]
    ]

    return jsonify(
        {
            "mapping_count": len(mapping),
            "mapping_warnings": warnings,
            "total": total,
            "per_sheet": per_sheet,
            "sample": sample,
        }
    )


@replace_bp.route("/excel", methods=["POST"])
def replace_excel():
    try:
        mapping, warnings = _load_mapping()
        main_file = _load_main_file()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    if not mapping:
        return jsonify({"error": "No usable mappings found"}), 400

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    output_folder = current_app.config["OUTPUT_FOLDER"]

    main_path = save_upload(main_file, upload_folder)
    output_path = output_path_for(main_path, output_folder, "xlsx")
    download_name = unique_download_name(main_file.filename, "xlsx")

    try:
        plan, total, per_sheet = compute_replacements(main_path, mapping)
        apply_replacements(main_path, plan, output_path)
        with open(output_path, "rb") as f:
            output_bytes = f.read()
    except Exception as exc:
        return jsonify({"error": f"Replace failed: {exc}"}), 500
    finally:
        for path in (main_path, output_path):
            if os.path.exists(path):
                os.remove(path)

    response = send_file(
        io.BytesIO(output_bytes),
        as_attachment=True,
        download_name=download_name,
        mimetype=XLSX_MIMETYPE,
    )
    response.headers["X-Replacement-Count"] = str(total)
    return response
