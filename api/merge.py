import datetime
import json
import os

from flask import Blueprint, current_app, jsonify, request, send_file

from config import EXCEL_EXTENSIONS
from services.excel_merge import build_merged_workbook, plan_header_merge, plan_position_merge
from services.excel_split import inspect_workbook, resolve_sheet_name
from utils.file_handling import allowed_file, save_upload, unique_download_name

merge_bp = Blueprint("merge", __name__, url_prefix="/api/v1/merge")

XLSX_MIMETYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _stringify(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.isoformat()
    return str(value)


def _load_files(min_count=1):
    files = request.files.getlist("files")
    if len(files) < min_count:
        if min_count > 1:
            raise ValueError(f"Select at least {min_count} files to merge")
        raise ValueError("No files provided")

    for file in files:
        if file.filename == "":
            raise ValueError("One or more files were not selected properly")
        if not allowed_file(file.filename, EXCEL_EXTENSIONS):
            raise ValueError(f"'{file.filename}' must be .xlsx or .xls")

    return files


def _parse_mode():
    mode = request.form.get("mode")
    if mode not in ("position", "header"):
        raise ValueError("mode must be 'position' or 'header'")
    return mode


def _parse_rows(file_count):
    raw = request.form.get("rows")
    if not raw:
        raise ValueError("rows is required — pick a row for every file")
    try:
        values = json.loads(raw)
    except (TypeError, ValueError):
        raise ValueError("rows must be a JSON array of row numbers")

    if not isinstance(values, list) or len(values) != file_count:
        raise ValueError("rows must include exactly one row number per file")

    parsed = []
    for value in values:
        try:
            row_number = int(value)
        except (TypeError, ValueError):
            raise ValueError("Each row number must be a whole number")
        if row_number < 1:
            raise ValueError("Each row number must be a positive row number")
        parsed.append(row_number)
    return parsed


def _parse_add_source_column():
    return request.form.get("add_source_column") == "true"


def _save_all(files, upload_folder):
    return [save_upload(file, upload_folder) for file in files]


def _build_specs(files, paths, rows, mode):
    specs = []
    for file, path, row in zip(files, paths, rows):
        sheet_name = resolve_sheet_name(path, None)
        spec = {"filename": file.filename, "path": path, "sheet_name": sheet_name}
        if mode == "position":
            spec["data_start_row"] = row
        else:
            spec["header_row"] = row
        specs.append(spec)
    return specs


def _compute_plan(specs, mode):
    if mode == "position":
        return plan_position_merge(specs)
    return plan_header_merge(specs)


def _cleanup(paths):
    for path in paths:
        if os.path.exists(path):
            os.remove(path)


@merge_bp.route("/inspect", methods=["POST"])
def inspect():
    try:
        files = _load_files(min_count=1)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    paths = _save_all(files, upload_folder)

    try:
        results = []
        for file, path in zip(files, paths):
            try:
                info = inspect_workbook(path)
            except ValueError as exc:
                return jsonify({"error": f"'{file.filename}': {exc}"}), 400
            except Exception as exc:
                return jsonify({"error": f"Could not read '{file.filename}': {exc}"}), 500
            info["preview_rows"] = [[_stringify(v) for v in row] for row in info["preview_rows"]]
            info["filename"] = file.filename
            results.append(info)
    finally:
        _cleanup(paths)

    return jsonify({"files": results})


@merge_bp.route("/preview", methods=["POST"])
def preview():
    try:
        files = _load_files(min_count=2)
        mode = _parse_mode()
        rows = _parse_rows(len(files))
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    paths = _save_all(files, upload_folder)

    try:
        specs = _build_specs(files, paths, rows, mode)
        plan = _compute_plan(specs, mode)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Preview failed: {exc}"}), 500
    finally:
        _cleanup(paths)

    total_rows = len(plan["rows"])
    if total_rows == 0:
        return jsonify({"error": "No data rows found to merge"}), 400

    missing_warnings = [
        f"{filename} is missing column(s): {', '.join(cols)}"
        for filename, cols in plan["missing_columns"].items()
    ]

    return jsonify(
        {
            "mode": mode,
            "columns": plan["columns"],
            "per_file": plan["per_file"],
            "total_rows": total_rows,
            "missing_columns": missing_warnings,
        }
    )


@merge_bp.route("/excel", methods=["POST"])
def merge_excel():
    try:
        files = _load_files(min_count=2)
        mode = _parse_mode()
        rows = _parse_rows(len(files))
        add_source_column = _parse_add_source_column()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    paths = _save_all(files, upload_folder)

    try:
        specs = _build_specs(files, paths, rows, mode)
        plan = _compute_plan(specs, mode)

        if not plan["rows"]:
            return jsonify({"error": "No data rows found to merge"}), 400

        output_buf = build_merged_workbook(plan, add_source_column)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Merge failed: {exc}"}), 500
    finally:
        _cleanup(paths)

    download_name = unique_download_name("merged", "xlsx")
    response = send_file(output_buf, as_attachment=True, download_name=download_name, mimetype=XLSX_MIMETYPE)
    response.headers["X-Row-Count"] = str(len(plan["rows"]))
    response.headers["X-File-Count"] = str(len(files))
    return response
