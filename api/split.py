import datetime
import os

from flask import Blueprint, current_app, jsonify, request, send_file

from config import EXCEL_EXTENSIONS
from services.excel_split import (
    build_files_zip,
    build_multi_sheet_workbook,
    inspect_workbook,
    plan_column_split,
    plan_duplicate_split,
    plan_row_split,
    resolve_sheet_name,
)
from utils.file_handling import allowed_file, save_upload, unique_download_name

split_bp = Blueprint("split", __name__, url_prefix="/api/v1/split")

XLSX_MIMETYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
ZIP_MIMETYPE = "application/zip"
SAMPLE_LIMIT = 10


def _stringify(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.isoformat()
    return str(value)


def _load_file():
    if "file" not in request.files:
        raise ValueError("No file provided")
    file = request.files["file"]
    if file.filename == "":
        raise ValueError("No file selected")
    if not allowed_file(file.filename, EXCEL_EXTENSIONS):
        raise ValueError("File must be .xlsx or .xls")
    return file


def _parse_header_row():
    raw = request.form.get("header_row")
    if raw is None or raw == "":
        raise ValueError("header_row is required")
    try:
        value = int(raw)
    except ValueError:
        raise ValueError("header_row must be a whole number")
    if value < 1:
        raise ValueError("header_row must be a positive row number")
    return value


def _parse_strategy():
    strategy = request.form.get("strategy")
    if strategy not in ("column", "rows", "duplicates"):
        raise ValueError("strategy must be 'column', 'rows', or 'duplicates'")

    if strategy == "column":
        raw_col = request.form.get("column_index")
        if raw_col is None or raw_col == "":
            raise ValueError("column_index is required for column split")
        try:
            column_index = int(raw_col)
        except ValueError:
            raise ValueError("column_index must be a whole number")
        if column_index < 1:
            raise ValueError("column_index must be positive")
        return strategy, {"column_index": column_index}

    if strategy == "rows":
        raw_rows = request.form.get("rows_per_chunk")
        if raw_rows is None or raw_rows == "":
            raise ValueError("rows_per_chunk is required for row split")
        try:
            rows_per_chunk = int(raw_rows)
        except ValueError:
            raise ValueError("rows_per_chunk must be a whole number")
        if rows_per_chunk < 1:
            raise ValueError("rows_per_chunk must be positive")
        return strategy, {"rows_per_chunk": rows_per_chunk}

    return strategy, {}


def _compute_plan(path, sheet_name, header_row, strategy, params):
    if strategy == "column":
        return plan_column_split(path, sheet_name, header_row, params["column_index"])
    if strategy == "rows":
        return plan_row_split(path, sheet_name, header_row, params["rows_per_chunk"])
    return plan_duplicate_split(path, sheet_name, header_row)


@split_bp.route("/inspect", methods=["POST"])
def inspect():
    try:
        file = _load_file()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    sheet_name = request.form.get("sheet_name") or None
    upload_folder = current_app.config["UPLOAD_FOLDER"]
    path = save_upload(file, upload_folder)

    try:
        info = inspect_workbook(path, sheet_name=sheet_name)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Could not read file: {exc}"}), 500
    finally:
        if os.path.exists(path):
            os.remove(path)

    info["preview_rows"] = [[_stringify(v) for v in row] for row in info["preview_rows"]]
    return jsonify(info)


@split_bp.route("/preview", methods=["POST"])
def preview():
    try:
        file = _load_file()
        header_row = _parse_header_row()
        strategy, params = _parse_strategy()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    sheet_name = request.form.get("sheet_name") or None
    upload_folder = current_app.config["UPLOAD_FOLDER"]
    path = save_upload(file, upload_folder)

    try:
        resolved_sheet = resolve_sheet_name(path, sheet_name)
        groups = _compute_plan(path, resolved_sheet, header_row, strategy, params)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Preview failed: {exc}"}), 500
    finally:
        if os.path.exists(path):
            os.remove(path)

    if not groups:
        return jsonify({"error": "No data rows found to split"}), 400

    sample = [{"label": g["label"], "count": len(g["rows"])} for g in groups[:SAMPLE_LIMIT]]

    return jsonify(
        {
            "strategy": strategy,
            "total_groups": len(groups),
            "total_rows": sum(len(g["rows"]) for g in groups),
            "sample": sample,
            "truncated": len(groups) > SAMPLE_LIMIT,
        }
    )


@split_bp.route("/excel", methods=["POST"])
def split_excel():
    try:
        file = _load_file()
        header_row = _parse_header_row()
        strategy, params = _parse_strategy()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    sheet_name = request.form.get("sheet_name") or None
    output_as = request.form.get("output_as", "files")
    if output_as not in ("files", "sheets"):
        return jsonify({"error": "output_as must be 'files' or 'sheets'"}), 400

    upload_folder = current_app.config["UPLOAD_FOLDER"]
    path = save_upload(file, upload_folder)

    try:
        resolved_sheet = resolve_sheet_name(path, sheet_name)
        groups = _compute_plan(path, resolved_sheet, header_row, strategy, params)

        if not groups:
            return jsonify({"error": "No data rows found to split"}), 400

        if output_as == "files":
            output_buf = build_files_zip(path, resolved_sheet, header_row, groups)
            mimetype, ext = ZIP_MIMETYPE, "zip"
        else:
            output_buf = build_multi_sheet_workbook(path, resolved_sheet, header_row, groups)
            mimetype, ext = XLSX_MIMETYPE, "xlsx"
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Split failed: {exc}"}), 500
    finally:
        if os.path.exists(path):
            os.remove(path)

    download_name = unique_download_name(file.filename, ext)
    response = send_file(output_buf, as_attachment=True, download_name=download_name, mimetype=mimetype)
    response.headers["X-Group-Count"] = str(len(groups))
    return response
