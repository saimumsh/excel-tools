import io

import openpyxl

from services.excel_split import inspect_workbook, resolve_sheet_name  # noqa: F401  (re-exported for callers)

MIN_FILES = 2


def _normalize_header(value, column_index):
    if value is None:
        return f"Column {column_index}"
    text = str(value).strip()
    return text if text else f"Column {column_index}"


def _check_row_in_range(ws, row_number):
    if row_number < 1 or row_number > ws.max_row:
        raise ValueError(f"row {row_number} is beyond this sheet's {ws.max_row} rows")


def _is_blank_row(row):
    return all(v in (None, "") for v in row)


def _data_rows_from(path, sheet_name, first_row):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    _check_row_in_range(ws, first_row)

    max_col = ws.max_column
    rows = []
    for row in ws.iter_rows(min_row=first_row, max_row=ws.max_row, values_only=True):
        row = list(row[:max_col])
        if _is_blank_row(row):
            continue
        rows.append(row)
    return rows, max_col


def _header_and_data_rows(path, sheet_name, header_row):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    _check_row_in_range(ws, header_row)

    max_col = ws.max_column
    headers = [
        _normalize_header(cell.value, idx + 1) for idx, cell in enumerate(ws[header_row][:max_col])
    ]

    rows = []
    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=True):
        row = list(row[:max_col])
        if _is_blank_row(row):
            continue
        rows.append(row)
    return headers, rows


def _require_min_files(files):
    if len(files) < MIN_FILES:
        raise ValueError(f"Provide at least {MIN_FILES} files to merge")


def plan_position_merge(files):
    """
    files: list of {"filename", "path", "sheet_name", "data_start_row"}.
    Every file's data_start_row is picked independently by the user from
    that file's own preview -- there is no shared/typed count and no
    default. Columns are aligned by position; every file must produce the
    same column count once its own start row is applied.
    """
    _require_min_files(files)

    per_file_rows = []
    column_counts = {}
    for f in files:
        rows, max_col = _data_rows_from(f["path"], f["sheet_name"], f["data_start_row"])
        if not rows:
            raise ValueError(f"'{f['filename']}': no data rows found from row {f['data_start_row']} onward")
        column_counts[f["filename"]] = max_col
        per_file_rows.append((f["filename"], rows))

    counts = set(column_counts.values())
    if len(counts) > 1:
        detail = ", ".join(f"{name} ({count} columns)" for name, count in column_counts.items())
        raise ValueError(
            f"Files have different column counts once their start rows are applied: {detail}"
        )

    column_count = counts.pop()
    columns = [f"Column {i}" for i in range(1, column_count + 1)]

    merged_rows = []
    per_file = {}
    for filename, rows in per_file_rows:
        per_file[filename] = len(rows)
        for row in rows:
            merged_rows.append({"source": filename, "cells": row})

    return {
        "rows": merged_rows,
        "per_file": per_file,
        "columns": columns,
        "missing_columns": {},
    }


def plan_header_merge(files):
    """
    files: list of {"filename", "path", "sheet_name", "header_row"}.
    Every file's header_row is picked independently by the user from that
    file's own preview -- headers can sit at different row numbers in
    different files, so nothing is copied from a reference file. Rows are
    aligned by column name, not position; columns missing from a given
    file become blank cells (not dropped rows), reported per file.
    """
    _require_min_files(files)

    file_headers = []
    file_rows = []
    for f in files:
        headers, rows = _header_and_data_rows(f["path"], f["sheet_name"], f["header_row"])
        if not rows:
            raise ValueError(f"'{f['filename']}': no data rows found below header row {f['header_row']}")
        file_headers.append((f["filename"], headers))
        file_rows.append((f["filename"], headers, rows))

    column_order = []
    seen = set()
    for _, headers in file_headers:
        for h in headers:
            if h not in seen:
                seen.add(h)
                column_order.append(h)

    missing_columns = {}
    for filename, headers in file_headers:
        header_set = set(headers)
        missing = [c for c in column_order if c not in header_set]
        if missing:
            missing_columns[filename] = missing

    merged_rows = []
    per_file = {}
    for filename, headers, rows in file_rows:
        per_file[filename] = len(rows)
        col_index = {h: i for i, h in enumerate(headers)}
        for row in rows:
            cells = []
            for col in column_order:
                idx = col_index.get(col)
                cells.append(row[idx] if idx is not None and idx < len(row) else None)
            merged_rows.append({"source": filename, "cells": cells})

    return {
        "rows": merged_rows,
        "per_file": per_file,
        "columns": column_order,
        "missing_columns": missing_columns,
    }


def build_merged_workbook(plan, add_source_column):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Merged"

    header = list(plan["columns"])
    if add_source_column:
        header.append("Source File")
    ws.append(header)

    for row in plan["rows"]:
        cells = list(row["cells"])
        if add_source_column:
            cells.append(row["source"])
        ws.append(cells)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
