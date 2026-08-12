import io
import re
import zipfile
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter

BLANK_LABEL = "(Blank)"
MAX_SHEET_NAME_LEN = 31
INVALID_FILENAME_CHARS = r'[\\/*?:"<>|]'
INVALID_SHEET_CHARS = r"[\[\]:*?/\\]"


def _normalize_label(value):
    if value is None:
        return BLANK_LABEL
    text = str(value).strip()
    return text or BLANK_LABEL


def _row_is_blank(ws, row_idx, max_col):
    return all(ws.cell(row=row_idx, column=c).value in (None, "") for c in range(1, max_col + 1))


def resolve_sheet_name(path, sheet_name):
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                raise ValueError(f"Sheet '{sheet_name}' not found")
            return sheet_name
        return wb.sheetnames[0]
    finally:
        wb.close()


def inspect_workbook(path, sheet_name=None, preview_rows=10):
    wb = openpyxl.load_workbook(path, data_only=True)
    sheet_names = wb.sheetnames

    if sheet_name:
        if sheet_name not in sheet_names:
            raise ValueError(f"Sheet '{sheet_name}' not found")
        ws = wb[sheet_name]
    else:
        ws = wb[sheet_names[0]]

    rows = []
    last_row = min(preview_rows, ws.max_row)
    for row in ws.iter_rows(min_row=1, max_row=last_row, values_only=True):
        rows.append(list(row))

    return {
        "sheet_names": sheet_names,
        "active_sheet": ws.title,
        "preview_rows": rows,
        "max_row": ws.max_row,
        "max_column": ws.max_column,
    }


def _validate_header_row(ws, header_row):
    if header_row < 1 or header_row > ws.max_row:
        raise ValueError(f"header_row {header_row} is beyond this sheet's {ws.max_row} rows")


def plan_column_split(path, sheet_name, header_row, column_index):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    _validate_header_row(ws, header_row)

    if column_index < 1 or column_index > ws.max_column:
        raise ValueError(f"column_index {column_index} is beyond this sheet's {ws.max_column} columns")

    groups = {}
    order = []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        if _row_is_blank(ws, row_idx, ws.max_column):
            continue
        value = ws.cell(row=row_idx, column=column_index).value
        label = _normalize_label(value)
        if label not in groups:
            groups[label] = []
            order.append(label)
        groups[label].append(row_idx)

    return [{"label": label, "rows": groups[label]} for label in order]


def plan_row_split(path, sheet_name, header_row, rows_per_chunk):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    _validate_header_row(ws, header_row)

    if rows_per_chunk < 1:
        raise ValueError("rows_per_chunk must be a positive number")

    data_rows = [
        r for r in range(header_row + 1, ws.max_row + 1) if not _row_is_blank(ws, r, ws.max_column)
    ]

    groups = []
    for i in range(0, len(data_rows), rows_per_chunk):
        chunk = data_rows[i : i + rows_per_chunk]
        groups.append({"label": f"Part {len(groups) + 1}", "rows": chunk})

    return groups


def _normalize_cell(value):
    if isinstance(value, str):
        return value.strip()
    return value


def plan_duplicate_split(path, sheet_name, header_row):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    _validate_header_row(ws, header_row)

    max_col = ws.max_column
    rows_by_key = {}
    order = []

    for row_idx in range(header_row + 1, ws.max_row + 1):
        if _row_is_blank(ws, row_idx, max_col):
            continue
        key = tuple(_normalize_cell(ws.cell(row=row_idx, column=c).value) for c in range(1, max_col + 1))
        if key not in rows_by_key:
            rows_by_key[key] = []
            order.append(key)
        rows_by_key[key].append(row_idx)

    duplicate_rows = []
    unique_rows = []
    for key in order:
        rows = rows_by_key[key]
        (duplicate_rows if len(rows) > 1 else unique_rows).extend(rows)

    duplicate_rows.sort()
    unique_rows.sort()

    groups = []
    if duplicate_rows:
        groups.append({"label": "Duplicates", "rows": duplicate_rows})
    if unique_rows:
        groups.append({"label": "Unique", "rows": unique_rows})

    return groups


def safe_group_filename(label, used_names):
    base = re.sub(INVALID_FILENAME_CHARS, "_", label).strip() or "Group"
    base = base[:80]
    candidate = base
    counter = 2
    while candidate in used_names:
        candidate = f"{base}_{counter}"
        counter += 1
    used_names.add(candidate)
    return candidate


def safe_sheet_name(label, used_names):
    base = re.sub(INVALID_SHEET_CHARS, "_", label).strip() or "Group"
    base = base[:MAX_SHEET_NAME_LEN]
    candidate = base
    counter = 2
    while candidate in used_names:
        suffix = f"_{counter}"
        candidate = base[: MAX_SHEET_NAME_LEN - len(suffix)] + suffix
        counter += 1
    used_names.add(candidate)
    return candidate


def _write_group_sheet(out_ws, header_cells, src_ws, max_col, row_indices):
    for c_idx, cell in enumerate(header_cells, start=1):
        target = out_ws.cell(row=1, column=c_idx, value=cell.value)
        if cell.has_style:
            target.font = copy(cell.font)
            target.fill = copy(cell.fill)
            target.border = copy(cell.border)
            target.alignment = copy(cell.alignment)
            target.number_format = cell.number_format

    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        src_dim = src_ws.column_dimensions.get(letter)
        if src_dim and src_dim.width:
            out_ws.column_dimensions[letter].width = src_dim.width

    out_row = 2
    for src_row_idx in row_indices:
        for c_idx in range(1, max_col + 1):
            src_cell = src_ws.cell(row=src_row_idx, column=c_idx)
            target = out_ws.cell(row=out_row, column=c_idx, value=src_cell.value)
            if src_cell.number_format and src_cell.number_format != "General":
                target.number_format = src_cell.number_format
        out_row += 1

    out_ws.freeze_panes = "A2"


def _build_group_workbook_from_ws(src_ws, header_row, row_indices):
    header_cells = list(src_ws[header_row])
    max_col = src_ws.max_column

    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "Sheet1"
    _write_group_sheet(out_ws, header_cells, src_ws, max_col, row_indices)

    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    return buf


def build_group_workbook(source_path, sheet_name, header_row, row_indices):
    src_wb = openpyxl.load_workbook(source_path, data_only=True)
    return _build_group_workbook_from_ws(src_wb[sheet_name], header_row, row_indices)


def build_files_zip(source_path, sheet_name, header_row, groups):
    src_wb = openpyxl.load_workbook(source_path, data_only=True)
    src_ws = src_wb[sheet_name]

    buf = io.BytesIO()
    used_names = set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for group in groups:
            filename = safe_group_filename(group["label"], used_names) + ".xlsx"
            wb_buf = _build_group_workbook_from_ws(src_ws, header_row, group["rows"])
            zf.writestr(filename, wb_buf.getvalue())
    buf.seek(0)
    return buf


def build_multi_sheet_workbook(source_path, sheet_name, header_row, groups):
    src_wb = openpyxl.load_workbook(source_path, data_only=True)
    src_ws = src_wb[sheet_name]
    header_cells = list(src_ws[header_row])
    max_col = src_ws.max_column

    out_wb = openpyxl.Workbook()
    out_wb.remove(out_wb.active)
    used_names = set()

    for group in groups:
        out_ws = out_wb.create_sheet(title=safe_sheet_name(group["label"], used_names))
        _write_group_sheet(out_ws, header_cells, src_ws, max_col, group["rows"])

    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    return buf
