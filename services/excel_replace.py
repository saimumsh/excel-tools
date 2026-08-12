import openpyxl
from openpyxl.styles import Font, PatternFill

REQUIRED_HEADERS = ("Old Name", "New Name")

SAMPLE_ROWS = [
    ("ABC Corp", "ABC Corporation"),
    ("XYZ Ltd", "XYZ Limited"),
    ("Acme Inc", "Acme Incorporated"),
]


def build_sample_mapping_workbook():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Mapping"
    ws.append(list(REQUIRED_HEADERS))
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2D6CDF")
    for old, new in SAMPLE_ROWS:
        ws.append([old, new])
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 22
    return wb


def _normalize(value):
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def _build_mapping_from_rows(rows):
    mapping = {}
    warnings = []
    blank_skipped = 0
    duplicates = 0

    for old_raw, new_raw in rows:
        old_val = _normalize(old_raw)
        if old_val is None:
            blank_skipped += 1
            continue
        if old_val in mapping:
            duplicates += 1
        mapping[old_val] = new_raw

    if blank_skipped:
        warnings.append(f"{blank_skipped} row(s) with a blank Old value were skipped")
    if duplicates:
        warnings.append(f"{duplicates} duplicate Old value(s) found — the last one was used")

    return mapping, warnings


def build_replacement_map(mapping_path):
    wb = openpyxl.load_workbook(mapping_path, data_only=True)
    ws = wb.active

    header_row = next(ws.iter_rows(min_row=1, max_row=1), None)
    headers = [cell.value for cell in header_row] if header_row else []
    missing = [h for h in REQUIRED_HEADERS if h not in headers]
    if missing:
        raise ValueError(f"Mapping file must have columns: {', '.join(REQUIRED_HEADERS)}")

    old_idx = headers.index("Old Name")
    new_idx = headers.index("New Name")

    def rows():
        for row in ws.iter_rows(min_row=2, values_only=True):
            old_val = row[old_idx] if old_idx < len(row) else None
            new_val = row[new_idx] if new_idx < len(row) else None
            yield old_val, new_val

    return _build_mapping_from_rows(rows())


def build_replacement_map_from_pairs(pairs):
    if not isinstance(pairs, list):
        raise ValueError("Mapping data must be a list of Old/New pairs")

    def rows():
        for pair in pairs:
            if not isinstance(pair, dict):
                continue
            yield pair.get("old"), pair.get("new")

    return _build_mapping_from_rows(rows())


def compute_replacements(main_path, mapping):
    wb = openpyxl.load_workbook(main_path)

    plan = []
    per_sheet = {}

    for ws in wb.worksheets:
        count = 0
        for row in ws.iter_rows():
            for cell in row:
                key = _normalize(cell.value)
                if key is not None and key in mapping:
                    plan.append(
                        {
                            "sheet": ws.title,
                            "cell": cell.coordinate,
                            "old": cell.value,
                            "new": mapping[key],
                        }
                    )
                    count += 1
        if count:
            per_sheet[ws.title] = count

    return plan, len(plan), per_sheet


def apply_replacements(main_path, plan, output_path):
    wb = openpyxl.load_workbook(main_path)
    for change in plan:
        wb[change["sheet"]][change["cell"]] = change["new"]
    wb.save(output_path)
    return len(plan)
