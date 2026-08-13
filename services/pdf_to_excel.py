import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from services.pdf_extraction import combine_blocks, extract_blocks

HEADER_FONT = Font(bold=True)
ALT_ROW_FILL = PatternFill("solid", fgColor="F6F7FB")
THIN_SIDE = Side(style="thin", color="D9D9D9")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
MIN_COL_WIDTH = 8
MAX_COL_WIDTH = 60


def _write_plan(ws, plan):
    header_rows = []
    info_rows = []
    text_rows = set()
    data_row_aligns = {}

    for row_idx, entry in enumerate(plan, start=1):
        if entry["kind"] == "blank":
            continue
        for col_idx, value in enumerate(entry["cells"], start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        if entry["kind"] == "header":
            header_rows.append(row_idx)
        elif entry["kind"] == "info":
            info_rows.append(row_idx)
        else:
            if entry["is_text"]:
                text_rows.add(row_idx)
            if entry["align"]:
                data_row_aligns[row_idx] = entry["align"]

    return header_rows, info_rows, text_rows, data_row_aligns


def _style_worksheet(ws, header_rows, info_rows, text_rows, data_row_aligns):
    max_row, max_col = ws.max_row, ws.max_column
    if max_row == 0 or max_col == 0:
        return

    header_set = set(header_rows)
    info_set = set(info_rows)
    data_parity = 0

    for row_idx in range(1, max_row + 1):
        row_cells = ws[row_idx]
        if all(cell.value is None for cell in row_cells):
            continue  # blank separator row between sections

        for cell in row_cells:
            if cell.value is not None:
                cell.border = THIN_BORDER

        if row_idx in header_set:
            for cell in row_cells:
                if cell.value is not None:
                    cell.font = HEADER_FONT
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            data_parity = 0
            continue

        if row_idx in info_set:
            # Context lines pulled from above the header (title banners,
            # "Product Name: ...", date ranges) — kept, but visually set
            # apart from both the header and the striped data rows.
            for cell in row_cells:
                if cell.value is not None:
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
            continue

        if data_parity % 2 == 1:
            for cell in row_cells:
                if cell.value is not None:
                    cell.fill = ALT_ROW_FILL
        data_parity += 1

        if row_idx in text_rows:
            for cell in row_cells:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        elif row_idx in data_row_aligns:
            align_row = data_row_aligns[row_idx]
            for col_idx, cell in enumerate(row_cells, start=1):
                if col_idx <= len(align_row) and align_row[col_idx - 1]:
                    cell.alignment = Alignment(horizontal=align_row[col_idx - 1], vertical="center")

    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        lengths = [len(str(cell.value)) for cell in ws[letter] if cell.value is not None]
        width = max(lengths, default=MIN_COL_WIDTH) + 2
        ws.column_dimensions[letter].width = max(MIN_COL_WIDTH, min(width, MAX_COL_WIDTH))


def convert_pdf_to_excel(input_path, output_path):
    # Extract everything before touching the output workbook: a parsing
    # failure here (e.g. a corrupt/non-PDF upload) should surface
    # pdfplumber's real error rather than a confusing failure from saving
    # an empty workbook.
    blocks = extract_blocks(input_path)
    if not blocks:
        blocks = [
            {
                "header": ["Note"],
                "info_rows": [],
                "rows": [["No extractable text or tables found in this PDF"]],
                "aligns": None,
                "is_text": False,
            }
        ]

    plan = combine_blocks(blocks)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    header_rows, info_rows, text_rows, data_row_aligns = _write_plan(ws, plan)
    _style_worksheet(ws, header_rows, info_rows, text_rows, data_row_aligns)

    wb.save(output_path)
    return output_path
