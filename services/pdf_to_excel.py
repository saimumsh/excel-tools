import pandas as pd
import pdfplumber
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

TEXT_STRATEGY_SETTINGS = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
    "intersection_tolerance": 5,
}

HEADER_FILL = PatternFill("solid", fgColor="2D6CDF")
HEADER_FONT = Font(bold=True, color="FFFFFF")
ALT_ROW_FILL = PatternFill("solid", fgColor="F6F7FB")
THIN_SIDE = Side(style="thin", color="D9D9D9")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
MIN_COL_WIDTH = 8
MAX_COL_WIDTH = 60


def _clean(value):
    if value is None:
        return ""
    return " ".join(str(value).split())


def _extract_tables(page):
    tables = [t for t in page.extract_tables() if t]
    if tables:
        return tables
    return [t for t in page.extract_tables(table_settings=TEXT_STRATEGY_SETTINGS) if t]


def _table_to_df(table):
    table = [[_clean(cell) for cell in row] for row in table]
    table = [row for row in table if any(cell for cell in row)]
    if not table:
        return pd.DataFrame(), False

    header, rows = table[0], table[1:]
    header_usable = header and all(h for h in header) and len(set(header)) == len(header)
    if header_usable:
        return pd.DataFrame(rows, columns=header), True
    return pd.DataFrame(table), False


def _extract_sheets(input_path):
    sheets = []

    with pdfplumber.open(input_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            tables = _extract_tables(page)

            if tables:
                for table_num, table in enumerate(tables, start=1):
                    df, has_header = _table_to_df(table)
                    if df.empty:
                        continue
                    sheet_name = f"Page{page_num}_Table{table_num}"[:31]
                    sheets.append((sheet_name, df, has_header, False))
            else:
                text = page.extract_text() or ""
                lines = [_clean(line) for line in text.splitlines() if line.strip()]
                if lines:
                    df = pd.DataFrame(lines, columns=["Text"])
                    sheets.append((f"Page{page_num}"[:31], df, True, True))

    if not sheets:
        note = pd.DataFrame({"Note": ["No extractable text or tables found in this PDF"]})
        sheets.append(("Sheet1", note, True, False))

    return sheets


def _style_worksheet(ws, has_header, is_text_sheet):
    max_row, max_col = ws.max_row, ws.max_column
    if max_row == 0 or max_col == 0:
        return

    for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
        for cell in row:
            cell.border = THIN_BORDER

    if has_header:
        for cell in ws[1]:
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"

    data_start = 2 if has_header else 1
    for offset, row_idx in enumerate(range(data_start, max_row + 1)):
        if offset % 2 == 1:
            for cell in ws[row_idx]:
                cell.fill = ALT_ROW_FILL
        if is_text_sheet:
            for cell in ws[row_idx]:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        lengths = [len(str(cell.value)) for cell in ws[letter] if cell.value is not None]
        width = max(lengths, default=MIN_COL_WIDTH) + 2
        ws.column_dimensions[letter].width = max(MIN_COL_WIDTH, min(width, MAX_COL_WIDTH))


def convert_pdf_to_excel(input_path, output_path):
    # Extract everything before opening the writer: a parsing failure here
    # (e.g. a corrupt/non-PDF upload) should surface pdfplumber's real error
    # rather than openpyxl's confusing "no visible sheet" error from saving
    # an empty workbook.
    sheets = _extract_sheets(input_path)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df, has_header, is_text_sheet in sheets:
            df.to_excel(writer, sheet_name=sheet_name, index=False, header=has_header)
            _style_worksheet(writer.sheets[sheet_name], has_header, is_text_sheet)

    return output_path
