import openpyxl
import pdfplumber
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

TEXT_STRATEGY_SETTINGS = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
    "intersection_tolerance": 5,
}

HEADER_FONT = Font(bold=True)
ALT_ROW_FILL = PatternFill("solid", fgColor="F6F7FB")
THIN_SIDE = Side(style="thin", color="D9D9D9")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
MIN_COL_WIDTH = 8
MAX_COL_WIDTH = 60
ALIGNMENT_MARGIN_RATIO = 0.1


def _clean(value):
    if value is None:
        return None
    text = " ".join(str(value).split())
    return text or None


def _cell_text(page, bbox):
    if bbox is None:
        return None
    return _clean(page.crop(bbox).extract_text())


def _cell_alignment(page, bbox):
    if bbox is None:
        return None
    words = page.crop(bbox).extract_words()
    if not words:
        return None
    width = bbox[2] - bbox[0]
    if width <= 0:
        return None
    left_margin = min(w["x0"] for w in words) - bbox[0]
    right_margin = bbox[2] - max(w["x1"] for w in words)
    if abs(left_margin - right_margin) < width * ALIGNMENT_MARGIN_RATIO:
        return "center"
    return "left" if left_margin < right_margin else "right"


def _extract_line_based(page):
    """Ruled-line tables: row/column boundaries come from actual drawn lines,
    so per-cell bbox cropping is reliable — this is what gives us proper
    merge detection (a bbox of None means "covered by a colspan from an
    earlier column") and per-cell text alignment.
    """
    results = []
    for table in page.find_tables():
        if not table.rows:
            continue
        texts, aligns = [], []
        for row in table.rows:
            text_row = [_cell_text(page, bbox) for bbox in row.cells]
            if not any(text_row):
                continue
            texts.append(text_row)
            aligns.append([_cell_alignment(page, bbox) for bbox in row.cells])
        if texts:
            results.append((texts, aligns))
    return results


def _extract_text_based(page):
    """Borderless tables: row/column boundaries are inferred from text
    whitespace gaps, which are too fuzzy for reliable per-cell bbox cropping
    (glyph ascenders/descenders bleed across tightly-packed row boundaries).
    Falls back to pdfplumber's own value-assembly instead, with no bbox
    info — so no merge detection or alignment for this path.
    """
    results = []
    for table in page.extract_tables(table_settings=TEXT_STRATEGY_SETTINGS):
        if not table:
            continue
        texts = [row for row in ([_clean(cell) for cell in row] for row in table) if any(row)]
        if texts:
            results.append((texts, None))
    return results


def _extract_tables_from_page(page):
    results = _extract_line_based(page)
    if results:
        return results
    return _extract_text_based(page)


def _find_header_index(texts):
    """First row where every column has a distinct, non-blank value.

    Rows before this (e.g. a merged title banner spanning the table width,
    which shows up as one populated cell plus a run of Nones) are treated as
    decorative, not data, and are dropped — otherwise a banner row with
    blank/merged columns gets mistaken for the header and the real column
    labels end up demoted into the data instead.
    """
    for idx, row in enumerate(texts):
        if row and all(row) and len(set(row)) == len(row):
            return idx
    return None


def _texts_to_block(texts, aligns):
    """Turns one extracted table's rows into a block: {header, info_rows,
    rows, aligns, is_text}. `header` is None when no row looks like a clean
    header (the whole table is then treated as headerless data).

    `info_rows` holds whatever came *before* the detected header — a title
    banner, a "Product Name: ..." line, a date-range line, and the like.
    Those rows fail the header check (blank/merged cells, or not unique),
    but they're still real content, not decoration to throw away — a
    banner naming which product a report covers is exactly the kind of
    thing a reader still needs after the PDF is gone. They're kept and
    written above the header rather than silently dropped.
    """
    if not texts:
        return None

    header_idx = _find_header_index(texts)
    if header_idx is None:
        rows = [[cell or "" for cell in row] for row in texts]
        return {"header": None, "info_rows": [], "rows": rows, "aligns": None, "is_text": False}

    info_rows = [[cell or "" for cell in row] for row in texts[:header_idx]]
    header = [cell or "" for cell in texts[header_idx]]
    data_rows = [[cell or "" for cell in row] for row in texts[header_idx + 1 :]]
    data_aligns = aligns[header_idx + 1 :] if aligns is not None else None
    return {"header": header, "info_rows": info_rows, "rows": data_rows, "aligns": data_aligns, "is_text": False}


def _extract_blocks(input_path):
    """Walks every page and returns one block per detected table (or, for
    pages with no table, one block of plain text lines) — in page order,
    all destined for a single combined sheet rather than one sheet per page.
    """
    blocks = []

    with pdfplumber.open(input_path) as pdf:
        for page in pdf.pages:
            tables = _extract_tables_from_page(page)

            if tables:
                for texts, aligns in tables:
                    block = _texts_to_block(texts, aligns)
                    if block and (block["rows"] or block["header"] or block["info_rows"]):
                        blocks.append(block)
            else:
                text = page.extract_text() or ""
                lines = [line for line in (l.strip() for l in text.splitlines()) if line]
                if lines:
                    blocks.append(
                        {
                            "header": ["Text"],
                            "info_rows": [],
                            "rows": [[line] for line in lines],
                            "aligns": None,
                            "is_text": True,
                        }
                    )

    return blocks


def _combine_blocks(blocks):
    """Flattens blocks into one ordered row plan for a single sheet.

    Consecutive blocks whose header matches exactly (the common case: a
    table that continues across pages, repeating the same column headers)
    are merged seamlessly — the header is written once and every block's
    rows are stacked beneath it. A block with a different header (a
    genuinely different table) starts a new section: a blank separator row,
    then its own header, so distinct tables stay visually distinguishable
    while still living in the one sheet.
    """
    plan = []
    current_header = "__unset__"  # sentinel, distinct from a real None header

    for block in blocks:
        header = block["header"]
        if header != current_header:
            if plan:
                plan.append({"kind": "blank", "cells": [], "align": None, "is_text": False})
            for info_row in block["info_rows"]:
                plan.append({"kind": "info", "cells": info_row, "align": None, "is_text": False})
            if header is not None:
                plan.append({"kind": "header", "cells": header, "align": None, "is_text": block["is_text"]})
            current_header = header

        for row_idx, row in enumerate(block["rows"]):
            align = block["aligns"][row_idx] if block["aligns"] else None
            plan.append({"kind": "data", "cells": row, "align": align, "is_text": block["is_text"]})

    return plan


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
    blocks = _extract_blocks(input_path)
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

    plan = _combine_blocks(blocks)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    header_rows, info_rows, text_rows, data_row_aligns = _write_plan(ws, plan)
    _style_worksheet(ws, header_rows, info_rows, text_rows, data_row_aligns)

    wb.save(output_path)
    return output_path
