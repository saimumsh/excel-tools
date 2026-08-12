import datetime
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

DEFAULT_HEADER_BG = colors.HexColor("#2d6cdf")
DEFAULT_COLUMN_WIDTH_CHARS = 10
ALIGN_MAP = {"left": TA_LEFT, "center": TA_CENTER, "right": TA_RIGHT, "justify": TA_LEFT}


def _hex_color(argb):
    if not isinstance(argb, str) or len(argb) < 6:
        return None
    rgb = argb[-6:]
    if rgb.upper() in ("000000", "FFFFFF") and len(argb) == 8 and argb[:2] == "00":
        return None  # fully transparent
    try:
        return colors.HexColor(f"#{rgb}")
    except ValueError:
        return None


def _fill_color(cell):
    fill = cell.fill
    if fill is None or fill.patternType != "solid":
        return None
    return _hex_color(fill.fgColor.rgb if fill.fgColor else None)


def _font_color(cell):
    font = cell.font
    if font is None or font.color is None:
        return None
    return _hex_color(font.color.rgb)


def _alignment(cell):
    horizontal = cell.alignment.horizontal if cell.alignment else None
    return ALIGN_MAP.get(horizontal, TA_LEFT)


def _format_value(cell):
    value = cell.value
    if value is None:
        return ""
    fmt = (cell.number_format or "General").lower()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if "%" in fmt:
            return f"{value * 100:.2f}%"
        for symbol in ("$", "€", "£"):
            if symbol in fmt:
                return f"{symbol}{value:,.2f}"
        if "0.00" in fmt:
            return f"{value:,.2f}"
        if "#,##0" in fmt:
            return f"{value:,.0f}"
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.strftime("%Y-%m-%d")
    return str(value)


def _column_widths(ws, usable_width):
    weights = []
    for col_idx in range(1, ws.max_column + 1):
        dim = ws.column_dimensions.get(get_column_letter(col_idx))
        weights.append(dim.width if dim and dim.width else DEFAULT_COLUMN_WIDTH_CHARS)
    total = sum(weights) or 1
    min_width = usable_width * 0.04
    return [max(usable_width * (w / total), min_width) for w in weights]


def _cell_paragraph(cell, is_header, header_has_explicit_fill):
    bold = bool(cell.font and cell.font.bold) or (is_header and not header_has_explicit_fill)

    text_color = _font_color(cell)
    if text_color is None:
        text_color = colors.white if (is_header and not header_has_explicit_fill) else colors.black

    style = ParagraphStyle(
        name="cell",
        fontName="Helvetica-Bold" if bold else "Helvetica",
        fontSize=8,
        leading=10,
        textColor=text_color,
        alignment=_alignment(cell),
    )
    # Cell text is escaped since reportlab Paragraphs interpret it as markup.
    return Paragraph(escape(_format_value(cell)), style)


def _build_table(ws, rows, col_widths):
    header_has_explicit_fill = any(_fill_color(cell) for cell in rows[0])

    data = [
        [_cell_paragraph(cell, is_header=(r_idx == 0), header_has_explicit_fill=header_has_explicit_fill) for cell in row]
        for r_idx, row in enumerate(rows)
    ]

    commands = [
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]
    if not header_has_explicit_fill:
        commands.append(("BACKGROUND", (0, 0), (-1, 0), DEFAULT_HEADER_BG))

    for r_idx, row in enumerate(rows):
        for c_idx, cell in enumerate(row):
            fill = _fill_color(cell)
            if fill:
                commands.append(("BACKGROUND", (c_idx, r_idx), (c_idx, r_idx), fill))

    for merged_range in ws.merged_cells.ranges:
        if merged_range.max_row > len(rows):
            continue
        commands.append(
            (
                "SPAN",
                (merged_range.min_col - 1, merged_range.min_row - 1),
                (merged_range.max_col - 1, merged_range.max_row - 1),
            )
        )

    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle(commands))
    return table


def convert_excel_to_pdf(input_path, output_path):
    wb = openpyxl.load_workbook(input_path, data_only=True)

    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(
        output_path,
        pagesize=landscape(A4),
        leftMargin=24,
        rightMargin=24,
        topMargin=24,
        bottomMargin=24,
    )
    story = []

    for i, sheet_name in enumerate(wb.sheetnames):
        ws = wb[sheet_name]
        if i > 0:
            story.append(PageBreak())

        story.append(Paragraph(sheet_name, styles["Heading2"]))
        story.append(Spacer(1, 10))

        if ws.max_row < 1 or ws.max_column < 1:
            continue

        rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column))
        col_widths = _column_widths(ws, doc.width)
        story.append(_build_table(ws, rows, col_widths))

    doc.build(story)
    return output_path
