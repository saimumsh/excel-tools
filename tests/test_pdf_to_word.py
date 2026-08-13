import io
import os

import openpyxl
import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from app import app

DOCX_MIMETYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
BANGLA_FONT_PATH = os.path.join(os.path.dirname(__file__), "fixtures", "NotoSansBengali.ttf")


@pytest.fixture
def client():
    app.config["TESTING"] = True
    with app.test_client() as client:
        yield client


def make_xlsx_bytes():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Score"])
    ws.append(["Alice", 90])
    ws.append(["Bob", 85])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _table_rows(table):
    return [[cell.text for cell in row.cells] for row in table.rows]


def test_convert_pdf_to_word_success(client):
    excel_res = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (make_xlsx_bytes(), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    assert excel_res.status_code == 200

    res = client.post(
        "/api/v1/convert/pdf-to-word",
        data={"file": (io.BytesIO(excel_res.data), "sample.pdf")},
        content_type="multipart/form-data",
    )

    assert res.status_code == 200
    assert res.content_type == DOCX_MIMETYPE

    doc = Document(io.BytesIO(res.data))
    assert len(doc.tables) == 1
    assert _table_rows(doc.tables[0]) == [["Name", "Score"], ["Alice", "90"], ["Bob", "85"]]


def test_pdf_to_word_rejects_missing_file(client):
    res = client.post("/api/v1/convert/pdf-to-word", data={}, content_type="multipart/form-data")
    assert res.status_code == 400


def test_pdf_to_word_rejects_bad_extension(client):
    data = {"file": (io.BytesIO(b"not a pdf"), "sample.txt")}
    res = client.post("/api/v1/convert/pdf-to-word", data=data, content_type="multipart/form-data")
    assert res.status_code == 400


def test_pdf_to_word_download_names_are_unique_per_request(client):
    excel_res = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (make_xlsx_bytes(), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    pdf_bytes = excel_res.data

    res1 = client.post(
        "/api/v1/convert/pdf-to-word",
        data={"file": (io.BytesIO(pdf_bytes), "sample.pdf")},
        content_type="multipart/form-data",
    )
    res2 = client.post(
        "/api/v1/convert/pdf-to-word",
        data={"file": (io.BytesIO(pdf_bytes), "sample.pdf")},
        content_type="multipart/form-data",
    )

    name1 = res1.headers["Content-Disposition"]
    name2 = res2.headers["Content-Disposition"]
    assert name1 != name2
    assert "sample" in name1 and "sample" in name2


def test_pdf_to_word_multipage_table_stays_one_table_per_page(tmp_path):
    # Unlike pdf_to_excel (which merges a same-header table repeated across
    # pages into one continuous sheet), pdf2docx reconstructs the document
    # as it actually appears on the page — one table per page, each
    # repeating the header row, since that's genuinely three separate
    # tables in the source PDF's layout. This is a deliberate fidelity
    # tradeoff, not a bug: "as like as pdf" means matching what's on the
    # page, not re-merging it.
    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_word import convert_pdf_to_word

    source_path = tmp_path / "source.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount"])
    for i in range(60):
        ws.append([f"Customer {i}", 100 + i])
    wb.save(source_path)

    pdf_path = tmp_path / "source.pdf"
    convert_excel_to_pdf(str(source_path), str(pdf_path))

    import pdfplumber

    with pdfplumber.open(str(pdf_path)) as pdf:
        page_count = len(pdf.pages)
    assert page_count > 1  # sanity check: this really does span multiple pages

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    doc = Document(str(docx_path))
    assert len(doc.tables) == page_count
    for table in doc.tables:
        assert _table_rows(table)[0] == ["Customer", "Amount"]

    last_row = _table_rows(doc.tables[-1])[-1]
    assert last_row == ["Customer 59", "159"]


def test_pdf_to_word_keeps_distinct_tables_separate(tmp_path):
    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_word import convert_pdf_to_word

    source_path = tmp_path / "source.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Sales"
    ws1.append(["Region", "Revenue"])
    ws1.append(["North", 100])
    ws2 = wb.create_sheet("Inventory")
    ws2.append(["Item", "Stock"])
    ws2.append(["Widget", 50])
    wb.save(source_path)

    pdf_path = tmp_path / "source.pdf"
    convert_excel_to_pdf(str(source_path), str(pdf_path))

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    doc = Document(str(docx_path))
    assert len(doc.tables) == 2

    all_first_rows = [_table_rows(t)[0] for t in doc.tables]
    assert ["Region", "Revenue"] in all_first_rows
    assert ["Item", "Stock"] in all_first_rows


def test_pdf_to_word_preserves_a_merged_title_banner_above_the_header(tmp_path):
    # The source PDF renders the banner as a genuinely merged/spanning table
    # cell above the header row (that's how excel_to_pdf/reportlab draws
    # it), so pdf2docx reconstructs it the same way — a merged first row in
    # the same Word table, faithful to the actual PDF layout rather than
    # extracted out into a separate paragraph.
    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_word import convert_pdf_to_word

    source_path = tmp_path / "source.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Report"
    ws.merge_cells("A1:D1")
    ws["A1"] = "Quarterly Sales Report"
    headers = ["Region", "Revenue", "Growth", "Notes"]
    for col, h in enumerate(headers, start=1):
        ws.cell(row=2, column=col, value=h)
    rows = [
        ("North", 125000, 8.3, "Strong"),
        ("South", 98000, -2.0, "Weak"),
    ]
    for r_idx, row in enumerate(rows, start=3):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    wb.save(source_path)

    pdf_path = tmp_path / "source.pdf"
    convert_excel_to_pdf(str(source_path), str(pdf_path))

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    doc = Document(str(docx_path))
    assert len(doc.tables) == 1
    rows_out = _table_rows(doc.tables[0])
    assert rows_out[0][0] == "Quarterly Sales Report"  # banner not dropped
    assert rows_out[1] == ["Region", "Revenue", "Growth", "Notes"]
    assert ["North", "125000", "8.3", "Strong"] in rows_out


def test_pdf_to_word_plain_text_page_becomes_paragraphs_not_table(tmp_path):
    from reportlab.pdfgen import canvas

    from services.pdf_to_word import convert_pdf_to_word

    pdf_path = tmp_path / "prose.pdf"
    c = canvas.Canvas(str(pdf_path))
    c.drawString(72, 750, "This is a plain prose paragraph with no table.")
    c.drawString(72, 730, "It should render as paragraphs, not a one-column table.")
    c.save()

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    doc = Document(str(docx_path))
    assert doc.tables == []
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "This is a plain prose paragraph with no table." in text
    assert "It should render as paragraphs, not a one-column table." in text


def test_pdf_to_word_cell_alignment_carries_over(tmp_path):
    from openpyxl.styles import Alignment as XlAlignment

    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_word import convert_pdf_to_word

    source_path = tmp_path / "source.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Region", "Revenue", "Growth"])
    ws.append(["North", 125000, 8.3])
    ws["A2"].alignment = XlAlignment(horizontal="left")
    ws["B2"].alignment = XlAlignment(horizontal="right")
    ws["C2"].alignment = XlAlignment(horizontal="center")
    wb.save(source_path)

    pdf_path = tmp_path / "source.pdf"
    convert_excel_to_pdf(str(source_path), str(pdf_path))

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    doc = Document(str(docx_path))
    data_row = doc.tables[0].rows[1]
    assert data_row.cells[0].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert data_row.cells[1].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert data_row.cells[2].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER


def test_pdf_to_word_preserves_bold_headings_in_prose(tmp_path):
    # A resume-style prose document (bold name/section headers, plain body
    # text) needs its formatting preserved, not flattened into a
    # plain-text/table dump — this is the core behavior that motivated
    # moving off the table-extraction-based approach.
    from reportlab.pdfgen import canvas

    from services.pdf_to_word import convert_pdf_to_word

    pdf_path = tmp_path / "resume.pdf"
    c = canvas.Canvas(str(pdf_path))
    c.setFont("Helvetica-Bold", 20)
    c.drawString(72, 760, "Jane Doe")
    c.setFont("Helvetica-Bold", 12)
    c.drawString(72, 690, "SUMMARY")
    c.setFont("Helvetica", 10)
    c.drawString(72, 660, "Experienced engineer with a background in distributed systems.")
    c.save()

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    result_doc = Document(str(docx_path))
    paragraphs_by_text = {p.text.strip(): p for p in result_doc.paragraphs if p.text.strip()}

    name_paragraph = paragraphs_by_text["Jane Doe"]
    assert any(run.bold for run in name_paragraph.runs)

    heading_paragraph = paragraphs_by_text["SUMMARY"]
    assert any(run.bold for run in heading_paragraph.runs)

    body_paragraph = paragraphs_by_text["Experienced engineer with a background in distributed systems."]
    assert not any(run.bold for run in body_paragraph.runs)


@pytest.mark.skipif(not os.path.exists(BANGLA_FONT_PATH), reason="Bangla font fixture missing")
def test_pdf_to_word_preserves_bangla_unicode_text(tmp_path):
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas

    from services.pdf_to_word import convert_pdf_to_word

    pdfmetrics.registerFont(TTFont("Bangla", BANGLA_FONT_PATH))
    pdf_path = tmp_path / "bangla.pdf"
    c = canvas.Canvas(str(pdf_path))
    c.setFont("Bangla", 14)
    c.drawString(100, 750, "নাম")
    c.drawString(220, 750, "বেতন")
    c.drawString(100, 730, "করিম")
    c.drawString(220, 730, "৫০০০০")
    c.save()

    docx_path = tmp_path / "result.docx"
    convert_pdf_to_word(str(pdf_path), str(docx_path))

    result_doc = Document(str(docx_path))
    text = "\n".join(p.text for p in result_doc.paragraphs)
    assert "নাম" in text
    assert "বেতন" in text
    assert "করিম" in text
    assert "৫০০০০" in text
