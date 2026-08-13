import io

import openpyxl
import pdfplumber
import pytest
from openpyxl.styles import Font, PatternFill

from app import app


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


def test_convert_excel_to_pdf_success(client):
    data = {"file": (make_xlsx_bytes(), "sample.xlsx")}
    res = client.post("/api/v1/convert/excel-to-pdf", data=data, content_type="multipart/form-data")

    assert res.status_code == 200
    assert res.content_type == "application/pdf"
    assert res.data.startswith(b"%PDF")


def test_convert_rejects_missing_file(client):
    res = client.post("/api/v1/convert/excel-to-pdf", data={}, content_type="multipart/form-data")
    assert res.status_code == 400


def test_convert_rejects_bad_extension(client):
    data = {"file": (io.BytesIO(b"not an excel file"), "sample.txt")}
    res = client.post("/api/v1/convert/excel-to-pdf", data=data, content_type="multipart/form-data")
    assert res.status_code == 400


def test_convert_download_names_are_unique_per_request(client):
    res1 = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (make_xlsx_bytes(), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    res2 = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (make_xlsx_bytes(), "sample.xlsx")},
        content_type="multipart/form-data",
    )

    name1 = res1.headers["Content-Disposition"]
    name2 = res2.headers["Content-Disposition"]

    assert name1 != name2
    assert "sample" in name1 and "sample" in name2


def test_pdf_to_excel_round_trip(client):
    # Generate a real PDF via the excel-to-pdf endpoint, then convert it back.
    excel_res = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (make_xlsx_bytes(), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    assert excel_res.status_code == 200
    pdf_bytes = excel_res.data

    data = {"file": (io.BytesIO(pdf_bytes), "sample.pdf")}
    res = client.post("/api/v1/convert/pdf-to-excel", data=data, content_type="multipart/form-data")

    assert res.status_code == 200
    assert res.content_type == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    rows = [[cell.value for cell in row] for row in ws.iter_rows()]
    assert rows[0] == ["Name", "Score"]
    assert ["Alice", "90"] in rows


def test_pdf_to_excel_rejects_missing_file(client):
    res = client.post("/api/v1/convert/pdf-to-excel", data={}, content_type="multipart/form-data")
    assert res.status_code == 400


def test_pdf_to_excel_rejects_bad_extension(client):
    data = {"file": (io.BytesIO(b"not a pdf"), "sample.txt")}
    res = client.post("/api/v1/convert/pdf-to-excel", data=data, content_type="multipart/form-data")
    assert res.status_code == 400


def test_excel_to_pdf_preserves_header_fill_color(client):
    wb = openpyxl.Workbook()
    ws = wb.active
    for col, value in enumerate(["Region", "Revenue"], start=1):
        cell = ws.cell(row=1, column=col, value=value)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4FB0")
    ws.append(["North", 125000.5])
    ws["B2"].number_format = "$#,##0.00"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    res = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (buf, "styled.xlsx")},
        content_type="multipart/form-data",
    )
    assert res.status_code == 200

    with pdfplumber.open(io.BytesIO(res.data)) as pdf:
        page = pdf.pages[0]
        text = page.extract_text()
        header_fill = page.rects[0]["non_stroking_color"]

    assert "$125,000.50" in text
    # PatternFill fgColor 1F4FB0 -> RGB fractions (0.12, 0.31, 0.69)
    assert header_fill == pytest.approx((0.121569, 0.309804, 0.690196), abs=1e-4)


def test_excel_to_pdf_wraps_long_headers_instead_of_overlapping(client):
    # Regression test: many narrow columns with long headers (e.g. a
    # real-world "LC Invoice Statement" export) used to overflow into the
    # neighboring column instead of wrapping, producing run-together text
    # like "Invoice NumberInvoice Date".
    wb = openpyxl.Workbook()
    ws = wb.active
    headers = [
        "SL", "Customer Name", "Invoice Number", "Invoice Date", "ETA Date",
        "Product Name", "Indent Qty", "LC Qty", "Invoice Qty", "Loan Given",
        "Loan Taken", "Remarks",
    ]
    ws.append(headers)
    ws.append([1, "Gramtech Knit Dyeing", "9064593905", "08-Jan-2026", "12-Jan-2026",
                "Sirrix NE liq", 9750, 2250, 2250, 1910, 0, ""])
    widths = {"A": 4, "B": 30, "C": 10, "D": 10, "E": 10, "F": 12, "G": 8, "H": 6, "I": 8, "J": 8, "K": 8, "L": 8}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    res = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (buf, "lc_invoice.xlsx")},
        content_type="multipart/form-data",
    )
    assert res.status_code == 200

    with pdfplumber.open(io.BytesIO(res.data)) as pdf:
        words = pdf.pages[0].extract_words()

    # "Invoice Number" and "Invoice Date" are adjacent columns that used to
    # run together. Their words must occupy disjoint x-ranges.
    number_words = [w for w in words if w["text"] in ("Invoice", "Number") and w["x0"] < 300]
    date_words = [w for w in words if w["text"] in ("Invoice", "Date") and w["x0"] >= 300]
    assert number_words and date_words
    assert max(w["x1"] for w in number_words) <= min(w["x0"] for w in date_words)

    # "Loan Given" and "Loan Taken" are the other adjacent pair from the bug report.
    given_words = [w for w in words if w["text"] in ("Loan", "Given") and w["x0"] < 720]
    taken_words = [w for w in words if w["text"] in ("Loan", "Taken") and w["x0"] >= 720]
    assert given_words and taken_words
    assert max(w["x1"] for w in given_words) <= min(w["x0"] for w in taken_words)


def test_pdf_to_excel_extracts_borderless_table(tmp_path):
    from reportlab.pdfgen import canvas

    from services.pdf_to_excel import convert_pdf_to_excel

    pdf_path = tmp_path / "borderless.pdf"
    c = canvas.Canvas(str(pdf_path))
    rows = [("Name", "City"), ("Alice", "NYC"), ("Bob", "LA")]
    y = 750
    for row in rows:
        c.drawString(100, y, row[0])
        c.drawString(220, y, row[1])
        y -= 20
    c.save()

    xlsx_path = tmp_path / "borderless.xlsx"
    convert_pdf_to_excel(str(pdf_path), str(xlsx_path))

    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.active
    values = [tuple(row) for row in ws.iter_rows(values_only=True)]

    assert values == [("Name", "City"), ("Alice", "NYC"), ("Bob", "LA")]


def test_pdf_to_excel_combines_multipage_table_into_one_sheet(tmp_path):
    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_excel import convert_pdf_to_excel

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
        assert len(pdf.pages) > 1  # sanity check: this really does span multiple pages

    xlsx_path = tmp_path / "result.xlsx"
    convert_pdf_to_excel(str(pdf_path), str(xlsx_path))

    result_wb = openpyxl.load_workbook(xlsx_path)
    assert len(result_wb.sheetnames) == 1

    ws2 = result_wb.active
    rows = list(ws2.iter_rows(values_only=True))
    assert rows[0] == ("Customer", "Amount")
    assert rows[-1] == ("Customer 59", "159")
    assert sum(1 for r in rows if r == ("Customer", "Amount")) == 1


def test_pdf_to_excel_separates_distinct_tables_within_one_sheet(tmp_path):
    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_excel import convert_pdf_to_excel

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

    xlsx_path = tmp_path / "result.xlsx"
    convert_pdf_to_excel(str(pdf_path), str(xlsx_path))

    result_wb = openpyxl.load_workbook(xlsx_path)
    assert len(result_wb.sheetnames) == 1

    ws3 = result_wb.active
    rows = [tuple(r) for r in ws3.iter_rows(values_only=True)]
    assert ("Region", "Revenue") in rows
    assert ("Item", "Stock") in rows
    # Both distinct tables' headers keep their own header styling.
    header_cell = ws3.cell(row=rows.index(("Item", "Stock")) + 1, column=1)
    assert header_cell.font.bold is True


def test_pdf_to_excel_skips_merged_banner_and_finds_real_header(tmp_path):
    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_excel import convert_pdf_to_excel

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

    xlsx_path = tmp_path / "result.xlsx"
    convert_pdf_to_excel(str(pdf_path), str(xlsx_path))

    result_wb = openpyxl.load_workbook(xlsx_path)
    ws2 = result_wb.active
    rows_out = [tuple(r) for r in ws2.iter_rows(values_only=True)]

    # The merged title banner must not be MISTAKEN for the header — the
    # real header ("Region"/"Revenue"/...) must still be found — but the
    # banner's text is still real content and must not be silently dropped
    # either: it's kept as its own row above the header.
    assert rows_out[0][0] == "Quarterly Sales Report"
    assert rows_out[1] == ("Region", "Revenue", "Growth", "Notes")
    assert ("North", "125000", "8.3", "Strong") in rows_out


def test_pdf_to_excel_detects_cell_alignment(tmp_path):
    from openpyxl.styles import Alignment as XlAlignment

    from services.excel_to_pdf import convert_excel_to_pdf
    from services.pdf_to_excel import convert_pdf_to_excel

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

    xlsx_path = tmp_path / "result.xlsx"
    convert_pdf_to_excel(str(pdf_path), str(xlsx_path))

    result_wb = openpyxl.load_workbook(xlsx_path)
    ws2 = result_wb.active
    assert ws2["A2"].alignment.horizontal == "left"
    assert ws2["B2"].alignment.horizontal == "right"
    assert ws2["C2"].alignment.horizontal == "center"


def test_pdf_to_excel_output_is_styled(client):
    # The generated .xlsx used to be a bare data dump: no header styling,
    # no borders, no sized columns. Verify the visual polish is actually
    # applied to the output file, not just that conversion succeeds. Header
    # is bold with a border and sized columns, but deliberately plain — no
    # fill color and no frozen panes.
    res = client.post(
        "/api/v1/convert/excel-to-pdf",
        data={"file": (make_xlsx_bytes(), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    assert res.status_code == 200

    res2 = client.post(
        "/api/v1/convert/pdf-to-excel",
        data={"file": (io.BytesIO(res.data), "sample.pdf")},
        content_type="multipart/form-data",
    )
    assert res2.status_code == 200

    wb = openpyxl.load_workbook(io.BytesIO(res2.data))
    ws = wb.active

    header_cell = ws["A1"]
    assert header_cell.font.bold is True
    assert header_cell.fill.patternType is None
    assert header_cell.border.left.style == "thin"
    assert ws.freeze_panes is None
    assert ws.column_dimensions["A"].width is not None
