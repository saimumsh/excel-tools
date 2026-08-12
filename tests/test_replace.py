import io
import json

import openpyxl
import pytest
from openpyxl.styles import PatternFill

from app import app
from services.excel_replace import compute_replacements


@pytest.fixture
def client():
    app.config["TESTING"] = True
    with app.test_client() as client:
        yield client


def _xlsx_bytes(build_fn):
    wb = openpyxl.Workbook()
    build_fn(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def make_mapping_xlsx(pairs):
    def build(wb):
        ws = wb.active
        ws.append(["Old Name", "New Name"])
        for old, new in pairs:
            ws.append([old, new])

    return _xlsx_bytes(build)


def make_main_xlsx():
    def build(wb):
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["Customer", "Amount"])
        ws.append(["ABC Corp", 100])
        ws.append(["XYZ Ltd", 200])
        ws2 = wb.create_sheet("Sheet2")
        ws2.append(["Vendor"])
        ws2.append(["ABC Corp"])

    return _xlsx_bytes(build)


def test_compute_replacements_across_multiple_sheets():
    main_buf = make_main_xlsx()
    tmp_wb_path = "/tmp/_test_replace_main.xlsx"
    with open(tmp_wb_path, "wb") as f:
        f.write(main_buf.read())

    plan, total, per_sheet = compute_replacements(tmp_wb_path, {"ABC Corp": "ABC Corporation"})

    assert total == 2
    assert per_sheet == {"Sheet1": 1, "Sheet2": 1}
    sheets_touched = {change["sheet"] for change in plan}
    assert sheets_touched == {"Sheet1", "Sheet2"}


def test_preview_reports_impact_without_writing_output(client, tmp_path):
    import os

    output_folder = app.config["OUTPUT_FOLDER"]
    before = set(os.listdir(output_folder))

    res = client.post(
        "/api/v1/replace/preview",
        data={
            "mapping_file": (make_mapping_xlsx([("ABC Corp", "ABC Corporation")]), "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()
    assert data["mapping_count"] == 1
    assert data["total"] == 2
    assert data["per_sheet"] == {"Sheet1": 1, "Sheet2": 1}
    assert len(data["sample"]) == 2

    after = set(os.listdir(output_folder))
    assert before == after


def test_excel_endpoint_matches_preview_count(client):
    mapping_pairs = [("ABC Corp", "ABC Corporation")]

    preview_res = client.post(
        "/api/v1/replace/preview",
        data={
            "mapping_file": (make_mapping_xlsx(mapping_pairs), "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    preview_total = preview_res.get_json()["total"]

    res = client.post(
        "/api/v1/replace/excel",
        data={
            "mapping_file": (make_mapping_xlsx(mapping_pairs), "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Replacement-Count"] == str(preview_total)

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    assert wb["Sheet1"]["A2"].value == "ABC Corporation"
    assert wb["Sheet2"]["A2"].value == "ABC Corporation"


def test_formatting_is_preserved_on_untouched_cells(client):
    def build(wb):
        ws = wb.active
        ws.append(["Customer", "Amount"])
        ws["A1"].fill = PatternFill("solid", fgColor="1F4FB0")
        ws.append(["ABC Corp", 100])

    main_buf = _xlsx_bytes(build)

    res = client.post(
        "/api/v1/replace/excel",
        data={
            "mapping_file": (make_mapping_xlsx([("ABC Corp", "ABC Corporation")]), "mapping.xlsx"),
            "main_file": (main_buf, "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    assert ws["A2"].value == "ABC Corporation"
    assert ws["A1"].fill.fgColor.rgb == "001F4FB0"


def test_matches_value_with_trailing_whitespace(client):
    def build(wb):
        ws = wb.active
        ws.append(["Customer"])
        ws.append(["ABC Corp   "])

    main_buf = _xlsx_bytes(build)

    res = client.post(
        "/api/v1/replace/excel",
        data={
            "mapping_file": (make_mapping_xlsx([("ABC Corp", "ABC Corporation")]), "mapping.xlsx"),
            "main_file": (main_buf, "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Replacement-Count"] == "1"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    assert wb.active["A2"].value == "ABC Corporation"


def test_formula_cell_is_left_untouched(client):
    def build(wb):
        ws = wb.active
        ws.append(["Customer", "Formula"])
        ws.append(["ABC Corp", None])
        ws["B2"] = "=A2"

    main_buf = _xlsx_bytes(build)

    res = client.post(
        "/api/v1/replace/excel",
        data={
            "mapping_file": (make_mapping_xlsx([("ABC Corp", "ABC Corporation")]), "mapping.xlsx"),
            "main_file": (main_buf, "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    assert ws["A2"].value == "ABC Corporation"
    assert ws["B2"].value == "=A2"


def test_zero_matches_reported_by_preview_and_excel(client):
    preview_res = client.post(
        "/api/v1/replace/preview",
        data={
            "mapping_file": (make_mapping_xlsx([("Nonexistent", "Whatever")]), "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert preview_res.status_code == 200
    assert preview_res.get_json()["total"] == 0

    res = client.post(
        "/api/v1/replace/excel",
        data={
            "mapping_file": (make_mapping_xlsx([("Nonexistent", "Whatever")]), "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Replacement-Count"] == "0"


def test_manual_json_mapping_matches_file_mapping_result(client):
    mapping_json = json.dumps([{"old": "ABC Corp", "new": "ABC Corporation"}])

    res = client.post(
        "/api/v1/replace/excel",
        data={
            "mapping_json": mapping_json,
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Replacement-Count"] == "2"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    assert wb["Sheet1"]["A2"].value == "ABC Corporation"


def test_rejects_missing_main_file(client):
    res = client.post(
        "/api/v1/replace/preview",
        data={"mapping_file": (make_mapping_xlsx([("A", "B")]), "mapping.xlsx")},
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_rejects_missing_mapping_source(client):
    res = client.post(
        "/api/v1/replace/preview",
        data={"main_file": (make_main_xlsx(), "main.xlsx")},
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_rejects_bad_extension(client):
    res = client.post(
        "/api/v1/replace/preview",
        data={
            "mapping_file": (make_mapping_xlsx([("A", "B")]), "mapping.xlsx"),
            "main_file": (io.BytesIO(b"not excel"), "main.txt"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_rejects_mapping_file_missing_required_columns(client):
    def build(wb):
        ws = wb.active
        ws.append(["Old", "New"])
        ws.append(["ABC Corp", "ABC Corporation"])

    bad_mapping = _xlsx_bytes(build)

    res = client.post(
        "/api/v1/replace/preview",
        data={
            "mapping_file": (bad_mapping, "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400
    assert "Old Name" in res.get_json()["error"]


def test_sample_mapping_file_has_expected_headers(client):
    res = client.get("/api/v1/replace/sample-mapping")
    assert res.status_code == 200
    assert res.content_type == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    rows = [tuple(row) for row in ws.iter_rows(values_only=True)]
    assert rows[0] == ("Old Name", "New Name")
    assert len(rows) > 1


def test_duplicate_mapping_keys_produce_warning(client):
    mapping = make_mapping_xlsx([("ABC Corp", "First"), ("ABC Corp", "Second")])

    res = client.post(
        "/api/v1/replace/preview",
        data={
            "mapping_file": (mapping, "mapping.xlsx"),
            "main_file": (make_main_xlsx(), "main.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()
    assert any("duplicate" in w.lower() for w in data["mapping_warnings"])
    assert data["sample"][0]["new"] == "Second"
