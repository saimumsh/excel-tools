import io
import zipfile

import openpyxl
import pytest

from app import app
from services.excel_split import (
    plan_column_split,
    plan_duplicate_split,
    plan_row_split,
    safe_group_filename,
)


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


def _xlsx_path(tmp_path, build_fn, name="source.xlsx"):
    wb = openpyxl.Workbook()
    build_fn(wb)
    path = tmp_path / name
    wb.save(path)
    return str(path)


def build_simple(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount", "Region"])
    ws.append(["ABC Corp", 100, "East"])
    ws.append(["XYZ Ltd", 200, "West"])
    ws.append(["ABC Corp", 150, "East"])


def build_with_title_banner(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Title Banner", None, None])
    ws.append(["Customer", "Amount", "Region"])
    ws.append(["ABC Corp", 100, "East"])
    ws.append(["XYZ Ltd", 200, "West"])
    ws.append(["ABC Corp", 150, "East"])


def make_simple_xlsx():
    return _xlsx_bytes(build_simple)


def make_titled_xlsx():
    return _xlsx_bytes(build_with_title_banner)


# --- service-level tests -----------------------------------------------


def test_plan_column_split_groups_by_value(tmp_path):
    path = _xlsx_path(tmp_path, build_simple)
    groups = plan_column_split(path, "Data", header_row=1, column_index=1)

    assert [g["label"] for g in groups] == ["ABC Corp", "XYZ Ltd"]
    assert [len(g["rows"]) for g in groups] == [2, 1]


def test_plan_column_split_respects_header_row_past_title_banner(tmp_path):
    path = _xlsx_path(tmp_path, build_with_title_banner)
    groups = plan_column_split(path, "Data", header_row=2, column_index=1)

    assert [g["label"] for g in groups] == ["ABC Corp", "XYZ Ltd"]
    assert [len(g["rows"]) for g in groups] == [2, 1]


def test_plan_column_split_blank_values_grouped_separately(tmp_path):
    def build(wb):
        ws = wb.active
        ws.title = "Data"
        ws.append(["Customer", "Amount"])
        ws.append(["ABC Corp", 100])
        ws.append([None, 50])
        ws.append(["  ", 20])

    path = _xlsx_path(tmp_path, build)
    groups = plan_column_split(path, "Data", header_row=1, column_index=1)

    labels = {g["label"] for g in groups}
    assert "(Blank)" in labels
    blank_group = next(g for g in groups if g["label"] == "(Blank)")
    assert len(blank_group["rows"]) == 2


def test_plan_row_split_chunks_with_partial_last_chunk(tmp_path):
    path = _xlsx_path(tmp_path, build_simple)
    groups = plan_row_split(path, "Data", header_row=1, rows_per_chunk=2)

    assert [g["label"] for g in groups] == ["Part 1", "Part 2"]
    assert [len(g["rows"]) for g in groups] == [2, 1]


def test_safe_group_filename_deduplicates_collisions():
    used = set()
    a = safe_group_filename("ABC/Corp", used)
    b = safe_group_filename("ABC_Corp", used)
    assert a != b


# --- API tests -----------------------------------------------------------


def test_inspect_returns_sheet_names_and_raw_preview_no_header_guess(client):
    res = client.post(
        "/api/v1/split/inspect",
        data={"file": (make_titled_xlsx(), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()

    assert data["sheet_names"] == ["Data"]
    assert data["active_sheet"] == "Data"
    assert "header_row" not in data
    assert data["preview_rows"][0] == ["Title Banner", "", ""]
    assert data["preview_rows"][1] == ["Customer", "Amount", "Region"]


def test_preview_and_excel_reject_missing_header_row(client):
    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "strategy": "column",
            "column_index": "1",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400
    assert "header_row" in res.get_json()["error"]

    res2 = client.post(
        "/api/v1/split/excel",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "strategy": "column",
            "column_index": "1",
        },
        content_type="multipart/form-data",
    )
    assert res2.status_code == 400
    assert "header_row" in res2.get_json()["error"]


def test_preview_rejects_out_of_range_header_row(client):
    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "header_row": "999",
            "strategy": "column",
            "column_index": "1",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_preview_reports_correct_counts_without_writing_output(client):
    import os

    output_folder = app.config["OUTPUT_FOLDER"]
    before = set(os.listdir(output_folder))

    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "header_row": "1",
            "strategy": "column",
            "column_index": "1",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()
    assert data["total_groups"] == 2
    assert data["total_rows"] == 3

    after = set(os.listdir(output_folder))
    assert before == after


def test_excel_output_as_files_returns_valid_zip(client):
    res = client.post(
        "/api/v1/split/excel",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "header_row": "1",
            "strategy": "column",
            "column_index": "1",
            "output_as": "files",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Group-Count"] == "2"

    zf = zipfile.ZipFile(io.BytesIO(res.data))
    names = zf.namelist()
    assert len(names) == 2

    wb = openpyxl.load_workbook(io.BytesIO(zf.read("ABC Corp.xlsx")))
    ws = wb.active
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert rows[0] == ("Customer", "Amount", "Region")
    assert ("ABC Corp", 100, "East") in rows
    assert ("ABC Corp", 150, "East") in rows


def test_excel_output_as_sheets_returns_single_workbook(client):
    res = client.post(
        "/api/v1/split/excel",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "header_row": "1",
            "strategy": "column",
            "column_index": "1",
            "output_as": "sheets",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Group-Count"] == "2"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    assert set(wb.sheetnames) == {"ABC Corp", "XYZ Ltd"}
    xyz_rows = [tuple(r) for r in wb["XYZ Ltd"].iter_rows(values_only=True)]
    assert xyz_rows == [("Customer", "Amount", "Region"), ("XYZ Ltd", 200, "West")]


def test_split_with_title_banner_header_row_two(client):
    res = client.post(
        "/api/v1/split/excel",
        data={
            "file": (make_titled_xlsx(), "sample.xlsx"),
            "header_row": "2",
            "strategy": "column",
            "column_index": "1",
            "output_as": "sheets",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    abc_rows = [tuple(r) for r in wb["ABC Corp"].iter_rows(values_only=True)]
    assert abc_rows[0] == ("Customer", "Amount", "Region")
    assert len(abc_rows) == 3  # header + 2 data rows


def test_split_preserves_column_widths_and_number_format(client):
    def build(wb):
        ws = wb.active
        ws.title = "Data"
        ws.append(["Customer", "Amount"])
        ws.column_dimensions["A"].width = 30
        ws.append(["ABC Corp", 1234.5])
        ws["B2"].number_format = "$#,##0.00"

    buf = _xlsx_bytes(build)
    res = client.post(
        "/api/v1/split/excel",
        data={
            "file": (buf, "sample.xlsx"),
            "header_row": "1",
            "strategy": "rows",
            "rows_per_chunk": "10",
            "output_as": "sheets",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    assert ws.column_dimensions["A"].width == 30
    assert ws["B2"].number_format == "$#,##0.00"


def test_rejects_missing_file(client):
    res = client.post(
        "/api/v1/split/preview",
        data={"header_row": "1", "strategy": "column", "column_index": "1"},
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_rejects_bad_extension(client):
    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (io.BytesIO(b"not excel"), "sample.txt"),
            "header_row": "1",
            "strategy": "column",
            "column_index": "1",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_rejects_nonpositive_rows_per_chunk(client):
    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "header_row": "1",
            "strategy": "rows",
            "rows_per_chunk": "0",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_rejects_column_index_out_of_range(client):
    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (make_simple_xlsx(), "sample.xlsx"),
            "header_row": "1",
            "strategy": "column",
            "column_index": "99",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


# --- duplicate-split tests -------------------------------------------------


def build_with_duplicates(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount"])
    ws.append(["ABC Corp", 100])
    ws.append(["XYZ Ltd", 200])
    ws.append(["ABC Corp", 100])  # exact duplicate of row 2
    ws.append(["ABC Corp", 150])  # same customer, different amount -> not a whole-row duplicate


def test_plan_duplicate_split_whole_row_match(tmp_path):
    path = _xlsx_path(tmp_path, build_with_duplicates)
    groups = plan_duplicate_split(path, "Data", header_row=1)

    by_label = {g["label"]: g["rows"] for g in groups}
    assert len(by_label["Duplicates"]) == 2
    assert len(by_label["Unique"]) == 2


def test_plan_duplicate_split_no_duplicates_returns_only_unique(tmp_path):
    path = _xlsx_path(tmp_path, build_simple)
    groups = plan_duplicate_split(path, "Data", header_row=1)

    labels = {g["label"] for g in groups}
    assert labels == {"Unique"}


def test_plan_duplicate_split_trims_whitespace_before_matching(tmp_path):
    def build(wb):
        ws = wb.active
        ws.title = "Data"
        ws.append(["Customer", "Amount"])
        ws.append(["ABC Corp", 100])
        ws.append(["ABC Corp  ", 100])

    path = _xlsx_path(tmp_path, build)
    groups = plan_duplicate_split(path, "Data", header_row=1)

    by_label = {g["label"]: g["rows"] for g in groups}
    assert len(by_label["Duplicates"]) == 2


def test_excel_duplicates_strategy_produces_two_groups(client):
    res = client.post(
        "/api/v1/split/excel",
        data={
            "file": (_xlsx_bytes(build_with_duplicates), "sample.xlsx"),
            "header_row": "1",
            "strategy": "duplicates",
            "output_as": "sheets",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Group-Count"] == "2"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    assert set(wb.sheetnames) == {"Duplicates", "Unique"}

    dup_rows = [tuple(r) for r in wb["Duplicates"].iter_rows(values_only=True)]
    assert dup_rows == [("Customer", "Amount"), ("ABC Corp", 100), ("ABC Corp", 100)]

    unique_rows = [tuple(r) for r in wb["Unique"].iter_rows(values_only=True)]
    assert ("XYZ Ltd", 200) in unique_rows
    assert ("ABC Corp", 150) in unique_rows


def test_duplicates_strategy_does_not_require_column_or_rows_param(client):
    res = client.post(
        "/api/v1/split/preview",
        data={
            "file": (_xlsx_bytes(build_with_duplicates), "sample.xlsx"),
            "header_row": "1",
            "strategy": "duplicates",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
