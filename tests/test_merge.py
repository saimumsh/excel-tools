import datetime
import io
import json

import openpyxl
import pytest

from app import app
from services.excel_merge import build_merged_workbook, plan_header_merge, plan_position_merge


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


def build_a(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount", "Region"])
    ws.append(["ABC Corp", 100, "East"])
    ws.append(["XYZ Ltd", 200, "West"])


def build_b_same_columns(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount", "Region"])
    ws.append(["Acme Inc", 300, "North"])


def build_b_reordered_columns(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Region", "Customer", "Amount"])
    ws.append(["North", "Acme Inc", 300])


def build_b_with_banner(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Report generated 2026-08-13", None, None])
    ws.append(["Customer", "Amount", "Region"])
    ws.append(["Acme Inc", 300, "North"])


def build_b_missing_column(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount"])
    ws.append(["Acme Inc", 300])


def build_b_extra_column(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount", "Region", "Notes"])
    ws.append(["Acme Inc", 300, "North", "VIP"])


def build_with_types(wb):
    ws = wb.active
    ws.title = "Data"
    ws.append(["Customer", "Amount", "Date"])
    ws.append(["ABC Corp", 1234.5, datetime.date(2026, 1, 1)])


# --- service-level tests: plan_position_merge -----------------------------


def test_plan_position_merge_stacks_rows_with_per_file_start_rows(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_with_banner, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "data_start_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "data_start_row": 3},
    ]
    plan = plan_position_merge(files)

    assert plan["per_file"] == {"a.xlsx": 3, "b.xlsx": 1}
    assert len(plan["rows"]) == 4
    assert plan["columns"] == ["Column 1", "Column 2", "Column 3"]


def test_plan_position_merge_rejects_column_count_mismatch(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_missing_column, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "data_start_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "data_start_row": 1},
    ]
    with pytest.raises(ValueError, match="b.xlsx"):
        plan_position_merge(files)


def test_plan_position_merge_requires_at_least_two_files(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    files = [{"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "data_start_row": 1}]
    with pytest.raises(ValueError):
        plan_position_merge(files)


# --- service-level tests: plan_header_merge -------------------------------


def test_plan_header_merge_aligns_by_name_when_columns_reordered(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_reordered_columns, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "header_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "header_row": 1},
    ]
    plan = plan_header_merge(files)

    assert plan["columns"] == ["Customer", "Amount", "Region"]
    acme_row = next(r for r in plan["rows"] if r["cells"][0] == "Acme Inc")
    assert acme_row["cells"] == ["Acme Inc", 300, "North"]


def test_plan_header_merge_handles_different_header_rows_per_file(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_with_banner, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "header_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "header_row": 2},
    ]
    plan = plan_header_merge(files)

    assert plan["per_file"] == {"a.xlsx": 2, "b.xlsx": 1}


def test_plan_header_merge_fills_blank_for_missing_column(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_missing_column, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "header_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "header_row": 1},
    ]
    plan = plan_header_merge(files)

    assert plan["missing_columns"] == {"b.xlsx": ["Region"]}
    acme_row = next(r for r in plan["rows"] if r["cells"][0] == "Acme Inc")
    assert acme_row["cells"] == ["Acme Inc", 300, None]


def test_plan_header_merge_appends_extra_columns_from_later_files(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_extra_column, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "header_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "header_row": 1},
    ]
    plan = plan_header_merge(files)

    assert plan["columns"] == ["Customer", "Amount", "Region", "Notes"]
    abc_row = next(r for r in plan["rows"] if r["cells"][0] == "ABC Corp")
    assert abc_row["cells"] == ["ABC Corp", 100, "East", None]


def test_plan_functions_require_a_row_for_every_file():
    with pytest.raises(TypeError):
        plan_position_merge(None)


# --- native type / header regression checks -------------------------------


def test_plan_position_merge_preserves_native_types(tmp_path):
    path_a = _xlsx_path(tmp_path, build_with_types, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_with_types, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "data_start_row": 2},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "data_start_row": 2},
    ]
    plan = plan_position_merge(files)

    row = plan["rows"][0]["cells"]
    assert row[1] == 1234.5
    assert row[2] == datetime.datetime(2026, 1, 1)


def test_build_merged_workbook_writes_real_header_row(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_same_columns, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "header_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "header_row": 1},
    ]
    plan = plan_header_merge(files)
    buf = build_merged_workbook(plan, add_source_column=False)

    wb = openpyxl.load_workbook(buf)
    ws = wb.active
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert rows[0] == ("Customer", "Amount", "Region")
    assert ("Acme Inc", 300, "North") in rows


def test_build_merged_workbook_adds_source_column_when_requested(tmp_path):
    path_a = _xlsx_path(tmp_path, build_a, "a.xlsx")
    path_b = _xlsx_path(tmp_path, build_b_same_columns, "b.xlsx")

    files = [
        {"filename": "a.xlsx", "path": path_a, "sheet_name": "Data", "header_row": 1},
        {"filename": "b.xlsx", "path": path_b, "sheet_name": "Data", "header_row": 1},
    ]
    plan = plan_header_merge(files)
    buf = build_merged_workbook(plan, add_source_column=True)

    wb = openpyxl.load_workbook(buf)
    ws = wb.active
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert rows[0] == ("Customer", "Amount", "Region", "Source File")
    acme = next(r for r in rows if r[0] == "Acme Inc")
    assert acme[-1] == "b.xlsx"


# --- API tests -------------------------------------------------------------


def test_inspect_returns_previews_for_each_file(client):
    res = client.post(
        "/api/v1/merge/inspect",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (_xlsx_bytes(build_b_same_columns), "b.xlsx"),
            ]
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()
    assert len(data["files"]) == 2
    assert data["files"][0]["filename"] == "a.xlsx"
    assert data["files"][0]["preview_rows"][0] == ["Customer", "Amount", "Region"]


def test_preview_and_excel_require_a_row_for_every_file(client):
    payload = {
        "files": [
            (_xlsx_bytes(build_a), "a.xlsx"),
            (_xlsx_bytes(build_b_same_columns), "b.xlsx"),
        ],
        "mode": "header",
        "rows": json.dumps([1]),
    }
    res = client.post("/api/v1/merge/preview", data=payload, content_type="multipart/form-data")
    assert res.status_code == 400

    payload2 = {
        "files": [
            (_xlsx_bytes(build_a), "a.xlsx"),
            (_xlsx_bytes(build_b_same_columns), "b.xlsx"),
        ],
        "mode": "header",
        "rows": json.dumps([1]),
    }
    res2 = client.post("/api/v1/merge/excel", data=payload2, content_type="multipart/form-data")
    assert res2.status_code == 400


def test_preview_reports_counts_without_writing_output(client):
    import os

    output_folder = app.config["OUTPUT_FOLDER"]
    before = set(os.listdir(output_folder))

    res = client.post(
        "/api/v1/merge/preview",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (_xlsx_bytes(build_b_same_columns), "b.xlsx"),
            ],
            "mode": "header",
            "rows": json.dumps([1, 1]),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()
    assert data["total_rows"] == 3
    assert data["columns"] == ["Customer", "Amount", "Region"]

    after = set(os.listdir(output_folder))
    assert before == after


def test_preview_surfaces_missing_column_warning(client):
    res = client.post(
        "/api/v1/merge/preview",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (_xlsx_bytes(build_b_missing_column), "b.xlsx"),
            ],
            "mode": "header",
            "rows": json.dumps([1, 1]),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    data = res.get_json()
    assert any("Region" in w for w in data["missing_columns"])


def test_excel_rejects_fewer_than_two_files(client):
    res = client.post(
        "/api/v1/merge/excel",
        data={
            "files": [(_xlsx_bytes(build_a), "a.xlsx")],
            "mode": "header",
            "rows": json.dumps([1]),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_excel_rejects_bad_extension(client):
    res = client.post(
        "/api/v1/merge/excel",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (io.BytesIO(b"not excel"), "b.txt"),
            ],
            "mode": "header",
            "rows": json.dumps([1, 1]),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_excel_position_mode_rejects_column_count_mismatch(client):
    res = client.post(
        "/api/v1/merge/excel",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (_xlsx_bytes(build_b_missing_column), "b.xlsx"),
            ],
            "mode": "position",
            "rows": json.dumps([1, 1]),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 400


def test_excel_header_mode_returns_valid_merged_workbook(client):
    res = client.post(
        "/api/v1/merge/excel",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (_xlsx_bytes(build_b_same_columns), "b.xlsx"),
            ],
            "mode": "header",
            "rows": json.dumps([1, 1]),
            "add_source_column": "true",
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Row-Count"] == "3"
    assert res.headers["X-File-Count"] == "2"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert rows[0] == ("Customer", "Amount", "Region", "Source File")
    assert ("Acme Inc", 300, "North", "b.xlsx") in rows


def test_excel_position_mode_returns_valid_merged_workbook(client):
    res = client.post(
        "/api/v1/merge/excel",
        data={
            "files": [
                (_xlsx_bytes(build_a), "a.xlsx"),
                (_xlsx_bytes(build_b_same_columns), "b.xlsx"),
            ],
            "mode": "position",
            "rows": json.dumps([2, 2]),
        },
        content_type="multipart/form-data",
    )
    assert res.status_code == 200
    assert res.headers["X-Row-Count"] == "3"

    wb = openpyxl.load_workbook(io.BytesIO(res.data))
    ws = wb.active
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert rows[0] == ("Column 1", "Column 2", "Column 3")
    assert ("ABC Corp", 100, "East") in rows
    assert ("Acme Inc", 300, "North") in rows
