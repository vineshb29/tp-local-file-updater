import io
import os
import zipfile

import openpyxl
import pytest
from docx import Document
from fastapi.testclient import TestClient
from pptx import Presentation

from app.main import create_app


def _docx_bytes(paragraphs=None, table_rows=None):
    doc = Document()
    for text in paragraphs or []:
        doc.add_paragraph(text)
    if table_rows:
        table = doc.add_table(rows=0, cols=len(table_rows[0]))
        for row_values in table_rows:
            row = table.add_row().cells
            for idx, value in enumerate(row_values):
                row[idx].text = value
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _xlsx_bytes(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _docx_text(data):
    doc = Document(io.BytesIO(data))
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            parts.extend(cell.text for cell in row.cells)
    return "\n".join(parts)


def _pptx_bytes(texts):
    prs = Presentation()
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    for idx, text in enumerate(texts):
        box = slide.shapes.add_textbox(100000, 100000 + (idx * 500000), 5000000, 400000)
        box.text_frame.text = text
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _pptx_text(data):
    prs = Presentation(io.BytesIO(data))
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                parts.append(shape.text_frame.text)
    return "\n".join(parts)


@pytest.fixture()
def client(monkeypatch):
    monkeypatch.setenv("PYTEST_CURRENT_TEST", "test_transfer_pricing_validation")
    return TestClient(create_app())


def test_transfer_pricing_fill_rejects_prior_year_docx_without_placeholders(client):
    template = _docx_bytes(
        [
            "Client Company M Group (Dutch entities)",
            "Country Local File",
            "Financial Year 2023",
            "This report constitutes the Local File for FY2023.",
            "The year ended 31 December 2023.",
        ],
        [["Provider", "Recipient", "2023 (EUR)"], ["Entity A", "Entity B", "100"]],
    )
    excel = _xlsx_bytes(
        [
            ["variable_name", "old_value", "prompt", "new_value"],
            ["financial year", "FY2023", "", "FY2024"],
        ]
    )

    response = client.post(
        "/api/transfer-pricing/fill",
        files={
            "template": ("prior-year.docx", template, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "excel": ("variables.xlsx", excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )

    assert response.status_code == 400
    assert "no placeholders were replaced" in response.json()["detail"].lower()
    assert "local-file-updater" in response.json()["detail"].lower()


def test_transfer_pricing_fill_placeholder_template_returns_changed_docx(client):
    template = _docx_bytes(
        [
            "Client Company M Group (Dutch entities)",
            "Country Local File",
            "Financial Year {{YEAR}}",
            "This report constitutes the Local File for {{FY_TOKEN}}.",
        ]
    )
    excel = _xlsx_bytes(
        [
            ["literal", "placeholder", "prompt"],
            ["2024", "{{YEAR}}", ""],
            ["FY2024", "{{FY_TOKEN}}", ""],
        ]
    )

    response = client.post(
        "/api/transfer-pricing/fill",
        files={
            "template": ("placeholder-template.docx", template, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "excel": ("variables.xlsx", excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )

    assert response.status_code == 200
    text = _docx_text(response.content)
    assert "Financial Year 2024" in text
    assert "Local File for FY2024" in text
    assert "{{YEAR}}" not in text
    assert text != _docx_text(template)


def test_local_file_updater_generate_rolls_forward_fy2024_and_removes_key_stale_labels(client):
    template = _docx_bytes(
        [
            "Client Company M Group (Dutch entities)",
            "Country Local File",
            "Financial Year 2023",
            "This report constitutes the Local File for FY2023.",
            "The report covers the year ended 31 December 2023.",
        ],
        [["Provider", "Recipient", "2023 (EUR)"], ["Entity A", "Entity B", "100"]],
    )
    excel = _xlsx_bytes(
        [
            ["variable_name", "old_value", "prompt", "new_value"],
            ["financial year label", "Financial Year 2023", "", "Financial Year 2024"],
            ["fy token", "FY2023", "", "FY2024"],
            ["period end", "31 December 2023", "", "31 December 2024"],
            ["amount header", "2023 (EUR)", "", "2024 (EUR)"],
        ]
    )

    response = client.post(
        "/api/local-file-updater/generate",
        files={
            "template": ("prior-year.docx", template, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "excel": ("variables.xlsx", excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )

    assert response.status_code == 200
    if response.headers.get("content-type", "").startswith("application/zip"):
        with zipfile.ZipFile(io.BytesIO(response.content)) as zf:
            output_name = next(name for name in zf.namelist() if name.endswith(".docx"))
            output = zf.read(output_name)
    else:
        output = response.content

    text = _docx_text(output)
    assert "Financial Year 2024" in text
    assert "FY2024" in text
    assert "31 December 2024" in text
    assert "2024 (EUR)" in text
    assert "Financial Year 2023" not in text
    assert "FY2023" not in text
    assert "31 December 2023" not in text
    assert "2023 (EUR)" not in text


def test_local_file_updater_generate_replaces_repeated_values_in_same_paragraph(client):
    template = _docx_bytes(
        [
            "This FY2023 local file covers FY2023 and the report period is FY2023.",
        ]
    )
    excel = _xlsx_bytes(
        [
            ["variable_name", "old_value", "prompt", "new_value"],
            ["fy token", "FY2023", "", "FY2024"],
        ]
    )

    response = client.post(
        "/api/local-file-updater/generate",
        files={
            "template": ("prior-year.docx", template, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "excel": ("variables.xlsx", excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )

    assert response.status_code == 200
    if response.headers.get("content-type", "").startswith("application/zip"):
        with zipfile.ZipFile(io.BytesIO(response.content)) as zf:
            output_name = next(name for name in zf.namelist() if name.endswith(".docx"))
            output = zf.read(output_name)
    else:
        output = response.content

    text = _docx_text(output)
    assert text.count("FY2024") == 3
    assert "FY2023" not in text


def test_local_file_updater_generate_fills_pptx_template(client):
    template = _pptx_bytes(["Country Local File FY2023", "Benchmark period FY2023"])
    excel = _xlsx_bytes(
        [
            ["variable_name", "old_value", "prompt", "new_value"],
            ["fy token", "FY2023", "", "FY2024"],
        ]
    )

    response = client.post(
        "/api/local-file-updater/generate",
        files={
            "template": ("prior-year.pptx", template, "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
            "excel": ("variables.xlsx", excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )

    assert response.status_code == 200
    assert response.headers.get("content-type", "").startswith("application/zip")
    with zipfile.ZipFile(io.BytesIO(response.content)) as zf:
        output_name = next(name for name in zf.namelist() if name.endswith(".pptx"))
        output = zf.read(output_name)

    text = _pptx_text(output)
    assert text.count("FY2024") == 2
    assert "FY2023" not in text


def test_local_file_updater_generate_returns_422_for_unreviewed_financial_values(client):
    template = _docx_bytes(
        [
            "Country Local File",
            "This report constitutes the Local File for FY2023.",
            "The lower quartile was 20%.",
        ]
    )
    excel = _xlsx_bytes(
        [
            ["variable_name", "old_value", "prompt", "new_value"],
            ["fy token", "FY2023", "", "FY2024"],
        ]
    )

    response = client.post(
        "/api/local-file-updater/generate",
        files={
            "template": ("prior-year.docx", template, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "excel": ("variables.xlsx", excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )

    assert response.status_code == 422
    body = response.json()
    assert "financial/benchmark values require review" in body["detail"]
    assert "20%" in body["detail"]
