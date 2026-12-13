import os
import tempfile
import zipfile
import io

import openpyxl
import pytest
from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from xml.sax.saxutils import escape

from app.core import llm_client
from app.core.config import settings
from app.services import local_file_updater as lfu


def make_minimal_docx_bytes(text: str) -> bytes:
    body = "".join(
        f'<w:p><w:r><w:t>{escape(line)}</w:t></w:r></w:p>'
        for line in text.splitlines()
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}<w:sectPr/></w:body>"
        "</w:document>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as docx:
        docx.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        docx.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/>'
            "</Relationships>",
        )
        docx.writestr("word/document.xml", document_xml)
    return buf.getvalue()


def mock_llm_settings(monkeypatch):
    monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", "mock-key")
    monkeypatch.setattr(
        type(settings),
        "azure_openai_base_endpoint",
        property(lambda self: "https://mock.openai.azure.com"),
    )


def block_direct_requests(monkeypatch):
    def fail_direct_request(*args, **kwargs):
        raise AssertionError("requests.post should not be used by local_file_updater LLM paths")

    monkeypatch.setattr(lfu.requests, "post", fail_direct_request)


def test_ask_variable_list_uses_llm_client_and_parses_rows(monkeypatch):
    mock_llm_settings(monkeypatch)
    block_direct_requests(monkeypatch)

    calls = []

    def fake_chat_for_purpose(*args, **kwargs):
        calls.append(kwargs)
        assert kwargs["purpose"] == "fast_json"
        assert kwargs.get("json_mode") is True
        return (
            '[{"variable_name": "SECTION:Intro", '
            '"old_value": "Introduction", '
            '"prompt": "Rewrite this section", '
            '"new_value": "Updated intro"}]'
        )

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)

    rows = lfu.ask_variable_list(template_text="Introduction")

    assert len(rows) == 1
    assert rows[0].variable_name == "SECTION:Intro"
    assert rows[0].old_value == "Introduction"
    assert rows[0].prompt == "Rewrite this section"
    assert rows[0].new_value == "Updated intro"
    assert len(calls) == 1


def test_ask_variable_list_retries_until_parseable_json(monkeypatch):
    mock_llm_settings(monkeypatch)
    block_direct_requests(monkeypatch)

    calls = {"count": 0}

    def fake_chat_for_purpose(*args, **kwargs):
        calls["count"] += 1
        assert kwargs["purpose"] == "fast_json"
        assert kwargs.get("json_mode") is True

        if calls["count"] < 3:
            return "invalid json {"

        return (
            '[{"variable_name": "test", '
            '"old_value": "old", '
            '"prompt": "", '
            '"new_value": "new"}]'
        )

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)

    rows = lfu.ask_variable_list(template_text="some context", wait_seconds=0.01, max_retries=5)

    assert len(rows) == 1
    assert rows[0].variable_name == "test"
    assert calls["count"] == 3


def test_ask_variable_list_returns_empty_when_llm_not_configured(monkeypatch):
    monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", "")
    monkeypatch.setattr(
        type(settings),
        "azure_openai_base_endpoint",
        property(lambda self: ""),
    )

    called = False

    def fake_chat_for_purpose(*args, **kwargs):
        nonlocal called
        called = True
        return "[]"

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)

    rows = lfu.ask_variable_list(template_text="some context", wait_seconds=0.01, max_retries=1)

    assert rows == []
    assert called is False


def test_fill_excel_prompts_uses_llm_client_and_caches_duplicate_inputs(monkeypatch):
    mock_llm_settings(monkeypatch)
    block_direct_requests(monkeypatch)

    lfu.clear_request_caches()

    calls = {"count": 0}

    def fake_chat_for_purpose(*args, **kwargs):
        calls["count"] += 1
        assert kwargs["purpose"] == "answer"
        return f"processed_{calls['count']}"

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)

    value_1 = lfu.fill_excel_prompts(
        prompt="Update the value",
        context="Relevant context",
        old_value="Old value",
        variable_name="Variable name",
    )
    value_2 = lfu.fill_excel_prompts(
        prompt="Update the value",
        context="Relevant context",
        old_value="Old value",
        variable_name="Variable name",
    )

    assert value_1 == "processed_1"
    assert value_2 == "processed_1"
    assert calls["count"] == 1


def test_fill_excel_prompts_returns_old_value_on_llm_error(monkeypatch):
    mock_llm_settings(monkeypatch)
    block_direct_requests(monkeypatch)

    lfu.clear_request_caches()

    def fake_chat_for_purpose(*args, **kwargs):
        raise RuntimeError("mock llm failure")

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)

    value = lfu.fill_excel_prompts(
        prompt="Update this",
        context="Context",
        old_value="Original value",
        variable_name="Some variable",
    )

    assert value == "Original value"


def test_suggest_variable_name_uses_deterministic_context_labels(monkeypatch):
    lfu.clear_request_caches()

    name_1 = lfu.suggest_variable_name_from_context(
        old_value="102.50%",
        hint="labelled_value",
        context="The lower quartile result was 102.50% for the benchmark.",
    )
    name_2 = lfu.suggest_variable_name_from_context(
        old_value="102.50%",
        hint="labelled_value",
        context="The lower quartile result was 102.50% for the benchmark.",
    )

    assert name_1 == "Benchmark lower quartile"
    assert name_2 == "Benchmark lower quartile"


def test_suggest_variable_name_falls_back_when_llm_not_configured(monkeypatch):
    monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", "")
    monkeypatch.setattr(
        type(settings),
        "azure_openai_base_endpoint",
        property(lambda self: ""),
    )

    lfu.clear_request_caches()

    name = lfu.suggest_variable_name_from_context(
        old_value="2023",
        hint="fiscal year",
        context="The report relates to fiscal year 2023.",
    )

    assert name == "Fiscal Year"


def test_find_relevant_variables_integration_uses_llm_client(monkeypatch):
    mock_llm_settings(monkeypatch)
    block_direct_requests(monkeypatch)

    calls = []

    def fake_chat_for_purpose(*args, **kwargs):
        calls.append(kwargs)

        # ask_variable_list path
        if kwargs.get("json_mode") is True:
            return (
                '[{"variable_name": "VAR_CEO", '
                '"old_value": "John Doe", '
                '"prompt": "", '
                '"new_value": "Jane Smith"}]'
            )

        # suggest_variable_name_from_context path for regex-detected values
        if kwargs["purpose"] == "fast_json":
            return "Fiscal Year"

        # fill_excel_prompts path, if reached
        if kwargs["purpose"] == "answer":
            return "Mocked Answer"

        return "default"

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)

    tmp_transcript_path = None
    doc_path = None
    filled_excel_path = None

    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp_transcript:
            tmp_transcript_path = tmp_transcript.name

        doc = Document()
        doc.add_paragraph("The CEO John Doe presented the annual results for FY2023.")
        doc.save(tmp_transcript_path)

        files = {"transcript": tmp_transcript_path}

        doc_path, filled_excel_path = lfu.find_relevant_variables(files)

        assert os.path.exists(doc_path)
        assert os.path.exists(filled_excel_path)

        wb = openpyxl.load_workbook(filled_excel_path)
        ws = wb.active

        assert ws.max_row >= 2

        first_data_row = [ws.cell(row=2, column=col).value for col in range(1, 6)]

        assert first_data_row[0] == "VAR_CEO"
        assert first_data_row[1] == "John Doe"
        assert first_data_row[2] in ("", None)
        assert first_data_row[3] == "Jane Smith"

        assert any(call["purpose"] == "fast_json" for call in calls)

    finally:
        for path in [tmp_transcript_path, doc_path, filled_excel_path]:
            if path and os.path.exists(path):
                os.unlink(path)


def test_configure_updates_settings_singleton_and_globals(monkeypatch):
    mock_llm_settings(monkeypatch)
    
    # Store initial settings
    initial_key = settings.AZURE_OPENAI_API_KEY
    initial_endpoint = str(settings.AZURE_OPENAI_ENDPOINT)

    try:
        # Call configure with custom values
        lfu.configure("custom-api-key", "https://custom.endpoint/openai/deployments/model/chat/completions")

        # Verify globals are updated
        assert lfu.API_KEY == "custom-api-key"
        assert lfu.API_ENDPOINT == "https://custom.endpoint/openai/deployments/model/chat/completions"

        # Verify shared settings are updated dynamically
        assert settings.AZURE_OPENAI_API_KEY == "custom-api-key"
        assert "custom.endpoint" in str(settings.AZURE_OPENAI_ENDPOINT)

    finally:
        # Restore initial settings
        monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", initial_key)
        monkeypatch.setattr(settings, "AZURE_OPENAI_ENDPOINT", initial_endpoint)


def test_build_fallback_docx_survives_missing_python_docx_default_template(monkeypatch):
    def missing_default_template(*args, **kwargs):
        raise PackageNotFoundError("Package not found at 'docx/templates/default.docx'")

    monkeypatch.setattr(lfu, "Document", missing_default_template)

    path = lfu._build_fallback_docx({"FY2023": "FY2024"}, "Net turnover was EUR 1,000.")

    try:
        assert os.path.exists(path)
        assert zipfile.is_zipfile(path)
        with zipfile.ZipFile(path) as docx:
            document_xml = docx.read("word/document.xml").decode("utf-8")
        assert "Transfer Pricing Output (Fallback)" in document_xml
        assert "FY2023: FY2024" in document_xml
        assert "Net turnover was EUR 1,000." in document_xml
    finally:
        if os.path.exists(path):
            os.unlink(path)


def test_static_same_year_source_dates_are_not_suggested_for_rollforward():
    context = (
        "The OECD Guidelines, January 2022 were used as source material. "
        "The company was incorporated on the 1st of March 2022. "
        "The report covers FY2022."
    )

    assert lfu._is_static_historical("January 2022", context, 2022)
    assert lfu._is_static_historical("1st of March 2022", context, 2022)


def test_auto_rollforward_does_not_replace_bare_years():
    assert lfu._auto_rollforward("2022", 2022) == ""
    assert lfu._auto_rollforward("FY2022", 2022) == "FY2023"
    assert lfu._auto_rollforward("31 December 2022", 2022) == "31 December 2023"


def test_section_number_regex_filters_decimal_section_numbers():
    assert lfu.RE_SECTIONNUM.match("6.3")
    assert lfu.RE_SECTIONNUM.match("2.10.1")
    assert not lfu.RE_SECTIONNUM.match("2023")
    assert not lfu.RE_SECTIONNUM.match("6.3%")


def test_rollforward_year_tokens_handles_year_ranges():
    assert lfu.rollforward_year_tokens("Weighted Average 2020-2022", 2022, 2023) == "Weighted Average 2021-2023"


def test_preview_variables_uses_structured_detect_and_suggest(monkeypatch):
    calls = []

    def fake_detect(files):
        calls.append(files)
        return {"suggestions": [], "sources_analyzed": [], "fiscal_year_detected": "", "total_detected": 0}

    monkeypatch.setattr(lfu, "detect_and_suggest", fake_detect)

    result = lfu.preview_variables({"template": "template.docx"})

    assert result["total_detected"] == 0
    assert calls == [{"template": "template.docx"}]


def test_audit_workbook_headers_are_added_to_generated_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["variable_name", "old_value", "prompt", "new_value", "change_type"])
    ws.append(["Fiscal year", "FY2022", "", "FY2023", "Standardized change"])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    replacements, excel_path = lfu.load_and_annotate_replacements(excel_buf, "The report covers FY2022.")

    try:
        assert replacements == {"FY2022": "FY2023"}
        out_wb = openpyxl.load_workbook(excel_path)
        out_headers = [out_wb.active.cell(row=1, column=i).value for i in range(1, len(lfu.AUDIT_WORKBOOK_COLUMNS) + 1)]
        assert out_headers == lfu.AUDIT_WORKBOOK_COLUMNS
        assert out_wb.active.cell(row=2, column=10).value is True
    finally:
        if excel_path and os.path.exists(excel_path):
            os.unlink(excel_path)


def test_generate_ignores_rejected_rows_and_escapes_xml_text_values():
    template_doc = Document()
    template_doc.add_paragraph("Report for FY2022 with Client A.")

    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(lfu.AUDIT_WORKBOOK_COLUMNS)
    ws.append(["Rejected fiscal year", "FY2022", "", "FY2024", "Standardized change", "", "", "", "high", False, "", "", "rejected"])
    ws.append(["Client name", "Client A", "", "Client A & B <Group>", "Other", "", "", "", "high", True, "", "", "approved"])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})
        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
        assert "FY2022" in document_xml
        assert "FY2024" not in document_xml
        assert "Client A &amp; B &lt;Group&gt;" in document_xml
        Document(doc_path)
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)


def test_validate_output_document_blocks_stale_prior_fy():
    issues = lfu.validate_output_document("Updated report still mentions FY2022.", target_fy=2023)

    assert any(issue["rule"] == "old_year_fully_replaced" and issue["severity"] == "error" for issue in issues)


def test_detect_and_suggest_fills_financial_values_from_supporting_docs_without_llm(monkeypatch):
    monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", "")
    monkeypatch.setattr(
        type(settings),
        "azure_openai_base_endpoint",
        property(lambda self: ""),
    )

    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The Company employed 10 FTEs during FY2022.")
    template_doc.add_paragraph("The lower quartile was 102.50%, the median was 105.80%, and the upper quartile was 104.10%.")
    template_doc.add_paragraph("The tested party Berry ratio was 103.90%.")
    template_doc.add_paragraph("The operating result was EUR 100.000.")
    template_buf = io.BytesIO()
    template_doc.save(template_buf)
    template_buf.seek(0)
    template_buf.name = "prior-year.docx"

    transcript_doc = Document()
    transcript_doc.add_paragraph("FY2023 update: FTE count is 12 FTEs.")
    transcript_doc.add_paragraph("Benchmark lower quartile 103.00%, median 106.00%, upper quartile 108.00%.")
    transcript_doc.add_paragraph("Tested party Berry ratio 105.00%. Operating result EUR 120.000.")
    transcript_buf = io.BytesIO()
    transcript_doc.save(transcript_buf)
    transcript_buf.seek(0)
    transcript_buf.name = "transcript.docx"

    result = lfu.detect_and_suggest({"template": template_buf, "transcript": transcript_buf})
    values = {item["old_value"]: item["suggested_new_value"] for item in result["suggestions"]}

    assert values["10 FTEs"] == "12 FTEs"
    assert values["102.50%"] == "103.00%"
    assert values["105.80%"] == "106.00%"
    assert values["104.10%"] == "108.00%"
    assert values["103.90%"] == "105.00%"
    assert values["EUR 100.000"] == "EUR 120.000"


def test_detect_and_suggest_flags_placeholder_tokens_for_review(monkeypatch):
    monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", "")
    monkeypatch.setattr(
        type(settings),
        "azure_openai_base_endpoint",
        property(lambda self: ""),
    )

    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The tested party result is TBC.")
    template_doc.add_paragraph("The conclusion remains TBC.")
    template_buf = io.BytesIO()
    template_doc.save(template_buf)
    template_buf.seek(0)
    template_buf.name = "prior-year.docx"

    result = lfu.detect_and_suggest({"template": template_buf})
    placeholders = [item for item in result["suggestions"] if item["old_value"] == "TBC"]

    assert len(placeholders) == 1
    assert placeholders[0]["category"] == "Placeholder"
    assert placeholders[0]["variable_name"] == "Placeholder value"
    assert placeholders[0]["suggested_new_value"] == ""
    assert placeholders[0]["accepted"] is True
    assert placeholders[0]["occurrences"] == 2


def test_generate_replaces_reviewed_placeholder_tokens():
    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The tested party result is TBC.")
    template_doc.add_paragraph("The conclusion remains TBC.")
    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(lfu.AUDIT_WORKBOOK_COLUMNS)
    ws.append([
        "Fiscal year", "FY2022", "", "FY2023", "Standardized change",
        "", "", "", "high", True, "Approved roll-forward", "global_value", "approved",
    ])
    ws.append([
        "Placeholder value", "TBC", "", "within the arm's length range", "Placeholder",
        "", "", "", "high", True, "Filled during review", "global_value", "approved",
    ])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})
        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
        assert "TBC" not in document_xml
        assert document_xml.count("within the arm's length range") == 2
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)


def test_generate_replaces_blank_placeholder_with_no_source_marker():
    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The tested party result is TBC.")
    template_doc.add_paragraph("The conclusion remains TBC.")
    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(lfu.AUDIT_WORKBOOK_COLUMNS)
    ws.append([
        "Fiscal year", "FY2022", "", "FY2023", "Standardized change",
        "", "", "", "high", True, "Approved roll-forward", "global_value", "approved",
    ])
    ws.append([
        "Placeholder value", "TBC", "", "", "Placeholder",
        "", "", "", "low", True, "Missing source data", "global_value", "needs_review",
    ])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})
        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
        assert "TBC" not in document_xml
        assert lfu.NO_SOURCE_VALUE in document_xml
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)


def test_generate_handles_docx_without_header_footer_definitions():
    doc_buf = io.BytesIO(make_minimal_docx_bytes(
        "This report covers FY2022.\n"
        "The lower quartile was 102.50%.\n"
        "The pending item is TBC."
    ))
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(lfu.AUDIT_WORKBOOK_COLUMNS)
    ws.append([
        "Fiscal year", "FY2022", "", "FY2023", "Standardized change",
        "", "", "", "high", True, "Approved roll-forward", "global_value", "approved",
    ])
    ws.append([
        "Benchmark lower quartile", "102.50%", "", "103.90%", "Financial Data",
        "", "", "", "high", True, "Reviewed benchmark", "global_value", "approved",
    ])
    ws.append([
        "Placeholder value", "TBC", "", "", "Placeholder",
        "", "", "", "low", True, "Missing source data", "global_value", "needs_review",
    ])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})
        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
        assert "FY2023" in document_xml
        assert "103.90%" in document_xml
        assert "TBC" not in document_xml
        assert lfu.NO_SOURCE_VALUE in document_xml
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)


def test_generate_replaces_blank_financial_value_with_no_source_marker():
    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The lower quartile was 102.50%.")
    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(lfu.AUDIT_WORKBOOK_COLUMNS)
    ws.append([
        "Fiscal year", "FY2022", "", "FY2023", "Standardized change",
        "", "", "", "high", True, "Approved roll-forward", "global_value", "approved",
    ])
    ws.append([
        "Benchmark lower quartile", "102.50%", "", "", "Financial Data",
        "", "", "", "low", True, "No source figure available", "global_value", "needs_review",
    ])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})
        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
        assert "102.50%" not in document_xml
        assert lfu.NO_SOURCE_VALUE in document_xml
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)


def test_generate_blocks_unreviewed_financial_values_during_rollforward():
    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The lower quartile was 102.50%.")
    template_doc.add_paragraph("The Company employed 10 FTEs.")
    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["variable_name", "old_value", "prompt", "new_value", "change_type"])
    ws.append(["Fiscal year", "FY2022", "", "FY2023", "Standardized change"])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    with pytest.raises(ValueError, match="financial/benchmark values require review"):
        lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})


def test_generate_allows_rejected_financial_rows_as_reviewed_noops():
    template_doc = Document()
    template_doc.add_paragraph("This report covers FY2022.")
    template_doc.add_paragraph("The lower quartile was 102.50%.")
    template_doc.add_paragraph("The Company employed 10 FTEs.")
    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(lfu.AUDIT_WORKBOOK_COLUMNS)
    ws.append([
        "Fiscal year", "FY2022", "", "FY2023", "Standardized change",
        "", "", "", "high", True, "Approved roll-forward", "global_value", "approved",
    ])
    ws.append([
        "Benchmark lower quartile", "102.50%", "", "102.50%", "Contextual change",
        "", "", "", "low", False, "Rejected in review; keep current", "global_value", "rejected",
    ])
    ws.append([
        "FTE headcount", "10 FTEs", "", "10 FTEs", "Contextual change",
        "", "", "", "low", False, "Rejected in review; keep current", "global_value", "rejected",
    ])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})
        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
        assert "FY2023" in document_xml
        assert "102.50%" in document_xml
        assert "10 FTEs" in document_xml
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)


def test_validate_output_document_blocks_inconsistent_benchmark_year_headers():
    issues = lfu.validate_output_document(
        "Berry ratio | 2023 | 2021 | 2020 | Weighted Average Berry ratio (2021-2023)",
        target_fy=2023,
    )

    assert any(issue["rule"] == "benchmark_range_integrity" and issue["severity"] == "error" for issue in issues)


def test_generate_filters_global_bare_year_replacements_and_updates_footnotes():
    template_doc = Document()
    template_doc.add_paragraph("Cover report for FY2022.")
    template_doc.add_paragraph("OECD Guidelines, January 2022.")

    doc_buf = io.BytesIO()
    template_doc.save(doc_buf)
    doc_buf.seek(0)

    with zipfile.ZipFile(doc_buf, "a", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/footnotes.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:footnote w:id="2"><w:p><w:r><w:t>FY2022 financial statements</w:t></w:r></w:p></w:footnote>'
                "</w:footnotes>"
            ),
        )
    doc_buf.seek(0)
    doc_buf.name = "template.docx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["variable_name", "old_value", "prompt", "new_value", "change_type"])
    ws.append(["Unsafe bare year", "2022", "", "2023", "Standardized change"])
    ws.append(["Fiscal year", "FY2022", "", "FY2023", "Standardized change"])
    excel_buf = io.BytesIO()
    wb.save(excel_buf)
    excel_buf.seek(0)
    excel_buf.name = "variables.xlsx"

    doc_path = None
    excel_path = None
    try:
        doc_path, excel_path = lfu.generate_doc_from_excel_map({"template": doc_buf, "excel": excel_buf})

        with zipfile.ZipFile(doc_path) as zf:
            document_xml = zf.read("word/document.xml").decode("utf-8")
            footnotes_xml = zf.read("word/footnotes.xml").decode("utf-8")

        assert "FY2022" not in document_xml
        assert "FY2023" in document_xml
        assert "FY2022" not in footnotes_xml
        assert "FY2023 financial statements" in footnotes_xml
        assert "January 2022" in document_xml
        assert "January 2023" not in document_xml
    finally:
        for path in (doc_path, excel_path):
            if path and os.path.exists(path):
                os.unlink(path)
