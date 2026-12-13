"""
End-to-end mock tests for the Local File Updater pipeline.

Creates realistic mock files (Excel, DOCX templates, transcripts) and runs them
through each step of the updater to verify correct output.
"""

import io
import os
import tempfile

import openpyxl
import pytest
from docx import Document
from pptx import Presentation
from pptx.util import Inches

from app.core import llm_client
from app.core.config import settings
from app.services import local_file_updater as lfu


DEFAULT_REVIEWED_FINANCIAL_VALUES = [
    ("Net turnover", "€ 1,500,000"),
    ("Prior year net turnover", "€ 1,400,000"),
    ("Employees", "10 FTEs"),
    ("Employee count", "14"),
    ("Prior year employee count", "12"),
    ("Benchmark lower quartile", "2.50%"),
    ("Benchmark upper quartile", "5.80%"),
    ("Benchmark median", "4.10%"),
    ("Berry ratio median", "1.15"),
    ("Berry ratio upper quartile", "1.25"),
    ("Detected section-like number", "4"),
    ("Detected section-like number", "5"),
]


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------

@pytest.fixture(autouse=True)
def _clear_caches():
    lfu.clear_request_caches()
    yield
    lfu.clear_request_caches()


@pytest.fixture()
def mock_llm(monkeypatch):
    monkeypatch.setattr(settings, "AZURE_OPENAI_API_KEY", "mock-key")
    monkeypatch.setattr(
        type(settings),
        "azure_openai_base_endpoint",
        property(lambda self: "https://mock.openai.azure.com"),
    )

    def fail_direct(*a, **kw):
        raise AssertionError("Direct requests.post must not be used")

    monkeypatch.setattr(lfu.requests, "post", fail_direct)

    def fake_chat_for_purpose(*args, **kwargs):
        purpose = kwargs.get("purpose", "")
        if kwargs.get("json_mode") is True:
            return (
                '[{"variable_name": "CEO Name", "old_value": "John Doe", '
                '"prompt": "", "new_value": "Jane Smith"},'
                '{"variable_name": "Fiscal Year", "old_value": "FY2023", '
                '"prompt": "", "new_value": "FY2024"},'
                '{"variable_name": "Net Turnover", "old_value": "€ 1,500,000", '
                '"prompt": "", "new_value": "€ 1,750,000"},'
                '{"variable_name": "SECTION:Conclusion", "old_value": "In conclusion, the results for FY2023 show growth.", '
                '"prompt": "Rewrite this conclusion for FY2024 reflecting improved performance.", '
                '"new_value": ""}]'
            )
        if purpose == "fast_json":
            return "Suggested Variable Name"
        if purpose == "answer":
            return "In conclusion, the results for FY2024 show continued strong growth and improved margins."
        return "default"

    monkeypatch.setattr(llm_client, "chat_for_purpose", fake_chat_for_purpose)
    return fake_chat_for_purpose


# ---------------------------------------------------------------------------
# Mock file builders
# ---------------------------------------------------------------------------

def make_mock_excel(rows: list[dict] | None = None) -> str:
    """Create a mock variables Excel file. Returns path."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["variable_name", "old_value", "prompt", "new_value", "change_type"])

    if rows:
        existing_old_values = {r.get("old_value", "") for r in rows}
        for r in rows:
            ws.append([
                r.get("variable_name", ""),
                r.get("old_value", ""),
                r.get("prompt", ""),
                r.get("new_value", ""),
                r.get("change_type", ""),
            ])
        for variable_name, value in DEFAULT_REVIEWED_FINANCIAL_VALUES:
            if value not in existing_old_values:
                ws.append([variable_name, value, "", value, "Contextual change"])

    path = os.path.join(tempfile.mkdtemp(), "mock_variables.xlsx")
    wb.save(path)
    return path


def append_default_financial_reviews(excel_path: str) -> None:
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    existing = {}
    for r in range(2, ws.max_row + 1):
        existing[str(ws.cell(row=r, column=2).value or "").strip()] = r
    for variable_name, value in DEFAULT_REVIEWED_FINANCIAL_VALUES:
        if value in existing:
            row_idx = existing[value]
            ws.cell(row=row_idx, column=1, value=variable_name)
            ws.cell(row=row_idx, column=4, value=value)
            ws.cell(row=row_idx, column=5, value="Contextual change")
            ws.cell(row=row_idx, column=9, value="reviewed")
            ws.cell(row=row_idx, column=10, value=True)
            ws.cell(row=row_idx, column=11, value="Reviewed in E2E fixture")
            ws.cell(row=row_idx, column=12, value="manual_review")
            ws.cell(row=row_idx, column=13, value="approved")
        else:
            ws.append([
                variable_name,
                value,
                "",
                value,
                "Contextual change",
                "test_fixture",
                "mock_template",
                f"occ_{ws.max_row}",
                "reviewed",
                True,
                "Reviewed in E2E fixture",
                "manual_review",
                "approved",
            ])
            existing[value] = ws.max_row
    wb.save(excel_path)


def make_mock_docx_template(content_paragraphs: list[str] | None = None) -> str:
    """Create a mock DOCX template containing realistic placeholders."""
    doc = Document()

    if content_paragraphs is None:
        content_paragraphs = [
            "TRANSFER PRICING DOCUMENTATION",
            "Prepared for: ABC Corporation B.V.",
            "Prepared by: John Doe",
            "",
            "Financial Year Ended 31 December 2023",
            "",
            "1. Introduction",
            "This report covers the intercompany transactions of ABC Corporation B.V. "
            "for the financial year ended 31 December 2023 (FY2023).",
            "",
            "The CEO John Doe presented the annual results.",
            "",
            "2. Financial Summary",
            "Net turnover for FY2023 was € 1,500,000.",
            "The Berry ratio median was 1.15 with an upper quartile of 1.25.",
            "Number of employees: 10 FTEs.",
            "",
            "3. Benchmark Analysis",
            "The interquartile range is 2.50% to 5.80%, with a median of 4.10%.",
            "Upper quartile: 5.80%",
            "Lower quartile: 2.50%",
            "",
            "4. Conclusion",
            "In conclusion, the results for FY2023 show growth.",
        ]

    for text in content_paragraphs:
        doc.add_paragraph(text)

    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "FY2023"
    table.cell(0, 2).text = "FY2022"
    table.cell(1, 0).text = "Net turnover"
    table.cell(1, 1).text = "€ 1,500,000"
    table.cell(1, 2).text = "€ 1,400,000"
    table.cell(2, 0).text = "Employees"
    table.cell(2, 1).text = "14"
    table.cell(2, 2).text = "12"

    path = os.path.join(tempfile.mkdtemp(), "mock_template.docx")
    doc.save(path)
    return path


def make_mock_pptx_template() -> str:
    """Create a mock PPTX template with placeholders."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # blank layout

    txBox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
    tf = txBox.text_frame
    tf.text = "Transfer Pricing Report FY2023"

    txBox2 = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(3))
    tf2 = txBox2.text_frame
    tf2.text = "Prepared by: John Doe"
    p = tf2.add_paragraph()
    p.text = "Net turnover: € 1,500,000"
    p2 = tf2.add_paragraph()
    p2.text = "Financial Year Ended 31 December 2023"

    path = os.path.join(tempfile.mkdtemp(), "mock_template.pptx")
    prs.save(path)
    return path


def make_mock_transcript() -> str:
    """Create a mock transcript DOCX."""
    doc = Document()
    doc.add_paragraph(
        "The CEO John Doe presented the annual results for FY2023. "
        "Net turnover increased to € 1,500,000. "
        "The Berry ratio median was 1.15. "
        "Number of employees grew to 10 FTEs. "
        "Financial Year Ended 31 December 2023."
    )
    path = os.path.join(tempfile.mkdtemp(), "mock_transcript.docx")
    doc.save(path)
    return path


def make_mock_guidelines() -> str:
    """Create a mock guidelines text file."""
    path = os.path.join(tempfile.mkdtemp(), "mock_guidelines.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write(
            "OECD Transfer Pricing Guidelines 2022\n"
            "Chapter VI: Special Considerations for Intangibles\n"
            "The arm's length principle applies to all intercompany transactions.\n"
        )
    return path


def make_mock_pdf_text() -> str:
    """Return mock PDF text (we pass it as context, not as a real PDF)."""
    return (
        "--- Page 1 ---\n"
        "ABC Corporation B.V.\n"
        "Consolidated Financial Statements\n"
        "For the year ended 31 December 2023\n"
        "\n"
        "Revenue: € 1,500,000\n"
        "Operating expenses: € 1,350,000\n"
        "Net profit: € 150,000\n"
    )


def read_excel_to_dicts(path: str) -> list[dict]:
    """Read an Excel file into a list of dicts keyed by header."""
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [str(c.value).strip().lower() if c.value else f"col_{i}"
               for i, c in enumerate(ws[1], 1)]
    rows = []
    for r in range(2, ws.max_row + 1):
        row = {}
        for i, h in enumerate(headers, 1):
            val = ws.cell(row=r, column=i).value
            row[h] = str(val).strip() if val is not None else ""
        rows.append(row)
    return rows


def read_docx_text(path: str) -> str:
    """Read paragraph and table text from a DOCX."""
    doc = Document(path)
    texts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                texts.append(cell.text)
    return "\n".join(texts)


def read_pptx_text(path: str) -> str:
    """Read all text from a PPTX."""
    prs = Presentation(path)
    texts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                texts.append(shape.text)
    return "\n".join(texts)


# ---------------------------------------------------------------------------
# Test: Step 3 — generate_doc_from_excel_map (DOCX) — no LLM needed
# ---------------------------------------------------------------------------

class TestGenerateDocxFromExcel:
    """Step 3: apply old→new replacements from Excel onto a DOCX template."""

    def test_standard_replacements_applied(self):
        excel_path = make_mock_excel([
            {"variable_name": "Fiscal Year", "old_value": "FY2023", "new_value": "FY2024"},
            {"variable_name": "CEO Name", "old_value": "John Doe", "new_value": "Jane Smith"},
            {"variable_name": "Net Turnover", "old_value": "€ 1,500,000", "new_value": "€ 1,750,000"},
        ])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, filled_xl = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        assert doc_path and os.path.exists(doc_path)
        text = read_docx_text(doc_path)

        assert "FY2024" in text, "FY2023 should be replaced with FY2024"
        assert "FY2023" not in text, "FY2023 should no longer appear"
        assert "Jane Smith" in text, "John Doe should be replaced with Jane Smith"
        assert "John Doe" not in text, "John Doe should no longer appear"
        assert "€ 1,750,000" in text, "Turnover should be updated"

        for p in [doc_path, filled_xl, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_no_replacement_when_old_equals_new(self):
        excel_path = make_mock_excel([
            {"variable_name": "Same Value", "old_value": "FY2023", "new_value": "FY2023"},
        ])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        text = read_docx_text(doc_path)
        assert "FY2023" in text, "Value should remain unchanged when old == new"

        for p in [doc_path, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_empty_new_value_is_skipped(self):
        excel_path = make_mock_excel([
            {"variable_name": "Missing New", "old_value": "FY2023", "new_value": ""},
        ])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        text = read_docx_text(doc_path)
        assert "FY2023" in text, "Should not replace when new_value is empty"

        for p in [doc_path, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_table_cells_are_replaced(self):
        excel_path = make_mock_excel([
            {"variable_name": "Turnover", "old_value": "€ 1,500,000", "new_value": "€ 1,750,000"},
            {"variable_name": "Year Header", "old_value": "FY2023", "new_value": "FY2024"},
        ])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        doc = Document(doc_path)
        table_text = ""
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    table_text += cell.text + " "

        assert "€ 1,750,000" in table_text, "Table cell value should be replaced"
        assert "FY2024" in table_text, "Table header year should be replaced"

        for p in [doc_path, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_filled_excel_is_saved_alongside_doc(self):
        excel_path = make_mock_excel([
            {"variable_name": "Year", "old_value": "FY2023", "new_value": "FY2024"},
        ])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, filled_xl = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        assert filled_xl and os.path.exists(filled_xl), "Filled Excel should be saved"
        rows = read_excel_to_dicts(filled_xl)
        assert len(rows) >= 1
        assert rows[0]["old_value"] == "FY2023"
        assert rows[0]["new_value"] == "FY2024"

        for p in [doc_path, filled_xl, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)


# ---------------------------------------------------------------------------
# Test: Step 3 — generate_doc_from_excel_map (PPTX)
# ---------------------------------------------------------------------------

class TestGeneratePptxFromExcel:
    """Step 3 with a PPTX template instead of DOCX."""

    def test_pptx_replacements_applied(self):
        excel_path = make_mock_excel([
            {"variable_name": "Fiscal Year", "old_value": "FY2023", "new_value": "FY2024"},
            {"variable_name": "CEO", "old_value": "John Doe", "new_value": "Jane Smith"},
            {"variable_name": "Turnover", "old_value": "€ 1,500,000", "new_value": "€ 1,750,000"},
        ])
        template_path = make_mock_pptx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, filled_xl = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        assert doc_path and doc_path.endswith(".pptx")
        text = read_pptx_text(doc_path)

        assert "FY2024" in text, "PPTX: FY2023 should become FY2024"
        assert "Jane Smith" in text, "PPTX: John Doe should become Jane Smith"
        assert "€ 1,750,000" in text, "PPTX: turnover should be updated"

        for p in [doc_path, filled_xl, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_pptx_date_in_body_replaced(self):
        excel_path = make_mock_excel([
            {"variable_name": "Date", "old_value": "31 December 2023", "new_value": "31 December 2024"},
        ])
        template_path = make_mock_pptx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        text = read_pptx_text(doc_path)
        assert "31 December 2024" in text
        assert "31 December 2023" not in text

        for p in [doc_path, excel_path, template_path]:
            if p and os.path.exists(p):
                os.unlink(p)


# ---------------------------------------------------------------------------
# Test: Regex detection — _detect_standard_and_context_spans
# ---------------------------------------------------------------------------

class TestRegexDetection:
    """Verify that regex-based detection finds the right variable types."""

    SAMPLE_CONTEXT = (
        "ABC Corporation B.V.\n"
        "Financial Year Ended 31 December 2023\n"
        "FY2023 Annual Report\n"
        "Period: 2022-2023\n"
        "\n"
        "Net turnover was € 1,500,000.\n"
        "Berry ratio median: 1.15\n"
        "Upper quartile: 5.80%\n"
        "Lower quartile: 2.50%\n"
        "Number of employees: 10 FTEs\n"
    )

    def test_detects_fy_pattern(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        old_values = [s[0] for s in spans]
        assert any("FY2023" in v for v in old_values), "Should detect FY2023"

    def test_detects_date_pattern(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        old_values = [s[0] for s in spans]
        assert any("31 December 2023" in v for v in old_values), "Should detect full date"

    def test_detects_year(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        old_values = [s[0] for s in spans]
        assert any("2023" in v for v in old_values), "Should detect standalone year"

    def test_detects_percentage(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        old_values = [s[0] for s in spans]
        assert any("5.80%" in v for v in old_values), "Should detect percentage near label"

    def test_detects_currency(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        old_values = [s[0] for s in spans]
        has_currency = any("1,500,000" in v or "€" in v for v in old_values)
        assert has_currency, "Should detect currency value near 'Net turnover' label"

    def test_classifies_dates_as_standardized(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        standardized = [(v, ct) for v, ct, _ in spans if ct == "Standardized change"]
        std_values = [v for v, _ in standardized]
        assert any("FY2023" in v for v in std_values), "FY2023 should be Standardized change"

    def test_classifies_financials_as_contextual(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        contextual = [(v, ct) for v, ct, _ in spans if ct == "Contextual change"]
        ctx_values = [v for v, _ in contextual]
        assert any("%" in v for v in ctx_values), "Percentages should be Contextual change"

    def test_empty_context_returns_empty(self):
        assert lfu._detect_standard_and_context_spans("") == []
        assert lfu._detect_standard_and_context_spans(None) == []

    def test_no_duplicates(self):
        spans = lfu._detect_standard_and_context_spans(self.SAMPLE_CONTEXT)
        old_values = [s[0] for s in spans]
        assert len(old_values) == len(set(old_values)), "Should not contain duplicate old_values"


# ---------------------------------------------------------------------------
# Test: _classify_change_type
# ---------------------------------------------------------------------------

class TestClassifyChangeType:

    def test_fy_pattern(self):
        assert lfu._classify_change_type("FY2023") == "Standardized change"

    def test_date_pattern(self):
        assert lfu._classify_change_type("31 December 2023") == "Standardized change"

    def test_year_pattern(self):
        assert lfu._classify_change_type("2023") == "Standardized change"

    def test_percentage(self):
        assert lfu._classify_change_type("5.80%") == "Contextual change"

    def test_currency(self):
        assert lfu._classify_change_type("€ 1,500,000") == "Contextual change"

    def test_plain_text(self):
        assert lfu._classify_change_type("John Doe") == ""

    def test_empty(self):
        assert lfu._classify_change_type("") == ""


# ---------------------------------------------------------------------------
# Test: Step 1 — find_relevant_variables (LLM mocked)
# ---------------------------------------------------------------------------

class TestFindRelevantVariables:
    """Step 1: detect variables from context, produce annotated Excel."""

    def test_produces_excel_with_llm_rows(self, mock_llm):
        transcript_path = make_mock_transcript()

        doc_path, excel_path = lfu.find_relevant_variables(
            {"transcript": transcript_path}
        )

        assert excel_path and os.path.exists(excel_path)
        assert doc_path and os.path.exists(doc_path)

        rows = read_excel_to_dicts(excel_path)
        old_values = [r["old_value"] for r in rows]

        assert "John Doe" in old_values, "LLM-detected CEO name should appear"
        assert "FY2023" in old_values, "LLM-detected or regex-detected FY should appear"

        for p in [transcript_path, doc_path, excel_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_produces_excel_without_any_input_files(self, mock_llm):
        doc_path, excel_path = lfu.find_relevant_variables({})

        assert excel_path and os.path.exists(excel_path)
        assert doc_path and os.path.exists(doc_path)

        for p in [doc_path, excel_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_uses_provided_excel_as_base(self, mock_llm):
        base_excel = make_mock_excel([
            {"variable_name": "Pre-existing", "old_value": "ExistingVal", "new_value": "UpdatedVal"},
        ])

        with open(base_excel, "rb") as xl:
            doc_path, excel_path = lfu.find_relevant_variables({"excel": xl})

        rows = read_excel_to_dicts(excel_path)
        old_values = [r["old_value"] for r in rows]
        assert "ExistingVal" in old_values, "Pre-existing rows should be preserved"

        for p in [base_excel, doc_path, excel_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_regex_detections_augment_llm_output(self, mock_llm):
        transcript_path = make_mock_transcript()

        _, excel_path = lfu.find_relevant_variables(
            {"transcript": transcript_path}
        )

        rows = read_excel_to_dicts(excel_path)
        change_types = [r.get("change_type", "") for r in rows]

        has_standardized = any("Standardized" in ct for ct in change_types)
        assert has_standardized, "Regex should detect standardized changes (dates/FY)"

        for p in [transcript_path, excel_path]:
            if p and os.path.exists(p):
                os.unlink(p)


# ---------------------------------------------------------------------------
# Test: Step 2 — fill_section_values (LLM mocked)
# ---------------------------------------------------------------------------

class TestFillSectionValues:
    """Step 2: fill section-level prompts via LLM."""

    def test_section_prompts_filled_by_llm(self, mock_llm):
        excel_path = make_mock_excel([
            {"variable_name": "SECTION:Conclusion",
             "old_value": "In conclusion, the results for FY2023 show growth.",
             "prompt": "Rewrite for FY2024",
             "new_value": ""},
            {"variable_name": "Year", "old_value": "FY2023", "new_value": "FY2024"},
        ])

        with open(excel_path, "rb") as xl:
            doc_path, filled_path = lfu.fill_section_values({"excel": xl})

        assert filled_path and os.path.exists(filled_path)
        rows = read_excel_to_dicts(filled_path)

        section_row = next((r for r in rows if "SECTION" in r.get("variable_name", "")), None)
        assert section_row is not None, "Section row should exist"
        assert section_row["new_value"] != "", "LLM should fill the section's new_value"

        for p in [excel_path, doc_path, filled_path]:
            if p and os.path.exists(p):
                os.unlink(p)


# ---------------------------------------------------------------------------
# Test: Full 3-step pipeline (LLM mocked)
# ---------------------------------------------------------------------------

class TestFullPipeline:
    """Run all 3 steps sequentially and verify end-to-end output."""

    def test_full_pipeline_docx(self, mock_llm):
        transcript_path = make_mock_transcript()
        template_path = make_mock_docx_template()

        # Step 1: detect variables
        _, step1_excel = lfu.find_relevant_variables(
            {"transcript": transcript_path}
        )
        assert step1_excel and os.path.exists(step1_excel)

        # Step 2: fill sections
        with open(step1_excel, "rb") as xl:
            _, step2_excel = lfu.fill_section_values({"excel": xl})

        assert step2_excel and os.path.exists(step2_excel)

        # Manually set new_values for rows that the LLM didn't fill
        wb = openpyxl.load_workbook(step2_excel)
        ws = wb.active
        for r in range(2, ws.max_row + 1):
            old_v = str(ws.cell(r, 2).value or "").strip()
            new_v = str(ws.cell(r, 4).value or "").strip()
            if old_v == "FY2023" and not new_v:
                ws.cell(r, 4, "FY2024")
            elif old_v == "John Doe" and not new_v:
                ws.cell(r, 4, "Jane Smith")
        wb.save(step2_excel)
        append_default_financial_reviews(step2_excel)

        # Step 3: generate output document
        with open(template_path, "rb") as tmpl, open(step2_excel, "rb") as xl:
            doc_path, final_excel = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        assert doc_path and os.path.exists(doc_path)
        text = read_docx_text(doc_path)

        assert "FY2024" in text or "Jane Smith" in text, \
            "At least one replacement should have been applied"

        for p in [transcript_path, template_path, step1_excel, step2_excel,
                  doc_path, final_excel]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_full_pipeline_pptx(self, mock_llm):
        transcript_path = make_mock_transcript()
        template_path = make_mock_pptx_template()

        # Step 1
        _, step1_excel = lfu.find_relevant_variables(
            {"transcript": transcript_path}
        )

        # Ensure replacement values are set
        wb = openpyxl.load_workbook(step1_excel)
        ws = wb.active
        for r in range(2, ws.max_row + 1):
            old_v = str(ws.cell(r, 2).value or "").strip()
            if old_v == "FY2023":
                ws.cell(r, 4, "FY2024")
            elif old_v == "John Doe":
                ws.cell(r, 4, "Jane Smith")
        wb.save(step1_excel)
        append_default_financial_reviews(step1_excel)

        # Step 3: generate PPTX
        with open(template_path, "rb") as tmpl, open(step1_excel, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        assert doc_path and doc_path.endswith(".pptx")
        text = read_pptx_text(doc_path)
        assert "FY2024" in text or "Jane Smith" in text

        for p in [transcript_path, template_path, step1_excel, doc_path]:
            if p and os.path.exists(p):
                os.unlink(p)


# ---------------------------------------------------------------------------
# Test: Edge cases
# ---------------------------------------------------------------------------

class TestEdgeCases:

    def test_generate_with_no_template_produces_fallback_docx(self):
        excel_path = make_mock_excel([
            {"variable_name": "Year", "old_value": "FY2023", "new_value": "FY2024"},
        ])

        with open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"excel": xl, "template": None}
            )

        assert doc_path and doc_path.endswith(".docx")
        text = read_docx_text(doc_path)
        assert "FY2023" in text, "Fallback doc should list the replacement"
        assert "FY2024" in text

        for p in [excel_path, doc_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_generate_with_empty_excel(self):
        excel_path = make_mock_excel([])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        text = read_docx_text(doc_path)
        assert "FY2023" in text, "No replacements should leave template unchanged"

        for p in [excel_path, template_path, doc_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_multiple_occurrences_all_replaced(self):
        """FY2023 appears in multiple paragraphs — all should be replaced."""
        excel_path = make_mock_excel([
            {"variable_name": "FY", "old_value": "FY2023", "new_value": "FY2024"},
        ])
        template_path = make_mock_docx_template()

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        doc = Document(doc_path)
        all_text = "\n".join(p.text for p in doc.paragraphs)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    all_text += "\n" + cell.text

        assert "FY2023" not in all_text, "ALL occurrences of FY2023 should be replaced"
        assert all_text.count("FY2024") >= 2, "FY2024 should appear in multiple places"

        for p in [excel_path, template_path, doc_path]:
            if p and os.path.exists(p):
                os.unlink(p)

    def test_special_characters_in_values(self):
        """Values with regex-special chars (€, parentheses) should replace correctly."""
        excel_path = make_mock_excel([
            {"variable_name": "Amount", "old_value": "€ 1,500,000", "new_value": "€ 2,000,000"},
        ])
        template_path = make_mock_docx_template(
            ["Total revenue: € 1,500,000 for the period."]
        )

        with open(template_path, "rb") as tmpl, open(excel_path, "rb") as xl:
            doc_path, _ = lfu.generate_doc_from_excel_map(
                {"template": tmpl, "excel": xl}
            )

        text = read_docx_text(doc_path)
        assert "€ 2,000,000" in text
        assert "€ 1,500,000" not in text

        for p in [excel_path, template_path, doc_path]:
            if p and os.path.exists(p):
                os.unlink(p)


# ---------------------------------------------------------------------------
# Test: DOCX helper functions directly
# ---------------------------------------------------------------------------

class TestDocxHelpers:

    def test_replace_in_paragraph(self):
        doc = Document()
        p = doc.add_paragraph("The report covers FY2023 for ABC Corp.")
        lfu.replace_in_paragraph(p, {"FY2023": "FY2024", "ABC Corp": "XYZ Ltd"})
        assert "FY2024" in p.text
        assert "XYZ Ltd" in p.text
        assert "FY2023" not in p.text

    def test_replace_in_paragraph_no_match(self):
        doc = Document()
        p = doc.add_paragraph("No matching content here.")
        original = p.text
        lfu.replace_in_paragraph(p, {"FY2023": "FY2024"})
        assert p.text == original

    def test_replace_placeholders_pptx(self):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        txBox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        txBox.text_frame.text = "Report for FY2023"
        lfu.replace_placeholders_pptx(prs, {"FY2023": "FY2024"})

        result_text = ""
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                result_text += shape.text
        assert "FY2024" in result_text
        assert "FY2023" not in result_text


# ---------------------------------------------------------------------------
# Test: File loaders
# ---------------------------------------------------------------------------

class TestFileLoaders:

    def test_load_transcript(self):
        path = make_mock_transcript()
        with open(path, "rb") as f:
            text = lfu.load_transcript(f)
        assert "John Doe" in text
        assert "FY2023" in text
        os.unlink(path)

    def test_load_transcript_none(self):
        assert lfu.load_transcript(None) == ""

    def test_load_guidelines(self):
        text = lfu.load_guidelines()
        assert "OECD" in text

    def test_load_guidelines_returns_focused_context(self):
        assert "No placeholder values" in lfu.load_guidelines()

    def test_load_template_docx(self):
        path = make_mock_docx_template()
        with open(path, "rb") as f:
            text = lfu.load_template(f)
        assert "FY2023" in text
        assert "John Doe" in text
        os.unlink(path)
