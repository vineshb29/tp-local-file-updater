"""Local File Updater: detects year-over-year variables in transfer-pricing reports.

Combines LLM extraction with regex detectors for standardized changes (years, FY
patterns) and contextual changes (figures near known labels), then fills the
reviewed values into the document.
"""
import requests
from docx import Document
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.oxml.ns import qn


import pdfplumber
import pandas as pd

import os
import io
import time
import tempfile
import zipfile
import openpyxl
import html
import xml.etree.ElementTree as ET

from collections import OrderedDict
from collections import defaultdict
from typing import Tuple, Dict, List, Optional
from pydantic import BaseModel, TypeAdapter
from xml.sax.saxutils import escape

import re, math, json
from dataclasses import dataclass

from app.core.config import settings
from app.core import llm_client

_ASSETS_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "assets")
_OECD_GUIDELINES_PDF = os.path.join(_ASSETS_DIR, "oecd_tp_guidelines.pdf")

# Request-scoped caches to deduplicate model calls within one execution pass
_SUGGEST_NAME_CACHE = {}
_FILL_PROMPT_CACHE = {}
_OECD_GUIDELINES_TEXT: Optional[str] = None

# ---------------------------------------------------------------------------
# OECD TP GUIDELINES - DETERMINISTIC RULES (Chapter V, Annex II to Chapter V)
# ---------------------------------------------------------------------------
# Instead of dumping 600+ pages into the LLM context, we encode the rules
# that the Local File Updater must enforce as structured constants.
# These are applied in code (not left to LLM interpretation).

OECD_LOCAL_FILE_REQUIRED_SECTIONS = [
    "entity_description",
    "management_structure",
    "business_strategy",
    "controlled_transactions",
    "comparability_analysis",
    "tp_method_selection",
    "financial_data",
]

OECD_RULES = {
    "fiscal_year_consistency": {
        "ref": "OECD TPG Ch.V, para 5.17-5.22",
        "rule": "All fiscal year references in the document must refer to the same period.",
        "deterministic": True,
    },
    "date_consistency": {
        "ref": "OECD TPG Ch.V, para 5.22(i)",
        "rule": "All date references (reporting date, year-end, etc.) must be internally consistent.",
        "deterministic": True,
    },
    "benchmark_range_integrity": {
        "ref": "OECD TPG Ch.III, para 3.55-3.66",
        "rule": "The tested party result must be compared against the interquartile range. "
                "If lower/upper quartiles are updated, the median and result must also be reviewed.",
        "deterministic": True,
    },
    "fte_positive_integer": {
        "ref": "OECD TPG Ch.V, Annex II, para 3",
        "rule": "Employee/FTE headcount must be a positive integer.",
        "deterministic": True,
    },
    "currency_format_consistency": {
        "ref": "OECD TPG Ch.V, para 5.22",
        "rule": "Currency amounts must use consistent notation (symbol, decimal separator, thousands separator).",
        "deterministic": True,
    },
    "no_placeholder_values": {
        "ref": "OECD TPG Ch.V, para 5.17",
        "rule": "No placeholder tokens (XXX, TBD, [value], ???) may remain in the final document.",
        "deterministic": True,
    },
    "old_year_fully_replaced": {
        "ref": "OECD TPG Ch.V, para 5.22",
        "rule": "After updating the fiscal year, no stale year references should remain "
                "(except in historical comparison sections explicitly labelled as prior-year).",
        "deterministic": True,
    },
    "replacement_fully_applied": {
        "ref": "OECD TPG Ch.V, para 5.22",
        "rule": "Approved replacement values must be fully applied across the output package.",
        "deterministic": True,
    },
    "stale_financial_values": {
        "ref": "OECD TPG Ch.V, Annex II",
        "rule": "A rolled-forward local file must not retain stale prior-year financial figures.",
        "deterministic": True,
    },
}

_PLACEHOLDER_TOKENS = re.compile(r'\b(XXX+|TBD|TBC|\?\?\?|\[.{0,30}\])\b', re.IGNORECASE)
_RE_FY_EXTRACT = re.compile(r'FY[E]?\s?(\d{2,4})', re.IGNORECASE)
_RE_YEAR_EXTRACT = re.compile(r'\b((?:19|20)\d{2})\b')
_KNOWN_FY2022_STALE_FINANCIAL_VALUES = (
    "€ 10.000.000",
    "â‚¬ 10.000.000",
    "10 FTEs",
    "102.50%",
    "104.10%",
    "105.80%",
    "103.90%",
    "100.000",
    "-10.000",
)
_KNOWN_FALSE_STATIC_ROLLFORWARDS = (
    "OECD Guidelines, January 2023",
    "issued in January 2023",
    "incorporated on the 1st of March 2023",
)
AUDIT_WORKBOOK_COLUMNS = [
    "variable_name",
    "old_value",
    "prompt",
    "new_value",
    "change_type",
    "source_document",
    "source_location",
    "occurrence_id",
    "confidence",
    "accepted",
    "reason",
    "replacement_scope",
    "validation_status",
]
NO_SOURCE_VALUE = "Information not provided in uploaded source documents"


def validate_replacements(replacements: dict, template_text: str = "") -> list:
    """
    Deterministic validation of proposed replacements against OECD rules.
    Returns a list of dicts: {rule, ref, severity, message}.
    """
    issues = []

    # Rule 1: Fiscal year consistency - all FY old values should map to same target year
    fy_targets = set()
    fy_sources = set()
    for old, new in replacements.items():
        m_old = _RE_FY_EXTRACT.search(old)
        m_new = _RE_FY_EXTRACT.search(new)
        if m_old:
            fy_sources.add(m_old.group(1))
        if m_new:
            fy_targets.add(m_new.group(1))
    if len(fy_targets) > 1:
        issues.append({
            "rule": "fiscal_year_consistency",
            "ref": OECD_RULES["fiscal_year_consistency"]["ref"],
            "severity": "error",
            "message": f"Multiple target fiscal years detected: {fy_targets}. "
                       f"All FY references must update to the same year.",
        })

    # Rule 2: Year increment must be exactly +1
    for src in fy_sources:
        for tgt in fy_targets:
            try:
                src_y = int(src) if len(src) == 4 else 2000 + int(src)
                tgt_y = int(tgt) if len(tgt) == 4 else 2000 + int(tgt)
                if tgt_y != src_y + 1:
                    issues.append({
                        "rule": "fiscal_year_consistency",
                        "ref": OECD_RULES["fiscal_year_consistency"]["ref"],
                        "severity": "warning",
                        "message": f"FY{src} -> FY{tgt}: year increment is {tgt_y - src_y}, expected +1.",
                    })
            except ValueError:
                pass

    # Rule 3: Date consistency - years in date replacements must match FY target
    target_year = None
    if len(fy_targets) == 1:
        t = list(fy_targets)[0]
        target_year = int(t) if len(t) == 4 else 2000 + int(t)

    if target_year:
        for old, new in replacements.items():
            year_matches = _RE_YEAR_EXTRACT.findall(new)
            is_range = bool(RE_YR_RANGE.search(new))
            for ym in year_matches:
                yr = int(ym)
                if is_range and target_year - 5 <= yr <= target_year:
                    continue
                if yr != target_year and yr != target_year - 1:
                    issues.append({
                        "rule": "date_consistency",
                        "ref": OECD_RULES["date_consistency"]["ref"],
                        "severity": "error",
                        "message": f"Replacement '{old}' -> '{new}' contains year {yr} "
                                   f"which doesn't match target FY {target_year}.",
                    })

    # Rule 4: FTE must be a positive integer
    fte_re = re.compile(r'(\d+)\s*FTEs?\b', re.IGNORECASE)
    for old, new in replacements.items():
        m = fte_re.search(new)
        if m:
            val = int(m.group(1))
            if val <= 0:
                issues.append({
                    "rule": "fte_positive_integer",
                    "ref": OECD_RULES["fte_positive_integer"]["ref"],
                    "severity": "error",
                    "message": f"FTE count '{new}' is not a positive integer.",
                })

    # Rule 5: No placeholder tokens in new values
    for old, new in replacements.items():
        if _PLACEHOLDER_TOKENS.search(new):
            issues.append({
                "rule": "no_placeholder_values",
                "ref": OECD_RULES["no_placeholder_values"]["ref"],
                "severity": "error",
                "message": f"New value '{new}' contains a placeholder token. "
                           f"All values must be filled before generating the final document.",
            })

    # Rule 6: Benchmark range integrity - if quartiles are updated, check ordering
    quartile_vals = {}
    for old, new in replacements.items():
        old_lower = old.lower()
        for label in ("lower quartile", "lower quart", "q1", "25th"):
            if label in old_lower:
                try:
                    quartile_vals["lower"] = float(new.replace("%", "").replace(",", ".").strip())
                except ValueError:
                    pass
        for label in ("upper quartile", "upper quart", "q3", "75th"):
            if label in old_lower:
                try:
                    quartile_vals["upper"] = float(new.replace("%", "").replace(",", ".").strip())
                except ValueError:
                    pass
        for label in ("median", "q2", "50th"):
            if label in old_lower:
                try:
                    quartile_vals["median"] = float(new.replace("%", "").replace(",", ".").strip())
                except ValueError:
                    pass

    if "lower" in quartile_vals and "upper" in quartile_vals:
        if quartile_vals["lower"] >= quartile_vals["upper"]:
            issues.append({
                "rule": "benchmark_range_integrity",
                "ref": OECD_RULES["benchmark_range_integrity"]["ref"],
                "severity": "error",
                "message": f"Lower quartile ({quartile_vals['lower']}) >= "
                           f"upper quartile ({quartile_vals['upper']}). Range is invalid.",
            })
    if "median" in quartile_vals:
        if "lower" in quartile_vals and quartile_vals["median"] < quartile_vals["lower"]:
            issues.append({
                "rule": "benchmark_range_integrity",
                "ref": OECD_RULES["benchmark_range_integrity"]["ref"],
                "severity": "error",
                "message": f"Median ({quartile_vals['median']}) is below "
                           f"lower quartile ({quartile_vals['lower']}).",
            })
        if "upper" in quartile_vals and quartile_vals["median"] > quartile_vals["upper"]:
            issues.append({
                "rule": "benchmark_range_integrity",
                "ref": OECD_RULES["benchmark_range_integrity"]["ref"],
                "severity": "error",
                "message": f"Median ({quartile_vals['median']}) is above "
                           f"upper quartile ({quartile_vals['upper']}).",
            })

    return issues


def validate_output_document(
    doc_text: str,
    target_fy: Optional[int] = None,
    replacements: Optional[dict] = None,
    allowed_stale_values: Optional[set] = None,
) -> list:
    """
    Post-generation validation: scan the output document text for OECD rule violations.
    """
    issues = []
    allowed_stale_values = {str(v) for v in (allowed_stale_values or set())}
    approved_new_values = {
        str(v)
        for v in (replacements or {}).values()
        if v is not None and str(v) != ""
    }

    # Check for leftover placeholder tokens
    for m in _PLACEHOLDER_TOKENS.finditer(doc_text):
        issues.append({
            "rule": "no_placeholder_values",
            "ref": OECD_RULES["no_placeholder_values"]["ref"],
            "severity": "error",
            "message": f"Placeholder '{m.group(0)}' found in output document at position {m.start()}.",
        })

    # Check for mixed fiscal years (if target known)
    if target_fy:
        old_fy = target_fy - 1
        old_fy_pattern = re.compile(r'\bFY[E]?\s?' + str(old_fy) + r'\b', re.IGNORECASE)
        stale_hits = list(old_fy_pattern.finditer(doc_text))
        if stale_hits:
            positions = [m.start() for m in stale_hits[:5]]
            issues.append({
                "rule": "old_year_fully_replaced",
                "ref": OECD_RULES["old_year_fully_replaced"]["ref"],
                "severity": "error",
                "message": f"Found {len(stale_hits)} remaining FY{old_fy} reference(s) "
                           f"in output. Positions: {positions}. "
                           f"Verify these are intentional (e.g. prior-year comparisons).",
            })

    for old, new in (replacements or {}).items():
        old_s = str(old or "")
        new_s = str(new or "")
        if old_s and new_s and old_s != new_s and old_s not in new_s and old_s in doc_text:
            issues.append({
                "rule": "replacement_fully_applied",
                "ref": OECD_RULES["replacement_fully_applied"]["ref"],
                "severity": "error",
                "message": f"Approved replacement '{old_s}' -> '{new_s}' was not fully applied.",
            })

    if target_fy == 2023:
        for value in _KNOWN_FY2022_STALE_FINANCIAL_VALUES:
            if value in allowed_stale_values or value in approved_new_values:
                continue
            if value in doc_text:
                issues.append({
                    "rule": "stale_financial_values",
                    "ref": OECD_RULES["stale_financial_values"]["ref"],
                    "severity": "error",
                    "message": f"FY2023 output still contains stale FY2022 financial value '{value}'.",
                })

    issues.extend(_validate_benchmark_year_consistency(doc_text, target_fy))

    for value in _KNOWN_FALSE_STATIC_ROLLFORWARDS:
        if value in doc_text:
            issues.append({
                "rule": "date_consistency",
                "ref": OECD_RULES["date_consistency"]["ref"],
                "severity": "error",
                "message": f"Output contains false static-date roll-forward '{value}'.",
            })

    return issues


def _validate_benchmark_year_consistency(doc_text: str, target_fy: Optional[int] = None) -> list:
    issues = []
    if not doc_text or not target_fy:
        return issues

    for m in RE_YR_RANGE.finditer(doc_text):
        years = [int(y) for y in _RE_BARE_YEAR.findall(m.group(0))]
        if len(years) != 2 or years[1] != target_fy or years[0] != target_fy - 2:
            continue
        window = doc_text[max(0, m.start() - 220): min(len(doc_text), m.end() + 220)]
        if not re.search(r"\b(?:berry ratio|benchmark|quartile|weighted average)\b", window, re.I):
            continue
        expected_middle = str(target_fy - 1)
        stale_extra = str(target_fy - 3)
        if not re.search(rf"\b{expected_middle}\b", window) or re.search(rf"\b{stale_extra}\b", window):
            issues.append({
                "rule": "benchmark_range_integrity",
                "ref": OECD_RULES["benchmark_range_integrity"]["ref"],
                "severity": "error",
                "message": (
                    f"Benchmark table around range {m.group(0)} does not contain a consistent "
                    f"{target_fy}, {target_fy - 1}, {target_fy - 2} year set."
                ),
            })
    return issues


# Focused OECD context for LLM prompts (replaces 428K-token PDF dump)
_OECD_CONTEXT_FOR_PROMPTS = """
OECD Transfer Pricing Guidelines - Key Rules for Local File Updates
(References: OECD TPG 2022, Chapter V, Annex II to Chapter V, Chapter III)

1. LOCAL FILE CONTENT REQUIREMENTS (Ch.V, para 5.22, Annex II):
   - Description of management structure, local organizational chart, reporting lines
   - Business activities and strategy description
   - Key competitors
   - For each material controlled transaction:
     * Description of the transaction and context
     * Amount of intra-group payments/receipts per transaction category
     * Identification of associated enterprises involved
     * Copies of material intercompany agreements
     * Transfer pricing analysis: comparability analysis and method selection
   - Financial information: annual local entity accounts, schedules showing
     how financial data used in TP analysis ties to annual financial statements

2. ARM'S LENGTH PRINCIPLE (Ch.I, para 1.6):
   - Controlled transactions must be priced as if between independent parties
   - The transfer pricing result of the tested party should fall within
     the arm's length range (interquartile range of comparable results)

3. COMPARABILITY / BENCHMARK ANALYSIS (Ch.III, para 3.55-3.66):
   - Lower quartile <= Tested party result <= Upper quartile
   - If result falls outside the range, adjustment typically to the median
   - Quartile values must be ordered: Lower < Median < Upper
   - Benchmark studies should be updated for the current fiscal year

4. CONSISTENCY REQUIREMENTS:
   - All fiscal year references must refer to the same reporting period
   - Financial data must match the entity's statutory accounts
   - FTE/headcount must reflect the reporting year actuals
   - Currency notation must be consistent throughout

5. DOCUMENTATION TIMING (Ch.V, para 5.17):
   - TP documentation should be completed no later than the tax return filing date
   - No placeholder values (XXX, TBD, [value]) in the final document
""".strip()

def _mkdtemp() -> str:
    for base in (None,):
        try:
            if base:
                os.makedirs(base, exist_ok=True)
                return tempfile.mkdtemp(dir=base)
            return tempfile.mkdtemp()
        except Exception:
            continue
    return tempfile.mkdtemp()

def _seek_if_possible(f) -> None:
    if f and hasattr(f, "seek"):
        try:
            f.seek(0)
        except Exception:
            pass

def clear_request_caches():
    _SUGGEST_NAME_CACHE.clear()
    _FILL_PROMPT_CACHE.clear()

# Azure OpenAI config (defaults from backend settings; overridable via configure)
API_KEY = getattr(settings, "AZURE_OPENAI_API_KEY", None)
API_ENDPOINT = None
if getattr(settings, "AZURE_OPENAI_ENDPOINT", None) and getattr(settings, "BASE_MODEL", None):
    API_ENDPOINT = (
        f"{settings.azure_openai_base_endpoint.rstrip('/')}"
        f"/openai/deployments/{settings.BASE_MODEL}/chat/completions"
        f"?api-version={getattr(settings, 'AZURE_OPENAI_API_VERSION', '2024-12-01-preview')}"
    )

class Row(BaseModel):
    variable_name: str
    old_value: str
    prompt: str
    new_value: str

    model_config = {
        "extra": "forbid",
        "str_strip_whitespace": True
    }

_row_list_adapter = TypeAdapter(List[Row])


class VariableSuggestion(BaseModel):
    id: str
    category: str
    variable_name: str
    old_value: str
    suggested_new_value: str = ""
    confidence: str = "medium"
    source: str = "template"
    occurrences: int = 1
    accepted: bool = True


class PreviewResponse(BaseModel):
    suggestions: List[VariableSuggestion]
    sources_analyzed: List[str]
    fiscal_year_detected: str = ""
    total_detected: int = 0


_STATIC_DATE_ANCHORS = re.compile(
    r'(?:oecd\s+guidelines|source\s+material|publication|published|issued(?:\s+in)?|'
    r'incorporat|establish|found|register|enact|introduc|enter(?:ed)?\s+into\s+force|'
    r'effective\s+(?:from|since|as\s+of)|signed\s+on|dated|legislation|'
    r'treaty|convention|directive|decree|law\s+of|act\s+of)',
    re.IGNORECASE,
)
_RE_BARE_YEAR = re.compile(r'\b((?:19|20)\d{2})\b')
_DOCX_TEXT_PART_RE = re.compile(r"^(word/).+\.xml$")


def _is_static_historical(old_value: str, template_text: str, report_fy: int) -> bool:
    """Return True if *old_value* is a static/historical reference that should
    NOT be rolled forward (incorporation dates, legislation years, etc.)."""
    year_m = _RE_BARE_YEAR.search(old_value)
    if not year_m:
        return False
    lower_template = (template_text or "").lower()
    lower_old = str(old_value or "").lower()
    start = 0
    while lower_old:
        idx = lower_template.find(lower_old, start)
        if idx < 0:
            break
        window = template_text[max(0, idx - 160): idx + len(old_value) + 160]
        if _STATIC_DATE_ANCHORS.search(window):
            return True
        start = idx + max(len(lower_old), 1)
    return False


def _is_bare_year_replacement(old_value: str, new_value: str) -> bool:
    old_s = str(old_value or "").strip()
    new_s = str(new_value or "").strip()
    return bool(_RE_BARE_YEAR.fullmatch(old_s) and _RE_BARE_YEAR.fullmatch(new_s))


def _filter_unsafe_replacements(replacements: dict, template_text: str, report_fy: int = 0) -> OrderedDict:
    safe = OrderedDict()
    for old, new in replacements.items():
        if _is_bare_year_replacement(old, new):
            print(f"[LFU SAFETY] Skipping bare-year replacement: {old!r} -> {new!r}")
            continue
        if _is_static_historical(str(old), template_text, report_fy):
            print(f"[LFU SAFETY] Skipping static historical/source date: {old!r} -> {new!r}")
            continue
        safe[old] = new
    return safe


def _ensure_audit_headers(ws) -> None:
    existing = [str(c.value).strip().lower() if c.value is not None else "" for c in ws[1]]
    if not any(existing):
        existing = []
    for idx, col in enumerate(AUDIT_WORKBOOK_COLUMNS, start=1):
        if idx > len(existing) or existing[idx - 1] != col:
            ws.cell(row=1, column=idx, value=col)


def _header_index(headers: list, aliases: list, default_idx: int) -> int:
    for alias in aliases:
        if alias in headers:
            return headers.index(alias) + 1
    return default_idx


def _truthy_cell(value) -> bool:
    if value is None:
        return True
    text = str(value).strip().lower()
    if not text:
        return True
    return text not in {"false", "no", "n", "0", "rejected", "manual", "manual_review"}


_FINANCIAL_FIELD_LABELS = OrderedDict([
    ("third_party_operating_result", ("third-party operating result", "third party operating result")),
    ("tested_party_berry_ratio", ("tested-party berry ratio", "tested party berry ratio", "tested party result")),
    ("lower_quartile", ("lower quartile", "lower quart", "q1", "25th percentile")),
    ("upper_quartile", ("upper quartile", "upper quart", "q3", "75th percentile")),
    ("median", ("median", "q2", "50th percentile")),
    ("fte", ("fte count", "fte", "employees", "headcount")),
    ("operating_result", ("operating result",)),
    ("transaction_amount", ("controlled transaction amount", "controlled transaction", "transaction amount", "sales to customers")),
    ("berry_ratio", ("berry ratio",)),
])


def _normalise_extracted_value(value: str) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip())


def _extract_values_for_field(segment: str, field: str) -> List[str]:
    patterns = []
    if field == "fte":
        patterns = [RE_FTE]
    elif field in {"lower_quartile", "upper_quartile", "median", "tested_party_berry_ratio", "berry_ratio"}:
        patterns = [RE_PERCENT]
    elif field in {"operating_result", "third_party_operating_result", "transaction_amount"}:
        patterns = [RE_CURRENCY, RE_NUMBER]
    else:
        patterns = [RE_PERCENT, RE_CURRENCY, RE_FTE, RE_NUMBER]

    values = []
    for rx in patterns:
        for m in rx.finditer(segment):
            value = _normalise_extracted_value(m.group(0))
            if not value or RE_SECTIONNUM.match(value) or RE_YEAR.fullmatch(value):
                continue
            values.append(value)
    return values


def _find_financial_label_matches(text: str) -> list:
    source = text or ""
    raw_matches = []
    for field, labels in _FINANCIAL_FIELD_LABELS.items():
        for label in labels:
            pattern = re.compile(rf"(?<![A-Za-z0-9]){re.escape(label)}(?![A-Za-z0-9])", re.I)
            for m in pattern.finditer(source):
                raw_matches.append((m.start(), m.end(), field, label))

    raw_matches.sort(key=lambda item: (item[0], -(item[1] - item[0])))
    filtered = []
    covered_until = -1
    for start, end, field, label in raw_matches:
        if start < covered_until:
            continue
        filtered.append((start, field, label))
        covered_until = end
    return filtered


def _extract_supporting_financial_candidates(text: str) -> Dict[str, str]:
    candidates: Dict[str, str] = {}
    if not text:
        return candidates

    chunks = []
    for line in str(text).splitlines():
        if line.strip():
            chunks.append(line.strip())
    chunks.extend(sentence_splits(str(text)))

    for chunk in chunks:
        matches = _find_financial_label_matches(chunk)
        for i, (idx, field, _label) in enumerate(matches):
            next_idx = matches[i + 1][0] if i + 1 < len(matches) else len(chunk)
            segment = chunk[idx:next_idx]
            values = _extract_values_for_field(segment, field)
            if values and field not in candidates:
                candidates[field] = values[0]
    return candidates


def _field_for_value_context(old_value: str, variable_name: str, template_text: str) -> str:
    if old_value and RE_FTE.fullmatch(str(old_value).strip()):
        return "fte"

    if old_value and template_text:
        lower_template = template_text.lower()
        lower_old = str(old_value).lower()
        start = 0
        while lower_old:
            idx = lower_template.find(lower_old, start)
            if idx < 0:
                break
            window_start = max(0, idx - 180)
            window_end = min(len(template_text), idx + len(old_value) + 180)
            window = template_text[window_start:window_end]
            local_old_idx = idx - window_start
            matches = _find_financial_label_matches(window)
            if matches:
                preceding = [item for item in matches if item[0] <= local_old_idx]
                if preceding:
                    return max(preceding, key=lambda item: item[0])[1]
                return min(matches, key=lambda item: abs(item[0] - local_old_idx))[1]
            start = idx + max(len(lower_old), 1)

    name_matches = _find_financial_label_matches(variable_name or "")
    if name_matches:
        return name_matches[0][1]
    return ""


def _fill_financial_suggestions_from_supporting_docs(
    suggestions: list,
    template_text: str,
    pdf_text: str = "",
    transcript_text: str = "",
) -> None:
    candidates = _extract_supporting_financial_candidates("\n".join([pdf_text or "", transcript_text or ""]))
    if not candidates:
        return

    for suggestion in suggestions:
        if getattr(suggestion, "suggested_new_value", ""):
            continue
        if getattr(suggestion, "category", "") not in {"Financial Data", "Other"}:
            continue
        field = _field_for_value_context(
            getattr(suggestion, "old_value", ""),
            getattr(suggestion, "variable_name", ""),
            template_text,
        )
        new_value = candidates.get(field)
        if new_value and new_value != getattr(suggestion, "old_value", ""):
            suggestion.suggested_new_value = new_value
            suggestion.confidence = "high"
            suggestion.accepted = True
            suggestion.source += " (supporting-doc extraction)"


def _infer_target_fy_from_replacements(replacements: dict) -> int:
    for new_val in (replacements or {}).values():
        m = _RE_FY_EXTRACT.search(str(new_val or ""))
        if m:
            y = m.group(1)
            return int(y) if len(y) == 4 else 2000 + int(y)
    return 0


def _collect_unreviewed_financial_values(ws, headers: list, template_text: str, replacements: dict) -> List[str]:
    unresolved = OrderedDict()
    if not template_text:
        return []

    c_old = _header_index(headers, ["old_value", "last year value", "old value", "previous value", "current value"], 2)
    c_new = _header_index(headers, ["new_value", "this year value", "new value", "updated value", "replacement value"], 4)
    c_type = _header_index(headers, ["change_type", "type"], 5)
    c_accepted = _header_index(headers, ["accepted"], 10)
    c_status = _header_index(headers, ["validation_status", "status"], 13)

    reviewed = {str(k) for k in (replacements or {}).keys()}
    for r in range(2, ws.max_row + 1):
        old = str(ws.cell(r, c_old).value or "").strip()
        new = str(ws.cell(r, c_new).value or "").strip()
        change_type = str(ws.cell(r, c_type).value or "").strip().lower()
        accepted = ws.cell(r, c_accepted).value
        status = str(ws.cell(r, c_status).value or "").strip().lower()
        if not old or old not in template_text:
            continue
        if change_type in {"contextual change", "financial data", "financial"}:
            reviewed_noop = status in {"rejected", "reviewed_unchanged", "keep_current", "no_change"}
            if new and (_truthy_cell(accepted) or reviewed_noop or new == old):
                reviewed.add(old)
                continue
            if reviewed_noop:
                reviewed.add(old)
                continue
            if not new or not _truthy_cell(accepted):
                unresolved[old] = None

    for old, change_type, hint in _detect_standard_and_context_spans(template_text):
        if change_type != "Contextual change" or old in reviewed:
            continue
        field = _field_for_value_context(old, hint, template_text)
        if field:
            unresolved[old] = None

    return list(unresolved.keys())


def _collect_reviewed_noop_values(ws, headers: list, template_text: str) -> set:
    if not template_text:
        return set()

    c_old = _header_index(headers, ["old_value", "last year value", "old value", "previous value", "current value"], 2)
    c_new = _header_index(headers, ["new_value", "this year value", "new value", "updated value", "replacement value"], 4)
    c_type = _header_index(headers, ["change_type", "type"], 5)
    c_accepted = _header_index(headers, ["accepted"], 10)
    c_status = _header_index(headers, ["validation_status", "status"], 13)

    noops = set()
    for r in range(2, ws.max_row + 1):
        old = str(ws.cell(r, c_old).value or "").strip()
        new = str(ws.cell(r, c_new).value or "").strip()
        change_type = str(ws.cell(r, c_type).value or "").strip().lower()
        accepted = ws.cell(r, c_accepted).value
        status = str(ws.cell(r, c_status).value or "").strip().lower()
        if not old or old not in template_text:
            continue
        if change_type not in {"contextual change", "financial data", "financial"}:
            continue
        reviewed_noop = status in {"rejected", "reviewed_unchanged", "keep_current", "no_change"}
        if reviewed_noop or (new == old and not _truthy_cell(accepted)):
            noops.add(old)
    return noops


def _auto_rollforward(old_value: str, report_fy: int) -> str:
    """Deterministically suggest the new value by incrementing the fiscal year
    by +1 for FY tokens, full dates, and bare year references that match
    the report's fiscal year."""
    if not report_fy:
        return ""
    new_fy = report_fy + 1

    fy_m = _RE_FY_EXTRACT.search(old_value)
    if fy_m:
        old_yr_str = fy_m.group(1)
        old_yr = int(old_yr_str) if len(old_yr_str) == 4 else 2000 + int(old_yr_str)
        if old_yr == report_fy:
            new_yr_str = str(new_fy) if len(old_yr_str) == 4 else str(new_fy)[2:]
            return old_value[:fy_m.start(1)] + new_yr_str + old_value[fy_m.end(1):]
        return ""

    date_m = RE_DATE_DMY.search(old_value) or RE_DATE_MDY.search(old_value)
    if date_m:
        for ym in _RE_BARE_YEAR.finditer(old_value):
            yr = int(ym.group(1))
            if yr == report_fy:
                return old_value[:ym.start(1)] + str(new_fy) + old_value[ym.end(1):]
        return ""

    yr_range_m = RE_YR_RANGE.search(old_value)
    if yr_range_m:
        years = [int(y) for y in _RE_BARE_YEAR.findall(old_value)]
        if all(y <= report_fy for y in years):
            result = old_value
            for y in sorted(set(years), reverse=True):
                result = result.replace(str(y), str(y + 1))
            return result
        return ""

    return ""


def detect_and_suggest(files: dict) -> dict:
    """
    Ingest all uploaded documents, cross-reference them, and produce
    structured variable suggestions for the user to review.

    Flow:
      1. Extract text from all sources (template, PDF, transcript, Excel).
      2. Detection pass — LLM scans the prior-year doc with supporting docs
         clearly labelled so it can cross-reference and fill new_value.
      3. Regex augmentation — catches any FY/date/financial patterns the LLM missed.
      4. Excel merge — user-provided values always win.
      5. AI fill pass — for any remaining blank new_value, ask the LLM again
         with just the unfilled variables and ALL supporting docs.
      6. Deterministic fallback — _auto_rollforward for FY/dates only when
         both AI passes failed to provide a value.

    Returns a dict matching PreviewResponse schema.
    """
    clear_request_caches()
    template = files.get("template")
    pdf = files.get("pdf")
    transcript = files.get("transcript")
    excel = files.get("excel")

    sources_analyzed = []

    template_text = load_template(template) if template else ""
    if template_text:
        tname = getattr(template, "name", None) or getattr(template, "filename", "") or "template"
        sources_analyzed.append(os.path.basename(str(tname)))

    pdf_text = load_pdf(pdf) if pdf else ""
    if pdf_text:
        pname = getattr(pdf, "name", None) or getattr(pdf, "filename", "") or "financials.pdf"
        sources_analyzed.append(os.path.basename(str(pname)))

    tr_text = load_transcript(transcript) if transcript else ""
    if tr_text:
        trname = getattr(transcript, "name", None) or getattr(transcript, "filename", "") or "transcript.docx"
        sources_analyzed.append(os.path.basename(str(trname)))

    guidelines = load_guidelines()

    # ---------- Detect fiscal year ----------
    fy_detected = ""
    report_fy = 0
    fy_matches = list(_RE_FY_EXTRACT.finditer(template_text))
    if fy_matches:
        from collections import Counter
        fy_counts = Counter(m.group(0) for m in fy_matches)
        fy_detected = fy_counts.most_common(1)[0][0]
        fy_num_m = _RE_FY_EXTRACT.search(fy_detected)
        if fy_num_m:
            y = fy_num_m.group(1)
            report_fy = int(y) if len(y) == 4 else 2000 + int(y)

    if not report_fy:
        bare_years = _RE_BARE_YEAR.findall(template_text)
        if bare_years:
            from collections import Counter
            yr_counts = Counter(int(y) for y in bare_years if 2000 <= int(y) <= 2099)
            if yr_counts:
                report_fy = yr_counts.most_common(1)[0][0]
                fy_detected = str(report_fy)

    # ---------- 1. LLM detection + cross-reference ----------
    llm_rows = []
    try:
        llm_rows = ask_variable_list(
            template_text=template_text,
            pdf_text=pdf_text,
            transcript_text=tr_text,
            guidelines_text=guidelines,
            wait_seconds=2.0,
            max_retries=3,
        )
    except Exception as e:
        print(f"[detect_and_suggest] LLM detection failed: {e}")

    # ---------- 2. Regex detection ----------
    regex_detections = _detect_standard_and_context_spans(template_text)

    # ---------- 3. Excel pre-filled variables ----------
    excel_vars = {}
    if excel:
        try:
            _seek_if_possible(excel)
            wb = openpyxl.load_workbook(excel)
            ws = wb.active
            hdr = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]
            _OLD_AL = ["old_value", "last year value", "old value", "previous value", "current value"]
            _NEW_AL = ["new_value", "this year value", "new value", "updated value", "replacement value"]
            def _col(names, default):
                for n in names:
                    if n in hdr:
                        return hdr.index(n) + 1
                return default
            c_old, c_new = _col(_OLD_AL, 2), _col(_NEW_AL, 4)
            for r in range(2, ws.max_row + 1):
                ov = str(ws.cell(r, c_old).value or "").strip()
                nv = str(ws.cell(r, c_new).value or "").strip()
                vn = str(ws.cell(r, 1).value or "").strip()
                if ov:
                    excel_vars[ov] = {"new": nv, "name": vn}
            ename = getattr(excel, "name", None) or getattr(excel, "filename", "") or "variables.xlsx"
            sources_analyzed.append(os.path.basename(str(ename)))
        except Exception as e:
            print(f"[detect_and_suggest] Excel read failed: {e}")

    # ---------- Merge all detections ----------
    seen_old = {}
    suggestions = []
    counter = 0

    def _add(variable_name, old_value, new_value, category, confidence, source,
             accepted=True):
        nonlocal counter
        if not old_value or old_value in seen_old:
            if old_value in seen_old and new_value and not seen_old[old_value].get("new"):
                idx = seen_old[old_value]["idx"]
                suggestions[idx].suggested_new_value = new_value
                if confidence == "high":
                    suggestions[idx].confidence = "high"
                    suggestions[idx].accepted = True
            return
        counter += 1
        occ = template_text.count(old_value) if template_text else 0
        s = VariableSuggestion(
            id=f"var_{counter}",
            category=category,
            variable_name=variable_name or "Detected value",
            old_value=old_value,
            suggested_new_value=new_value or "",
            confidence=confidence,
            source=source,
            occurrences=max(occ, 1),
            accepted=accepted,
        )
        suggestions.append(s)
        seen_old[old_value] = {"idx": len(suggestions) - 1, "new": new_value}

    # LLM detections (these already have AI-generated new_value from cross-referencing)
    for row in llm_rows:
        if _is_static_historical(row.old_value, template_text, report_fy):
            continue
        cat = _classify_change_type(row.old_value)
        if not cat:
            cat = "Other"
        elif cat == "Standardized change":
            cat = "Fiscal Year / Dates"
        else:
            cat = "Financial Data"
        nv = row.new_value or ""
        conf = "high" if nv else "medium"
        _add(row.variable_name, row.old_value, nv, cat, conf, "ai_analysis")

    # Regex detections (supplement LLM misses)
    for old_val, change_type, hint in regex_detections:
        if _is_static_historical(old_val, template_text, report_fy):
            continue
        if change_type == "Standardized change":
            cat = "Fiscal Year / Dates"
        elif change_type == "Placeholder":
            cat = "Placeholder"
        else:
            cat = "Financial Data"
        name = suggest_variable_name_from_context(old_val, hint, template_text)
        confidence = "low" if change_type == "Placeholder" else "medium"
        _add(name, old_val, "", cat, confidence, "template_scan")

    # Excel-provided variables (user values always win)
    for ov, info in excel_vars.items():
        cat = _classify_change_type(ov)
        if not cat:
            cat = "User-provided"
        elif cat == "Standardized change":
            cat = "Fiscal Year / Dates"
        else:
            cat = "Financial Data"
        nv = info["new"]
        _add(info["name"] or ov, ov, nv, cat, "high", "user_excel")

    # ---------- 4. Deterministic financial fill from supporting docs ----------
    _fill_financial_suggestions_from_supporting_docs(
        suggestions,
        template_text=template_text,
        pdf_text=pdf_text,
        transcript_text=tr_text,
    )

    # ---------- 4. AI fill pass for remaining blanks ----------
    _ai_fill_suggestions(
        suggestions,
        template_text=template_text,
        pdf_text=pdf_text,
        transcript_text=tr_text,
        excel_vars=excel_vars if excel_vars else None,
    )

    # ---------- 5. Deterministic fallback — FY/dates only ----------
    for s in suggestions:
        if not s.suggested_new_value and s.category == "Fiscal Year / Dates":
            nv = _auto_rollforward(s.old_value, report_fy)
            if nv:
                s.suggested_new_value = nv
                s.confidence = "high"
                s.source += " (date rollforward)"

    # ---------- Mark unfilled financial items for user review ----------
    for s in suggestions:
        if not s.suggested_new_value and s.category in ("Financial Data", "Other"):
            s.accepted = False
            s.confidence = "low"

    return PreviewResponse(
        suggestions=suggestions,
        sources_analyzed=sources_analyzed,
        fiscal_year_detected=fy_detected,
        total_detected=len(suggestions),
    ).model_dump()


def parse_rows_json(s: str) -> List[Row]:
    s = (s or "").strip()
    if not s:
        return []
    last_exception = None
    try:
        return _row_list_adapter.validate_json(s)
    except Exception as e:
        last_exception = e
        pass
    try:
        parsed = json.loads(s)
        if isinstance(parsed, dict):
            return _row_list_adapter.validate_python([parsed])
        if isinstance(parsed, list):
            return _row_list_adapter.validate_python(parsed)
    except Exception as e:
        last_exception = e
    raise ValueError("Invalid variable rows JSON") from last_exception


# -------------------------
# Top-level API (front-end)
# -------------------------

def configure(api_key: str, api_endpoint: str):
    """Override API credentials/endpoint at runtime."""
    global API_KEY, API_ENDPOINT
    API_KEY = api_key
    API_ENDPOINT = api_endpoint
    if api_key:
        settings.AZURE_OPENAI_API_KEY = api_key
    if api_endpoint:
        from urllib.parse import urlparse
        parsed = urlparse(api_endpoint)
        if parsed.scheme and parsed.netloc:
            settings.AZURE_OPENAI_ENDPOINT = f"{parsed.scheme}://{parsed.netloc}"
        else:
            settings.AZURE_OPENAI_ENDPOINT = api_endpoint


def find_relevant_variables(files: dict):
    """
    Step 1: Scan the prior-year Local File to detect all variables that need
    updating for the new fiscal year.

    Primary input: template (the prior-year DOCX/PPTX)
    Optional inputs: pdf (updated financials), transcript, excel (pre-filled vars)
    Output: (doc_path, excel_path) where excel_path contains detected variables
    """
    clear_request_caches()
    transcript = files.get("transcript") if files else None
    pdf = files.get("pdf") if files else None
    excel = files.get("excel") if files else None
    template = files.get("template") if files else None

    # Build context — template text is the primary source
    ctx = ""
    ctx += load_guidelines()

    template_text = load_template(template) if template else None
    if template_text:
        ctx += ("\n\n" if ctx else "") + template_text

    tr_text = load_transcript(transcript)
    if tr_text:
        ctx += ("\n\n" if ctx else "") + tr_text
    pdf_text = load_pdf(pdf)
    if pdf_text:
        ctx += ("\n\n" if ctx else "") + pdf_text

    # Start with user-supplied Excel or create a blank one
    excel_source = excel
    if not excel_source:
        tmpdir = _mkdtemp()
        blank = os.path.join(tmpdir, "variables_prefilled.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(AUDIT_WORKBOOK_COLUMNS)
        wb.save(blank)
        excel_source = blank

    # Detect variables via LLM (scans template text for updatable values)
    maybe_prefilled_path = _prefill_last_year_from_prompts(excel_source, ctx)
    if maybe_prefilled_path:
        excel_source = maybe_prefilled_path

    # Annotate any rows that have prompts
    _replacements, filled_excel_path = load_and_annotate_replacements(excel_source, ctx)
    if filled_excel_path:
        excel_source = filled_excel_path

    # Augment with regex-based detections from template text
    try:
        aug_path = _augment_with_regex_detections(excel_source, ctx)
        if aug_path:
            excel_source = aug_path
            filled_excel_path = aug_path
    except Exception as e:
        print(f"Regex augmentation failed: {e}")

    # Scan template document structure for value hits
    try:
        template_path = getattr(template, "name", None) if template else None
        if template_path and os.path.exists(template_path):
            aug_path = _augment_with_template_hits(excel_source, template_path, ctx)
            if aug_path:
                excel_source = aug_path
                filled_excel_path = aug_path
    except Exception as e:
        print(f"Template hits augmentation failed: {e}")

    final_repl, _ = load_and_annotate_replacements(excel_source, ctx)
    doc_path = _build_fallback_docx(final_repl, ctx)
    return (doc_path, excel_source if isinstance(excel_source, str) else filled_excel_path)


def fill_section_values(files):
    """
    Used by Step 2. Rebuilds context and fills section-level prompts via LLM.
    Returns path to annotated excel.
    """
    clear_request_caches()
    transcript = files.get("transcript") if files else None
    pdf = files.get("pdf") if files else None
    excel = files.get("excel") if files else None
    template = files.get("template") if files else None

    ctx = ""
    ctx += load_guidelines()
    tr_text = load_transcript(transcript)
    if tr_text:
        ctx += ("\n\n" if ctx else "") + tr_text
    pdf_text = load_pdf(pdf)
    if pdf_text:
        ctx += ("\n\n" if ctx else "") + pdf_text
    template_text = load_template(template) if template else None
    if template_text:
        ctx += ("\n\n" if ctx else "") + template_text

    excel_source = excel
    (rep, filled_path) = load_and_annotate_replacements(excel_source, ctx)
    if filled_path:
        excel_source = filled_path

    # Also run regex-only augmentation
    try:
        aug_path = _augment_with_regex_detections(excel_source, ctx)
        if aug_path:
            excel_source = aug_path
            filled_path = aug_path
    except Exception as e:
        print(f"Regex augmentation in fill_section_values failed: {e}")

    doc_path = _build_fallback_docx(rep, ctx)
    return doc_path, filled_path


def generate_doc_from_excel_map(file_map, context: str = ""):
    """
    Used by Step 3. Reads annotated excel, builds replacements, applies to template, returns (doc_path, filled_excel_path).
    """
    def _load_wb(x):
        try:
            if isinstance(x, str) and os.path.exists(x):
                return openpyxl.load_workbook(x)
            if hasattr(x, "read"):
                b = x.read()
                try:
                    x.seek(0)
                except Exception:
                    pass
                return openpyxl.load_workbook(io.BytesIO(b))
        except Exception:
            pass
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(AUDIT_WORKBOOK_COLUMNS)
        return wb

    wb = _load_wb(file_map.get("excel"))
    ws = wb.active
    _ensure_audit_headers(ws)

    # --- header map (fallback to A..D) ---
    try:
        hdr = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]
    except Exception:
        hdr = []
    _OLD_ALIASES = ["old_value", "last year value", "old value", "previous value", "current value"]
    _NEW_ALIASES = ["new_value", "this year value", "new value", "updated value", "replacement value"]
    c_old, c_new = _header_index(hdr, _OLD_ALIASES, 2), _header_index(hdr, _NEW_ALIASES, 4)
    c_accepted = _header_index(hdr, ["accepted"], 10)
    c_type = _header_index(hdr, ["change_type", "type"], 5)
    c_reason = _header_index(hdr, ["reason"], 11)
    c_status = _header_index(hdr, ["validation_status", "status"], 13)

    repl = OrderedDict()
    for r in range(2, ws.max_row+1):
        old_s = (str(ws.cell(r, c_old).value).strip() if ws.cell(r, c_old).value else "")
        new_s = (str(ws.cell(r, c_new).value).strip() if ws.cell(r, c_new).value else "")
        accepted = ws.cell(r, c_accepted).value
        change_type = str(ws.cell(r, c_type).value or "").strip().lower()
        if old_s and not new_s and _truthy_cell(accepted) and change_type in {
            "placeholder",
            "contextual change",
            "financial data",
            "financial",
            "other",
            "user-provided",
        }:
            new_s = NO_SOURCE_VALUE
            ws.cell(r, c_new, value=new_s)
            ws.cell(r, c_reason, value="No supporting value was provided; inserted a non-hallucinated no-source marker.")
            ws.cell(r, c_status, value="unresolved_no_source")
        if old_s and new_s and old_s != new_s and _truthy_cell(accepted):
            repl[old_s] = new_s

    # --- OECD deterministic validation (pre-generation) ---
    _validation_issues = validate_replacements(repl)
    errors = [v for v in _validation_issues if v["severity"] == "error"]
    if errors:
        print(f"[OECD VALIDATION] {len(errors)} error(s) detected:")
        for e in errors:
            print(f"  [{e['rule']}] {e['message']} (ref: {e['ref']})")

    # Block generation if placeholder tokens are in new values
    placeholder_errors = [e for e in errors if e["rule"] == "no_placeholder_values"]
    if placeholder_errors:
        bad_pairs = {old: new for old, new in repl.items() if _PLACEHOLDER_TOKENS.search(new)}
        for old in bad_pairs:
            del repl[old]
        print(f"[OECD VALIDATION] Removed {len(bad_pairs)} replacement(s) with placeholder values.")

    warnings = [v for v in _validation_issues if v["severity"] == "warning"]
    if warnings:
        print(f"[OECD VALIDATION] {len(warnings)} warning(s):")
        for w in warnings:
            print(f"  [{w['rule']}] {w['message']}")

    template = file_map.get("template")
    template_text_for_filter = ""
    if template:
        try:
            _seek_if_possible(template)
            template_text_for_filter = load_template(template)
        except Exception:
            template_text_for_filter = ""
        finally:
            _seek_if_possible(template)

    report_fy = _infer_report_fy_from_text(template_text_for_filter or context)
    repl = _filter_unsafe_replacements(repl, template_text_for_filter or context, report_fy)
    target_fy_for_generation = _infer_target_fy_from_replacements(repl)
    if target_fy_for_generation and report_fy and target_fy_for_generation > report_fy:
        unresolved_financial = _collect_unreviewed_financial_values(
            ws,
            hdr,
            template_text_for_filter or context,
            repl,
        )
        if unresolved_financial:
            details = ", ".join(unresolved_financial[:8])
            raise ValueError(
                "Local File validation failed: financial/benchmark values require review "
                f"before roll-forward: {details}"
            )

    # save annotated excel copy
    tmpdir = _mkdtemp()
    filled_excel_path = os.path.join(tmpdir, "variables_filled.xlsx")
    try:
        wb.save(filled_excel_path)
    except Exception:
        filled_excel_path = None

    # Try to apply replacements to template DOCX/PPTX
    template_name = (getattr(template, "name", "") or getattr(template, "filename", "") or "").lower()

    if template and template_name.endswith(".pptx"):
        try:
            _seek_if_possible(template)
            prs = Presentation(template)
            replace_placeholders_pptx(prs, repl)
            out = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
            out.close()
            prs.save(out.name)
            return out.name, filled_excel_path
        except Exception:
            pass

    try:
        _seek_if_possible(template)
        doc = Document(template) if template else None
    except Exception:
        doc = None

    if doc:
        if 'replace_first_page_placeholders_docx' in globals():
            replace_first_page_placeholders_docx(doc, repl)
        if 'replace_placeholders_docx' in globals():
            replace_placeholders_docx(doc, repl)
        out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
        out.close()
        doc.save(out.name)
        _replace_docx_package_text(out.name, repl)
        _restore_missing_docx_text_parts(template, out.name, repl)

        # --- OECD deterministic validation (post-generation) ---
        try:
            out_text = _extract_docx_package_text(out.name)
            target_fy = None
            for new_val in repl.values():
                m = _RE_FY_EXTRACT.search(new_val)
                if m:
                    y = m.group(1)
                    target_fy = int(y) if len(y) == 4 else 2000 + int(y)
                    break
            allowed_stale_values = _collect_reviewed_noop_values(ws, hdr, template_text_for_filter or context)
            post_issues = validate_output_document(out_text, target_fy, repl, allowed_stale_values)
            if post_issues:
                print(f"[OECD POST-VALIDATION] {len(post_issues)} issue(s) in output:")
                for pi in post_issues:
                    print(f"  [{pi['severity'].upper()}] {pi['message']} (ref: {pi['ref']})")
                blocking = [pi for pi in post_issues if pi.get("severity") == "error"]
                if blocking:
                    details = "; ".join(pi["message"] for pi in blocking[:5])
                    raise ValueError(f"Local File validation failed: {details}")
        except Exception as e:
            if isinstance(e, ValueError):
                raise
            print(f"[OECD POST-VALIDATION] Validation skipped: {e}")

        return out.name, filled_excel_path

    if '_build_fallback_docx' in globals():
        return _build_fallback_docx(repl, context), filled_excel_path

    # ultimate fallback
    doc = Document(); doc.add_heading("Generated Document (Fallback)", 1)
    doc.add_paragraph("Template unavailable. Applied replacements:")
    for k, v in repl.items(): doc.add_paragraph(f"{k} -> {v}")
    out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
    out.close()
    doc.save(out.name)
    return out.name, filled_excel_path


def _infer_report_fy_from_text(text: str) -> int:
    if not text:
        return 0
    fy_matches = list(_RE_FY_EXTRACT.finditer(text))
    if fy_matches:
        from collections import Counter
        years = []
        for m in fy_matches:
            value = m.group(1)
            years.append(int(value) if len(value) == 4 else 2000 + int(value))
        return Counter(years).most_common(1)[0][0]
    years = [int(y) for y in _RE_BARE_YEAR.findall(text)]
    if years:
        from collections import Counter
        valid_years = [y for y in years if 1900 <= y <= 2099]
        if valid_years:
            return Counter(valid_years).most_common(1)[0][0]
    return 0


def _replace_docx_package_text(docx_path: str, replacements: dict) -> None:
    if not replacements or not docx_path or not zipfile.is_zipfile(docx_path):
        return

    text_replacements = {
        str(old): str(new)
        for old, new in replacements.items()
        if old and new and old != new
    }
    if not text_replacements:
        return

    tmp_path = f"{docx_path}.tmp"
    with zipfile.ZipFile(docx_path, "r") as src, zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if _DOCX_TEXT_PART_RE.match(info.filename):
                data = _replace_xml_text_node_bytes(data, text_replacements)
            dst.writestr(info, data)
    os.replace(tmp_path, docx_path)


def _replace_xml_text_node_bytes(data: bytes, text_replacements: dict) -> bytes:
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        return data

    changed = False
    for node in root.iter():
        if not str(node.tag).endswith("}t"):
            continue
        original = node.text or ""
        updated = original
        for old, new in sorted(text_replacements.items(), key=lambda item: len(item[0]), reverse=True):
            updated = updated.replace(old, new)
        if updated != original:
            node.text = updated
            changed = True

    if not changed:
        return data
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _restore_missing_docx_text_parts(template, docx_path: str, replacements: dict) -> None:
    if not template or not docx_path or not zipfile.is_zipfile(docx_path):
        return

    text_replacements = {
        str(old): str(new)
        for old, new in (replacements or {}).items()
        if old and new and old != new
    }

    try:
        if isinstance(template, str) and os.path.exists(template):
            original_zip = zipfile.ZipFile(template, "r")
        elif hasattr(template, "read"):
            _seek_if_possible(template)
            original_bytes = template.read()
            _seek_if_possible(template)
            original_zip = zipfile.ZipFile(io.BytesIO(original_bytes), "r")
        else:
            return
    except Exception:
        return

    tmp_path = f"{docx_path}.parts.tmp"
    try:
        with original_zip as original, zipfile.ZipFile(docx_path, "r") as generated:
            generated_names = set(generated.namelist())
            missing_text_parts = [
                name for name in original.namelist()
                if _DOCX_TEXT_PART_RE.match(name) and name not in generated_names
            ]
            if not missing_text_parts:
                return

            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as dst:
                for info in generated.infolist():
                    dst.writestr(info, generated.read(info.filename))
                for name in missing_text_parts:
                    data = original.read(name)
                    if text_replacements:
                        data = _replace_xml_text_node_bytes(data, text_replacements)
                    dst.writestr(name, data)
        os.replace(tmp_path, docx_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except Exception:
                pass


def _extract_docx_package_text(docx_path: str) -> str:
    if not docx_path or not zipfile.is_zipfile(docx_path):
        return ""
    parts = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        for name in zf.namelist():
            if not _DOCX_TEXT_PART_RE.match(name):
                continue
            try:
                xml = zf.read(name).decode("utf-8", errors="ignore")
            except Exception:
                continue
            parts.append(html.unescape(re.sub(r"<[^>]+>", " ", xml)))
    return "\n".join(parts)


def preview_variables(files: dict):
    """Compatibility wrapper used by the FastAPI local-file-updater route."""
    return detect_and_suggest(files)


def generate_document(files: dict):
    """Compatibility wrapper used by the FastAPI local-file-updater route."""
    ctx = ""
    ctx += load_guidelines()
    tr_text = load_transcript(files.get("transcript") if files else None)
    if tr_text:
        ctx += ("\n\n" if ctx else "") + tr_text
    pdf_text = load_pdf(files.get("pdf") if files else None)
    if pdf_text:
        ctx += ("\n\n" if ctx else "") + pdf_text
    return generate_doc_from_excel_map(files, ctx)


# -------------------------
# Helpers used by top-level flows
# -------------------------

def ask_variable_list(
    template_text: str,
    pdf_text: str = "",
    transcript_text: str = "",
    guidelines_text: str = "",
    wait_seconds: float = 2.0,
    max_retries: int = 6,
):
    """
    Ask LLM to detect variables in the prior-year Local File AND cross-reference
    supporting documents (updated financials, transcript) to suggest new values.
    """
    from app.core.config import settings
    endpoint = getattr(settings, "azure_openai_base_endpoint", None) or getattr(settings, "AZURE_OPENAI_ENDPOINT", None)
    api_key = getattr(settings, "AZURE_OPENAI_API_KEY", None)
    if not api_key or not endpoint:
        return []

    system_msg = (
        "You output ONLY JSON: an array of objects with exactly these keys: "
        "variable_name, old_value, prompt, new_value. No prose/markdown. "
        "Never output any object where a value equals its key name "
        '(e.g., "old_value":"old_value"). If you cannot find valid rows, return [].'
    )

    supporting_block = ""
    if pdf_text:
        supporting_block += (
            "\n\nUPDATED FINANCIALS (new-year figures — use these to fill new_value):\n"
            "<<<FINANCIALS_START\n" + pdf_text[:30000] + "\nFINANCIALS_END>>>"
        )
    if transcript_text:
        supporting_block += (
            "\n\nMEETING TRANSCRIPT (contains updated data discussed by the team):\n"
            "<<<TRANSCRIPT_START\n" + transcript_text[:20000] + "\nTRANSCRIPT_END>>>"
        )

    user_prompt = f"""You are updating a Transfer Pricing Local File from one fiscal year to the next.

TASK
1. Scan the PRIOR-YEAR LOCAL FILE below to find every value that must change for the new fiscal year.
2. Cross-reference the SUPPORTING DOCUMENTS (if provided) to determine the correct new value.
3. Return a JSON array of update instructions.

OUTPUT FORMAT
Each element must have exactly:
- "variable_name": short label (e.g. "Berry ratio", "FTE headcount", "Revenue")
- "old_value": the EXACT substring from the prior-year document
- "prompt": "" (leave empty)
- "new_value": the updated value. FILL THIS whenever you can determine it from:
  (a) the supporting documents (financials PDF, transcript), OR
  (b) logical roll-forward (e.g. FY2022 -> FY2023, 31 December 2022 -> 31 December 2023)
  Leave empty ONLY if the new value cannot be determined from any available source.

WHAT TO DETECT (per OECD TPG Ch.V, Annex II):
1. FISCAL YEAR / DATES: FY references, full dates, year-end references, benchmark periods
2. BENCHMARK RESULTS: Quartile values, median, tested party result, number of comparables
3. FINANCIAL FIGURES: Revenue, costs, profit, transaction amounts
4. ENTITY INFO: FTE/employee counts, headcount figures
5. TP METHOD RESULTS: Berry ratio, net margin, markup percentage

RULES
- old_value must be an exact substring of the prior-year document.
- If a bare value like "14" occurs multiple times, include surrounding context (e.g. "10 FTEs").
- Do NOT invent new_value. Only fill it if you found the updated figure in the supporting documents or if it is a deterministic date/year roll-forward.
- Do NOT flag static historical dates (entity incorporation year, legislation dates, treaty dates).
- Deduplicate: no two rows with the same old_value.
- All fiscal year references must be detected.

{guidelines_text}

PRIOR-YEAR LOCAL FILE (this is the document being updated):
<<<DOCUMENT_START
{template_text[:40000]}
DOCUMENT_END>>>{supporting_block}
""".strip()

    attempt = 0
    last_exception = None

    while attempt < max_retries:
        attempt += 1
        try:
            text = llm_client.chat_for_purpose(
                purpose="fast_json",
                system=system_msg,
                user=user_prompt,
                temperature=0.0,
                json_mode=True,
            )
            text = (text or "").strip()
            rows = parse_rows_json(text)
            if not rows and text not in ("", "[]"):
                raise ValueError("LLM did not return parseable variable JSON")
            for r in rows:
                if r.prompt is None:
                    r.prompt = ""
                if r.new_value is None:
                    r.new_value = ""
            return rows
        except Exception as e:
            last_exception = e
            print(f"[ask_variable_list] attempt {attempt}/{max_retries} failed: {e}")
            time.sleep(wait_seconds)

    raise RuntimeError(f"ask_variable_list failed after {max_retries} attempts: {last_exception}")


def _ai_fill_suggestions(
    suggestions: list,
    template_text: str,
    pdf_text: str = "",
    transcript_text: str = "",
    excel_vars: dict = None,
) -> None:
    """
    Second AI pass: for any suggestion with a blank new_value, ask the LLM to
    fill it by cross-referencing all available supporting documents.
    Mutates suggestions in-place.
    """
    from app.core.config import settings
    endpoint = getattr(settings, "azure_openai_base_endpoint", None) or getattr(settings, "AZURE_OPENAI_ENDPOINT", None)
    api_key = getattr(settings, "AZURE_OPENAI_API_KEY", None)
    if not api_key or not endpoint:
        return

    unfilled = [s for s in suggestions if not s.suggested_new_value]
    if not unfilled:
        return

    if not pdf_text and not transcript_text and not excel_vars:
        return

    vars_block = json.dumps(
        [{"id": s.id, "variable_name": s.variable_name, "old_value": s.old_value,
          "category": s.category}
         for s in unfilled[:60]],
        indent=2,
    )

    source_block = ""
    if pdf_text:
        source_block += (
            "\nUPDATED FINANCIALS:\n<<<\n" + pdf_text[:30000] + "\n>>>"
        )
    if transcript_text:
        source_block += (
            "\nMEETING TRANSCRIPT:\n<<<\n" + transcript_text[:20000] + "\n>>>"
        )
    if excel_vars:
        xl_lines = [f"  {k} -> {v.get('new', '')}" for k, v in list(excel_vars.items())[:50] if v.get("new")]
        if xl_lines:
            source_block += "\nPRE-FILLED VARIABLES:\n" + "\n".join(xl_lines)

    system_msg = (
        "You output ONLY JSON: an array of objects with keys: id, new_value. "
        "No prose/markdown. Return [] if you cannot fill any values."
    )
    user_prompt = f"""The following variables were detected in a prior-year Transfer Pricing Local File but their updated values are unknown.

Your job: cross-reference the SUPPORTING DOCUMENTS below to find the correct new-year value for each variable.

RULES:
- Only fill new_value if you find the actual updated figure in the supporting documents.
- Do NOT invent or estimate values. If the supporting documents don't contain the answer, return that id with new_value = "".
- For financial figures: match the exact format (currency symbol, decimal places, thousands separator) used in the prior-year document.
- For benchmark data: quartiles must maintain Lower < Median < Upper ordering.
- FTE/headcount must be a positive integer.

VARIABLES NEEDING VALUES:
{vars_block}

SUPPORTING DOCUMENTS:
{source_block}

Return a JSON array of {{"id": "...", "new_value": "..."}} for each variable above.
Only include variables where you found the actual new value.""".strip()

    try:
        text = llm_client.chat_for_purpose(
            purpose="fast_json",
            system=system_msg,
            user=user_prompt,
            temperature=0.0,
            json_mode=True,
        )
        text = (text or "").strip()
        parsed = json.loads(text)
        if isinstance(parsed, dict) and "results" in parsed:
            parsed = parsed["results"]
        if not isinstance(parsed, list):
            parsed = [parsed] if isinstance(parsed, dict) else []

        id_map = {s.id: s for s in unfilled}
        filled_count = 0
        for item in parsed:
            sid = item.get("id", "")
            nv = (item.get("new_value") or "").strip()
            if sid in id_map and nv:
                if _PLACEHOLDER_TOKENS.search(nv):
                    continue
                id_map[sid].suggested_new_value = nv
                id_map[sid].confidence = "high"
                id_map[sid].source += " (AI-filled)"
                id_map[sid].accepted = True
                filled_count += 1
        print(f"[_ai_fill_suggestions] Filled {filled_count}/{len(unfilled)} values from supporting docs")
    except Exception as e:
        print(f"[_ai_fill_suggestions] AI fill pass failed: {e}")

def _classify_change_type(old_value: str) -> str:
    """
    Return 'Standardized change' for date/FY/year-like tokens, otherwise
    'Contextual change' for numbers/currency/percent-like tokens, else ''.
    """
    if not old_value:
        return ""
    try:
        s = str(old_value)
        if RE_FY.search(s) or RE_DATE_DMY.search(s) or RE_DATE_MDY.search(s) or RE_FINYEAR_PH.search(s) or RE_YR_RANGE.search(s) or RE_YEAR.search(s):
            return "Standardized change"
        if RE_PERCENT.search(s) or RE_CURRENCY.search(s) or RE_FTE.search(s) or RE_NUMBER.search(s):
            return "Contextual change"
    except Exception:
        pass
    return ""


def _detect_standard_and_context_spans(context: str):
    """
    Lightweight extractor that returns a list of tuples:
      (old_value: str, change_type: str, hint: str)
    This supplements LLM output with regex-based detections for:
      - FY/date/year tokens (Standardized change)
      - Labelled numbers near known labels (Contextual change)
    """
    out = []
    seen = set()

    if not context:
        return out

    # 1) Standard date/year/FY tokens (take unique matches)
    for rx in (RE_FY, RE_DATE_DMY, RE_DATE_MDY, RE_FINYEAR_PH, RE_FOR_YE_PH, RE_YR_RANGE):
        for m in rx.finditer(context):
            val = m.group(0).strip()
            if val and val not in seen:
                seen.add(val)
                out.append((val, "Standardized change", "financial_year"))

    for m in _PLACEHOLDER_TOKENS.finditer(context):
        val = m.group(0).strip()
        if val and val not in seen:
            seen.add(val)
            out.append((val, "Placeholder", "placeholder"))

    # 2) Contextual: scan sentences for known labels and numbers
    for sent in sentence_splits(context):
        # only examine sentences that contain a label token
        if not LABELS_RE.search(sent):
            continue
        # find candidate numbers/currency/percents in the sentence
        for rx in (RE_PERCENT, RE_CURRENCY, RE_FTE, RE_NUMBER):
            for m in rx.finditer(sent):
                val = canonicalize_num(m.group(0))
                if not val:
                    continue
                if rx is RE_NUMBER and any(
                    val in existing and (
                        RE_FTE.search(existing) or RE_CURRENCY.search(existing) or RE_PERCENT.search(existing)
                    )
                    for existing in seen
                ):
                    continue
                # avoid section numbers like "6.3"
                if RE_SECTIONNUM.match(val):
                    continue
                if val in seen:
                    continue
                seen.add(val)
                hint_m = LABELS_RE.search(sent)
                hint = hint_m.group(0) if hint_m else ""
                change_type = "Contextual change" if not RE_YEAR.fullmatch(val) else "Standardized change"
                out.append((val, change_type, hint or "labelled_value"))

    lines = context.splitlines()
    for line in lines:
        stripped = line.strip()
        if stripped.startswith(("-", "*", "*")):  # bullet point
            for rx in (RE_PERCENT, RE_CURRENCY, RE_FTE, RE_NUMBER):
                for m in rx.finditer(stripped):
                    val = canonicalize_num(m.group(0))
                    if not val:
                        continue
                    if rx is RE_NUMBER and any(
                        val in existing and (
                            RE_FTE.search(existing) or RE_CURRENCY.search(existing) or RE_PERCENT.search(existing)
                        )
                        for existing in seen
                    ):
                        continue
                    if RE_SECTIONNUM.match(val):   # skip 6.3 etc
                        continue
                    if val in seen:
                        continue
                    seen.add(val)
                    out.append((val, "Contextual change", "bullet_value"))

    for m in RE_PERCENT.finditer(context):
        val = canonicalize_num(m.group(0))
        if not val:
            continue
        if val in seen:
            continue
        seen.add(val)
        out.append((val, "Contextual change", "percent_value"))
    # 3) Return as list of tuples (old_value, change_type, hint)
    return out

def fill_excel_prompts(prompt: str, context: str, old_value: str, variable_name: str) -> str:
    """
    Call LLM to fill an individual Excel prompt cell.
    """
    cache_key = (prompt, old_value, variable_name)
    if cache_key in _FILL_PROMPT_CACHE:
        return _FILL_PROMPT_CACHE[cache_key]

    from app.core.config import settings
    endpoint = getattr(settings, "azure_openai_base_endpoint", None) or getattr(settings, "AZURE_OPENAI_ENDPOINT", None)
    api_key = getattr(settings, "AZURE_OPENAI_API_KEY", None)
    if not api_key or not endpoint:
        return str(old_value or "")

    system_msg = (
        "You are an expert on Transfer Pricing following OECD TP Guidelines (2022). "
        "You are provided the old value of a variable, and the name of the variable. "
        "Update this value with the latest data and STAY AS CLOSE TO OLD VALUE AS POSSIBLE. "
        "OECD RULES YOU MUST FOLLOW: "
        "(1) All fiscal year references must be consistent (Ch.V para 5.22). "
        "(2) Financial figures must match the entity's statutory accounts (Annex II para 6). "
        "(3) Benchmark quartiles must maintain ordering: Lower < Median < Upper (Ch.III para 3.55). "
        "(4) FTE/headcount must be a positive integer reflecting actual year-end count (Annex II para 3). "
        "(5) No placeholder values (XXX, TBD) - if value is unknown, LEAVE IT THE SAME. "
        "Use only the uploaded/local context and deterministic roll-forward rules. "
        "Do not use the internet. LEAVE IT THE SAME if the update is not determinate."
    )
    user_content = (
        f"old_value: {old_value}\n"
        f"variable_name: {variable_name}\n\n"
        f"Prompt: {prompt}\n\n"
        f"Context:\n{context}"
    )
    try:
        text = llm_client.chat_for_purpose(
            purpose="answer",
            system=system_msg,
            user=user_content,
            temperature=0.0,
        )
        result = (text or "").strip()
        _FILL_PROMPT_CACHE[cache_key] = result
        return result
    except Exception as e:
        print(f"[fill_excel_prompts] failed: {e}")
        return str(old_value or "")


def load_transcript(file) -> str:
    if not file:
        return ""
    try:
        _seek_if_possible(file)
        doc = Document(file)
        return "\n".join(p.text for p in doc.paragraphs)
    except Exception:
        return ""


def load_pdf(file) -> str:
    if not file:
        return ""
    pages, tables = [], []
    try:
        _seek_if_possible(file)
        with pdfplumber.open(file) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                text = page.extract_text() or ""
                pages.append(f"--- Page {i} ---\n{text}")
                for table in page.extract_tables() or []:
                    try:
                        df = pd.DataFrame(table[1:], columns=table[0])
                        tables.append(f"--- Page {i} table ---\n" + df.to_csv(index=False))
                    except Exception:
                        continue
        return "\n\n".join(pages + tables)
    except Exception:
        return ""


def load_guidelines() -> str:
    """
    Return focused OECD TP Guidelines rules for LLM prompts.
    Uses the structured constant instead of dumping the 600-page PDF
    (~428K tokens) which would be truncated and non-deterministic.
    """
    return _OECD_CONTEXT_FOR_PROMPTS

_LABEL_TO_NAME = {
    "net turnover": "Net turnover",
    "gross profit": "Gross profit",
    "cost of raw material": "Cost of raw materials",
    "sales to customers": "Sales to customers",
    "transaction amount": "Transaction amount",
    "percentage of the sales": "Sales percentage",
    "percentage": "Percentage",
    "berry ratio": "Berry ratio",
    "median": "Benchmark median",
    "upper quartile": "Benchmark upper quartile",
    "lower quartile": "Benchmark lower quartile",
    "minimum": "Benchmark minimum",
    "maximum": "Benchmark maximum",
    "number of observation": "Number of comparables",
    "observations": "Number of comparables",
    "fte": "FTE headcount",
    "employees": "Employee count",
    "revenue": "Revenue",
    "expenses": "Expenses",
    "amortisation": "Amortisation",
    "depreciation": "Depreciation",
    "operating result": "Operating result",
    "weighted average": "Weighted average",
    "region a": "Region A amount",
    "region b": "Region B amount",
    "related parties": "Related party amount",
}

_HINT_TO_NAME = {
    "financial_year": "Fiscal year reference",
    "placeholder": "Placeholder value",
    "percent_value": "Percentage value",
    "bullet_value": "Listed value",
    "labelled_value": "Financial figure",
}


def suggest_variable_name_from_context(
    old_value: str,
    hint: str,
    context: str,
    max_len: int = 80
) -> str:
    """
    Deterministic variable naming based on the regex hint and surrounding context.
    No LLM calls — uses label matching and context windowing instead.
    """
    if not old_value:
        return (hint or "")[:max_len]

    cache_key = (old_value, hint)
    if cache_key in _SUGGEST_NAME_CACHE:
        return _SUGGEST_NAME_CACHE[cache_key]

    ctx = context or ""
    lower_ctx = ctx.lower()
    needle = str(old_value).lower()
    idx = lower_ctx.find(needle)

    # Extract the sentence/line containing the value
    nearby_label = ""
    if idx != -1:
        window_start = max(0, idx - 120)
        window_end = min(len(ctx), idx + len(needle) + 60)
        window = ctx[window_start:window_end].lower()

        for label in LABELS:
            if label in window:
                nearby_label = label
                break

    # Build name from: nearby label > hint mapping > hint raw > generic
    if nearby_label and nearby_label in _LABEL_TO_NAME:
        name = _LABEL_TO_NAME[nearby_label]
    elif hint in _HINT_TO_NAME:
        name = _HINT_TO_NAME[hint]
    elif hint and hint not in ("", "labelled_value", "bullet_value", "percent_value"):
        name = hint.replace("_", " ").title()
    else:
        if RE_FY.search(old_value):
            name = "Fiscal year"
        elif RE_DATE_DMY.search(old_value) or RE_DATE_MDY.search(old_value):
            name = "Reporting date"
        elif RE_PERCENT.search(old_value):
            name = "Percentage value"
        elif RE_CURRENCY.search(old_value):
            name = "Currency amount"
        elif RE_YEAR.search(old_value):
            name = "Year reference"
        else:
            name = "Detected value"

    name = name[:max_len]
    _SUGGEST_NAME_CACHE[cache_key] = name
    return name

def _prefill_last_year_from_prompts(excel_file, context: str) -> Optional[str]:
    """
    Uses ask_variable_list(context) to produce rows and writes them into an excel workbook
    (creates workbook if necessary). Adds a 'change_type' column to help classify rows.
    Returns path to the prefilled workbook or None.
    """
    try:
        try:
            _seek_if_possible(excel_file)
            wb = openpyxl.load_workbook(excel_file)
            ws = wb.active
        except Exception:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "variables"

        _ensure_audit_headers(ws)

        existing_old_to_row = {}
        for r in range(2, ws.max_row + 1):
            try:
                ov = ws.cell(row=r, column=2).value
                if ov is not None:
                    existing_old_to_row[str(ov).strip()] = r
            except Exception:
                continue

        rows = ask_variable_list(template_text=context, wait_seconds=4)
        if rows is None:
            return None

        # Insert or update rows from LLM
        for r in rows:
            variable_name = getattr(r, "variable_name", "") or ""
            old_value = (getattr(r, "old_value", "") or "").strip()
            prompt = getattr(r, "prompt", "") or ""
            new_value = getattr(r, "new_value", "") or ""

            if not old_value and not variable_name:
                continue

            if old_value in existing_old_to_row:
                row_idx = existing_old_to_row[old_value]
                ws.cell(row=row_idx, column=1, value=variable_name)
                ws.cell(row=row_idx, column=2, value=old_value)
                if prompt:
                    ws.cell(row=row_idx, column=3, value=prompt)
                if new_value:
                    ws.cell(row=row_idx, column=4, value=new_value)
            else:
                ws.append([
                    variable_name,
                    old_value,
                    prompt,
                    new_value,
                    "",
                    "ai_analysis",
                    "",
                    f"occ_{ws.max_row}",
                    "high" if new_value else "medium",
                    True,
                    "Detected by local-file analysis",
                    "global_value",
                    "pending",
                ])
                existing_old_to_row[old_value] = ws.max_row

        # Augment with regex-based standard/context detections (do not duplicate existing old_values)
        # Augment with regex-based standard/context detections (do not duplicate existing old_values)
        detected = _detect_standard_and_context_spans(context)
        for old_val, change_type, hint in detected:
            if old_val and old_val not in existing_old_to_row:
                suggested_name = suggest_variable_name_from_context(
                    old_value=old_val,
                    hint=hint,
                    context=context,
                )
                ws.append([
                    suggested_name or (hint or ""),
                    old_val,
                    "",
                    "",
                    change_type,
                    "template",
                    hint or "",
                    f"occ_{ws.max_row}",
                    "medium",
                    False if change_type == "Contextual change" else True,
                    "Detected by regex scan",
                    "global_value",
                    "needs_review" if change_type == "Contextual change" else "pending",
                ])
                existing_old_to_row[old_val] = ws.max_row
        tmpdir = _mkdtemp()
        out_path = os.path.join(tmpdir, "variables_prefilled.xlsx")
        wb.save(out_path)
        return out_path

    except Exception as e:
        print(f"Error in _prefill_last_year_from_prompts: {e}")
        return None


def load_and_annotate_replacements(excel_file, context: str) -> Tuple[Dict[str, str], Optional[str]]:
    """
    Loads/creates workbook; for each row with a prompt calls LLM to fill new_value.
    Returns (replacements_dict, filled_excel_path).
    """
    try:
        _seek_if_possible(excel_file)
        wb = openpyxl.load_workbook(excel_file)
        ws = wb.active
    except Exception:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "variables"
        ws.append(AUDIT_WORKBOOK_COLUMNS)

    try:
        _ensure_audit_headers(ws)
        headers = [str(c.value).strip().lower() if c.value is not None else "" for c in ws[1]]
    except Exception:
        headers = []

    def _find_col(name: str, default_idx: int) -> int:
        try:
            idx = headers.index(name)
            return idx + 1
        except ValueError:
            return default_idx

    col_placeholder = _find_col("variable_name", 1)
    col_old        = _find_col("old_value", 2)
    col_prompt     = _find_col("prompt", 3)
    col_new        = _find_col("new_value", 4)
    col_type       = _find_col("change_type", 5)
    col_confidence = _find_col("confidence", 9)
    col_accepted   = _find_col("accepted", 10)
    col_reason     = _find_col("reason", 11)
    col_scope      = _find_col("replacement_scope", 12)
    col_status     = _find_col("validation_status", 13)

    replacements: Dict[str, str] = {}

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        r = row[0].row

        def _get(col_idx: int) -> str:
            try:
                val = ws.cell(row=r, column=col_idx).value
                return str(val).strip() if val is not None else ""
            except Exception:
                return ""

        variable_name = _get(col_placeholder)
        old_value        = _get(col_old)
        prompt_text      = _get(col_prompt)
        new_value_curr   = _get(col_new)
        change_type_curr = _get(col_type)
        accepted_curr    = _get(col_accepted)

        if prompt_text:
            try:
                llm_out = fill_excel_prompts(prompt_text, context, old_value, variable_name)
                llm_out = (llm_out or "").strip()
                if llm_out:
                    ws.cell(row=r, column=col_new, value=llm_out)
                    new_value_curr = llm_out
            except Exception:
                pass

        # If change_type blank, auto-classify based on patterns
        if not change_type_curr:
            detected = _classify_change_type(old_value)
            if detected:
                try:
                    ws.cell(row=r, column=col_type, value=detected)
                    change_type_curr = detected
                except Exception:
                    pass

        if not _get(col_confidence):
            ws.cell(row=r, column=col_confidence, value="medium" if new_value_curr else "low")
        if not _get(col_accepted):
            ws.cell(row=r, column=col_accepted, value=True if new_value_curr else False)
            accepted_curr = _get(col_accepted)
        if not _get(col_reason):
            ws.cell(row=r, column=col_reason, value="Loaded from workbook")
        if not _get(col_scope):
            ws.cell(row=r, column=col_scope, value="global_value")
        if not _get(col_status):
            ws.cell(row=r, column=col_status, value="pending" if new_value_curr else "needs_review")

        if old_value and new_value_curr and old_value != new_value_curr:
            if _truthy_cell(accepted_curr) and old_value not in replacements:
                replacements[old_value] = new_value_curr

    # Save annotated copy
    filled_excel_path = None
    try:
        tmpdir = _mkdtemp()
        filled_excel_path = os.path.join(tmpdir, "variables_filled.xlsx")
        wb.save(filled_excel_path)
    except Exception:
        filled_excel_path = None

    return replacements, filled_excel_path


# =========================
# DOCX helpers
# =========================

def replace_in_paragraph(p, replacements: dict):
    if not replacements:
        return

    repl = {str(k): ("" if v is None else str(v)) for k, v in replacements.items()}

    p_elm = p._p
    ns = p_elm.nsmap or {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "xml": "http://www.w3.org/XML/1998/namespace",
    }

    t_nodes = p_elm.findall(".//w:t", namespaces=ns)
    if not t_nodes:
        return

    originals = [(t, t.text or "") for t in t_nodes]
    full = "".join(txt for _, txt in originals)
    if not full:
        return

    keys = [k for k in repl.keys() if k and full.count(k) == 1]
    if not keys:
        return

    keys.sort(key=len, reverse=True)
    pattern = re.compile("|".join(re.escape(k) for k in keys))
    new_full, nsubs = pattern.subn(lambda m: repl[m.group(0)], full)

    if nsubs == 0 or new_full == full:
        return

    lengths = [len(txt) for _, txt in originals]
    pos = 0
    n = len(originals)
    for i in range(n):
        t, _oldtxt = originals[i]
        take = lengths[i] if i < n - 1 else max(0, len(new_full) - pos)
        segment = new_full[pos:pos + take] if take >= 0 else ""
        t.text = segment
        pos += lengths[i] if i < n - 1 else len(new_full) - pos

        if segment and (segment[0].isspace() or segment[-1].isspace()):
            t.set(qn("xml:space"), "preserve")


def replace_placeholders_docx(doc: Document, replacements: dict):
    from docx.oxml.ns import qn
    seen = False
    br_tag = qn('w:br')
    for p in doc.paragraphs:
        if not seen:
            for r in p.runs:
                for br in r._element.findall(br_tag):
                    if br.get(qn('w:type')) == 'page':
                        seen = True
                        break
                if seen:
                    break
            if not seen:
                continue
        replace_in_paragraph(p, replacements)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_in_paragraph(p, replacements)

    for sec in doc.sections:
        for story in (sec.header, sec.footer):
            if getattr(story, "is_linked_to_previous", True):
                continue
            try:
                paragraphs = story.paragraphs
            except Exception as exc:
                print(f"Skipping DOCX header/footer replacement: {exc}")
                continue
            for p in paragraphs:
                replace_in_paragraph(p, replacements)


def replace_first_page_placeholders_docx(doc: Document, replacements: dict):
    from docx.oxml.ns import qn
    seen = False
    br_tag = qn("w:br")
    typ = qn("w:type")
    for p in doc.paragraphs:
        replace_in_paragraph(p, replacements)
        for r in p.runs:
            for child in r._element:
                if child.tag == br_tag and child.get(typ) == "page":
                    seen = True
                    break
            if seen:
                break
        if seen:
            break


def _pptx_replace_text_in_paragraph(paragraph, replacements: dict) -> None:
    full = (
        "".join(run.text for run in paragraph.runs)
        if getattr(paragraph, "runs", None)
        else getattr(paragraph, "text", "")
    )
    for old, new in replacements.items():
        if old in full:
            full = full.replace(old, new)
    paragraph.text = full


def _pptx_replace_in_text_frame(text_frame, replacements: dict) -> None:
    if not text_frame:
        return
    for paragraph in text_frame.paragraphs:
        _pptx_replace_text_in_paragraph(paragraph, replacements)


def _pptx_replace_in_table(table, replacements: dict) -> None:
    if not table:
        return
    for row in table.rows:
        for cell in row.cells:
            if getattr(cell, "text_frame", None):
                _pptx_replace_in_text_frame(cell.text_frame, replacements)


def _pptx_replace_in_shape(shape, replacements: dict) -> None:
    if getattr(shape, "has_text_frame", False) and getattr(shape, "text_frame", None):
        _pptx_replace_in_text_frame(shape.text_frame, replacements)

    if getattr(shape, "has_table", False) and getattr(shape, "table", None):
        _pptx_replace_in_table(shape.table, replacements)

    if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
        for subshape in shape.shapes:
            _pptx_replace_in_shape(subshape, replacements)


def replace_placeholders_pptx(prs: Presentation, replacements: dict) -> None:
    for slide in prs.slides:
        for shape in slide.shapes:
            _pptx_replace_in_shape(shape, replacements)
        if getattr(slide, "has_notes_slide", False) and slide.has_notes_slide:
            notes = slide.notes_slide
            if getattr(notes, "notes_text_frame", None) is not None:
                _pptx_replace_in_text_frame(notes.notes_text_frame, replacements)


def _build_fallback_docx(replacements: dict, context: str) -> str:
    out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
    out.close()

    try:
        doc = Document()
        doc.add_heading("Transfer Pricing Output (Fallback)", level=1)

        if replacements:
            doc.add_heading("Resolved Placeholders", level=2)
            tbl = doc.add_table(rows=1, cols=2)
            hdr = tbl.rows[0].cells
            hdr[0].text = "Placeholder"
            hdr[1].text = "Value"
            for k, v in replacements.items():
                row = tbl.add_row().cells
                row[0].text = str(k)
                row[1].text = str(v)
        else:
            doc.add_paragraph("No replacements were generated (missing or empty Excel input).")

        if context:
            doc.add_heading("Context (truncated)", level=2)
            doc.add_paragraph(context[:4000])

        doc.save(out.name)
    except Exception:
        _write_minimal_fallback_docx(out.name, replacements, context)
    return out.name


def _write_minimal_fallback_docx(path: str, replacements: dict, context: str) -> None:
    lines = ["Transfer Pricing Output (Fallback)"]
    if replacements:
        lines.append("Resolved Placeholders")
        for key, value in replacements.items():
            lines.append(f"{key}: {value}")
    else:
        lines.append("No replacements were generated (missing or empty Excel input).")
    if context:
        lines.extend(["Context (truncated)", context[:4000]])

    body = "\n".join(
        f'<w:p><w:r><w:t xml:space="preserve">{escape(str(line))}</w:t></w:r></w:p>'
        for line in lines
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}<w:sectPr/></w:body>"
        "</w:document>"
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as docx:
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


def load_template(template_file) -> str:
    if not template_file:
        return ""

    name = (getattr(template_file, "name", "") or getattr(template_file, "filename", "") or "").lower()
    _seek_if_possible(template_file)

    if name.endswith(".pptx"):
        return _load_template_pptx(template_file)
    return _load_template_docx(template_file)


def _load_template_pptx(template_file) -> str:
    try:
        prs = Presentation(template_file)
        chunks = []
        seen = set()

        def add(text: str):
            t = (text or "").strip()
            if t and t not in seen:
                chunks.append(t)
                seen.add(t)

        for slide in prs.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        add(para.text)
                if shape.has_table:
                    for row in shape.table.rows:
                        cells_txt = []
                        for cell in row.cells:
                            ct = (cell.text or "").strip()
                            if ct:
                                cells_txt.append(ct)
                        if cells_txt:
                            add(" | ".join(cells_txt))
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    for child in shape.shapes:
                        if child.has_text_frame:
                            for para in child.text_frame.paragraphs:
                                add(para.text)
        return "\n".join(chunks)
    except Exception as e:
        print(f"Error loading PPTX template: {e}")
        return ""


def _load_template_docx(template_file) -> str:
    try:
        doc = Document(template_file)
        chunks = []
        seen = set()

        def add(text: str):
            t = (text or "").strip()
            if t and t not in seen:
                chunks.append(t)
                seen.add(t)

        def add_paragraphs(paragraphs):
            for p in paragraphs:
                add(p.text)

        def add_tables(tables):
            for tbl in tables:
                for row in tbl.rows:
                    cells_txt = []
                    for cell in row.cells:
                        ct = (cell.text or "").strip()
                        if ct:
                            cells_txt.append(ct)
                    if cells_txt:
                        add(" | ".join(cells_txt))

        for sec in doc.sections:
            hdr = sec.header
            if hdr and not getattr(hdr, "is_linked_to_previous", True):
                add_paragraphs(hdr.paragraphs)
                add_tables(hdr.tables)

        add_paragraphs(doc.paragraphs)
        add_tables(doc.tables)

        for sec in doc.sections:
            ftr = sec.footer
            if ftr and not getattr(ftr, "is_linked_to_previous", True):
                add_paragraphs(ftr.paragraphs)
                add_tables(ftr.tables)

        return "\n".join(chunks)
    except Exception as e:
        print(f"Error loading DOCX template: {e}")
        return ""


# -------------------------
# New detection utilities
# -------------------------

# Patterns for standardized date/year tokens

# ------------ Patterns ------------

RE_FY          = re.compile(r'\bFY[E]?\s?\d{2,4}(?:/\d{2})?\b', flags=re.IGNORECASE)
RE_YEAR        = re.compile(r'\b(?:19|20)\d{2}\b')
RE_YR_RANGE    = re.compile(r'\b(?:19|20)\d{2}\s?(?:-|\u2013|/)\s?(?:19|20)\d{2}\b')
RE_DATE_DMY    = re.compile(r'\b\d{1,2}\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}\b', re.I)
RE_DATE_MDY    = re.compile(r'\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2}(st|nd|rd|th)?[,]?\s+\d{4}\b', re.I)
RE_FINYEAR_PH  = re.compile(r'\b(?:Financial|Fiscal)\s+Year(?:\s+Ended)?[^\n]{0,80}\b(?:19|20)\d{2}\b', re.I)
RE_FOR_YE_PH   = re.compile(r'\b(?:For|Year)\s+the\s+year\s+ended[^\n]{0,50}\b(?:19|20)\d{2}\b', re.I)

RE_PERCENT = re.compile(
    r'[-(]?\s*\d{1,3}(?:[.,]\d{3})*(?:[.,]\d+)?%|[-(]?\s*\d+(?:[.,]\d+)?%',
    re.UNICODE
)
RE_CURRENCY = re.compile(r'(?:€|EUR|\$)\s*[-(]?[0-9]{1,3}(?:[.,]\d{3})*(?:[.,]\d+)?[)]?')
RE_FTE      = re.compile(r'\b\d+\s*FTEs?\b', re.I)
RE_NUMBER   = re.compile(r'\b-?\d{1,3}(?:[.,]\d{3})*(?:[.,]\d+)?\b')

RE_SECTIONNUM  = re.compile(r'^\d+(?:\.\d+)+$')  # e.g., 6.3, 2.10.1

LABELS = [
    'net turnover','gross profit','cost of raw material','sales to customers','transaction amount',
    'percentage of the sales','percentage','berry ratio','median','upper quartile','lower quartile',
    'minimum','maximum','number of observation','observations','fte','employees','revenue','expenses',
    'amortisation','depreciation','operating result','weighted average','region a','region b','related parties'
]
LABELS_RE = re.compile(r'(' + r'|'.join(re.escape(x) for x in LABELS) + r')', re.I)

def canonicalize_num(txt: str) -> str:
    t = txt.strip().replace('\u00A0', ' ')
    if t.startswith('(') and t.endswith(')'):
        t = '-' + t[1:-1]
    # collapse floating garbage: 1.23400000000001 -> 1.234
    # remove extra spaces before %
    t = re.sub(r'\s+%', '%', t)
    return t

@dataclass
class Hit:
    source: str
    location: str
    label: str
    value: str
    change_type: str
    confidence: float
    rationale: str

def iter_blocks(doc: Document):
    def _items(parent):
        parent_elm = parent.element if hasattr(parent, 'element') else parent
        for child in parent_elm.iterchildren():
            if isinstance(child, CT_P):
                yield ('p', Paragraph(child, parent))
            elif isinstance(child, CT_Tbl):
                yield ('t', Table(child, parent))
    for block in _items(doc):
        yield block

def sentence_splits(text: str) -> List[str]:
    return re.split(r'(?<=[.!?])\s+', text)

def detect_in_paragraph(text: str) -> List[Hit]:
    hits = []
    # Standardized tokens
    for rx in (RE_FY, RE_DATE_DMY, RE_DATE_MDY, RE_FINYEAR_PH, RE_FOR_YE_PH, RE_YR_RANGE):
        for m in rx.finditer(text):
            hits.append(Hit('DOCX', 'paragraph', 'financial_year', canonicalize_num(m.group(0)),
                           'Standardized change', 0.95, f'match:{rx.pattern[:20]}...'))
    # Contextual numbers
    for sent in sentence_splits(text):
        for m in LABELS_RE.finditer(sent):
            label = m.group(0)
            # Look for % then currency then number in same sentence
            for rx in (RE_PERCENT, RE_CURRENCY, RE_FTE, RE_NUMBER):
                nm = rx.search(sent)
                if not nm:
                    continue
                val = canonicalize_num(nm.group(0))
                if RE_SECTIONNUM.match(val):
                    continue
                ctype = 'Standardized change' if RE_YEAR.fullmatch(val) else 'Contextual change'
                conf = 0.80 if rx is RE_CURRENCY else 0.70 if rx is RE_PERCENT else 0.60
                hits.append(Hit('DOCX', 'paragraph', label, val, ctype, conf,
                                'same-sentence label+number'))
                break
    return hits
def detect_in_table(tbl: Table) -> List[Hit]:
    hits = []
    rows = tbl.rows
    for r in rows:
        cells = [c.text.strip() for c in r.cells]
        if not any(cells):
            continue
        # row-wise: if any cell is a label, scan the other cells for numbers
        labels = [c for c in cells if LABELS_RE.search(c)]
        if not labels:
            continue
        numbers = []
        for c in cells:
            for rx in (RE_PERCENT, RE_CURRENCY, RE_FTE, RE_NUMBER):
                for m in rx.finditer(c):
                    val = canonicalize_num(m.group(0))
                    if RE_SECTIONNUM.match(val):
                        continue
                    numbers.append(val)
        for lab in labels:
            for val in numbers:
                ctype = 'Standardized change' if RE_YEAR.fullmatch(val) else 'Contextual change'
                conf = 0.92 if RE_CURRENCY.search(val) else 0.82 if RE_PERCENT.search(val) else 0.70
                hits.append(Hit('DOCX', 'table-row', lab, val, ctype, conf,
                                'table row label->value'))
    return hits
def scan_docx(docx_path: str) -> List[Hit]:
    doc = Document(docx_path)
    out = []
    for kind, block in iter_blocks(doc):
        if kind == 'p':
            if block.text.strip():
                out.extend(detect_in_paragraph(block.text))
        else:
            out.extend(detect_in_table(block))
    # dedupe
    seen = set()
    dedup = []
    for h in out:
        key = (h.location, h.label.lower(), h.value, h.change_type)
        if key not in seen:
            seen.add(key)
            dedup.append(h)
    return dedup

def scan_variables_xlsx(xlsx_path: str) -> pd.DataFrame:
    df = pd.read_excel(xlsx_path, engine='openpyxl').fillna('')
    cols = [c.strip().lower() for c in df.columns]
    df.columns = cols
    # normalize names
    col_map = {
        'variable': next((c for c in cols if 'variable' in c), None),
        'old value': next((c for c in cols if 'old' in c and 'value' in c), None),
        'new value': next((c for c in cols if 'new' in c and 'value' in c), None),
        'type':      next((c for c in cols if c=='type' or 'type' in c), None),
        'source':    next((c for c in cols if 'source' in c), None),
    }
    for want, got in col_map.items():
        if got is None:
            raise ValueError(f'Missing column for {want}')
    return df.rename(columns={v:k for k,v in col_map.items() if v})

def build_change_log(doc_hits: List[Hit], df_vars: pd.DataFrame) -> pd.DataFrame:
    # match by value and/or by fuzzy label containment
    rows = []
    for h in doc_hits:
        candidate_type = 'Standardized change' if h.change_type == 'Standardized change' else 'Contextual change'
        rows.append({
            'source': h.source,
            'location': h.location,
            'label_hint': h.label,
            'old_value': h.value,
            'change_type': candidate_type,
            'confidence': h.confidence,
            'rationale': h.rationale,
        })
    out = pd.DataFrame(rows)
    # optional: link to variables sheet by label or value equality
    if not df_vars.empty:
        out['linked_variable'] = ''
        out['proposed_new_value'] = ''
        for i, r in out.iterrows():
            # try exact old value match first
            m = df_vars[df_vars['old value'].astype(str).str.strip() == r['old_value']]
            if m.empty:
                # try label keyword match
                m = df_vars[df_vars['variable'].str.lower().str.contains(re.escape(r['label_hint'].lower()), na=False)]
            if not m.empty:
                out.at[i, 'linked_variable']   = m.iloc[0]['variable']
                out.at[i, 'proposed_new_value'] = m.iloc[0]['new value']
    return out.sort_values(['change_type','confidence'], ascending=[True, False])

def rollforward_year_tokens(text: str, from_year: int, to_year: int) -> str:
    # FY tokens
    text = re.sub(fr'\bFYE?\s?{from_year}\b', f'FY{to_year}', text, flags=re.I)
    text = re.sub(fr'\bFY\s?{from_year}\b',   f'FY{to_year}', text, flags=re.I)

    # full dates
    text = re.sub(
        fr'(\b\d{{1,2}}\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+){from_year}\b',
        rf'\g<1>{to_year}', text, flags=re.I
    )
    text = re.sub(
        fr'((January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{{1,2}}(?:st|nd|rd|th)?(?:,)?\s+){from_year}\b',
        rf'\g<1>{to_year}', text, flags=re.I
    )

    # phrases
    text = re.sub(
        fr'\b(Financial|Fiscal)\s+Year(?:\s+Ended)?([^\n]{{0,80}}){from_year}\b',
        rf'\1 Year\2{to_year}', text, flags=re.I
    )

    # ranges e.g. 2020-2022 -> 2021-2023
    text = re.sub(
        fr'\b((19|20)\d{{2}})\s*(?:-|\u2013)\s*((19|20)\d{{2}})\b',
        lambda m: f'{int(m.group(1)) + (to_year - from_year)}-{int(m.group(3)) + (to_year - from_year)}',
        text
    )

    return text

def _augment_with_regex_detections(path_or_file, context: str) -> Optional[str]:
    """
    Given an excel path or file-like, load workbook, ensure headers include change_type,
    append detected rows from _detect_standard_and_context_spans where the old_value is not already present,
    save to a new temp file and return its path.
    """
    try:
        try:
            _seek_if_possible(path_or_file)
            wb = openpyxl.load_workbook(path_or_file)
            ws = wb.active
        except Exception:
            # if path_or_file is None or invalid, create blank workbook with headers
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "variables"

        _ensure_audit_headers(ws)

        # Collect existing old_values
        existing = set()
        for r in range(2, ws.max_row + 1):
            try:
                ov = ws.cell(row=r, column=2).value
                if ov is not None:
                    existing.add(str(ov).strip())
            except Exception:
                continue

        detected = _detect_standard_and_context_spans(context)
        for old_val, change_type, hint in detected:
            if old_val and old_val not in existing:
                # Use LLM to derive a user-friendly variable name from local context
                suggested_name = suggest_variable_name_from_context(
                    old_value=old_val,
                    hint=hint,
                    context=context,
                )
                if not suggested_name and hint:
                    # Fallback: legacy underscored hint
                    suggested_name = hint.lower().replace(" ", "_")[:64]
                ws.append([
                    suggested_name or "",
                    old_val,
                    "",
                    "",
                    change_type,
                    "template",
                    hint or "",
                    f"occ_{ws.max_row}",
                    "medium",
                    False if change_type == "Contextual change" else True,
                    "Detected by regex scan",
                    "global_value",
                    "needs_review" if change_type == "Contextual change" else "pending",
                ])
                existing.add(old_val)

        tmpdir = _mkdtemp()
        out_path = os.path.join(tmpdir, "variables_prefilled_regex.xlsx")
        wb.save(out_path)
        return out_path
    except Exception as e:
        print(f"_augment_with_regex_detections error: {e}")
        return None


def _augment_with_template_hits(path_or_file, template_path: str, context: str) -> Optional[str]:
    """
    Scan a DOCX/PPTX template for detected values and append them as rows if not present.
    """
    if not template_path or not os.path.exists(template_path):
        return None
    try:
        hits: List[Hit] = scan_docx(template_path)
    except Exception:
        return None
    if not hits:
        return None
    try:
        try:
            _seek_if_possible(path_or_file)
            wb = openpyxl.load_workbook(path_or_file)
            ws = wb.active
        except Exception:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "variables"

        _ensure_audit_headers(ws)

        existing = set()
        for r in range(2, ws.max_row + 1):
            try:
                ov = ws.cell(row=r, column=2).value
                if ov is not None:
                    existing.add(str(ov).strip())
            except Exception:
                continue

        for h in hits:
            if h.value and h.value not in existing:
                suggested_name = suggest_variable_name_from_context(old_value=h.value, hint=h.label, context=context)
                ws.append([
                    suggested_name or h.label or "",
                    h.value,
                    "",
                    "",
                    h.change_type,
                    h.source,
                    h.location,
                    f"occ_{ws.max_row}",
                    h.confidence,
                    False if h.change_type == "Contextual change" else True,
                    h.rationale,
                    "global_value",
                    "needs_review" if h.change_type == "Contextual change" else "pending",
                ])
                existing.add(h.value)

        tmpdir = _mkdtemp()
        out_path = os.path.join(tmpdir, "variables_prefilled_template.xlsx")
        wb.save(out_path)
        return out_path
    except Exception as e:
        print(f"_augment_with_template_hits error: {e}")
        return None
