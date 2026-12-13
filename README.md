# TP Local File Updater — roll transfer-pricing reports forward a year

Transfer-pricing "local files" are long reports that must be refreshed every year: new fiscal year, new financials, new benchmark figures — but the same structure. This tool finds what needs to change, lets an advisor review it in a sheet, and regenerates the document and its branded PowerPoint summary.

## How it works

1. **Detect variables.** An LLM proposes the values that change year over year. Regex detectors add two classes it tends to miss:
   - *standardized changes* — years and fiscal-year patterns ("FY2023", "Financial Year Ended 31 December 2023")
   - *contextual changes* — figures near known labels (net turnover, median, FTE, Berry ratio, percentages, euro amounts)
2. **Review.** Detected variables go into a sheet with a `change_type` column so an advisor can check and edit them.
3. **Generate.** The reviewed values fill the document and a branded deck.

## Design choices

- **LLM + rules, merged without duplicates.** The LLM finds context; regex guarantees the boring-but-critical dates are never missed.
- **The `.pptx` template is the single source of truth** for slides (see `docs/architecture/ppt_template_source_of_truth.md`). HTML is only used for previews, so generated decks stay fully editable.
- **Human in the loop** before anything client-facing is produced.

## Tech stack

Python · FastAPI · python-pptx · Azure OpenAI · Next.js · pytest · Playwright

## Run locally

```bash
cp .env.example .env           # Azure OpenAI settings
cd backend && pip install -r requirements.txt && uvicorn app.main:app --reload
cd frontend && npm install && npm run dev
```

A PowerPoint template is expected at `backend/app/assets/templates/company_client_template.pptx` (not included).

## How I built it

I sat with transfer-pricing advisors to list which numbers actually change each year, then combined LLM extraction with targeted regex so recall on dates and key figures is close to complete. Built with AI coding agents, with end-to-end tests covering the full update flow.
