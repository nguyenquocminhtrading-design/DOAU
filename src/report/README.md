# `src/report/` — DOAU Report Pipeline Modules

Monthly reporting modules orchestrated by [`run.py`](../../run.py) at the repository root.

## Core Modules

| Module | Purpose |
| :--- | :--- |
| `paths.py` | Canonical per-period directory & filename resolver (`01_raw_drop`, `02_inputs`, `03_audit_check`, `04_reports`, `logs`) incl. `exco_review_md/.json` |
| `prepare_monthly_input.py` | Validates and stages raw monthly Excel files into `02_inputs/<YYYY>/` |
| `convert_raw_fs.py` | Replaces the manual VBA preprocessing: raw 9-sheet FS export → standardized 15-sheet FS input (GP/Sales clean + COGS lookup, AR/AP, Summary/DOAU month column, CF refresh, Excel COM recalc, gates) |
| `input_resolver.py` | Resolves `YYYY-MM` FS, CF, and 2025 reference workbooks |
| `build_viz_workbook.py` | Builds traceable `DOAU_Viz_YYYY-MM.xlsx` and runs Excel COM recalculation |
| `extract_from_viz.py` | Extracts & reconciles `extracted_data.json` strictly from `DOAU_Viz` |
| `generate_cfa_agenda_report.py` | Generates English & Vietnamese CFA-style HTML reports |
| `generate_exco_report.py` | Generates the 15-slide 16:9 Exco HTML and exports native-object PPTX (`export_exco_pptx`) with high-DPI chart PNGs |
| `exco_format.py` | Shared number/HTML formatting helpers for Exco |
| `exco_charts.py` | Inline SVG chart builders + matching `data-chart-spec` Plotly specs (quarterly, monthly, hbar, aging, OPEX, waterfall, cash bridge) |
| `exco_insights.py` | Data-driven headlines and 2–3 bullet FA takeaways per slide from `extracted_data.json` |
| `exco_visual_review.py` | Monthly visual QA loop: per-slide layout metrics, `exco_visual_review.md/.json`, density gate, PPTX structure check |
| `sales_yoy.py` | Prior-year sales history loader (`SALES/DOAU (6).xlsx`): month filter, third-party eligible basis, SKU/customer aggregation, reconciliation; feeds `Sales_Mix_YoY` and `Sales_Top5_Nov` (Top 5 Nov tables for slides 6–7) |
| `plotly_charts.py` | Renders Exco chart specs to high-DPI Plotly PNGs for PPTX (`scale=3`, dynamic axes) |
| `render_playwright.py` | Renders vector PDFs (CFA) and per-page/slide PNGs via Playwright Chromium with overflow/overlap checks |
| `chart_assets.py` | Exports standalone editable SVGs from generated HTML |
| `diagnostics.py` | Structured logging and `preflight_check_YYYY-MM.md` generation |

## Exco monthly flow (`run.py --period YYYY-MM --format exco`)

`generate_exco_report` → `export_inline_chart_svgs` → `render_multi_page_report(exco_mode=True, export_pdf=False)` → `review_exco_visuals` (gate) → `export_exco_pptx` → `check_pptx_structure` → `record_pptx_check`.

Artifacts in `04_reports/YYYY-MM/`: `DOAU_Exco_Report_YYYY-MM.html/.pptx`, `rendered_pages/exco_slide_01..15.png`, `chart_assets/*.svg`, `plotly_charts/*.png`, `exco_visual_review.md/.json`.

## Running Tests

```powershell
python -m pytest src\report\tests -q
```
