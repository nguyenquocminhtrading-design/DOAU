# `src/report/` — DOAU Report Pipeline Modules

Monthly reporting modules orchestrated by [`run.py`](../../run.py) at the repository root.

## Core Modules

| Module | Purpose |
| :--- | :--- |
| `paths.py` | Canonical per-period directory & filename resolver (`01_raw_drop`, `02_inputs`, `03_audit_check`, `04_reports`, `logs`) |
| `prepare_monthly_input.py` | Validates and stages raw monthly Excel files into `02_inputs/<YYYY>/` |
| `input_resolver.py` | Resolves `YYYY-MM` FS, CF, and 2025 reference workbooks |
| `build_viz_workbook.py` | Builds traceable `DOAU_Viz_YYYY-MM.xlsx` and runs Excel COM recalculation |
| `extract_from_viz.py` | Extracts & reconciles `extracted_data.json` strictly from `DOAU_Viz` |
| `generate_cfa_agenda_report.py` | Generates English & Vietnamese CFA-style HTML reports |
| `generate_exco_report.py` | Generates 16:9 Exco HTML and exports native-chart PPTX (`export_exco_pptx`) |
| `build_exco_master_candidate.py` | Builds the 16-slide `2026-11` Exco master candidate HTML with `data-chart-spec` metadata |
| `render_playwright.py` | Renders vector PDFs and per-page PNGs via Playwright Chromium |
| `chart_assets.py` | Exports standalone editable SVGs from generated HTML |
| `diagnostics.py` | Structured logging and `preflight_check_YYYY-MM.md` generation |

## Running Tests

```powershell
python -m pytest src\report\tests -q
```
