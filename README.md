# DOAU / Dan On Foods Group – Monthly Financial & Exco Report Suite

Automated, traceable reporting pipeline for **DOAU (Dan On Foods / Dan-D-Pak)**. Every figure is traced from monthly Excel inputs through an auditable intermediate workbook (`DOAU_Viz_YYYY-MM.xlsx`) and JSON (`extracted_data.json`) into **CFA-style Management Reports** (EN/VI HTML & PDF) and **16:9 Exco Presentations** (15-slide HTML, slide PNGs, and native-object PowerPoint `.pptx` with Plotly chart images).

---

## 0. Raw FS → Standardized FS Converter (Python replaces VBA)

For a raw accounting export (9 sheets: `PL`, `PL YTD ...`, `BS`, `Inventory adjust`, `INV`, `AR Aging`, `AP Aging`, `GP`, `Sales by cust`), convert it directly into the step-2 input workbook with:

```powershell
# 1) Validate raw numbers without writing anything
python -m src.report.convert_raw_fs --raw "01_raw_drop\2026-11\FS DOAU Nov 26 Adjusted.xlsx" --period 2026-11 --dry-run

# 2) Stage to a new workbook + run validation gates (writes conversion report beside output)
python -m src.report.convert_raw_fs --raw "01_raw_drop\2026-11\FS DOAU Nov 26 Adjusted.xlsx" --template "02_inputs\2026\2026-11_FS.xlsx" --period 2026-11 --out "tmp\raw_fs_conversion_2026-11\2026-11_FS.xlsx"

# 3) Promote atomically to 02_inputs (backs up the previous FS to 99_archive/inputs first)
python -m src.report.convert_raw_fs --raw "01_raw_drop\2026-11\FS DOAU Nov 26 Adjusted.xlsx" --template "02_inputs\2026\2026-11_FS.xlsx" --period 2026-11 --to-inputs
```

What it replaces/repairs vs the old manual VBA: keeps all GP detail rows (406/406 for 2026-11, not 381), canonical `Type|dd/mm/yyyy|Num|Memo` key on both GP and Sales, COGS lookup by key + `Account == "Cost of Goods Sold"` using `Debit - Credit` (not Balance), duplicate-key COGS allocation, `Summary`/`DOAU <year>` month column from the row map in `src/excel-vba/DOAU _v3.vb`, and CF YTD/closing refresh. Excel COM (`DispatchEx`) recalculates formulas so cached values are available for the pipeline.

---

## 1. Monthly Quickstart (Quy trình chạy hàng tháng)

For each new reporting month `YYYY-MM` (e.g. `2026-12`):

```powershell
# Step 1: Drop raw monthly Excel files into 01_raw_drop/YYYY-MM/
#         then validate & stage into 02_inputs/YYYY/
python -m src.report.prepare_monthly_input --period YYYY-MM --dry-run
python -m src.report.prepare_monthly_input --period YYYY-MM

# Step 2: Run the full traceable pipeline
python run.py --period YYYY-MM --format all
```

### Runbook for the current period (2026-11)

The active source workbook is:

`01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx`

Sync it to `02_inputs` before running (verify the hash matches):

```powershell
Copy-Item "01_raw_drop\2026-11\Copy of FS DOAU Nov 26 Adjusted.xlsx" "02_inputs\2026\2026-11_FS.xlsx" -Force
Get-FileHash "01_raw_drop\2026-11\Copy of FS DOAU Nov 26 Adjusted.xlsx","02_inputs\2026\2026-11_FS.xlsx"
```

Run the Exco pipeline for 2026-11:

```powershell
# The FS workbook contains an embedded CF sheet, so no extra CF flag is needed
python run.py --period 2026-11 --format exco
```

`--allow-missing-cf` is a fallback only, for months where there is **no separate CF workbook and no embedded CF sheet** in FS:

```powershell
python run.py --period 2026-11 --format exco --allow-missing-cf
```

Dependencies used by the native PPTX/chart export:

```powershell
python -m pip install plotly "kaleido>=1"
```

Run the AI pilot for one slide (does not overwrite the official deck):

```powershell
python -m src.report.exco_ai_writer --period 2026-11 --slide 3
```

The pilot auto-detects OpenCode CLI through `tools/opencode_writer/run_cli.py`. To force an explicit writer command (or disable AI with an empty `--command`):

```powershell
python -m src.report.exco_ai_writer --period 2026-11 --slide 3 --command python tools\opencode_writer\run_cli.py
python -m src.report.exco_ai_writer --period 2026-11 --slide 3 --command
```

Pilot artifacts are written to `04_reports/2026-11/ai_pilot/` (compiled prompt, facts, layout contract, copy JSON, validation, baseline/AI PNGs, review and manifest).

Run tests:

```powershell
python -m pytest src\report\tests -q
```

### Common `--format` Options

| Command | Outputs Generated in `04_reports/YYYY-MM/` |
| :--- | :--- |
| `python run.py --period YYYY-MM --format cfa` | English & Vietnamese CFA HTML, vector PDFs, page PNGs, and `chart_assets/*.svg` (default) |
| `python run.py --period YYYY-MM --format exco` | 15-slide 16:9 Exco HTML, slide PNGs (`rendered_pages/`), editable chart SVGs, `exco_visual_review.md/.json`, and native-object `.pptx` (20 × 11.25 in). PDF is not exported for Exco. |
| `python run.py --period YYYY-MM --format all` | Both CFA (EN/VI HTML/PDF) and Exco (HTML/PNG/PPTX/review) |

Useful flags:
- `--skip-recalc`: Skip Excel COM recalculation (fast iteration; run without it for final numbers).
- `--allow-missing-cf`: Fallback only when no separate CF workbook exists and FS has no embedded `CF` sheet (cash flow is then marked pending). Not needed when FS already contains `CF`.
- `--debug`: Verbose logging and full tracebacks in `logs/YYYY-MM_pipeline.log`.

---

## 2. Exco PowerPoint Architecture (Chart/Table-First Layout & Monthly Visual Review)

- **Canvas**: 20 × 11.25 in (16:9 widescreen), 15 slides:
  1. Cover · 2. Table of Contents · 3. Executive Summary · 4. Quarterly Run-Rate
  5. Monthly Revenue Trajectory · 6. Sales by SKU (third-party) · 7. Sales by Customer (third-party)
  8. Monthly & YTD P&L · 9. OPEX Deep-Dive · 10. COGS Structure
  11. Inventory Valuation · 12. AR Aging · 13. AP Aging · 14. Cash Flow Snapshot · 15. Thank You
- **Logo**: all Exco slides use the transparent `templates/dan-d-pak-no-bg.png` (RGBA) with no white background/padding; slide 1 carries the logo above the brand title. `src/report/assets/dandpak_logo.png` is synced to the same RGBA file for CFA.
- **YoY & mix support**: `DOAU_Viz_YYYY-MM.xlsx` carries `YoY_Comparison` (2025 monthly P&L, quarterly and cumulative YTD Revenue/GP/EBITDA vs 2026, COGS monthly YoY) and `Sales_Mix_YoY` + `Raw_Sales_2025_Nov` + `Sales_Top5_Nov` (prior-year sales extracted read-only from `SALES/DOAU (6).xlsx` sheet `2025`, SHA-256 recorded in the sheet). Slide 6 (SKU) and slide 7 (Customer) show two **Top 5 tables for Nov prior year vs Nov current year** (third-party eligible sales, ranked by sales, with share % and GM %) on the left, and keep the **mix shift Δ share pp chart** + FA analysis on the right. Slides use third-party eligible sales (Interco=No, COGS!=0, Amount!=0) with Δ share pp and NEW/EXIT/continued status in the full mix data; source coverage vs FS revenue is disclosed on-slide and in the Reconciliation block. If the prior-year sales workbook is absent, the sheet falls back to `MISSING_PRIOR_YEAR_DETAIL` and slides 6–7 show a data-gap note.
- **Native PPTX Primitives** (`src/report/generate_exco_report.py` → `export_exco_pptx`):
  - Text boxes, rounded cards, headers, KPI strips, stat tiles, and tables are generated as native editable PowerPoint shapes/tables from Chromium DOM geometry.
  - Charts tagged with `data-chart-spec` are rendered by Plotly to high-DPI PNGs (`plotly_charts/slide_NN_<kind>_<n>.png`, `scale=3`) with explicit X/Y axes and embedded as pictures at the exact DOM size.
  - Only the brand logo and the cover background (captured with `.cover-content` hidden) are raster images; all cover text (brand, tagline, title, period) are native shapes (no ghost/double text). The cover has no KPI chips (removed per 2026-12-30 redesign).
  - Slide 4 chart shows **Cumulative YTD EBITDA only** (2025 vs 2026); slide 8 chart shows **Revenue & Gross Profit YoY** (EBITDA categories removed); slide 10 COGS table has **5 columns without the Mix column**; slide 15 Thank You carries the factory background image with navy overlay and exports it as a native background picture.
- **Chart/Table-First typography** (matched to the user-approved 2026-11 deck): per-slide font sizes live in `SLIDE_STYLE_VARS` in `generate_exco_report.py`, line-height 1.2, tables full card width with header nowrap, slide 9 FA takeaway sits under the chart in the right column.
- **Embedded fonts**: `export_exco_pptx` embeds `Aptos` + `Aptos Bold` (`src/report/assets/fonts/*.fntdata`, `embedTrueTypeFonts="true"`) so text wraps/renders the same on machines without Aptos installed; runs use run-level `rPr` fonts and exact point line spacing.
- **Monthly visual review gate** (`src/report/exco_visual_review.py`):
  - Renders/screenshots every slide, measures content fill, chart/table visual share, bottom gap, takeaway share, text clipping, overlaps, overflow, chart height and minimum fonts.
  - Writes `04_reports/YYYY-MM/exco_visual_review.md` (summary table + per-slide bullets + FA takeaway + PPTX structural check) and `.json` (machine-readable metrics). Gate thresholds live at the top of the module. FAIL raises and stops the pipeline.
  - Thresholds: content fill ≥ 75%, visual share ≥ 55% on data slides, bottom gap ≤ 8%, takeaway ≤ 22%, clip/overlap/overflow = 0, main chart ≥ 300 px, table font ≥ 11.5 px, bullet font ≥ 13 px.
- **2026-11 regenerated artifacts**:
  - `04_reports/2026-11/DOAU_Exco_Report_2026-11.html` · `.pptx`
  - `04_reports/2026-11/exco_visual_review.md` · `.json`
  - `04_reports/2026-11/rendered_pages/exco_slide_01..15.png`
  - Rebuild: `python run.py --period 2026-11 --format exco` (full pipeline) or stage-by-stage via `generate_exco_report` → `render_multi_page_report(..., export_pdf=False)` → `review_exco_visuals` → `export_exco_pptx` → `check_pptx_structure`.

---

## 3. Directory Layout

```text
DOAU/
├── README.md                                  # Main guide & monthly quickstart
├── run.py                                     # End-to-end monthly pipeline CLI
├── 01_raw_drop/YYYY-MM/                       # Drop raw monthly Excel files here
├── 02_inputs/YYYY/                            # Standardized monthly inputs (YYYY-MM_FS.xlsx, CF.xlsm)
├── 03_audit_check/YYYY-MM/                    # DOAU_Viz_YYYY-MM.xlsx, extracted_data.json, preflight_check
├── 04_reports/YYYY-MM/                        # Exco HTML, PPTX, rendered_pages/, chart_assets/, plotly_charts/, exco_visual_review.md/.json (+ CFA HTML/PDF)
├── logs/                                      # Per-period pipeline logs (<YYYY-MM>_pipeline.log)
├── templates/                                 # Master Excel input template & design assets
├── docs/                                      # Technical standards & data mapping docs (01 -> 04)
├── 99_archive/                                # Backups & superseded report drafts
└── src/report/                                # Pipeline modules & unit tests (pytest)
```

---

## 4. Verification & Tests

```powershell
python -m pytest src\report\tests -q
```

## 5. Documentation Hub (`docs/`)

| Order | Document | Scope |
| :---: | :--- | :--- |
| **01** | [01_INPUT_STANDARDS.md](docs/01_INPUT_STANDARDS.md) | File naming rules, 8 core sheets, and pre-run validation |
| **02** | [02_DATA_DETECTION_AND_SHEET_GUIDE.md](docs/02_DATA_DETECTION_AND_SHEET_GUIDE.md) | Data detection & sheet mapping in `*_FS.xlsx` |
| **03** | [03_CHART_DATA_SOURCES.md](docs/03_CHART_DATA_SOURCES.md) | 3-tier lineage (`Chart -> JSON Key -> DOAU_Viz -> Source Sheet`) |
| **04** | [04_RISK_ASSESSMENT_AND_OPTIMIZATION.md](docs/04_RISK_ASSESSMENT_AND_OPTIMIZATION.md) | 4-layer risk matrix & input optimization |
