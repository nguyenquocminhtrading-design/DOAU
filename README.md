# DOAU / Dan On Foods Group – Monthly Financial & Exco Report Suite

Automated, traceable reporting pipeline for **DOAU (Dan On Foods / Dan-D-Pak)**. Every figure is traced from monthly Excel inputs through an auditable intermediate workbook (`DOAU_Viz_YYYY-MM.xlsx`) and JSON (`extracted_data.json`) into **CFA-style Management Reports** (EN/VI HTML & PDF) and **16:9 Exco Presentations** (HTML, PDF, and editable native-chart PowerPoint `.pptx`).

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

### Common `--format` Options

| Command | Outputs Generated in `04_reports/YYYY-MM/` |
| :--- | :--- |
| `python run.py --period YYYY-MM --format cfa` | English & Vietnamese CFA HTML, vector PDFs, page PNGs, and `chart_assets/*.svg` (default) |
| `python run.py --period YYYY-MM --format exco` | 16:9 Exco HTML, vector PDF, slide PNGs, and native-object PowerPoint `.pptx` (20 × 11.25 in) |
| `python run.py --period YYYY-MM --format all` | Both CFA (EN/VI) and Exco (HTML/PDF/PPTX) |

Useful flags:
- `--skip-recalc`: Skip Excel COM recalculation (fast iteration; run without it for final numbers).
- `--allow-missing-cf`: Proceed if `YYYY-MM_CF.xlsm` is not yet ready.
- `--debug`: Verbose logging and full tracebacks in `logs/YYYY-MM_pipeline.log`.

---

## 2. Exco PowerPoint Architecture (Native Charts & Layout)

- **Canvas**: 20 × 11.25 in (16:9 widescreen).
- **Native PPTX Primitives** (`src/report/generate_exco_report.py` → `export_exco_pptx`):
  - Text boxes, rounded cards, headers, and tables are generated as native editable PowerPoint shapes/tables from Chromium DOM geometry.
  - Charts tagged with `data-chart-spec` are built as **native PowerPoint charts** (`ppt/charts/chart*.xml`: `COLUMN_CLUSTERED` / `BAR_CLUSTERED`) or **native vector waterfall shapes** (e.g., P&L bridge), rather than full-slide or chart screenshots.
  - Only small brand logos (`exco-logo`) and cover background artwork use PNG assets.
- **2026-11 Canonical Master Candidate**:
  - `04_reports/2026-11/DOAU_Exco_Report_2026-11_master_candidate.html`
  - `04_reports/2026-11/DOAU_Exco_Report_2026-11_master_candidate.pptx`
  - Rebuild command (2026-11 16-slide master candidate):
    ```powershell
    python -m src.report.build_exco_master_candidate
    python -c "from src.report.generate_exco_report import export_exco_pptx; from src.report.build_exco_master_candidate import OUTPUT_HTML, OUTPUT_PPTX; export_exco_pptx(str(OUTPUT_HTML.parent), str(OUTPUT_PPTX), html_path=str(OUTPUT_HTML))"
    ```

---

## 3. Directory Layout

```text
DOAU/
├── README.md                                  # Main guide & monthly quickstart
├── run.py                                     # End-to-end monthly pipeline CLI
├── 01_raw_drop/YYYY-MM/                       # Drop raw monthly Excel files here
├── 02_inputs/YYYY/                            # Standardized monthly inputs (YYYY-MM_FS.xlsx, CF.xlsm)
├── 03_audit_check/YYYY-MM/                    # DOAU_Viz_YYYY-MM.xlsx, extracted_data.json, preflight_check
├── 04_reports/YYYY-MM/                        # Final HTML, PDF, PPTX, rendered_pages/, chart_assets/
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
