# DOAU / Dan On Foods Group – Management & Equity Research Report Suite

## 1. Executive Overview

This suite produces the official, institutional **10-Page CFA-Style Management & Equity Research Report** for **DOAU (Dan On Foods / Dan-D-Pak)**, as of October 2026 (10M-2026).
The design strictly follows institutional CFA Institute visual standards:
- **Two-Column Grid**: Left 31.5% (Quantitative figures, charts, KPI cards, tables) & Right 66% (Executive narratives, strategic analyses).
- **Brand Palette**: Deep Corporate Red (`#a30008`), Slate Grey (`#6e7073`), high-contrast dark text (`#1e293b`), and white backgrounds.
- **Large Typography**: Enhanced font sizing across all pages (+2.5pt to +3pt) with 10–13.5pt bold chart and data labels.
- **Automated Chromium Pipeline**: Playwright Chromium renders pixel-perfect high-resolution PNGs and vector print-ready A4 PDFs.

---

## 2. Report Architecture & 10-Page Agenda Mapping

| Page | Title & Section | Visual Components (Left Column) | Analytical Content (Right Column) |
| :---: | :--- | :--- | :--- |
| **01** | **Company Introduction & Corporate Profile** | Dan On Foods MP3 aerial campus banner, Fresno & MP3 factory photo, corporate highlights card (\$6.33M assets). | Corporate mission, history (est. 1989), 487 SKUs, 40 wholesale accounts, and expanded Three-Pillar Transformation Strategy. |
| **02** | **Report Agenda & Navigation Index** | Dan-D-Pak logo, executive navigation index for Sections I to IV with page numbers. | Methodological note on data integrity and CFA standards compliance. |
| **03** | **Executive Summary & Action Plans** | 4 Key KPI cards (\$1,250k valuation, Overweight rating, \$10.08M rev, \$276k cash), core indicator table, strategic action priorities. | Executive synthesis, top-line recovery, OPEX containment, and 3 management action plans. |
| **04** | **Sales Report: YTD Performance Update** | Monthly revenue trend bar chart (Jan - Oct 2026), monthly growth summary table. | 3 operational phases (Q1 Baseline, Summer Trough, Q3/Q4 Resurgence) with structured bullet points and commercial commentary. |
| **05** | **Financial Report: Sep vs Oct Comparative** | MoM comparative statement table with variance column, YTD revenue run-rate vs 2025 table. | Variance analysis on revenue (-4.6%), COGS, OPEX discipline, and YTD performance. |
| **06** | **Margin Analysis, P&L & Adjusted EBITDA** | EBITDA & Operating Income bridge chart (GP -> Admin -> Sales -> NOI -> EBITDA), margin structure table. | Gross margin compression (-6.5%), factory overhead allocations, EBITDA normalization, and pathway to break-even. |
| **07** | **Top Customer & Top Items (SKU) Analysis** | Enlarged Customer Revenue Distribution donut chart with extra-bold % and values, Top 5 SKU contribution table. | Concentration across 4 primary clients (Falcon, DOF, Wal-Mart, Dollarama) and 80/20 Pareto SKU dynamics. |
| **08** | **Inventory Analysis & Warehouse Optimization** | Top 6 Inventory asset value SKUs table, inventory category breakdown table (\$3.61M total). | Carrying cost dynamics, DSI (95 days), SKU de-proliferation, and $500k liquidation plan. |
| **09** | **Balance Sheet Analysis (AR & AP Agings)** | Trade AR aging distribution bar chart (Current, 1-30d, 31-60d, 61-90d, >90d), balance sheet capital structure table. | Working capital surplus (\$3.52M), AR collectability analysis (\$1,738k in prime buckets), and supplier AP terms. |
| **10** | **Capex, Fixed Assets & Cash Flows** | Fixed assets and depreciation schedule table (\$834k net), indirect cash flow statement summary table. | Infrastructure capex (optical sorting, cold storage), CFO/CFI/CFF dynamics, closing cash (\$276k), and disclosures. |

---

## 3. Directory Layout & Core Modules

```
DOAU/
├── README.md                                  # Trang chủ & bảng điều hướng chính
├── run.py                                     # Master end-to-end pipeline orchestration
├── docs/                                      # Tài liệu kỹ thuật & quy trình chuẩn (01 -> 04)
│   ├── 01_INPUT_STANDARDS.md                  # Chuẩn đặt tên & cấu trúc 8 sheet đầu vào
│   ├── 02_DATA_DETECTION_AND_SHEET_GUIDE.md   # Cơ chế detect số liệu & mapping từng sheet
│   ├── 03_CHART_DATA_SOURCES.md               # Master mapping 3 tầng cho toàn bộ biểu đồ 9 trang
│   └── 04_RISK_ASSESSMENT_AND_OPTIMIZATION.md # Ma trận rủi ro & đề xuất tối ưu đầu vào
├── 01_raw_drop/                               # Thả file Excel thô hàng tháng (YYYY-MM/)
├── 02_inputs/                                 # Input chuẩn hóa (YYYY/YYYY-MM_FS.xlsx)
├── 03_audit_check/                            # DOAU_Viz_YYYY-MM.xlsx & extracted_data.json
├── 04_reports/                                # Báo cáo HTML, Vector PDF & rendered_pages/*.png
├── logs/                                      # Nhật ký chạy pipeline (<YYYY-MM>_pipeline.log)
├── templates/                                 # Template chuẩn (.xlsx) & tài nguyên thiết kế
├── 99_archive/                                # Lưu trữ file cũ & template .xlsm lỗi thời
└── src/
    ├── excel-vba/                             # Legacy / helper VBA macros
    └── report/
        ├── assets/                            # Official brand logos, factory photos, banners
        ├── paths.py                           # Quản lý đường dẫn chuẩn theo kỳ báo cáo
        ├── prepare_monthly_input.py           # Chuẩn hóa & quét lỗi đầu vào
        ├── input_resolver.py                  # Deterministic period & input file resolver
        ├── build_viz_workbook.py              # Builds traceable Viz workbook & Excel COM recalc
        ├── extract_from_viz.py                # Extracts & reconciles JSON strictly from Viz workbook
        ├── generate_cfa_agenda_report.py      # Production generator for the 9-page HTML report
        └── render_playwright.py               # Playwright Chromium runner (PNGs, overflow check, PDF)
```

---

## 4. Execution Workflow

```powershell
# 1. Kiểm tra trước file đầu vào (tùy chọn)
python -m src.report.prepare_monthly_input --period 2026-11 --dry-run

# 2. Chạy toàn bộ pipeline (Resolve Inputs → Build & Recalc DOAU_Viz → Extract & Reconcile → Render HTML/PDF/PNGs)
python run.py --period 2026-11
```

Outputs:
- `03_audit_check/<YYYY-MM>/DOAU_Viz_<YYYY-MM>.xlsx`
- `03_audit_check/<YYYY-MM>/extracted_data.json`
- `04_reports/<YYYY-MM>/DOAU_Management_Report_<YYYY-MM>.pdf`
- `04_reports/<YYYY-MM>/rendered_pages/page_01.png` ... `page_09.png`

---

## 5. Documentation Hub (`docs/`)

| Thứ tự | Tài liệu | Nội dung chính |
| :---: | :--- | :--- |
| **01** | [01_INPUT_STANDARDS.md](docs/01_INPUT_STANDARDS.md) | Quy tắc đặt tên file, cấu trúc 8 sheet cốt lõi và kiểm tra lỗi trước khi chạy. |
| **02** | [02_DATA_DETECTION_AND_SHEET_GUIDE.md](docs/02_DATA_DETECTION_AND_SHEET_GUIDE.md) | Giải thích chi tiết cơ chế detect số liệu và mapping của từng sheet trong `*_FS.xlsx`. |
| **03** | [03_CHART_DATA_SOURCES.md](docs/03_CHART_DATA_SOURCES.md) | Truy vết 3 tầng (`PDF Chart → JSON Key → DOAU_Viz → Source Sheet`) cho cả 9 trang báo cáo. |
| **04** | [04_RISK_ASSESSMENT_AND_OPTIMIZATION.md](docs/04_RISK_ASSESSMENT_AND_OPTIMIZATION.md) | Đánh giá rủi ro toàn dây chuyền (4 tầng) và đề xuất tối ưu quy trình đầu vào. |
