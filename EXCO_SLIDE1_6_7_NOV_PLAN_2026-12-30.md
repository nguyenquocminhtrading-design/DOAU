# MASTER PLAN (Rev 3) — Bỏ 3 KPI chip ở Cover (Slide 1) + tách Slide 6 & Slide 7 thành 2 bảng Top 5 tháng 11/2025 vs 11/2026

> **Ngày:** 2026-12-30
> **Owner / Agent:** OpenCode agent (plan mode — chưa sửa code)
> **Status:** APPROVED & IMPLEMENTED — user duyệt plan và yêu cầu chạy (2026-12-30)
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Branch hiện tại:** `feature/exco-yoy-mix-redesign` (4 commits gần nhất: logo, YoY/mix, cash flow snapshot, Nov 2025 mix từ `SALES/DOAU (6).xlsx`)
> **Phạm vi:** Slide 1 (Cover) + Slide 6 (Sales by SKU) + Slide 7 (Sales by Customer) + data layer Top 5 tháng 11 vào `DOAU_Viz_2026-11.xlsx`
> **Phân loại:** High-risk = Yes (số liệu bán hàng/Exco) → cần independent audit + user sign-off trước khi merge/phát hành.
> **Rev 2 (2026-12-30):** User chốt **không dùng lũy kế YTD** — chỉ so **tháng 11/2025 vs tháng 11/2026**; giữ nguyên chart bên phải.
> **Rev 3 (2026-12-30):** Bổ sung **Slide 7 (Customers)** tương tự Slide 6 — 2 bảng Top 5 khách hàng lớn nhất tháng 11/2025 vs 11/2026, **giữ nguyên chart bên phải**; số liệu đã có sẵn trong `Sales_Mix_YoY` (không cần nguồn mới).
> **Rev 4 (2026-12-30 — DONE / implemented trên `feature/exco-yoy-mix-redesign`):**
> - Slide 1: bỏ 3 KPI chip khỏi `_slide_cover` + CSS + PPTX export; PPTX cover còn 2 pictures + 4 text shapes = 6 shapes.
> - Slide 6: 2 bảng Top 5 SKUs — Nov 2025 & Nov 2026 (Third-Party Eligible) cột `# | Product / SKU | Sales | Share % | GM %`; giữ nguyên chart `SKU Mix Shift — Δ share (pp)` + Internal FA Analysis; footnote nêu rõ Tables vs Chart, source, basis, coverage.
> - Slide 7: 2 bảng Top 5 Customers — Nov 2025 & Nov 2026; giữ nguyên chart `Customer Mix Shift — Δ share (pp)` + Internal FA Analysis.
> - Viz: thêm sheet `Sales_Top5_Nov` (metadata + 4 bảng Top 5 SKU/Customer 2025/2026 + TOTAL, live link sang `Sales_Mix_YoY`); `12M_Check` thêm 8 check Top 5 (tất cả PASS); `Audit_Log` thêm 4 entry `sales_top5_*`; `Figure_Calc` thêm `EXCO-S6-T05` & `EXCO-S7-T05`; `extracted_data.json` có `sales_top5_nov` (available=true) + `data_quality.sales_top5_nov_available=true`.
> - Verification: `python run.py --period 2026-11 --format exco` PASS (OK=10/WARN=0/MISSING=0/ERROR=0); `exco_visual_review.json` gate PASS 0 FAIL / 0 WARN (slide 1 PASS; slide 6 fill 76.5% / visual 55.4% / chart 324px; slide 7 fill 76.5% / visual 55.7% / chart 327px); PPTX structural check PASS; `pytest src\report\tests -q` 78 passed; source `SALES/DOAU (6).xlsx` untouched (SHA `1a926d69...53c7`).
> - Independent audit R1 (`hub-reviewer` fresh context): R1-M1/R1-L1/R1-L2/R1-L3 all fixed — visual review cover branch now FAILs on `.cover-chip`/KPI text and PPTX check enforces 4 text shapes / 6 total shapes; stale `.cover-chip` selector removed from `render_playwright.py`; extractor gates 8 `12M_Check` Top 5 statuses (col D) and checks per-rank name/share/GM vs `Sales_Mix_YoY`; added tests for cover chip rejection, Viz `Sales_Top5_Nov`/`12M_Check`/`Figure_Calc`/`Audit_Log` and extractor gate.
> - Independent audit R2 (delta, same reviewer): R2-M1 (double-escaped `\b`/`\s` in `METRICS_JS` detect regex) fixed to single backslashes + regression test `test_cover_kpi_js_regex_uses_single_backslash_escapes`; verified JS regex matches all 3 chip patterns (node: true/true/true/false) and pipeline visual review still PASS. No R3 per stop rule (single-line fix, no scope/T2 surface change). Human sign-off still required before merge/ship.

---

## 1. Yêu cầu của user & cách hiểu

1. **Slide 1 (Cover):** bỏ hoàn toàn **3 KPI chip** đang hiển thị: `Revenue $2.60M | +91.4% MoM`, `GM -2.8%`, `YTD EBITDA ($1.57M)`.
2. **Slide 6 (Sales by SKU):** tách phần bảng bên trái thành **2 bảng Top 5**:
   - Bảng 1: **Top 5 SKU bán nhiều nhất tháng 11/2025** (Nov 2025, third-party eligible).
   - Bảng 2: **Top 5 SKU bán nhiều nhất tháng 11/2026** (Nov 2026, third-party eligible).
   - **Giữ nguyên chart bên phải** hiện tại: `SKU Mix Shift — Δ share (pp)` + card `Internal FA Analysis`.
3. **Slide 7 (Sales by Customer):** tách phần bảng bên trái thành **2 bảng Top 5 khách hàng lớn nhất**:
   - Bảng 1: **Top 5 Customers — Nov 2025** (Nov 2025, third-party eligible).
   - Bảng 2: **Top 5 Customers — Nov 2026** (Nov 2026, third-party eligible).
   - **Giữ nguyên chart bên phải** hiện tại: `Customer Mix Shift — Δ share (pp)` + card `Internal FA Analysis`.
4. **Bảng dữ liệu phải nằm trong `DOAU_Viz_2026-11.xlsx`**: thêm block Top 5 tháng 11 (SKU 2025/2026 + Customer 2025/2026) + reconcile/audit vào Viz và extract vào `extracted_data.json`.

### Đã chốt / giả định
| ID | Vấn đề | Chốt |
| :-: | :--- | :--- |
| Q1 | Kỳ dữ liệu | **Tháng 11/2025 vs tháng 11/2026** (không lũy kế) — đã có sẵn trong `Sales_Mix_YoY` / `Raw_Sales_2025_Nov` |
| Q2 | Chart bên phải Slide 6 | **Giữ nguyên** chart `SKU Mix Shift — Δ share (pp)` tháng 11 + Internal FA Analysis |
| Q3 | Slide 7 (Customer) | **Làm tương tự Slide 6**: 2 bảng Top 5 khách hàng tháng 11/2025 vs 11/2026; **giữ nguyên** chart `Customer Mix Shift — Δ share (pp)` bên phải + Internal FA Analysis |
| Q4 | Basis | Giữ nguyên basis mix hiện tại: third-party eligible sales (`Interco=No`, `COGS!=0`, `Amount!=0`, `Type` Invoice/Credit Memo; không dùng cột `GM` nguồn; `GP = Amount − COGS`); share = % tổng eligible tháng 11 từng năm; GM% = GP / Sales |

---

## 2. Hiện trạng & dữ liệu đã kiểm tra (2026-12-30)

### 2.1 Slide 1 — Cover hiện tại
- `generate_exco_report._slide_cover` (quanh dòng 500–540) dựng: logo trong suốt `cover-logo` + `cover-brand` + `cover-tagline` + `cover-divider` + `cover-title` + `cover-period` + **`cover-chips`** (3 chip KPI).
- CSS `.cover-chips` / `.cover-chip` trong `EXCO_CSS`.
- PPTX export: `_EXTRACT_JS` thu `.cover-chip` vào `data["cover"]`; nhánh cover trong `export_exco_pptx` vẽ mỗi chip thành shape bo góc + textbox.
- Test hiện tại: `test_exco_pptx_export.py` expects `cover_pictures == 2`, `cover_text_shapes == 7`, `cover_shapes == 12`; `exco_visual_review.check_pptx_structure()` còn check `chips >= 3`; test khác check cover text `Revenue`+`MoM` xuất hiện.

### 2.2 Slide 6 — Sales by SKU hiện tại
- Bảng trái: `Top 8 SKUs — Sales Mix (Nov 2025 vs Nov 2026)` (6 cột: SKU, Sales 2025, Sales 2026, Share 2025, Share 2026, Δ Share pp) — lấy từ `sales_mix_yoy.items`.
- Chart phải: `SKU Mix Shift — Δ share (pp)` (top movers tháng 11 2025 vs 2026) + `Internal FA Analysis`.

### 2.3 Slide 7 — Sales by Customer hiện tại
- Bảng trái: `Top 8 Customers — Sales Mix (Nov 2025 vs Nov 2026)` (6 cột: Customer, Sales 2025, Sales 2026, Share 2025, Share 2026, Δ Share pp) — lấy từ `sales_mix_yoy.customers`.
- Chart phải: `Customer Mix Shift — Δ share (pp)` (top movers tháng 11 2025 vs 2026) + `Internal FA Analysis`.
- Data: `Sales_Mix_YoY` (READY, Customer Mix YoY 36 dòng union) + `Raw_Sales_2025_Nov` (459 rows) trong `DOAU_Viz_2026-11.xlsx`.

### 2.4 Số liệu Top 5 tháng 11 (đã có sẵn, không cần nguồn mới)

**Nov 2025 — eligible 348 rows / $649.024,35 / 19 customers / 29 SKUs:**

| # | SKU | Nov 2025 Sales | Share | GM % |
| :-: | :--- | ---: | ---: | ---: |
| 1 | Almond, Hickory Smoke 30 x 75g | $117.556,80 | 18,11% | 35,14% |
| 2 | Peanuts, Butter Stock DR Honey Roasted Splits 30 lbs | $113.886,00 | 17,55% | 28,27% |
| 3 | Cashew, Everything Bagel 12x7oz/200g GV | $89.126,40 | 13,73% | 53,07% |
| 4 | Pistachio, Meat DR No Salt 25 lbs | $81.200,00 | 12,51% | 4,61% |
| 5 | Raisin, Japan 28x400g | $44.814,00 | 6,90% | 21,61% |
| | **Top 5 sum** | **$446.583,20** | **68,81%** | |

**Nov 2026 — eligible 116 rows / $2.022.233,97 / 28 customers / 66 SKUs:**

| # | SKU | Nov 2026 Sales | Share | GM % |
| :-: | :--- | ---: | ---: | ---: |
| 1 | Almond, NP EXTRA #1 27/30 Unpasteurized | $895.400,00 | 44,28% | 1,72% |
| 2 | Almond, Raw Carmel Unpasteurised 25lb | $134.750,00 | 6,66% | 18,06% |
| 3 | Cashew, Dry Roasted Salted 25 lbs | $117.705,00 | 5,82% | 10,17% |
| 4 | Almond, Natural Raw 25oz/4 (Great Value) | $75.443,72 | 3,73% | 19,63% |
| 5 | Peanuts, Butter Stock DR NS Hunter Dark Splits 30 lbs | $74.001,90 | 3,66% | 32,93% |
| | **Top 5 sum** | **$1.297.300,62** | **64,15%** | |

**Top 5 khách hàng — Nov 2025** (eligible $649.024,35 / 19 customers):

| # | Customer | Nov 2025 Sales | Share | GM % |
| :-: | :--- | ---: | ---: | ---: |
| 1 | Falcon Trading Co., Inc. & SunRidge Farms | $153.450,60 | 23,64% | 30,15% |
| 2 | Dollarama | $146.587,20 | 22,59% | 32,45% |
| 3 | Walmart Canada Corp. | $89.126,40 | 13,73% | 53,07% |
| 4 | Pockets Chocolates | $81.200,00 | 12,51% | 4,61% |
| 5 | Kobe Bussan | $44.814,00 | 6,90% | 21,61% |
| | **Top 5 sum** | **$515.178,20** | **79,38%** | |

**Top 5 khách hàng — Nov 2026** (eligible $2.022.233,97 / 28 customers):

| # | Customer | Nov 2026 Sales | Share | GM % |
| :-: | :--- | ---: | ---: | ---: |
| 1 | Long An Food Processing Export Joint Stoc | $895.400,00 | 44,28% | 1,72% |
| 2 | Natural Grocers | $168.105,00 | 8,31% | 9,38% |
| 3 | Falcon Trading Co., Inc. & SunRidge Farms | $142.841,10 | 7,06% | 32,27% |
| 4 | Dollarama | $135.046,50 | 6,68% | 20,35% |
| 5 | Yanching | $134.750,00 | 6,66% | 18,06% |
| | **Top 5 sum** | **$1.476.142,60** | **73,00%** | |

- Nguồn: `SALES/DOAU (6).xlsx` sheet `2025` (Month=2025-11, SHA-256 `1a926d69...53c7`, read-only) + `2026-11_FS.xlsx` `Sales by cust` (tháng 11/2026) — đã load trong pipeline; `Sales_Mix_YoY` hiện có đủ 83 SKU + 36 customer union với sales/share/gm từng năm.
- Coverage vs FS: 89,3% (2025) / 77,8% (2026) — giữ note trên slide footnote.
- Lưu ý format tên khách hàng: **giữ nguyên string gốc** trong Viz/slide để trace (vd `Long An Food Processing Export Joint Stoc` — tên trong nguồn đã bị cắt sẵn; KHÔNG tự sửa/thêm chữ "Stock"). Nếu cần rút gọn hiển thị thì dùng CSS ellipsis/line-clamp, không cắt dữ liệu gốc.

---

## 3. Thiết kế chi tiết

### 3.1 Slide 1 — Cover (bỏ 3 KPI chip)
- Bỏ block `<div class="cover-chips">...` và biến `chips`/`chips_html` trong `_slide_cover`; xóa CSS `.cover-chips` / `.cover-chip` không còn dùng.
- Giữ: logo trong suốt (`templates/dan-d-pak-no-bg.png`), brand, tagline, divider, title, period; canh giữa dọc theo `.cover-content`, tinh chỉnh spacing/typography cho cân đối khi không còn chip.
- PPTX export: bỏ nhánh vẽ chips; **không** extract `.cover-chip` nữa.
- Cập nhật `exco_visual_review.check_pptx_structure()`: bỏ điều kiện `chips >= 3`; cover hợp lệ = 1 background picture + 1 logo picture + 4 text shapes.
- Cập nhật test: `cover_pictures == 2`, `cover_text_shapes == 4`, `cover_shapes == 6` (hoặc số shape thực tế sau khi bỏ chip — chốt theo code), test HTML không còn `.cover-chip`/`.cover-chips`, không còn text `Revenue`/`MoM`/`YTD EBITDA` trên slide 1.

### 3.2 Slide 6 — 2 bảng Top 5 SKU tháng 11 + giữ nguyên chart bên phải

**Bố cục:** giữ 2 cột như hiện tại (`left-wide` ~46/54 hoặc tương đương).

- **Cột trái — 2 card bảng xếp trên/dưới:**
  1. `Top 5 SKUs — Nov 2025 (Third-Party Eligible)`
  2. `Top 5 SKUs — Nov 2026 (Third-Party Eligible)`
  - Cột đề xuất: `# | Product / SKU | Sales | Share % | GM %` (5 cột, 5 dòng mỗi bảng). Nếu cột trái chật có thể rút gọn còn `Product / SKU | Sales | Share % | GM %` (bỏ `#`).
  - Font: tiêu đề card ~17,5px như hiện tại; bảng `--th-size:12.5px;--td-size:13.5px` (~13–14px, ≥ gate 11,5px); số căn phải.
  - Hiển thị số dạng `$117.6K` / `18.1%` / `35.1%` (thống nhất toàn deck); không còn `$0K` cho dòng trống.
- **Cột phải — giữ nguyên:**
  - Chart `SKU Mix Shift — Δ share (pp)` dùng `mix_shift_svg` + `sales_mix_yoy.items` (top movers tháng 11, giữ nguyên data/cách vẽ/height/NEW-EXIT hiện tại).
  - `Internal FA Analysis`: có thể thêm 1 bullet nổi bật Top 5 tháng 11 (vd `Almond, NP EXTRA #1` chiếm 44,3% doanh số eligible Nov 2026 vs top 1 Nov 2025 `Almond, Hickory Smoke` 18,1%) — vẫn data-driven, tổng 3 bullet ngắn.
- **Footnote slide 6:** `Tables = Nov 2025 vs Nov 2026 third-party eligible sales; Chart = Nov mix shift; share = % of eligible sales; intercompany and cost = 0 rows excluded; source: DOAU (6).xlsx sheet 2025 (Nov 2025) + 2026-11 FS Sales by cust; coverage vs FS revenue 89.3% / 77.8%.`
- Cập nhật `SLIDE_STYLE_VARS[6]` (nếu cần) để 2 bảng + chart đạt gate: fill ≥75%, font ≥11,5px, không clip/overlap/overflow; giữ chart + analysis card cùng chiều cao.

### 3.3 Slide 7 — 2 bảng Top 5 Customer tháng 11 + giữ nguyên chart bên phải

**Bố cục:** đồng nhất với Slide 6 (2 cột như hiện tại).

- **Cột trái — 2 card bảng xếp trên/dưới:**
  1. `Top 5 Customers — Nov 2025 (Third-Party Eligible)`
  2. `Top 5 Customers — Nov 2026 (Third-Party Eligible)`
  - Cột: `# | Customer | Sales | Share % | GM %` (5 cột, 5 dòng mỗi bảng; có thể bỏ `#` nếu chật). Tên khách dài (Falcon Trading, Long An) dùng CSS ellipsis/line-clamp 2 dòng nếu cần, không cắt chuỗi dữ liệu.
  - Format số giống Slide 6: `$895.4K`, `44.3%`, `1.7%`; font bảng ≥13px, heading card ~17,5px.
- **Cột phải — giữ nguyên:**
  - Chart `Customer Mix Shift — Δ share (pp)` dùng `mix_shift_svg` + `sales_mix_yoy.customers` (giữ nguyên data/cách vẽ/height/NEW-EXIT hiện tại).
  - `Internal FA Analysis` (`customer_bullets`): giữ nội dung hiện tại (có thể thêm/dẫn top 5 khách hàng tháng 11 — vd `Long An` 44,3% Nov 2026 vs top 1 Nov 2025 `Falcon Trading` 23,6%; top 5 khách 2026 = 73,0% doanh số).
- **Footnote slide 7:** `Tables = Nov 2025 vs Nov 2026 third-party eligible sales; Chart = Nov mix shift; share = % of eligible sales; intercompany and cost = 0 rows excluded; source: DOAU (6).xlsx sheet 2025 (Nov 2025) + 2026-11 FS Sales by cust; coverage vs FS revenue 89.3% / 77.8%.`
- `SLIDE_STYLE_VARS[7]` chỉnh tương tự Slide 6 nếu visual gate yêu cầu.

### 3.4 Data layer — `DOAU_Viz_2026-11.xlsx`
Hiện `Sales_Mix_YoY` đã có full SKU union (83 dòng) + Customer union (36 dòng) + metadata + reconciliation + TOTAL. Cần bổ sung **bảng Top 5 tường minh** trong Viz (để “mọi bảng trên slide có trong Viz”):

- **Cách làm:** thêm block/sheet `Sales_Top5_Nov` (hoặc block trong `Sales_Mix_YoY` ngay dưới 2 section hiện có):
  - Metadata: status (`READY`), kỳ (`Nov 2025` vs `Nov 2026`), basis, source + SHA-256.
  - **Top 5 SKUs Nov 2025** & **Top 5 SKUs Nov 2026**: rank, SKU name, Item Code, Sales, Share %, GM % (công thức `SUMIFS`/`INDEX-MATCH` trỏ về `Raw_Sales_2025_Nov` / `Sales_Mix_YoY` SKU Mix rows) + dòng TOTAL top 5.
  - **Top 5 Customers Nov 2025** & **Top 5 Customers Nov 2026**: rank, Customer, Sales, Share %, GM % (công thức trỏ về `Sales_Mix_YoY` Customer Mix rows / `Raw_Sales_2025_Nov`) + dòng TOTAL top 5.
  - Audit rows cho cả 4 bảng: sắp xếp sales desc, top 5 sum ≤ total eligible, share top 5 = sum sales / total, GM% = GP/Sales, khớp total `Sales_Mix_YoY`.
- **`12M_Check`:** thêm check Top 5 SKU 2025/2026 & Top 5 Customer 2025/2026 (sum, rank/sort, share, GM%, tie with SKU/Customer Mix total) → PASS.
- **`Audit_Log`:** entry cho block Top 5 Nov; **`Figure_Calc`:** row `EXCO-S6-T05` (SKU) và `EXCO-S7-T05` (Customer) chứa giá trị hiển thị trên slide.
- **`extract_from_viz.py`:** parse `sales_top5_nov` (hoặc `sales_mix_yoy.top_skus_2025/2026` + `top_customers_2025/2026`) gồm `rank, name, code, sales, share, gm_pct`; reconcile checks: `len == 5`, sales giảm dần, top5 sum ≤ total eligible, share khớp; gắn `data_quality`.
- **Fallback:** nếu thiếu dữ liệu → giữ status `MISSING_*` và slide hiển thị data-gap rõ ràng, không bịa số.

### 3.5 File dự kiến sửa
| File | Thay đổi |
| :--- | :--- |
| `src/report/generate_exco_report.py` | Slide 1: bỏ chips + CSS; Slide 6: thay bảng Top 8 mix bằng 2 bảng Top 5 SKU tháng 11; Slide 7: thay bảng Top 8 mix bằng 2 bảng Top 5 Customer tháng 11; giữ nguyên chart phải + analysis; cập nhật heading/footnote/`SLIDE_STYLE_VARS[6,7]`. |
| `src/report/exco_insights.py` | Thêm helper bullets top 5 tháng 11 (nếu dùng); giữ/điều chỉnh `sku_bullets`, `customer_bullets` cho phù hợp bố cục mới. |
| `src/report/build_viz_workbook.py` | Thêm block/sheet Top 5 Nov (SKU + Customer, 2025/2026) + metadata + audit; `12M_Check`, `Audit_Log`, `Figure_Calc`. |
| `src/report/extract_from_viz.py` | Parse & reconcile top 5 Nov SKU/Customer 2025/2026 vào `extracted_data.json`. |
| `src/report/exco_visual_review.py` | Bỏ check `chips >= 3` ở cover PPTX; giữ gate các slide khác. |
| `src/report/tests/` | Cập nhật test cover (shape/text/no chip); test slide 6 & 7 (2 bảng Top 5, số liệu khớp mục 2.4, chart mix vẫn còn, không còn bảng Top 8); test Viz/extract top 5. |
| `README.md`, `docs/03_CHART_DATA_SOURCES.md` (và `src/report/README.md` nếu liên quan) | Cập nhật mô tả Slide 1 (bỏ chip KPI), Slide 6/7 (2 bảng Top 5 tháng 11 + chart mix), block Top 5 trong Viz. |
| `03_audit_check/2026-11/DOAU_Viz_2026-11.xlsx`, `extracted_data.json`; `04_reports/2026-11/*`; `logs/2026-11_pipeline.log` | Regenerate qua pipeline (không sửa tay). |

---

## 4. Acceptance criteria (testable)

- [ ] **AC1 Slide 1:** HTML không còn `.cover-chips`/`.cover-chip`; 3 KPI text (`Revenue ... MoM`, `GM -2.8%`, `YTD EBITDA ...`) không còn trên slide 1; cover vẫn có logo trong suốt, brand, tagline, divider, title, period; PPTX slide 1 có **2 pictures** (bg + logo), **4 cover text shapes**, **6 shapes**; `check_pptx_structure` PASS (đã bỏ check chips); ảnh slide 1 render cân đối, gate 0 FAIL / 0 WARN.
- [ ] **AC2 Slide 6 — 2 bảng Top 5 SKU tháng 11:** cột trái có đúng 2 bảng `Top 5 SKUs — Nov 2025` và `Top 5 SKUs — Nov 2026`, mỗi bảng 5 dòng; số liệu khớp mục 2.4 (2025: Almond Hickory $117,6K/18,1%/35,1%; Peanuts Honey Roasted $113,9K/17,5%/28,3%; Cashew Everything Bagel $89,1K/13,7%/53,1%; Pistachio Meat DR $81,2K/12,5%/4,6%; Raisin Japan $44,8K/6,9%/21,6%; 2026: Almond NP EXTRA #1 $895,4K/44,3%/1,7%; Almond Raw Carmel $134,8K/6,7%/18,1%; Cashew DR Salted $117,7K/5,8%/10,2%; Almond Natural Raw GV $75,4K/3,7%/19,6%; Peanuts Hunter Dark $74,0K/3,7%/32,9%); không còn bảng `Top 8 SKUs — Sales Mix` 6 cột cũ; chart `SKU Mix Shift — Δ share (pp)` vẫn xuất hiện bên phải với dữ liệu mix tháng 11; footnote ghi rõ nguồn, basis, coverage 89,3% / 77,8%.
- [ ] **AC3 Slide 7 — 2 bảng Top 5 Customer tháng 11:** cột trái có đúng 2 bảng `Top 5 Customers — Nov 2025` và `Top 5 Customers — Nov 2026`, mỗi bảng 5 dòng; số liệu khớp mục 2.4 (2025: Falcon Trading $153,5K/23,6%/30,1%; Dollarama $146,6K/22,6%/32,5%; Walmart Canada $89,1K/13,7%/53,1%; Pockets Chocolates $81,2K/12,5%/4,6%; Kobe Bussan $44,8K/6,9%/21,6%; 2026: Long An Food Processing Export Joint Stoc $895,4K/44,3%/1,7%; Natural Grocers $168,1K/8,3%/9,4%; Falcon Trading $142,8K/7,1%/32,3%; Dollarama $135,0K/6,7%/20,4%; Yanching $134,8K/6,7%/18,1%); không còn bảng `Top 8 Customers — Sales Mix` 6 cột cũ; chart `Customer Mix Shift — Δ share (pp)` vẫn xuất hiện bên phải với dữ liệu mix tháng 11 (Long An +44,3pp; Falcon -16,6pp; Dollarama -15,9pp; Pockets -12,5pp…); `Internal FA Analysis` vẫn có; footnote tương tự Slide 6.
- [ ] **AC4 DOAU Viz:** block Top 5 tháng 11 (SKU + Customer, 2025 & 2026) có mặt trong `DOAU_Viz_2026-11.xlsx` với metadata/audit/reconcile; `12M_Check` PASS; `Audit_Log`/`Figure_Calc` cập nhật; `extracted_data.json` có top 5 SKU + top 5 Customer đầy đủ; SHA nguồn giữ nguyên `1a926d69...53c7`; file nguồn `SALES/DOAU (6).xlsx` không bị sửa.
- [ ] **AC5 Gate & tests:** `python -m pytest src\report\tests -q` PASS (72 tests + test mới/sửa cho Slide 1/Slide 6/Slide 7/Viz); `python run.py --period 2026-11 --format exco` PASS (OK=10/WARN=0/MISSING=0/ERROR=0); `exco_visual_review` 0 FAIL / 0 WARN (slide 6–7 font ≥11,5px, fill ≥75%, visual ≥55%, không clip/overlap); PPTX structural check PASS; các slide khác không đổi.
- [ ] **AC6 Không bịa số:** mọi số trên slide trace được về `DOAU_Viz_2026-11.xlsx`; slide 1 không ảnh hưởng số liệu các slide khác.

---

## 5. Phases & commands (khi user duyệt)

1. **Phase 1 — Slide 1:** sửa `_slide_cover` + CSS + PPTX export; cập nhật `exco_visual_review.py` (bỏ check chips) + tests cover; chạy `python -m pytest src\report\tests\test_exco_pptx_export.py src\report\tests\test_exco_html_cleanup.py -q`.
2. **Phase 2 — Data Top 5 tháng 11 (SKU + Customer):** thêm block Top 5 Nov 2025/2026 + audit vào `build_viz_workbook.py`; parse/reconcile trong `extract_from_viz.py`; test parser/viz; chạy `python run.py --period 2026-11 --format exco` để regenerate Viz + `extracted_data.json`.
3. **Phase 3 — Slide 6 & 7 UI:** thay bảng trái bằng 2 bảng Top 5 tháng 11 (SKU ở slide 6, Customer ở slide 7); giữ chart phải + analysis; cập nhật heading/footnote/`SLIDE_STYLE_VARS[6,7]`; chạy lại pipeline; xem ảnh slide 1, 6, 7; visual review 0 FAIL / 0 WARN.
4. **Phase 4 — Docs, regenerate, full pytest, independent audit, user sign-off, commit** trên `feature/exco-yoy-mix-redesign` (chưa push/merge `main`).

## 6. Rủi ro & lưu ý

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| 2 bảng Top 5 + chart bên phải làm chật cột trái / font < 11,5px / fill thấp | Medium | Thử layout 5 cột hoặc bỏ cột `#`; font 13–14px; kiểm soát bằng `exco_visual_review`; nếu chật giảm heading/spacing |
| Tên khách hàng dài (Falcon Trading, Long An) tràn/wrap xấu trong bảng | Medium | CSS ellipsis/line-clamp 2 dòng; kiểm tra ảnh render slide 7; không cắt dữ liệu gốc trong Viz |
| Nhầm lẫn bảng tháng 11 vs chart mix tháng 11 (cùng kỳ nhưng khác nội dung) | Low | Heading/footnote ghi rõ `Tables = Top 5 sales (Nov 2025 vs Nov 2026)`; `Chart = mix shift (Δ share pp)` |
| Bỏ 3 chip làm cover trống/lệch bố cục | Low | `.cover-content` flex center tự cân; tinh chỉnh spacing/typography; kiểm tra ảnh render/PPTX |
| Sai số liệu Top 5 do sort/lọc lệch basis | Medium | Lấy trực tiếp từ `sales_mix_yoy.items` / `customers` đã reconcile; thêm check trong `12M_Check` + test numbers; không dùng cột `GM` nguồn |
| Test cũ còn assert cover chips / bảng Top 8 | Low | Cập nhật test đồng bộ trong cùng commit; chạy full pytest trước khi commit |
