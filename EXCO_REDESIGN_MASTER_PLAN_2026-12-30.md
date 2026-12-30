# MASTER PLAN — DOAU Exco Report Revamp: Logo trong suốt + YoY/Mix 2025 vs 2026 + Cash Flow Snapshot

> **Ngày:** 2026-12-30
> **Owner / Agent:** OpenCode agent (plan mode — chưa sửa code)
> **Status:** DRAFT — chờ user duyệt plan và cung cấp dữ liệu Nov 2025
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Period mẫu:** `2026-11` (thiết kế phải generic cho mọi tháng, không hardcode Nov 2026)
> **Phân loại:** High-risk = **Yes** (số liệu báo cáo tài chính Exco) → cần user sign-off + independent audit trước khi chốt bản phát hành.
> **Nguyên tắc:** Ponytail (YAGNI → Reuse → Stdlib → Existing dep → New dep). Không thêm package mới. Không sửa dữ liệu gốc trong `01_raw_drop`, `02_inputs`, `03_audit_check`, `04_reports`, `99_archive` bằng tay; mọi thay đổi dữ liệu đi qua pipeline/gates. Mọi bảng/biểu đồ mới phải trace được về `DOAU_Viz_2026-11.xlsx`.

---

## 0. Tóm tắt nhanh — những gì sẽ thay đổi

| # | Yêu cầu của bạn | Thay đổi đề xuất | Slide |
| :-: | :--- | :--- | :--- |
| 1 | Logo mới không nền trắng, thay cho toàn trang + slide 1 | Dùng `templates/dan-d-pak-no-bg.png` (RGBA, trong suốt) cho **tất cả 15 slide**; bỏ khung nền trắng CSS quanh logo; thêm logo mới vào **slide 1 (Cover)**; PPTX nhúng PNG trong suốt (không screenshot dính nền trắng) | 1–15 |
| 2 | Gộp 2 bảng trên/dưới thành 1 bảng duy nhất | Gộp 2 bảng cột trái slide 3 (**Core Financial Performance Indicators** + **YTD P&L YoY Comparison**) thành **1 bảng Performance Scorecard** duy nhất (Nov 2026 + YTD 2025/2026 + YoY) | 3 |
| 3 | Thay chart Gross Profit 2025 vs 2026 | Thay chart "Recent Momentum: Revenue vs EBITDA (last 6 months)" bằng chart **Gross Profit 2025 vs 2026** (monthly Jan–Nov, 2 series) | 3 |
| 4 | Thêm lũy kế quý 2025 vs 2026 (Revenue & EBITDA) | Thêm chart **Cumulative YTD Revenue & EBITDA 2025 vs 2026** (Q1, H1, 9M, YTD Nov) + bảng số liệu tương ứng trong Viz | 4 (đề xuất; xem mục 3 để chốt slide 3 hay 4) |
| 5 | SKU & Customer phải so sánh cơ cấu Nov 2025 vs Nov 2026 | Bảng + chart **Mix shift Δ share (pp)** cho Top SKU và Top Customer: Nov 2025 vs Nov 2026; cần bổ sung dữ liệu bán hàng chi tiết Nov 2025 (xem mục 3, blocker D1) | 6, 7 |
| 6 | Slide 8–9–10 phải có thay đổi so với năm trước, visualize bằng chart | Slide 8: bảng P&L có Nov 2025/2026 + YTD 2025/2026 + Δ, chart YoY. Slide 9: bảng OPEX + drivers **Nov 2025 vs Nov 2026**, chart monthly Total OPEX 2025 vs 2026. Slide 10: bảng COGS thêm Mix 2025→2026, chart monthly DL + FOH 2025 vs 2026 | 8, 9, 10 |
| 7 | Slide 13 bỏ toàn bộ chữ Balance Sheet, chuyển sang Cashflow snapshot | Đổi slide 14 (slide đang chứa Balance Sheet trong deck hiện tại) thành **Cash Flow Snapshot**: bỏ title/subtitle/KPI/footnote liên quan Balance Sheet; KPI strip chuyển sang Opening cash / CFO / CFI / CFF / Closing cash; giữ bảng CFO drivers + Cash Flow Bridge | 14 (bạn gọi là 13) |
| 8 | Đảm bảo mọi bảng dữ liệu có trong DOAU Viz | Thêm sheet/blocks mới vào `DOAU_Viz_YYYY-MM.xlsx` (`YoY_Comparison`, `Sales_Mix_YoY`), link công thức tới `DOAU 2025`/`DOAU 2026`/`Sales by cust`; bổ sung `Audit_Log`, `Figure_Calc`, `12M_Check`; extract sang `extracted_data.json` | Data layer |
| 9 | Ý tưởng thêm slide nếu có | Đề xuất optional (không bắt buộc): "YoY P&L Bridge" / "Sales Mix Shift" riêng; mặc định giữ **15 slide** để không phá vỡ TOC, review gate, tests | Optional |

**Tin tốt:** phần lớn dữ liệu 2025 cho P&L/EBITDA/OPEX/COGS **đã có sẵn** trong workbook nguồn (`DOAU 2025` sheet), chỉ chưa được đưa vào `DOAU_Viz`/`extracted_data.json`. **Blocker duy nhất:** chưa có dữ liệu bán hàng chi tiết **Nov 2025 theo SKU & Customer** trong workspace → cần bạn cung cấp file (mục 3).

---

## 1. Inputs & bằng chứng đã kiểm tra (2026-12-30)

| Nguồn | Nội dung xác nhận |
| :--- | :--- |
| `04_reports/2026-11/DOAU_Exco_Report_2026-11.html` / `.pptx` | Deck hiện tại 15 slide: 1 Cover · 2 TOC · 3 Executive Summary · 4 Quarterly Run-Rate · 5 Monthly Revenue · 6 Sales by SKU · 7 Sales by Customer · 8 Monthly & YTD P&L · 9 OPEX Deep-Dive · 10 COGS Structure · 11 Inventory · 12 AR Aging · 13 AP Aging · 14 Balance Sheet & Cash Flow · 15 Thank You |
| `04_reports/2026-11/rendered_pages/exco_slide_01..15.png` | Đã xem trực quan slide 1, 2, 3, 6, 8, 9, 14: logo header đang nằm trong khung trắng bo góc; slide 1 không có logo overlay, chỉ có ảnh nhà máy làm nền (trong ảnh có logo cũ trên toà nhà); slide 3 có 2 bảng xếp trên/dưới cột trái + chart Recent Momentum; slide 14 chứa Balance Sheet KPI strip + title "Balance Sheet & Cash Flow" |
| `templates/dan-d-pak-no-bg.png` | **RGBA 279×181**, 4 góc alpha = 0, có **12.265 pixel alpha=0** (nền trong suốt thật); phần logo alpha ~254; file đang untracked trong git |
| `templates/images.png` (logo đang dùng) | **P mode 279×181**, alpha toàn bộ = 255, 4 góc màu trắng `(255,255,255,255)` → không có transparency |
| `src/report/assets/dandpak_logo.png` | Cũng là bản P mode không trong suốt; đang được CFA dùng (`generate_cfa_agenda_report.py:25,447`) |
| `src/report/generate_exco_report.py:125` | `.exco-logo { ... background: #FFFFFF; padding: 4px 8px; border-radius: 6px; }` → chính là khung nền trắng quanh logo |
| `src/report/generate_exco_report.py:1357` | `logo_uri = _img_b64(repo_root / "templates" / "images.png")` → đang load logo cũ, không phải file no-bg |
| `src/report/generate_exco_report.py:452-476` | `_slide_cover()` không có `<img>` logo; chỉ có `.cover-bg` + chữ |
| `src/report/generate_exco_report.py:511-631` | `_slide_exec()`: 2 bảng `table_a`, `table_b` + chart `recent_trend_svg(data)` |
| `src/report/generate_exco_report.py:634-663`, `src/report/exco_charts.py:100-141,264-308` | Slide 4 / `quarterly_svg`: chỉ có quarter của năm hiện tại (Q1–Q3 từ `quarterly_summary` + Q4 QTD tự tính); **không có 2025** |
| `src/report/generate_exco_report.py:699-831` | Slide 6/7: chỉ Top 8 SKU/Customer của tháng hiện tại (Nov 2026); không có số 2025 |
| `src/report/generate_exco_report.py:834-891` | Slide 8: bảng Oct 2026 vs Nov 2026 + waterfall Nov 2026; không có YoY |
| `src/report/generate_exco_report.py:901-993` | Slide 9: bảng Nov 2025 vs Nov 2026 (Admin/Sales/Total) + bảng "Top OPEX Cost Drivers — Oct vs Nov 2026" + chart monthly 2026 |
| `src/report/generate_exco_report.py:996-1058`, `src/report/exco_charts.py:489-541` | Slide 10: bảng YTD 2025 vs 2026 DL/FOH + chart monthly 2026; không có monthly 2025 |
| `src/report/generate_exco_report.py:1223-1325` | Slide 14 (`_slide_bs_cash`): title/subtitle/KPI strip/footnote đều chứa Balance Sheet/BS (`Total Assets`, `Total Liabilities`, `Total Equity`, `BS Cash`, "ties to BS Cash") |
| `src/report/generate_exco_report.py:71-91` | `AGENDA_SECTIONS` mục 05 là "Balance Sheet & Cash Flow" / "Capital structure and cash bridge"; `SLIDE_SECTION[14]` = ("05", "Balance Sheet & Cash Flow") |
| `src/report/generate_exco_report.py:1475,1751-1757` | PPTX exporter chụp screenshot `.exco-logo` rồi `add_picture` → nếu CSS còn nền trắng thì PPTX sẽ dính khung trắng; cover hiện không có `.exco-logo` |
| `03_audit_check/2026-11/extracted_data.json` | `monthly_trend_2025` chỉ có `{month, revenue}`; `quarterly_summary` chỉ 2026; `ytd_summary` có 2025/2026 YTD nhưng **không có `ebitda_ytd25`**; `customers_2025_pivot: []`; `opex_deep_dive.line_items` dùng key `oct25/oct26` nhưng giá trị thực tế là **Nov 2025 / Nov 2026** |
| `03_audit_check/2026-11/DOAU_Viz_2026-11.xlsx` | 13 sheet: `Monthly_PnL`, `KPI_Summary`, `OPEX_YoY`, `Cash_Flow`, `AR_AP_BS`, `Top_Customer_SKU`, `Raw_Sales_Cust_Full`, `Sales_by_Cust_Excluded`, `Sales_by_Cust_Intercompany`, `Raw_Sales_Cust`, `Figure_Calc`, `12M_Check`, `Audit_Log`. `Monthly_PnL` có block "2025 Monthly Revenue" (chỉ revenue); `OPEX_YoY` có đủ monthly Admin/Sales OPEX 2025 & 2026 + bảng "Key OPEX Drivers (Month & YTD YoY)" |
| `02_inputs/2026/2026-11_FS.xlsx` | Có `DOAU 2025` (đủ P&L 12 tháng 2025 + BS) và `DOAU 2026`; `GP` (407 dòng) & `Sales by cust` (254 dòng) **chỉ chứa giao dịch 11/2026** (đã quét date counts: 100% là 11/2026) |
| `01_raw_drop/2026-11/*` | Không có file dữ liệu 2025; `02_inputs/2025/` **không tồn tại** → không có pivot 2025 |
| `src/report/exco_visual_review.py:15-32` | Gate: fill ≥75%, visual share ≥55%, bottom gap ≤8%, takeaway ≤22%, chart ≥300px (slides 4–14), table font ≥11.5px, bullet font ≥13px, clip/overlap/overflow = 0. Slide 10 hiện WARN fill 72.3% |
| `python -m pytest src\report\tests -q` | **66 passed, 3 warnings in 29.84s** (baseline trước khi sửa) |
| `git status --short` | `?? 04_reports/2026-11/2026-11/` và `?? templates/dan-d-pak-no-bg.png` (chưa track) |

---

## 2. Phát hiện hiện trạng & lỗi dữ liệu phát hiện thêm

### 2.1 Logo
- Logo hiện tại là ảnh nền trắng; CSS cố tình bọc khung trắng `background:#FFFFFF; padding:4px 8px; border-radius:6px` nên HTML/PNG/PPTX đều có khung trắng.
- Slide 1 không có logo overlay; logo cũ chỉ xuất hiện mờ trên ảnh nền nhà máy.
- File mới `templates/dan-d-pak-no-bg.png` đã trong suốt thật (alpha=0 ở nền và 4 góc), cùng kích thước 279×181 với logo cũ → thay trực tiếp không lệch tỷ lệ.

### 2.2 Lỗi dữ liệu Slide 9 (phát hiện khi audit plan)
- Bảng "Top OPEX Cost Drivers — Oct vs Nov 2026" đang hiển thị **sai kỳ**: cột "Oct 2026" thực chất là **Nov 2025**.
  - Bằng chứng: `OPEX_YoY!C30 = 36.666,81` = `DOAU 2025` dòng 194 (Total Payroll Expenses) cột Nov 2025; `DOAU 2026` dòng 197 cột Oct 2026 thực tế = **29.190,42**, cột Nov 2026 = 31.740,68.
  - Nguyên nhân: `extract_from_viz.py:306-310` gán key `oct25`/`oct26` cho cột "Month 2025/Month 2026"; `exco_insights.py:391-405` và `generate_exco_report.py:961-972` label nhầm thành Oct/Nov 2026 → bullet "down $5K vs Oct ($37K)" cũng sai (thực tế là giảm so với Nov 2025).
- **Sẽ sửa trong plan này:** chuyển hẳn bảng drivers sang so sánh **Nov 2025 vs Nov 2026** (đúng dữ liệu và đúng yêu cầu YoY); đổi tên key rõ nghĩa (`month_prior_year`, `month_current`), giữ alias cũ nếu có test/consumer cần.

### 2.3 Dữ liệu 2025 đã có vs chưa có

| Dữ liệu cần cho yêu cầu | Trạng thái | Nguồn |
| :--- | :--- | :--- |
| Monthly P&L 2025 (Revenue, COGS, GP, Admin, Sales, Total OPEX, Net Ordinary Income, Interest, D&A, EBITDA) | **Có trong nguồn**, chưa vào Viz/JSON (trừ Revenue) | `DOAU 2025` rows: 103, 156, 157, 204, 216, 218, 219, 226, 126, 243 (cột G–R = Jan–Dec 2025) |
| Quarterly & cumulative YTD 2025 (Revenue, GP, EBITDA) | **Có** (tính từ monthly 2025) | `DOAU 2025` |
| Monthly OPEX 2025 Admin/Sales/Total | **Có** | `OPEX_YoY` rows 4–15 & `DOAU 2025` rows 204/216/218 |
| OPEX line-item Nov 2025 vs Nov 2026 | **Có** | `OPEX_YoY` rows 30–41 (12 khoản mục) |
| Monthly COGS 2025 DL & Factory OH | **Có trong nguồn**, chưa vào Viz/JSON | `DOAU 2025` row 118 (Total Direct Labor), row 155 (Total Factory Overhead) |
| YTD 2025 EBITDA | **Có trong nguồn**, chưa extract (`ytd_summary` thiếu `ebitda_ytd25` = **190.140,97**) | `DOAU 2025` row 243 sum Jan–Nov (công thức `= Net operating income + Interest + Depreciation`) |
| Nov 2025 P&L theo tháng (cho slide 8) | **Có**: Revenue 726.508,86; COGS 725.247,38; GP 1.261,48; Admin 72.328,71; Sales 15.650,04; OPEX 87.978,75; NOI (86.717,27); Interest 26.285,44; D&A 33.951,96; EBITDA (52.765,31) | `DOAU 2025` cột Q (Nov 2025) |
| **Nov 2025 Sales by SKU/Customer detail** | **KHÔNG CÓ** — blocker D1 | `Sales by cust` & `GP` chỉ có 11/2026; không có `02_inputs/2025`; `customers_2025_pivot=[]` |
| Monthly 2025 EBITDA | Có (row 243): Jan–Nov: 72.261; 79.077; 106.807; (113.108); (29.054); 77.530; 30.896; 38.959; (39.559); 19.096; (52.765) | `DOAU 2025` row 243 |

### 2.4 Số liệu tham chiếu 2026-11 (dùng để test/đối chiếu sau khi implement)

| Chỉ tiêu | 2025 | 2026 | Ghi chú |
| :--- | ---: | ---: | :--- |
| YTD Nov Revenue | $15,45M | $12,68M | -17,9% YoY |
| YTD Nov Gross Profit | $1,06M | ($603K) | 2025 GM 6,83% → 2026 -4,76% |
| YTD Nov EBITDA | $190K | ($1,57M) | Δ ≈ ($1,76M) |
| YTD Nov Total OPEX | $1,24M | $1,35M | +$113K (+9,1%) |
| Nov Revenue | $726,5K | $2,60M | +257,9% YoY |
| Nov Gross Profit | $1,3K | ($71,6K) | |
| Nov EBITDA | ($52,8K) | ($127,8K) | |
| Nov OPEX | $88,0K | $90,2K | +$2,2K (+2,5%) |
| Q1 Revenue / EBITDA | 4.567.205 / 258.145 | 2.401.749 / (330.465) | |
| Q2 Revenue / EBITDA | 4.684.722 / (64.632) | 2.664.819 / (488.819) | |
| Q3 Revenue / EBITDA | 4.224.665 / 30.297 | 3.653.733 / (463.074) | |
| Q4 QTD (Oct–Nov) Revenue / EBITDA | 1.975.851 / (33.669) | 3.959.736 / (291.278) | Like-for-like Oct–Nov cả 2 năm |
| Cumulative Q1 / H1 / 9M / YTD Nov Revenue 2025 | 4,57M / 9,25M / 13,48M / 15,45M | 2,40M / 5,07M / 8,72M / 12,68M | |
| Cumulative Q1 / H1 / 9M / YTD Nov EBITDA 2025 | 258K / 194K / 224K / 190K | (330K) / (819K) / (1.282K) / (1.574K) | |
| YTD Nov DL / FOH 2025 | $1,06M / $1,67M (39,0% / 61,0%) | $0,92M / $1,80M (33,9% / 66,1%) | Mix shift đáng kể |

---

## 3. Quyết định thiết kế & điểm cần bạn xác nhận

| ID | Vấn đề | Đề xuất mặc định | Cần bạn chốt? |
| :-: | :--- | :--- | :-: |
| Q1 | "Slide 13" chứa Balance Sheet thực tế là **slide 14** trong deck 15 slide | Áp dụng cho **slide 14**, đổi tên thành "Cash Flow Snapshot" và đổi mục 05 trong TOC/section thành "Cash Flow" | Xác nhận lại (mặc định làm theo slide 14) |
| Q2 | "Slide 3 thêm lũy kế quý 2025 vs 2026 cả về doanh thu và EBITDA" | Đặt chart **Gross Profit 2025 vs 2026** ở slide 3; đặt chart **Cumulative YTD Revenue & EBITDA 2025 vs 2026** ở **slide 4 (Quarterly Run-Rate)** vì đây là slide chuyên về quarterly và rộng chỗ cho chart 4 series; slide 3 giữ 1 bảng gộp + 1 chart + highlights. Nếu bạn muốn chart lũy kế nằm hẳn ở slide 3, tôi sẽ chia lại bố cục (bỏ bớt highlights / ghép 2 chart nhỏ) | Xác nhận (mặc định: chart GP ở S3, chart lũy kế quý ở S4) |
| Q3 | Gộp 2 bảng "trên dưới" | Hiểu là 2 bảng cột trái **slide 3** (Core Financial Performance Indicators + YTD P&L YoY Comparison) → gộp thành 1 bảng Performance Scorecard | Xác nhận (nếu ý bạn là 2 bảng slide 9 thì báo thêm) |
| Q4 | **Dữ liệu Nov 2025 theo SKU/Customer** | Cần bạn cung cấp **file raw FS tháng 11/2025** (có sheet `Sales by cust` + `GP`, cùng format với file Nov 2026) hoặc export giao dịch bán hàng Nov 2025 (Customer, Item/SKU, Date, Amount, Total cost/Gross profit). Nếu không có, slide 6–7 **không thể** so sánh cơ cấu sản phẩm/khách hàng 2025 vs 2026; tôi sẽ chỉ làm được phần 2026 + cảnh báo data gap, không bịa số | **Blocker — cần bạn gửi file** |
| Q5 | Đơn vị "cơ cấu" (mix) | Đề xuất: share % theo **third-party eligible sales** (cùng bộ lọc cost != 0, loại intercompany như hiện tại) cho cả 2 năm → so sánh apples-to-apples; footnote ghi rõ tỷ trọng trên total revenue nếu cần. (Deck hiện tại đang tính share trên Total Revenue.) | Xác nhận cách tính share (mặc định: third-party eligible) |
| Q6 | Q4/2025 đủ 3 tháng (Oct–Dec) còn 2026 mới có Oct–Nov | Dùng **cumulative YTD đến hết tháng hiện tại (YTD Nov)** cho cả 2 năm (like-for-like); chart quarterly hiển thị Q1–Q3 đủ + "Q4 QTD (Oct–Nov)" cho cả 2 năm; không lấy Dec 2025 vào so sánh Q4 | Mặc định làm vậy |
| Q7 | Logo CFA report | `src/report/assets/dandpak_logo.png` đang được CFA dùng; nếu thay asset này bằng bản trong suốt thì CFA cũng đổi logo theo. Có muốn thay luôn CFA không? | Mặc định: cập nhật asset dùng chung để CFA cũng dùng logo mới; nếu chỉ muốn Exco thì giữ asset cũ và trỏ Exco sang file templates |

---

## 4. Master change plan — từng slide

### 4.1 Global — Logo (áp dụng slide 1–15 + PPTX)

| Việc | Chi tiết |
| :--- | :--- |
| Asset | Dùng `templates/dan-d-pak-no-bg.png` (RGBA trong suốt). Đưa file vào git (đang untracked). Đồng thời copy/ghi đè `src/report/assets/dandpak_logo.png` bằng bản RGBA này (nếu Q7 = có) để CFA dùng chung |
| Code load logo | `generate_exco_report.py:1357`: đổi từ `templates/images.png` → `templates/dan-d-pak-no-bg.png` |
| CSS | `EXCO_CSS` dòng 125: bỏ `background:#FFFFFF; padding:4px 8px; border-radius:6px;`; giữ `height:46px; width:auto; margin-right:6px;` (có thể tăng nhẹ lên 48–52px cho cân với header 76px); thêm `background: transparent; object-fit: contain;` |
| Slide 1 (Cover) | `_slide_cover()` (lines 452–476): thêm `<img src="{logo_uri}" class="exco-logo cover-logo" alt="Dan-D Pak"/>` ở đầu `.cover-content` (trên `cover-brand`); CSS `.cover-logo { height:64px; margin:0 0 18px 0; }`; không khung trắng; giữ chữ "DAN-D FOODS / DOAU" bên dưới |
| PPTX export | `export_exco_pptx`: `.exco-logo` (gồm cả cover) sẽ được extract qua selector `.exco-logo` (line 1475) và vẽ bằng `add_picture`. Thay screenshot hiện tại (lines 1751–1757) bằng **nhúng trực tiếp file PNG gốc** (`templates/dan-d-pak-no-bg.png`) với kích thước lấy từ DOM (`v["x"], v["y"], v["w"], v["h"]`) để giữ nguyên alpha trong suốt (hoặc nếu vẫn screenshot thì dùng `omit_background=True` + đảm bảo không có CSS nền trắng). Cần test pixel alpha/lỗi nền trắng trong PPTX media |
| Kiểm tra | Ảnh render slide 1–15 vùng quanh logo không còn pixel trắng tạo khung; PPTX media logo có alpha (hoặc nền trùng màu header #1E3A5F, không có khối trắng); cover có logo mới; tỷ lệ 279:181 giữ đúng (không kéo giãn) |

### 4.2 Slide 1 — Cover
- Thêm logo mới trong suốt ở góc trên trái trong `.cover-content` (trước brand text `DAN-D FOODS / DOAU`).
- Giữ nguyên nền factory + overlay hiện tại (lưu ý ảnh nền có logo cũ rất mờ trên toà nhà; nếu muốn bỏ hẳn có thể giảm opacity hoặc thay ảnh khác — không có ảnh mới nên giữ nguyên, ghi chú lại).
- 3 chip KPI giữ nguyên (Revenue MoM, GM, YTD EBITDA), cập nhật số liệu tự động như hiện tại.
- Acceptance: `.cover-logo` hiển thị trong suốt; PPTX slide 1 có 1 background picture + 1 logo picture (tổng pictures = 2); text shapes giữ nguyên.

### 4.3 Slide 2 — Table of Contents
- Đổi mục 05: `"Balance Sheet & Cash Flow"` → `"Cash Flow"`; detail `"Capital structure and cash bridge"` → `"Cash flow drivers and cash bridge"`; giữ "Slide 14".
- Nếu chốt thêm slide optional thì cập nhật lại dải slide (`Slides 3–4`, `Slides 5–7`, `Slides 8–10`, `Slides 11–13`, `Slide 14`, `TOTAL_SLIDES`).
- Các mục 01–04 giữ nguyên.

### 4.4 Slide 3 — Executive Summary (thay đổi lớn)

**Bố cục mới:** 2 cột `left-wide` như hiện tại.
- **Cột trái: 1 bảng gộp duy nhất — "Performance Scorecard (Nov 2026 & YTD 2025 vs 2026)"**
  - Cột: `Indicator | Nov 2026 | YTD 2025 | YTD 2026 | YoY Δ`
  - Dòng: Revenue; Gross Profit; Gross Margin %; Operating OPEX (SG&A); EBITDA; Net Operating Income.
  - Giá trị lấy từ `ytd_summary` (2025/2026), `monthly_trend[-1]` (Nov 2026), và key mới `ytd_summary.ebitda_ytd25` (190.140,97) / `ebitda_ytd26` (-1.573.636,08). Gross Margin 2025 YTD = 6,83%; YoY Δ tính bằng `fmt_delta` / pp cho margin.
  - Xóa 2 bảng cũ (`table_a`, `table_b`) và 2 card riêng; card bảng mới dùng full chiều cao cột trái, font `td-size` ~17–18px (giữ gate ≥11.5px).
- **Cột phải:**
  - Trên: giữ card "Nov 2026 Executive Highlights (Internal FA View)" (3 bullet, cập nhật nội dung YoY: top-line, margin/GP, EBITDA/liquidity). Có thể rút gọn còn 2–3 bullet.
  - Dưới: thay chart `Recent Momentum: Revenue vs EBITDA (last 6 months)` bằng chart **"Gross Profit — 2025 vs 2026 (Jan–Nov)"**:
    - Loại: grouped column (2 series: 2025 màu slate, 2026 màu đỏ/blue); trục Y `$K` (hoặc `$M`), categories Jan–Nov; data labels gọn (có thể chỉ label 2026 hoặc format $K 0 decimals để không rối).
    - Data: monthly GP 2025 (từ `YoY_Comparison` / `DOAU 2025` row 157) + monthly GP 2026 (`Monthly_PnL` row `gross_profit`).
    - Heading có thể ghi kèm YTD: `Gross Profit — 2025 vs 2026 (YTD $1.06M vs ($603K))`.
    - Chart function mới trong `exco_charts.py`: `gross_profit_yoy_svg(data)` (dùng `_column_svg`, width 620, height 386 như chart cũ); JSON spec `kind: "column"`.
  - Highlights bullet mới (data-driven, không hardcode):
    - Top-line: Nov 2026 revenue $2.60M (+91.4% MoM vs Oct), nhưng YTD vẫn -17.9% YoY.
    - Margin: Nov GM -2.8% vs YTD -4.8%; YTD Gross Profit ($603K) vs $1.06M năm 2025.
    - Liquidity/Cash: giữ 1 bullet ngắn (BS cash/NWC/CR) hoặc chuyển sang EBITDA YTD ($1.57M) vs $190K 2025 — đề xuất thay bullet liquidity bằng EBITDA YoY để tránh nhắc Balance Sheet quá nhiều? (giữ liquidity cũng được, không thuộc phạm vi cấm; chỉ cấm trên slide 14). Đề xuất: bullet 3 = "Earnings: YTD EBITDA ($1.57M) vs +$190K in 2025; operating cash outflow $431K YTD." (không dùng BS).
- **Data mới cần:** `ytd_summary.ebitda_ytd25/26`, monthly GP 2025 (`monthly_trend_2025[i].gross_profit` hoặc `monthly_2025`).
- **Style vars:** cập nhật `SLIDE_STYLE_VARS[3]` (td/th-size cho bảng 5 cột, bullet size); chạy gate visual review (fill ≥75%, visual share ≥55%, clip/overlap 0).

### 4.5 Slide 4 — Quarterly Run-Rate (YoY quarterly + cumulative)

- **Chart mới:** thay `quarterly_svg(data)` (chỉ 2026) bằng `quarterly_cumulative_yoy_svg(data)`:
  - Nội dung: **Cumulative YTD Revenue & EBITDA — 2025 vs 2026**; categories `Q1`, `H1 (Jan–Jun)`, `9M (Jan–Sep)`, `YTD Nov (Jan–Nov)`; 4 series: Revenue 2025 (slate), Revenue 2026 (blue), EBITDA 2025 (amber/nhạt), EBITDA 2026 (red); giá trị `$M`; data labels rút gọn ($4.57M, ($0.33M)…); chú thích dưới chart: "Cumulative YTD through Nov for like-for-like; Q4 2025 full quarter not used; 2026 YTD = Jan–Nov 2026."
  - (Tuỳ chọn thêm panel nhỏ quarterly bars? Không cần; chart cumulative đủ theo yêu cầu "lũy kế quý". Nếu muốn giữ quarterly progression, có thể thêm 1 dòng/bullet hoặc bảng nhỏ 4 dòng ở footnote — cân nhắc độ rộng; đề xuất chỉ 1 chart 4 series.)
  - Data: new `quarterly_yoy` / `cumulative_yoy` từ Viz sheet `YoY_Comparison` (2025 lấy từ `DOAU 2025`, 2026 lấy từ `Monthly_PnL`).
- **KPI strip:** đổi sang YoY:
  - `YTD Revenue (Jan–Nov 2026)`: `$12.68M (-17.9% YoY)`
  - `YTD EBITDA`: `($1.57M) vs $190K 2025`
  - `Q4 QTD Revenue`: `$3.96M vs $1.98M 2025`
  - (có thể giữ `Cash @ 30 Nov`? Đề xuất bỏ khỏi slide 4 để tập trung YoY; nếu muốn giữ thì để footnote.)
- **Footnote:** bỏ câu "BS cash differs from CF closing cash — see slide 14" (không còn slide BS); thay bằng định nghĩa cumulative YTD & Q4 QTD.
- **FA takeaway bullets** (`quarterly_bullets`): rewrite theo YoY (Revenue YTD $12.68M vs $15.45M; EBITDA YTD ($1.57M) vs $190K; Q4 QTD EBITDA ($291K) vs ($34K) — pricing/COGS là swing factor).
- **Data mới:** `quarterly_yoy` (quarterly Q1–Q4 QTD + cumulative Q1/H1/9M/YTD), `ytd_summary.ebitda_ytd25/26`.

### 4.6 Slide 5 — Monthly Revenue Trajectory
- Không đổi nội dung (đã có 2025 vs 2026 monthly revenue bars sẵn); chỉ đổi logo. (Optional: có thể thêm đường EBITDA 2025/2026 nếu muốn, nhưng không cần theo yêu cầu — tránh rối.)
- Cập nhật subtitle/footnote nếu cần nhất quán.

### 4.7 Slide 6 — Sales by SKU (so sánh cơ cấu Nov 2025 vs Nov 2026)

> **Phụ thuộc blocker D1/Q4** — cần file Nov 2025 detail trước khi implement phần 2025.

- **Bảng trái:** "Top 8 SKUs — Third-Party Sales Mix (Nov 2025 vs Nov 2026)"
  - Cột đề xuất (6 cột): `Product / SKU | Nov 2025 | Nov 2026 | Share 25 | Share 26 | Δ Share (pp)`; có thể thêm cột `GM % 26` nếu fit (7 cột). Font sẽ chỉnh trong `SLIDE_STYLE_VARS[6]`; đổi layout slide 6 sang `two-col` cân bằng để bảng rộng hơn (`left-wide` hiện tại chỉ 46%).
  - Hàng: Top 8 SKU theo doanh số Nov 2026 (hoặc union top 8 hai năm); SKU mới năm 2026 ghi `new`; SKU chỉ có năm 2025 ghi `exit` ở chart.
  - Share: tính trên **third-party eligible sales** của từng tháng (đề xuất Q5); footnote ghi third-party eligible sales + intercompany + other adjustments = Total Revenue cho cả 2 tháng (Nov 2025 total revenue 726.508,86).
- **Chart phải:** `mix_shift_svg(items, title)` — **diverging horizontal bar** "Mix shift Δ share (pp): Nov 2025 → Nov 2026":
  - Top ~8–10 SKU có |Δ share| lớn nhất (gồm gainers màu xanh/blue, losers màu đỏ); label phải: `34.4% vs 12.1% (+22.3pp)`; label trái: tên SKU rút gọn 2 dòng.
  - Ý tưởng thay thế nếu muốn so sánh trực tiếp 2 năm: grouped horizontal bars 2025 vs 2026 share; nhưng diverging Δ pp thể hiện "sự thay đổi cơ cấu" rõ nhất → chọn diverging, có thể thêm cột/nhãn share 2 năm trong label.
- **FA analysis bullets** (`sku_bullets`): cập nhật có số 2025 vs 2026: top SKU share thay đổi bao nhiêu pp; SKU mới vào top / SKU rời top; margin mix 2026.
- **Data:** new sheet `Sales_Mix_YoY` (hoặc sections trong `Top_Customer_SKU`) + JSON key `sales_mix_yoy.items` (list đủ các SKU có trong 1 trong 2 năm, gồm `name`, `sales_2025`, `sales_2026`, `share_2025`, `share_2026`, `delta_share_pp`, `gm_pct_2026`, `status`).
- **Footnote:** nêu rõ nguồn 2025 (file raw Nov 2025), filter cost != 0, loại intercompany.

### 4.8 Slide 7 — Sales by Customer (so sánh cơ cấu khách hàng Nov 2025 vs Nov 2026)

> **Phụ thuộc blocker D1/Q4.**

- Cấu trúc giống slide 6:
  - Bảng: `Customer | Nov 2025 | Nov 2026 | Share 25 | Share 26 | Δ Share (pp)` (+ GM% 26 nếu fit).
  - Chart: diverging horizontal bar Δ share pp cho top movers khách hàng; khách mới 2026 / khách rời đi 2025 được đánh dấu.
  - FA bullets (`customer_bullets`): top 2 concentration thay đổi pp; khách hàng lớn nhất 2026 vs 2025; cảnh báo tập trung.
  - Data: `sales_mix_yoy.customers`.
- Giữ footnote bảng tổng: third-party eligible + intercompany + other adjustments = Total Revenue (cho từng tháng).

### 4.9 Slide 8 — Monthly & YTD P&L (thêm YoY + chart YoY)

- **Bảng trái:** "P&L Comparison — Nov & YTD (2025 vs 2026)"
  - Cột (7): `P&L Line Item | Nov 2025 | Nov 2026 | YoY Δ | YTD 2025 | YTD 2026 | YoY Δ`
  - Dòng: Revenue; COGS; Gross Profit; Admin Exp (SG&A); Sales Exp (S&M); Total SG&A (OPEX); Operating Income; EBITDA. (8 dòng; bỏ cột variance MoM Oct/Nov hoặc có thể thay bằng YoY hoàn toàn; nếu muốn giữ MoM có thể ghi thêm ở bullet.)
  - Số liệu: Nov 2025 & YTD 2025 từ `YoY_Comparison`/`ytd_summary`; Nov 2026 & YTD 2026 từ `monthly_trend[-1]`/`ytd_summary`.
- **Chart phải:** thay `pnl_waterfall_svg(data)` bằng `pl_yoy_svg(data)`:
  - Grouped columns: categories `Revenue Nov`, `Revenue YTD`, `Gross Profit Nov`, `Gross Profit YTD`, `EBITDA Nov`, `EBITDA YTD`; 2 series `2025` (slate) vs `2026` (blue/red); values `$M` hoặc `$K`; có thể 2 panel (Nov | YTD) nếu 6 categories quá dày — ưu tiên 1 chart grouped 6×2, width ~620–700, height ~390.
  - Bỏ waterfall Nov 2026 (không còn chỗ; nếu muốn giữ waterfall có thể đưa thành optional slide riêng — xem mục 9).
- **FA bullets** (`pl_bullets`): viết lại theo YoY: YTD revenue -17.9%, GP ($603K) vs $1.06M, OPEX +$113K YoY, EBITDA ($1.57M) vs $190K; Nov GM -2.8% vs -1.5%? (Nov 2025 GM ~0.17%).
- **Data mới:** `monthly_2025` (đủ field), `ytd_summary.ebitda_ytd25/26`.
- **Style:** `SLIDE_STYLE_VARS[8]` chỉnh td-size cho bảng 7 cột (khoảng 13–14px, ≥ gate 11.5px).

### 4.10 Slide 9 — OPEX Deep-Dive (YoY + fix bug kỳ dữ liệu)

- **Bảng 1 (trên trái):** "OPEX: Nov 2025 vs Nov 2026" — giữ cấu trúc Admin / Sales / Total + thêm cột `YoY %` nếu fit (5 cột: Expense | Nov 2025 | Nov 2026 | Δ $ | YoY %). Data: `opex_deep_dive.series_2025/2026` tháng Nov.
- **Bảng 2 (dưới trái):** đổi thành **"Top OPEX Drivers — Nov 2025 vs Nov 2026"**:
  - Cột: `Expense Line | Nov 2025 | Nov 2026 | Δ $ | YoY % | % of Nov OPEX` (hoặc bỏ Δ$ nếu chật, giữ 5–6 cột).
  - Data: `opex_deep_dive.line_items`/`top_drivers` (từ `OPEX_YoY` rows 30–41 — đúng là Month 2025 = Nov 2025, Month 2026 = Nov 2026) → **sửa luôn bug label Oct/Nov 2026** ở `generate_exco_report.py:961-972` và `exco_insights.py:391-405`.
  - Sắp xếp theo Nov 2026 amount giảm dần; hiển thị top 5–6 dòng (Payroll 31.740,68; Bad Debts 11.106,40; Office 7.022,97; Storage 6.342,00; Domestic Shipping 5.025,00; Export Shipping 6.818,09… chọn top theo số 2026).
- **Chart phải:** thay `opex_monthly_svg(data)` (chỉ 2026) bằng `opex_yoy_svg(data)`:
  - **Monthly Total OPEX — 2025 vs 2026 (Jan–Nov)**: grouped columns 2 series (2025 slate, 2026 amber/blue), values `$K`, labels gọn (có thể label 2026 rõ, 2025 nhỏ/mờ hoặc cả hai nếu fit); categories Jan–Nov (bỏ Dec 2025 để like-for-like, footnote ghi rõ).
  - (Optional thay thế: 2 panel Admin vs Sales 2025/2026; nhưng 1 chart total OPEX 2 series là đủ rõ và ít rối.)
- **FA takeaway:** cập nhật YoY: Payroll giảm 13.4% YoY (36.7K → 31.7K); Bad Debts flat 11.1K nhưng YTD tăng (44.4K → 122.2K, +175%); Office giảm 30.2%; Domestic Shipping giảm 51.8%; lưu ý AR 61+ DPD.
- **Data:** `OPEX_YoY` đã đủ; chỉ cần extract đúng key + thêm `top_drivers` fields rõ ràng (`prior_year_month`, `current_month`, `yoy_pct`, `ytd_25`, `ytd_26`).

### 4.11 Slide 10 — COGS Structure (YoY chart + mix 2025 vs 2026)

- **Bảng trên trái:** giữ "COGS Structure — DL + OH (YTD 2025 vs 2026)"; đổi cột `Mix 2026` → `Mix 2025 → 2026` (hoặc thêm cột Mix 2025 & Mix 2026 nếu fit):
  - Direct Labor: 1,06M → 0,92M; Mix 39,0% → 33,9%.
  - Factory OH: 1,67M → 1,80M; Mix 61,0% → 66,1%.
  - Total DL+OH: 2,73M → 2,72M; Δ -$4K; Δ% -0,2%.
- **Card analysis:** cập nhật bullets YoY (DL giảm 13,3% / $142K; FOH tăng 8,3% / $137K; mix shift 4,0pp? 33.9 vs 39.0 = -5.1pp DL, +5.1pp FOH).
- **Chart dưới (full width):** thay `cogs_monthly_svg(data)` (chỉ 2026) bằng `cogs_yoy_svg(data)`:
  - **Monthly Direct Labor + Factory OH — 2025 vs 2026 (Jan–Nov)**: grouped columns 2 series (2025 slate, 2026 blue) cho **Total DL + OH** mỗi tháng; values `$K`; labels gọn; footnote: "2025 & 2026 both Jan–Nov; DL/FOH split in table."
  - Hoặc nếu muốn thể hiện cả cơ cấu: stacked 2 cột/tháng (2025 stack DL+FOH, 2026 stack DL+FOH) — phức tạp hơn; đề xuất total paired bars + bảng mix phía trên là đủ, dễ đọc, giữ chart height ≥300px.
  - Sửa WARN fill 72.3% của slide 10: tăng chiều cao chart/card, điều chỉnh `SLIDE_STYLE_VARS[10]` để đạt fill ≥75%.
- **Data mới:** `cogs_monthly_2025` (hoặc thêm field `direct_labor_2025`, `factory_oh_2025` vào từng record `cogs_monthly`), lấy từ `DOAU 2025` rows 118/155; `YoY_Comparison` sheet block COGS YoY.

### 4.12 Slide 11 — Inventory Valuation · Slide 12 — AR Aging · Slide 13 — AP Aging
- Không đổi nội dung nghiệp vụ; chỉ thay logo. (Nếu có thêm slide optional thì cập nhật số trang/TOC.)

### 4.13 Slide 14 — Cash Flow Snapshot (bạn gọi là slide 13)

- **Đổi tên & nhãn:**
  - `_slide_bs_cash` → đổi tên hàm `_slide_cashflow_snapshot` (hoặc giữ tên cũ + đổi title; đề xuất đổi tên cho rõ).
  - Title: `"Balance Sheet & Cash Flow"` → `"Cash Flow Snapshot"`.
  - `SLIDE_SECTION[14]`: `("05", "Balance Sheet & Cash Flow")` → `("05", "Cash Flow")`.
  - Subtitle: bỏ "closing cash ties to BS Cash at ..." → `YTD cash flow detail | YTD Nov 2026 vs YTD Oct 2026 | operating, investing & financing cash flows`.
- **Bỏ toàn bộ chữ Balance Sheet trên slide:**
  - Xóa KPI strip cũ (`Total Assets`, `Total Liabilities`, `Total Equity`, `BS Cash @ ...`) ở lines 1297–1304.
  - KPI strip mới (thuần cash flow): `Opening Cash $212K | Net CFO ($431K) | Net CFI $41K | Net CFF $840K | Closing Cash $663K` (lấy từ `cash_flow_ytd.nov` / `cash_flow`).
  - Footnote: bỏ "ties to BS Cash at 30 Nov 2026" → `YTD Nov 2026 = Jan–Nov 2026; YTD Oct 2026 = Jan–Oct 2026; Variance = Nov 2026 movement. Opening cash + Net CFO + Net CFI + Net CFF = Closing cash.`
  - Bỏ biến `bs = ctx["bs"]` khỏi hàm; không dùng `balance_sheet` key trong slide 14.
  - `cashflow_summary`/`cash_bullets` (nếu dùng) sửa "ties to BS cash" → "reconciles to closing cash".
- **Giữ lại:** bảng CFO Drivers Top 6 (YTD Nov 2026 vs YTD Oct 2026, Variance) + chart Cash Flow Bridge waterfall (Opening → CFO drivers → Other CFO → CFI → CFF → Closing). Nếu muốn thêm visual: có thể thêm 1 chart nhỏ monthly closing cash? Không cần; giữ 1 chart theo yêu cầu "Cashflow snapshot".
- **Kiểm tra:** chuỗi text của slide 14 không chứa `Balance Sheet`, `BS `, `Total Assets`, `Total Liabilities`, `Total Equity`, `BS Cash`; TOC cũng đổi theo; test tự động assert chuỗi cấm không xuất hiện trong slide 14 HTML.

### 4.14 Slide 15 — Thank You
- Chỉ thay logo (header). Nội dung giữ nguyên.

---

## 5. Thay đổi data layer — DOAU Viz & extracted_data

### 5.1 Sheet mới `YoY_Comparison` trong `DOAU_Viz_YYYY-MM.xlsx`
Lý do: gom toàn bộ số 2025/2026 phục vụ chart/bảng mới vào 1 sheet có công thức live + audit, không phá cấu trúc các sheet cũ (tránh vỡ CFA/extraction cũ). Cấu trúc đề xuất:

1. **Block A — Monthly P&L 2025 (Jan–Dec 2025)** (link external formulas tới `DOAU 2025` rows 103, 156, 157, 204, 216, 218, 219, 226, 126, 243; các cột G–R):
   - Metrics: `revenue`, `cogs`, `gross_profit`, `gm_pct` (formula), `admin_exp`, `sales_exp`, `total_opex`, `net_ordinary_income`, `interest`, `depreciation`, `ebitda`.
   - 12 tháng; có dòng `YTD Nov 2025` = SUM Jan–Nov.
2. **Block B — Monthly 2026 side-by-side** (link `Monthly_PnL` cho 2026; hoặc chỉ dùng `Monthly_PnL` sẵn có). Có thể bỏ block này nếu extraction đọc `Monthly_PnL` cho 2026; nhưng để tiện chart table nên có block tổng hợp `Revenue/GP/EBITDA` 2025 vs 2026 theo tháng.
3. **Block C — Quarterly & Cumulative YoY (2025 vs 2026)**:
   - Quarterly rows: `Q1 2025/2026`, `Q2`, `Q3`, `Q4 QTD (Oct–Nov)`, `YTD Nov` — cột: `Period | Revenue 2025 | Revenue 2026 | Δ Revenue | Δ% | Gross Profit 2025 | Gross Profit 2026 | EBITDA 2025 | EBITDA 2026 | Δ EBITDA | Δ%` (công thức SUM từ Block A/B; Q4 QTD chỉ Oct+Nov cho cả 2 năm, ghi chú rõ).
   - Cumulative rows: `Q1 YTD (Jan–Mar)`, `H1 YTD (Jan–Jun)`, `9M YTD (Jan–Sep)`, `YTD Nov (Jan–Nov)` — cùng cột Revenue/EBITDA 2025/2026 (và GP nếu cần), công thức SUM từ Jan đến cuối kỳ.
4. **Block D — Nov 2025 vs Nov 2026 P&L Snapshot** (cho slide 8): các dòng P&L line + 2 cột Nov 2025 / Nov 2026 + Δ$ / Δ% (link Block A cột Nov & `Monthly_PnL` cột Nov 2026); YTD Nov 2025/2026 + Δ.
5. **Block E — COGS Monthly 2025 vs 2026 (DL & FOH)**:
   - 2025 DL row 118, FOH row 155; 2026 `Monthly_PnL` rows `direct_labor`, `factory_oh`; thêm cột Δ / mix % 2025, 2026.
6. **Block F — YTD 2025 vs 2026 EBITDA** (hoặc bổ sung `ebitda_ytd25`, `ebitda_ytd26` vào `KPI_Summary`): EBITDA 2025 YTD Nov = SUM Block A row Jan–Nov = 190.140,97; EBITDA 2026 YTD = -1.573.636,08 (link từ `Monthly_PnL` hoặc `ytd_summary`).

### 5.2 Sheet mới `Sales_Mix_YoY` (khi có dữ liệu Nov 2025 — blocker D1)
- Nguồn 2025: file raw `FS DOAU Nov 25` sheet `Sales by cust` (cùng schema: Name, Date, Item, Amount, Total cost, Gross profit, key/Occurrence) → cần thêm cơ chế đọc file prior-year:
  - Đề xuất: thêm optional CLI/input `--prior-year-sales` hoặc tự động tìm `01_raw_drop/2025-11/*Sales by cust*.xlsx` / `02_inputs/2025/2025-11_FS.xlsx`; helper mới `src/report/prior_year_sales.py` (hoặc function trong `build_viz_workbook.py`) đọc sheet `Sales by cust`, áp dụng cùng logic eligibility như 2026:
    - `cost == 0` → excluded (Other/Adjustments)
    - customer intercompany list (so khớp tên với `Sales_by_Cust_Intercompany`/internal names) → intercompany, loại khỏi third-party mix
    - còn lại → third-party eligible rows; aggregate theo `Item` (SKU name) & `Customer` (Name).
  - Thêm bảng vào `Sales_Mix_YoY`:
    - `Nov 2025 Summary`: raw rows, eligible rows/sales, excluded sales, intercompany sales, other adjustments, total revenue 726.508,86.
    - `Customer Mix YoY`: Customer | Nov 2025 Sales | Nov 2025 Share | Nov 2025 Cost/GP? (nếu có từ Total cost) | Nov 2026 Sales | Share 2026 | Δ Sales | Δ Share pp | Status (continued/new/exited).
    - `SKU Mix YoY`: Item | Nov 2025 Sales | Share 2025 | Nov 2026 Sales | Share 2026 | Δ Share pp | GM% 2026 | Status.
    - Sort/gồm tất cả các tên (không chỉ top 8) để EXCO chọn top movers; `TOTAL` rows reconcile.
  - Nếu 2025 chỉ có pivot aggregated (không có cost): vẫn làm mix share; GM 2025 để trống/"n/a" thay vì bịa.
- `Audit_Log` entries cho từng external link & aggregation; `12M_Check` reconciliation:
  - Nov 2025 eligible sales + intercompany + other adj = Nov 2025 Total Revenue (726.508,86 từ `DOAU 2025`; nếu lệch do store sales/other revenue thì ghi rõ adjustments).
  - Nov 2025 & 2026 third-party totals tie tương ứng.

### 5.3 Sửa naming/key OPEX trong `extract_from_viz.py` & `exco_insights.py`
- Trong `extract_from_viz.py:306-310`, map rõ:
  - `month_prior_year` (từ cột `Month 2025` = Nov 2025)
  - `month_current` (từ cột `Month 2026` = Nov 2026)
  - `yoy_pct`, `ytd_25`, `ytd_26`
  - Giữ alias cũ `oct25`/`oct26` (trỏ đúng giá trị mới) trong 1 sprint để không vỡ consumer/test; ghi chú deprecated.
- `opex_deep_dive.top_drivers`: đổi sang fields `prior_year_month`, `current_month`, `delta`, `yoy_pct`, `ytd_25`, `ytd_26`; sửa `generate_exco_report.py:941-972` và `exco_insights.py:382-407` dùng đúng fields/kỳ. Không còn label "Oct 2026" cho dữ liệu Nov 2025.
- `opex_deep_dive.series_2025/2026` đã đúng (2025 & 2026 monthly); giữ nguyên.

### 5.4 Key mới trong `extracted_data.json` (backward-compatible)
| Key | Cấu trúc | Dùng cho |
| :--- | :--- | :--- |
| `monthly_trend_2025[i]` (mở rộng) | thêm `cogs`, `gross_profit`, `gm_pct`, `admin_exp`, `sales_exp`, `total_opex`, `net_operating_income`, `interest`, `depreciation`, `ebitda` (giữ `month`, `revenue`) | Slide 3 GP chart, S8, S9, S10 |
| `quarterly_yoy` | list `{period, revenue_2025, revenue_2026, gross_profit_2025, gross_profit_2026, ebitda_2025, ebitda_2026, ...}` cho Q1,Q2,Q3,Q4 QTD,YTD Nov | Slide 4 |
| `cumulative_yoy` | list `{period: "Q1"/"H1"/"9M"/"YTD Nov", revenue_2025, revenue_2026, ebitda_2025, ebitda_2026}` | Slide 4 chart |
| `ytd_summary.ebitda_ytd25`, `ebitda_ytd26` | float | Slide 3, 4, 8 |
| `nov_2025` / `monthly_2025_nov` | dict hoặc phần tử `monthly_trend_2025[-2]` map theo tháng (Nov) | Slide 8 |
| `cogs_monthly[i].direct_labor_2025`, `factory_oh_2025` (hoặc `cogs_monthly_2025`) | float lists theo tháng | Slide 10 |
| `sales_mix_yoy` | `{items: [...], customers: [...], totals: {...}}` (chỉ có khi D1 được cung cấp) | Slide 6, 7 |
| `opex_deep_dive.line_items[i]` | thêm `month_prior_year`, `month_current`, `delta`, `yoy_pct` (giữ alias cũ) | Slide 9 |
| `report_metadata.sources` | bổ sung source mapping cho các key mới (Viz sheet + source rows) | Traceability |

### 5.5 Audit / reconciliation bắt buộc
- `Audit_Log`: mỗi external formula link mới (2025 monthly P&L 10 metrics × 11/12 tháng; COGS 2 metrics × 11 tháng; YTD EBITDA; mix 2025 nếu có) đều có dòng `Metric_ID, Viz_Sheet, Viz_Cell, Source_Year, Source_File, Source_Sheet, Source_Cell, Formula, Status`.
- `Figure_Calc`: thêm rows cho mỗi bảng/chart mới trên Exco (ví dụ `EXCO-S3-F01` Performance Scorecard, `EXCO-S3-F02` GP chart, `EXCO-S4-F01` cumulative YoY, `EXCO-S6-F01` SKU mix, `EXCO-S7-F01` Customer mix, `EXCO-S8-F01` P&L YoY, `EXCO-S9-F01` OPEX YoY, `EXCO-S10-F01` COGS YoY, `EXCO-S14-F01` Cash snapshot) — hoặc nếu `Figure_Calc` chỉ dành cho PDF pages thì thêm block "Exco Figures" riêng trong sheet, vẫn trace được.
- `12M_Check`:
  - Monthly 2025 sums (Jan–Nov) = `KPI_Summary` YTD 2025: Revenue 15.452.441,35; COGS 14.397.196,83; GP 1.055.244,52; Admin 830.223,37; Sales 406.417,15; Total OPEX 1.236.640,52; EBITDA 190.140,97 (theo row 243).
  - Monthly 2026 sums = YTD 2026 (existing checks).
  - Quarterly Q1–Q3 sum = cumulative 9M; Q4 QTD = Oct+Nov; cumulative YTD Nov = annual monthly sum.
  - COGS 2025 DL (1.064.044,77) + FOH (1.665.089,71) = KPI YTD 2025; tương tự 2026 (922.433,37 + 1.802.543,33).
  - Mix 2025 reconciliation (nếu có) với total revenue Nov 2025.
- `extract_from_viz.py`: thêm `_require_reconciles` cho quarterly/cumulative/monthly 2025 vs YTD 2025; fail pipeline nếu lệch (tolerance hiện có 1.0 USD).
- Không đổi các sheet/number gốc khác (Monthly_PnL existing rows, KPI_Summary existing rows, Cash_Flow, AR_AP_BS, Top_Customer_SKU) trừ việc thêm block mới/không phá layout cũ.

### 5.6 Traceability matrix (mọi bảng/chart mới → DOAU Viz → nguồn)

| Slide | Bảng / Chart mới | DOAU Viz | Nguồn gốc FS |
| :-: | :--- | :--- | :--- |
| 3 | Performance Scorecard (1 bảng gộp) | `KPI_Summary` + `YoY_Comparison` (EBITDA YTD 2025/26) + `Monthly_PnL` | `DOAU 2026`/`DOAU 2025` |
| 3 | Gross Profit 2025 vs 2026 chart | `YoY_Comparison` Block A/B (GP) | `DOAU 2025` row 157; `DOAU 2026`/`Monthly_PnL` |
| 4 | Cumulative YTD Rev & EBITDA 2025 vs 2026 | `YoY_Comparison` Block C | `DOAU 2025` rows 103, 243; `Monthly_PnL` 2026 |
| 6 | SKU Mix YoY table + diverging chart | `Sales_Mix_YoY` (mới) | `Sales by cust` Nov 2025 (mới) + Nov 2026 (`Top_Customer_SKU`) |
| 7 | Customer Mix YoY table + diverging chart | `Sales_Mix_YoY` (mới) | `Sales by cust` Nov 2025 + Nov 2026 |
| 8 | P&L YoY table + chart | `YoY_Comparison` Block D + `KPI_Summary` + `Monthly_PnL` | `DOAU 2025` & `DOAU 2026` |
| 9 | OPEX YoY tables + monthly chart | `OPEX_YoY` (rows 4–27 & 29–41) | `DOAU 2025` rows 204/216/218 & line items; `DOAU 2026` |
| 10 | COGS YoY table + chart | `KPI_Summary` + `YoY_Comparison` Block E | `DOAU 2025` rows 118/155; `DOAU 2026` |
| 14 | Cash Flow Snapshot KPIs / CFO table / bridge | `Cash_Flow` + `cash_flow_ytd` (existing) | `CF` |
| 1–15 | Logo | asset `templates/dan-d-pak-no-bg.png` | — |

---

## 6. File impact map

| File | Thay đổi dự kiến |
| :--- | :--- |
| `templates/dan-d-pak-no-bg.png` | Thêm vào git (asset nguồn, giữ nguyên bytes RGBA) |
| `src/report/assets/dandpak_logo.png` | (Nếu Q7=yes) thay bằng bản RGBA trong suốt để CFA + Exco dùng chung; nếu không, giữ và chỉ Exco trỏ file templates |
| `src/report/generate_exco_report.py` | Logo path (1357), CSS `.exco-logo` (125), cover logo (`_slide_cover` 452–476), slide 3 merge table + GP chart (`_slide_exec` 511–631), slide 4 chart/KPI/bullets (`_slide_quarterly` 634–663), slide 6/7 mix table + chart (`_slide_sku` 699–763, `_slide_customer` 766–831), slide 8 (`_slide_pl` 834–891), slide 9 (`_slide_opex` 901–993), slide 10 (`_slide_cogs` 996–1058), slide 14 (`_slide_bs_cash` 1223–1325 → `_slide_cashflow_snapshot`), TOC/section labels (71–91), `SLIDE_STYLE_VARS` (189–277), imports, `export_exco_pptx` logo handling (1475, 1751–1757) |
| `src/report/exco_charts.py` | Thêm: `gross_profit_yoy_svg`, `quarterly_cumulative_yoy_svg`, `mix_shift_svg`, `pl_yoy_svg`, `opex_yoy_svg`, `cogs_yoy_svg`; có thể thêm helper `_grouped_column`/`_diverging_bar`; giữ `chart_spec_attr` spec hợp lệ (`kind` column/bar/waterfall) cho tests; giữ 12 chart tổng (thay thế 1-1 trên các slide 3,4,6,7,8,9,10,14) |
| `src/report/exco_insights.py` | Cập nhật `exec_highlights`, `quarterly_bullets` (YoY), `sku_bullets`, `customer_bullets` (mix Δ pp), `pl_bullets` (YoY), `opex_bullets` (fix bug Oct→Nov 2025; YoY), `cogs_structure_bullets` (mix 2025→2026), `cashflow_summary`/`cash_bullets` (bỏ "BS cash"), thêm helper đọc 2025 series (`_monthly_2025`, `_ebitda_ytd25`, `_mix_rows`) |
| `src/report/build_viz_workbook.py` | Thêm sheet `YoY_Comparison` (blocks A–F) + external links tới `DOAU 2025`/`DOAU 2026`; thêm sheet `Sales_Mix_YoY` + helper đọc prior-year `Sales by cust` (nếu D1 có); ghi `Audit_Log`, `Figure_Calc`, `12M_Check`; giữ nguyên các sheet cũ |
| `src/report/extract_from_viz.py` | Extract `monthly_trend_2025` full fields, `quarterly_yoy`, `cumulative_yoy`, `ytd_summary.ebitda_ytd25/26`, `cogs_monthly` 2025 fields, `sales_mix_yoy`, `opex_deep_dive` key rename + aliases; thêm reconcile checks; metadata sources |
| `src/report/exco_visual_review.py` | Không đổi threshold; (optional) thêm check text cấm "Balance Sheet"/"BS " trên slide 14 hoặc để test riêng; kiểm tra chart height/fill sau layout mới |
| `src/report/tests/exco_fixture.py` | Bổ sung dữ liệu fixture cho 2025 monthly P&L/EBITDA, quarterly_yoy, cumulative_yoy, cogs 2025, sales_mix_yoy, opex keys mới (giữ tính generic period Feb 2027) |
| `src/report/tests/test_exco_pptx_export.py` | Cập nhật cover_pictures/cover_shapes (thêm logo cover), kiểm tra logo PPTX có alpha/không nền trắng, slide 14 không chứa balance sheet text |
| `src/report/tests/test_exco_chart_assets.py` / `test_exco_html_cleanup.py` / `test_exco_visual_review.py` | Cập nhật số chart/kinds nếu thay đổi; assert slide 3 chỉ 1 bảng; assert slide 14 title "Cash Flow Snapshot", không có "Balance Sheet"/"Total Assets"/"BS Cash"; assert charts YoY có series 2025/2026; test logo asset RGBA/alpha; test mix YoY (fixture) |
| `docs/03_CHART_DATA_SOURCES.md`, `README.md`, `src/report/README.md` | Cập nhật tên slide 14, danh sách chart/sheet mới, mapping 3 tầng cho các bảng/chart mới |
| `04_reports/2026-11/*`, `03_audit_check/2026-11/*` | Không sửa tay; regenerate bằng pipeline `python run.py --period 2026-11 --format exco` (chỉ sau khi plan được duyệt và code xong) |

---

## 7. Kế hoạch triển khai theo phase

> Branch đề xuất: `feature/exco-yoy-mix-redesign` (không commit trực tiếp `main`; commit nhỏ theo phase; chỉ stage explicit paths).

### Phase 0 — Chốt quyết định & thu thập dữ liệu (blocking)
- Bạn xác nhận Q1–Q3, Q5–Q7 ở mục 3.
- Bạn cung cấp file Nov 2025 (`Sales by cust`/`GP` raw hoặc export giao dịch) — nếu không có, chốt fallback data gap cho slide 6–7.

### Phase 1 — Data layer (Viz + extraction + tests)
1. Sửa `build_viz_workbook.py`: thêm sheet `YoY_Comparison` (blocks A–F) + links/formulas + Audit_Log + Figure_Calc + 12M_Check.
2. Thêm `Sales_Mix_YoY` + prior-year ingestion (khi có file).
3. Sửa `extract_from_viz.py`: extract keys mới, sửa key OPEX + alias, thêm reconciles.
4. Cập nhật `exco_fixture.py` + tests data layer.
- Verify: `python -m pytest src\report\tests -q`; chạy `python run.py --period 2026-11 --format exco` (hoặc build viz/extract riêng nếu muốn nhanh) và kiểm tra `DOAU_Viz_2026-11.xlsx` có sheet mới + `extracted_data.json` có keys mới + reconciliation pass.

### Phase 2 — Logo & Cover (slide 1 + global)
1. Thêm asset, đổi path, sửa CSS `.exco-logo`, thêm `.cover-logo`.
2. Sửa PPTX export logo (dùng PNG gốc/omit_background, cover logo).
3. Tests logo alpha/no white box; render slide 1 & 2 kiểm tra.
- Verify: pixel check vùng logo (không có pixel trắng #FFFFFF bao quanh); PPTX slide 1 có 2 pictures; test pass.

### Phase 3 — Slide 3 & Slide 4
1. `_slide_exec`: gộp bảng, GP chart, highlights mới, style vars.
2. `_slide_quarterly`: cumulative YoY chart, KPI strip, bullets, footnote.
3. Chart functions + tests.
- Verify: render slide 3/4 xem trực quan; `exco_visual_review` pass; đối chiếu số với bảng mục 2.4.

### Phase 4 — Slide 6, 7, 8, 9, 10 (YoY/mix)
1. Slide 6/7: mix tables + diverging charts + bullets (phụ thuộc D1).
2. Slide 8: P&L YoY table + chart + bullets.
3. Slide 9: fix bug OPEX driver table + YoY chart + bullets.
4. Slide 10: mix table + YoY chart + fix fill WARN.
- Verify: visual review pass (target 0 FAIL, 0 WARN nếu được); đối chiếu số 2025/2026; test charts.

### Phase 5 — Slide 14 Cash Flow Snapshot + TOC + docs
1. Rename/rebuild slide 14 (bỏ toàn bộ Balance Sheet text), KPI strip cash-flow, footnote.
2. Đổi `AGENDA_SECTIONS` / `SLIDE_SECTION` mục 05; cập nhật docs/README.
3. Test assert không còn forbidden strings trên slide 14/TOC.
- Verify: grep HTML slide 14 không có "Balance Sheet"/"BS Cash"/"Total Assets"; visual review pass.

### Phase 6 — Regenerate, QA & independent audit
1. `python run.py --period 2026-11 --format exco` (full pipeline, có Excel COM recalc; nếu môi trường không có Excel thì ghi rõ lý do và dùng `--skip-recalc` theo quy trình hiện có).
2. `python -m pytest src\report\tests -q`.
3. Kiểm tra `04_reports/2026-11/exco_visual_review.md` gate PASS; xem PNG các slide thay đổi; mở PPTX kiểm tra logo trong suốt + slide 14.
4. Independent review (fresh context subagent/reviewer) theo hub rule 14 + user sign-off (high-risk). Ghi handoff + audit report.

---

## 8. Acceptance criteria (testable)

- [ ] **AC1 Logo:** cả 15 slide HTML dùng `templates/dan-d-pak-no-bg.png`; render không còn khung nền trắng quanh logo (không có vùng pixel trắng đặc bao quanh logo); PPTX nhúng logo giữ alpha (không có khung trắng); slide 1 có logo mới; tỷ lệ logo đúng 279:181.
- [ ] **AC2 Slide 3:** chỉ còn **1 bảng** (merge 2 bảng cũ) với đủ Nov 2026 + YTD 2025 + YTD 2026 + YoY; chart Gross Profit 2025 vs 2026 hiển thị đúng số (YTD 2025 $1.06M vs 2026 ($603K); monthly GP 2025 & 2026).
- [ ] **AC3 Quarterly cumulative:** chart + data cumulative YTD Q1/H1/9M/YTD Nov cho Revenue & EBITDA 2025 vs 2026 xuất hiện (slide 4 theo đề xuất; nếu Q2 chốt slide 3 thì ở slide 3), số khớp bảng 2.4; dữ liệu có trong `YoY_Comparison` + `quarterly_yoy`/`cumulative_yoy`.
- [ ] **AC4 SKU & Customer mix:** slide 6 & 7 hiển thị Nov 2025 vs Nov 2026 (sales, share, Δ pp) và chart Δ share; dữ liệu lấy từ `Sales_Mix_YoY` + `sales_mix_yoy`; reconcile với total revenue từng tháng. (Nếu chưa có file Nov 2025: AC này FAIL có chủ đích và ghi rõ blocker, không bịa số.)
- [ ] **AC5 Slide 8/9/10 YoY + chart:** cả 3 slide có bảng so sánh 2025 vs 2026 (hoặc YTD/Nov tương ứng) và chart có series 2025 & 2026; slide 9 không còn label "Oct 2026" cho dữ liệu Nov 2025; số khớp nguồn `DOAU 2025`/`DOAU 2026`.
- [ ] **AC6 Slide 14 Cash Flow Snapshot:** title "Cash Flow Snapshot"; không còn chuỗi "Balance Sheet", "BS ", "BS Cash", "Total Assets", "Total Liabilities", "Total Equity" trên slide 14 và TOC; KPI strip gồm Opening / CFO / CFI / CFF / Closing; giữ CFO drivers table + Cash Flow Bridge waterfall; closing cash reconcile = 663.203,92.
- [ ] **AC7 DOAU Viz traceability:** mọi bảng/chart mới đều có sheet/cell trong `DOAU_Viz_2026-11.xlsx`, có dòng `Audit_Log` và `Figure_Calc` (hoặc block Exco Figures), `12M_Check` pass; không hardcode số/tháng trong code generator (trừ label định dạng).
- [ ] **AC8 Chất lượng & gate:** `python -m pytest src\report\tests -q` pass toàn bộ; `exco_visual_review` 0 FAIL (mục tiêu 0 WARN); PPTX structure check PASS; 15 slide; không clip/overlap/overflow; chart height ≥300px; table font ≥11.5px; bullet font ≥13px.
- [ ] **AC9 Regression:** slide 5, 11, 12, 13, 15 nội dung không đổi (chỉ logo); header/footer đúng số trang; TOC khớp slide; artifact regenerated 2026-11.

---

## 9. Ý tưởng slide bổ sung (optional — bạn quyết định)

1. **"YoY P&L Bridge — Nov 2025 → Nov 2026 / YTD 2025 → YTD 2026"** (1 slide mới sau slide 8 hoặc thay waterfall cũ): waterfall/bridge giải thích chênh lệch EBITDA/Gross Profit do Revenue, COGS, OPEX; dữ liệu đã có sẵn từ `YoY_Comparison` (không cần thêm nguồn). Hữu ích nếu muốn đi sâu "vì sao thay đổi".
2. **"Sales Mix Shift — SKU & Customer"** (1 slide riêng): nếu bảng 6–7 cột + chart trên slide 6/7 quá dày, tách thành 1 slide tổng hợp top gainers/losers cả SKU và Customer (cần dữ liệu Nov 2025).
3. **"Cash Flow Drivers vs Prior Period"**: hiện slide 14 đã có CFO drivers YTD Nov vs YTD Oct (variance tháng) — có thể thêm 1 dòng/bullet so sánh với cùng kỳ 2025 nếu có dữ liệu CF 2025 (hiện chưa thấy CF 2025 trong workbook → không khả thi nếu không có nguồn).
- **Khuyến nghị:** giữ 15 slide; chỉ thêm slide 1 nếu bạn muốn câu chuyện YoY sâu hơn. Nếu thêm slide phải cập nhật `TOTAL_SLIDES`, `AGENDA_SECTIONS`, `SLIDE_SECTION`, `exco_visual_review.CONTROL_SLIDES/CLOSING_SLIDES/CHART_HEIGHT_SLIDES`, tests và TOC.

---

## 10. Rủi ro & giảm thiểu

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Không có dữ liệu Nov 2025 theo SKU/Customer (D1) → không thể làm mix comparison | **High** | Yêu cầu user gửi file raw Nov 2025; build helper ingestion + gate; nếu không có, hiển thị data gap rõ ràng, không bịa số; giữ AC4 ở trạng thái blocked |
| Bảng nhiều cột (5–7 cột) làm font < 11.5px / tràn / overlap | Medium | Đổi layout `two-col` cân bằng cho slide 6/7; rút gọn còn 6 cột; giảm số dòng; kiểm soát bằng `exco_visual_review` + tests; điều chỉnh `SLIDE_STYLE_VARS` |
| Số 2025 không khớp do khác định nghĩa EBITDA/COGS (row 243 vs KPI) | Medium | Dùng đúng công thức nguồn (EBITDA = Net operating income + Interest + Depreciation, rows 243/246); thêm reconcile checks trong `12M_Check` & `extract_from_viz`; fail pipeline nếu lệch > 1 USD |
| Slide 9 sửa bug làm thay đổi narrative cũ ("down $5K vs Oct") | Low | Cập nhật bullets + test; ghi rõ trong handoff rằng số cũ là mislabeled, số mới là Nov 2025 vs Nov 2026 |
| Q4 2025 full quarter vs 2026 QTD gây hiểu nhầm | Medium | Dùng cumulative YTD Nov cho cả 2 năm; Q4 QTD (Oct–Nov) label rõ; footnote giải thích |
| PPTX logo vẫn dính nền do screenshot/CSS | Medium | Dùng PNG gốc RGBA hoặc `omit_background=True` + test pixel/alpha; kiểm tra cả slide 1 |
| Test cũ fail do đổi số slide/chart/cover shapes | Low | Cập nhật test có chủ đích + thêm test mới; không xóa test cũ khi chưa thay bằng assert tương đương |
| Pipeline cần Excel COM recalc; môi trường có thể không có Excel | Low | Giữ cơ chế hiện có (`--skip-recalc` fallback); ghi rõ command/evidence trong handoff |

---

## 11. Definition of Done / Handoff

- [ ] User duyệt plan + trả lời Q1–Q7 + cung cấp dữ liệu Nov 2025 (hoặc chốt fallback).
- [ ] Code trên branch `feature/exco-yoy-mix-redesign`, commits nhỏ theo phase, không đụng file protected bằng tay.
- [ ] `DOAU_Viz_2026-11.xlsx` + `extracted_data.json` regenerated qua pipeline, có sheet/key mới + reconciles pass.
- [ ] 15 slide regenerated: HTML, PNG, PPTX, `exco_visual_review.md/.json` gate PASS.
- [ ] Tests pass (bao gồm test mới cho logo, slide 3 merge, YoY charts, slide 14 no-BS, mix YoY).
- [ ] Independent audit + handoff ghi rõ: files changed, commands + output, evidence (file:line, ảnh render), residual risks (nếu D1 chưa có), updated `docs/03_CHART_DATA_SOURCES.md`.
- [ ] Báo cáo lại bằng tiếng Việt, kèm đường dẫn artifact mới.

---

## 12. Việc cần bạn làm ngay để tôi bắt đầu implement

1. **Xác nhận Q1–Q3, Q5–Q7** ở mục 3 (chỉ cần trả lời ngắn: "OK theo đề xuất" hoặc sửa từng câu).
2. **Gửi file dữ liệu bán hàng Nov 2025** (raw FS `FS DOAU Nov 25` có sheet `Sales by cust` + `GP`, cùng format file Nov 2026) — đây là blocker cho slide 6–7.
3. Nếu muốn thêm slide optional nào ở mục 9, nói rõ để tôi đưa vào phạm vi (nếu không, mặc định giữ 15 slide).
