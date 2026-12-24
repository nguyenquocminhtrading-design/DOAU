# MASTER PLAN — DOAU Exco Monthly Report: Fix Cover PPTX × Chart/Table-First Layout × Monthly Visual Review

> **Ngày:** 2026-12-24
> **Owner / Agent:** OpenCode agent (plan mode)
> **Status:** DRAFT — chờ user duyệt trước khi implement
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Route:** multi-intent — `bug_diagnosis_and_fix` (P0 cover ghost) + `feature_build_end_to_end` (16-slide monthly generator) + `chart_data_visualization` (layout chart/table-first) + `financial_accounting_audit` (số liệu phải trace được)
> **Personas:** `fullstack-architect.md`, `fa-auditor.md`, `frontend-specialist.md`
> **Checklists:** `evals/checklists/code-quality.md`, `file-hygiene.md`, `ui-design.md`, `financial-audit.md`
> **Nguyên tắc:** Ponytail (YAGNI → Reuse → Stdlib → Existing dep → New dep). Không thêm package mới. Không sửa dữ liệu gốc. Không đổi định nghĩa số liệu kế toán nếu chưa có xác nhận của finance.

---

## 0. Inputs & Evidence đã kiểm tra (2026-12-24)

| Nguồn | Nội dung xác nhận |
| :--- | :--- |
| `run.py` | Pipeline 4 bước: resolve inputs → build `DOAU_Viz` → `extracted_data.json` → render CFA/Exco. `--format exco` gọi `generate_exco_report` (14 slide) rồi `render_multi_page_report(exco_mode=True)` (PNG + PDF) rồi `export_exco_pptx`. |
| `src/report/generate_exco_report.py` | `TOTAL_SLIDES = 14`; `export_exco_pptx()` (dòng 1522–1998): chụp ảnh `cover_backgrounds`, `svgs` (mọi `<svg>` không có `data-chart-spec`, không phải logo), `logos`; chart `data-chart-spec` được vẽ bằng **Plotly PNG** (`render_plotly_chart`, dòng 1964–1966). `add_native_chart()` (dòng 1640) được định nghĩa nhưng **không được gọi** (dead code). |
| `src/report/build_exco_master_candidate.py` | Post-processor một lần cho 2026-11: đọc `04_reports/2026-11/DOAU_Exco_Report_2026-11_ghost_fixed.html` (14 slide) → 16 slide `master_candidate`. Hardcode nặng: `Nov` ×22, `2026` ×33, 13 literal số liệu (`91.4`, `34.5`, `82.3`, `642`, `750`, `2.80`, `57%`…), 20 chỗ `to confirm`. |
| `04_reports/2026-11/DOAU_Exco_Report_2026-11_master_candidate.html` | 16 `.exco-slide-container`. Slide 1 = 1 `<svg>` full-slide (ảnh nền base64 + gradient) + `.cover-content` (brand, tagline, divider, title, period, 3 chip `.cover-period.cover-chip-*`). |
| `04_reports/2026-11/DOAU_Exco_Report_2026-11_master_candidate.pptx` | Slide 1 (đọc bằng python-pptx): `PICTURE 0.00,0.00 20.00×11.25 in` (bg toàn slide) + 10 shape chữ native (brand, tagline, title, period, 3 chip shape + 3 textbox chip). Tổng cộng 11 shape — **ảnh nền đã bake sẵn chữ HTML, rồi chữ native vẽ đè lên** → ghost/doubled text đúng như screenshot user gửi. |
| `src/report/render_playwright.py` | Đã có vòng lặp từng slide: chụp `exco_slide_NN.png`, check `overflowingElements`, `textOverflow`, `overlaps` (raise nếu Exco fail). **Chưa có** metric mật độ nội dung / tỷ trọng chart-table / báo cáo review theo slide. |
| `src/report/plotly_charts.py` | `render_plotly_chart()` với waterfall có `range=[-650, 2950]` hardcode; bar cắt nhãn ở 28 ký tự (`short_cats`); column hỗ trợ nhiều series + giá trị âm. |
| `03_audit_check/2026-11/extracted_data.json` | 33 key gốc; các key cần cho redesign đều có sẵn: `monthly_trend`, `quarterly_summary`, `ytd_summary`, `balance_sheet`, `cash_flow`, `opex_deep_dive` (`series_2025`, `series_2026`, `line_items`, `top_drivers`), `inventory_breakdown`, `ar_aging`, `ap_aging`, `top_items`, `top_customers`. `inventory_skus` chỉ có `name` + `asset_value` (không có tuổi tồn kho). |
| Render 16 slide master candidate ra PNG (Playwright, 1280×720) | Đã xem trực quan từng slide 1–16 (xem bảng mục 3.3). |
| `python -m pytest src\report\tests -q` | **7 passed in 0.45s** (baseline trước khi sửa). |
| `git status` | Clean working tree tại thời điểm lập plan. |

---

## 1. Goal (Mục tiêu)

Sau khi hoàn thành plan này, mỗi tháng chỉ cần chạy pipeline hiện có (`python run.py --period YYYY-MM --format exco` hoặc `--format all`) là có:

1. **PPTX 16 slide không còn lỗi trang bìa** (không ghost/doubled text; chữ bìa là native shape sửa được).
2. **Layout "Chart & Table First"**: mỗi trang dữ liệu có chart/table chiếm phần lớn diện tích, không còn mảng trống lớn; bullet phân tích ngắn gọn 2–3 ý, đọc được trong 3–5 giây.
3. **Vòng lặp review tự động mỗi tháng**: chụp từng trang → tính metric layout → xuất `04_reports/<YYYY-MM>/exco_visual_review.md` gồm bullet phân tích ngắn cho từng slide (fill %, visual share, lỗi tràn/overlap, FA takeaway) → gate fail nếu slide không đạt ngưỡng.
4. **Chạy được cho mọi tháng** (không hardcode Nov 2026); 2026-11 được regenerate làm bằng chứng đối chiếu.

**Không nằm trong phạm vi (Out of scope):** đổi logic extraction (`build_viz_workbook.py`, `extract_from_viz.py`), đổi nguồn/định nghĩa số liệu kế toán, báo cáo CFA A4 (EN/VI), xóa/đổi tên file trong `99_archive/`, thêm dependency mới.

---

## 2. Chẩn đoán hiện trạng

### 2.1 Luồng hiện tại

```text
run.py --format exco
  └─ generate_exco_report(data_file, 04_reports/<P>/DOAU_Exco_Report_<P>.html)   → 14 slide (CSS gốc)
  └─ export_inline_chart_svgs(html)                                              → chart_assets/*.svg
  └─ render_multi_page_report(exco_mode=True)                                     → rendered_pages/exco_slide_NN.png + PDF
  └─ export_exco_pptx(...)                                                        → DOAU_Exco_Report_<P>.pptx
                                                                                     (chart = Plotly PNG; SVG khác = screenshot)

Nhánh one-off 2026-11 (không nằm trong run.py):
  ghost_fixed.html (bản chụp 14 slide 2026-11) ──► build_exco_master_candidate.py ──► master_candidate.html (16 slide) ──► export_exco_pptx ──► master_candidate.pptx
```

### 2.2 P0 — Bug trang bìa PPTX (ghost text)

**Root cause (đã xác nhận bằng code + shape dump):**

- Trong `export_exco_pptx`, selector `svgs` lấy mọi `<svg>` không phải biểu đồ/logo:
  `svg:not([data-chart-spec]):not(.exco-logo):not(.exco-logo-svg)`.
- Slide bìa có 1 `<svg>` `position:absolute; inset:0; width:100%; height:100%; z-index:0` (ảnh nền + gradient).

- `slide_el.locator("svg").nth(v["idx"]).screenshot(...)` chụp **toàn bộ vùng bounding box của SVG theo pixel đang render**, tức là gồm cả `.cover-content` (brand, tagline, title, period, 3 chip) vẽ đè phía trên → ảnh nền PICTURE đã chứa sẵn chữ.
- Sau đó exporter vẫn tạo text box native cho `.cover-brand`, `.cover-tagline`, `.cover-title`, `.cover-period` và shape + text cho chip → **chữ xuất hiện 2 lần lệch nhau** (font/khấu trừ khác nhau giữa HTML Segoe UI và PPTX Aptos).
- Ngoài ra HTML bìa có lỗi trình bày riêng: CSS `.master-candidate.cover-slide .cover-title { position:absolute; top:370px; left:80px; width:660px }` chồng lên `.cover-content` flow → tagline đè tiêu đề, thanh đỏ chồng chữ "Monthly Exco Report", period căn giữa lệch, chip 1 wrap 2 dòng ("Revenue $2.60M | +91.4% MoM"), nhiều khoảng trống thừa.

**Hướng sửa (đề xuất):**

1. Trong HTML bìa: bỏ absolute positioning cho chữ; dùng 1 flex column duy nhất trong `.cover-content`:
   brand → tagline → divider → title → period → hàng 3 chip (`display:grid; grid-template-columns: repeat(3, 1fr); gap:16px; width:100%`), chip `white-space:nowrap`, giảm font vừa khung.
2. Trong `export_exco_pptx`: **không** đưa `<svg>` background của cover vào danh sách `svgs` screenshot chữ. Cách gọn nhất: khi xử lý slide có `.cover-slide`, tạm set `.cover-content{visibility:hidden}`, chụp 1 ảnh nền cho SVG đó (chỉ còn ảnh + gradient), khôi phục visibility, rồi vẫn tạo native shapes cho `.cover` như hiện tại. Hoặc chuyển HTML cover sang `.cover-bg` + `.cover-overlay` (exporter đã có nhánh `cover_backgrounds` chụp riêng 2 lớp decorative) — chọn 1 hướng khi implement, test bằng shape dump.
3. Thêm test hồi quy: slide 1 chỉ có **1** PICTURE (nền) và không có picture nào khác phủ text; số text shape = đúng số phần tử `.cover-*` (brand/tagline/title/period + 3 chip ×(shape+text)).

**Acceptance P0:** mở PPTX trong PowerPoint, slide 1 hiển thị 1 lớp chữ, không đè, 3 chip 1 dòng, giống HTML; test tự động pass; render lại 2026-11 `DOAU_Exco_Report_2026-11_master_candidate.pptx` (hoặc file chuẩn mới) đối chiếu.

### 2.3 P1 — Layout "chưa full nội dung", chart/table quá nhỏ (bằng chứng: render 16 slide 2026-11 ngày 2026-12-24)

| # | Slide | Hiện trạng quan sát được | Vấn đề chính |
| :-: | :--- | :--- | :--- |
| 1 | Cover | HTML: tagline đè title, divider chồng chữ, chip wrap 2 dòng; PPTX: ghost chữ | P0 bug + spacing |
| 2 | Table of Contents | 8 thẻ grid chiếm ~2/3 trên; trống ~30% đáy | Không stretch full body |
| 3 | Executive Summary | 2 bảng bên trái chỉ chiếm nửa trên cột; card bullets bên phải ~70% trống; đáy trống ~30% | Bảng không stretch; card phải rỗng |
| 4 | Quarterly Run-Rate | Chart chỉ có cột Revenue (~330px giữa card ~1180px); EBITDA chỉ là dòng chữ dưới trục; đáy trống ~25% | Chart không phải chart Revenue vs EBITDA thật; quá nhỏ |
| 5 | Working Capital & CCC | Chỉ KPI band + 4 thẻ "To be confirmed"; ~75% slide trống | Thiếu visual; gần như trang trắng |
| 6 | Sales Trajectory | Chart full width nhưng thấp (~165/720 đơn vị), đáy trống ~25%; chỉ 1 bullet | Chart thiếu chiều cao; bullet mỏng |
| 7 | Sales by SKU | Bảng trái dừng ~60% card (trống ~35% dưới); hbar phải nhãn bị cắt "…", bar nhỏ; đáy trống ~20% | Bảng/hbar không full height; truncate tên |
| 8 | Sales by Customer | Giống slide 7 | Như trên |
| 9 | Monthly & YTD P&L | Bảng trái dừng ~65%; waterfall phải nhỏ (axis Plotly hardcode `[-650, 2950]`); đáy trống ~25% | Waterfall nhỏ; axis không động |
| 10 | COGS & OPEX | 3 bảng + 1 card bullets, không chart; nửa dưới trống ~35% | Thiếu visual; đáy trống |
| 11 | Inventory | Bảng trái dừng ~65%; card phải chỉ 3 bullet, trống ~75% card; không chart | Thiếu visual mix tồn kho |
| 12 | AR Aging | Chart trái nhỏ; bullet thứ 3 sát/jam vào header bảng phải; đáy trống ~25% | Bullet chen table; chart nhỏ |
| 13 | AP Aging | Tương tự 12 (bucket >90d âm cần hiển thị đúng) | Như trên |
| 14 | Balance Sheet & Cash Flow | 2 bảng + 2 bullet; đáy trống ~40%; bullet sát hàng cuối bảng | Không chart; bảng co giữa card |
| 15 | Key Takeaways & Decisions | 2 card bullets + bảng actions; đáy trống ~35%; toàn bộ "To confirm" | Bảng không fill; thiếu số liệu dẫn dắt |
| 16 | Appendix | 2 card ngắn; đáy trống ~40% | Không fill chiều cao |

Ngoài ra: `.exco-card`/`.col-stack` không có `flex:1`/`height:100%`; chữ trong card dùng `font-size: 14px` bullet / `12px` table nên vùng nội dung bị "co" lại thành dải trên, để lại khoảng trắng phía dưới.

### 2.4 P2 — Nợ kỹ thuật cho "mỗi tháng"

1. **14 vs 16 slide:** `run.py --format exco` chỉ ra 14 slide bản cũ; layout 16 slide ("master candidate") là post-processor một lần, phụ thuộc file có sẵn `ghost_fixed.html` và hardcode Nov 2026 (xem mục 0). Chạy tháng 12/2026 sẽ ra bản 14 slide cũ, không phải bản đẹp.
2. **Heading/bullet hardcode:** `build_exco_master_candidate.py` có 22× "Nov", 33× "2026", 13 literal số (`91.4`, `34.5`, `82.3`, `642`, `750`, `2.80`, `57%`…), 20 chỗ "to confirm".
3. **Plotly waterfall axis hardcode** `range=[-650, 2950]` → tháng khác sẽ sai tỷ lệ; title "Nov 2026 P&L Waterfall" hardcode trong spec.
4. **Dead code / tài liệu lệch:** `add_native_chart` không dùng; README nói "native PowerPoint charts" nhưng thực tế PPTX nhúng Plotly PNG. Cần chốt hướng (mục 11).
5. **Chưa có review artifact:** `render_playwright` chỉ fail khi overflow/overlap; không đo mật độ, không xuất bullet review theo trang.
6. **Claim chưa có data chống lưng:** tiêu đề slide 11 nói "liquidate 120+ day slow movers" nhưng `extracted_data.json` chỉ có `inventory_skus[{name, asset_value}]` — không có tuổi tồn kho. Cần đổi wording trung tính hoặc bổ sung nguồn tuổi tồn (không tự bịa số).

---

## 3. Nguyên tắc thiết kế mới — "Chart & Table First"

### 3.1 Grid & token (giữ canvas hiện tại)

| Token | Giá trị | Ghi chú |
| :--- | :--- | :--- |
| Canvas | 1280×720 px (HTML) = 20×11.25 in (PPTX) | Giữ nguyên |
| Header | cao 76px, nền `#1E3A5F`, logo trái, title 24–26px, sub 13.5px, số trang phải | Giữ |
| Body | `padding: 22px 40px 24px`, `display:flex; flex-direction:column; gap:14px; min-height:0` | Tăng nhẹ so với 26/48/30 hiện tại để có thêm diện tích |
| Font body | Bullet 14–15px, table cell 12–13px, card heading 17–18px, KPI số lớn 28–32px | Tăng nhẹ để đọc trên slide |
| Card | `border-radius:12px`, viền `#C8D9EA`, nền `#FFFFFF`, shadow nhẹ; **`flex:1; min-height:0`** để stretch | Sửa gốc rễ "card co lại" |
| Bảng | `width:100%; height:100%` trong card; `tr` chia đều chiều cao còn lại; header cố định | Không còn bảng dừng giữa card |
| Chart (HTML) | `<svg>` `width:100%; height:100%` + `preserveAspectRatio="xMidYMid meet"`; Plotly PNG xuất đúng kích thước pixel vùng card (`scale=3`) | Khớp HTML ↔ PPTX |
| Màu | Giữ palette hiện tại: navy `#1E3A5F`, blue `#2B5B84`, light `#93C5FD`, positive `#15803D`, negative `#B91C1C`, amber `#B45309` | Không đổi brand |
| Footnote | 11px, `#64748B`, sát đáy body (không chiếm chỗ chart) | Giữ |

### 3.2 Density budget & định nghĩa metric đo (dùng cho gate review tháng)

Định nghĩa (tính bằng JS trong Playwright, trên toạ độ `.exco-body` của từng slide; bỏ qua phần tử decorative như `.cover-bg`, `.cover-overlay`):

- **Content ink box** = bounding union của các phần tử nội dung thật: `table`, `svg`, `canvas`, `ul.exco-bullets`, `.kpi-banner`, `.master-kpi-card`, `.aging-total`, `img` (không tính khung `.exco-card`).
- **`content_fill_pct`** = diện tích ink box (union) / diện tích `.exco-body` × 100.
- **`visual_share_pct`** = diện tích union(`table`, `svg`, chart `img`/`canvas`) / diện tích `.exco-body` × 100.
- **`bottom_gap_pct`** = khoảng trống dọc từ đáy phần tử nội dung thấp nhất đến đáy `.exco-body` / chiều cao body × 100.
- **`takeaway_share_pct`** = diện tích khối bullet/analysis / diện tích body × 100.
- **`text_clip_count`**, **`overlap_count`**, **`overflow_count`** = 0.

Ngưỡng đề xuất (sẽ chốt sau khi có baseline Phase 2, ghi lại trong `exco_visual_review.md`):

| Metric | Target | Warning | Fail |
| :--- | :---: | :---: | :---: |
| `content_fill_pct` (mọi slide nội dung) | ≥ 75% | 65–74% | < 65% |
| `visual_share_pct` (slide dữ liệu 3–14) | ≥ 55% | 45–54% | < 45% |
| `bottom_gap_pct` | ≤ 8% | 8–15% | > 15% |
| `takeaway_share_pct` | ≤ 22% | 22–30% | > 30% |
| `text_clip_count` / `overlap_count` / `overflow_count` | 0 | — | ≥ 1 |
| Chiều cao chart chính (slide 4, 6, 7, 8, 9, 10, 11, 12, 13, 14) | ≥ 300px | 240–299px | < 240px |
| Font nhỏ nhất (table cell / bullet) | ≥ 11.5px / ≥ 13px | 10.5–11.4px | < 10.5px |

### 3.3 Template slide (dùng lại để nhất quán)

- **T-A — Chart hero:** 1 chart chiếm toàn bộ card chính (≥ 62% body), 1 dải takeaway (≤ 22%) ở dưới hoặc rail phải, KPI band mỏng (nếu cần) phía trên.
- **T-B — Table + Chart 45/55:** bảng trái full height + chart phải full height; takeaway 2–3 bullet nằm trong rail phải dưới chart hoặc dải đáy; không chen bullet vào giữa bảng.
- **T-C — Dashboard:** lưới 2×2 bảng/chart, mỗi ô stretch `1fr`; takeaway strip đáy (≤ 110px).
- **T-D — Control slide (TOC, Decisions, Appendix):** grid stretch full body; tối thiểu 1 khối số liệu/bảng; không quá 1 bullet ngắn mỗi ô.
- **Cover:** 1 cột chữ + hàng 3 chip KPI native, không absolute chồng lấn.

---

## 4. Kế hoạch từng slide (16 slide)

| # | Slide | Template | Nội dung chính sau redesign (chart/table) | Data keys (từ `extracted_data.json`) | Bullet analysis tự sinh (2–3 bullet) |
| :-: | :--- | :---: | :--- | :--- | :--- |
| 1 | Cover | Cover | Ảnh nền + 1 lớp chữ native; 3 chip: Revenue MoM, GM, YTD EBITDA | `monthly_trend[-1]`, `monthly_trend[-2]`, `ytd_summary`/`monthly_trend` | Không bullet (tagline + chip) |
| 2 | Table of Contents | T-D | 8 thẻ grid 2×4 stretch full body + dòng meta kỳ báo cáo | `latest_month`, `report_metadata` | Không bullet |
| 3 | Executive Summary | T-C | Trái: 2 bảng (KPI chính; YoY P&L) stretch full height. Phải: 3 bullet highlights + 2 KPI tile (Nov GM vs YTD GM; Cash/NWC/CR) + mini chart 6M Revenue vs GP | `ytd_summary`, `monthly_trend`, `balance_sheet` | Top-line (MoM, YTD YoY); Margin (GM tháng vs YTD); Liquidity (Cash, NWC, CR) |
| 4 | Quarterly Run-Rate | T-A | Chart cột nhóm **Revenue + EBITDA** (EBITDA cột âm dưới 0, không dùng `abs`), full height ≥ 400px; bỏ chữ EBITDA nhét dưới trục | `quarterly_summary`, `monthly_trend[-2:]` (Q4 QTD) | Quarterly trend (doanh thu tăng/giảm qua các quý); EBITDA gap (âm ở mọi quý); Q4 QTD vs Q3 run-rate |
| 5 | Working Capital & CCC | T-B | Trái: horizontal bar "Working Capital Structure" (Current Assets: Cash, AR net, Inventory, Prepaid/Other; Current Liabilities: AP, Accrued, Payroll liabilities, Credit cards, Loan due). Phải: KPI band (Cash, NWC, CR) + 4 pill DSO/DIO/DPO/CCC (ghi rõ "To be confirmed — definition/period needed", kèm công thức chữ nhỏ) + footnote | `balance_sheet` (`cash_and_equiv`, `ar_net`, `inventory`, `prepaid`, `undeposited_funds`, `total_current_assets`, `accounts_payable`, `credit_cards`, `accrued_expenses`, `payroll_liabilities`, `loan_dan_d_pistachio`, `total_current_liabilities`) | Liquidity (NWC, CR); Composition (AR + Inventory chiếm bao nhiêu % current assets); Cash conversion (AR >60d, AP >90d — chờ finance xác nhận, không tự suy diễn DSO/DIO/DPO) |
| 6 | Sales Trajectory | T-A | Chart grouped column 2025 vs 2026 full height (~400px), gridline trục Y có nhãn $, data label gọn (chỉ hiển thị label tháng có giá trị nổi bật hoặc toàn bộ font 9px), legend trên phải; takeaway strip 3 bullet | `monthly_trend`, `monthly_trend_2025`, `ytd_summary` | Rebound MoM; YTD vs 2025 (%); Q4 QTD run-rate vs Q3 (tính từ `monthly_trend`) |
| 7 | Sales by SKU | T-B | Trái: bảng Top 8 SKU full height (row stretch, cột Share/GM). Phải: hbar Top 8 full height (bar 26–30px, tên SKU wrap 2 dòng thay vì cắt "…", value label `$xxxK (xx.x%)` sát bar); takeaway 2–3 bullet | `top_items`, `total_item_sales` | SKU concentration (top SKU share + GM); GM mix (bao nhiêu SKU GM < ngưỡng/âm — rule rõ ràng); Action (reprice/dịch chuyển mix) |
| 8 | Sales by Customer | T-B | Như slide 7; highlight dòng GM âm bằng đỏ; hbar full height | `top_customers`, `total_sales_cust` | Buyer concentration (top 2 share); Margin alert (danh sách khách GM âm nếu có); Action (renegotiate rebate/freight) |
| 9 | Monthly & YTD P&L | T-B | Trái: bảng so sánh Oct vs Nov + cột Variance full height. Phải: waterfall P&L full height (Plotly axis **động** theo min/max của steps; title theo kỳ); takeaway 2–3 bullet | `monthly_trend[-2:]`, `ytd_summary`, `pl_oct` | SG&A control (OPEX thay đổi MoM); COGS vs Revenue (YTD); Bridge note (GP − SG&A − Interest → Operating; + Int & D&A → EBITDA) |
| 10 | COGS & OPEX | T-C | Trái: 2 bảng (OPEX YoY; Top 5 drivers) + 1 bảng COGS structure. Phải: grouped column chart Admin vs Sales OPEX (2026 monthly 11 tháng) hoặc COGS structure 2025 vs 2026; takeaway strip 2 bullet đáy | `opex_deep_dive` (`series_2025`, `series_2026`, `line_items`, `top_drivers`, `oct_yoy`), `ytd_summary` | Payroll/OPEX driver (top driver share); Collection link (AR 61+ days → OPEX discipline) |
| 11 | Inventory | T-B | Trái: bảng Inventory Breakdown 8 dòng full height. Phải: donut/hbar Inventory Mix (Raw Nuts 56.7%, Packaging, FG Bulk...; nhãn % + $) + takeaway 2–3 bullet. Sửa heading "120+ day slow movers" nếu không có nguồn tuổi tồn → dùng "slow movers / aging to be confirmed" hoặc bổ sung field tuổi tồn khi có nguồn | `inventory_breakdown`, `inventory_skus` (chỉ dùng nếu có field phù hợp) | Total inventory & top category share; Concentration risk; Action (reorder points/cold-storage burn) |
| 12 | AR Aging | T-B | Trái: chart aging 5 bucket full height (nhãn $ + %, bucket 61+ đỏ). Phải: 3 bullet ngắn (mỗi bullet ≤ 2 dòng) + bảng Top 5 overdue + Other/Total full width, không để bullet chen header; cột bucket đủ rộng | `ar_aging.third_party_buckets`, `ar_aging.rows` | Concentration (Current + 1–30d %); Overdue risk (61+ days $/%); Action (accelerate 1–30d, credit holds) |
| 13 | AP Aging | T-B | Như slide 12; xử lý bucket >90d âm đúng trên chart (bar âm + label ngoặc); chart full height | `ap_aging.third_party_buckets`, `ap_aging.rows` | Current payables % net AP; >90d balance cần reconcile; Liquidity sync (AP schedule ↔ AR collection) |
| 14 | Balance Sheet & Cash Flow | T-B | Trái: bảng Balance Sheet + cấu trúc vốn (Assets/Liabilities/Equity bar hoặc stacked). Phải: bảng Cash Flow + waterfall/cột "CFO → CFI → CFF → Net change → Closing cash"; footnote đáy | `balance_sheet`, `cash_flow` | Cash bridge (CFO âm, CFF bù); Reconciliation (net change ↔ opening/closing) |
| 15 | Key Takeaways & Decisions | T-D | Top: 2 card (Positive Drivers / Issues). Dưới: 3 KPI callout (overdue AR, inventory, AP >90d) + bảng Decisions & Actions full width, row height stretch; cột Owner/Deadline vẫn là "To confirm" (nhãn rõ) | `balance_sheet`, `ar_aging`, `ap_aging`, `inventory_breakdown`, `monthly_trend` | Positive drivers (revenue MoM, CR > 1.5x); Issues (GM âm, COGS > revenue); Actions (4 hành động gắn số liệu dẫn chứng) |
| 16 | Appendix | T-D | Trái: bảng Reconciliation & Definitions full height; Phải: Notes & Source Basis (bullet ngắn) + bảng lineage 3 dòng "Nguồn → Viz → JSON key" | `report_metadata`, `data_quality` | Không bullet dài; mỗi dòng 1 ý |

**Nguyên tắc bullet analysis (áp dụng mọi slide):**
- Tối đa 3 bullet/slide; mỗi bullet ≤ 2 dòng ở cỡ 14–15px trong rail rộng ~380px (hoặc 1 dòng trong dải đáy).
- Cấu trúc: **`<Nhãn in đậm>:` + 1 câu có số cụ thể** (số lấy trực tiếp từ `extracted_data.json`, format qua helper `_fmt_k/_fmt_m/_fmt_pct` hiện có).
- Mọi ngưỡng/so sánh (MoM, YoY, %) đều tính động từ dữ liệu, không viết cứng.
- Nếu thiếu dữ liệu để kết luận (DSO/DIO/DPO/CCC, tuổi tồn kho), ghi rõ "To be confirmed" — không suy diễn số.

---

## 5. Vòng lặp review tháng: chụp từng trang → phân tích bullet → gate

### 5.1 Module mới `src/report/exco_visual_review.py`

Chức năng:
1. Nhận `html_path`, `rendered_pages_dir`, `output_md`, `output_json` (mặc định `04_reports/<YYYY-MM>/exco_visual_review.md` + `.json`).
2. Playwright mở HTML (dùng lại `rendered_pages/exco_slide_NN.png` đã render, không render lại nếu đã có; nếu thiếu thì chụp bổ sung).
3. Với từng `.exco-slide-container`, evaluate JS trả về: slide index, title, header, danh sách rect nội dung, `content_fill_pct`, `visual_share_pct`, `bottom_gap_pct`, `takeaway_share_pct`, `text_clip_count`, `overlap_count`, `overflow_count`, `min_font_px`, `chart_heights`.
4. Chấm điểm theo ngưỡng mục 3.2: mỗi slide ra `PASS / WARN / FAIL` + danh sách lỗi cụ thể (element nào clip/overlap).
5. Xuất `exco_visual_review.md`:
   ```markdown
   # Exco Visual Review — 2026-11 (generated 2026-12-24)
   > Gate: PASS/FAIL | Slides: 16 | Tổng lỗi: 0 fail, 0 warn
   
   ## Summary
   | # | Slide | Fill % | Visual % | Bottom gap % | Clip | Overlap | Status |
   | 1 | Cover | — | — | — | 0 | 0 | PASS |
   ...
   
   ## Slide 05 — Working capital supports liquidity...
   - **Layout:** content_fill 82% (target ≥75) · visual_share 58% · bottom_gap 4% · takeaway 20%.
   - **Check:** 0 clip, 0 overlap, 0 overflow; chart chính cao 360px.
   - **FA takeaway:** NWC $3.34M, Current Ratio 1.90x (trên ngưỡng 1.50x); AR + Inventory chiếm xx% current assets.
   ```
6. Gate: nếu có slide `FAIL` → raise `RuntimeError` với danh sách slide + lỗi (giống pattern `render_multi_page_report` đang raise khi overlap). `WARN` chỉ ghi log; ngưỡng fail cấu hình qua hằng số đầu module (không magic number).
7. Tích hợp `run.py` (nhánh `exco`/`all`): sau `render_multi_page_report` → gọi `review_exco_visuals(...)` → in đường dẫn md; rồi `export_exco_pptx`; sau export chạy check cấu trúc PPTX (mục 8) và ghi kết quả vào cùng file review (section "PPTX structural check").

**Lưu ý:** "phân tích ngắn gọn theo bullet point" gồm 2 lớp: (a) layout metrics tự động ở trên; (b) FA takeaway lấy từ cùng rule-based generator của slide (mục 4) để nội dung review khớp nội dung slide, không bịa số.

### 5.2 Quy trình tháng (sau khi có module)

```powershell
# 1. Chạy pipeline tháng
python run.py --period YYYY-MM --format exco
# → 04_reports/YYYY-MM/DOAU_Exco_Report_YYYY-MM.html/.pdf/.pptx
# → 04_reports/YYYY-MM/rendered_pages/exco_slide_01..16.png
# → 04_reports/YYYY-MM/exco_visual_review.md (tự động, kèm gate PASS/FAIL)
# 2. (Tuỳ chọn) Agent/user xem contact sheet 16 ảnh và bổ sung nhận xét cảm quan vào cuối file review nếu cần
# 3. Mở PPTX kiểm tra mắt thường (PowerPoint) — đặc biệt slide 1
```

---

## 6. Kiến trúc code & file thay đổi

| File | Hành động | Nội dung |
| :--- | :---: | :--- |
| `src/report/generate_exco_report.py` | Sửa lớn (giữ nguyên chữ ký `generate_exco_report`, `export_exco_pptx`) | Chuyển sang **16 slide** dạng dữ liệu động; CSS layout mới (mục 3); phần export: fix cover ghost, danh sách `svgs` bỏ cover SVG; giữ Plotly PNG path; xóa `add_native_chart` chết (sau khi user chốt mục 11.2) |
| `src/report/exco_charts.py` (mới) | Tách từ `generate_exco_report.py` + `build_exco_master_candidate.py` | Chart SVG + `data-chart-spec` builders (quarterly grouped Revenue/EBITDA, monthly YoY, hbar SKU/customer, waterfall, aging, inventory mix, working capital, OPEX/COGS, cash bridge). Trả về `(svg_html, spec_dict)` |
| `src/report/exco_insights.py` (mới) | Tách/thay `_build_fa_insights` + bullet hardcode | Rule-based bullet 2–3 ý/slide, tham số hoá theo `data`; ngưỡng đặt tên hằng số |
| `src/report/exco_visual_review.py` (mới) | Mới | Metrics JS + đánh giá gate + xuất `exco_visual_review.md/.json` + `check_pptx_structure()` |
| `src/report/plotly_charts.py` | Sửa | Bỏ range hardcode trong waterfall (tính từ `steps`); title động; bar: nhãn dài wrap/không cắt quá ngắn; thêm hỗ trợ multi-series column giá trị âm rõ ràng; thêm kind nếu cần (donut/stacked bar) |
| `src/report/build_exco_master_candidate.py` | Deprecate | Sau khi 16 slide nằm trong generator: giữ làm wrapper gọi generator (hoặc xóa sau khi user xác nhận — xóa file cần hỏi trước). Test cũ cập nhật tương ứng |
| `src/report/render_playwright.py` | Sửa nhẹ | Giữ nguyên check overflow/overlap hiện có; có thể export hàm evaluate dùng chung với `exco_visual_review.py` (tránh lặp JS) |
| `run.py` | Sửa | Gọi visual review sau render; log đường dẫn review; vẫn fail-fast |
| `src/report/paths.py` | Sửa nhỏ | Thêm property `exco_review_md` / `exco_review_json` cho `04_reports/<P>/exco_visual_review.md/.json` |
| `README.md`, `src/report/README.md`, `docs/` | Cập nhật | 16 slide, chart trong PPTX là Plotly PNG (hoặc native — theo quyết định), cách đọc `exco_visual_review.md`, quy trình tháng |
| `src/report/tests/` | Sửa + thêm | Xem mục 7 |

Không sửa: `build_viz_workbook.py`, `extract_from_viz.py`, `prepare_monthly_input.py`, `generate_cfa_agenda_report.py`, `templates/`, `01_raw_drop/`, `02_inputs/`, `03_audit_check/` (chỉ đọc), `99_archive/`.

---

## 7. Phases & Steps

| Phase | # | Việc | Output | Gate | Cần approve? |
| :---: | :-: | :--- | :--- | :--- | :---: |
| **P0 — Cover hotfix** (làm trước, độc lập) | 1 | Sửa CSS cover trong `build_exco_master_candidate.py`/generator (1 cột, chip 1 dòng) | HTML cover sạch | Render slide 1 đối chiếu | Không |
| | 2 | Sửa `export_exco_pptx`: loại cover SVG khỏi `svgs`, chụp nền khi `.cover-content` ẩn | PPTX slide 1 không ghost | Shape dump: 1 PICTURE nền + text native; user mở PowerPoint xác nhận | Không |
| | 3 | Test hồi quy cover + rebuild 2026-11 candidate | Test pass, PPTX mới | `pytest` xanh | Không |
| **P1 — Nền tảng layout & generator tháng** | 4 | Tạo `exco_charts.py`, `exco_insights.py`; đưa toàn bộ 16 slide + heading/bullet động vào `generate_exco_report.py` (bỏ hardcode Nov) | HTML 16 slide chạy cho mọi `extracted_data.json` | Test synthetic data 2026-12 (heading tháng 12, không còn chuỗi "Nov 2026" cứng) | Có — chốt mục 11.1, 11.2 |
| | 5 | CSS layout hệ thống (card stretch, table full-height, chart 100%, takeaway strip) + `plotly_charts.py` động | HTML/CSS mới | Render 2026-11 không overflow/overlap | Không |
| | 6 | Wiring `exco_visual_review.py` (metrics + md + gate) vào `run.py`/`paths.py` | `exco_visual_review.md` xuất hiện mỗi lần chạy | Gate hoạt động trên 16 slide 2026-11 | Có — chốt ngưỡng mục 3.2 |
| **P2 — Redesign từng slide** | 7 | Batch 1: slide 1–8 (cover, TOC, exec, quarterly, WC, sales, SKU, customer) | 8 slide đạt gate | Screenshot 1–8 + review pass | Không |
| | 8 | Batch 2: slide 9–16 (P&L, COGS/OPEX, inventory, AR, AP, BS/CF, decisions, appendix) | 16/16 slide đạt gate | Screenshot 9–16 + review pass | Không |
| | 9 | Tinh chỉnh visual (font, màu, label, spacing) theo review từng trang | Bản visual final 2026-11 | Review 16 slide PASS, 0 WARN (hoặc ≤ 2 WARN) | Không |
| **P3 — Test, tài liệu, chốt** | 10 | Cập nhật/thêm test; chạy đủ pytest; regenerate 2026-11 (HTML/PDF/PNG/PPTX/review); cập nhật README/docs; handoff | Bộ artifact 2026-11 hoàn chỉnh + handoff | Checklist code-quality/file-hygiene/ui-design/financial-audit; pytest xanh; user mở PPTX kiểm tra | Có — chốt xử lý `build_exco_master_candidate.py` (giữ wrapper hay xóa) |

**Ước lượng:** mỗi phase 1–2 session; tổng ~4–6 session làm việc. P0 nên làm ngay vì nhỏ và độc lập.

---

## 8. Test & Verification

### 8.1 Automated tests

| Test | Nội dung | Bằng chứng |
| :--- | :--- | :--- |
| `test_exco_report_renders_16_slides` | `generate_exco_report` với data 2026-11 → 16 slide, `16 / 16`, đủ heading chính, 7+ `data-chart-spec` | pytest |
| `test_exco_monthly_generic` | Data synthetic tháng 12/2026 (đổi `latest_month`, `prior_month`, `months`) → heading/bullet chứa "Dec 2026", **không** chứa chuỗi cứng "Nov 2026"/"91.4"/"34.5" từ 2026-11 | pytest |
| `test_exco_insights_from_data` | Mọi số trong bullet lấy từ data (đổi số → bullet đổi theo); không có bullet rỗng; "To be confirmed" chỉ xuất hiện cho DSO/DIO/DPO/CCC và owner/deadline | pytest |
| `test_plotly_waterfall_axis_dynamic` | Range y trong spec/figure thích ứng theo min/max của `steps` (2 bộ số khác nhau → range khác nhau) | pytest |
| `test_exco_pptx_cover_no_baked_text` | Export PPTX từ HTML test → slide 1: đúng 1 PICTURE (nền), số text shape/native chip khớp `.cover-*`, không có SVG cover nào trong danh sách `svgs`; các slide khác giữ nguyên chart PNG | pytest + shape dump |
| `test_exco_visual_review_gate` | HTML test: slide đạt ngưỡng → PASS; tạo slide cố tình trống/clip → FAIL đúng thông báo; `exco_visual_review.md/.json` tồn tại + có bullet từng slide | pytest (Playwright) |
| `test_exco_pptx_structure` | Shape/text PPTX: không có text box nằm ngoài canvas; số slide = 16; slide 1 không trùng lặp text | pytest |
| Test cũ | Cập nhật `test_exco_chart_assets.py` (14→16 slide, số chart), `test_build_exco_master_candidate.py` (bỏ/đổi khi deprecate) | pytest |

### 8.2 Visual & manual verification (bằng chứng bắt buộc khi handoff)

1. Chạy: `python -m pytest src\report\tests -q` → toàn bộ pass (ghi số test).
2. Regenerate 2026-11: `python run.py --period 2026-11 --format exco` (không dùng `--skip-recalc` nếu muốn số chuẩn; nếu Excel COM lỗi thì ghi rõ trong handoff) → kiểm tra `04_reports/2026-11/exco_visual_review.md` PASS.
3. Contact sheet 16 PNG (`rendered_pages/exco_slide_01..16.png`) + mở `DOAU_Exco_Report_2026-11.pptx` bằng PowerPoint:
   - Slide 1: 1 lớp chữ, không ghost; chip 1 dòng.
   - Mọi slide: không còn dải trống đáy > ~8%; chart/table chiếm phần lớn trang; bullet 2–3 ý, không tràn.
4. So sánh số liệu trước/sau: trích text từ HTML cũ (`master_candidate.html`) và HTML mới → tập số chính (revenue, GM, YTD EBITDA, AR/AP buckets, inventory, top SKU/customer) khớp 100%; nếu khác phải giải thích được (ví dụ slide 5 thêm chart mới từ `balance_sheet`).
5. Checklist: `code-quality.md`, `file-hygiene.md`, `ui-design.md`, `financial-audit.md` — ghi PASS/WARN/Fail có evidence trong handoff.

---

## 9. Rủi ro & giảm thiểu

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Sửa layout làm lệch/biến dạng số liệu tài chính | Cao | Chỉ dùng `extracted_data.json` + helper format hiện có; test đối chiếu tập số trước/sau; không đổi công thức extraction; mọi số trong bullet tính động |
| PPTX (Aptos 8–14pt) khác HTML (Segoe UI px) → tràn chữ khi mở PowerPoint | Cao | Font size PPTX scale theo `sx`; test overflow trong HTML + kiểm tra mắt thường PPTX; chừa ~10% biên; test clip/overlap trên HTML; ưu tiên bullet 1–2 dòng; giữ `word_wrap` |
| Hardcode Nov còn sót khi tổng quát hoá | Trung bình | Test synthetic tháng khác; grep các literal "Nov 2026"/"91.4"/"34.5" trong generator phải rỗng (ngoài test fixtures) |
| Chart PNG (Plotly) không sắc nét hoặc không khớp kích thước card | Trung bình | Render đúng `w×h` của SVG trong DOM, `scale=3`; verify kích thước PNG sau export; fallback nếu Plotly lỗi → raise rõ ràng (không silent) |
| DSO/DIO/DPO/CCC bị hiểu nhầm là số chính thức | Trung bình | Giữ nhãn "To be confirmed — definition/period needed"; chờ finance xác nhận (mục 11.3); không tự tính |
| Heading "120+ day slow movers" không có nguồn | Trung bình | Đổi wording trung tính hoặc bổ sung field tuổi tồn khi có nguồn; ghi vào data gap trong review |
| Xóa/đổi file cũ ảnh hưởng lịch sử | Thấp | Không đụng `99_archive/`; giữ file cũ; chỉ thêm file mới; xóa file code cần user xác nhận |
| Excel COM/Playwright fail khi regenerate | Thấp | `--skip-recalc` chỉ dùng khi cần nhanh (ghi rõ trong handoff); review module tách khỏi bước Excel COM |
| Thêm dependency ngoài ý muốn | Thấp | Không cài thêm; chỉ dùng `lxml`, `playwright`, `plotly`, `python-pptx`, `pytest` đã có |

---

## 10. Việc cần bạn chốt trước khi implement (Open decisions)

**Đã chốt (2026-12-24):**
- ✅ **D1 = Có** — đưa layout chuẩn vào `generate_exco_report.py` để `run.py --format exco` sinh deck chuẩn cho mọi tháng.
- ✅ **D2 = Giữ Plotly PNG** — không chuyển sang native PowerPoint chart.
- ✅ **D3 = Bỏ slide 5 (Working Capital & CCC)** → deck còn **15 slide** (đánh số lại 1..15, cập nhật TOC, footer `X / 15`).
- ✅ **D4 = Đồng ý ngưỡng gate mục 3.2** (content fill ≥ 75%, visual share ≥ 55%, bottom gap ≤ 8%, clip/overlap/overflow = 0).
- ✅ **D6 = Chỉ PPTX là deliverable** (chi tiết PDF Exco có bỏ hẳn hay không: xác nhận ở tin nhắn trước khi chạy).

**Chưa chốt:**
- ⏳ **D5 — `build_exco_master_candidate.py`:** giải thích cho user (script post-process one-off 2026-11, không được `run.py` gọi; sau D1 thì thành thừa). Chờ user chọn Option A (giữ tạm để đối chiếu Phase 1–2, xóa ở Phase 3 sau khi xác nhận) hoặc Option B (giữ làm wrapper mỏng).

---

## 11. Definition of Done

- [ ] Slide bìa PPTX hết ghost; HTML bìa không chồng chữ; chip 1 dòng.
- [ ] `run.py --format exco` sinh 16 slide cho mọi tháng, không hardcode Nov 2026.
- [ ] 16 slide đạt ngưỡng density (mục 3.2); mỗi slide dữ liệu có 2–3 bullet FA ngắn gọn, số liệu trace được về `extracted_data.json`.
- [ ] `04_reports/<YYYY-MM>/exco_visual_review.md/.json` được sinh tự động mỗi lần chạy, có bullet phân tích từng trang + gate PASS/FAIL.
- [ ] `python -m pytest src\report\tests -q` pass toàn bộ (ghi rõ số lượng test).
- [ ] Regenerate 2026-11 thành công, có PNG 16 slide + PPTX + review; tập số chính khớp bản cũ.
- [ ] README/docs cập nhật; checklists (code-quality, file-hygiene, ui-design, financial-audit) có evidence; handoff viết theo `evals/templates/handoff.md`; memory cập nhật decision (nếu có).
- [ ] Không còn file tạm trong repo; không sửa dữ liệu nguồn; không đụng `99_archive/`.

---

## 12. Handoff

Sau khi implement xong: ghi handoff theo `evals/templates/handoff.md` gồm: files changed, lệnh test + kết quả, đường dẫn artifact 2026-11 (HTML/PDF/PPTX/PNG/review md), bằng chứng đối chiếu số liệu, các WARN còn lại, quyết định đã chốt (mục 11).

---

## 13. Kết quả thực hiện (2026-12-24) — trạng thái: DONE

**Quyết định bổ sung:**
- ✅ **D5 = Option A** — đã chuyển chart/insights quý sang module mới rồi xóa `src/report/build_exco_master_candidate.py` và `src/report/tests/test_build_exco_master_candidate.py`; cập nhật README.
- ✅ **D6** — deliverable là PPTX; `run.py --format exco` không còn xuất PDF Exco (HTML + PNG là intermediate bắt buộc cho export + visual review).

**Deck chuẩn 15 slide:** 1 Cover · 2 Table of Contents · 3 Executive Summary · 4 Quarterly Run-Rate · 5 Sales Monthly · 6 Sales by SKU · 7 Sales by Customer · 8 Monthly & YTD P&L · 9 COGS & OPEX Deep-Dive · 10 Inventory · 11 AR Aging · 12 AP Aging · 13 Balance Sheet & Cash Flow · 14 Key Takeaways & Decisions · 15 Appendix.

**File mới:** `src/report/exco_format.py`, `src/report/exco_charts.py`, `src/report/exco_insights.py`, `src/report/exco_visual_review.py`, `src/report/tests/exco_fixture.py`, `src/report/tests/test_plotly_charts.py`, `src/report/tests/test_exco_visual_review.py`, `src/report/tests/test_exco_pptx_export.py`.
**File sửa:** `src/report/generate_exco_report.py` (viết lại 15 slide data-driven + exporter), `src/report/plotly_charts.py` (nice axis động, data labels nhiều series, wrap nhãn bar), `src/report/render_playwright.py` (`export_pdf`), `run.py` (visual review gate + PPTX check), `src/report/paths.py`, `src/report/tests/test_exco_chart_assets.py`, `src/report/tests/test_exco_html_cleanup.py`, `README.md`, `src/report/README.md`.
**File xóa (D5 Option A):** `src/report/build_exco_master_candidate.py`, `src/report/tests/test_build_exco_master_candidate.py`.
**Không sửa:** `01_raw_drop/`, `02_inputs/`, `03_audit_check/`, `99_archive/`, `templates/`.

**Bằng chứng verify 2026-11:**
- `04_reports/2026-11/DOAU_Exco_Report_2026-11.html` — 15 slide, 11 chart specs, 0 lỗi literal `&amp;amp;` / `None`.
- `04_reports/2026-11/DOAU_Exco_Report_2026-11.pptx` — 15 slide (20 × 11.25 in); slide 1: 1 PICTURE nền (đã mở ảnh nền trích từ PPTX xác nhận không chứa chữ) + 7 text shapes + 3 chip shapes = 11 shapes; chart = Plotly PNG, bảng = native PPTX table.
- `04_reports/2026-11/exco_visual_review.md/.json` — Gate **PASS**, 15/15 slide PASS, 0 WARN, 0 FAIL; fill 75.2–83.4%, visual share 61.7–74.0% (slide dữ liệu), bottom gap 2.2–4.0%, clip/overlap/overflow = 0; PPTX structural check PASS.
- `render_multi_page_report(exco_mode=True)` — check overflow/overlap PASS cho cả 15 slide; 15 PNG `rendered_pages/exco_slide_01..15.png`.
- `python -m pytest src\report\tests -q` — **17 passed, 14 warnings in 33.96s** (14 warnings chỉ là `DeprecationWarning` của Plotly/kaleido khi `write_image`, không phải lỗi logic).

**Data-quality flags (không tự sửa số, chỉ ghi nhận):**
1. `balance_sheet.cash_and_equiv` = $663K vs `cash_flow.closing_cash` = $276K — đã ghi rõ trong footnote slide 13 ("classification to be confirmed").
2. `inventory_skus` không có trường tuổi tồn → bỏ claim "120+ day slow movers"; bullet ghi "aging report to be confirmed".
3. Title slide 12 cũ ghi "53% of AP is current" không khớp `current_pct` của buckets (88.8%) → title mới tính động từ buckets: "89% of AP is current; $750K >90d needs reconciliation".

---

## 14. Revision 2 — Đồng bộ style theo file user chỉnh (`..._mêchck.pptx.pptx`) & embed font (2026-12-24)

**Yêu cầu:** user gửi file `04_reports/2026-11/DOAU_Exco_Report_2026-11_mêchck.pptx.pptx` (chỉnh font size + cách trình bày/bố trí dữ liệu) → sửa code để output cùng style.

**Phân tích file user:** 13 slide (thiếu slide 14 Decisions & 15 Appendix nhưng TOC/footer vẫn ghi /15); font run-level Aptos/Aptos Bold; line spacing exact 1.2× font; font **embed sẵn** (`ppt/fonts/font19.fntdata`, `font20.fntdata` + `embedTrueTypeFonts="true"`); textbox margin 0; bảng full chiều rộng card (font riêng từng slide, header nhỏ hơn body 0.56pt) — file do tool khác re-render kèm embed font.

**Thay đổi code:**
- `generate_exco_report.py`: `SLIDE_STYLE_VARS` (font size từng slide theo file user), line-height 1.2, font stack Aptos cho HTML, `--heading-size` per card, bảng full width + header nowrap; **fix bug `column_widths` selector** (trước lấy cả header + body row → mỗi cột bị chia đôi → bảng PPTX chỉ ~50% chiều rộng); slide 9 chuyển FA takeaway xuống dưới chart trong cột phải (`_takeaway_block`) giống file user; class `sNN` + gap riêng slide 14.
- `export_exco_pptx`: run-level `rPr` (Aptos / Aptos Bold), textbox margins 0, paragraph line spacing exact `Pt(pt*1.2)`, table cell margins 0.04in all sides + run-level font; **embed fonts** `_embed_pptx_fonts()` từ `src/report/assets/fonts/Aptos.fntdata` + `Aptos Bold.fntdata` (trích từ file user) → `ppt/fonts/font1..2.fntdata`, `embeddedFontLst`, `embedTrueTypeFonts="true"`, content-type `fntdata`.
- `exco_visual_review.py`: `check_pptx_structure` báo thêm `embedded_fonts`.
- Tests: `test_exco_pptx_export.py` assert fonts embedded/parts/rels/presentation; 17 tests pass.

**Quyết định về slide 14–15:** file user có 13 slide (mất 2 slide cuối) nhưng TOC/footer vẫn ghi /15 → giữ đủ **15 slide** theo plan đã duyệt, áp style đồng bộ cho slide 14–15 (heading ~19.5–20.4px, bullets ~15.8–16.4px, bảng 15.55/16.04px). Nếu user muốn bỏ hẳn 2 slide này thì cần cập nhật lại TOC/footer.

**Bằng chứng verify 2026-11 (regenerate):**
- `04_reports/2026-11/exco_visual_review.md/.json`: Gate PASS, 15/15 PASS, 0 WARN/FAIL; clip/overlap/overflow = 0.
- `04_reports/2026-11/DOAU_Exco_Report_2026-11.pptx`: 2,858,844 bytes; `embedded_fonts = [ppt/fonts/font1.fntdata, ppt/fonts/font2.fntdata]`; `check_pptx_structure` ok.
- LibreOffice render (dùng font embedded) cho PDF dùng font `Aptos` thật; đã đối chiếu ảnh slide 3/6/8/9/10/11/12/13/14/15 khớp style file user (bảng full-width, font lớn, line-height 1.2, slide 9 takeaway dưới chart).
- `python -m pytest src\report\tests -q`: 17 passed (14 cảnh báo Kaleido).

---

## 15. Revision 3 — User chốt deck chuẩn 13 slide (2026-12-24)

**Quyết định:** bỏ hẳn slide 14 (Decisions & Actions) và slide 15 (Appendix) khỏi deck Exco; deck chuẩn còn **13 slide** khớp độ dài file người dùng đã chỉnh. TOC còn 5 nhóm + thẻ Report Basis (6 card, grid 3 hàng); footer `X / 13`; không còn style vars cho slide 14–15.

**Thay đổi code:**
- `src/report/generate_exco_report.py`: `TOTAL_SLIDES = 13`; xóa `_slide_decisions`, `_slide_appendix`, style vars & CSS `.s14`; TOC bỏ 2 mục 06/07; `.toc-grid` còn 3 hàng; danh sách `slides` còn 13.
- `src/report/exco_visual_review.py`: `CONTROL_SLIDES = {2}`; default `expected_slides=13`; `review_exco_visuals` dùng thẳng `CONTROL_SLIDES`/`CHART_HEIGHT_SLIDES` (4–13); `check_pptx_structure` default 13.
- `run.py`: expected_slides 13, thông báo 13 slide/PNG/PPTX.
- Tests: cập nhật 15 → 13 ở `test_exco_chart_assets.py`, `test_exco_html_cleanup.py`, `test_exco_visual_review.py`, `test_exco_pptx_export.py`; assert không còn Decisions/Appendix.
- Docs: `README.md`, `src/report/README.md`, `FULL_AUTOMATION_AND_AI_SUMMARY_PLAN.md` (Rev 3), plan này.

**Bằng chứng verify 2026-11 sau regenerate (13 slide):**
- Xóa `rendered_pages/exco_slide_14.png`, `exco_slide_15.png`; regenerate còn đúng 13 PNG `exco_slide_01..13.png`.
- `04_reports/2026-11/exco_visual_review.md/.json`: Gate **PASS**, **13/13 PASS**, 0 WARN/FAIL; fill 76.0–85.5%, clip/overlap/overflow = 0.
- `04_reports/2026-11/DOAU_Exco_Report_2026-11.pptx`: 2,828,194 bytes, 13 slide, `embedded_fonts = [ppt/fonts/font1.fntdata, font2.fntdata]`; `check_pptx_structure ok=True`, `cover_pictures=1`, `cover_text_shapes=7`, `cover_shapes=11`.
- `python -m pytest src\report\tests -q`: **17 passed, 14 warnings**.
- Ảnh render slide 2 (TOC 6 card) và slide 13 (Balance Sheet & Cash Flow, footer 13/13) đã kiểm tra thị giác: bố cục cân, không cắt chữ.
