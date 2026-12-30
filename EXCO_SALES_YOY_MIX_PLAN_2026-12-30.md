# MASTER PLAN (BƯỚC TIẾP THEO) — Nạp `SALES/DOAU (6).xlsx` và hoàn thiện so sánh cơ cấu Nov 2025 vs Nov 2026 cho slide 6–7

> **Ngày:** 2026-12-30
> **Owner / Agent:** OpenCode agent (plan mode — chưa sửa code)
> **Status:** DRAFT — chờ user duyệt plan để implement
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Branch hiện tại:** `feature/exco-yoy-mix-redesign` (2 commits đã có: UI/data layer cho các slide 1–15; slide 6–7 đang là fallback + data-gap note)
> **Period mẫu:** `2026-11` (so sánh `2025-11` vs `2026-11`)
> **Nguồn mới user cung cấp:** `C:\Users\Acer\Desktop\Dan on food\DOAU\SALES\DOAU (6).xlsx`
> - SHA-256: `1a926d69f9e97ac6b7649a9600ded5aba6335577bda8bed9172da2e920e453c7` *(cập nhật sau khi user tắt AutoFilter — bản cũ `b4d49df8...b237`)*
> - Kích thước: 2.827.698 bytes · LastWrite: 2026-12-30 14:47:52
> - Trạng thái filter đã kiểm tra lại: AutoFilter range `B1:AB7183` còn định nghĩa nhưng **filterColumn = []**; **hidden rows = 0**; chỉ còn cột `Q` (`Combine`) đang ẩn (không dùng trong tính toán). Toàn bộ 7.182 data rows / 12 tháng 2025 đã visible; 459 rows Nov 2025 đọc đủ.
> - File gốc chỉ đọc, **không sửa/ghi đè**; mọi xuất phát từ file này ghi vào `DOAU_Viz_2026-11.xlsx` + `extracted_data.json`.
> **Phân loại:** High-risk = Yes (số liệu bán hàng/Exco) → cần independent audit + user sign-off trước khi phát hành.

---

## 0. Mục tiêu bước tiếp theo

Sau bước này, chạy lại `python run.py --period 2026-11 --format exco` sẽ:

1. Đọc `SALES/DOAU (6).xlsx` (sheet `2025`) làm nguồn sales Nov 2025; lọc đúng tập third-party eligible tương đương 2026; tạo dữ liệu mix 2025 vs 2026 trong `DOAU_Viz_2026-11.xlsx` (`Raw_Sales_2025_Nov` + `Sales_Mix_YoY`) có audit/reconcile.
2. `extracted_data.json` có `sales_mix_yoy.available = true`, đủ items/customers/gm/share/Δpp cho cả 2 năm.
3. **Slide 6 (Sales by SKU)** và **Slide 7 (Sales by Customer)** chuyển từ fallback hiện tại sang bản so sánh thật **Nov 2025 vs Nov 2026**:
   - Bảng: doanh số 2025 / 2026, share 2025 / 2026, Δ share (pp), GM 2025 → 2026 (nếu fit layout).
   - Chart: diverging bar **Δ share (pp)** top movers, gồm cả SKU/khách **mới (NEW)** năm 2026 và **rời đi (EXIT)** so với 2025.
   - Bỏ hoàn toàn các dòng "Data gap / prior-year detail not supplied / YoY mix pending" khỏi deck 2026-11.
4. Toàn bộ gate hiện có vẫn PASS: `exco_visual_review` 0 FAIL / 0 WARN, PPTX structural check PASS, `pytest` pass (69 tests hiện có + test mới).
5. Không thay đổi nội dung các slide khác (1–5, 8–15) ngoài việc regenerate artifact.

---

## 1. Nguồn dữ liệu mới — đã kiểm tra (2026-12-30)

### 1.1 Cấu trúc workbook `SALES/DOAU (6).xlsx`

| Sheet | Kích thước | Nội dung |
|---|---|---|
| `2025` | 7.203 rows × 32 cols | Sales 2025 theo dòng giao dịch (dùng cho Nov 2025) |
| `2024` | 2.953 rows × 28 cols | Sales 2024 (không dùng trong bước này) |
| `2023` | 7.182 rows × 16.380 cols (cột rỗng phụ) | Sales 2023 (không dùng) |
| `2022`, `2021`, `2020` | 1 row (header) | Trống |

**Cột quan trọng sheet `2025`** (header ở row 1):
| Cột | Header | Ghi chú sử dụng |
| :-: | :--- | :--- |
| 1 | `Type` | `Invoice` / `Credit Memo` / rỗng (reconciliation) |
| 2 | `Date` | datetime; lọc kỳ `2025-11` |
| 3 | `Num` | Invoice number |
| 4 | `Memo` | Mô tả dòng; có thể là nguồn fallback nếu Item 1 trống |
| 5 | `Name` | **Tên khách hàng đầy đủ** (vd `Falcon Trading Co., Inc. & SunRidge Farms`, `Dollarama`, `Wal-Mart Stores, Inc.`) → dùng làm key customer |
| 6 | `Item 1` | `Code (Description)` → parse description bên trong ngoặc để làm key SKU (vd `DB610639 (Peanuts, ...)` → `Peanuts, ...`) |
| 7 | `Item 2` | Nhóm item (`FGBNUT`, `FGPNUT`, `Misc...`) — không phải tên SKU |
| 8-10 | `Qty`, `U/M`, `Sales Price` | tham khảo |
| 11 | `Amount` | Doanh thu USD (dùng cho mix) |
| 12 | `Balance` | running balance — không dùng |
| 13 | `COGS` | Giá vốn USD; blank/0 với dòng adjustment/service |
| 14 | `GM` | **Không đáng tin cậy** (giá trị không khớp Amount−COGS; vd Falcon Amount 57.186, COGS 41.016,88 nhưng GM = -158,18) → **không dùng cột GM**, tự tính `GP = Amount − COGS`, `GM% = GP / Amount` |
| 17 | `Combine` | không dùng |
| 18-19 | `Group`, `Product Category` | phân loại sản phẩm (Cashews/Almonds/Mix Nuts/Others/Dried Fruits/Pistachios…) — có thể dùng cho optional insight |
| 20 | `Month` | `YYYY-MM` (`2025-11`) |
| 21 | `Interco` | `Yes` / `No` → **cờ loại intercompany** (Yes gồm 18 dòng Nov 2025: 14 invoice + 4 elimination; net Amount = 0 nhưng COGS vẫn 37.901,09 → phải loại khỏi mix third-party) |
| 22 | `Name` (cột trùng tên) | Tên viết tắt/nhóm nội bộ (`WALMART USA`, `FALCON TRADING`, `CAN`, `OTHER`…) — không dùng làm customer key |
| 23 | `Entity` | tất cả `DOAU` |
| 24 | `Exchange Rate` | 26.333 (VND/USD) |
| 25-28 | `Country`, `Sales/Interco Commisison?`, `OEM/Own Brand`, `OEM Brand Name` | tham khảo |

**Lưu ý filter/hidden rows (đã rescan sau khi user tắt AutoFilter):** Sheet `2025` còn AutoFilter range `B1:AB7183` nhưng **không còn filterColumn nào** → **0 rows hidden** (trước đó filter `Month = 2025-12` làm ẩn 6.566 rows; nay đã tắt). Tổng số rows đọc được: **7.203 rows** (header row 1 + **7.182 data rows** + 20 dòng trống cuối); đủ 12 tháng 2025 (Jan 554 · Feb 551 · Mar 509 · Apr 562 · May 797 · Jun 627 · Jul 628 · Aug 363 · Sep 760 · Oct 756 · **Nov 459** · Dec 616). Cột `Q` (`Combine`) đang hidden nhưng không dùng. Parser vẫn phải đọc **toàn bộ rows theo XML/openpyxl (bỏ qua `row_dimensions.hidden`)** để không bị ảnh hưởng nếu sau này filter được bật lại — nhưng rủi ro mất dữ liệu do filter hiện tại đã hết.

### 1.2 Phân rã Nov 2025 & đối chiếu nguồn

| Thành phần | Rows | Amount (USD) | COGS (USD) |
| :--- | ---: | ---: | ---: |
| Interco = No, Type = Invoice, COGS != 0 (**eligible product universe**) | **348** | **649.024,35** | **446.902,82** |
| Interco = No, Type = Invoice, COGS = 0 (services/fees, pallet/lab fee…) | 89 | 23.763,90 | 0 |
| Interco = No, Type = Credit Memo (COGS = 0) | 2 | (2.689,60) | 0 |
| Interco = No, Type = rỗng (reconciliation adjustment) | 2 | (82.495,12) | 0 |
| Interco = Yes, Invoice (bán cho nội bộ) | 14 | 138.905,33 | 37.901,09 |
| Interco = Yes, Type = rỗng (elimination) | 4 | (138.905,33) | 0 |
| **Tổng sheet 2025 — Month 2025-11** | **459** | **587.603,53** (net) | 484.803,91 |
| **FS `DOAU 2025` tháng Nov 2025** | — | Sales 703.862,95 · Total Revenue **726.508,86** | COGS 725.247,38 · GP 1.261,48 |
| **2026 counterpart (`Sales by cust`, Nov 2026)** | 116 third-party rows (123 eligible incl. internal?) | **2.022.233,97** (third-party eligible) | — |

**Nhận định quan trọng:**
- Tập dùng cho mix so sánh là **Interco = No + COGS != 0** → Nov 2025: **649.024,35 USD / 348 rows / 19 customers / 29 SKUs**; Nov 2026: **2.022.233,97 USD / 116 third-party rows / 28 customers / 66 SKUs** (đúng tập `top_customers`/`top_items` hiện có, đã loại cost=0 và intercompany).
- Tổng workbook net (587.603,53) **không tie trực tiếp** với FS Sales (703.862,95) / Total Revenue (726.508,86): chênh lệch do workbook có các dòng adjustment/credit memo/elimination nội bộ; **không được tự bịa số để tie** — sẽ ghi rõ reconciliation block trong Viz và footnote trên slide. Tỷ lệ coverage của eligible sales trên FS Total Revenue: Nov 2025 = 649.024,35 / 726.508,86 = **89,3%**; Nov 2026 = 2.022.233,97 / 2.600.806,11 = **77,8%** → khi so sánh share phải ghi rõ "share of third-party eligible sales", không so với total revenue.
- Không có exact duplicate rows trong 459 rows Nov 2025 (0 nhóm trùng).
- 348 eligible rows không có row nào blank `Item 1`; parse description từ `Item 1` khả thi 100%.
- **2024/2023** có sẵn nếu sau này muốn multi-year trend; **2022/2021/2020 trống** → không dùng.

### 1.3 Độ khớp tên 2025 vs 2026 (đã kiểm tra sơ bộ)

- Quy tắc chuẩn hoá đề xuất: `strip` → gộp khoảng trắng liên tiếp → `casefold` (không fuzzy match, không tự alias).
- Customer: 72,2% doanh số 2025 khớp tên với 2026; các tên 2025 không có ở 2026 → `EXIT` (Pockets Chocolates 81.200; Kobe Bussan 44.814; TDS Commodities 21.939; Diamond Foods 14.170; Taos Mountain 8.600; JC Sales 6.065; Simonian Farms 3.606; Misc 200).
- SKU: 66,2% doanh số 2025 khớp tên (sau chuẩn hoá) với 2026; các SKU 2025 không có ở 2026 → `EXIT` (Pistachio Meat DR No Salt 81.200; Raisin Japan 44.814; Peanut Honey Roasted Diced 14.170; Almond Organic Dry roasted 13.500; Cashew Everything Bagel 10oz/6 12.913; Olive & Herb 10oz/6 12.561; Peanut Oil Roasted Red Skin 40/50 11.844; Cashew Raw DW360 8.600; …).
- 2026 có nhiều **NEW** lớn: khách Long An 895.400 (44,3% eligible), Natural Grocers 168.105 (8,3%), Yanching 134.750 (6,7%), Tropicon 105.284 (5,2%); SKU Almond NP EXTRA #1 895.400 (44,3%), Almond Raw Carmel 134.750 (6,7%), Cashew Dry Roasted Salted 117.705 (5,8%), Almond Natural Raw 25oz/4 75.444 (3,7%), Peanuts Butter Stock NS Hunter 74.002 (3,7%).

### 1.4 Preview kết quả kỳ vọng (để test/đối chiếu sau implement)

**Customer mix — top movers theo Δ share pp:**
| Customer | Nov 2025 (% eligible) | Nov 2026 (% eligible) | Δ pp | Status |
| :--- | ---: | ---: | ---: | :--- |
| Long An Food Processing Export Joint Stoc | 0 (0,0%) | 895.400 (44,3%) | **+44,3pp** | NEW |
| Falcon Trading Co., Inc. & SunRidge Farms | 153.451 (23,6%) | 142.841 (7,1%) | **-16,6pp** | continued |
| Dollarama | 146.587 (22,6%) | 135.046 (6,7%) | **-15,9pp** | continued |
| Pockets Chocolates | 81.200 (12,5%) | 0 (0,0%) | **-12,5pp** | EXIT |
| Walmart Canada Corp. | 89.126 (13,7%) | 56.147 (2,8%) | **-11,0pp** | continued |
| Natural Grocers | 0 | 168.105 (8,3%) | **+8,3pp** | NEW |
| Kobe Bussan | 44.814 (6,9%) | 0 | **-6,9pp** | EXIT |
| Yanching | 0 | 134.750 (6,7%) | **+6,7pp** | NEW |
| Tropicon Foods, Inc. | 0 | 105.284 (5,2%) | **+5,2pp** | NEW |
| Wal-Mart Stores, Inc. | 31.415 (4,8%) | 75.444 (3,7%) | -1,1pp | continued |
| Pure Simple Foods, LLC | 20.400 (3,1%) | 63.500 (3,1%) | 0,0pp | continued |

**SKU mix — top movers theo Δ share pp:**
| SKU | Nov 2025 (% eligible) | Nov 2026 (% eligible) | Δ pp | Status |
| :--- | ---: | ---: | ---: | :--- |
| Almond, NP EXTRA #1 27/30 Unpasteurized | 0 | 895.400 (44,3%) | **+44,3pp** | NEW |
| Peanuts, Butter Stock DR Honey Roasted Splits 30 lbs | 113.886 (17,5%) | 56.578 (2,8%) | **-14,7pp** | continued |
| Almond, Hickory Smoke 30 x 75g | 117.557 (18,1%) | 72.068 (3,6%) | **-14,5pp** | continued |
| Pistachio, Meat DR No Salt 25 lbs | 81.200 (12,5%) | 0 | **-12,5pp** | EXIT |
| Cashew, Everything Bagel 12x7oz/200g GV | 89.126 (13,7%) | 56.147 (2,8%) | **-11,0pp** | continued |
| Raisin, Japan 28x400g | 44.814 (6,9%) | 0 | **-6,9pp** | EXIT |
| Cashew, Dry Roasted Salted 25 lbs | 0 | 117.705 (5,8%) | **+5,8pp** | NEW |
| Almond, Raw Natural 30 x 75g | 29.030 (4,5%) | 62.979 (3,1%) | -1,4pp | continued |
| Almond, Raw Carmel Unpasteurised 25lb | 0 | 134.750 (6,7%) | **+6,7pp** | NEW |
| Almond, Natural Raw 25oz/4 (Great Value) | 0 | 75.444 (3,7%) | **+3,7pp** | NEW |
| Peanuts, Butter Stock DR NS Hunter Dark Splits 30 lbs | 0 | 74.002 (3,7%) | **+3,7pp** | NEW |

*(Các số trên là kết quả phân tích sơ bộ từ file nguồn; số chính thức phải lấy từ sheet `Sales_Mix_YoY` sau khi build + recalc.)*

---

## 2. Quyết định thiết kế & quy tắc dữ liệu

| ID | Quyết định | Lý do |
| :-: | :--- | :--- |
| D1 | Nguồn 2025: sheet `2025` của `SALES/DOAU (6).xlsx`; lọc `Month == "2025-11"` (generic: `prior_year-month`), `Interco == "No"`, `COGS != 0`, `Amount != 0`, `Type in ("Invoice","Credit Memo")` | Tương đương logic 2026: third-party, cost != 0, bỏ intercompany; loại service/fee/reconciliation (cost=0) |
| D2 | Customer key = cột `Name` (cột 5, tên đầy đủ), chuẩn hoá `trim + collapse spaces + casefold`; **không** dùng cột 22 (`Name` viết tắt) và không dùng heuristic tên intercompany (đã có cờ `Interco`) | Khớp tên với `Sales by cust` 2026; tránh nhầm `OTHER`/`CAN` |
| D3 | SKU key = text trong ngoặc của `Item 1` (parse `^.+?\s*\((.*)\)\s*$`), fallback `Memo` nếu trống; chuẩn hoá cùng D2; lưu `Item_Code` (phần trước ngoặc) để audit | Khớp với tên SKU 2026 đang dùng trong `Top_Customer_SKU` (cùng convention rút description) |
| D4 | **Không dùng cột `GM`** của file 2025; tính `GP = Amount − COGS`, `GM% = GP / Amount`; `GM% 2026` lấy từ `Top_Customer_SKU` (`gm_pct`) | Cột GM nguồn không nhất quán (đã kiểm chứng) |
| D5 | Share 2025 = sales / **649.024,35** (eligible total 2025); Share 2026 = sales / **2.022.233,97** (eligible total 2026, = tổng `Top_Customer_SKU` hiện tại); `Δ pp = (share_2026 − share_2025) × 100` | So sánh apples-to-apples trong cùng định nghĩa third-party eligible; khác với "share on Total Revenue" của fallback cũ |
| D6 | Matching 2025↔2026 theo key chuẩn hoá D2/D3; không fuzzy; có `status`: `continued` (có cả 2 năm), `new` (chỉ 2026), `exited` (chỉ 2025); gộp union tất cả tên (không chỉ top 8) | 72,2% / 66,2% sales khớp; phần còn lại là NEW/EXIT có ý nghĩa phân tích, không được bỏ |
| D7 | Đọc toàn bộ rows của sheet `2025`, **bỏ qua trạng thái hidden/AutoFilter** (hiện filterColumn trống, hidden rows = 0; trước khi user tắt filter thì filter `Month=2025-12` ẩn 6.566 rows); không copy/paste vùng visible | Đảm bảo luôn đủ 459 rows Nov 2025 kể cả khi filter bị bật lại |
| D8 | Không sửa file nguồn `SALES/DOAU (6).xlsx`; ghi nhận đường dẫn + SHA-256 trong Viz/metadata; chỉ ghi dữ liệu vào `03_audit_check/2026-11/DOAU_Viz_2026-11.xlsx` và regenerate outputs qua pipeline | An toàn dữ liệu, traceability |
| D9 | Chưa dùng sheet `2024`/`2023` trong bước này (chỉ Nov 2025 vs Nov 2026); có thể mở rộng multi-year sau | Giữ scope đúng yêu cầu, tránh phình Viz |

### 2.1 Xử lý chênh lệch nguồn (bắt buộc ghi rõ, không che)

- Trong `Sales_Mix_YoY` thêm block **Reconciliation & Basis**:
  - Nguồn file, sheet, SHA-256, kỳ lọc, row counts từng nhóm (eligible / excluded cost=0 / credit memo / adjustment / interco + elimination / tổng 459).
  - Eligible Nov 2025: 649.024,35 / 348 rows; Eligible Nov 2026: 2.022.233,97 / 116 rows.
  - FS reference: Nov 2025 Total Revenue 726.508,86; Sales 703.862,95; COGS 725.247,38; GP 1.261,48. Coverage eligible/Total Revenue = 89,3% (2025) vs 77,8% (2026).
  - Ghi chú rõ: "Workbook net 587.603,53 không tie trực tiếp FS Sales 703.862,95 (chênh 116.259,42) do khác basis (workbook có adjustment/credit memo/intercompany elimination; FS có other revenue/custom processing/discounts). Mix analysis uses eligible third-party product sales only; không dùng số workbook net để tính share."
  - `12M_Check` gate: tổng eligible 2025 = SUM eligible rows = 649.024,35; tổng eligible 2026 = 2.022.233,97; tổng customer table = tổng SKU table = eligible total; tổng Δ share ≈ 0 (sai số < 0,01pp); không fail vì chênh FS (chỉ INFO/WARN có kiểm soát), nhưng fail nếu bảng mix không tie nội bộ.
  - Footnote slide 6–7 nêu ngắn: "Third-party eligible sales (intercompany & cost=0 excluded); share of eligible sales; source: DOAU (6).xlsx — 2025 sheet; coverage vs FS revenue 89.3% (2025) / 77.8% (2026)."

---

## 3. Thiết kế data layer (DOAU Viz + extraction)

### 3.1 Module đọc nguồn mới `src/report/sales_yoy.py` (hoặc functions trong `build_viz_workbook.py`)

- `find_prior_year_sales_path(period_inputs)`:
  - Ưu tiên `REPO_ROOT / "SALES" / "DOAU (6).xlsx"` (đường dẫn user cung cấp); có thể override bằng env `DOAU_PRIOR_SALES_PATH`; nếu không có → trả None và giữ fallback data-gap cũ (pipeline vẫn chạy cho tháng khác).
  - Kiểm tra sheet `f"{prior_year}"` (vd `2025`) tồn tại; nếu thiếu → warning + fallback.
- `load_prior_year_sales_month(path, year, month) -> dict`:
  - `openpyxl.load_workbook(..., read_only=True, data_only=True, keep_vba=False)`; đọc header row 1; map cột theo tên header (không hardcode vị trí; duplicate `Name` → lấy cột đầu tiên cho customer, bỏ cột 22).
  - Lọc rows theo `Month == f"{year}-{month:02d}"` (fallback derive từ `Date` nếu Month trống); **không** kiểm tra `hidden`.
  - Phân loại:
    - `eligible`: `Interco == "No"`, `COGS != 0`, `Amount != 0`, `Type in ("Invoice","Credit Memo")`
    - `excluded_cost_zero`: `Interco == "No"`, `COGS in (0, blank)`, Type Invoice/Credit Memo
    - `adjustments`: `Interco == "No"`, Type rỗng/khác
    - `intercompany`: `Interco == "Yes"` (invoice vs elimination tách riêng để show row counts/amounts)
  - Parse customer name (col 5), item raw (Item 1), item code/description, `amount`, `cogs`, `gp = amount - cogs`, `gm_pct`, `source_row` (Excel row number), `type`, `interco`, `country`, `product_group`.
  - Aggregate eligible rows by normalized customer key and normalized SKU key; totals; keep raw name/code for display; calculate share (`sales / total_eligible`), gm_pct = gp/sales.
  - Return dict `{eligible_total, customers: [...], items: [...], reconciliation: {...}, rows: [...]}`.
- Unit tests riêng cho parser (fixture nhỏ + test trên dữ liệu thật hoặc fixture copy rút gọn?):
  - hidden rows không bị mất (tạo workbook nhỏ có hidden rows + autofilter, assert vẫn đọc đủ);
  - parse format `DB610639 (Peanuts...)` → description đúng, trim/space;
  - loại đúng Interco/cost=0/credit memo/adjustment; tổng eligible 649.024,35; counts 348/459; 19 customers/29 SKUs;
  - không dùng cột GM (test với GM sai vẫn ra GP đúng từ Amount−COGS);
  - duplicate name columns handled.

### 3.2 Sheet mới trong `DOAU_Viz_2026-11.xlsx`

1. **`Raw_Sales_2025_Nov`** (snapshot có provenance):
   - Chứa 459 rows Nov 2025 (hoặc tối thiểu 348 eligible + các nhóm excluded/interco/adj; đề xuất đủ 459 để audit filter), các cột: `Source_Row`, `Type`, `Date`, `Num`, `Memo`, `Customer`, `Item_Raw`, `Item_Code`, `Item_Description`, `Amount`, `COGS`, `GP`, `GM%`, `Interco`, `Month`, `Country`, `Eligible_Flag`.
   - Đề xuất ghi dữ liệu dạng **external formula links** tới `'SALES\\[DOAU (6).xlsx]2025'!<cell>` cho các cột raw chính (Type, Date, Num, Memo, Name, Item1, Item2, Amount, COGS, Interco, Month) để giữ đúng convention live-link; các cột derived (`GP`, `GM%`, `Eligible_Flag`, parsed names) là internal formula/value. Nếu Excel COM recalc quá chậm (> ngưỡng chấp nhận) → fallback ghi values + ghi rõ SHA-256/`IMPORTED_VALUE` trong Audit_Log (quyết định khi implement, có đo thời gian recalc).
   - `Audit_Log` ghi nguồn file/sheet/cell cho từng link; metadata block ghi SHA-256, kích thước, thời gian đọc.
2. **`Sales_Mix_YoY`** (thay placeholder `MISSING_PRIOR_YEAR_DETAIL` hiện tại):
   - Block **Status & Source**: `READY`, file `DOAU (6).xlsx`, SHA-256, sheet `2025`, filter `2025-11`, eligible rule.
   - Block **Reconciliation** (như mục 2.1) với link/formulas tới `Raw_Sales_2025_Nov` và `Top_Customer_SKU`/`KPI_Summary` cho FS reference.
   - Block **Customer Mix YoY**: bảng union 28+19 khách (gồm `TOTAL`), cột: `Customer | Sales 2025 | Share 2025 | GM% 2025 | Sales 2026 | Share 2026 | GM% 2026 | Δ Share pp | Δ Sales | Status (continued/new/exited)`.
     - 2025 sales/shares/gm link/SUMIFS từ `Raw_Sales_2025_Nov` (eligible flag = Yes); 2026 sales/share/gm link từ `Top_Customer_SKU` Top Customers (hoặc `SUMIFS` trên bảng concat nếu cần); `Status` formula `IF(AND(s25>0,s26>0),"continued",IF(s26>0,"new","exited"))` (dùng ngưỡng >0).
   - Block **SKU Mix YoY**: bảng union 29+66 SKU (gồm `TOTAL`), cùng cấu trúc; thêm `Item_Code` 2025 nếu có; match 2026 item theo normalized description.
   - Không xóa các sheet cũ; giữ `Top_Customer_SKU`, `YoY_Comparison`, `Audit_Log`, `12M_Check` nguyên vẹn.
3. **`12M_Check`** bổ sung checks:
   - Prior-year sales: `raw rows 459`, `eligible rows 348`, `eligible sales 649.024,35`, `eligible customers 19`, `eligible items 29`, `sum customer mix = sum SKU mix = eligible total`, `sum share 2025 = 100%`, `sum share 2026 = 100%`, `sum Δ pp = 0`, `2026 eligible total = 2.022.233,97`, `no GM column used`…
   - Reconciliation info rows (status `INFO`/`PASS`): workbook net 587.603,53; FS Sales 703.862,95; FS Total Revenue 726.508,86; coverage 89,3% / 77,8%; source SHA.
4. **`Audit_Log`** entries cho mọi link mới (2025 raw rows & totals, 2026 mix links); **`Figure_Calc`** thêm rows cho `EXCO-S6-F01` (SKU Mix table/chart) và `EXCO-S7-F01` (Customer Mix table/chart) mapping về `Sales_Mix_YoY`/`Raw_Sales_2025_Nov`.
5. **`extracted_data.json`**:
   - `sales_mix_yoy`: `available: true`, `source: {...sha256...}`, `basis: "third_party_eligible_sales"`, `totals: {sales_2025: 649024.35, sales_2026: 2022233.97, customers_2025:19, ...}`, `items: [{name, code, sales_2025, share_2025, gm_pct_2025, sales_2026, share_2026, gm_pct_2026, delta_share_pp, delta_sales, status}]`, `customers: [...]`, `reconciliation: {...}`.
   - `data_quality.sales_mix_yoy_available = true`; `report_metadata.sales_mix_source` cập nhật file/sheet/SHA.
   - Reconcile trong `extract_from_viz.py`: `_require_reconciles` cho tổng mix = totals, sum customer = sum SKU, share sums; nếu lỗi → fail pipeline rõ ràng.
   - Đảm bảo 2026 `top_customers`/`top_items` vẫn đủ 28/66 items (hiện tại `extract_from_viz` đọc đến `TOTAL`; đã đủ vì `build_viz` ghi hết eligible customers/items).

---

## 4. Thay đổi slide 6–7 & code liên quan

> Code path mix đã được dựng sẵn ở bước trước (`generate_exco_report._slide_sku/_slide_customer` nhánh `if mix_items`, `exco_charts.mix_shift_svg`, `exco_insights.sku_bullets/customer_bullets`, tests `test_mix_yoy_paths_render_tables_and_diverging_charts`). Bước này chủ yếu nạp dữ liệu thật + tinh chỉnh layout/nội dung.

### 4.1 Slide 6 — Sales by SKU

- **Tiêu đề:** `Sales by SKU`; subtitle `Third-party eligible sales | mix Nov 2025 vs Nov 2026 | intercompany & cost=0 excluded`.
- **Bảng trái** (`Top 8 SKUs — Sales Mix (Nov 2025 vs Nov 2026)`):
  - Chọn **top 8 SKU theo doanh số Nov 2026 eligible** (bám sát góc nhìn hiện tại); sort giảm dần theo `sales_2026`.
  - Cột: `Product / SKU | Nov 2025 | Nov 2026 | Share 25 | Share 26 | Δ pp` (6 cột; cân nhắc thêm `GM% 25→26` nếu vẫn đạt gate font ≥11.5px / không tràn — khi implement thử 7 cột `Share 25 / Share 26 / Δ pp` + `GM% 25 → 26`; nếu không fit thì giữ 6 cột và đưa GM vào bullet).
  - Giá trị: sales 2025/2026 = USD (fmt_k), share = % của eligible sales từng năm, Δ pp có dấu (+ xanh/đỏ), SKU mới 2026 ghi 2025 `—` hoặc `$0`; nên hiển thị `—` cho năm không phát sinh.
  - Layout slide 6: `two-col` cân bằng (đã làm trong mix path) + `SLIDE_STYLE_VARS[6]` chỉnh font table ~13px nếu cần; giữ card analysis bên phải dưới chart.
- **Chart phải** (`SKU Mix Shift — Δ share (pp)`): diverging bar top 8 movers theo `|delta_share_pp|` (gồm **EXIT** 2025-only như Pistachio/Raisin và **NEW** 2026-only như Almond NP EXTRA/Cashew Dry Roasted); label `+44.3pp`, `-14.5pp`; màu xanh dương cho gain, đỏ cho loss; sort giảm dần abs; nếu có thể thêm ký hiệu `NEW`/`EXIT` trong label hoặc tooltip `<title>`; hiện `mix_shift_svg` đã hỗ trợ `display`/`color` (cập nhật nhẹ để label rõ NEW/EXIT nếu không rối).
- **FA analysis (3 bullets, data-driven):**
  1. `Mix shift`: top mover theo |Δpp|, nêu share 2025 → 2026 (vd `Almond, NP EXTRA #1... +44.3pp (0.0% → 44.3%)`).
  2. `Concentration / new entrants`: top mover kế tiếp + SKU mới vào top / SKU rời top (Pistachio, Raisin).
  3. `Margin mix`: GM% 2025 vs 2026 của SKU liên quan / số SKU dưới 10% GM (dùng `gm_pct_2026` và `gm_pct_2025`).
- **Footnote:** eligible sales 2025 = $649K / 348 rows, 2026 = $2.02M / 116 rows; share % of third-party eligible sales; source `SALES/DOAU (6).xlsx` sheet `2025` (Nov 2025) + FS Nov 2026; coverage vs FS revenue 89.3% / 77.8%; KHÔNG còn câu "Data gap...".

### 4.2 Slide 7 — Sales by Customer

- Tương tự slide 6:
  - Bảng: top 8 customers theo doanh số Nov 2026 eligible; cột `Customer | Nov 2025 | Nov 2026 | Share 25 | Share 26 | Δ pp` (+ GM nếu fit); lưu ý Long An 2025 = `—`/0, 2026 = $895K/44.3%.
  - Chart: `Customer Mix Shift — Δ share (pp)` top 8 movers abs: Long An +44.3pp (NEW), Falcon -16.6pp, Dollarama -15.9pp, Pockets -12.5pp (EXIT), Walmart Canada -11.0pp, Natural Grocers +8.3pp (NEW), Kobe -6.9pp (EXIT), Yanching +6.7pp (NEW), Tropicon +5.2pp (NEW)… (chart tự lấy top 8 theo abs; tùy kết quả).
  - FA bullets: customer concentration shift (top 2 share 2025 vs 2026), biggest new account / exited account, action (dependency risk: Long An 44.3% concentration 2026 vs 0 in 2025).
  - Footnote tương tự slide 6, nhấn mạnh basis eligible sales.
- **Cập nhật `exco_insights.py`:** thêm logic mix cho cả `sku_bullets`/`customer_bullets` đã có; bổ sung `gm_pct_2025`, `status`, `code` nếu cần; bỏ nhánh text "Data gap" khi `sales_mix_yoy.available == True`; kiểm tra số bullet 2–3, không hardcode số/tháng; đảm bảo test `test_insight_numbers_follow_the_data` vẫn pass.
- **Cập nhật `exco_charts.mix_shift_svg`:** nếu label quá dài/2 dòng, giữ wrap 2 dòng; thêm optional `status` tag (NEW/EXIT) nhỏ cạnh label hoặc trong display `+44.3pp NEW`; giữ `data-chart-spec` kind `bar` (tổng số chart vẫn 12: 1 waterfall slide 14, 3 bar slides 6/7/11, 8 column).
- **Cập nhật `SLIDE_STYLE_VARS`:** đảm bảo table font ≥11.5px (gate), bullet ≥13px, fill ≥75%, visual ≥55%, no clip/overlap/overflow; kiểm tra ảnh render slide 6–7 thực tế sau khi build.

---

## 5. File impact map

| File | Thay đổi |
| :--- | :--- |
| `src/report/sales_yoy.py` (mới, nếu tách module) hoặc `src/report/build_viz_workbook.py` | Loader + parser + aggregation cho `SALES/DOAU (6).xlsx` sheet 2025 (generic prior-year sheet/month); ghi `Raw_Sales_2025_Nov`, `Sales_Mix_YoY` (status, reconciliation, customer mix, SKU mix), `Audit_Log`, `12M_Check`; metadata SHA-256 |
| `src/report/build_viz_workbook.py` | Gọi loader khi có file; thay placeholder `Sales_Mix_YoY` (hiện `MISSING_PRIOR_YEAR_DETAIL`) bằng bảng thật; thêm link/formulas + audit rows; thêm `12M_Check`; cập nhật `Figure_Calc` cho EXCO-S6/S7 |
| `src/report/extract_from_viz.py` | Parse `Sales_Mix_YoY` (Customer Mix, SKU Mix, reconciliation, meta) → `sales_mix_yoy`; thêm reconcile checks; `data_quality.sales_mix_yoy_available`; metadata source |
| `src/report/generate_exco_report.py` | Nhánh mix của `_slide_sku`/`_slide_customer` (đã có) tinh chỉnh cột, `—` cho năm trống, heading/footnote bỏ data-gap, style vars; nếu thêm cột GM cập nhật builder; giữ chart count 12 |
| `src/report/exco_charts.py` | `mix_shift_svg` thêm status/tag nếu cần; không đổi kind `bar`; đảm bảo nhãn không tràn |
| `src/report/exco_insights.py` | `sku_bullets`/`customer_bullets` dùng dữ liệu mix thật (top mover, NEW/EXIT, GM 2025→2026, concentration); bỏ text data gap khi available |
| `src/report/tests/` | Thêm test parser/eligibility/hidden rows/GM column/reconcile/union status; test render slide 6–7 với dữ liệu thật (hoặc fixture đầy đủ); cập nhật `exco_fixture.py` (thêm `sales_mix_yoy` mẫu đầy đủ fields mới); test visual gate vẫn pass |
| `docs/03_CHART_DATA_SOURCES.md`, `README.md`, `src/report/README.md` | Cập nhật nguồn `SALES/DOAU (6).xlsx`, sheet `Sales_Mix_YoY` / `Raw_Sales_2025_Nov`, basis eligible sales, coverage; bỏ ghi chú "pending prior-year detail" cho 2026-11 |
| `03_audit_check/2026-11/*`, `04_reports/2026-11/*`, `logs/*` | Regenerate qua `python run.py --period 2026-11 --format exco` (không sửa tay); commit theo explicit paths |
| `SALES/DOAU (6).xlsx` | **Không sửa**; giữ nguyên file user cung cấp (chỉ đọc); ghi SHA-256 vào Viz/metadata |

---

## 6. Kế hoạch triển khai theo phase & commands

### Phase 1 — Parser + data layer (ưu tiên)
1. Tạo `sales_yoy.py` (hoặc functions trong build_viz) + unit tests parser (hidden rows, eligibility, parse Item1, GM ignored, counts 459/348, totals 649.024,35, 19 cust / 29 SKU).
2. Tích hợp `build_viz_workbook.py`: thêm `Raw_Sales_2025_Nov` + `Sales_Mix_YoY` (Customer Mix, SKU Mix, Reconciliation) + `Audit_Log` + `12M_Check`; link 2026 side từ `Top_Customer_SKU`.
3. Cập nhật `extract_from_viz.py` + reconcile; tests data layer.
- Verify nhanh: `python -m pytest src\report\tests -q`; build thử `run.py --period 2026-11 --format exco` (hoặc gọi build_viz + recalc + extract) → kiểm tra `Sales_Mix_YoY` có `READY`, 2025 eligible 649.024,35, 2026 eligible 2.022.233,97, sum khớp.

### Phase 2 — Slide 6–7 & insights
1. Chỉnh `_slide_sku`/`_slide_customer` mix path: format `—` cho 0/năm trống, cột GM nếu fit, heading/footnote/status NEW/EXIT.
2. Cập nhật `exco_insights` bullets & `mix_shift_svg` label; cập nhật `SLIDE_STYLE_VARS[6/7]` nếu cần.
3. Thêm test render slide 6/7 kiểm tra các số kỳ vọng (Long An +44.3pp, Falcon -16.6pp, Almond NP EXTRA +44.3pp, Hickory Smoke -14.5pp; không còn "Data gap" trên deck 2026-11).
- Verify: `python -m pytest src\report\tests -q`; `python run.py --period 2026-11 --format exco` → `exco_visual_review.md` Gate PASS 0 FAIL / 0 WARN; xem PNG slide 6–7 + PPTX.

### Phase 3 — Docs, regenerate, audit
1. Cập nhật docs/README; regenerate 2026-11 artifacts; kiểm tra PPTX structure PASS; `git diff` rà soát; commit nhỏ trên branch `feature/exco-yoy-mix-redesign`.
2. Independent audit (fresh context) + user sign-off (high-risk); ghi handoff/evidence (`file:line`, command output, ảnh render, SHA-256 nguồn).

---

## 7. Acceptance criteria (testable)

- [ ] **AC1 Parser nguồn:** đọc đủ **7.182 data rows** của sheet `2025` (12 tháng 2025) và **459 rows Nov 2025**; hiện file không còn hidden rows/filter (filterColumn = []; hidden rows = 0; cột Q ẩn không dùng); parser vẫn đọc toàn bộ rows bỏ qua trạng thái hidden/filter để chống hồi quy; không sửa file nguồn; SHA-256 ghi trong Viz/metadata khớp `1a926d69...53c7`.
- [ ] **AC2 Eligibility & reconcile:** eligible = 348 rows / **$649.024,35** / 19 customers / 29 SKUs; 2026 eligible = 116 rows / **$2.022.233,97** / 28 customers / 66 SKUs; tổng customer mix = tổng SKU mix = eligible total; `Δ share` cộng ≈ 0; reconciliation block ghi rõ 587.603,53 vs FS 703.862,95/726.508,86 và coverage 89,3%/77,8%; `GM` nguồn không được dùng (GP = Amount − COGS).
- [ ] **AC3 DOAU Viz:** `Sales_Mix_YoY` status `READY`; có Customer Mix & SKU Mix đủ union + TOTAL + status `continued/new/exited`; `Raw_Sales_2025_Nov` có provenance & source row; `Audit_Log` có entries mới; `12M_Check` pass; `extracted_data.json` có `sales_mix_yoy.available = true` + đầy đủ fields; `data_quality.sales_mix_yoy_available = true`.
- [ ] **AC4 Slide 6:** bảng Nov 2025 vs Nov 2026 + share 25/26 + Δpp (6–7 cột, font ≥11.5px); chart diverging Δ share pp có NEW/EXIT; không còn text "Data gap / prior-year detail not supplied"; số kỳ vọng: Almond NP EXTRA +44.3pp NEW; Hickory Smoke -14.5pp; Peanuts Honey Roasted -14.7pp; Pistachio EXIT -12.5pp; Raisin EXIT -6.9pp; bullets 2–3 câu data-driven.
- [ ] **AC5 Slide 7:** bảng + chart mix khách hàng; số kỳ vọng: Long An +44.3pp NEW; Falcon -16.6pp; Dollarama -15.9pp; Pockets EXIT -12.5pp; Walmart Canada -11.0pp; Natural Grocers +8.3pp NEW; Kobe EXIT -6.9pp; bullets nêu concentration (top 2 share 2025 vs 2026) + dependency risk.
- [ ] **AC6 Gate & regression:** `pytest` pass toàn bộ (tests cũ + mới); `run.py --period 2026-11 --format exco` PASS; `exco_visual_review` 0 FAIL / 0 WARN; PPTX structure PASS; 15 slides; 12 charts; các slide khác không đổi nội dung; artifact regenerated đúng ngày/period.
- [ ] **AC7 Generic & fallback:** nếu file `SALES/DOAU (6).xlsx` không tồn tại hoặc thiếu sheet/năm/tháng → pipeline không crash, quay lại fallback data-gap rõ ràng; nếu có 2024/2023 không tự động trộn vào mix 2025-11.

---

## 8. Rủi ro & giảm thiểu

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Chênh lệch số liệu workbook vs FS (587.603,53 vs 703.862,95/726.508,86) gây hiểu nhầm | Medium | Reconciliation block + footnote coverage; không dùng net workbook làm total mix; chỉ dùng eligible third-party product sales; ghi rõ basis; user/finance ký xác nhận khi duyệt deck |
| AutoFilter/filter bị bật lại sau này → dễ đọc thiếu dữ liệu nếu dùng copy visible | Low (hiện hidden rows = 0, filterColumn trống) | Parser đọc toàn bộ rows từ XML/openpyxl read_only, bỏ qua `hidden`; test riêng với workbook nhỏ có hidden rows + filter để giữ tính chống hồi quy |
| Cột `GM` nguồn sai lệch | Medium | Không dùng cột GM; tính GP từ Amount−COGS; test khẳng định |
| Tên SKU/khách 2025 vs 2026 khác cách viết (chỉ khớp 66–72% sales) | Medium | Normalize whitespace/casefold; không fuzzy; NEW/EXIT rõ ràng; rà soát top movers sau khi build; nếu phát hiện alias rõ ràng (vd khác dấu câu) mới thêm alias map có kiểm chứng, ghi lại |
| Bảng 6–7 cột + chart gây tràn/font <11.5px | Medium | Layout `two-col`; thử 6 cột trước, GM đưa vào bullet nếu chật; đo bằng `exco_visual_review`; chỉnh `SLIDE_STYLE_VARS[6/7]`; xem PNG thực tế |
| Excel COM recalc chậm với 459 rows × external links | Medium | Đo thời gian; nếu chậm dùng snapshot values trong `Raw_Sales_2025_Nov` + SHA-256 + Audit_Log `IMPORTED_VALUE` (vẫn traceable); giữ formulas cho aggregates `Sales_Mix_YoY` |
| File nguồn user để ngoài `01_raw_drop`/`02_inputs` | Low | Chỉ đọc, không sửa; lưu path + SHA-256; không copy/move nếu user không yêu cầu; metadata nguồn rõ |
| Workbook 2025 có 32 cột, cột `Name` trùng tên (col 5 & 22) | Low | Header mapping theo tên + vị trí ưu tiên; test duplicate Name; dùng col 5 cho customer, bỏ col22 |

---

## 9. Definition of Done / Handoff

- [ ] User duyệt plan bước này (và xác nhận basis "share of third-party eligible sales" + reconciliation note là chấp nhận được).
- [ ] Code + tests trên branch `feature/exco-yoy-mix-redesign`; commits nhỏ; không sửa `SALES/DOAU (6).xlsx`; không đụng tay `03_audit_check`/`04_reports` ngoài pipeline.
- [ ] `DOAU_Viz_2026-11.xlsx` có `Raw_Sales_2025_Nov`, `Sales_Mix_YoY` READY, audit/12M_Check pass; `extracted_data.json` `sales_mix_yoy` đầy đủ.
- [ ] Slide 6–7 regenerated có số thật; visual review 0 FAIL 0 WARN; `pytest` pass; PPTX check PASS.
- [ ] Docs/README cập nhật; handoff + evidence (commands, file:line, PNG slide 6–7, SHA-256) + independent audit/user sign-off trước khi merge/push main.

---

## 10. Revision history

- **Rev 1 (2026-12-30 14:34):** plan gốc sau khi nhận `SALES/DOAU (6).xlsx` (lúc đó AutoFilter `Month=2025-12` đang bật, ẩn 6.566 rows; SHA-256 `b4d49df8...b237`).
- **Rev 2 (2026-12-30 14:48 — rescan sau khi user tắt AutoFilter):** file cập nhật SHA-256 `1a926d69...53c7`, kích thước 2.827.698 bytes; **filterColumn = []**, **hidden rows = 0**, 7.182 data rows / 12 tháng visible; cột `Q` (`Combine`) hidden (không dùng). Số liệu Nov 2025 không đổi: 459 rows, eligible 348 rows / **$649.024,35** / 19 customers / 29 SKUs; 2026 eligible $2.022.233,97 / 28 customers / 66 SKUs; toàn bộ preview top movers giữ nguyên. Rủi ro filter hạ từ High → Low; parser vẫn bắt buộc đọc toàn bộ rows bỏ qua hidden/filter.
- **Rev 3 (2026-12-30 15:01 — DONE / implemented trên `feature/exco-yoy-mix-redesign`):** thêm `src/report/sales_yoy.py`; `DOAU_Viz_2026-11.xlsx` có `Raw_Sales_2025_Nov` (459 rows) + `Sales_Mix_YoY` READY (SKU Mix 83 dòng union, Customer Mix 36 dòng union, Reconciliation & Basis, TOTAL); `extracted_data.json` `sales_mix_yoy.available=true` (items 83, customers 36, totals 649.024,35 / 2.022.233,97); `12M_Check` 8/8 check PASS; slide 6–7 đã có bảng/chart mix thật; `pytest` 72 passed; `run.py --period 2026-11 --format exco` PASS; visual review 0 FAIL / 0 WARN; PPTX structural check PASS. File nguồn `SALES/DOAU (6).xlsx` giữ nguyên (SHA `1a926d69...53c7`).
