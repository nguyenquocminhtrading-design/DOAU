# BÁO CÁO SO SÁNH SỐ LIỆU — File VBA (trước) vs File Python (sau convert)

> **Ngày:** 2026-12-26
> **Người thực hiện:** OpenCode agent (read-only diff)
> **Mục đích:** So sánh số liệu giữa file chuẩn hóa cũ (từ quy trình VBA) và file `02_inputs/2026/2026-11_FS.xlsx` mới (Python converter).
> **Nguồn so sánh:**
> - **Trước (VBA / input cũ):** `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261225T233441.xlsx` (bản `02_inputs` cũ pipeline đang dùng, có nguồn từ `Copy of FS DOAU Nov 26 Adjusted.xlsx`); tham chiếu thêm `Copy of FS DOAU Nov 26 Adjusted.xlsx` hiện tại.
> - **Sau (Python):** `02_inputs/2026/2026-11_FS.xlsx` (đã promote, sha256 `fdcf02db...b6230c7`).
> - **Nguồn raw:** `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`.
> **Kết luận ngắn:** **CÓ khác biệt số liệu**, tập trung ở 4 nhóm: **GP (+25 dòng Discounts Allowed)**, **Sales by cust (COGS & Gross profit)**, **Summary/DOAU 2026 (phân loại lại các dòng khoản vay LT + làm sạch ô 0)**, **CF (cột YTD bổ sung tháng 11)**. Các báo cáo lõi P&L/BS/AR/AP/INV/004-DOAU và các tổng chính **không đổi**.

---

## 1. Các sheet KHÔNG khác biệt số liệu (0 diff)

| Sheet | Kết quả so với bản cũ |
| :--- | :--- |
| `PL` | 0 diff (formula + giá trị) |
| `BS` | 0 diff |
| `INV` | 0 diff |
| `Inventory adjust` | 0 diff |
| `PL YTD Nov 26` | 0 diff |
| `DOAU 2025` | 0 diff |
| `004-DOAU-2025` | 0 diff |
| `AR` | 0 diff (tổng AR = 3,553,228.86) |
| `AP` | 0 diff (tổng AP = 2,259,350.34) |
| `004-DOAU` (cột A–P: BCTC VN) | 0 diff; tổng tài sản mã 280 kỳ Nov (ô O82) = **266,051,559,346.16** giống nhau |

*Ghi chú:* file `Copy of FS...` hiện tại bị Excel của user sửa lúc 23:08 (ngoài phạm vi converter) làm khối tỷ số 004-DOAU dịch phải 1 cột (bắt đầu cột U thay vì T); số liệu BCTC cột A–P vẫn khớp 0 diff.

---

## 2. `GP` — khác biệt do giữ lại 25 dòng Payment bị VBA lọc mất

| Chỉ tiêu | Trước (VBA) | Sau (Python) | Chênh |
| :--- | ---: | ---: | ---: |
| Detail rows | 381 | **406** | **+25** |
| Dòng `Type=Payment` | 0 | 25 | +25 |
| Dòng `Account=Discounts Allowed` | 0 | 25 | +25 |
| Tổng Debit | 2,301,544.50 | 2,305,473.38 | +3,928.88 |
| Tổng Credit | 2,614,644.12 | 2,614,644.12 | 0 |
| Dòng COGS | 126 | 126 | 0 |
| Tổng COGS Debit | 2,290,268.10 | 2,290,268.10 | 0 |

→ **COGS không đổi**; chỉ bổ sung 25 dòng chiết khấu thanh toán (Discounts Allowed, tổng 3,928.88) mà filter `blankCount > 3` của VBA cũ làm rơi. Các dòng còn lại chỉ lệch số thứ tự do chèn thêm 25 dòng.

---

## 3. `Sales by cust` — khác biệt lớn nhất (SỬA LỖI LOOKUP COGS)

| Chỉ tiêu | Trước (VBA/cũ) | Sau (Python) | Chênh |
| :--- | ---: | ---: | ---: |
| Số dòng chi tiết | 252 | 252 | 0 |
| Tổng `Amount` (doanh thu) | 2,614,644.12 | 2,614,644.12 | 0 |
| **Tổng `Total cost` (COGS)** | 720,630.41 | **2,290,268.10** | **+1,569,637.69** |
| **Tổng `Gross profit`** | 1,882,693.51 | **324,376.02** | **-1,558,317.49** |
| Số dòng có cost ≠ 0 | 126 | 123 | -3 |
| Số dòng cost = 0 | 126 | 129 | +3 |

**Nguyên nhân chênh:**
- Bản cũ dùng `SUMIFS(GP!K...)` = cột `Balance` (số dư lũy kế) thay vì `Debit − Credit`, range cứng `$2:$382`, và `IF(M=0,0,K-M)` zero hoá GP các dòng cost=0.
- Bản Python lookup đúng: `Key` khớp + `Account = "Cost of Goods Sold"`, lấy `Debit − Credit`, không giới hạn range.
- Duplicate key (2 dòng cùng key): bản cũ mỗi dòng lấy 12,789.21 (tổng 25,578.42); bản Python phân bổ đúng tổng COGS của key 40,769.24 thành **34,257.17 + 6,512.07**.

**Tác động lên báo cáo Exco (pipeline):**

| Chỉ tiêu | Trước | Sau |
| :--- | ---: | ---: |
| `total_sales_cust` / `total_item_sales` | 2,026,330.77 | 2,022,233.97 (-4,096.80) |
| Số top customers | 28 | 28 |
| Số top items | 69 | 66 |
| Top 1 — cost / GM | 46,200 / **94.84%** | **880,000 / 1.72%** |
| Top 2 — cost / GM | 27,741.65 / 83.50% | 152,328.88 / 9.38% |

---

## 4. `DOAU 2026` cột Q (tháng 11) — chỉ lệch 12 ô, tổng không đổi

**Các tổng chính giống nhau 100%:** Total Assets (Q44) 10,125,846.71; Total Current Liabilities (Q68) 3,695,981.82; Total Long Term Liabilities (Q80) 5,792,912.20; Total L&E (Q88) 10,125,846.71; Check (Q89) 0; Total Revenue (Q106) 2,600,806.11; Total COGS (Q159) 2,673,384.14; Gross Profit (Q160) -71,578.03; Net Operating Income (Q234) -199,329.65; Adjusted Net Income (Q237) -199,329.65.

**12 ô khác:**
- 6 ô chỉ là chuẩn hóa header/0: Q59, Q63, Q69 (0 → trống), Q64, Q124, Q190 (trống → 0).
- 6 ô dòng nợ dài hạn Q74–Q79: bản cũ dán theo vị trí dòng (lệch nhãn), bản Python gán đúng nhãn theo row map VBA mới:

| Row | Nhãn `DOAU 2026` | Trước | Sau |
| :-: | :--- | ---: | ---: |
| 74 | Loan Payable - Alex Do | 1,277,610.40 | 0 |
| 75 | Loan Payable - DDFH | 3,819,900.00 | 1,277,610.40 |
| 76 | Loan Payable - Danways | 0 | 3,819,900.00 |
| 77 | Loan Payable - DDF Hongkong | 195,401.80 | 0 |
| 78 | Loan Payable - DDP, LLC | 500,000.00 | 195,401.80 |
| 79 | Loan Payable - Horseshoe | 0 / trống | 500,000.00 |

*(Tổng Long Term Liabilities row 80 không đổi = 5,792,912.20.)*

---

## 5. `Summary` — lệch 19 ô số + 26 ô chữ, bản chất là align lại layout

- Các tổng lớn không đổi: Total Assets (D44), Total L&E (D88), Check (D89=0), Total Revenue (D106), Total COGS (D159), Gross Profit (D160), Net Income (D234).
- Lệch số ở các dòng phân loại: D60–D68 (đưa khoản Dan D Pistachio 1,000,000 vào Current/Installment Loan đúng layout mới), D74–D79 (align nhãn nợ dài hạn như mục 4), D80 = 5,792,912.20 (bản cũ 6,792,912.20 vì gom 1,000,000 vào LT), D124/D190 = 0 thay vì trống (Bonus không double-count).
- Lệch chữ: tên chỉ tiêu cập nhật theo layout/VBA mới (ví dụ Allowance for Doubtful Accounts, Inventory Asset, Electric Forklift 7FBEU20, Loan Payable- Dan D Pistachio...).

---

## 6. `CF` — bản cũ stale Jan–Oct, bản Python refresh Jan–Nov

- 16 tháng cột D..N (monthly) không đổi; title đổi từ `Jan to Oct 2026` → `Jan to Nov 2026`.
- Cột C (YTD) thay đổi 17 ô vì cộng thêm tháng 11:

| Dòng | Chỉ tiêu | Trước (YTD Oct) | Sau (YTD Nov) |
| :-: | :--- | ---: | ---: |
| C7 | Net Operating Income (Loss) | -1,919,974.20 | -2,119,304.25 |
| C13 | Δ Accounts Receivable | -391,571.46 | -1,530,420.45 |
| C14 | Δ Inventory | -220,529.62 | 593,176.72 |
| C22 | Net Cash from Operating Activities (CFO) | -872,239.44 | -430,701.14 |
| C30 | Interest Paid | -237,841.50 | -275,412.22 |
| C33 | Net Cash from Financing Activities (CFF) | 894,466.83 | 840,391.17 |
| C35 | Net Increase/(Decrease) in Cash | 63,523.16 | 450,985.80 |
| C38 | Cash & Cash Equivalents – Closing Balance | 275,741.28 | 663,203.92 |
| C39 | Reconciliation Check | 0.00 | 0.00 |

→ Pipeline `extract_from_viz` trước đây đã tự derive YTD từ monthly columns nên **số CF trong extracted_data/report không đổi** (closing cash 663,203.92; net CFO -430,701.14); khác biệt chỉ nằm ở sheet `CF` xem trực tiếp trong workbook.

---

## 7. Các chỉ tiêu pipeline KHÔNG đổi (đối chiếu extracted_data cũ/mới)

| Chỉ tiêu | Trước | Sau |
| :--- | ---: | ---: |
| YTD Revenue 2026 | 12,680,037.35 | 12,680,037.35 |
| YTD COGS 2026 | 13,283,357.64 | 13,283,357.64 |
| YTD Gross Profit 2026 | -603,320.29 | -603,320.29 |
| YTD Net Income | -13,078,506.18 | -13,078,506.18 |
| Balance Sheet difference | 0.00 | 0.00 |
| Cash Flow closing cash | 663,203.92 | 663,203.92 |
| AR total | 3,553,228.86 | 3,553,228.86 |
| AP total | 2,259,350.34 | 2,259,350.34 |
| 004-DOAU total assets (VND) | 266,051,559,346.16 | 266,051,559,346.16 |

---

## 8. Kết luận

- **Có khác biệt số liệu**, nhưng là **khác biệt có chủ đích để sửa lỗi** của bản VBA/template cũ:
  1. Sales COGS/GP: sửa lookup sai → COGS 720,630.41 → **2,290,268.10**, GP 1,882,693.51 → **324,376.02**, kéo theo top customers/items GM thay đổi mạnh (ví dụ top 1 cost 46,200 → 880,000, GM 94.84% → 1.72%).
  2. GP: bổ sung 25 dòng Discounts Allowed (3,928.88) bị VBA lọc mất; COGS không đổi.
  3. DOAU 2026/Summary: align lại nhãn các dòng nợ dài hạn và phân loại khoản Dan D Pistachio 1,000,000; tổng tài sản/nợ/vốn chủ/lợi nhuận không đổi.
  4. CF: cột YTD/title bổ sung tháng 11; closing cash 275,741.28 → 663,203.92; số pipeline không đổi vì đã derive từ monthly.
- Các số liệu P&L, Balance Sheet, AR, AP, Inventory, 004-DOAU và YTD report **không thay đổi**.
