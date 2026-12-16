# Hướng Dẫn Cơ Chế Detect Số Liệu & Mapping Chi Tiết Từng Sheet (`2026-11_FS.xlsx`)

Tài liệu này giải thích chi tiết **cách hệ thống nhận diện (detect) file đầu vào**, **cách từng sheet trong `02_inputs/2026/2026-11_FS.xlsx` (15 sheets) được đọc/tính toán**, và **cách số liệu được kéo lên `DOAU_Viz_2026-11.xlsx` → `extracted_data.json` → Báo cáo PDF 9–10 trang**.

---

> **Cập nhật kiến trúc tối giản (8 Sheet Cốt Lõi)**: Toàn bộ BS, P&L tháng, YTD và HR Payroll hiện được kéo trực tiếp từ **`DOAU 2026`** và **`DOAU 2025`** (USD). Pipeline **không còn phụ thuộc** vào `BS`, `PL`, `PL YTD Nov 26`, `004-DOAU-2026`, `004-DOAU-2025`, `Summary`, `Inventory adjust`. Xem đánh giá rủi ro và tối ưu tại [04_RISK_ASSESSMENT_AND_OPTIMIZATION.md](04_RISK_ASSESSMENT_AND_OPTIMIZATION.md).

---

## 1. Tổng Quan Luồng Dữ Liệu (End-to-End Pipeline)

```mermaid
flowchart LR
    A["02_inputs/2026/2026-11_FS.xlsx (15 sheets)"] --> B["input_resolver.py (Detect file & kỳ YYYY-MM)"]
    B --> C["build_viz_workbook.py (Build DOAU_Viz + Link_Check)"]
    C --> D["Excel COM Recalculation (Tính & cache giá trị công thức)"]
    D --> E["extract_from_viz.py (Đọc cache + 6 bài đối chiếu kế toán)"]
    E --> F["extracted_data.json"]
    F --> G["generate_cfa_agenda_report.py + Playwright -> PDF"]
```

---

## 2. Cơ Chế Detect File & Kiểm Tra Đầu Vào

### 2.1. `src/report/input_resolver.py` (Tự động tìm file theo kỳ `YYYY-MM`)
Khi chạy `python run.py --period 2026-11`:
1. **Tìm thư mục năm**: Trỏ vào `02_inputs/<YYYY>/` (ví dụ `02_inputs/2026/`).
2. **Ưu tiên `.xlsx` trước `.xlsm`**: Hàm `_find_workbook_by_stem` tìm `<YYYY>-<MM>_FS.xlsx` trước, nếu không có mới tìm `.xlsm`.
3. **Không cần file `*_CF` riêng**: Nếu không có `<YYYY>-<MM>_CF.*`, hệ thống tự kiểm tra sheet `"CF"` bên trong file `*_FS.xlsx` và gán `cf_path = fs_path`.
4. **Không cần file `2025_FS` riêng**: Nếu không có thư mục `02_inputs/2025/`, `y2025_path` trả về `None` và pipeline tự dùng `004-DOAU-2025` / `DOAU 2025` nằm sẵn trong `*_FS.xlsx`.

### 2.2. `src/report/prepare_monthly_input.py` (Chuẩn hóa & Quét lỗi)
Trước khi đưa vào `02_inputs/`, script này thực hiện:
- Chuẩn hóa tên sheet theo alias (`AR Aging` → `AR`, `AP Aging` → `AP`).
- Quét toàn bộ ô trên các sheet trọng yếu để phát hiện chuỗi lỗi Excel (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`).
- Kiểm tra sự tồn tại của các cột bắt buộc trên `Sales by cust`, `GP`, `INV`.

---

## 3. Cơ Chế Detect & Lấy Dữ Liệu Chi Tiết Từng Sheet (`2026-11_FS.xlsx`)

### Bảng Tóm Tắt 15 Sheets

| # | Tên Sheet | Đơn Vị | Nguồn / Vai Trò | Sheet Đích trong `DOAU_Viz` |
| :---: | :--- | :---: | :--- | :--- |
| 1 | `DOAU 2026` | USD | P&L + BS theo từng tháng 2026 | `Monthly_PnL`, `OPEX_YoY` |
| 2 | `004-DOAU-2026` | VND | BCTC VN (Mẫu B01-DN, TT99/2025) từ `DOAU 2026 * $N$3` | `AR_AP_BS` (chia `$N$3` về USD) |
| 3 | `DOAU 2025` | USD | P&L + BS theo tháng năm 2025 | `OPEX_YoY`, `AR_AP_BS` |
| 4 | `004-DOAU-2025` | VND | BCTC VN (TT99/2025) so sánh năm 2025 | `AR_AP_BS` (chia `$N$3` về USD) |
| 5 | `PL YTD Nov 26` | USD | P&L lũy kế YTD 2026 vs 2025 | `KPI_Summary`, `OPEX_YoY`, `Top_Customer_SKU` |
| 6 | `PL` | USD | P&L tháng gần nhất & tháng trước (MoM) | `KPI_Summary` |
| 7 | `BS` | USD | Balance Sheet tổng hợp USD (dùng cho các dòng chi tiết phụ) | `AR_AP_BS`, `Top_Customer_SKU` |
| 8 | `CF` | USD | Lưu chuyển tiền tệ gián tiếp (IAS 7) + Adjusted EBITDA | `KPI_Summary`, `Cash_Flow` |
| 9 | `Summary` | USD | Bảng tổng hợp nhanh BS/FX nội bộ trong file gốc | Tham khảo nội bộ (không kéo trực tiếp) |
| 10 | `Inventory adjust` | USD | Nhật ký bút toán điều chỉnh tồn kho (COGS) | Tham khảo nội bộ (đã phản ánh vào `PL`/`INV`) |
| 11 | `INV` | USD | Tồn kho chi tiết theo SKU & nhóm hàng | `Top_Customer_SKU` |
| 12 | `AR` | USD | Công nợ phải thu theo tuổi nợ (Aging) | `AR_AP_BS` |
| 13 | `AP` | USD | Công nợ phải trả theo tuổi nợ (Aging) | `AR_AP_BS` |
| 14 | `GP` | USD | Sổ chi tiết doanh thu & giá vốn theo giao dịch/SKU | `Raw_GP` → `Top_Customer_SKU` |
| 15 | `Sales by cust` | USD | Sổ chi tiết bán hàng theo khách hàng | `Raw_Sales_Cust` → `Top_Customer_SKU` |

---

### Chi Tiết Cơ Chế Detect Của Từng Sheet

#### 1. `DOAU 2026` (P&L và BS theo tháng — USD)
- **Cơ chế detect cột tháng**: Quét **dòng 3** từ trái sang phải để tìm các ô kiểu `datetime` có `year == 2026` và `month <= 11` (tương ứng Jan–Nov 2026).
- **Cơ chế lọc tháng đã khóa sổ**: Chỉ lấy các tháng có `Total Revenue > 0` (tự động nhận diện `latest_month = Nov 2026` và `prior_month = Oct 2026`).
- **Cơ chế detect dòng**: Dùng `build_sheet_row_map(ws_data)` chuẩn hóa tên chỉ tiêu ở cột A–F về chữ thường (`normalize_label`), ví dụ `"total revenue"`, `"total cogs"`, `"gross profit"`, `"total administration expenses"`, `"total sales expenses"`, `"total expense"`, `"net ordinary income"`, `"ebitda"`.
- **Dữ liệu kéo sang `DOAU_Viz`**:
  - `Monthly_PnL`: Kéo công thức trực tiếp từng tháng Jan–Nov 2026, đồng thời tính bảng `Quarterly Summary` (Q1, Q2, Q3, Latest Month, YTD 11M).
  - `OPEX_YoY`: Kéo chi tiết 12 khoản mục OPEX tháng gần nhất (Payroll, Storage, Bad Debts, Shipping...).

#### 2. `004-DOAU-2026` (BCTC Việt Nam B01-DN năm 2026 — VND)
- **Nguồn tính của sheet gốc**: Mỗi chỉ tiêu dùng công thức `=SUMIFS('DOAU 2026'!Q:Q, 'DOAU 2026'!$S:$S, '004-DOAU-2026'!$C<row>) * '004-DOAU-2026'!$N$3`.
- **Tỷ giá quy đổi (`$N$3`)**: Ô `$N$3` lưu tỷ giá chính thức **`26,274.50` VND/USD**.
- **Cơ chế detect dòng & cột trong `build_viz_workbook.py`**:
  - Quét **cột C (`Mã số`)** để lập từ điển `Mã số -> số dòng`.
  - Cột tháng báo cáo được tính theo công thức `col = 4 + month` (tháng 11 → cột 15 = `O`).
  - Áp dụng chuẩn **Thông tư 99/2025/TT-BTC**:
    - `100` (Short-term assets), `110` (Cash), `131` (Customer AR), `136` (Allowance), `140` (Inventory), `161` (Prepaid)
    - `220` (Fixed assets), `221` (Tangible FA), `223` (Accum. Depr.), **`280` (TOTAL ASSETS = `100 + 200`)**
    - `300` (Total Liabilities), `310` (Current Liabilities), `311` (AP), `330` (LT Liabilities), `400` (Total Equity), `440` (TOTAL CAPITAL = `300 + 400`).
- **Quy đổi về USD trên `DOAU_Viz`**: Mọi ô kéo từ `004-DOAU-2026` vào `AR_AP_BS` đều tự động chia cho `$N$3` bằng công thức:
  `=('...\02_inputs\2026\[2026-11_FS.xlsx]004-DOAU-2026'!$O$<row>)/('...\02_inputs\2026\[2026-11_FS.xlsx]004-DOAU-2026'!$N$3)`

#### 3. `DOAU 2025` & `004-DOAU-2025` (Dữ liệu so sánh năm 2025)
- **`DOAU 2025` (USD)**:
  - Detect cột tháng theo **dòng 3** (`year == 2025`), dùng cho chuỗi `Admin Exp`, `Sales Exp`, `Total OPEX` 12 tháng 2025 và so sánh OPEX tháng cùng kỳ (`month == 11`) trên sheet `OPEX_YoY`, cũng như xu hướng tồn kho 2025 trên `AR_AP_BS`.
- **`004-DOAU-2025` (VND)**:
  - Cấu trúc giống `004-DOAU-2026` (mã số cột C, tỷ giá tại `$N$3 = 26,274.50`, cột tháng `4 + month`).
  - Kéo các chỉ tiêu BS so sánh 2025 (`110` Cash, `130` AR, `140` Inventory, `100` Total Current Assets) sang `AR_AP_BS` và chia cho `'004-DOAU-2025'!$N$3` về USD.

#### 4. `PL YTD Nov 26` (Lũy kế YTD 2026 vs 2025 — USD)
- **Cơ chế detect sheet**: Tìm sheet có tên chứa `"PL YTD"` (tự động bắt `PL YTD Nov 26`).
- **Cơ chế detect cột**: Cột **B** (`Jan - Nov 26`) và cột **C** (`Jan - Nov 25`).
- **Cơ chế detect dòng**: Dùng `build_sheet_row_map(ws_ytd)` dò theo nhãn (`total revenue`, `sales`, `total cogs`, `gross profit`, `total administration expenses`, `total sales expenses`, `total expense`, `net ordinary income`, `net income`, `total payroll expenses`, `salaries & wages`, `hourly wages`, `employer payroll taxes`).
- **Đích đến**: `KPI_Summary` (YTD YoY), `OPEX_YoY` (YTD drivers), `Top_Customer_SKU` (HR Payroll).

#### 5. `PL` (P&L Tháng Hiện Tại vs Tháng Trước — USD)
- **Cơ chế detect**: Dùng `build_sheet_row_map(ws_pl)` tìm các dòng P&L chuẩn; lấy số liệu tháng gần nhất và tháng trước để tạo bảng so sánh MoM (Month-over-Month) trên `KPI_Summary`.

#### 6. `BS` (Balance Sheet USD)
- **Cơ chế detect**: Dùng `build_sheet_row_map(ws_bs)` đọc cột **K** (cột 11) cho các tiểu mục tài sản cố định chi tiết (`Construction in Progress`, `Automation`, `Building Improvements`, `Auto`, `Furniture & Equipment`, `Office & Computer Equipment`) và các khoản vay dài hạn chi tiết (`East West 1/2`, `Dan D Foods Ltd`, `Danway`, `DDP LLC`, `Horseshoe`) vốn không tách dòng riêng trên mẫu `004-DOAU-2026`.
- Ngoài ra, `Top_Customer_SKU` tham chiếu `BS!K<total inventory asset>` để đối chiếu với `INV`.

#### 7. `CF` (Lưu Chuyển Tiền Tệ Gián Tiếp & Adjusted EBITDA — USD)
- **Cơ chế detect**: Dò cột **A** theo nhãn (`Net Income`, `Depreciation & Amortization`, `Changes in Working Capital`, `Net Cash from Operating Activities (CFO)`, `Net Cash from Investing Activities (CFI)`, `Net Cash from Financing Activities (CFF)`, `Opening Cash`, `Closing Cash`, `Adjusted EBITDA`).
- **Cột lấy số liệu**: Cột **C** (`YTD 2026`) và các cột tháng bắt đầu từ cột **D** (`Jan` → `Nov`).
- **Đích đến**: `KPI_Summary` (Adjusted EBITDA) và `Cash_Flow`.

#### 8. `Summary` & `Inventory adjust`
- **`Summary`**: Bảng tổng hợp nhanh Balance Sheet tháng 11/2026 phục vụ kiểm tra chéo nội bộ trong file Excel gốc; pipeline không kéo trực tiếp từ đây.
- **`Inventory adjust`**: Danh sách bút toán điều chỉnh tồn kho (DatNinja batch search → `Cost of Goods Sold`); giá trị đã được kết chuyển vào `PL` và `INV`.

#### 9. `INV` (Tồn Kho Chi Tiết 525 Dòng — USD)
- **Cơ chế detect động các nhóm hàng (`_inv_rows`)**: Quét cột **1–4** của sheet `INV` để tìm các dòng bắt đầu bằng `"Total "` (ví dụ `Total RMNUT`, `Total RMINGREDIENT`, `Total RMFRUIT`, các dòng `Total PK...`, `Total Inventory`, `Total FGBNUT/FGBSEED`, `Total FGPCEREAL/FGPFRUIT/FGPNUT`, `Total Assembly`) và dòng khớp chính xác `"TOTAL"` (dòng 524 = `$2,703,412.71`), lấy giá trị tại **cột I** (cột 9 — Asset Value).
- **Top SKUs**: Lọc các dòng SKU có `Asset Value > 0` (cột E = tên SKU, cột I = giá trị), sắp xếp giảm dần và kéo sang `Top_Customer_SKU`.

#### 10. `AR` (Công Nợ Phải Thu — USD)
- **Cơ chế `ar_offset` tự động**: Kiểm tra dòng 1 cột C (`ws_ar.cell(1, 3)`): nếu là `"Current"` (tức cột A là `Kind`, cột B là `Name`), đặt `ar_offset = 1` và đọc 6 cột số liệu từ **cột 3 → 8** (`Current`, `1-30`, `31-60`, `61-90`, `>90`, `TOTAL`).
- **Dòng tổng**: Tự động tìm dòng có tên `"TOTAL"` (dòng 63 = `$3,553,228.86`, khớp tuyệt đối với mã `131` trên `004-DOAU-2026`).

#### 11. `AP` (Công Nợ Phải Trả — USD)
- **Cơ chế detect**: Tương tự `AR`, kiểm tra `ap_offset` (cột A = `Kind`, cột B = `Name`), kéo từng nhà cung cấp có số dư khác 0 và dòng `"TOTAL"` (`AP_REPORTED_TOTAL = $2,259,350.34`, khớp với mã `311` trên `004-DOAU-2026`).

#### 12. `GP` (Chi Tiết Lợi Nhuận Gộp Theo SKU — USD)
- **Cơ chế xử lý**: Đọc toàn bộ dòng giao dịch từ `GP` (cột E = Item, cột F = Account, cột H = Debit, cột I = Credit), ghi sang sheet trung gian `Raw_GP` trong `DOAU_Viz`, sau đó dùng hàm Excel `=SUMIFS(...)` trên `Top_Customer_SKU` để tổng hợp Doanh thu, Giá vốn, Lãi gộp và % GM cho từng SKU.

#### 13. `Sales by cust` (Chi Tiết Bán Hàng Theo Khách Hàng — USD)
- **Cơ chế xử lý**: Đọc các dòng giao dịch bán hàng (cột F/Name = Khách hàng, cột K = Sales, cột M = Cost), ghi sang sheet trung gian `Raw_Sales_Cust` trong `DOAU_Viz`, sau đó dùng `=SUMIFS(...)` trên `Top_Customer_SKU` để xếp hạng Top Customers theo doanh thu và biên lợi nhuận.

---

## 4. Cơ Chế `Link_Check` & 6 Bài Kiểm Tra Đối Chiếu (`extract_from_viz.py`)

1. **`Link_Check` trực tiếp trong Excel (`DOAU_Viz`)**:
   - Cột `Link_Check` sử dụng công thức `=IF(ISERROR(C<row>),"ERR","OK")` để đảm bảo mọi công thức link ngoại không bị `#REF!`, `#NAME?`, `#VALUE!`, hoặc `#N/A` sau khi Excel COM tính lại.
2. **6 bài kiểm tra đối chiếu tự động trong `extract_from_viz.py`** (ngưỡng sai số làm tròn `tolerance = 1.00` USD):
   1. Tổng doanh thu 11 tháng (`Monthly_PnL`) == Doanh thu YTD (`PL YTD Nov 26`).
   2. Lãi gộp YTD == `Revenue YTD - COGS YTD`.
   3. `Total Assets` (mã `280 / $N$3`) == `Total Liabilities & Equity` (mã `440 / $N$3`).
   4. Tổng `AR Aging` (`AR_REPORTED_TOTAL`) == `Accounts Receivable` trên BS (mã `131 / $N$3`).
   5. Tổng `AP Aging` (`AP_REPORTED_TOTAL`) == `Accounts Payable` trên BS (mã `311 / $N$3`).
   6. Tổng các nhóm `INV` == Tổng giá trị SKU trên `INV` (`TOTAL`).
