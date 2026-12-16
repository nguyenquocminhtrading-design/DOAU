# Chuẩn Nhập Liệu Đầu Vào & Bản Đồ Truy Xuất Từng Sheet (Input Standards) – DOAU

Tài liệu này quy định chi tiết **từng file, từng sheet** mà pipeline `run.py` truy xuất, cách hệ thống đọc/liên kết dữ liệu, và **các quy tắc bắt buộc** khi nhập liệu vào `inputs/`.

---

## 1. Quy Tắc Thư Mục & Đặt Tên File

- **Baseline năm trước**: `02_inputs/2025/2025_FS.xlsm` (hoặc `.xlsx`).
- **Dữ liệu hàng tháng**: Đặt trong `02_inputs/<YYYY>/` với đúng định dạng:
  - Financial Statements: `YYYY-MM_FS.xlsm` (ví dụ: `2026-10_FS.xlsm`)
  - Cash Flow: `YYYY-MM_CF.xlsm` (ví dụ: `2026-10_CF.xlsm`)
- **Không** để file tạm (`~$...`) đang mở trong thư mục khi chạy pipeline.

---

## 2. Bản Đồ Truy Xuất Chi Tiết Từng Sheet

### A. File `YYYY-MM_FS.xlsm` (`wb_fs`)

| Sheet Nguồn | Sheet Đích (`DOAU_Viz`) | Cách Truy Xuất | Quy Tắc Bắt Buộc Khi Nhập Liệu |
| :--- | :--- | :--- | :--- |
| **`007-DOAU data`** | `Monthly_PnL` | Link trực tiếp (`ext_formula`) theo từng tháng | Giữ nguyên cấu trúc dòng chỉ tiêu P&L và header tháng; không chèn dòng trống giữa bảng. |
| **`<M>M YTD`** *(vd: `10M YTD`)* | `KPI_Summary` | Link trực tiếp (`ext_formula`) | Tên sheet phải khớp đúng số tháng (`10M YTD` cho tháng 10). |
| **`PL`** | `KPI_Summary` | Link trực tiếp (`ext_formula`) | Giữ nguyên cấu trúc dòng doanh thu, chi phí, lợi nhuận. |
| **`BS`** | `AR_AP_BS` | Link trực tiếp (`ext_formula`) | Giữ nguyên cấu trúc Tài sản / Nguồn vốn; không để lỗi công thức. |
| **`AR`** | `AR_AP_BS` | Link trực tiếp (`ext_formula`) theo tuổi nợ | Giữ nguyên các cột aging (`Current`, `1-30`, `31-60`, `61-90`, `>90`). |
| **`AP`** | `AR_AP_BS` | Link trực tiếp (`ext_formula`) theo tuổi nợ | Giữ nguyên các cột aging phải trả nhà cung cấp. |
| **`Sales by cust`** | `Raw_Sales_Cust` → `Top_Customer_SKU` | `Raw_Sales_Cust` link trực tiếp cột `A` (Customer), `K` (Sales), `M` (Cost); `Top_Customer_SKU` dùng `=SUMIFS(Raw_Sales_Cust!...)` | **Cột A, K, M** phải giữ đúng vị trí; ô số phải là numeric. |
| **`GP`** | `Raw_GP` → `Top_Customer_SKU` | `Raw_GP` link trực tiếp cột `E` (Item), `F` (Account), `H` (Debit), `I` (Credit); `Top_Customer_SKU` dùng `=SUMIFS(Raw_GP!...)` | **Cột E, F, H, I** phải giữ đúng vị trí. Cột `F` chỉ dùng đúng nhãn `"Sales"` hoặc `"Cost of Goods Sold"`. |
| **`INV`** | `Top_Customer_SKU` | Link trực tiếp (`ext_formula`) cột `E` (SKU) & `I` (Asset Value) | Tên SKU ở cột `E` phải đúng định dạng `MÃ_SKU (...)` (khớp regex `^[A-Za-z0-9_-]+\s*\(`). |

### B. File `YYYY-MM_CF.xlsm` (`wb_cf`)

| Sheet Nguồn | Sheet Đích (`DOAU_Viz`) | Cách Truy Xuất | Quy Tắc Bắt Buộc Khi Nhập Liệu |
| :--- | :--- | :--- | :--- |
| **`CF`** | `Cash_Flow` | Link trực tiếp (`ext_formula`) | Giữ nguyên cấu trúc dòng tiền CFO / CFI / CFF và số dư tiền cuối kỳ. |

### C. File `2025_FS.xlsm` (`wb_25`)

| Sheet Nguồn | Sheet Đích (`DOAU_Viz`) | Cách Truy Xuất | Quy Tắc Bắt Buộc Khi Nhập Liệu |
| :--- | :--- | :--- | :--- |
| **`DOAU 2025`** | `OPEX_YoY` | Link trực tiếp (`ext_formula`) | Giữ nguyên cấu trúc dòng OPEX 2025 để đối chiếu YoY. |
| **`Pivot `** *(có dấu cách cuối)* | `Top_Customer_SKU` | Link trực tiếp (`ext_formula`) | **Không xóa dấu cách ở cuối tên sheet `Pivot `**; giữ nguyên bảng khách hàng 2025. |

---

## 3. Quy Tắc Chung Về Dữ Liệu & Đối Chiếu

1. **Tuyệt đối không để lỗi Excel**: `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!` sẽ làm pipeline dừng ngay lập tức.
2. **Không nhập text vào ô số**: Không điền `"N/A"`, `"-"`, `"TBD"` vào các ô số liệu.
3. **Không chèn dòng trống giữa bảng**: Bộ đọc (`extract_from_viz.py`) dừng đọc block khi gặp dòng trống.
4. **Sai số đối chiếu (Reconciliation)**: Tổng hợp giữa các sheet phải khớp trong ngưỡng sai số làm tròn `<= 0.05`.
5. **Lưu file sau khi tính toán**: Luôn lưu file Excel sau khi cập nhật số liệu trước khi chạy `run.py`.

---

## 4. Kiểm Tra Sau Khi Nhập Liệu

```powershell
.venv\Scripts\python.exe run.py --period YYYY-MM
```
