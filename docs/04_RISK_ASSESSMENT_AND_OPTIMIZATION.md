# Đánh Giá Toàn Diện Rủi Ro Dây Chuyền & Đề Xuất Tối Ưu Quy Trình Đầu Vào (`DOAU`)

Tài liệu này đánh giá toàn bộ các rủi ro kỹ thuật và dữ liệu xuyên suốt 5 tầng của dây chuyền báo cáo DOAU (từ file Excel đầu vào → `DOAU_Viz` → `extracted_data.json` → Báo cáo PDF), đồng thời đề xuất phương án tối ưu quy trình xử lý dữ liệu đầu vào theo kiến trúc **8 sheet cốt lõi**.

---

## 1. Kiến Trúc Tối Giản Mới (8 Sheet Cốt Lõi)

| # | Sheet Bắt Buộc | Dữ Liệu Cung Cấp | Thay Thế Cho Các Sheet Cũ Đã Bỏ |
| :---: | :--- | :--- | :--- |
| 1 | `DOAU 2026` | BS, P&L từng tháng, YTD 2026 (`SUM` Jan..N), OPEX, HR Payroll (USD) | `BS`, `PL`, `PL YTD Nov 26`, `004-DOAU-2026`, `Summary` |
| 2 | `DOAU 2025` | BS so sánh, P&L từng tháng, YTD 2025 (`SUM` Jan..N), OPEX YoY (USD) | `2025_FS.xlsm`, `004-DOAU-2025` |
| 3 | `CF` | Lưu chuyển tiền tệ gián tiếp (CFO/CFI/CFF) & Adjusted EBITDA | `YYYY-MM_CF.xlsm` |
| 4 | `INV` | Chi tiết tồn kho theo SKU & nhóm hàng | `Inventory adjust` (đã phản ánh vào `DOAU 2026` & `INV`) |
| 5 | `AR` | Aging phải thu theo khách hàng (`Current`, `1-30`, `31-60`, `61-90`, `>90`, `TOTAL`) | — |
| 6 | `AP` | Aging phải trả theo nhà cung cấp | — |
| 7 | `GP` | Chi tiết doanh thu & giá vốn theo SKU | — |
| 8 | `Sales by cust` | Chi tiết bán hàng theo khách hàng | — |

---

## 2. Ma Trận Đánh Giá Rủi Ro Toàn Dây Chuyền

### Tầng 1: Dữ Liệu Đầu Vào (`02_inputs/<YYYY>/YYYY-MM_FS.xlsx`)
| Mức Độ | Rủi Ro | Nguyên Nhân & Dấu Hiệu Thực Tế Đã Gặp | Biện Pháp Kiểm Soát Hiện Tại & Đề Xuất |
| :---: | :--- | :--- | :--- |
| **CAO** | **Sai lệch ngày tháng ở dòng 3 (`DOAU 2026` / `DOAU 2025`)** | Ví dụ cột tháng 8 trong `DOAU 2026` bị nhập `2026-08-21` thay vì `2026-08-01`. Nếu nhập dạng text (không phải `datetime`) hoặc thiếu tháng, cột sẽ bị bỏ qua âm thầm. | Kiểm tra `isinstance(val, datetime)` và **bổ sung check liên tục từ tháng 1 đến `period.month`** trong `prepare_monthly_input.py`. |
| **CAO** | **Công thức link ngoài hỏng trong `DOAU 2025`** | Ô `G1` của `DOAU 2025` có công thức `='[170]NCI & FX'!C47`. Nếu nhân sự mở file sửa và lưu đè, Excel có thể biến vùng dữ liệu thành `#REF!`. | `prepare_monthly_input.py` quét toàn bộ ô tìm `#REF!`, `#NAME?`, `#VALUE!`. Đề xuất **Paste Values** cho `DOAU 2025` vì dữ liệu 2025 đã chốt cố định. |
| **TRUNG BÌNH** | **Đổi tên chỉ tiêu hoặc chèn/xóa dòng** | `build_sheet_row_map` tra cứu theo tên dòng (`normalize_label`). Nếu đổi chính tả tên dòng (vd `Total REVENUE` → `Revenue Total`), code rơi về fallback row cũ và có thể lấy nhầm dòng. | Chuẩn hóa template 8 sheets cố định; nếu không tìm thấy key trong `row_map`, **raise cảnh báo rõ ràng** thay vì âm thầm dùng fallback row. |
| **TRUNG BÌNH** | **Dịch cột `AR` / `AP` (`Kind` ở cột A)** | Một số tháng `AR`/`AP` có cột `Kind` ở cột A làm dữ liệu dịch sang phải 1 cột (`ar_offset = 1`). | Đã xử lý tự động bằng kiểm tra header `"Current"` ở cột C (`ar_offset = 1` → đọc cột `3..8`). |
| **THẤP** | **Đổi cấu trúc dòng `TOTAL` trên `INV`** | Số lượng SKU thay đổi mỗi tháng làm dòng `TOTAL` dịch chuyển (vd `538` → `524`). | Đã xử lý bằng `_inv_rows()` quét động theo nhãn `"Total ..."` và khớp chính xác `"TOTAL"`. |

### Tầng 2: Xây Dựng `DOAU_Viz` & Excel COM Recalculation (`build_viz_workbook.py`)
| Mức Độ | Rủi Ro | Phân Tích | Biện Pháp Kiểm Soát |
| :---: | :--- | :--- | :--- |
| **CAO** | **Phụ thuộc Excel COM trên Windows** | `extract_from_viz.py` đọc `data_only=True` nên bắt buộc phải chạy Excel COM để lưu cache công thức. Nếu Excel bị treo hoặc bật hộp thoại "Update Links" / "Protected View", pipeline sẽ kẹt hoặc trả về `None`. | Đã bật `DisplayAlerts = False`, `AskToUpdateLinks = False` và thêm cột `Link_Check` (`=IF(ISERROR(...),"ERR","OK")`) trên `AR_AP_BS`. |
| **THẤP** | **Lệch đơn vị tiền tệ (VND vs USD)** | Trước đây kéo `004-DOAU-2026` (VND) trộn với các sheet USD gây lệch hàng trăm tỷ. | **Đã triệt tiêu 100%**: toàn bộ 8 sheet cốt lõi đều dùng chung đơn vị **USD**. |

### Tầng 3: Trích Xuất & Đối Chiếu (`extract_from_viz.py`)
| Mức Độ | Rủi Ro | Phân Tích | Biện Pháp Kiểm Soát |
| :---: | :--- | :--- | :--- |
| **TRUNG BÌNH** | **Ngưỡng sai số làm tròn (`tolerance`)** | Khi đối chiếu tổng các tháng với YTD hoặc Aging với BS, sai số làm tròn thập phân có thể vượt `0.05` USD. | Sau khi tính YTD trực tiếp từ `DOAU 2026`, sai số doanh thu về `0.00`; vẫn giữ `tolerance = 1.00` USD để an toàn cho các kỳ sau. |
| **THẤP** | **Thiếu 1 trong 6 phép đối chiếu kế toán** | Nếu `Total Assets != L&E` hoặc `AR/AP Aging != BS`, pipeline dừng ngay trước khi xuất PDF để tránh xuất báo cáo sai số. | Giữ nguyên cơ chế fail-fast của `extract_from_viz.py` và log chi tiết tại `logs/<YYYY-MM>_pipeline.log`. |

### Tầng 4: Xuất Báo Cáo HTML / PDF (`generate_cfa_agenda_report.py` & `render_playwright.py`)
| Mức Độ | Rủi Ro | Phân Tích | Biện Pháp Kiểm Soát |
| :---: | :--- | :--- | :--- |
| **TRUNG BÌNH** | **Tràn trang A4 (Overflow) khi số liệu hoặc tên SKU dài** | Nếu tên khách hàng/SKU quá dài hoặc bảng có thêm dòng, nội dung có thể tràn khỏi khung A4. | Playwright đã tích hợp kiểm tra chiều cao trang và render từng trang PNG (`page_01.png`..`page_09.png`) để kiểm tra trực quan. |

---

## 3. Đề Xuất Phương Án Tối Ưu Quy Trình Xử Lý Dữ Liệu Đầu Vào

1. **Chuẩn hóa File Input Hàng Tháng chỉ còn đúng 8 Sheets (`.xlsx`)**:
   - Không cần tạo/duy trì `BS`, `PL`, `PL YTD ...`, `004-DOAU-2026`, `004-DOAU-2025`, `Summary`, `Inventory adjust`, hay file `*_CF.xlsm`, `2025_FS.xlsm` rời.
   - **Lợi ích**: Giảm ~47% số sheet (15 → 8), giảm dung lượng file, loại bỏ hoàn toàn rủi ro lệch tỷ giá VND/USD và lệch mã TT99 (`270`/`280`).
2. **Đóng băng giá trị (Paste Values) cho `DOAU 2025`**:
   - Số liệu 2025 đã chốt lịch sử; xóa công thức link ngoài `='[170]NCI & FX'!C47` ở `DOAU 2025` để file `YYYY-MM_FS.xlsx` hoàn toàn độc lập, không bao giờ hỏi Update Links ngoài.
3. **Chạy Pre-Flight Validator trước khi chạy Pipeline**:
   - Trước khi chạy `python run.py --period YYYY-MM`, chạy `python -m src.report.prepare_monthly_input --period YYYY-MM --dry-run` để kiểm tra đủ 8 sheets, không có lỗi công thức (`#REF!`, `#NAME?`) và đúng cột dữ liệu.
4. **Tách riêng quy trình BCTC Việt Nam (nếu cần nộp thuế/nội bộ)**:
   - Nếu kế toán vẫn cần mẫu B01-DN (`004-DOAU-2026`), giữ ở một workbook riêng cho kế toán VN, không trộn vào file input của pipeline báo cáo quản trị CFA USD.
