# MASTER WORKFLOW README — Quy Trình Quản Lý & Xuất Báo Cáo Tháng DOAU (4 Giai Đoạn)

Tài liệu này hướng dẫn **từng bước (step-by-step)** quy trình hằng tháng theo cấu trúc thư mục mới:
`01_raw_drop/` → `02_inputs/` → `03_audit_check/` → `04_reports/` (+ `logs/` để debug).

---

## Bản Đồ Thư Mục Hàng Tháng (Nhìn Là Biết Ngay)

| Thư mục | Vai trò | Bạn làm gì ở đây? |
| :--- | :--- | :--- |
| **`01_raw_drop/<YYYY-MM>/`** | **Điểm thả file thô** | Hàng tháng thả file Excel kế toán mới nhất vào đây (ví dụ `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsm`). |
| **`02_inputs/<YYYY>/`** | **Dữ liệu chuẩn đã kiểm tra** | Script `prepare_monthly_input.py` tự chuẩn hóa & lưu thành `YYYY-MM_FS.xlsm` và `YYYY-MM_CF.xlsm` tại đây. |
| **`03_audit_check/<YYYY-MM>/`** | **Điểm check giữa chừng** | Mở `preflight_check_<YYYY-MM>.md` xem thiếu sheet/cột/file gì; kiểm tra `DOAU_Viz_<YYYY-MM>.xlsx` & `extracted_data.json`. |
| **`04_reports/<YYYY-MM>/`** | **Báo cáo cuối cùng** | Nhận `DOAU_Management_Report_<YYYY-MM>.pdf`, file HTML và ảnh từng trang `rendered_pages/`. |
| **`logs/`** | **Nhật ký Debugging** | Xem `YYYY-MM_prep.log` và `YYYY-MM_pipeline.log` nếu có lỗi chi tiết. |
| **`99_archive/`** | **Kho lưu trữ cũ** | Chứa các file nháp, autosave, báo cáo cũ đã dọn gọn. |

---

## Quy Trình 4 Bước Hằng Tháng (Ví dụ với Tháng `2026-11`: `Copy of FS DOAU Nov 26 Adjusted.xlsm`)

### Bước 1: Thả File Thô Vào `01_raw_drop/2026-11/`
Đặt file kế toán mới nhất vào:
`01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsm`

### Bước 2: Chuẩn Hóa, Kế Thừa Lịch Sử & Sinh Pre-Flight Check
Chạy lệnh sau (tự động lấy file trong `01_raw_drop/2026-11/`, kế thừa sheet `007-DOAU data` từ tháng `2026-10` nếu file mới chưa có, đổi tên sheet chuẩn và quét lỗi):

```powershell
# Kiểm tra thử trước (Dry-run, chưa ghi file vào 02_inputs)
python -m src.report.prepare_monthly_input --period 2026-11 --merge-from 2026-10 --dry-run --debug

# Chạy chính thức (lưu vào 02_inputs/2026/2026-11_FS.xlsm)
python -m src.report.prepare_monthly_input --period 2026-11 --merge-from 2026-10 --debug
```

*(Nếu đã có file Cash Flow tháng 11, thêm `--cf "01_raw_drop/2026-11/2026-11_CF.xlsm"`.)*

### Bước 3: Check Giữa Chừng Tại `03_audit_check/2026-11/`
Mở file **`03_audit_check/2026-11/preflight_check_2026-11.md`**:
- Mục **Action Items** liệt kê chính xác: file nào thiếu (`2026-11_CF.xlsm`), sheet/cột nào trống (`007-DOAU data` cột tháng 11 nếu chưa điền), ô nào lỗi `#REF!`, kèm **lệnh/cách sửa ngay**.

### Bước 4: Chạy Pipeline Xuất Báo Cáo Hoàn Chỉnh
Khi dữ liệu đã sẵn sàng (hoặc dùng `--allow-missing-cf` nếu chưa có file Cash Flow):

```powershell
python run.py --period 2026-11 --allow-missing-cf --debug
```

*(Khi đã bổ sung `02_inputs/2026/2026-11_CF.xlsm`, bỏ cờ `--allow-missing-cf` để xuất đủ Cash Flow & EBITDA.)*

---

## Cách Đọc Lỗi & Debugging Khi Thiếu Dữ Liệu
Mọi script đều gắn `diagnostics.py` — khi thiếu bất kỳ file, sheet, cột hay lệch đối chiếu, hệ thống sẽ:
1. In khung **`[MISSING / ERROR]`** gồm 4 dòng: **Where** (file/sheet/ô nào) → **Why** (tại sao cần) → **Fix Hint** (cách sửa/lệnh chạy lại).
2. Ghi đầy đủ lịch sử vào `logs/<YYYY-MM>_prep.log` và `logs/<YYYY-MM>_pipeline.log`.
3. Cập nhật bảng kiểm tra tại `03_audit_check/<YYYY-MM>/preflight_check_<YYYY-MM>.md`.
