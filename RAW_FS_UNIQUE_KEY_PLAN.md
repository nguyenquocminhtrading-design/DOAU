# PLAN — Tạo key unique theo occurrence cho GP / Sales by cust (thay phân bổ COGS) + 2 cột kiểm tra duplicate ở raw và 2026-11 FS

> **Ngày:** 2026-12-26
> **Owner / Agent:** OpenCode agent
> **Status:** DONE — 2026-12-26: code + tests + raw annotation + staged + R1/R2 audit + promote + Exco pipeline + sheet audit PASS (xem mục 11).
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Branch hiện tại:** `feature/raw-fs-converter` (commit gần nhất `842a470`)
> **Plan liên quan:** `RAW_FS_VBA_TO_PYTHON_MASTER_PLAN.md`, `RAW_FS_CONVERSION_HANDOFF_2026-12-25.md`
> **Người duyệt:** User đã chọn **Option A** + **phương án B cho cột kiểm tra** (chỉ thêm cột `Occurrence` ở GP và Sales của mỗi file: raw GP `Z`, raw Sales `AE`, FS GP `M`, FS Sales `R`); xác nhận file gốc là `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`; đồng ý promote lại `02_inputs/2026/2026-11_FS.xlsx` + chạy lại Exco end-to-end; giữ draft code để hoàn thiện tiếp.
> **Data classification:** Confidential — financial data (không commit dữ liệu tài chính mới; không đưa raw transaction/PII ra ngoài workspace).
> **High-risk:** **YES** — sửa logic tính COGS/GP (financial logic), ghi thêm cột vào raw trong `01_raw_drop/**`, promote lại `02_inputs/2026/2026-11_FS.xlsx`, regenerate `03_audit_check/2026-11/**` và `04_reports/2026-11/**`. Bắt buộc independent fresh-context audit + human sign-off trước khi promote.

---

## 1. Task Contract

### 1.1 Goal (1–2 câu)

Thay cơ chế phân bổ COGS theo tỷ trọng Amount cho các dòng trùng key bằng **key unique theo occurrence** (`BaseKey|Account|#Occurrence`), đồng thời thêm **cột `Occurrence` kiểm tra duplicate** (phương án B: 1 cột ở GP + 1 cột ở Sales by cust = 2 cột/file) vào cả file raw `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` và file chuẩn hóa `02_inputs/2026/2026-11_FS.xlsx` để có thể đối chiếu trực tiếp từng dòng Sales ↔ GP COGS.

### 1.2 Acceptance criteria (đo được)

1. **Key công thức:**
   - `BaseKey = Type | Date(dd/mm/yyyy) | Num | Memo(trim)` (giữ đúng thứ tự dòng gốc).
   - GP: `Key = BaseKey | Account | #Occurrence` (occurrence đếm theo cặp `BaseKey + Account`, chuẩn hóa `Cost of Goods Sold`).
   - Sales by cust: `Key = BaseKey | Cost of Goods Sold | #Occurrence` (occurrence đếm theo `BaseKey` trên các dòng Sales).
   - Key ghi **giá trị static** vào workbook chuẩn (không dùng formula Excel cho cột Key), để filter/audit ổn định và không phụ thuộc recalc.
2. **Ghép COGS 1:1 theo occurrence, không phân bổ:**
   - Invoice `80305` (ngày `06/11/2026`, memo `Cashew, W240 R/S 25 lbs`):
     - GP COGS #1 = **34,045.30**; GP COGS #2 = **6,723.94** (tổng 40,769.24).
     - Sales #1 (Qty 400, Amount 40,000.00) → `Total cost = 34,045.30`, `Gross profit = 5,954.70`.
     - Sales #2 (Qty 79, Amount 7,603.75) → `Total cost = 6,723.94`, `Gross profit = 879.81`.
     - Không còn giá trị phân bổ cũ `34,257.17 / 6,512.07`.
   - Quy tắc mismatch: S=G → ghép 1:1; S=1,G>1 → cộng tổng COGS vào dòng Sales duy nhất; S>1,G≠S → raise `MissingDataError` (không đoán/không phân bổ); G=0 → cost 0; S=0,G>0 → raise qua gate unmatched COGS.
3. **Tổng số liệu 2026-11 không đổi:**
   - Sales rows = **252**; GP detail rows = **406**; GP COGS lines = **126**.
   - `sum(Sales.Amount) = 2,614,644.12`.
   - `sum(Sales.Total cost) = 2,290,268.10` (= tổng GP Debit−Credit cho COGS).
   - `sum(Sales.Gross profit) = 324,376.02`.
   - Các tổng Summary/DOAU/CF/AR/AP/PL/BS/INV/004-DOAU giữ nguyên như bản đang promote (`02_inputs` sha256 `fdcf02db...b6230c7`).
4. **Gate key unique:**
   - `gp.keys_unique`: tất cả 406 GP detail rows có key không rỗng và unique (dự kiến 388 key unique cho 406 rows vì có 12 nhóm trùng `BaseKey+Account`, 30 rows).
   - `sales.keys_unique`: tất cả 252 Sales rows có key không rỗng và unique (dự kiến 251 key unique cho 252 rows; chỉ trùng base key ở 80305).
   - `sales.cogs_by_key`: từng unique key có `Total cost` Sales == GP COGS `Debit − Credit` (tolerance 0.01).
5. **Cột kiểm tra duplicate (yêu cầu mới của user — user chốt phương án B):**
   - Mỗi file thêm **2 cột `Occurrence`**: 1 cột ở sheet `GP`, 1 cột ở sheet `Sales by cust` (không thêm cột `Base Key`).
   - Có mặt ở **cả 2 workbook**:
     - Raw: `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` — GP cột `Z`, Sales by cust cột `AE`.
     - Chuẩn hóa: `02_inputs/2026/2026-11_FS.xlsx` — GP cột `M`, Sales by cust cột `R`.
   - Chỉ điền cho detail rows (GP 406 dòng, Sales 252 dòng); group header/Total/TOTAL để trống; giá trị trong output FS khớp tuyệt đối với raw và với `#Occurrence` trong key unique.
   - Thêm gate đối chiếu `Occurrence` (liên tục 1..N, khớp raw ↔ output, khớp key unique) cho cả GP và Sales.
6. **Bảo toàn dữ liệu gốc:**
   - Backup raw trước khi thêm cột; verify toàn bộ cell gốc (formula + cached value) của raw không đổi so với backup, trừ 2 cột mới; file raw không bị mất cached values.
   - Backup `02_inputs/2026/2026-11_FS.xlsx` hiện tại trước khi promote; archive `03_audit_check/2026-11` + `04_reports/2026-11` trước khi regenerate.
7. **Kiểm thử & pipeline:**
   - Unit tests cập nhật/mới pass; ruff pass; staged conversion PASS toàn bộ gates; smoke pipeline staging PASS.
   - Independent fresh-context audit (read-only) APPROVED; human sign-off trước khi promote.
   - Sau promote: `python run.py --period 2026-11 --format exco` PASS; visual review gate PASS; `audit_workbook_integrity --period 2026-11` không ERROR.
8. **Tài liệu:** cập nhật conversion report, plan/handoff hoặc report diff nêu rõ thay đổi per-row 80305, vị trí 2 cột mới, hash raw/input mới, evidence commands + output.

### 1.3 In scope / Out of scope

**In scope:**
- `src/report/convert_raw_fs.py` (hoàn thiện draft Option A + 2 cột kiểm tra + gates).
- `src/report/tests/test_convert_raw_fs.py` (test duplicate 1:1, mismatch raise, key unique, cột kiểm tra, gate raw↔output).
- Script annotate raw (đề xuất `tools/annotate_raw_duplicate_columns.py`) + test synthetic cho script.
- Chạy annotate raw 2026-11 (có backup) và chạy converter 2026-11 staged → promote (nếu user duyệt).
- Pipeline `run.py --period 2026-11 --format exco` và `audit_workbook_integrity` (nếu user duyệt promote + rerun).
- Báo cáo/handoff/plan cập nhật trong workspace root/`logs/`.

**Out of scope:**
- Sửa `build_viz_workbook.py` / `extract_from_viz.py` / công thức kế toán khác (trừ khi pipeline phát hiện blocker do cột mới — sẽ báo và hỏi lại).
- Sửa `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` (file này Excel của user đã sửa ngoài phạm vi converter; lock file `~$Copy...` đang tồn tại).
- Sửa các tháng khác / dữ liệu lịch sử `DOAU 2025`, `004-DOAU-2025`, `004-DOAU-2025`.
- Xóa `99_archive`, purge git history, sửa báo cáo CFA.
- Commit dữ liệu tài chính mới (raw/02_inputs/03_audit_check/04_reports/logs).

### 1.4 Files allowed / forbidden

| Nhóm | Đường dẫn | Quy tắc |
| :--- | :--- | :--- |
| Code/test (được sửa) | `src/report/convert_raw_fs.py`, `src/report/tests/test_convert_raw_fs.py`, `tools/annotate_raw_duplicate_columns.py` (mới), test đi kèm (nếu tách) | Sửa trực tiếp bằng edit tool; commit explicit paths trên branch hiện tại |
| Docs/plan (được tạo/sửa) | `RAW_FS_UNIQUE_KEY_PLAN.md` (file này), plan/handoff/report liên quan ở root, `logs/2026-11_FS.conversion_report.*` (do converter ghi) | Markdown UTF-8, tiếng Việt giải thích / code English |
| Raw (chỉ thay đổi qua script annotate có backup + gate) | `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` | **Không dùng edit tool trực tiếp**; backup trước; verify cell-level |
| Output chuẩn (chỉ qua converter `--to-inputs` + backup) | `02_inputs/2026/2026-11_FS.xlsx` | Không dùng edit tool trực tiếp |
| Audit/report (chỉ qua `run.py`/audit tool + archive trước) | `03_audit_check/2026-11/**`, `04_reports/2026-11/**` | Archive bản hiện tại trước khi regenerate |
| Archive (chỉ ghi backup) | `99_archive/inputs/**`, `99_archive/...` | Chỉ copy backup, không xóa bản cũ |
| Forbidden | `Copy of FS DOAU Nov 26 Adjusted.xlsx`, `.env`, secrets, dữ liệu tháng khác | Không đụng |

### 1.5 Commands allowed (dự kiến khi được duyệt)

```powershell
# Tests / lint
python -m pytest src/report/tests/test_convert_raw_fs.py -q
python -m pytest src/report/tests -q
python -m ruff check --select E4,E7,E9,F src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py tools/annotate_raw_duplicate_columns.py

# Dry-run / staged convert (không ghi protected dirs)
python -m src.report.convert_raw_fs --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --period 2026-11 --dry-run
python -m src.report.convert_raw_fs --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --template "02_inputs/2026/2026-11_FS.xlsx" --period 2026-11 --out "tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx" --golden "02_inputs/2026/2026-11_FS.xlsx"

# Annotate raw (sau khi user duyệt; có backup + verify)
python tools/annotate_raw_duplicate_columns.py --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --backup-dir "99_archive/inputs"

# Promote + pipeline (sau khi audit PASS + user duyệt)
python -m src.report.convert_raw_fs --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --template "02_inputs/2026/2026-11_FS.xlsx" --period 2026-11 --to-inputs
python run.py --period 2026-11 --format exco
python -m src.report.audit_workbook_integrity --period 2026-11
```

---

## 2. Bối cảnh & bằng chứng hiện tại (2026-12-26, read-only)

### 2.1 Vấn đề với key cũ

Key cũ `Type|Date|Num|Memo` không phân biệt được nhiều dòng cùng `BaseKey`. Với invoice `80305`:

- Raw Sales có **2 dòng** cùng `BaseKey = Invoice|06/11/2026|80305|Cashew, W240 R/S 25 lbs`:
  - Sales #1: Qty **400** × $100 = **40,000.00**
  - Sales #2: Qty **79** × $96.25 = **7,603.75**
- Raw GP có **2 dòng COGS** cùng `BaseKey`:
  - GP COGS #1 (raw row 349): Debit **34,045.30**
  - GP COGS #2 (raw row 351): Debit **6,723.94**
  - Tổng COGS = **40,769.24**
- Kiểm tra đơn giá: `34,045.30 / 400 = 85.11325`; `6,723.94 / 79 = 85.11316` → cùng đơn giá, xác nhận thứ tự ghép occurrence #1↔#1, #2↔#2 là đúng bản chất.
- Bản đang promote trong `02_inputs/2026/2026-11_FS.xlsx` dùng phân bổ theo Amount nên 2 dòng Sales đang là cost **34,257.17 / 6,512.07**, GP **5,742.83 / 1,091.68** → **không đúng bản chất** (lệch 211.87 mỗi dòng so với COGS thực tế).

### 2.2 Thống kê duplicate trên raw 2026-11 (`01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`)

| Hạng mục | Số dòng | Số base key / unique | Nhóm trùng |
| :--- | ---: | ---: | :--- |
| Sales by cust detail rows | 252 | 251 base key | **1 nhóm**: 80305 (2 dòng) |
| GP detail rows | 406 | 388 key `BaseKey+Account` | 12 nhóm trùng `BaseKey+Account` (30 dòng) |
| GP COGS lines | 126 | 125 base key | **1 nhóm**: 80305 (2 dòng) |
| GP duplicate non-COGS | — | — | 11 nhóm khác: 2 dòng `Sales` của 80305 + các nhóm `Payment|...|Discounts Allowed` (2–6 dòng/ngày) + 1 nhóm `Check|04/11/2026|ACH|...` |
| Tổng Amount Sales | — | **2,614,644.12** | — |
| Tổng COGS GP (`Debit − Credit`) | — | **2,290,268.10** | — |
| Gross profit | — | **324,376.02** | — |

> Lưu ý: GP có nhiều nhóm trùng `BaseKey+Account` ngoài COGS (Payment/Discounts Allowed, Sales). Vì vậy GP key **bắt buộc** có `Account` + `#Occurrence` để unique cho toàn bộ 406 rows, không chỉ riêng COGS.

### 2.3 Cấu trúc cột hiện tại (quan trọng khi thêm cột)

| Workbook / sheet | Kích thước hiện tại | Cột hiện có | Cột trống/scratch cần lưu ý |
| :--- | :--- | :--- | :--- |
| Raw GP | 476 rows × 25 cols (header row 1) | B Name, E Type, G Date, I Num, K Memo, M Account, O Clr, Q Split, S Debit, U Credit, W Balance, **Y helper** `=G&I&K` (126 dòng COGS) | Cột A gần như trống (chỉ TOTAL row); Z, AA trở đi trống |
| Raw Sales by cust | 320 rows × 30 cols | B customer group header, E Type, G Date, I Num, K Memo, M Name, O Item, Q Qty, S U/M, U Sales Price, W Amount, Y Balance, **A helper** `=G&I&K`, **Z COGS** formula cũ, AA unit cost | AB/AC/AD có scratch (vài dòng note `CAN/TW/DOF/sale/Com`); AE/AF trở đi trống |
| `02_inputs/2026/2026-11_FS.xlsx` GP | 407 rows × 12 cols | A..K detail, **L Key** (hiện là formula `=B&"|"&C&"|"&D&"|"&E`) | M/N trở đi trống |
| `02_inputs/2026/2026-11_FS.xlsx` Sales by cust | 253 rows × 17 cols | A..N (N Gross profit formula `=K-M`), O trống, P header `' '`, **Q key** (formula cũ) | R/S trở đi trống |

### 2.4 Trạng thái code/dữ liệu hiện tại (minh bạch)

- **Draft code (chưa commit):** `src/report/convert_raw_fs.py` + `src/report/tests/test_convert_raw_fs.py` đang có thay đổi nháp theo hướng Option A:
  - `_extract_gp` / `_extract_sales`: tính `base_key`, `occ`, `key` dạng `BaseKey|Account|#Occurrence`.
  - `_resolve_cogs` thay `_allocate_cogs` (ghép 1:1 theo occurrence; mismatch raise).
  - `_write_gp_sheet` / `_write_sales_sheet`: ghi key static vào cột L/Q (chưa thêm 2 cột kiểm tra).
  - `validate_output`: đã thêm `gp.keys_unique`, `sales.keys_unique`, sửa `sales.cogs_by_key` theo unique key.
  - Tests đã sửa một phần cho occurrence (chưa có test cho 2 cột kiểm tra/raw annotation).
  - **Chưa có thay đổi nào cho yêu cầu 2 cột ở raw và output.**
- **Dữ liệu protected:** `02_inputs/2026/2026-11_FS.xlsx`, `03_audit_check/2026-11/**`, `04_reports/2026-11/**` vẫn là bản đã promote trước đó (phân bổ COGS; sha256 input `fdcf02dbebd2b2790959e43bc0fff85d13ce965d0d0efb151e4bba7cbb6230c7`, 533,570 bytes).
- **Raw hiện tại:** `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` sha256 `9690302b0df74f47fe089b1450f8a3b326fe77a38a8fce491e96a775eef1cf12`, 239,044 bytes; chưa có 2 cột kiểm tra. File đang **untracked** (`??` trong git status).
- **File ngoài phạm vi:** `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` đã bị Excel của user sửa (755,805 bytes, có lock `~$Copy...`); không đụng tới.
- Working tree còn các thay đổi dữ liệu/artifacts từ lần promote trước (không commit theo guardrail) và các file archive/report cũ.

### 2.5 Nguồn đã đọc để lập plan

- `src/report/convert_raw_fs.py` (bản working tree + diff so với `842a470`).
- `src/report/tests/test_convert_raw_fs.py` (bản working tree).
- `RAW_FS_VBA_TO_PYTHON_MASTER_PLAN.md`, `RAW_FS_CONVERSION_HANDOFF_2026-12-25.md`, `DOAU_VBA_VS_PYTHON_DIFF_REPORT_2026-12-26.md`.
- `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (openpyxl read-only: sheets GP, Sales by cust).
- `02_inputs/2026/2026-11_FS.xlsx` (openpyxl read-only: sheets GP, Sales by cust).
- `src/report/build_viz_workbook.py` (đọc Sales by cust theo header name), `src/report/audit_workbook_integrity.py` (check header A/K/M), `src/report/prepare_monthly_input.py` (vị trí cột A/K/M).

---

## 3. Giải pháp Option A (user đã chọn)

### 3.1 Công thức key

```text
BaseKey     = Type | Date(dd/mm/yyyy) | Num | Memo(trim)
GP Key      = BaseKey | Account | #Occurrence
Sales Key   = BaseKey | Cost of Goods Sold | #Occurrence
```

- `Occurrence` = số thứ tự xuất hiện của dòng trong cùng nhóm, theo đúng thứ tự dòng gốc của báo cáo QuickBooks (bắt đầu từ 1):
  - GP: đếm theo `(BaseKey, Account)` (account được chuẩn hóa: nếu là COGS thì label `Cost of Goods Sold`, ngược lại giữ account gốc/`No Account`).
  - Sales by cust: đếm theo `BaseKey`.
- Ghi key dạng **static value** vào cột Key của GP và Sales by cust trong output (không dùng formula).
- `BaseKey` dùng cho matching Sales ↔ GP COGS; `Key` unique dùng cho gate và kiểm tra từng dòng.

### 3.2 Ví dụ invoice 80305

| Bảng | Base Key | Unique Key | Giá trị |
| :--- | :--- | :--- | ---: |
| GP COGS #1 | `Invoice|06/11/2026|80305|Cashew, W240 R/S 25 lbs` | `Invoice|06/11/2026|80305|Cashew, W240 R/S 25 lbs|Cost of Goods Sold|#1` | Debit **34,045.30** |
| GP COGS #2 | 〃 | `...|Cost of Goods Sold|#2` | Debit **6,723.94** |
| Sales #1 (Qty 400) | 〃 | `...|Cost of Goods Sold|#1` | Amount **40,000.00**, Cost **34,045.30**, GP **5,954.70** |
| Sales #2 (Qty 79) | 〃 | `...|Cost of Goods Sold|#2` | Amount **7,603.75**, Cost **6,723.94**, GP **879.81** |

- Tổng COGS invoice = **40,769.24** (không đổi); tổng GP invoice = **6,834.51** (đúng bằng Balance cuối trên GP).
- Các dòng GP khác cùng `BaseKey` (Sales, Pallets, Lab Fees) có key riêng theo `Account` + occurrence, vẫn unique toàn bộ 406 rows.

### 3.3 Quy tắc xử lý khi số dòng Sales (S) và GP COGS (G) không khớp

Cho mỗi `BaseKey` (chỉ xét các dòng GP có `Account = Cost of Goods Sold`):

| Trường hợp | Xử lý | Ghi chú |
| :--- | :--- | :--- |
| G = 0 | Sales rows nhận `Total cost = 0` | Hợp lệ: storage fee, pallet, lab fee, custom processing… |
| S = G | Ghép 1:1 theo `#Occurrence`; verify `Sales.key == GP.key` từng cặp | Trường hợp chuẩn (80305: 2↔2) |
| S = 1, G > 1 | Cộng tổng các dòng GP COGS vào dòng Sales duy nhất | Không chia; ghi nhận `match_type = one_sales_multi_cogs` |
| S > 1, G ≠ S (ví dụ 2 Sales ↔ 1 COGS) | **Raise `MissingDataError`** (không đoán/không phân bổ) | Xử lý tay; ghi rõ base key counts trong message |
| S = 0, G > 0 (có amount ≠ 0) | **Raise `MissingDataError`** qua gate `unmatched_cogs_keys` | COGS không có Sales tương ứng |
| S = G = 0 | Không có gì để ghép | — |
| G > 0 nhưng net COGS = 0 (Debit = Credit) | Vẫn ghép theo occurrence; cost = 0 | Vẫn tính là có GP COGS line để so khớp S = G |

### 3.4 Quy tắc làm tròn & kiểu dữ liệu

- Tiền dùng `Decimal`; chỉ quantize `0.01` (`ROUND_HALF_UP`) khi ghi cost/GP per row.
- Tổng Amount/COGS/GP tính bằng `Decimal`, so sánh tolerance `MONEY_TOL = 0.01`.
- `Occurrence` là số nguyên (int) >= 1; không trim mất nội dung memo gốc (đã trim khi build base key theo logic hiện tại).

---

## 4. Yêu cầu mới — cột `Occurrence` kiểm tra duplicate ở raw và 2026-11 FS (user chốt phương án B)

### 4.1 Mục tiêu của cột `Occurrence`

Cho phép user (và gate tự động) kiểm tra trực tiếp trong cả workbook gốc và workbook chuẩn:

- Thấy ngay dòng nào là bản trùng thứ 1, 2, 3… (`Occurrence`) trong sheet GP và Sales by cust.
- Đối chiếu GP ↔ Sales theo `BaseKey` (Type/Date/Num/Memo có sẵn) + `Occurrence` (và Account/Key unique ở output FS).
- Verify cột `Occurrence` trong raw khớp với `Occurrence` converter sinh ra và khớp với `#Occurrence` trong Key unique.

### 4.2 Bố trí cột (đã chốt — phương án B)

Giữ nguyên toàn bộ cột hiện có (không shift cột A/K/M của Sales, không shift A..L của GP output, không đụng helper cũ A/Y/Z/AA/AB/AC/AD của raw) → mỗi sheet thêm đúng **1 cột `Occurrence`** ở cuối vùng dữ liệu (tổng 2 cột/file):

| Workbook | Sheet | Cột thêm | Tên cột (header) | Giá trị |
| :--- | :--- | :--- | :--- | :--- |
| Raw `FS DOAU Nov 26 Adjusted.xlsx` | `GP` | **Z** (26) | `Occurrence` | 406 detail rows; blank ở group header/Total/TOTAL |
| Raw `FS DOAU Nov 26 Adjusted.xlsx` | `Sales by cust` | **AE** (31) | `Occurrence` | 252 detail rows; blank ở group header/Total/TOTAL |
| `02_inputs/2026/2026-11_FS.xlsx` | `GP` | **M** (13) | `Occurrence` | 406 rows; header bold ở row 1 |
| `02_inputs/2026/2026-11_FS.xlsx` | `Sales by cust` | **R** (18) | `Occurrence` | 252 rows; header bold ở row 1 |

Ghi chú vị trí:
- Raw GP dùng hết cột Y (helper cũ); cột Z (26) trống.
- Raw Sales dùng hết cột AD (30) do có scratch AB/AC/AD; cột AE (31) trống.
- Output GP hiện dùng A..L (12 cột; L = Key); M (13) trống.
- Output Sales hiện dùng A..Q (17 cột; Q = key; P header `' '`); R (18) trống.
- Không thêm cột `Base Key` (phương án B); BaseKey lấy từ Type/Date/Num/Memo hoặc từ Key unique.

### 4.3 Cách điền & bảo toàn raw

- **Raw annotation script** `tools/annotate_raw_duplicate_columns.py` (mới):
  1. Kiểm tra raw không bị lock (`~$...` tương ứng) và file tồn tại; tính sha256 raw trước.
  2. Copy backup ra `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_<YYYYMMDDTHHMMSS>.xlsx` (hoặc thư mục backup user chốt) trước khi sửa.
  3. Đọc raw detail rows bằng cùng logic parse của converter (tái sử dụng `_extract_gp` / `_extract_sales` hoặc helper dùng chung) để tính `Occurrence` nhất quán 100%.
  4. Ghi cột `Occurrence` vào raw (GP Z, Sales AE) **giữ nguyên formulas/cached values/styles của toàn bộ vùng gốc**:
     - **Ưu tiên:** dùng Excel COM (`DispatchEx`) mở raw, ghi giá trị cột `Occurrence`, save, quit; hoặc
     - Phương án dự phòng: openpyxl ghi cột rồi **bắt buộc Excel COM `CalculateFullRebuild` + Save** để phục hồi cached values cho mọi formula (vì `analyze_raw` đọc raw bằng `data_only=True` cho PL/BS/Sales; nếu mất cache sẽ làm converter fail/sai số).
  5. Verify sau khi ghi: so sánh backup vs raw cell-by-cell trên tất cả sheet/cột gốc (formula + cached value), chỉ khác ở cột `Occurrence` mới; check raw mở được, không có `#REF!/#VALUE!` mới; check `Occurrence` đủ 406 GP rows, 252 Sales rows, occurrence liên tục 1..N trong từng nhóm.
  6. Ghi log/report annotate (counts, hash trước/sau, backup path) — không chứa raw transaction text.
- **Output `2026-11_FS.xlsx`:** do `convert_raw_fs.py` build từ template + raw; `_write_gp_sheet` / `_write_sales_sheet` ghi thêm cột `Occurrence` (static) ở GP M / Sales R. `--to-inputs` backup bản cũ tự động.
- **Gate đối chiếu raw ↔ output:** converter đọc cột `Occurrence` trong raw (bắt buộc) và so từng detail row với output; nếu raw thiếu cột hoặc lệch → `MissingDataError`/gate FAIL (không promote). Với các tháng sau: raw cần chạy annotate trước, hoặc converter báo lỗi rõ hướng dẫn.

### 4.4 Những gì user có thể check sau khi làm

- Trong raw và FS: filter `Occurrence > 1` hoặc sort theo Type/Date/Num/Memo + `Occurrence` để thấy đúng các nhóm trùng (80305 có `#1`, `#2`; Payment Discounts Allowed có `#1..#6`…).
- Invoice 80305: đối chiếu Type/Date/Num/Memo + `Occurrence` giữa GP (Account=Cost of Goods Sold) và Sales by cust → đúng cặp 34,045.30 ↔ Qty 400 và 6,723.94 ↔ Qty 79.
- Cột `Key` output FS chứa đúng `BaseKey|Cost of Goods Sold|#Occurrence` (Sales) và `BaseKey|Account|#Occurrence` (GP).
- Report conversion có metrics duplicate groups + gate counts; có thể xuất bảng tổng hợp duplicate (count/total) không chứa raw text.

---

## 5. Thay đổi code dự kiến (chi tiết)

### 5.1 `src/report/convert_raw_fs.py`

1. **`_extract_gp(raw_ws)`**
   - Giữ `base_key`; tính `occ` theo `(base_key, normalized account label)`; `key = f"{base_key}|{account_label}|#{occ}"`.
   - Trả thêm `cogs_by_base_key: dict[base_key, list[(key, amount)]]` (đã có trong draft) và `cogs_by_key`.
   - Đọc cột `Occurrence` trong raw (bắt buộc với `require_occurrence=True`) và đối chiếu với `occ` tính theo thứ tự dòng.
   - Xử lý account rỗng/khác: label `No Account` như draft; COGS normalize casefold/trim == `cost of goods sold`.
2. **`_extract_sales(raw_ws)`**
   - Giữ `base_key`; đếm `occ` theo `base_key`; `key = f"{base_key}|Cost of Goods Sold|#{occ}"`.
   - Đọc cột `Occurrence` trong raw (bắt buộc với `require_occurrence=True`) và đối chiếu với `occ` tính theo thứ tự dòng.
3. **`_resolve_cogs(sales_rows, gp_cogs_by_base_key)`**
   - Giữ logic draft: G=0 → cost 0; S=G → zip 1:1 + assert key khớp; S=1,G>1 → cộng tổng; còn lại raise `MissingDataError`.
   - Trả `duplicate_keys` (aggregate match_type, rows, cogs_lines, cogs_total — **không persist invoice/memo text** theo guardrail cũ), `sales_amount_total`, `sales_cogs_total`, `unmatched_cogs_keys`.
   - Có thể thêm `duplicate_summary` chi tiết theo `#occurrence` counts (aggregate only).
4. **`_write_gp_sheet(wb, rows)`**
   - Header 13 cột: A..L giữ nguyên (L = `Key`), thêm **M = `Occurrence`**.
   - Ghi `Key` static `row["key"]`; M int `row["occ"]`.
   - Độ rộng cột M (12); không đổi style các cột cũ.
5. **`_write_sales_sheet(wb, rows)`**
   - Header 18 cột: A..Q giữ nguyên (Q = `key`), thêm **R = `Occurrence`**.
   - Ghi Q static `row["key"]`; R int `row["occ"]`; N vẫn là formula `=K{r}-M{r}` (đã recalc bằng COM).
6. **`analyze_raw`**
   - Sau khi extract GP/Sales: verify raw annotation column bắt buộc: cột `Occurrence` ở raw (GP Z, Sales AE) phải khớp computed values theo đúng thứ tự detail rows; nếu thiếu/lệch → raise `MissingDataError` với `fix_hint` chạy annotate script.
   - Có thể lưu `gp["annotation_checks"]`, `sales["annotation_checks"]` vào stats để report.
7. **`validate_output`**
   - Cập nhật đọc GP rows 13 cols, Sales rows 18 cols.
   - Giữ gates tổng: `gp.row_count`, `gp.no_total_rows`, `gp.cogs_line_count`, `gp.cogs_total`, `sales.row_count`, `sales.amount_total`, `sales.cogs_total`, `sales.gross_profit_total`, `sales.keys_present`.
   - Thêm/giữ gates key:
     - `gp.keys_unique`: `all(gp_keys) and len(set)==len`.
     - `sales.keys_unique`: tương tự.
     - `sales.cogs_by_key`: so từng unique key Sales cost vs GP COGS `Debit−Credit`.
   - Thêm gates cột kiểm tra:
     - `gp.occurrence_column`: header M đúng `Occurrence`; mọi row có `Occurrence` khớp stats/raw; `Key` khớp stats key; `Occurrence` liên tục 1..N trong từng nhóm `(BaseKey, Account)`; `Key` == `BaseKey|Account|#Occurrence`.
     - `sales.occurrence_column`: header R đúng `Occurrence`; mọi row có `Occurrence` khớp stats/raw; `key` khớp stats key; `Occurrence` liên tục 1..N trong từng `BaseKey`; `key` == `BaseKey|Cost of Goods Sold|#Occurrence`.
   - `formulas.cached_values` spot-check giữ nguyên (Sales N, GP L/M/N static không cần cache; thêm check M/N không rỗng).
8. **`_write_report` / metrics**
   - `duplicate_keys` summary thêm `total_cogs_lines`, `match_types` (đã có draft); thêm verification columns present/count.
   - Không đưa raw invoice/memo/customer text vào report/log.
9. **CLI/README (nếu cần)**
   - Ghi rõ quy trình annotate raw trước khi convert; giữ `--skip-recalc` reject, `--dry-run` validate raw.

### 5.2 Script mới `tools/annotate_raw_duplicate_columns.py`

- CLI dự kiến: `--raw <path> --backup-dir 99_archive/inputs [--dry-run] [--force]`.
- Chức năng: backup raw (timestamp + sha256), tính `Occurrence` bằng logic dùng chung với converter, ghi cột `Occurrence` vào `GP` (Z) và `Sales by cust` (AE) chỉ cho detail rows, verify cell-level so với backup, in JSON summary (counts/hash/backup path).
- Không xóa/ghi đè bản backup cũ; không sửa `Copy of FS...`.
- Có thể tách hàm parse dùng chung trong `convert_raw_fs.py` hoặc import trực tiếp module để tránh lặp logic.

### 5.3 Tests (`src/report/tests/test_convert_raw_fs.py` + test cho annotate script)

- `test_extract_gp_keeps_payment_rows_and_computes_cogs`: giữ; kiểm key mới dạng `...|Account|#1`.
- `test_extract_sales_and_allocate_duplicate_key` → đổi thành test occurrence 1:1:
  - 2 Sales rows trùng base + 2 GP COGS → cost lần lượt `83.34`, `20.84` (không phải chia); `match_type = occurrence_1to1`; keys unique.
- `test_resolve_cogs_raises_when_duplicate_counts_mismatch`: giữ; thêm case S=1,G>1 cộng tổng; G=0 cost 0; S>1,G=1 raise; unmatched COGS raise.
- `test_write_gp_and_sales_sheets_structure`: cập nhật header GP 13 cột / Sales 18 cột (A..R; Q key, R Occurrence); assert M (GP), R (Sales) `Occurrence` được ghi đúng; Q key static; N formula `=K-M`; giữ trailing total row khi template có.
- Thêm test raw annotation: tạo workbook synthetic GP/Sales có detail + group header + Total + formula; chạy annotate (mock COM/recalc nếu cần); assert cột Z/AA, AE/AF đúng; blank ở row header/Total; backup được tạo; không đổi cell gốc.
- Thêm test `validate_output` (hoặc helper gate): phát hiện thiếu cột kiểm tra / sai Occurrence / key không unique / Sales cost ≠ GP COGS.
- Test edge: memo rỗng, Num rỗng (Payment), account rỗng, duplicate 3+ dòng (Payment Discounts Allowed 6 dòng), negative COGS, 1 Sales ↔ nhiều COGS.
- Test cho `BaseKey` invoice 80305-like: 2 Sales rows ↔ 2 GP COGS ra đúng cặp cost (dùng số synthetic hoặc số thật nếu fixture không nhạy cảm; ưu tiên synthetic).

### 5.4 Docs/report cập nhật sau thực thi

- `logs/2026-11_FS.conversion_report.md/.json` (converter tự ghi) — metrics + gates mới.
- Cập nhật `RAW_FS_CONVERSION_HANDOFF_2026-12-25.md` hoặc tạo section mới/handoff `2026-12-26` ghi rõ:
  - raw đã annotate cột `Occurrence` (hash cũ/mới, backup path);
  - input `02_inputs` hash mới + backup;
  - diff per-row 80305 (cost cũ → mới, GP cũ → mới);
  - kết quả tests/audit/pipeline/visual gate;
  - rollback steps (raw backup + input backup + archive 03/04).
- Có thể cập nhật `DOAU_VBA_VS_PYTHON_DIFF_REPORT_2026-12-26.md` hoặc tạo `UNIQUE_KEY_DIFF_REPORT_2026-12-26.md` (tránh sửa lịch sử report cũ nếu không cần; ưu tiên tạo report mới/append có ngày).

---

## 6. Kế hoạch thực thi theo phase (khi user xác nhận)

| Phase | # | Việc | Output | Gate |
| :---: | :---: | :--- | :--- | :--- |
| **P0** | 0 | Chốt 4 câu hỏi mục 9; ghi quyết định vào plan; giữ draft code (hoặc revert nếu user chọn) | Plan status = APPROVED | User xác nhận |
| **P1 — Code + test** | 1 | Hoàn thiện `_extract_gp/_extract_sales/_resolve_cogs`; thêm 2 cột output; gates mới; test | Code + tests | `pytest ...test_convert_raw_fs.py -q` xanh; ruff pass |
| | 2 | Viết `tools/annotate_raw_duplicate_columns.py` + test synthetic; review code | Script + test | Test annotate xanh; không đụng raw thật ở bước này |
| **P2 — Annotate raw + staged convert** | 3 | Backup raw → chạy annotate raw 2026-11 → verify cell-level vs backup (formula + cached); kiểm tra raw không lock, có 2 cột đúng | Raw annotated + backup + report | 406 GP / 252 Sales rows có Base Key + Occ; cell gốc 0 diff; hash ghi nhận |
| | 4 | `convert_raw_fs --dry-run` trên raw annotated → metrics | JSON dry-run | gp_rows 406, cogs 126/2,290,268.10, sales 252/2,614,644.12, duplicate summary đúng |
| | 5 | Staged convert `--out tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx --golden 02_inputs/2026/2026-11_FS.xlsx` | Staged workbook + conversion report trong `tmp/` | Tất cả gates PASS; output có 14/19 cột; key unique; cost 80305 đúng 34,045.30/6,723.94; tổng không đổi |
| | 6 | Diff staged vs input cũ: xác nhận chỉ khác dự kiến (2 dòng Sales 80305 cost/GP; Key static; 4 cột mới ở 2 sheet; cột M/N/R/S; các cột khác 0 diff ngoài intentional) | Diff report | Không có diff ngoài dự kiến |
| | 7 | Pipeline smoke staging (build_viz → COM recalc → extract JSON tạm) | Viz + JSON tạm | 6 reconcile PASS; `12M_Check` PASS; top customers/items totals & counts không đổi; closing cash/BS checks không đổi |
| **P3 — Audit** | 8 | Independent fresh-context audit (subagent read-only: diff vs base commit, plan/contract, test output, conversion report; không truyền narrative) | Audit report | **APPROVED**; fix finding blocking nếu có rồi delta audit |
| **P4 — Promote + Exco** | 9 | Archive `03_audit_check/2026-11` + `04_reports/2026-11` hiện tại vào `99_archive/...`; promote input `--to-inputs` (tự backup input cũ vào `99_archive/inputs/`) | Input mới + backup + archive | Hash staged == official; backup tồn tại; 2 cột có trong official |
| | 10 | `python run.py --period 2026-11 --format exco`; `python -m src.report.audit_workbook_integrity --period 2026-11` | 03_audit_check + 04_reports mới | Pipeline exit 0; preflight 0 ERROR; visual gate PASS; PPTX structure PASS; sheet audit 0 ERROR; nếu FAIL → rollback toàn bộ từ archive |
| **P5 — Chốt** | 11 | Cập nhật handoff/report, dọn tmp scripts tạm, commit explicit code/test/docs paths trên `feature/raw-fs-converter` (không commit dữ liệu tài chính) | Docs + commit | `git status` rõ ràng; handoff đủ evidence + rollback |

### 6.1 Kết quả số liệu dự kiến sau thay đổi

| Chỉ tiêu | Trước (bản đang promote) | Sau (Option A) | Chênh |
| :--- | ---: | ---: | ---: |
| Sales Amount total | 2,614,644.12 | 2,614,644.12 | 0 |
| Sales Total cost | 2,290,268.10 | 2,290,268.10 | 0 |
| Sales Gross profit | 324,376.02 | 324,376.02 | 0 |
| GP detail rows / COGS lines | 406 / 126 | 406 / 126 | 0 |
| GP key unique | 406? (hiện formula base key trùng) | **388 unique** cho 406 rows (12 nhóm trùng) | + unique |
| Sales key unique | 252 rows / 251 key (hiện trùng) | **252 unique** | +1 |
| 80305 Sales #1 cost / GP | 34,257.17 / 5,742.83 | **34,045.30 / 5,954.70** | +211.87 cost |
| 80305 Sales #2 cost / GP | 6,512.07 / 1,091.68 | **6,723.94 / 879.81** | -211.87 cost |
| 80305 tổng COGS / GP | 40,769.24 / 6,834.51 | 40,769.24 / 6,834.51 | 0 |
| Top customers/items (Exco) | 2,022,233.97 totals; top 1 cost 880,000 / GM 1.72% | Kỳ vọng **không đổi** (2 dòng 80305 cùng customer + item, tổng cost/amount không đổi, cost>0 cả trước/sau) | 0 (verify lại ở smoke) |
| Cột mới | không có | GP output M; Sales output R; raw GP Z; raw Sales AE (cột `Occurrence`) | +1 cột/sheet; tổng 2 cột/file |

---

## 7. Verification gates & evidence

### 7.1 Gates tự động (converter)

- **Structure:** đủ 15 sheets đúng tên; raw-derived sheets (PL/BS/INV/Inventory adjust/YTD) unchanged; template history sheets unchanged; GP 406 rows; Sales 252 rows.
- **Key:** `gp.keys_unique` (406 rows / 388 unique), `sales.keys_unique` (252 unique), `sales.cogs_by_key` (từng unique key khớp GP Debit−Credit), `gp.unique_key_matches_base_occ`, `sales.unique_key_matches_base_occ`.
- **Verification columns:** đủ cột/header; `Occurrence` liên tục từ 1; khớp raw; blank ở group header/Total rows; output == raw.
- **Totals:** Amount 2,614,644.12; COGS 2,290,268.10; GP 324,376.02; GP COGS lines 126; Summary/DOAU/CF/AR/AP/004-DOAU gates giữ nguyên như hiện tại.
- **Formulas:** zero formula errors; cached values đầy đủ (Sales N, các formula cũ; GP/Sales key+BaseKey+Occ static không phải formula).
- **Raw integrity (script annotate):** cell-level compare backup vs raw: toàn bộ cell cũ (formula + cached) 0 diff; chỉ 2 cột mới khác; raw không lock/lỗi mở; hash ghi log.

### 7.2 Evidence cần lưu trong handoff/báo cáo

- Command + output thực tế:
  - `pytest ...test_convert_raw_fs.py -q` (số pass).
  - `pytest src/report/tests -q` (số pass toàn bộ).
  - `ruff check ...` (All checks passed).
  - `python -m src.report.convert_raw_fs ... --dry-run` (metrics JSON).
  - Staged convert `... --out tmp/... --golden ...` (số gates PASS, recalc time, report path).
  - Smoke staging (reconcile checks, top totals).
  - Independent audit verdict + findings/status.
  - Promote backup path + hash; `run.py` exit code; preflight/visual/PPTX/sheet audit outputs.
- File paths + line/sheet/cell evidence cho từng PASS; không chỉ nói "looks fine".
- Không đưa raw transaction/PII vào chat/log/commit; chỉ tổng hợp số liệu cần thiết.

---

## 8. Rủi ro & Rollback

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Ghi raw bằng openpyxl làm mất cached values của formulas (PL/BS/Sales W/Y/Z, GP totals…) → converter đọc `data_only=True` bị None/sai | Cao | Ưu tiên Excel COM mở raw ghi trực tiếp; nếu dùng openpyxl phải COM recalc + Save; verify cell-level backup vs raw (formula + cached) trước khi convert |
| Raw đang mở/lock bởi Excel user (`~$Copy...` hiện có; raw có thể bị lock) | Trung bình | Kiểm tra lock trước; nếu raw bị mở thì dừng, báo user đóng; không kill Excel user; DispatchEx instance riêng; timeout + PID cleanup |
| Thêm cột làm shift/ảnh hưởng downstream (`build_viz_workbook`, `extract_from_viz`, `audit_workbook_integrity`, `prepare_monthly_input`) | Trung bình | Thêm vào cuối (GP M, Sales R; raw GP Z, raw Sales AE); giữ A/K/M/Q/L cũ; build_viz đọc theo header name; chạy smoke + full pipeline + audit; kiểm tra `Raw_Sales_Cust_Full` staging cột mới an toàn |
| Ghép occurrence sai (order GP vs Sales khác nhau) | Cao | Dùng đúng thứ tự dòng gốc; verify key equality từng cặp; sanity unit cost 80305; nếu counts mismatch raise; independent audit; user check cột Occ trong raw/FS |
| Số tổng thay đổi ngoài dự kiến (do cost/GP 80305 đổi per-row nhưng tổng customer/item không đổi) | Trung bình | Gate tổng cố định; diff staged vs input cũ; smoke top customers/items; nếu lệch ngoài dự kiến → không promote |
| Raw annotation làm thay đổi hash provenance/handoff cũ | Thấp | Ghi rõ hash cũ/mới + backup; cập nhật handoff; không sửa báo cáo lịch sử trái phép, tạo report mới/append ngày |
| Vi phạm protected dirs | Cao | Không dùng edit tool trực tiếp cho raw/02_inputs/03/04/99_archive; chỉ script annotate/converter/run.py/backup có gate; user đã yêu cầu rõ việc thêm cột raw |

### 8.1 Rollback (dự kiến)

1. **Raw:** copy ngược từ `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_<ts>.xlsx` về `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`; verify sha256 = `9690302b0df74f47fe089b1450f8a3b326fe77a38a8fce491e96a775eef1cf12`.
2. **Input 02_inputs:** copy ngược từ backup converter tạo trước promote (`99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T011757.xlsx`, sha256 `4c1623d0...8e47d98`, có total row 254 user thêm) về `02_inputs/2026/2026-11_FS.xlsx`; verify sha256.
3. **03/04:** archive bản trước khi promote tại `99_archive/pre_unique_key_2026-11_20261226T010725/{audit_check,reports}`; copy ngược về `03_audit_check/2026-11` và `04_reports/2026-11`; verify preflight/visual report như cũ.
4. **Code:** `git diff` xem thay đổi; revert commit hoặc restore file nếu cần (branch `feature/raw-fs-converter`, không push main).

---

## 9. Câu hỏi cần user xác nhận trước khi thực thi

1. **Bố trí 2 cột kiểm tra duplicate** (user yêu cầu "thêm 2 cột ở file gốc và 2026-11 FS"):
   - **Phương án A (khuyến nghị):** mỗi sheet `GP` và `Sales by cust` (ở cả raw và output FS) thêm 2 cột `Base Key` + `Occurrence` (tổng 4 cột/file; vị trí: raw GP Z/AA, raw Sales AE/AF; output GP M/N, output Sales R/S). Đầy đủ nhất để check nhóm trùng + số thứ tự.
   - **Phương án B:** mỗi file chỉ thêm 2 cột `Occurrence` (1 cột trong GP + 1 cột trong Sales; BaseKey đã có trong Key output / Type-Date-Num-Memo raw). Ít cột hơn nhưng khi check phải tự ghép BaseKey.
   - **Phương án C:** tên/vị trí khác do user chỉ định (ghi rõ tên cột, sheet, vị trí).
2. **"File gốc" để thêm cột** có đúng là `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (raw 9 sheets, file converter đang đọc), **không phải** `Copy of FS DOAU Nov 26 Adjusted.xlsx` (file 15 sheets bị Excel user sửa, đang có lock)? Xác nhận giúp.
3. **Sau khi code/test/staged/audit PASS:** có **promote lại** `02_inputs/2026/2026-11_FS.xlsx` (backup bản hiện tại) và **chạy lại Exco** `python run.py --period 2026-11 --format exco` (+ audit) không? (Nếu không, mình dừng ở staged `tmp/` + báo cáo, không đụng `02_inputs`/`03_audit_check`/`04_reports`.)
4. **Draft sửa nháp hiện có** trong `src/report/convert_raw_fs.py` + `src/report/tests/test_convert_raw_fs.py`: **giữ lại để tiếp tục hoàn thiện** (khuyến nghị — draft đã theo hướng Option A) hay **revert** (`git checkout -- src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py`) rồi làm lại từ đầu?

> Trạng thái hiện tại: **chưa có thay đổi code/dữ liệu nào được thực hiện trong lượt này**; chỉ tạo file plan markdown này. Draft code cũ vẫn nằm nguyên trong working tree chờ quyết định câu 4.

---

## 10. Lịch sử quyết định (điền khi user trả lời)

| Ngày | Quyết định | Người xác nhận | Ghi chú |
| :--- | :--- | :--- | :--- |
| 2026-12-26 | Chọn Option A (`BaseKey|Account|#Occurrence`, ghép 1:1 theo occurrence) | User | Kèm yêu cầu cột kiểm tra duplicate ở raw và 2026-11 FS |
| 2026-12-26 | Chọn **phương án B**: mỗi file chỉ thêm cột `Occurrence` ở GP và Sales (tổng 2 cột/file); không thêm `Base Key` | User | Raw GP Z, raw Sales AE; FS GP M, FS Sales R |
| 2026-12-26 | File gốc = `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (không phải `Copy of FS...`) | User | Xác nhận |
| 2026-12-26 | Đồng ý promote lại `02_inputs/2026/2026-11_FS.xlsx` (backup) + chạy lại Exco end-to-end | User | Promote sau khi test/staged/audit PASS |
| 2026-12-26 | Giữ draft code hiện có để hoàn thiện tiếp | User | Không revert |

---

## 11. Execution Log — 2026-12-26 (DONE)

- **Raw annotation:** `python tools/annotate_raw_duplicate_columns.py --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --backup-dir "99_archive/inputs"` → `ANNOTATED`; backup `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T004754.xlsx` (sha256 `9690302b...eef1cf12`); raw sau annotate sha256 `8b171f0e...3184ab1`; GP cột `Z` 406 detail rows (occ counts 388×1, 12×2, 3×3, 1×4, 1×5, 1×6), Sales cột `AE` 252 rows (251×1, 1×2); verify cell-level backup vs raw (formula + cached) PASS; dry-run lại = `ALREADY_ANNOTATED`.
- **Code:** `src/report/convert_raw_fs.py` (Option A keys, occurrence gates, `_sales_cogs_mismatches`, `_rebase_trailing_formula` + `_capture_trailing_rows`, redacted golden/report, raw annotation functions + lock candidates, `keep_links=False` + clear global/sheet defined names), `src/report/tests/test_convert_raw_fs.py` (35 tests converter), `tools/annotate_raw_duplicate_columns.py` (mới).
- **Template change by user:** khi đóng Excel, `02_inputs/2026/2026-11_FS.xlsx` có thêm total row 254 ở `Sales by cust` (`K254=SUM(K2:K253)`, `M254=SUM(M2:M253)`, `N254=SUM(N2:N253)`); converter giữ lại row này và rebase công thức nếu số dòng detail thay đổi; gate `sales.trailing_totals` verify cached totals.
- **Tests/lint:** `python -m pytest src/report/tests/test_convert_raw_fs.py -q` → **35 passed**; `python -m pytest src/report/tests -q` → **61 passed, 3 warnings (Kaleido)**; `ruff check ...` → All checks passed.
- **Staged conversion:** `--out tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx --golden 02_inputs/...` → **PASS 36/36 gates**, recalc 1.65s; metrics GP 406 / COGS 126 / 2,290,268.10; Sales 252 / Amount 2,614,644.12 / COGS 2,290,268.10 / GP 324,376.02; diff vs input cũ: 13 sheets 0 diff; GP value cols A–K 0 diff; Sales value cols A–N chỉ đổi 4 ô rows 200/201 (80305 cost/GP = 34,045.30/5,954.70 và 6,723.94/879.81); report md/json đã redact (không leak raw text).
- **Independent audit:** R1 (2 reviewer fresh-context read-only) → `NEEDS_REVISION` (blocking M1/H1 cogs gate, M2 trailing formula, M2 target column data_only, M3 rerun final tree, M4 golden raw leak; non-blocking tests + low key/lock text leaks); đã fix toàn bộ + tests. **R2 delta → APPROVED** (R2-L1 exact lock match, R2-L2 backup drift error text redacted đã fix; R2-L3 `_clear_workbook_defined_names` ghi residual trong handoff). Same-model limitation: reviewer cùng model family, không có different model; human sign-off: user đã duyệt plan A/B + "3 có, 4 làm tiếp chạy end to end".
- **Promote:** `python -m src.report.convert_raw_fs --raw ... --template 02_inputs/... --period 2026-11 --to-inputs` → **PASS 36 gates**, recalc 1.97s; output `02_inputs/2026/2026-11_FS.xlsx` (371,621 bytes, sha256 `c967acfe...739055817`); backup input cũ `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T011757.xlsx` (534,354 bytes, sha256 `4c1623d0...8e47d98`); report `logs/2026-11_FS.conversion_report.md/.json` (36 gates PASS, không leak raw text).
- **Pipeline end-to-end:** `python run.py --period 2026-11 --format exco` → **PIPELINE COMPLETED SUCCESSFULLY in 15.08s**; preflight PASS OK=10/WARN=0/ERROR=0; Exco visual review Gate PASS (15 slide, Fail=0, Warn=1 pre-existing slide 10 fill 72.3%); PPTX structure PASS 15 slides; `python -m src.report.audit_workbook_integrity --period 2026-11` → PASS OK=25/WARN=0/ERROR=0; official `03_audit_check/2026-11/extracted_data.json` detailed diff vs archive `99_archive/pre_unique_key_2026-11_20261226T010725/audit_check/extracted_data.json` = 0 (ngoài metadata/float tolerance).
- **Archive trước regenerate:** `99_archive/pre_unique_key_2026-11_20261226T010725/{audit_check,reports,archive_manifest.json}`.
- **Handoff chi tiết:** `RAW_FS_UNIQUE_KEY_HANDOFF_2026-12-26.md`.

### 11.1 Addendum — 2026-12-26 10:15: Occurrence dạng công thức Excel trong raw + phase 2

- User khôi phục raw gốc rồi yêu cầu công thức tạo occurrence phải nằm trong cả raw `FS DOAU...` và `02_inputs/2026/2026-11_FS.xlsx` (không chỉ static value).
- Đã cập nhật converter: `_occurrence_formula(...)` dùng `SUMPRODUCT` (xử lý đúng blank/wildcard); raw annotation ghi formula vào `GP!Z` / `Sales!AE` + Excel COM recalc/cached + verify formula; output ghi formula vào `GP!M` / `Sales!R`; thêm gates `gp.occurrence_formula`, `sales.occurrence_formula` (tổng **38 gates**), cached spot-check M/R.
- Raw re-annotated: sha `fa12c897...bdcd4b` (269,925 bytes); backup trước annotate lần này `...pre_annotation_20261226T101257.xlsx`; backup raw gốc `...pre_annotation_20261226T100838.xlsx` sha `9690302b...`.
- Phase 2 promoted: sha `6b2ebcae...148909f` (395,513 bytes); backup trước promote `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T101350.xlsx` sha `c967acfe...`; converter **PASS 38/38 gates**; `pytest src/report/tests -q` 61 passed; ruff pass.
- End-to-end rerun: `run.py --period 2026-11 --format exco` PASS in 17.29s (preflight OK=10, visual PASS); `audit_workbook_integrity --period 2026-11` OK=25; check workbook `output/OCCURRENCE_CHECK_2026-11.xlsx` vẫn MATCH 406/406 GP, 252/252 Sales, MISMATCH=0.
