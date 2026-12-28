# HANDOFF — Unique occurrence key cho GP / Sales by cust + cột `Occurrence` kiểm tra duplicate (2026-11)

> **Ngày:** 2026-12-26
> **Owner / Agent:** OpenCode agent
> **Status:** DONE — code + raw annotation + tests + R1/R2 independent audit + promote + Exco end-to-end + sheet audit PASS
> **Branch / base:** `feature/raw-fs-converter` (base commit `842a470`; implementation commit `9aaf07c`)
> **Plan:** `RAW_FS_UNIQUE_KEY_PLAN.md` (mục 11 execution log)
> **Người duyệt / human sign-off:** User chốt Option A + phương án B (chỉ cột `Occurrence`), xác nhận file gốc `FS DOAU...` (không phải `Copy...`), đồng ý promote + chạy lại Exco end-to-end, giữ draft code (2026-12-26).
> **Data classification:** Confidential — financial data (không commit dữ liệu tài chính mới).

---

## 1. Mục tiêu & kết quả chính

Thay phân bổ COGS theo Amount cho duplicate key bằng **key unique theo occurrence** (`BaseKey|Account|#Occurrence` / `BaseKey|Cost of Goods Sold|#Occurrence`), ghép Sales ↔ GP COGS 1:1 theo thứ tự dòng gốc; thêm cột `Occurrence` (phương án B: 1 cột ở GP + 1 cột ở Sales by cust = 2 cột/file) vào raw và file chuẩn hóa `02_inputs/2026/2026-11_FS.xlsx`.

Kết quả 2026-11:
- Raw `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` được annotate cột `Occurrence` (GP `Z`, Sales by cust `AE`) có backup + verify cell-level (formula + cached value) PASS.
- Input mới `02_inputs/2026/2026-11_FS.xlsx`: GP **13 cột** (M `Occurrence`), Sales by cust **18 cột** (R `Occurrence`); toàn bộ key unique static (GP 406/406, Sales 252/252).
- Invoice `80305`: Sales #1 (Qty 400, Amount 40,000) cost **34,045.30** / GP **5,954.70**; Sales #2 (Qty 79, Amount 7,603.75) cost **6,723.94** / GP **879.81** (thay phân bổ cũ 34,257.17/6,512.07 và 6,512.07/1,091.68). Tổng COGS invoice vẫn 40,769.24, GP 6,834.51.
- Tổng không đổi: GP detail **406** / COGS lines **126** / COGS **2,290,268.10**; Sales rows **252** / Amount **2,614,644.12** / Total cost **2,290,268.10** / Gross profit **324,376.02**; Summary/DOAU/CF/AR/AP/PL/BS/INV/004-DOAU/DOAU 2025/004-DOAU-2025 giữ nguyên.
- Giữ lại total row 254 mà user thêm trong template `Sales by cust` (`K254=SUM(K2:K253)`, `M254=SUM(M2:M253)`, `N254=SUM(N2:N253)`), có gate `sales.trailing_totals` và rebase công thức nếu detail count thay đổi.

---

## 2. Files changed / tạo mới

### 2.1 Code / tests / docs (commit trên branch, không gồm dữ liệu tài chính)

| File | Hành động | Nội dung |
| :--- | :---: | :--- |
| `src/report/convert_raw_fs.py` | Sửa | Occurrence key (GP + Sales), `_resolve_cogs` thay `_allocate_cogs`; cột `Occurrence` output GP M / Sales R; gates occurrence/keys/cogs/trailing totals; `_sales_cogs_mismatches`; `_rebase_trailing_formula` + `_capture_trailing_rows`; `compare_with_golden`/`_write_report` redacted; hàm annotate raw (`_build_raw_occurrence_plan`, `_annotate_with_excel`, `_compare_raw_backup`, `annotate_raw_occurrence_columns`, `_raw_lock_candidates`); `build_workbook` dùng `keep_links=False` + `_clear_workbook_defined_names` |
| `src/report/tests/test_convert_raw_fs.py` | Sửa | 35 tests converter: occurrence 1:1, mismatch raise, 1 Sales ↔ nhiều COGS, gate helpers, trailing total rebase/gate, redaction, annotate force/backup drift/cached diff, lock candidates, formula-column target |
| `tools/annotate_raw_duplicate_columns.py` | Mới | CLI annotate raw (backup + Excel COM + verify cell-level; `--dry-run`, `--force`, `--timeout`) |
| `RAW_FS_UNIQUE_KEY_PLAN.md` | Mới | Plan chi tiết + quyết định + execution log mục 11 |
| `RAW_FS_UNIQUE_KEY_HANDOFF_2026-12-26.md` | Mới | Handoff này |

### 2.2 Dữ liệu / artifacts đã thay đổi trên đĩa (không commit)

| Đường dẫn | Trạng thái | Ghi chú |
| :--- | :--- | :--- |
| `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` | Annotated | Backup `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T004754.xlsx`; sha256 trước `9690302b...eef1cf12`, sau `8b171f0e...3184ab1`; thêm cột `Occurrence` GP Z / Sales AE |
| `02_inputs/2026/2026-11_FS.xlsx` | Promoted | 371,621 bytes, sha256 `c967acfe6250cf7d0b8f62d037ebb6ff5e4091f43bfe9f8e8c791fd739055817`; backup trước promote `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T011757.xlsx` (534,354 bytes, sha256 `4c1623d0...8e47d98`, có total row 254 user thêm) |
| `03_audit_check/2026-11/**` | Regenerated | `DOAU_Viz`, `extracted_data.json`, `preflight_check_2026-11.md`, `sheet_audit_2026-11.md`; archive trước regenerate: `99_archive/pre_unique_key_2026-11_20261226T010725/audit_check` |
| `04_reports/2026-11/**` | Regenerated | Exco HTML/PPTX, chart_assets, rendered_pages, visual review; archive trước regenerate: `99_archive/pre_unique_key_2026-11_20261226T010725/reports` |
| `logs/2026-11_FS.conversion_report.md/.json`, `logs/2026-11_pipeline.log`, `logs/2026-11_audit.log` | Updated | Report conversion 36 gates PASS, đã redact raw text |
| `99_archive/pre_unique_key_2026-11_20261226T010725/` | New | Archive 03/04 trước regenerate + `archive_manifest.json` |
| `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T004754.xlsx` | New | Backup raw trước annotate |
| `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T011757.xlsx` | New | Backup input trước promote |
| `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` | Không do task này | User/Excel sửa ngoài phạm vi (file copy cũ, không đụng bởi converter) |

### 2.3 Raw annotation summary (từ `tools/annotate_raw_duplicate_columns.py`)

- Status `ANNOTATED`; backup path `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T004754.xlsx`; recalc 3.22s.
- GP: cột `Occurrence` = `Z` (26); 406 detail rows; occurrence counts `1:388, 2:12, 3:3, 4:1, 5:1, 6:1`; duplicate rows (occ>1) = 18.
- Sales by cust: cột `Occurrence` = `AE` (31); 252 detail rows; occurrence counts `1:251, 2:1`; duplicate rows = 1.
- Verification cell-level backup vs raw: PASS (toàn bộ cell gốc formulas + cached values 0 diff; chỉ khác cột Occurrence mới); raw sha256 trước/sau: `9690302b0df74f47fe089b1450f8a3b326fe77a38a8fce491e96a775eef1cf12` → `8b171f0efbfe8c24ee0dcc686865fbd431874c9bb9edb5beef4d1cdc83184ab1`.
- Dry-run lại sau annotate: `ALREADY_ANNOTATED` (existing mismatch count 0).

---

## 3. Verification commands & kết quả

| Command | Kết quả |
| :--- | :--- |
| `python -m pytest src/report/tests/test_convert_raw_fs.py -q` | **35 passed in 1.62s** (final tree) |
| `python -m pytest src/report/tests -q` | **61 passed, 3 warnings in 25.42s** (warnings Kaleido deprecation) |
| `python -m ruff check --select E4,E7,E9,F src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py tools/annotate_raw_duplicate_columns.py` | **All checks passed** |
| `python tools/annotate_raw_duplicate_columns.py --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --backup-dir "99_archive/inputs"` | **ANNOTATED**; backup + verify PASS (mục 2.3) |
| `python -m src.report.convert_raw_fs --raw ... --period 2026-11 --dry-run` | `DRY_RUN_PASS`; GP 406 / COGS 126 / 2,290,268.10; Sales 252 / Amount 2,614,644.12; duplicate summary `occurrence_1to1`, 2 rows, 40,769.24 |
| Staged convert `... --out tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx --golden 02_inputs/2026/2026-11_FS.xlsx` | **PASS 36/36 gates**, recalc 1.65s; report `tmp/.../2026-11_FS.conversion_report.md`; diff vs input cũ: 13 sheet 0 diff; GP cols A–K 0 diff; Sales cols A–N chỉ 4 ô rows 200/201 đổi (80305 cost/GP); key/occurrence/Golden redacted |
| Pipeline smoke staging (`build_viz_workbook → recalculate_workbook_via_excel → extract_from_viz`) | PASS; JSON chi tiết diff vs official `03_audit_check/2026-11/extracted_data.json` = 0 non-metadata differences |
| `python -m src.report.convert_raw_fs --raw ... --template "02_inputs/2026/2026-11_FS.xlsx" --period 2026-11 --to-inputs` | **PASS 36 gates**, recalc 1.97s; backup input cũ + promote atomic; report `logs/2026-11_FS.conversion_report.md/.json` |
| `python run.py --period 2026-11 --format exco` | **PIPELINE COMPLETED SUCCESSFULLY in 15.08s**; preflight PASS OK=10 WARN=0 ERROR=0; Exco visual review Gate **PASS** (15 slide, Fail=0, Warn=1 pre-existing slide 10 fill 72.3%); PPTX structure PASS 15 slides |
| `python -m src.report.audit_workbook_integrity --period 2026-11` | **PASS** OK=25 WARN=0 ERROR=0; report `03_audit_check/2026-11/sheet_audit_2026-11.md` |

### 3.1 Official output checks (sau promote)

- `02_inputs/2026/2026-11_FS.xlsx`: GP 407 rows × 13 cols (`M1=Occurrence`, M2..M407 values; occ counts 388/12/3/1/1/1); Sales by cust 254 rows × 18 cols (`R1=Occurrence`; 252 detail rows + row 254 total formulas/cached values 2,614,644.12 / 2,290,268.10 / 324,376.02).
- 80305 rows 200/201: cost `34,045.30` / `6,723.94`; GP `5,954.70` / `879.81`; key `...#1` / `...#2`; occurrence `1` / `2`.
- `extracted_data.json` mới vs archive cũ `99_archive/pre_unique_key_2026-11_20261226T010725/audit_check/extracted_data.json`: detailed diff = 0 (chỉ khác metadata/float tolerance); raw JSON equality false do metadata/float representation.
- Scan report conversion md/json: không còn `Cashew`, `Packing X`, `Storage fee`, `General Journal`, `Discounts Allowed` (đã redact).

---

## 4. Independent audit (fresh-context, read-only)

- **R1 (2 reviewer độc lập, cùng model family DeepSeek) → NEEDS_REVISION**:
  - Blocking: R1-M1/H1 `sales.cogs_by_key` reject S=1,G>1; R1-M2 trailing total formulas stale khi detail count đổi; R1-M2 (reviewer 2) target column chỉ scan `data_only=True` có thể overwrite formula column; R1-M3 rerun tests/staged trên final tree; R1-M4 golden compare leak raw key/memo vào report.
  - Non-blocking/low: thiếu negative tests (M5), key-mismatch error chứa raw memo, lock guard chưa check shortened `~$` tên, baseline sheet defined names bị xóa.
- **Fixes:** `_sales_cogs_mismatches` theo BaseKey + test đủ nhánh; `_rebase_trailing_formula` + `_capture_trailing_rows` + gate `sales.trailing_totals` + tests count-change; `_build_raw_occurrence_plan` đọc cả `data_only=True/False`, scan header/last-used cả 2, refuse non-empty target + test; `compare_with_golden`/`_write_report` redacted + test; bổ sung tests gate/annotate/force/backup drift/cached diff/lock/key redaction; error text bỏ raw Key/Memo; `_raw_lock_candidates` hỗ trợ full + shortened `~$` tên.
- **R2 delta audit → APPROVED**; Low non-blocking: R2-L1 exact lock-name match (đã fix + test), R2-L2 backup drift error bỏ raw cell values (đã fix), R2-L3 `_clear_workbook_defined_names` xóa toàn bộ global/sheet-scoped defined names (giữ làm documented residual/backlog; không blocking).
- **Same-model limitation:** audit dùng cùng model family (DeepSeek V4.1 Flash), không có different model khả dụng trong phiên; human sign-off đã có từ user (duyệt plan + cho chạy end-to-end). Khuyến nghị user kiểm tra mắt thường file/output trước khi dùng chính thức.

---

## 5. Residual / lưu ý

1. **R2-L3 (Low, backlog):** `_clear_workbook_defined_names` xóa toàn bộ defined names global + worksheet-scoped (QuickBooks baggage) để tránh openpyxl tạo workbook Excel không mở được; có thể làm mất named ranges/print area/filter DB hợp lệ nếu template có. Template hiện tại không cần các name này cho pipeline; ghi backlog nếu muốn bảo toàn chọn lọc.
2. **Template change của user:** total row 254 trong `Sales by cust` được giữ + gate; nếu sau này sửa/xóa row này trong template, converter sẽ không giữ nữa (hành vi hợp lý).
3. **Slide 10 Exco WARN** content_fill 72.3% < 75% là pre-existing (từ trước task), không phải data error.
4. **Build_viz EBITDA schedule** đọc CF layout cũ là pre-existing ngoài scope (đã ghi trong handoff 2026-12-25).
5. **Tmp artifacts:** đã dọn 35 entry probe/debug tạm trong `tmp/` sau khi user xác nhận (2026-12-26); chỉ còn staged workbook + conversion report: `tmp/raw_fs_conversion_2026-11/{2026-11_FS.xlsx,2026-11_FS.conversion_report.md,2026-11_FS.conversion_report.json}`.
6. `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` bị Excel user sửa ngoài phạm vi task (không đụng bởi converter).

---

## 6. Rollback

1. **Raw:** copy ngược từ `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T004754.xlsx` → `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`; verify sha256 = `9690302b0df74f47fe089b1450f8a3b326fe77a38a8fce491e96a775eef1cf12`.
2. **Input 02_inputs:** copy ngược từ `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T011757.xlsx` → `02_inputs/2026/2026-11_FS.xlsx`; verify sha256 = `4c1623d0472fe471e9863d3a155332b56599f774cd9282031d7248ee38e47d98` (bản có total row 254 user thêm, chưa có unique key/Occurrence).
3. **03/04:** copy ngược từ `99_archive/pre_unique_key_2026-11_20261226T010725/audit_check` + `reports` về `03_audit_check/2026-11` + `04_reports/2026-11`; verify preflight/visual cũ.
4. **Code:** revert commit unique-key trên branch `feature/raw-fs-converter` (không push main).

---

## 6b. Addendum — 2026-12-26 10:15 (Occurrence là công thức Excel trong raw + phase 2)

- User khôi phục raw gốc (sha256 `9690302b...eef1cf12`) sau khi thử công thức thủ công bị lỗi; mình chạy lại annotation bằng công thức Excel (không phải static value):
  - Raw `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`: `GP!Z` và `Sales by cust!AE` là công thức `SUMPRODUCT` replicate occurrence; có cached values sau Excel COM recalc + verify formula/cached; raw hiện tại 269,925 bytes sha256 `fa12c897fdc443f7eec8f7c0f811de772b9daf8793772dcb3b49633500bdcd4b`.
  - Backup raw trước annotate lần này: `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T101257.xlsx` (bản static cũ); backup raw gốc restore: `...pre_annotation_20261226T100838.xlsx` (sha `9690302b...`).
  - Occurrence counts giữ nguyên: GP 406 dòng (388/12/3/1/1/1), Sales 252 dòng (251/1); non-detail rows để trống.
- Phase 2 `02_inputs/2026/2026-11_FS.xlsx` regenerate với `GP!M` và `Sales by cust!R` là công thức Excel `SUMPRODUCT` (cached values đầy đủ); promoted qua converter: **PASS 38/38 gates** (thêm `gp.occurrence_formula`, `sales.occurrence_formula`), input mới 395,513 bytes sha256 `6b2ebcae80578e36164ce4ce38e69455032817e07034e0f24237d8af1148909f`; backup input trước promote: `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T101350.xlsx` (371,621 bytes sha `c967acfe...`); report `logs/2026-11_FS.conversion_report.md/.json` (38 checks PASS, đã redact).
- Code/tests: `src/report/convert_raw_fs.py` + `src/report/tests/test_convert_raw_fs.py` cập nhật formula helper `_occurrence_formula`, raw annotation ghi formula + verify formula/cached, output writers ghi formula, gate `occurrence_formula`, cached spot-check M/R; `pytest src/report/tests -q` → **61 passed**; ruff pass.
- Rerun end-to-end: `python run.py --period 2026-11 --format exco` → **PIPELINE COMPLETED SUCCESSFULLY in 17.29s**, preflight OK=10/WARN=0/ERROR=0, visual PASS; `audit_workbook_integrity --period 2026-11` → OK=25/WARN=0/ERROR=0.
- Check workbook độc lập `output/OCCURRENCE_CHECK_2026-11.xlsx` giữ nguyên (dữ liệu/giá trị FS không đổi; summary 406/406 GP, 252/252 Sales MATCH, MISMATCH=0).
- Lưu ý: `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` vẫn là file user sửa ngoài phạm vi, không đụng.

---

## 7. Việc tiếp theo / dọn dẹp

- User kiểm tra `02_inputs/2026/2026-11_FS.xlsx` (GP!M, Sales by cust!R cột `Occurrence`, total row 254, 80305), raw GP!Z / Sales!AE, và Exco PPTX/HTML mới.
- `tmp/` đã dọn xong (35 entry probe/debug tạm đã xóa sau khi user xác nhận); còn `tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx` + conversion report staged để đối chiếu.
- Task riêng (nếu cần): sửa `build_viz_workbook.py` EBITDA schedule mapping CF layout mới; xử lý R2-L3 nếu template tương lai dùng defined names hợp lệ.
