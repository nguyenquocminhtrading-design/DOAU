# HANDOFF — Raw FS → Standardized FS Converter (thay VBA tiền xử lý DOAU)

> **Ngày:** 2026-12-25
> **Owner / Agent:** OpenCode agent
> **Status:** DONE — conversion + gates + independent audit (R1/R2) + promote + Exco pipeline PASS
> **Branch:** `feature/raw-fs-converter` (tách từ `main` commit `5ca2b09`)
> **Commits:** `a04a6fb`, `de96e25`, `e502cfc`, + commit cuối (audit tool header-aware + plan/handoff)
> **Plan:** `RAW_FS_VBA_TO_PYTHON_MASTER_PLAN.md`
> **User pre-authorization:** user yêu cầu lập plan rồi chạy luôn, không cần hỏi lại trong lúc ngủ.

---

## 1. Mục tiêu & kết quả

Thay 3 bước VBA thủ công (`GP_DOAU_clean_v2'.vb`, `AR_AP_DOAU.bas`, `DOAU _v3.vb` + lookup Sales/GP) bằng module Python `convert_raw_fs.py`, biến raw kế toán 9 sheets (`01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`) thành workbook chuẩn 15 sheets dùng trực tiếp cho bước 2 (`02_inputs/2026/2026-11_FS.xlsx`), có validation gates, Excel COM recalc, audit độc lập, promote atomic có backup và chạy lại pipeline Exco.

**Kết quả chính (2026-11):**
- GP giữ đủ **406 detail rows** (VBA cũ chỉ giữ 381, làm rơi 25 dòng Payment); **126** dòng COGS.
- Sales by cust: **252 rows**; `Amount = 2,614,644.12`; `Total cost = 2,290,268.10` (đúng bằng GP Debit−Credit cho Account="Cost of Goods Sold"); `Gross profit = 324,376.02` (trước đây 720,630.41 / 1,882,693.51 do dùng nhầm cột Balance K, range cứng `$2:$382`, duplicate key và `IF(M=0,0,K-M)`).
- Duplicate Sales key: 2 dòng, COGS 40,769.24 được phân bổ theo Amount: 34,257.17 + 6,512.07 (tổng khớp tuyệt đối).
- Summary/DOAU 2026 cột Q: Revenue 2,600,806.11; COGS 2,673,384.14; GP -71,578.03; Net Income -199,329.65; Total Assets = Total L&E = 10,125,846.71; Check = 0; các dòng LT 74–79 align đúng nhãn theo VBA map mới (tổng không đổi 5,792,912.20).
- AR/AP khớp raw/golden 100%; CF refresh title Jan–Nov, C sum D:N, closing cash = 663,203.92, reconciliation = 0; `004-DOAU` cột O khớp golden; zero formula errors; cached values đầy đủ.
- Pipeline smoke: 6 reconcile PASS, `12M_Check` sales checks all PASS; top customer được sửa từ cost 46,200/GM 94.8% → cost 880,000/GM 1.72%; top_customers_total = top_items_total = 2,022,233.97.

---

## 2. Files changed (code/docs — committed)

| File | Hành động | Nội dung |
| :--- | :---: | :--- |
| `src/report/convert_raw_fs.py` | New | Converter CLI + GP/Sales clean & COGS lookup (Decimal), AR/AP rebuild, Summary/DOAU month fill, CF refresh, Excel COM recalc (DispatchEx, PID cleanup on timeout), 29 validation gates, atomic promote + backup, conversion report |
| `src/report/tests/test_convert_raw_fs.py` | New | 19 unit tests (GP/Sales extraction, duplicate allocation, Summary aliases/consume-once, AR/AP transform, CF refresh, DOAU month fill, path protection, promote+backup, skip-recalc reject, gate failure, total-prefixed names) |
| `src/report/audit_workbook_integrity.py` | Fix | GP Debit/Credit check chuyển sang header-aware (Debit=I, Credit=J; Split=H là text nên check cũ báo lỗi giả) |
| `README.md`, `src/report/README.md` | Docs | Hướng dẫn converter (dry-run / staging / --to-inputs) |
| `RAW_FS_VBA_TO_PYTHON_MASTER_PLAN.md` | New | Master plan + execution log |
| `RAW_FS_CONVERSION_HANDOFF_2026-12-25.md` | New | Handoff này |

**Không sửa:** raw source, `Copy of FS...` (bị Excel của user sửa ngoài phạm vi converter), `99_archive` cũ, `build_viz_workbook.py`, `extract_from_viz.py`, báo cáo CFA.

---

## 3. Artifacts & bằng chứng

### 3.1 Input / output chính thức
- Raw: `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (sha256 `9690302b...eef1cf12`, 239,044 bytes).
- Template cũ: `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261225T233441.xlsx` (744,378 bytes, sha256 `2d6154c8...973c85`).
- Input mới đã promote: `02_inputs/2026/2026-11_FS.xlsx` (533,570 bytes, sha256 `fdcf02db...b6230c7`).
- Conversion report: `logs/2026-11_FS.conversion_report.md` + `.json` (29/29 gates PASS).
- Archive artifacts cũ: `99_archive/pre_raw_conversion_2026-11_20261225T233454/{audit_check,reports,archive_manifest.json}`.

### 3.2 Pipeline outputs mới (`2026-11`)
- `03_audit_check/2026-11/`: `DOAU_Viz_2026-11.xlsx`, `extracted_data.json`, `preflight_check_2026-11.md` (PASS OK=10, WARN=0, ERROR=0), `sheet_audit_2026-11.md` (PASS OK=25, WARN=0, ERROR=0).
- `04_reports/2026-11/`:
  - `DOAU_Exco_Report_2026-11.html` (328,003 bytes), `DOAU_Exco_Report_2026-11.pptx` (2,201,809 bytes, 15 slide).
  - `exco_visual_review.md/.json`: Gate **PASS**, 15/15 PASS, 0 FAIL, 1 WARN (slide 10 COGS Structure content_fill 72.3% < 75% — pre-existing layout warning, không phải data error); `pptx_check.ok=True`, `cover_pictures=1`, `embedded_fonts=[ppt/fonts/font1.fntdata, font2.fntdata]`.
  - `rendered_pages/exco_slide_01..15.png`, `chart_assets/` (12 SVG), `plotly_charts/`.
- `logs/2026-11_pipeline.log`, `logs/2026-11_FS.conversion_report.*`, `logs/2026-11_audit.log`.

### 3.3 Commands & kết quả
| Command | Kết quả |
| :--- | :--- |
| `python -m pytest src\report\tests -q` | **45 passed, 3 warnings in 25.64s** (warnings Kaleido deprecation) |
| `python -m pytest src\report\tests\test_convert_raw_fs.py -q` | **19 passed in 0.76s** |
| `python -m ruff check --select E4,E7,E9,F src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py` | **All checks passed** |
| `python -m src.report.convert_raw_fs --raw ... --period 2026-11 --dry-run` | PASS (raw metrics khớp) |
| Staged convert + `--golden 02_inputs/2026/2026-11_FS.xlsx` | PASS 29 gates, recalc 7.76s; diff vs golden: các sheet không đổi = 0; khác biệt intentional: DOAU Q 12 cells, CF, Summary labels, GP 406 vs 381, Sales lookup/GP |
| Pipeline smoke staging (`build_viz → COM → extract`) | PASS; `balance_sheet_difference=0.0`, sales checks all PASS, closing cash 663,203.92, recon ~0 |
| `python -m src.report.convert_raw_fs --raw ... --template 02_inputs\2026\2026-11_FS.xlsx --period 2026-11 --to-inputs` | PASS 29 gates, recalc 7.36s; backup tạo trước khi replace; report ghi vào `logs/`; `02_inputs/2026` chỉ còn 2 file FS |
| `python run.py --period 2026-11 --format exco` | **PIPELINE COMPLETED SUCCESSFULLY in 15.57s**; visual PASS 15/15; preflight OK=10 |
| `python -m src.report.audit_workbook_integrity --period 2026-11` | PASS OK=25, WARN=0, ERROR=0 |

---

## 4. Independent audit

- **R1** (commit `a04a6fb`, fresh read-only subagent): `NEEDS_REVISION` — 1 High blocking (promote command/template==out guard), 2 Medium blocking (protected-dir temp/report placement; validation gates too narrow), 3 Medium non-blocking (skip-recalc path, COM timeout leak, test gaps), Low backlog.
- **Fixes** commit `de96e25`: `_validate_output_path` (cho phép template==out khi `--to-inputs`, chặn mọi ghi vào protected dirs/raw/template/golden; staging temp/failed ở `tmp/raw_fs_conversion_<P>/`, report ở `logs/`); validate_output mở rộng lên 29 gates (exact 15-sheet set, raw-derived sheets cell-by-cell formula+cached vs raw, template history sheets unchanged, 004-DOAU total assets = DOAU assets × N3, AR/AP raw-anchored values+formulas+totals, GP COGS line count, cached checks AR/AP/004-DOAU O); `--skip-recalc` reject rõ; COM worker lưu `excel_pid`, timeout kill đúng PID con; thêm tests; AP total col H; total-prefixed name handling; CLI parse_period trong try; duplicate_keys report chỉ còn aggregate counts/totals (không persist invoice/memo).
- **R2 delta audit** (commit `de96e25`): **APPROVED**; non-blocking residuals R2-M1 (template hash computed after replace), R2-L1 (total-row filter), R2-L2 (test gaps). Đã fix thêm ở `e502cfc` (hash raw/template trước promotion + test provenance hash; total-row detection không lọc detail row theo tên bắt đầu "total"; thêm test `validate_output` fail khi sai sheet set & total-prefixed names).
- **Limitation:** audit chạy cùng model (DeepSeek) do chỉ có model này; high-risk financial task đã được user pre-authorize chạy plan; human sign-off sau khi user kiểm tra file/output.

---

## 5. Data-quality findings / residual

1. **Đã fix trong input chuẩn:** GP dropped rows; COGS lookup sai cột/range/duplicate; `Gross profit` zero-cost rows; Summary/DOAU layout drift & Bonus double-count; CF stale YTD/closing; 004-DOAU total assets gate.
2. **Pre-existing, ngoài scope:** `build_viz_workbook.py` KPI_Summary Adjusted EBITDA schedule đọc `CF` rows 10/12/14/17–23 theo layout CF cũ (không ảnh hưởng `operational_ebitda` dùng trong Exco nhưng `ebitda_schedule` trong JSON là rác) → đề xuất task riêng.
3. **Exco slide 10** warning content_fill 72.3% (<75%) pre-existing; gate vẫn PASS.
4. **`--skip-recalc`** bị reject (cần COM recalc cho cached values/gates); dùng `--dry-run` nếu chỉ muốn validate raw.
5. Data artifacts (`02_inputs`, `03_audit_check`, `04_reports`, `logs`, `99_archive`) đã thay đổi trên đĩa nhưng **không commit** (guardrail không commit dữ liệu tài chính mới); `01_raw_drop/Copy...` bị Excel của user sửa ngoài phạm vi converter.

---

## 6. Rollback (nếu cần khôi phục trạng thái trước convert)

1. Restore FS input cũ:
   `Copy-Item "99_archive\inputs\2026-11_FS_pre_raw_conversion_20261225T233441.xlsx" "02_inputs\2026\2026-11_FS.xlsx" -Force`
2. Restore audit/report cũ từ archive:
   - Xóa/move `03_audit_check/2026-11` và `04_reports/2026-11` hiện tại sang archive tạm.
   - `Move-Item "99_archive\pre_raw_conversion_2026-11_20261225T233454\audit_check" "03_audit_check\2026-11"`
   - `Move-Item "99_archive\pre_raw_conversion_2026-11_20261225T233454\reports" "04_reports\2026-11"`
3. Verify sha256 FS cũ = `2d6154c8...973c85` (744,378 bytes).

---

## 7. Việc tiếp theo (đề xuất)

- User mở `04_reports/2026-11/DOAU_Exco_Report_2026-11.pptx` kiểm tra mắt thường (nhất là các slide Sales/SKU/customer & CF).
- Chạy lại cho tháng 12/2026: `python -m src.report.convert_raw_fs --raw <raw Dec> --template 02_inputs/2026/2026-11_FS.xlsx --period 2026-12 --to-inputs` → `python run.py --period 2026-12 --format exco` (lưu ý template phải có sheet `DOAU 2026`/CF/`004-DOAU` phù hợp kỳ mới; CF cột tháng mới sẽ tự copy formula từ cột trước).
- Task riêng: sửa `build_viz_workbook.py` EBITDA schedule mapping CF layout mới; xem xét warning slide 10.
