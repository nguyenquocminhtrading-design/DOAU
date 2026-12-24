# Đánh giá rủi ro Workflow DOAU & Lộ trình hoàn thiện dây chuyền

> **Ngày:** 2026-12-24
> **Owner / Agent:** OpenCode agent — audit read-only (chưa sửa source code)
> **Status:** FINAL — đề xuất chờ user chốt ưu tiên & phê duyệt trước khi implement
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Nguồn / inputs:** `run.py`, `src/report/*.py`, `src/report/tests/*`, `README.md`, `src/report/README.md`, `EXCO_REPORT_MASTER_PLAN.md`, `FULL_AUTOMATION_AND_AI_SUMMARY_PLAN.md`, `REPORTING_SKILLS_PLAN.md`, git index & history, artifact hiện có trong `01_raw_drop` → `04_reports`.
> **Bằng chứng kiểm chứng:** `python -m pytest src\report\tests -q` → **17 passed, 14 warnings in 41.49s**; `python run.py --help`; `git ls-files`; `git status`; grep theo file:line (xem mục 9).

---

## 1. Tóm tắt điều hành

**Kết luận:** Luồng Exco cho kỳ 2026-11 hiện **chạy được và có kiểm soát lõi tốt** (reconcile fail-fast, visual gate, PPTX structure check, 17 test pass). Tuy nhiên dây chuyền **chưa "chỉnh chu"** để vận hành tháng ổn định và an toàn: còn **5 rủi ro mức CAO**, nhiều rủi ro TRUNG BÌNH về tái lập, phụ thuộc môi trường và tài liệu.

| ID | Rủi ro mức CAO | Bằng chứng chính |
| :---: | :--- | :--- |
| **R1** | **Dữ liệu tài chính thật đang được commit/push lên GitHub**: raw workbook, `DOAU_Viz`, `extracted_data.json`, HTML/PDF/PPTX, log, archive, cả upload PPTX của prototype | `git ls-files`: `01_raw_drop`=1, `02_inputs`=2, `03_audit_check`=5, `04_reports`=63, `logs`=1, `99_archive`=161 (~115 MB), `financial-presentation-studio/storage`=38 file; `.git` ~205.5 MB; `push_to_github.bat` dùng `git add .` rồi push; remote GitHub |
| **R2** | **CFA path không monthly-generic và chưa được chạy/verify cho 2026-11**: nội dung tháng/năm và số tiền hardcode trong template | `generate_cfa_agenda_report.py`: 124 chỗ số tiền `$...` literal, 33 chỗ `<Tháng> 20xx` literal, fallback `"Oct 2026"`/`"Sep 2026"` (L98, L116–118, L565, L698, L1273–1279, L2008–2015…); `04_reports/2026-11/` chỉ có artifact Exco, không có CFA HTML/PDF/VI |
| **R3** | **`prepare_monthly_input` không fail-fast; CF phải truyền tay; chọn file raw mơ hồ** | `prepare_monthly_input.py` L265–277 ghi `diag.missing/error` (thiếu sheet, formula error, thiếu key column) → L306–318 vẫn ghi `preflight` rồi **vẫn `wb.save(out_fs)`**, không raise; `_auto_find_raw_fs` L78–112 lấy `candidates[0]` khi có nhiều file; CF không auto-detect trong `01_raw_drop/<P>/`, chỉ nhận qua `--cf` |
| **R4** | **Vận hành 2 lệnh thủ công, không manifest/provenance, không atomic staging → dễ sót bước & lẫn artifact cũ/mới** | `run.py --help` chỉ có `--period/--skip-recalc/--allow-missing-cf/--debug/--format` (không có `--prepare`, không auto period); không có `manifest`/`sha256` trong `run.py`/`src/report`; `prs.save(output_pptx)` ghi trực tiếp (L1644); `render_multi_page_report` không dọn `rendered_pages/` cũ; `export_inline_chart_svgs` không dọn SVG cũ; `04_reports/2026-11/` còn file nháp `*_ghost_fixed.html`, `*_master_candidate.html/.pptx`, 1 file `.pptx` tên lỗi mã hóa; `preflight_check_2026-11.md` đề 2026-12-21 trong khi artifact Exco đề 2026-12-24 |
| **R5** | **Pipeline bị ghim năm 2025/2026 (chỉ "generic" trong phạm vi năm 2026)**: sang 2027 sẽ sai nhãn/khóa dữ liệu | `extract_from_viz.py` L275–278 (`if int(yr) == 2025 ... else series_2026`), L325–326, L410 (list `Jan..Oct` cho `inv_trend_2025`), key `ytd25/ytd26`, `cf_monthly_2026`, `bs_2025_oct`; `exco_charts.py` L369–382 gắn nhãn cứng `"2025"/"2026"`; `exco_insights.py` dùng `revenue_ytd26`, `cogs_ytd26`, `direct_labor_ytd26`, `factory_oh_ytd26`… |

**Điểm cần ghi nhận (đã tốt, nên giữ):**
- `extract_from_viz` đọc `data_only=True` từ `DOAU_Viz` và fail-fast khi gặp formula error / `None` / reconcile lệch > $1.00 (`extract_from_viz.py` L23–55).
- Visual review gate có ngưỡng rõ ràng, FAIL thì raise; `check_pptx_structure` kiểm tra số slide, cover, bounds, font nhúng (`exco_visual_review.py` L15–31, L318–392, L394–467).
- 17 test hiện có pass (Exco chart assets, HTML cleanup, PPTX export, visual review, Plotly charts, chart assets).

---

## 2. Workflow hiện tại (as-is)

```text
[Người dùng]
  1) Copy raw FS (+CF) vào 01_raw_drop/<YYYY-MM>/
  2) python -m src.report.prepare_monthly_input --period YYYY-MM [--dry-run] [--cf <path>] [--merge-from <prev>]
        - auto tìm raw FS đầu tiên (sorted)
        - validate sheet/key/formula → CHỈ ghi cảnh báo, KHÔNG chặn
        - ghi 02_inputs/<YYYY>/<P>_FS.xlsx (+ copy CF nếu có --cf)
  3) python run.py --period YYYY-MM --format {cfa|exco|all} [--skip-recalc] [--allow-missing-cf] [--debug]
        Step 1: resolve_period_files(...)
        Step 2: build_viz_workbook → 03_audit_check/<P>/DOAU_Viz_<P>.xlsx
                recalculate_workbook_via_excel (Excel COM; bỏ qua nếu --skip-recalc)
        Step 3: extract_from_viz → 03_audit_check/<P>/extracted_data.json (fail-fast reconcile)
        Step 4:
          - cfa/all: generate_report EN + VI → HTML → export SVGs → render_pdf + PNG (VI audit 9 trang)
          - exco/all: generate_exco_report (13 slide) → export SVGs → render slide PNG
                      → review_exco_visuals (gate 13 slide) → export_exco_pptx (Plotly PNG)
                      → check_pptx_structure → record_pptx_check
        finally: ghi 03_audit_check/<P>/preflight_check_<P>.md
```

**Artifact hiện có:** `04_reports/2026-11/` có `DOAU_Exco_Report_2026-11.html/.pptx`, `exco_visual_review.md/.json`, `rendered_pages/exco_slide_01..13.png`, `chart_assets/*.svg` (11), `plotly_charts/*.png` (15) + 4 file nháp/trùng lặp còn sót.

**Gate hiện có:**
1. Reconcilation trong extract (raise `MissingDataError`).
2. Layout overflow/overlap khi render Exco (`render_playwright.py` L91+).
3. Visual review 13 slide (fill/visual share/bottom gap/takeaway/font/chart height).
4. PPTX structure (số slide, cover chỉ 1 picture, text cover không lặp, 3 chip, bounds, liệt kê font).

**Điểm đứt gãy giữa các gate:** không có gate nào chặn dữ liệu đầu vào sai từ `prepare`; không có staging nên lỗi giữa chừng để lại tập artifact trộn; không có manifest truy vết lần chạy.

---

## 3. Điểm mạnh đã có

| Điểm mạnh | Bằng chứng |
| :--- | :--- |
| Reconcile 6 phép đối chiếu, fail-fast | `extract_from_viz.py` L23–55; test pass |
| Số liệu chỉ lấy từ `DOAU_Viz` (nguồn kiểm toán), không đọc thẳng raw ở bước report | `extract_from_viz.py` L86–90 |
| Visual QA tự động + artifact review `.md/.json` + record PPTX check | `exco_visual_review.py` L318–492; `run.py` L200–230 |
| Chart Exco có source-of-truth spec (`data-chart-spec`) + SVG inline + PNG Plotly cho PPTX | `exco_charts.py` header; `plotly_charts.py`; `chart_assets.py` |
| PPTX native objects, font Aptos nhúng, kiểm tra cấu trúc | `generate_exco_report.py` L1236–1748; `check_pptx_structure` |
| Không tìm thấy `.env`/khóa bí mật trong workspace | quét `*.env, *.pem, *.key` → rỗng |
| Test Exco khá sát hành vi (13 slide, chart spec, PPTX cover, gate fail khi slide rỗng) | 17 passed / 41.49s |

---

## 4. Risk Register (chi tiết)

| ID | Mức | Rủi ro | Bằng chứng | Tác động | Giảm thiểu đề xuất |
| :---: | :---: | :--- | :--- | :--- | :--- |
| **R1** | **CAO** | Dữ liệu tài chính thô + báo cáo + archive + upload prototype nằm trong git và được push tự động lên GitHub | `git ls-files` counts (mục 9); `push_to_github.bat` L~42 `git add .` → commit → pull → push; remote `github.com/nguyenquocminhtrading-design/DOAU.git`; `.gitignore` không loại các thư mục dữ liệu | Lộ dữ liệu tài chính nếu repo public/share; phình repo; không thể xóa khỏi lịch sử dễ dàng | (1) Chốt repo visibility; (2) chuyển data ra ngoài git (`01_raw_drop/02_inputs/03_audit_check/04_reports/logs/99_archive`, `storage/uploads`, `templates` nháp) bằng `.gitignore` + `git rm --cached`; (3) sửa `push_to_github.bat` dùng whitelist/kiểm tra file nhạy cảm trước khi commit, không auto `git add .`; (4) purge history bằng `git filter-repo` **chỉ sau khi user xác nhận rõ ràng**; (5) backup dữ liệu vào nơi mã hóa riêng |
| **R2** | **CAO** | CFA report không sinh động theo tháng; chạy `--format cfa/all` kỳ mới sẽ ra nội dung tháng cũ/số cứng | `generate_cfa_agenda_report.py`: 124 literal `$...`, 33 literal `<Month> 20xx`, fallback `"Oct 2026"`; `render_playwright.py` L66 `audit_vietnamese_report(expected_pages=9)`; không có artifact CFA nào trong `04_reports/2026-11/` | Phát hành báo cáo sai số/sai kỳ; `--format all` fail hoặc tệ hơn là ra file sai | Chốt CFA có còn dùng tháng không; nếu có → refactor template sang data-driven hoàn toàn (bỏ literal, page count động, VI audit động) + test theo 2 kỳ fixture; nếu không → gỡ `cfa/all` khỏi CLI hoặc đánh dấu deprecated, README không quảng bá |
| **R3** | **CAO** | `prepare` không fail-fast; CF không auto-detect; nhiều file raw → tự chọn file đầu | `prepare_monthly_input.py` L78–112 (`candidates[0]`), L265–318 (diag.error/missing rồi vẫn save); CF chỉ copy khi có `--cf`; `run.py` không gọi prepare | Input lỗi lọt vào `02_inputs`, ghi đè bản cũ, lỗi lộ muộn ở extract/COM; dễ chọn nhầm file | Raise `MissingDataError` trước khi `save`; auto-detect `*_CF*.xlsm|xlsx` (nếu >1 → lỗi liệt kê); nếu >1 FS → lỗi yêu cầu `--raw`; ghi file tạm + atomic replace; giữ file cũ khi lỗi; auto-inherit `007-DOAU data` từ tháng trước nếu thiếu |
| **R4** | **CAO** | 2 lệnh thủ công + không manifest + không staging/cleanup → artifact trộn, sót bước, không truy vết | `run.py --help`; không có `manifest`/`sha256` trong code; `prs.save(output_pptx)` L1644; `render_playwright.py` không xóa `rendered_pages` cũ; `04_reports/2026-11` còn 4 file nháp + file tên lỗi; `preflight_check_2026-11.md` (21/12) vs artifact (24/12) | Gửi nhầm bản cũ; không biết artifact nào thuộc lần chạy nào; audit dấu vết kém | `run.py --prepare` (+ `--auto-period`); ghi vào `04_reports/<P>/.staging_<run_id>/` → gate PASS mới promote; dọn sạch thư mục output trước khi promote; `run_manifest.json` (period, timestamps, input sha256, versions, stage status, artifact list+hash, gate result); archive file nháp |
| **R5** | **CAO** | Ghim năm 2025/2026 trong data model & nhãn chart/insight | `extract_from_viz.py` L275–278, L300–326, L410; `exco_charts.py` L369–382; `exco_insights.py` L24–30, L349+ (`*_ytd26`, `*_ytd25`); `generate_exco_report.py` L851–859 | Sang 2027 báo cáo sai nhãn/năm hoặc KeyError/zero; "monthly-generic" chỉ đúng trong 2026 | Đổi sang khóa trung tính: `ytd_cur/ytd_prior`, `series_prior/series_cur`, `bs_prior`, `cf_monthly_cur`, `prior_year/current_year` lấy từ `latest_month`; nhãn chart lấy từ data; mở rộng `inv_trend` theo danh sách tháng thực tế; thêm test với fixture kỳ 2027-01 |
| **R6** | **TRUNG BÌNH** | Excel COM dễ treo/khóa file/dialog; không timeout, không retry | `build_viz_workbook.py` L1490–1526: `DispatchEx`, `Workbooks.Open`, `CalculateFullRebuild`, vòng chờ 30×0.2s; không timeout cho Open/calc; yêu cầu Excel desktop + pywin32 | Pipeline treo vô hạn hoặc fail khó hiểu; không chạy được trên CI/máy không Excel | Thêm timeout + kill tiến trình Excel mồ côi (theo PID), retry 1 lần, pre-check file lock (`~$`, thử mở exclusive), log Excel version; ghi rõ trong runbook "đóng Excel trước khi chạy"; không hứa CI chạy COM |
| **R7** | **TRUNG BÌNH** | Không có `requirements.txt`/pin version cho pipeline chính; không CI; coverage hẹp | Chỉ có `financial-presentation-studio/backend/requirements.txt`; không `.github/`; test chỉ phủ Exco (17 test), không test `run.py`, `prepare_monthly_input`, `extract_from_viz`, `build_viz_workbook`, CFA | Máy khác/khôi phục môi trường dễ vỡ (Playwright Chromium, Kaleido, python-pptx, openpyxl, pywin32, PyMuPDF); regression lọt | Tạo `requirements.txt` (pin) + note cài Chromium `playwright install chromium`; CI chạy test non-COM (ubuntu/windows); test unit cho prepare/extract/run/manifest; checklist thủ công cho COM |
| **R8** | **TRUNG BÌNH** | Số slide 13 hardcode rải rác nhiều nơi; đổi template dễ sót | `run.py` L188–204, L220 (13); `exco_visual_review.py` L322, L394 default 13; tests hardcode 13 | Lệch gate/PPTX khi thay đổi số slide | Khai báo 1 nguồn sự thật (vd `EXPECTED_SLIDES = 13` trong `exco_format.py`/`paths.py`) và import lại; test đọc hằng số |
| **R9** | **TRUNG BÌNH** | `vi_translation` là từ điển khớp chuỗi (491 entries); chuỗi mới sẽ sót tiếng Anh; audit VI phụ thuộc `expected_pages=9` | `vi_translation.py` L996–1064; `render_playwright.py` L66–89 (chỉ quét forbidden words trên đúng 9 trang) | Bản VI bị lai Anh–Việt; fail cứng khi CFA đổi số trang | Audit động theo số trang thực tế; thêm cảnh báo/coverage khi chuỗi không có trong từ điển; test text mới; hoặc dùng cách dịch có kiểm soát khác |
| **R10** | **TRUNG BÌNH** | Tài liệu lệch code + prototype lẫn trong repo | `README.md`/`src/report/README.md` sửa 13 slide nhưng **chưa commit** (git status M); thiếu `audit_workbook_integrity.py`, `vi_translation.py`, flag `prepare`; `--skip-recalc` mô tả "fast iteration" nhưng workbook mới không có cached value → extract fail `MissingDataError` (`extract_from_viz.py` L41–50); `REPORTING_SKILLS_PLAN.md` còn nhắc chuẩn 15 slide; `financial-presentation-studio` 90 file tracked + 38 upload | Người vận hành làm sai quy trình, audit dấu vết kém, rủi ro dữ liệu | Cập nhật README/README con đầy đủ & commit; sửa mô tả `--skip-recalc` hoặc chặn khi build mới; đồng bộ tài liệu skill 13 slide; tách/loại `storage/uploads` khỏi git |
| **R11** | **THẤP–TB** | Hardcode/lặp code lớn, khó bảo trì | `generate_cfa_agenda_report.py` 2384 dòng/130 KB; `generate_exco_report.py` 1748 dòng; `build_viz_workbook.py` 1526; `vi_translation.py` 1064 | Sửa lâu, dễ regression | Chỉ tách dần khi có nhu cầu (không refactor big-bang); ưu tiên test khóa hành vi trước |
| **R12** | **THẤP** | Output không deterministic tuyệt đối (timestamp `Generated`, thứ tự file, môi trường font) | `exco_visual_review.py` L359 (`datetime.now()`); CFA/HTML có timestamp; Playwright/Kaleido phụ thuộc phiên bản | Diff artifact mỗi lần chạy; khó so sánh phiên bản | Ghi timestamp vào manifest thay vì nội dung (hoặc chấp nhận), pin version browser/font; so sánh bằng hash nội dung trừ metadata |

---

## 5. Workflow mục tiêu (to-be) — "1 lệnh, 1 nguồn sự thật, fail-fast, có manifest"

```text
python run.py --period YYYY-MM --format exco --prepare
  (không truyền --period → tự lấy folder mới nhất trong 01_raw_drop/, không hỏi input())
  1. PREPARE (nếu --prepare): auto-detect FS + CF trong 01_raw_drop/<P>/
       - thiếu/sai sheet, formula error, thiếu key, nhiều file mơ hồ → RAISE, không ghi 02_inputs
       - thiếu 007-DOAU data → auto-inherit từ 02_inputs/<P-1>/ (ghi cảnh báo)
       - ghi atomic (file tạm → replace) + preflight md
  2. RESOLVE inputs (FS/CF/2025 baseline) — fail nếu thiếu CF, trừ khi --allow-missing-cf
  3. BUILD DOAU_Viz + Excel COM recalc (timeout, kill mồ côi, retry 1)
  4. EXTRACT + reconcile 6 phép kiểm (fail-fast)
  5. GENERATE report HTML (Exco; CFA chỉ khi đã data-driven)
  6. RENDER + giao diện gate (overflow/overlap + visual review gate)
  7. EXPORT PPTX + check_pptx_structure
  8. PROMOTE staging → 04_reports/<P>/ (xóa artifact cũ) + ghi run_manifest.json
```

**Nguyên tắc "chỉnh chu":**
1. **Một lệnh duy nhất** cho tháng mới (raw drop → PPTX/HTML + review + manifest).
2. **Fail-fast ở biên**: input lỗi dừng trước khi ghi đè bất cứ thứ gì.
3. **Atomic + staging**: lỗi giữa chừng không phá bộ artifact đã PASS trước đó; không còn file nháp trong thư mục report.
4. **Manifest là nguồn sự thật**: `run_manifest.json` chứa period, thời điểm, phiên bản Python/package, sha256 file nguồn & artifact, trạng thái từng stage, kết quả gate.
5. **Không hardcode kỳ/năm**: mọi nhãn/khoá dữ liệu suy từ `latest_month`/`prior_year`/`current_year`.
6. **Tách dữ liệu & code**: git chỉ chứa source/tests/docs/template đã sanitize; dữ liệu tài chính nằm ngoài git, backup riêng.
7. **Một nguồn hằng số**: số slide, danh sách ngưỡng gate, tên artifact định nghĩa một chỗ.

**Đề xuất cấu trúc manifest (`04_reports/<P>/run_manifest.json`):**
```json
{
  "period": "2026-12",
  "run_id": "2026-12-24T11-30-00",
  "status": "PASS",
  "started_at": "...", "finished_at": "...",
  "environment": {"python": "3.13.0", "playwright": "...", "pptx": "..."},
  "inputs": [{"path": "...", "sha256": "..."}],
  "stages": [{"name": "extract", "status": "OK", "duration_s": 1.2}],
  "gates": {"reconcile": "PASS", "visual_review": "PASS", "pptx_structure": "PASS"},
  "artifacts": [{"path": "...", "bytes": 123, "sha256": "..."}],
  "warnings": []
}
```

---

## 6. Lộ trình ưu tiên

### P0 — An toàn dữ liệu (làm ngay, trước mọi việc khác)

| # | Việc | File / phạm vi | Acceptance | Ước lượng |
| :---: | :--- | :--- | :--- | :---: |
| P0-1 | Chốt trạng thái repo GitHub (private/public), rà token/credential; **ngừng push dữ liệu tài chính** | `push_to_github.bat`, `.gitignore`, git index | Repo không còn nhận file từ `01_raw_drop..04_reports/logs/99_archive/storage/uploads`; script push có chặn file nhạy cảm; user xác nhận trước khi purge history | 0.5–1 session (+ xác nhận user) |
| P0-2 | Tạm khóa đường CFA chưa an toàn: `--format all/cfa` cảnh báo rõ hoặc fail mặc định (trừ `--force-cfa`) cho tới khi data-driven | `run.py`, README | Không thể vô tình xuất CFA sai kỳ; help nói rõ trạng thái | 0.2 session |
| P0-3 | Dọn `04_reports/2026-11` khỏi file nháp/trùng lặp (chuyển vào `99_archive/` có ngày, **không xóa**) | `04_reports/2026-11/` | Thư mục chỉ còn artifact chuẩn 13 slide + review + chart assets | 0.1 session |

### P1 — Monthly robustness (1 lệnh, fail-fast, manifest, staging)

| # | Việc | File | Acceptance | Ước lượng |
| :---: | :--- | :--- | :--- | :---: |
| P1-1 | `prepare_monthly_input`: raise trước khi ghi khi thiếu sheet/key/formula error; auto-detect CF; >1 file FS/CF → lỗi liệt kê; atomic replace; auto-inherit `007-DOAU data`; `--dry-run` cũng fail | `prepare_monthly_input.py`, tests mới | Unit test: thiếu sheet → raise + không tạo `_FS.xlsx`; 2 file FS → lỗi; fixture đủ + CF → copy đúng | 0.5–1 session |
| P1-2 | `run.py`: thêm `--prepare`, `--auto-period`; staging `<run_id>`; dọn artifact cũ khi promote; `run_manifest.json` (sha256, stages, gates, artifacts); preflight/log luôn khớp lần chạy | `run.py`, module mới/`paths.py`, test | Chạy 1 lệnh với fixture ra manifest đúng schema; lỗi giữa chừng không làm hỏng output cũ đã PASS | 0.5–1 session |
| P1-3 | Refactor khóa năm cho Exco: `series_2025/2026`, `ytd25/ytd26`, `bs_2025_oct`, `cf_monthly_2026`, nhãn `"2025"/"2026"`, `inv_trend` Jan–Oct → tên trung tính + lấy năm từ dữ liệu; test fixture kỳ 2027 | `extract_from_viz.py`, `exco_insights.py`, `exco_charts.py`, `generate_exco_report.py`, tests | Test fixture 2027 không còn literal 2026 trong output; 13 slide PASS gate | 1 session |
| P1-4 | Gom hằng số `EXPECTED_SLIDES=13` một nơi; sửa README `--skip-recalc` (nêu rõ chỉ dùng khi workbook đã có cache, nếu không sẽ fail ở extract) + cập nhật README đủ module/flag | `run.py`, `exco_visual_review.py`, `README.md`, `src/report/README.md` | Không còn `13` rải rác ngoài hằng số; README khớp `run.py --help`; pytest xanh | 0.3 session |

### P2 — Hoàn thiện & tái lập

| # | Việc | Acceptance | Ước lượng |
| :---: | :--- | :--- | :---: |
| P2-1 | **CFA data-driven** (nếu còn dùng): loại 124 literal số tiền + 33 literal tháng/năm; page count động; VI audit động; test 2 kỳ fixture | Không còn số tiền/kỳ hardcode trong template; `--format all` chạy kỳ mới ra báo cáo đúng; test pass | 1–2 session |
| P2-2 | `requirements.txt` cho pipeline chính (pin version) + hướng dẫn `playwright install chromium`; CI test non-COM | Cài mới từ requirements chạy được pytest; CI xanh trên push/PR | 0.5 session |
| P2-3 | Mở rộng test: prepare (P1-1), extract reconcile, run orchestration + manifest, stale cleanup, VI audit | Coverage các module lõi; test fail nếu gate/cleanup hồi quy | 0.5–1 session |
| P2-4 | VI translation: audit động theo số trang thực; cảnh báo chuỗi chưa dịch | Không fail oan khi đổi số trang; báo cáo coverage chuỗi Việt hóa | 0.3–0.5 session |
| P2-5 | Đồng bộ docs/skill: 13 slide, module mới, prototype; tách `financial-presentation-studio` khỏi luồng chính (hoặc archive) | README/notes khớp code; không còn tài liệu nói 15 slide | 0.3 session |

### P3 — Chỉnh chu nâng cao

| # | Việc | Acceptance |
| :---: | :--- | :--- |
| P3-1 | Hardening Excel COM: timeout, kill PID mồ côi, pre-check lock, retry 1, log Excel version | Treo/lock → fail rõ ràng trong thời gian hữu hạn; test mô phỏng lock |
| P3-2 | Dọn `financial-presentation-studio/storage/uploads` khỏi git + quyết định giữ/tách subproject | Không còn bản sao tài liệu thật trong git |
| P3-3 | Determinism: timestamp ra manifest, pin font/browser; so sánh hash artifact | Chạy lại cùng input → hash giống nhau (trừ metadata thời gian) |
| P3-4 | Tách monolith khi có nhu cầu (CFA/exco) sau khi đã có test khóa hành vi | Giảm rủi ro sửa đổi, không đổi hành vi |

---

## 7. Kế hoạch kiểm chứng (test & gate)

| Test / Gate | Nội dung | Trạng thái |
| :--- | :--- | :---: |
| `pytest src/report/tests -q` hiện tại | 17 test Exco/chart/PPTX/review | ✅ PASS (41.49s) |
| `test_prepare_fail_fast` | Thiếu sheet/formula error → raise, không tạo file; 2 file FS → lỗi liệt kê | ❌ chưa có |
| `test_prepare_auto_cf` | Auto-detect CF trong raw drop, copy đúng tên; nhiều CF → lỗi | ❌ chưa có |
| `test_prepare_inherit_007` | Thiếu `007-DOAU data` → inherit từ tháng trước + warning | ❌ chưa có |
| `test_run_prepare_and_manifest` | `--prepare` gọi prepare trước resolve; manifest schema + sha256 | ❌ chưa có |
| `test_run_failure_keeps_previous_outputs` | Fail giữa chừng không phá output cũ; promote nguyên tử | ❌ chưa có |
| `test_extract_reconcile_failfast` | Reconcile lệch > tolerance → `MissingDataError` | ❌ chưa có |
| `test_exco_year_agnostic` | Fixture kỳ 2027-01 không còn nhãn 2025/2026 cứng | ❌ chưa có |
| `test_cfa_monthly_generic` | 2 kỳ fixture khác nhau ra nội dung khác nhau, không literal | ❌ chưa có |
| `test_vi_audit_dynamic_pages` | Page count động theo HTML | ❌ chưa có |
| Manual/Windows COM smoke | Đóng Excel, chạy thật 1 kỳ mới, kiểm PPTX mở bằng PowerPoint | ⚠️ Only khi có kỳ mới |

**Ghi chú:** các thay đổi P0 liên quan git history/index là hành động phá hủy/không thể đảo ngược → cần user xác nhận rõ ràng trong cùng thời điểm trước khi thực hiện.

---

## 8. Quyết định cần user chốt

1. **Repo GitHub đang private hay public?** Có đồng ý chuyển dữ liệu tài chính ra khỏi git và purge lịch sử đã push (hành động không thể đảo ngược, cần "yes" rõ ràng) không?
2. **CFA có còn nhu cầu hàng tháng không?** (a) Có → làm P2-1 data-driven trước khi dùng `--format all`; (b) Không → chỉ giữ Exco, gỡ/khóa đường CFA.
3. **Thứ tự làm:** có đồng ý P0 (an toàn dữ liệu) → P1 (1 lệnh + fail-fast + manifest + staging + bỏ ghim năm) → P2 không?
4. **Có muốn tôi implement P0 + P1 ngay không?** (P0-1 cần bạn xác nhận rõ quyền thao tác git index/history).
5. **`financial-presentation-studio`:** giữ trong repo, tách sang repo riêng, hay archive lại?

---

## 9. Phụ lục bằng chứng (commands & kết quả)

| Kiểm tra | Kết quả |
| :--- | :--- |
| `python -m pytest src\report\tests -q` | `17 passed, 14 warnings in 41.49s` |
| `python run.py --help` | flags: `--period/-p`, `--skip-recalc`, `--allow-missing-cf`, `--debug`, `--format {cfa,exco,all}`; **không có** `--prepare`/`--auto-period` |
| `git status --short` | `README.md`, `src/report/README.md`, `run.py`, exco modules/tests, artifacts `04_reports/2026-11/*` modified **chưa commit**; `REPORTING_SKILLS_PLAN.md` untracked |
| `git ls-files` theo thư mục | `01_raw_drop`=1; `02_inputs`=2; `03_audit_check`=5; `04_reports`=63 (~18.2 MB); `logs`=1; `99_archive`=161 (~115.5 MB); `templates`=8; `financial-presentation-studio`=90 (trong đó `storage`=38, gồm nhiều bản PPTX 5.6 MB) |
| `.git` size | ~205.5 MB; 406 tracked files; 8 commit gần nhất đều message `update code` |
| `push_to_github.bat` | `git add .`; `git commit -m "%msg%"` (mặc định `update code`); `git pull origin <branch> --no-rebase`; `git push -u origin <branch>`; `gh repo create ... --private` nếu chưa có remote |
| `.gitignore` | chỉ ignore Python cache, Office lock `~$*`, `node_modules`, IDE/OS; **không ignore** thư mục dữ liệu/output/archive/storage |
| `prepare_monthly_input.py` | L78–112 `_auto_find_raw_fs` → `candidates[0]`; L265–298 chỉ ghi `diag.error/missing/warn`; L306–324 vẫn ghi preflight + `wb.save(out_fs)`; CF chỉ copy khi `--cf`; CLI flags L478–488: `--raw --cf --period --merge-from --dry-run --debug --create-template --init-month --from-period` |
| `build_viz_workbook.py` | L1490–1526 `recalculate_workbook_via_excel`: `win32com`, `DispatchEx`, `Open(UpdateLinks=3)`, `CalculateFullRebuild`, chờ 30×0.2s, `wb.Save()` — không timeout/retry |
| `extract_from_viz.py` | L86–90 `load_workbook(viz_path, data_only=True)`; L23–55 `_num` raise khi error/`None`, `_require_reconciles` tolerance 1.00; L152/L251/L325–326 key `"oct"/"nov"` cho prior/latest; L275–278 phân loại `int(yr) == 2025`; L410 list tháng `Jan..Oct` cố định |
| `exco_insights.py` / `exco_charts.py` / `generate_exco_report.py` | Khóa `*_ytd26`, `*_ytd25`, `series_2025/2026`, `get("nov")/get("oct")`; `exco_charts.py` L369–382 nhãn `"2025"/"2026"` |
| `generate_cfa_agenda_report.py` | 124 match literal `$...`; 33 match `<Month> 20xx`; L98/L116–118 fallback `"Oct 2026"`; L565 `"10M-2026 Revenue"`; L698/706 `"Oct 2026"`; L1273–1279 bảng sensitivity chứa số cứng; L2008–2015 phân tích OPEX viết sẵn tháng cụ thể |
| `render_playwright.py` | L66 `audit_vietnamese_report(page, expected_pages=9)`; `render_multi_page_report` ghi PNG vào `rendered_pages/` không dọn file cũ |
| `exco_visual_review.py` | Ngưỡng L15–31; `review_exco_visuals(expected_slides=13)` L318–392; `check_pptx_structure(expected_slides=13)` L394–467; `record_pptx_check` L469+ |
| `generate_exco_report.py` | `prs.save(output_pptx)` L1644 (ghi trực tiếp); `_embed_pptx_fonts` L1653+; `tempfile` cho build tạm |
| `04_reports/2026-11/` | Có 13 PNG, 11 SVG chart_assets, 15 PNG plotly_charts, HTML/PPTX, review `.md/.json`; **còn** `*_ghost_fixed.html`, `*_master_candidate.html/.pptx`, 1 `.pptx` tên lỗi mã hóa; **không có** artifact CFA/VI nào |
| `03_audit_check/2026-11/preflight_check_2026-11.md` | Generated `2026-12-21 20:25:43`, ghi "Rendered 16:9 Exco vector PDF" (artifact hiện tại không còn PDF Exco) → preflight lệch với lần regenerate 2026-12-24 |
| `grep manifest\|sha256` trong `run.py`, `src/report/*.py` | Không có kết quả |
| Tìm `.env`, `*.pem`, `*.key` | Không có file nào |
| `git remote -v` | `origin https://github.com/nguyenquocminhtrading-design/DOAU.git` |

**Phạm vi thay đổi của audit này:** chỉ tạo file đánh giá này; không sửa source code, không sửa artifact, không thao tác git index/history.
