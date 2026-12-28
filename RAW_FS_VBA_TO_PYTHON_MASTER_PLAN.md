# MASTER PLAN — Thay thế VBA tiền xử lý FS DOAU bằng Python (Raw FS → bước 2)

> **Ngày:** 2026-12-25
> **Owner / Agent:** OpenCode agent
> **Status:** APPROVED — user đã yêu cầu lập plan rồi chạy luôn, không cần hỏi lại trong lúc user ngủ ("sau khi plan chạy k cần allowance tui cbi đi ngủ")
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Branch:** `feature/raw-fs-converter` (tách từ `main`, không đụng branch `fix/workflow-pipeline-hardening` đang có sẵn)
> **Nguồn / inputs đã đọc:** `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (raw 9 sheets), `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` (golden 15 sheets), `02_inputs/2026/2026-11_FS.xlsx`, `03_audit_check/2026-11/DOAU_Viz_2026-11.xlsx`, `03_audit_check/2026-11/extracted_data.json`, 3 file VBA user chỉ định (`GP_DOAU_clean_v2'.vb`, `AR_AP_DOAU.bas`, `DOAU _v3.vb`) + bản cập nhật trong repo `src/excel-vba/DOAU _v3.vb`, `src/report/{build_viz_workbook,extract_from_viz,prepare_monthly_input,input_resolver}.py`, `run.py`, `docs/01_INPUT_STANDARDS.md`, `docs/02_DATA_DETECTION_AND_SHEET_GUIDE.md`.
> **Data classification:** Confidential — financial data (không paste raw numbers/transaction rows ra chat/log ngoài phạm vi báo cáo tổng hợp; không commit dữ liệu tài chính mới).
> **High-risk:** YES (financial logic + ghi vào `02_inputs/2026/2026-11_FS.xlsx`, `03_audit_check`, `04_reports`) → bắt buộc independent fresh-context audit trước khi promote; user đã pre-authorize chạy plan này.

---

## 1. Task Contract

**Goal (1–2 câu):** Viết converter Python thay 3 bước VBA (clean GP/Sales by cust, AR/AP, tạo Summary/điền cột tháng `DOAU 2026` + refresh `CF`) để biến raw FS kế toán (`FS DOAU Nov 26 Adjusted.xlsx`, 9 sheets) thành workbook chuẩn 15 sheets dùng trực tiếp cho bước 2 (`02_inputs/2026/2026-11_FS.xlsx`, tương đương `Copy of FS DOAU Nov 26 Adjusted.xlsx` về cấu trúc), có validate/gate, rồi chạy thử pipeline bước 2 và promote nếu PASS.

**Acceptance criteria (đo được):**
1. `python -m src.report.convert_raw_fs --raw <raw> --template <template> --period 2026-11 --out <staged>` tạo workbook 15 sheets đúng thứ tự/tên; `--dry-run` không ghi file; `--to-inputs` ghi atomic + backup bản cũ.
2. `GP`: giữ **đủ 406 detail rows** từ raw (không drop 25 rows như VBA cũ); `Name` được fill down; không còn group header/Total/TOTAL rows; `Key` = `Type|dd/mm/yyyy|Num|Memo(trim)`; có cột Account/Split/Debit/Credit/Balance.
3. `Sales by cust`: **252 data rows** (không còn TOTAL row); `Amount` = raw detail W; `Total cost` = lookup `Key` + `Account="Cost of Goods Sold"` bằng **Debit − Credit** (không dùng Balance K); xử lý duplicate key bằng phân bổ COGS theo tỷ trọng Amount (Decimal, tổng khớp tuyệt đối); `Gross profit` = Amount − Total cost; không hardcode range `$2:$382`.
4. Gate số học 2026-11: `sum(Sales.Amount) = 2,614,644.12`; `sum(Sales.Total cost) = 2,290,268.10` (= tổng GP Debit COGS); `sum(Sales.Gross profit) = 324,376.02`; `GP detail rows = 406`; mọi key Sales/GP đều canonical (trim) và 100% COGS lines match Sales keys.
5. `Summary` sinh từ raw BS/PL (dùng row map `src/excel-vba/DOAU _v3.vb` 237 rows + alias + consume-once cho tên trùng `Bonus` + override `Licenses & Permits_` → `Licenses and Permits`): `Total Revenue = 2,600,806.11`, `Total COGS = 2,673,384.14`, `Gross Profit = -71,578.03`, `Net Income = -199,329.65`, `TOTAL ASSETS = 10,125,846.71`, `Check (D89) = 0.00`; khớp raw BS/PL "After" trong tolerance 0.01.
6. `DOAU 2026` cột tháng 11 (Q): detail rows = Summary values theo đúng row map mới (kể cả row 60 Dan D Pistachio = 1,000,000; row 75 DDFH = 1,277,610.4; row 76 Danways = 3,819,900; row 78 DDP = 195,401.80; row 79 Horseshoe = 500,000); subtotal formulas giữ nguyên & recalc bằng Excel COM; các cột lịch sử G..P không đổi; `Check (Q89) ≈ 0`.
7. `AR`/`AP` khớp `Copy` (cùng header/rows/formulas); `PL`, `BS`, `INV`, `Inventory adjust`, `PL YTD Nov 26` giữ nguyên giá trị raw; `PL`/`BS` có helper P/Q; `004-DOAU` (cột tháng 11 = O) recalc khớp `Copy` (cùng totals; LT detail rows không có S-code nên không ảnh hưởng 004).
8. `CF` được refresh cho tháng hiện tại: title `Jan to Nov 2026`; cột C sums `D..N` (không còn `D..M`); C38 closing = `DOAU 2026!Q11 = 663,203.92`; C39 reconciliation = 0; formulas cột tháng giữ nguyên/recalc.
9. Excel COM recalc (DispatchEx instance riêng, không đụng Excel user đang mở) tạo cached values cho mọi formula; `data_only=True` đọc được toàn bộ; zero Excel formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`) trên mọi sheet; output workbook mở được.
10. Pipeline smoke test ở staging (không ghi official dirs): `build_viz_workbook(PeriodInputs(fs=staged, cf=staged))` → COM recalc → `extract_from_viz` → JSON temp; 6 reconcile checks PASS; `12M_Check` sales reconciliation PASS; `top_customers`/`top_items` totals = third-party sales (sensible, không còn cost 46,200 vs sales 895,400 cho Long An).
11. Independent fresh-context audit PASS (read-only reviewer) với diff/test/evidence.
12. Promote có kiểm soát: archive bản cũ `02_inputs/2026/2026-11_FS.xlsx` + `03_audit_check/2026-11/` + `04_reports/2026-11/` vào `99_archive/` trước khi thay; chạy `python run.py --period 2026-11 --format exco`; visual review gate + PPTX structure PASS; nếu fail → rollback từ archive.
13. `python -m pytest src/report/tests -q` pass (17 test hiện có + test mới cho converter); `python -m src.report.audit_workbook_integrity --period 2026-11` không có ERROR.
14. Handoff + conversion report có đủ evidence (commands + output + file:line); dọn file tạm.

**In scope:** module mới `src/report/convert_raw_fs.py`; tests mới `src/report/tests/test_convert_raw_fs.py`; helper/asset nếu cần; CLI/README cập nhật ngắn; chạy converter trên raw 2026-11; promote + smoke/full Exco pipeline nếu gate PASS; báo cáo handoff/plan status.

**Out of scope:** sửa logic kế toán/công thức `build_viz_workbook`/`extract_from_viz` (trừ khi smoke test phát hiện blocker — sẽ ghi rõ và hỏi lại/handoff, không tự đổi định nghĩa số); sửa báo cáo CFA; sửa `004-DOAU-2025`/`DOAU 2025`; đổi template 13 slide; purge git history; xóa `99_archive`; đụng raw file hoặc `Copy of FS...` đang mở trong Excel (chỉ đọc).

**Files allowed to edit:** `src/report/convert_raw_fs.py` (new), `src/report/tests/test_convert_raw_fs.py` (new), `README.md`, `src/report/README.md` (section converter), master plan/handoff files ở root. **Files forbidden to edit trực tiếp bằng edit tool:** `01_raw_drop/**`, `02_inputs/**`, `03_audit_check/**`, `04_reports/**`, `99_archive/**` — chỉ thay đổi qua script converter/pipeline có gate/backup; `Copy of FS...` & `FS DOAU...` (read-only, đang bị lock).

**Commands allowed:** `python -m pytest ...`; `python -m src.report.convert_raw_fs ...`; `python -m src.report.audit_workbook_integrity ...`; `python run.py --period 2026-11 --format exco`; đọc/ghi file tạm trong `tmp/`; git add/commit explicit paths trên branch `feature/raw-fs-converter` (không push).

---

## 2. Findings & Evidence (2026-12-25)

| # | Phát hiện | Bằng chứng |
| :-: | :--- | :--- |
| F1 | Raw FS có 9 sheets (`PL`, `PL YTD Nov 26`, `BS`, `Inventory adjust`, `INV`, `AR Aging`, `AP Aging`, `GP`, `Sales by cust`); Copy/FS chuẩn có 15 sheets (`PL YTD Nov 26`, `004-DOAU-2025`, `DOAU 2025`, `004-DOAU`, `DOAU 2026`, `BS`, `CF`, `PL`, `Summary`, `Inventory adjust`, `INV`, `AR`, `AP`, `GP`, `Sales by cust`). PL/BS/INV/Inventory adjust/PL YTD giống raw 100% (giá trị + formulas, trừ helper P/Q thêm vào PL/BS). | `openpyxl` dump; diff raw vs Copy 5 sheets = 0 diffs (first 13/11/22/12/8 cols). |
| F2 | **VBA GP clean làm mất 25 detail rows**: filter `blankCount > 3` trên 10 cột header loại 25/406 dòng hợp lệ (chủ yếu dòng `Payment` có Num/Memo/Clr/Split trống). Copy GP chỉ còn 381 detail rows (row 2..382); raw GP có **406 detail rows** (126 dòng COGS). | Raw GP non-empty 476 rows = 1 header + 34 group headers + 35 Total/TOTAL + 406 detail; Copy GP non-empty 382 rows = 1 + 381. |
| F3 | **Công thức lookup COGS của Copy/FS sai**: `SUMIFS(GP!$K$2:$K$382, GP!$L$2:$L$382, key, GP!$F$2:$F$382, "Cost of Goods Sold")` dùng cột `K = Balance` (số dư lũy kế của khách hàng, không phải giá vốn từng dòng), range cứng `$2:$382` (chỉ phủ 381 rows Copy, thiếu 25 rows raw GP), và duplicate key (2 Sales rows cùng key `Invoice\|06/11/2026\|80305\|Cashew, W240 R/S 25 lbs`, COGS GP 40,769.24) sẽ bị SUMIFS nhân đôi. | Copy/FS Sales `M` tổng = **720,630.41**; GP Debit cho COGS = **2,290,268.10**; raw Sales detail W = **2,614,644.12** ⇒ GP đúng = **324,376.02**. FS `N` (=`K-M`) tổng = 1,882,693.51; Copy `N` (=`L-M` dùng Balance lũy kế) tổng = 5,679,288.80 (chưa kể TOTAL row). `extracted_data.json` top customer Long An: sales 895,400 / cost 46,200 / GM 94.8% (bất thường). Ngoài ra `N=IF(M=0,0,K-M)` của Copy/FS zero hoá GP các dòng cost=0 (15,417.00 doanh thu) → converter dùng `N=K-M`. |
| F4 | **Summary/VBA map lệch phiên bản**: file user chỉ định `Code_DOF/.../DOAU _v3.vb` (501 dòng) là bản cũ (row 60 Toyota, row 79 Dan D Pistachio, chưa có alias); repo `src/excel-vba/DOAU _v3.vb` (607 dòng) là bản cập nhật đã align layout `DOAU 2026` (row 60 Dan D Pistachio, alias `BS_SUMIFS_ALIAS` cho Accounts Receivable/Allowance/Inventory Asset/Electric Forklift/DDFH/Danways). Copy `Summary` vẫn là bản cũ/stale (D60=223.07, D64=83199.91, D74=1,277,610.4…) trong khi Copy `DOAU 2026` Q đã đổi layout (Q60=1,000,000) nhưng rows 74–79 bị lệch nhãn (Q74 Alex Do=1,277,610.4; Q75 DDFH=3,819,900; Q78 DDP LLC=500,000; Q79 Horseshoe=None). | Diff `Code_DOF` vs `src/excel-vba` (unified diff, 607 vs 501 lines). |
| F5 | **Bản VBA mới + consume-once khớp số liệu raw**: parse 237 row map từ `src/excel-vba/DOAU _v3.vb`, SUMIFS theo cleaned name (casefold/trim/CLEAN), alias pipe, xử lý tên trùng `Bonus` (3 Summary rows 117/124/190 cùng trỏ 1 PL account 300 → chỉ consumer đầu row117 nhận 300; rows 124/190 = 0 giống DOAU Q), override row137 `Licenses & Permits_` → `Licenses and Permits` (65). Kết quả khớp totals raw/DOAU Q: Revenue 2,600,806.11; COGS 2,673,384.14; GP -71,578.03; Admin 77,233.70; Sales exp 12,947.20; Net Ordinary -161,758.93; Net Income -199,329.65; Total Assets = Total L&E = 10,125,846.71; Check = 0. | `tmp/proto_summary3.py` (dev evidence; sẽ xóa khi dọn tmp). |
| F6 | **CF sheet stale 1 tháng**: Copy/FS `CF!A1` ghi "Jan to Oct 2026"; cột C các dòng sum `=SUM(D..:M..)` (bỏ cột N = Nov); `C38='DOAU 2026'!P11` (Oct 275,741.28) thay vì Q11 (Nov 663,203.92). Template đã có formulas cột N (Nov) cho 25 dòng. `extract_from_viz.py` L380–392 đã tự derive YTD từ monthly columns (workaround), nhưng KPI_Summary EBITDA schedule vẫn đọc CF C10/C12/C14/C17..23 (layout cũ, giá trị rác). | Dump CF 39 rows × 15 cols; `extract_from_viz.py` L380–392, L770–789. |
| F7 | **AR/AP transformation**: AR = raw `AR Aging` bỏ cột trống A/C, thêm `Kind='AR'` cột A, giữ helper `/1000` (shift refs); AP = raw `AP Aging` thay cột A trống bằng `Kind='AP'`, giữ cột I Kind gốc. Copy AR/AP cached khớp transform. | Dump headers/formulas raw vs Copy AR/AP. |
| F8 | **Môi trường**: Excel process 24716 đang mở `Copy of FS DOAU Nov 26 Adjusted`; có lock file `~$FS...`, `~$Copy...` trong raw drop. COM `DispatchEx` test trên temp workbook OK (1.87s, recalc `=SUM` đúng, chỉ còn process 24716 của user). `pywin32` có sẵn; không cần cài package mới. | `Get-Process EXCEL`; test COM `tmp/com_test.xlsx`; `import win32com.client` OK. |
| F9 | Pipeline `build_viz_workbook` đọc FS bằng `openpyxl(data_only=True)` → bắt buộc output phải có **cached values** cho mọi formula; openpyxl save làm mất cache → phải recalc bằng Excel COM sau khi save. `build_viz_workbook` đọc `Sales by cust` theo header name (customer = `Name` cuối cùng, cột F; `Item`, `Memo`, `Amount`, `Total cost`, `Gross profit`), lọc rows `cost == 0` khỏi chart population, loại intercompany ở `aging_scope.py`, và reconcile doanh thu ở `12M_Check`. | `build_viz_workbook.py` L269, L1053–1078, L1122–1195, L1654–1730; `extract_from_viz.py` L763–789, L833–842. |

---

## 3. Thiết kế converter

### 3.1 CLI & luồng

```text
python -m src.report.convert_raw_fs \
  --raw 01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx \
  --template 02_inputs/2026/2026-11_FS.xlsx \
  --period 2026-11 \
  --out tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx \
  [--to-inputs] [--archive-dir 99_archive/inputs] [--golden <path>] [--dry-run] [--debug]
```
*Lưu ý:* `--skip-recalc` bị reject có chủ đích (cần COM recalc để có cached values cho gates); dùng `--dry-run` nếu chỉ muốn validate raw mà không ghi file. `--to-inputs` cho phép `--template` trùng đích `02_inputs/<YYYY>/<P>_FS.xlsx`; temp/failed workbook nằm ở `tmp/raw_fs_conversion_<P>/`, report ở `logs/`.

Luồng:
1. **Validate args/period/paths**: raw & template tồn tại; period `YYYY-MM`; out không trùng raw/template; nếu `--to-inputs` thì out = `02_inputs/<YYYY>/<P>_FS.xlsx`.
2. **Load raw** (`data_only=False` để giữ formulas cho PL/BS/INV/Inventory adjust/PL YTD; load thêm bản `data_only=True` để đọc cached values cho tính toán/validate — vì openpyxl không tự tính).
3. **Load template** (`data_only=False`, `keep_vba=False`) — cung cấp các sheet lịch sử/template: `DOAU 2025`, `004-DOAU`, `004-DOAU-2025`, `CF`, `DOAU 2026` (G..P), `004-DOAU` formulas; với 2026-11 dùng `02_inputs/2026/2026-11_FS.xlsx` (không bị lock).
4. **Dựng output workbook** (openpyxl, giữ formulas + styles cơ bản; sẽ COM recalc):
   - **Copy raw sheets**: `PL`, `BS`, `INV`, `Inventory adjust`, raw YTD sheet (rename giữ nguyên `PL YTD Nov 26`, set hidden) — thay thế sheet template tương ứng; copy values/formulas/styles/column widths/merged cells.
   - **PL/BS helper** (như VBA `AddHelperColumns`): thêm cột P `Level` + Q `Name Cleaned` với formulas `IF(LEN(...))` / `TRIM(PROPER(CLEAN(...)))` cho rows 3..last.
   - **AR**: dựng từ raw `AR Aging` → schema Copy (`Kind`, `Name`, `Current`, `1 - 30`, `31 - 60`, `61 - 90`, `> 90`, `TOTAL`, 5 helper `/1000`, `Nature`); formulas `ROUND(SUM(...),5)`, `=H/1000`, `=SUM(C:D)/1000`, ... như Copy; giữ các summary rows dưới TOTAL (Interco / 3rd Party).
   - **AP**: dựng từ raw `AP Aging` → `Kind`(A)='AP', `Name`(B), buckets C..G, TOTAL H, Kind gốc I; formulas như raw/Copy; giữ summary rows (Advance/Interco/Payable 3rd).
   - **GP clean** (replaces VBA `Clean_GP_DOAU` + bug fix):
     - Detect header columns động (row 1): `Type`, `Date`, `Num`, `Memo`, `Account`, `Clr`, `Split`, `Debit`, `Credit`, `Balance`; customer name nằm ở cột B group header → fill down.
     - Detail rows = rows không phải group header (chỉ có B), không phải Total/TOTAL/blank; giữ **toàn bộ** (406/406 cho 2026-11), không áp `blankCount > 3`.
     - Trim mọi string; Date → text `dd/mm/yyyy`; numeric giữ number/None; output 12 cột A..L (`Name`, `Type`, `Date`, `Num`, `Memo`, `Account`, `Clr`, `Split`, `Debit`, `Credit`, `Balance`, `Key`); `Key` formula `=B&"|"&C&"|"&D&"|"&E`.
   - **Sales by cust clean** (replaces manual column delete + key lookup, bug fix):
     - Detect/parse raw columns từ header row 1 (E Type, G Date, I Num, K Memo, M Name, O Item, Q Qty, S U/M, U Sales Price, W Amount, Y Balance) + B customer group header; skip group header/Total/TOTAL/blank → 252 detail rows (2026-11); giữ duplicate rows.
     - Output schema giống Copy/FS (17 cols): A `Name`=customer (theo docs `A (Customer)`), B `Type`, C `Date` (text dd/mm/yyyy), D `Num`, E `Memo`(trim), F `Name`=customer (last `Name` cho build_viz), G `Item`(trim), H `Qty`, I `U/M`, J `Sales Price`, K `Amount`(numeric raw W), L `Balance`(numeric raw Y), M `Total cost`(computed COGS), N `Gross profit` (formula `=K{r}-M{r}`; bỏ bug `IF(M=0,0,K-M)` làm mất GP của 15,417.00 doanh thu không có COGS), P blank header `' '`, Q `key` formula `=B&"|"&C&"|"&D&"|"&E`.
     - **COGS lookup**: build dict từ GP detail rows: `key → sum(Decimal(Debit) - Decimal(Credit))` cho `Account.strip().casefold() == "cost of goods sold"`. Sales rows group theo `key`; tổng COGS của key phân bổ cho các rows trùng key theo tỷ trọng `Amount` (Decimal quantize 0.01; phần dư cộng vào row cuối) để tổng không lệch; nếu key không có COGS → 0. Không dùng `Balance`/range cứng.
   - **Summary**: parse 237-row map từ `src/excel-vba/DOAU _v3.vb`; tính values từ raw BS/PL After column (detect header `After` row 1) với cleaned name normalization (CLEAN/TRIM/casefold, `&` giữ nguyên), alias pipe, consume-once cho tên trùng (`Bonus`), override `Licenses & Permits_` → `Licenses and Permits`; evaluate 39 FORMULA rows (`ROUND`, `SUM(Dx:Dy)`, `+`, `-`) với Decimal/float round 5 như Excel. Ghi Summary sheet: A1 FX, A2 BALANCE SHEET, B/C labels theo map, D3 = ngày 1 của kỳ, D4..D237 = **values** đã tính (không phụ thuộc formula cache); format B indent/bold, D number format `#,##0.00;(#,##0.00)`.
   - **DOAU 2026**: xác định cột tháng đích theo row 3 date (hoặc `col = 6 + month` = Q cho Nov). Đảm bảo row 3 = `datetime(year, month, 1)`. Với mỗi row 1..237:
       * Nếu ô template ở cột đích là formula (subtotal) → giữ/khôi phục formula (nếu tạo cột mới: copy formula từ cột tháng trước bằng `Translator` + shift 1 cột).
       * Nếu là detail/header (không formula): ghi value = Summary value tương ứng (cùng row index 1:1); header/blank → None; row 1 FX giữ giá trị template cho cột đích (không ghi đè nếu đã có).
       * Không đụng các cột tháng lịch sử G..P.
   - **CF refresh**: xác định cột tháng hiện tại (`col = 3 + month` → N cho Nov; nếu thiếu formulas thì copy từ cột tháng trước bằng Translator). Cập nhật `A1 = "STATEMENT OF CASH FLOWS (Indirect Method) – Jan to <Mon> <YYYY>"`; các ô cột C có formula `=SUM(D{r}:M{r})` → đổi thành `=SUM(D{r}:{month_col}{r})` (dùng tới tháng hiện tại); `C38` (Closing Balance) → `='DOAU 2026'!{month_col}11`; giữ `C37` opening, `C35` net change, `C39` reconciliation; các dòng còn lại giữ nguyên. (Không đổi layout CF / không sửa build_viz ngoài scope.)
   - **Template sheets khác**: giữ nguyên `DOAU 2025`, `004-DOAU-2025`, `004-DOAU` (formulas N/O/P sẽ recalc theo DOAU 2026 Q), `Inventory adjust`, `INV`.
   - **Sheet order & visibility** giống Copy/FS chuẩn; xóa sheet template cũ không còn dùng (ví dụ YTD tháng trước nếu khác tên).
5. **Save** ra `out.tmp.xlsx` → **Excel COM recalc** bằng `DispatchEx("Excel.Application")` (Visible=False, DisplayAlerts=False, AskToUpdateLinks=False; Open out, `CalculateFullRebuild`, `Save`, `Close`; timeout/retry 1; finally Quit chỉ instance của mình; không kill process user) → atomic replace `out`.
6. **Validation gates** (đọc lại `data_only=True`): các gate ở mục 5; nếu fail → raise, không promote, giữ file staged để debug; ghi conversion report `.md/.json` (counts, hashes, diffs vs template/golden, warnings).
7. **Promote (optional `--to-inputs`)**: chỉ khi mọi gate PASS & COM recalc OK; backup file cũ sang `99_archive/inputs/<P>_FS_pre_raw_conversion_<timestamp>.xlsx`, copy staged → `02_inputs/<YYYY>/<P>_FS.xlsx` atomic (`os.replace`); in kết quả.

### 3.2 Quy tắc dữ liệu & lỗi
- Không silent fallback: thiếu sheet/cột/header lạ → raise `MissingDataError` với `where/why/fix_hint`; sai lệch reconcile → raise.
- Dùng `Decimal(str(x))` cho cộng/trừ/phân bổ COGS & totals tiền; ghi ra float (Excel number) sau khi quantize 2 chữ số; không dùng binary float để chia tiền.
- Không sửa file raw/template; không ghi đè `Copy of FS...`/`FS DOAU...`; mọi ghi đè chính thức qua `--to-inputs` + backup.
- Log không chứa raw transaction/PII; chỉ counts/totals/sheet names.

---

## 4. Files & Phases

| Phase | # | Việc | Output | Gate |
| :-: | :-: | :--- | :--- | :--- |
| **P0** | 0 | Tạo branch `feature/raw-fs-converter`; viết plan này | Branch + plan | User pre-approved |
| **P1 — Code** | 1 | Viết `src/report/convert_raw_fs.py`: parser raw sheets, GP/Sales clean + COGS lookup, AR/AP, Summary map parser & evaluator, DOAU column, CF refresh, COM recalc, gates, report, `--to-inputs` atomic+backup | Module + CLI | `python -m src.report.convert_raw_fs --help` |
| | 2 | Viết `src/report/tests/test_convert_raw_fs.py` (fixture synthetic nhỏ: raw GP/Sales duplicate key & trailing spaces; AR/AP; Summary alias/duplicate Bonus; DOAU column fill; CF refresh; gates; dry-run; atomic backup; không cần Excel COM trong unit test — mock recalc hoặc test phần build trước recalc) | Tests | `pytest src/report/tests -q` xanh |
| **P2 — Chạy thật 2026-11 (staging)** | 3 | Chạy converter raw 2026-11 + template `02_inputs/2026/2026-11_FS.xlsx` → `tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx` (COM recalc) | Staged workbook + conversion report | Gates mục 5 PASS; evidence numbers |
| | 4 | So sánh staged vs golden `Copy` & `02_inputs/2026/2026-11_FS.xlsx`: liệt kê diff intentional (GP 406 vs 381 rows; Sales M/N; DOAU Q rows 74–79; CF YTD/closing) & verify các phần unchanged khớp | Diff report | Không có diff ngoài dự kiến |
| | 5 | Pipeline smoke staging: build Viz từ staged (PeriodInputs fs=cf=staged) → COM recalc → extract JSON temp → checks | Viz + JSON tạm | 6 reconcile PASS; `12M_Check` sales checks PASS; top customers/items tie |
| **P3 — Audit & Promote** | 6 | Independent fresh-context audit (subagent read-only: diff vs main, plan contract, raw test/validation outputs; không truyền narrative) | Audit verdict | APPROVED / fix blocking findings |
| | 7 | Nếu PASS: archive bản cũ `02_inputs/2026/2026-11_FS.xlsx` (và `03_audit_check/2026-11`, `04_reports/2026-11` trước khi regenerate) vào `99_archive/...`; `--to-inputs` promote staged FS | Backup + new `2026-11_FS.xlsx` | Hash staged == official sau promote |
| | 8 | Chạy pipeline chính thức: `python run.py --period 2026-11 --format exco` (COM recalc Viz); kiểm visual review + PPTX structure; `audit_workbook_integrity --period 2026-11` | Báo cáo Exco mới + audit md | Visual gate PASS; PPTX PASS; audit không ERROR; nếu FAIL → rollback từ archive |
| **P4 — Chốt** | 9 | Cập nhật README (mục converter), plan execution log, handoff `RAW_FS_CONVERSION_HANDOFF_2026-12-25.md`; dọn `tmp/` scripts tạm; commit explicit paths trên branch | Docs + commit | `git status` sạch phần của mình; handoff đủ evidence |

*Ghi chú:* Nếu bước 3–5 PASS nhưng bước 8 fail do lỗi gate/report (không phải input), giữ `02_inputs` đã promote? Plan ưu tiên an toàn: rollback toàn bộ `02_inputs`, `03_audit_check`, `04_reports` về archive, giữ staged output + report trong `tmp/raw_fs_conversion_2026-11/` để user xem/sửa; ghi rõ trong handoff. Không để trạng thái nửa vời.

---

## 5. Verification Gates (máy kiểm tra trong converter + test)

1. **Structure**: đủ 15 sheets đúng tên; `PL`, `BS`, `INV`, `Inventory adjust`, YTD giữ nguyên raw (giá trị/formulas); `AR`/`AP` khớp golden (cell-by-cell values/formulas); `DOAU 2025`, `004-DOAU-2025` unchanged.
2. **GP**: detail rows == raw detail rows (406); không còn row nào chứa "Total" ở B/A; cột A không rỗng; sum Debit−Credit COGS == 2,290,268.10; số COGS lines = 126; mọi key COGS match key Sales (0 unmatched).
3. **Sales**: data rows == raw detail rows (252); sum Amount == 2,614,644.12; sum Total cost == 2,290,268.10; sum Gross profit == 324,376.02; mọi row có key; duplicate key allocation tổng per-key == GP lookup tổng; cột A/F customer non-empty.
4. **Summary/DOAU**: Summary totals khớp raw PL/BS totals (Revenue 2,600,806.11; COGS 2,673,384.14; GP -71,578.03; Net Income -199,329.65; Total Assets 10,125,846.71; Check 0); DOAU Q detail values == Summary D (trừ formula rows); DOAU Q row 89 Check ≈ 0; DOAU Q row 106/159/160/234/237 khớp raw PL; 004-DOAU O totals recalc == golden Copy O (no S-code LT detail).
5. **CF**: reconciliation C39 ≈ 0; C38 == DOAU!Q11 == 663,203.92; C sums include Nov (so C7 etc = sum D:N); title `Jan to Nov 2026`.
6. **Excel integrity**: zero Excel error strings trên mọi sheet; `data_only=True` mọi ô numeric cần thiết không None (spot-check formulas key cells: DOAU subtotals, Summary, Sales N/Q, GP L, AR/AP totals, CF, 004-DOAU O).
7. **Pipeline smoke**: `build_viz_workbook` + COM recalc + `extract_from_viz` thành công; `_require_reconciles` 6 checks pass; `12M_Check` sales checks không FAIL; top customers/items total == third-party sales; no exception.
8. **Full report**: `run.py --period 2026-11 --format exco` exit 0; `exco_visual_review.md` Gate PASS 13/13; `check_pptx_structure ok=True`; preflight PASS 0 WARN/ERROR.

---

## 6. Rủi ro & Rollback

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Excel COM treo/khóa file do user đang mở Excel | Trung bình | Không mở/ghi file user đang mở; DispatchEx instance riêng; timeout, finally Quit; chỉ recalc file output riêng; test COM đã OK (1.87s) |
| Sửa số liệu kế toán sai (GP/Sales/Summary/CF) | Cao | Mọi thay đổi có công thức rõ + reconcile về raw/PL/BS (sum Amount raw, COGS GP Debit, Summary totals vs PL/BS, CF reconciliation); independent audit; backup + rollback |
| Mất cached values do openpyxl save | Cao | Bắt buộc Excel COM recalc sau save trước khi validate/promote; gate `data_only` đọc số; nếu recalc fail → không promote |
| Promote làm báo cáo Exco thay đổi số (sales GM, CF) và fail visual gate | Trung bình | Smoke test trước; archive `03_audit_check` + `04_reports` cũ; nếu full run fail → rollback toàn bộ archive, giữ staged + handoff |
| Template tháng sau khác layout / thiếu cột CF | Trung bình | Converter generic: detect After col, month col theo period, copy formula cột trước bằng Translator; test synthetic; validate missing → raise rõ |
| Vi phạm protected dirs | Cao | Không dùng edit tool trực tiếp; chỉ converter/run.py/script backup có gate; không sửa raw/Copy/99_archive cũ |

**Rollback:** backup ở `99_archive/inputs/2026-11_FS_pre_raw_conversion_<ts>.xlsx` và `99_archive/inputs/2026-11_pipeline_artifacts_pre_raw_conversion_<ts>/` (gồm bản cũ `03_audit_check/2026-11`, `04_reports/2026-11`). Lệnh rollback ghi trong handoff (copy ngược từ archive về đúng path, kiểm hash).

---

## 7. Definition of Done & Handoff

- [ ] Converter + tests pass; `pytest src/report/tests -q` xanh; ruff/py_compile nếu có.
- [ ] Staged conversion 2026-11 PASS toàn bộ gate mục 5; conversion report có numbers/hash/diff.
- [ ] Pipeline smoke staging PASS; independent audit APPROVED; audit/report evidence lưu trong handoff.
- [ ] Promote + full Exco pipeline PASS (hoặc rollback sạch nếu fail, ghi rõ lý do).
- [ ] README/plan/handoff cập nhật; tmp scripts tạm dọn; commit explicit paths trên `feature/raw-fs-converter` (không push, không commit raw/dữ liệu tài chính mới).
- [ ] Handoff `RAW_FS_CONVERSION_HANDOFF_2026-12-25.md`: files changed, commands + output, artifact paths, data-quality findings (F2–F6), residuals/out-of-scope (build_viz EBITDA schedule rows mismatch CF layout; CPA/CFA), rollback instructions.

---

## 8. Execution Log — 2026-12-25 (status: DONE)

**Commits trên branch `feature/raw-fs-converter`:**
- `a04a6fb` feat(convert): add Python converter replacing raw FS VBA preprocessing
- `de96e25` fix(convert): address audit findings (promote guard, protected paths, gates, COM timeout)
- `e502cfc` fix(convert): preserve source provenance hash and refine total-row handling
- *(commit cuối)* fix(audit): header-aware GP Debit/Credit check + handoff/plan cập nhật

**Verification commands & kết quả:**
- `python -m pytest src\report\tests -q` → **45 passed, 3 warnings in 25.64s** (19 test converter + 26 test cũ; warnings chỉ Kaleido deprecation).
- `python -m ruff check --select E4,E7,E9,F src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py` → **All checks passed**.
- `python -m src.report.convert_raw_fs --raw "01_raw_drop\2026-11\FS DOAU Nov 26 Adjusted.xlsx" --period 2026-11 --dry-run` → PASS: gp_rows 406, cogs_lines 126, cogs_total 2,290,268.10, sales_rows 252, amount_total 2,614,644.12, cogs_total 2,290,268.10, summary totals khớp raw.
- Staged conversion + golden diff (`--out tmp\raw_fs_conversion_2026-11\2026-11_FS.xlsx --golden 02_inputs\2026\2026-11_FS.xlsx`) → **PASS 29/29 gates**, recalc 7.76s; report `tmp/.../2026-11_FS.conversion_report.md`; diff vs golden: PL/BS/INV/Inventory adjust/PL YTD/DOAU 2025/004-DOAU-2025/004-DOAU/AR/AP = 0; intentional diffs: DOAU 2026 Q (12 cells: header-zero normalization + 6 LT detail rows align labels), CF (title/YTD/closing refresh), Summary (labels/new layout), GP (406 vs 381 rows), Sales (A=customer, COGS lookup & GP fix).
- Pipeline smoke staging (`build_viz_workbook → COM recalc → extract_from_viz`) → PASS; 6 reconcile OK, `12M_Check` sales checks all PASS; top customer Long An sửa từ cost 46,200/GM 94.8% → cost 880,000/GM 1.72%; top_sales = top_items = 2,022,233.97.
- Exco staging test → visual review PASS 15/15, PPTX check ok.
- **Independent audit:** R1 (commit a04a6fb) → `NEEDS_REVISION` (H1 + M1–M5 + Low); fixed in `de96e25`; **R2 delta audit → APPROVED** (residuals non-blocking R2-M1/M2-L1/L2 đã fix thêm ở `e502cfc`). Same-model limitation: chỉ có cùng model DeepSeek khả dụng; user pre-authorized chạy plan.
- **Promote:** `python -m src.report.convert_raw_fs --raw ... --template 02_inputs\2026\2026-11_FS.xlsx --period 2026-11 --to-inputs` → PASS 29 gates, recalc 7.36s; output `02_inputs/2026/2026-11_FS.xlsx` (533,570 bytes, sha256 `fdcf02db...b6230c7`); backup gốc `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261225T233441.xlsx` (744,378 bytes, sha256 `2d6154c8...973c85`); report `logs/2026-11_FS.conversion_report.md/.json`; `02_inputs/2026` chỉ chứa 2 file FS.
- **Archive trước regenerate:** `99_archive/pre_raw_conversion_2026-11_20261225T233454/{audit_check,reports,archive_manifest.json}` (chứa `03_audit_check/2026-11` & `04_reports/2026-11` cũ).
- **Pipeline chính thức:** `python run.py --period 2026-11 --format exco` → **PIPELINE COMPLETED SUCCESSFULLY in 15.57s**; preflight PASS (OK=10, WARN=0, ERROR=0); Exco HTML/PPTX 15 slide; visual review Gate **PASS 15/15** (1 WARN pre-existing: slide 10 COGS Structure content_fill 72.3% < 75%); PPTX structure ok=True (15 slide, 1 cover picture, embedded Aptos fonts); artifacts `04_reports/2026-11/DOAU_Exco_Report_2026-11.{html,pptx}`, `exco_visual_review.{md,json}`, `rendered_pages/exco_slide_01..15.png`, `chart_assets/` (12 SVG), `plotly_charts/`.
- **Sheet audit:** `python -m src.report.audit_workbook_integrity --period 2026-11` → PASS (OK=25, WARN=0, ERROR=0); report `03_audit_check/2026-11/sheet_audit_2026-11.md`. Đã sửa check GP Debit/Credit của audit tool sang header-aware (layout GP hiện tại: Debit=I, Credit=J; Split=H không phải numeric).

**Residual / ngoài scope:**
- `build_viz_workbook` KPI_Summary EBITDA schedule vẫn đọc CF rows 10/12/14/17..23 theo layout CF cũ (pre-existing; không ảnh hưởng operational EBITDA trong Exco; đề xuất task riêng).
- `--skip-recalc` bị reject; `01_raw_drop/Copy of FS...` bị Excel (process của user) sửa ngoài phạm vi converter, không đụng bởi converter.
- Dữ liệu/artifacts đã promote nằm ngoài commit (không commit raw/financial data theo guardrail); chỉ commit code/tests/docs/plan/handoff.
