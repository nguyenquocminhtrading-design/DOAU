# MASTER PLAN — Dọn khoảng trắng GP / Sales by cust + công thức Excel audit (Occurrence, Key, Total cost) cho raw & phase 2

> **Ngày:** 2026-12-26
> **Owner / Agent:** OpenCode agent
> **Status:** **DONE — 2026-12-26: user đã duyệt “chạy plan”; đã flatten raw, promote `02_inputs` (44/44 gates), chạy lại Exco + sheet audit PASS, rebuild check workbook, independent audit R1/R2 (findings fixed), handoff/commit.**
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Branch / base:** `feature/raw-fs-converter` (base commit `e54dbdc`)
> **Plan/handoff liên quan:** `RAW_FS_UNIQUE_KEY_PLAN.md`, `RAW_FS_UNIQUE_KEY_HANDOFF_2026-12-26.md`, `CLEANUP_FORMULA_AUDIT_HANDOFF_2026-12-26.md`
> **Người duyệt:** User đã duyệt “chạy plan” sau khi chốt Q1–Q8 (Q5 = 5A) — 2026-12-26.
> **Quyết định user đã chốt (2026-12-26):**
> - **Q1 = Option A:** clean/flatten **cả raw + phase 2** GP / Sales by cust về cùng layout sạch 12/16 cột; backup raw trước.
> - **Q2:** blank cells nghiệp vụ **giữ trống**; không điền placeholder/0.
> - **Q3:** bỏ **toàn bộ Total/group/total rows** và helper cũ (`Y`, `A`, `Z`, `AA–AD`, spacer cols) khi flatten raw; **thêm cột Key formula vào raw luôn**.
> - **Q4 (diễn giải theo Q3 “bỏ total rows”):** bỏ luôn total row 254 của `Sales by cust` ở cả raw và phase 2; chỉ còn detail rows liền mạch. *(Nếu ý bạn muốn giữ riêng row 254, báo lại trước khi chạy.)*
> - **Q5 = 5A (ĐÃ THỐNG NHẤT):** Total cost dùng **`SUMIFS` Debit-only exact-key duy nhất**: `=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)` (vì lọc COGS thì chỉ có Debit — 126/126 dòng COGS 2026-11 Credit trống/0); thêm gate `gp.cogs_credit_zero` bắt buộc mọi dòng GP COGS có Credit = 0/blank, nếu khác → FAIL để xử lý (không silent). Key đã gồm `#Occurrence` nên mỗi row unique → `SUMIFS` trả đúng 1 dòng GP COGS cho case 1:1/G=0 (kể cả 80305 #1/#2); case `S=1, G>1` converter **raise `MissingDataError`** (không fallback). Dữ liệu 2026-11 rà soát: **0 case `S=1,G>1`**, chỉ có 1 nhóm trùng 80305 (`S=2,G=2`).
> - **Q6:** thêm `Key`/`key` formula vào **raw** (cùng schema với phase 2).
> - **Q7:** giữ công thức Gross profit `=Amount - Total cost` bình thường ở cả raw và phase 2.
> - **Occurrence:** `SUMPRODUCT` phải **kéo/fill-down được** (test Excel COM AutoFill) — mục 1.1 #4, 3.2, 6 #5.
> - **Audit:** tối đa **1–2 lần** (R1 full; R2 delta chỉ khi cần fix blocking; không thêm reviewer/panel).
> **Data classification:** Confidential — financial data (không commit dữ liệu tài chính mới; không đưa raw transaction/PII ra ngoài workspace)
> **High-risk:** **YES** — thay đổi layout bảng kế toán GP / Sales by cust trong raw (`01_raw_drop/**`) và input chuẩn (`02_inputs/**`), thay static value bằng công thức Excel (Key, Occurrence, Total cost), promote lại `02_inputs`, regenerate `03_audit_check` / `04_reports`.

---

## 1. Mục tiêu & yêu cầu mới của user

User yêu cầu:
1. **Dọn sạch khoảng trắng** ở `Sales by cust` và `GP` trước khi chạy công thức: bỏ blank column / blank row / các dòng không phải detail (group header, Total/TOTAL) để bảng phẳng, liền mạch, dễ kéo công thức.
2. **Chỉnh lại công thức để kéo được** (fill-down) trên vùng dữ liệu liền mạch, không bị lỗi do blank row/blank column.
3. **Thêm công thức Excel cho cột Key và cột Total cost** (thay vì static value) để audit trực tiếp trong file.
4. Công thức phải nằm ở **cả 2 file**:
   - Raw: `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`
   - Phase 2: `02_inputs/2026/2026-11_FS.xlsx`
5. **Lập master plan trước khi chạy** — file này.

### 1.1 Acceptance criteria (đo được)

1. **Cleaned layout phase 2 (`02_inputs/2026/2026-11_FS.xlsx`):**
   - `GP`: 406 detail rows liền mạch (rows 2..407), không blank row, không blank column; bỏ cột `Clr` rỗng; cột còn lại: `Name, Type, Date, Num, Memo, Account, Split, Debit, Credit, Balance, Key, Occurrence` (12 cột).
   - `Sales by cust`: 252 detail rows liền mạch (rows 2..253), **không còn total row 254** (theo Q3/Q4 “bỏ total rows”; tổng vẫn được kiểm tra bằng gates/Summary/check workbook); bỏ 2 cột rỗng `O`, `P`; cột còn lại: `Name, Type, Date, Num, Memo, Name, Item, Qty, U/M, Sales Price, Amount, Balance, Total cost, Gross profit, key, Occurrence` (16 cột).
   - Không xóa/fabricate dữ liệu detail; các ô trống nghiệp vụ (Payment Num/Memo, U/M…) giữ trống đúng bản chất, công thức xử lý blank.
2. **Cleaned layout raw (`01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`)** — **ĐÃ CHỐT Option A**:
   - `GP` flatten 406 detail rows liền mạch, fill-down `Name` từ group header trước khi bỏ group row; bỏ 69 non-detail rows (group header/Total/TOTAL), bỏ các cột spacer rỗng và helper cũ (`Y`); normalize Date về text `dd/mm/yyyy` giống phase 2; giữ đủ giá trị Debit/Credit/Balance/Account/Split/Name/Type/Num/Memo; thêm cột `Key` (K) + `Occurrence` (L) formula.
   - `Sales by cust` flatten 252 detail rows liền mạch, **bỏ total row 254** cùng 67 non-detail rows và cột spacer/scratch/helper cũ (`A`,`Z`,`AA–AD`); thêm `Total cost` (SUMIFS), `Gross profit` formula, `key` formula, `Occurrence` formula cùng schema 16 cột với phase 2.
   - Các sheet khác (PL, PL YTD, BS, INV, Inventory adjust, AR Aging, AP Aging) giữ nguyên 100%; backup raw trước khi sửa.
3. **Công thức Excel trong cả raw và phase 2:**
   - `Occurrence` (GP + Sales): công thức `SUMPRODUCT` đếm theo thứ tự dòng detail; điền được cho mọi detail row (cùng một mẫu công thức, kéo fill-down từ row 2 đến row cuối cho kết quả đúng); cached values đầy đủ sau Excel COM recalc.
   - `Key` (GP + Sales): công thức ghép `Type|Date|Num|Memo|Account|#Occurrence` (GP) / `Type|Date|Num|Memo|Cost of Goods Sold|#Occurrence` (Sales), tham chiếu trực tiếp cột Occurrence; unique 406/406 GP, 252/252 Sales.
   - `Total cost` (Sales): **bắt buộc dùng công thức exact-key `SUMIFS` Debit-only** `=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)` (user chốt Q5 = 5A; COGS chỉ có Debit: 126/126 dòng Credit trống/0); thêm gate `gp.cogs_credit_zero` yêu cầu Credit của mọi dòng GP COGS = 0/blank, nếu khác → FAIL (không silent). Key đã gồm `#Occurrence` nên mỗi row unique → `SUMIFS` đúng cho 1:1 (kể cả 80305 34,045.30 / 6,723.94) và G=0 → 0; case `S=1, G>1` converter **raise `MissingDataError`** (không fallback). Không dùng static value / công thức ngoài SUMIFS cho cột này.
   - `Gross profit` (Sales): giữ `=Amount - Total cost` dạng công thức.
   - Không có `#REF!`, `#VALUE!`, `#NAME?`, `#DIV/0!`; mọi ô công thức có cached values sau recalc.
4. **Fill/drag test (Occurrence + Key + Total cost + Gross profit):**
   - **Occurrence `SUMPRODUCT` phải kéo được:** copy công thức ô đầu (GP `L2`, Sales `P2`; raw tương tự nếu Option A) và fill/drag xuống toàn bộ detail rows (GP `L2:L407`, Sales `P2:P253`) bằng Excel COM (`AutoFill`/copy-paste range) → mọi detail row có đúng pattern `SUMPRODUCT`, cached values khớp Python; không lệch do blank row/blank column.
   - Key/Total cost/Gross profit cũng kéo fill-down được trên cùng vùng detail; kết quả từng dòng khớp giá trị Python/gates.
   - **Blank cells nghiệp vụ giữ nguyên trống** (user chốt) — công thức có guard/SUMIFS xử lý blank, không điền placeholder.
5. **Số liệu không đổi so với hiện tại:** GP 406 / COGS 126 / COGS 2,290,268.10; Sales 252 / Amount 2,614,644.12 / Total cost 2,290,268.10 / Gross profit 324,376.02; 80305 cost/GP đúng 34,045.30/5,954.70 và 6,723.94/879.81; Summary/DOAU/CF/AR/AP/004-DOAU/DOAU 2025/004-DOAU-2025 unchanged; pipeline `extracted_data` diff = 0 (non-metadata).
6. **Gates + tests:** gates mới kiểm tra layout sạch, formula presence, formula cached values, formula result == Python expected, key unique, cogs match, tổng detail rows (Amount/Total cost/Gross profit); unit tests cập nhật; `pytest` toàn bộ pass, ruff pass; staged/staging smoke PASS.
7. **Audit + promote + end-to-end:** independent fresh-context audit **tối đa 1–2 lần** (R1 full; chỉ R2 delta nếu R1 có blocking finding cần fix; không chạy thêm reviewer/panel ngoài 1–2 lần — user chốt) trước khi promote; promote `02_inputs` có backup; chạy lại `run.py --period 2026-11 --format exco` + `audit_workbook_integrity --period 2026-11`; check workbook `output/OCCURRENCE_CHECK_2026-11.xlsx` cập nhật theo layout sạch; handoff/plan cập nhật.

### 1.2 In scope / Out of scope

**In scope:**
- `src/report/convert_raw_fs.py`, `src/report/tests/test_convert_raw_fs.py`, `tools/annotate_raw_duplicate_columns.py` (hoặc script flatten raw mới nếu cần).
- Raw `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (chỉ GP + Sales by cust; có backup + verify).
- `02_inputs/2026/2026-11_FS.xlsx` (regenerate + promote có backup).
- `03_audit_check/2026-11/**`, `04_reports/2026-11/**` (regenerate sau promote; archive bản cũ trước).
- `output/OCCURRENCE_CHECK_2026-11.xlsx` (rebuild check workbook).
- Docs/plan/handoff liên quan.

**Out of scope:**
- Sửa `Copy of FS DOAU Nov 26 Adjusted.xlsx` (file copy user/Excel sửa ngoài phạm vi).
- Sửa các sheet raw khác (`PL`, `BS`, `INV`, `AR Aging`, `AP Aging`, `Inventory adjust`, `PL YTD`).
- Thay đổi logic kế toán/nghiệp vụ hay sửa số liệu raw (chỉ cleanup layout + formulas; mọi giá trị detail phải bảo toàn).
- Sửa template Exco/CFA ngoài phạm vi; task pre-existing `build_viz` EBITDA schedule vẫn backlog riêng.

### 1.3 Files allowed / forbidden

| Nhóm | Đường dẫn | Quy tắc |
| :--- | :--- | :--- |
| Code/test | `src/report/convert_raw_fs.py`, `src/report/tests/test_convert_raw_fs.py`, `tools/annotate_raw_duplicate_columns.py` (hoặc script mới `tools/flatten_raw_gp_sales.py`) | Sửa trực tiếp; commit explicit paths |
| Plan/docs | `CLEANUP_FORMULA_AUDIT_MASTER_PLAN.md`, `RAW_FS_UNIQUE_KEY_PLAN.md`, `RAW_FS_UNIQUE_KEY_HANDOFF_2026-12-26.md` | Cập nhật sau khi user duyệt/hoàn tất |
| Raw | `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` | **Không edit tool trực tiếp**; chỉ qua script có backup + verify; backup bắt buộc |
| Input | `02_inputs/2026/2026-11_FS.xlsx` | Chỉ qua converter `--to-inputs` + backup |
| Audit/report | `03_audit_check/2026-11/**`, `04_reports/2026-11/**` | Chỉ qua `run.py`/audit tool + archive trước |
| Archive | `99_archive/**` | Chỉ ghi backup/archive, không xóa bản cũ |
| Forbidden | `Copy of FS...`, `.env`, secrets, dữ liệu tháng khác | Không đụng |

### 1.4 Commands allowed (dự kiến khi được duyệt)

```powershell
python tools/annotate_raw_duplicate_columns.py --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --backup-dir "99_archive/inputs" [--force]
python -m src.report.convert_raw_fs --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --period 2026-11 --dry-run
python -m src.report.convert_raw_fs --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --template "02_inputs/2026/2026-11_FS.xlsx" --period 2026-11 --out "tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx" --golden "02_inputs/2026/2026-11_FS.xlsx"
python -m pytest src/report/tests/test_convert_raw_fs.py -q
python -m pytest src/report/tests -q
python -m ruff check --select E4,E7,E9,F src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py tools/annotate_raw_duplicate_columns.py
python -m src.report.convert_raw_fs --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --template "02_inputs/2026/2026-11_FS.xlsx" --period 2026-11 --to-inputs
python run.py --period 2026-11 --format exco
python -m src.report.audit_workbook_integrity --period 2026-11
```

---

## 2. Hiện trạng & bằng chứng (read-only 2026-12-26)

### 2.1 Phase 2 `02_inputs/2026/2026-11_FS.xlsx` (sha256 `6b2ebcae...148909f`, 395,513 bytes)

| Sheet | Kích thước | Blank row | Blank column | Blank cells trong detail rows | Cột công thức hiện tại |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `GP` | 407 rows × 13 cols (header + 406 detail) | 0 | **`G` (Clr) rỗng 100%** | `D`=25 (Num), `E`=25 (Memo) ở Payment rows; `G`=406 (Clr); `I`=252 (Debit ở rows không COGS); `J`=154 (Credit) | `M` Occurrence = SUMPRODUCT (đã có); `L` Key = **static** (chưa phải formula) |
| `Sales by cust` | 254 rows × 18 cols (header + 252 detail + total row 254) | 0 | **`O`, `P` (header `' '`) rỗng 100%** | `I`=113 (U/M); `O`=252; `P`=252 | `R` Occurrence = SUMPRODUCT (đã có); `Q` key = **static**; `M` Total cost = **static**; `N` Gross profit = `=K-M` |

- Total row 254: `K254=SUM(K2:K253)`, `M254=SUM(M2:M253)`, `N254=SUM(N2:N253)`; cached values 2,614,644.12 / 2,290,268.10 / 324,376.02.
- `GP!M` & `Sales!R` hiện có công thức `SUMPRODUCT` + cached values tốt; nhưng bảng còn cột rỗng và Key/Total cost vẫn là static value.

### 2.2 Raw `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` (sha256 `fa12c897...bdcd4b`, 269,925 bytes)

| Sheet | Kích thước | Non-detail rows | Blank columns (all rỗng) | Blank cells detail | Formula hiện tại |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `GP` | 476 rows × 26 cols | **69** (group header + Total/TOTAL) | `C,D,F,H,J,L,N,O,P,R,T,V,X` (13 cột) | Num/Memo blank 25 Payment rows; Debit/Credit sparse; Clr blank | `Z` Occurrence = SUMPRODUCT; helper cũ `Y` = `G&I&K` chỉ 126 dòng COGS; chưa có Key formula thống nhất |
| `Sales by cust` | 320 rows × 31 cols | **67** (group header + Total/TOTAL) | `C,D,F,H,J,L,N,P,R,T,V,X` (12 cột) | U/M blank 113; helper AA-AD scratch rỗng gần hết | `AE` Occurrence = SUMPRODUCT; helper cũ `A`/`Z` (`Z` COGS formula cũ) |

- Raw đang bị chia khối bởi group header/Total rows + cột spacer 2-col của QuickBooks → công thức không nằm trên một vùng liền mạch, khó kéo fill-down và khó đối chiếu trực tiếp với phase 2.
- Backup raw gốc: `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_annotation_20261226T100838.xlsx` (sha `9690302b...eef1cf12`); backup raw trước annotate hiện tại: `...pre_annotation_20261226T101257.xlsx` (sha `b431c44e...`).

### 2.3 Check workbook `output/OCCURRENCE_CHECK_2026-11.xlsx`

- Đã có `Check_GP` (406 rows), `Check_Sales` (252 rows), `Summary`; tất cả 406/406 và 252/252 MATCH occurrence, key; MISMATCH=0. Sẽ rebuild theo layout sạch sau khi duyệt Option.

---

## 3. Thiết kế đề xuất (Option A — khuyến nghị: clean cả raw + phase 2, align schema)

### 3.1 Layout sạch mục tiêu cho cả raw và phase 2

**`GP` (12 cột):**

| Cột | Header | Nguồn / xử lý |
| :---: | :--- | :--- |
| A | Name | Raw: fill-down từ group header trước khi bỏ group rows; phase 2 giữ nguyên |
| B | Type | Giữ nguyên |
| C | Date | Text `dd/mm/yyyy` (normalize raw datetime → text) |
| D | Num | Giữ nguyên (blank giữ blank ở Payment rows) |
| E | Memo | Giữ nguyên (blank giữ blank) |
| F | Account | Giữ nguyên |
| G | Split | Giữ nguyên |
| H | Debit | Giữ nguyên giá trị |
| I | Credit | Giữ nguyên giá trị |
| J | Balance | Giữ nguyên giá trị |
| K | **Key** | **Công thức** (mục 3.3) |
| L | **Occurrence** | **Công thức** (mục 3.2) |

*Bỏ:* cột `Clr` rỗng (phase 2), toàn bộ spacer cols & helper cũ (raw), 69 non-detail rows (raw).

**`Sales by cust` (16 cột):**

| Cột | Header | Nguồn / xử lý |
| :---: | :--- | :--- |
| A | Name | Giữ nguyên |
| B | Type | Giữ nguyên |
| C | Date | Text `dd/mm/yyyy` |
| D | Num | Giữ nguyên |
| E | Memo | Giữ nguyên |
| F | Name | Giữ nguyên |
| G | Item | Giữ nguyên |
| H | Qty | Giữ nguyên |
| I | U/M | Giữ nguyên (blank giữ blank) |
| J | Sales Price | Giữ nguyên |
| K | Amount | Giữ nguyên |
| L | Balance | Giữ nguyên |
| M | **Total cost** | **Công thức SUMIFS Debit-only** (mục 3.3; gate `gp.cogs_credit_zero`) |
| N | Gross profit | **Công thức** `=K{r}-M{r}` |
| O | **key** | **Công thức** (mục 3.3) |
| P | **Occurrence** | **Công thức** (mục 3.2) |

*Bỏ:* cột `O`, `P` rỗng cũ (phase 2); cột spacer + scratch AA–AD/helper `A`,`Z` (raw); 67 non-detail rows (raw). **Bỏ total row 254 ở cả raw và phase 2** (Q3/Q4 “bỏ total rows”); tổng K/M/N được kiểm tra bằng gates/Summary/check workbook, không đặt trong sheet detail.

### 3.2 Công thức `Occurrence` (kéo fill-down được, áp dụng cho mọi detail row 2..N liền mạch)

**GP** (ô L2, fill-down tới L407):
```excel
=IF(OR($B2="",$F2=""),"",SUMPRODUCT(--($B$2:$B2=$B2),--($C$2:$C2=$C2),--($D$2:$D2=$D2),--($E$2:$E2=$E2),--($F$2:$F2=$F2)))
```

**Sales by cust** (ô P2, fill-down tới P253; không còn row 254):
```excel
=IF(OR($B2="",$C2=""),"",SUMPRODUCT(--($B$2:$B2=$B2),--($C$2:$C2=$C2),--($D$2:$D2=$D2),--($E$2:$E2=$E2)))
```
- Cùng một mẫu công thức cho tất cả detail row; **kéo/fill-down được**: copy công thức ô đầu (GP `L2` → `L2:L407`, Sales `P2` → `P2:P253`; raw tương tự nếu Option A) và fill xuống; tất cả detail rows phải giữ đúng pattern `SUMPRODUCT` + cached values khớp Python. Sẽ test bằng Excel COM `AutoFill`/range copy, không chỉ test công thức đơn lẻ.
- Dùng `SUMPRODUCT` thay `COUNTIFS` để xử lý đúng blank cells (Payment Num/Memo) và không bị wildcard `*`/`?` trong Memo.
- **Blank cells nghiệp vụ giữ nguyên trống** (user chốt); guard `IF(OR(...))` đảm bảo ô trống không làm lỗi công thức; không điền placeholder/0.

### 3.3 Công thức `Key`, `Total cost`, `Gross profit`

**GP Key** (ô K2, fill-down tới K407):
```excel
=B2&"|"&C2&"|"&D2&"|"&E2&"|"&IF(F2="","No Account",F2)&"|#"&L2
```

**Sales key** (ô O2, fill-down tới O253):
```excel
=B2&"|"&C2&"|"&D2&"|"&E2&"|Cost of Goods Sold|#"&P2
```

**Sales Total cost** (ô M2, fill-down tới M253) — **dùng `SUMIFS` Debit-only** (user chốt Q5 = 5A; lọc COGS chỉ có Debit — 126/126 dòng COGS 2026-11 Credit trống/0); với Key đã gồm `#Occurrence`, mỗi Key là **unique** → `SUMIFS` theo Key trả đúng 1 dòng GP COGS cho case 1:1 (kể cả 80305 #1/#2) và G=0 → 0:
```excel
=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)
```
- Trong đó `GP!H` = Debit (sau cleanup), `GP!K` = Key sau cleanup (unique); `GP!I` = Credit vẫn giữ trong layout GP để đối chiếu nhưng **không đưa vào công thức Total cost**.
- `G=0` (không có COGS) → SUMIFS trả 0 → Total cost = 0.
- **Gate bảo vệ:** `gp.cogs_credit_zero` — mọi dòng GP COGS phải có Credit = 0/blank; nếu có Credit khác 0 → gate FAIL (không silent ra số sai) và khi đó phải bổ sung `-SUMIFS(GP!$I$2:$I$407,GP!$K$2:$K$407,$O2)` hoặc xử lý tay. 2026-11 đã verify 126/126 dòng COGS Credit trống/0.
- **Q5 = 5A (ĐÃ THỐNG NHẤT):** dùng **duy nhất công thức exact-key `SUMIFS` Debit-only** cho mọi Sales row; đổi rule converter: **`S=1, G>1` raise `MissingDataError`** (không tự cộng/không fallback) vì Key occurrence không còn unique 1:1; dữ liệu 2026-11 không có case này (chỉ 80305 2↔2; 124 base key 1↔1; 126 base key G=0).
- `S>1, G!=S` vẫn raise `MissingDataError` từ converter, không đoán.

**Sales Gross profit** (ô N2, fill-down tới N253):
```excel
=K2-M2
```

**Raw formulas:** Sau khi flatten raw về cùng layout 12/16 cột, raw GP/Sales dùng **cùng công thức** như trên (raw GP Key tham chiếu cột L Occurrence và F Account; raw Sales Total cost tham chiếu raw GP H/I/K; raw Sales key tham chiếu P Occurrence). Raw không còn group header/Total rows nên công thức chạy liền mạch rows 2..và fill-down được.

### 3.4 Quy tắc cleanup dữ liệu (không làm sai số)

- **Raw GP:** xác định 406 detail rows theo logic hiện tại (có Type/Date/Num/Memo/Account; bỏ TOTAL row & group header); `Name` fill-down từ group header gần nhất; map từng detail row gốc → dòng mới; verify 1:1 tất cả giá trị gốc (Name, Type, Date, Num, Memo, Account, Split, Debit, Credit, Balance) khớp backup; bỏ `Clr` (rỗng 100%) và cột spacer/helper cũ `Y` (ghi lại backup có).
- **Raw Sales:** xác định 252 detail rows; bỏ toàn bộ group header/Total/TOTAL rows (kể cả dòng total theo khách); bỏ cột spacer + scratch/helper cũ (`A`,`Z`,`AA–AD`); **không tạo total row 254** (Q3/Q4); giữ nguyên giá trị Name/Type/Date/Num/Memo/Item/Qty/U/M/Sales Price/Amount/Balance; thêm cột `Total cost` (SUMIFS), `Gross profit` (formula), `key` (formula), `Occurrence` (formula) cùng schema 16 cột với phase 2.
- **Blank cells nghiệp vụ** (Num/Memo Payment, U/M trống, Debit/Credit/Balance trống theo bản chất…): **giữ trống** (user chốt), không điền placeholder/0; công thức đã xử lý blank.
- **Raw derived sheets khác** không sửa; verify cell-level sheet/cell values vs backup trước khi ghi đè.
- **Phase 2** do converter build lại từ template + raw; `_write_gp_sheet` / `_write_sales_sheet` xuất layout 12/16 cột sạch; **bỏ hẳn trailing total row 254** (không capture/rebase trailing rows nữa theo Q3/Q4); tổng K/M/N kiểm tra bằng gates/Summary/check workbook; không cần xóa cột blank thủ công trên input cũ vì converter rebuild.

---

## 4. Thay đổi code dự kiến

| File / hàm | Thay đổi |
| :--- | :--- |
| `src/report/convert_raw_fs.py` | Thêm hằng số layout sạch GP (12 cols) / Sales (16 cols); cập nhật `_write_gp_sheet`, `_write_sales_sheet` bỏ `Clr`/`O`/`P`; `_occurrence_formula` giữ nguyên/hoàn thiện; thêm `_key_formula_gp`, `_key_formula_sales`, `_total_cost_formula` (exact-key / group-aware); raw parser `_extract_gp/_extract_sales` hỗ trợ raw flat mới (header-based, required columns; không phụ thuộc group header/total filter cũ; vẫn skip total row nếu có); validation gates cập nhật index mới; thêm gates layout sạch (không blank column/row, detail contiguous), formula presence, cached values, formula result == Python expected, key unique, cogs_by_key, tổng detail rows; annotation/flatten helper; `build_workbook` giữ `keep_links=False` + clear defined names; report redaction giữ nguyên |
| `tools/annotate_raw_duplicate_columns.py` (hoặc `tools/flatten_raw_gp_sales.py`) | Mở rộng/tách script: `--flatten` tạo sheet GP/Sales sạch + formulas Key/Occurrence/Total cost/Gross profit + Excel COM recalc + verify cell-level backup; `--dry-run`, `--force`; backup timestamp; log counts/hash/backup path |
| `src/report/tests/test_convert_raw_fs.py` | Update tests layout 12/16 cột; tests formula Key/Total cost/Occurrence/Gross profit; test drag/fill copy formula (kiểm tra formula pattern + cached value); test raw flatten preserve values/order/counts; test blank handling; test validation gates negative; annotation tests |
| `output/OCCURRENCE_CHECK_2026-11.xlsx` | Rebuild check workbook theo layout sạch (nếu cần) — formulas SUMPRODUCT/SUMIFS, summary MATCH 406/406 & 252/252 |
| Docs | Cập nhật `RAW_FS_UNIQUE_KEY_PLAN.md` / `HANDOFF` hoặc tạo handoff mới cho cleanup lần này; ghi rõ backup/hash/cột/layout/rollback |

### 4.1 Downstream compatibility cần kiểm tra

- `build_viz_workbook.py`: đọc `Sales by cust` theo header name (`Name`, `Item`, `Memo`, `Amount`, `Total cost`, `Gross profit`) → vẫn hoạt động sau khi bỏ cột O/P; `GP` không bị đọc bởi build_viz (kiểm tra lại trước khi code).
- `extract_from_viz.py`: dùng Viz sheets, không phụ thuộc vị trí cột GP/Sales ngoài header-based; smoke test xác nhận.
- `audit_workbook_integrity.py`: check header GP Debit/Credit header-aware; Sales A/K/M cũ vẫn giữ nguyên (A=Name, K=Amount, M=Total cost) → không đổi; cột O/P bỏ không ảnh hưởng.
- `prepare_monthly_input.py` docs/constants nếu còn giả định cột cũ: cập nhật note/constant nếu cần (kiểm tra).
- Handoff/checkbook/formula references đổi theo layout mới (GP L→?; Sales Q/R→O/P).

---

## 5. Kế hoạch thực thi theo phase

| Phase | # | Việc | Output | Gate |
| :---: | :---: | :--- | :--- | :--- |
| **P0** | 0 | User chốt các câu hỏi mục 8; ghi quyết định vào plan | Plan status APPROVED | User xác nhận |
| **P1 — Code + test** | 1 | Refactor layout sạch GP 12 cột / Sales 16 cột; formulas Key/Occurrence/Total cost/Gross profit; parser raw flat; validation gates; tests | Code + tests | `pytest test_convert_raw_fs.py -q` pass; ruff pass |
| | 2 | Viết/cập nhật flatten/annotate raw script + test synthetic; `--dry-run` trên raw hiện tại (không ghi) | Script + kế hoạch flatten | Test pass; dry-run counts khớp 406/252 |
| **P2 — Backup + flatten raw** | 3 | Backup raw hiện tại (sha ghi log); chạy flatten raw GP/Sales: flat + formulas + COM recalc; verify original detail values 1:1 vs backup; verify sheets khác 0 diff; verify formula/cached | Raw sạch + backup + report | 406/252 rows liền mạch; 0 blank col/row; formulas Key/Occurrence/Total cost/Gross profit+cached; 0 diff dữ liệu gốc khác |
| | 4 | `convert_raw_fs --dry-run` trên raw sạch → metrics | JSON dry-run | GP 406/COGS 126/2,290,268.10; Sales 252/2,614,644.12; duplicate summary 80305 1:1 40,769.24 |
| **P3 — Staged + smoke** | 5 | Staged convert với template hiện tại + golden `02_inputs/...` → `tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx` | Staged workbook + report | Tất cả gates PASS (dự kiến ~41 gates): layout sạch 12/16 cột, formulas cached, unique key, cogs_by_key, tổng detail rows; diff values vs input cũ = 0 |
| | 6 | Fill/drag test: copy formula từ row2 xuống cuối + recalc; verify cached/values khớp Python; đọc file `data_only` | Evidence fill test | 406/406 GP, 252/252 Sales đúng; no formula errors |
| | 7 | Rebuild check workbook `output/OCCURRENCE_CHECK_2026-11.xlsx` theo layout mới; smoke pipeline staging | Check workbook + smoke JSON | 406/406, 252/252 MATCH; MISMATCH=0; extracted JSON diff official=0 |
| **P4 — Audit + promote** | 8 | Code/run test + **independent fresh-context audit tối đa 1–2 lần**: R1 full (diff code/tests/evidence); nếu R1 có blocking → fix 1 batch + R2 delta; không chạy thêm reviewer/panel ngoài 1–2 lần | Audit verdict | APPROVED (hoặc chỉ còn Low/Medium non-blocking accepted residual) |
| | 9 | Archive `03_audit_check`, `04_reports` hiện tại; promote `--to-inputs` (backup input cũ) | Input sạch + backup + archive | PASS gates; hash ghi nhận; check official layout sạch |
| | 10 | `python run.py --period 2026-11 --format exco`; `audit_workbook_integrity --period 2026-11` | Reports mới | Pipeline exit 0; preflight OK; visual PASS; PPTX PASS; sheet audit 0 ERROR; nếu fail rollback |
| **P5 — Chốt** | 11 | Update handoff/plan; commit explicit code/test/tool/docs; cleanup tmp | Docs + commit | `git status` rõ; handoff evidence + rollback |

---

## 6. Verification gates chi tiết

1. **Layout sạch:** GP 406 detail rows liền mạch, 12 cột đúng danh sách; Sales 252 detail rows liền mạch, **không còn row 254 totals**, 16 cột đúng danh sách; không blank column, không blank row; header đúng; tổng Amount/Total cost/Gross profit kiểm tra bằng gates/Summary/check workbook.
2. **Blank cells policy:** blank nghiệp vụ (Payment Num/Memo, U/M) vẫn blank; không có placeholder giả; `Clr`/`O`/`P` và spacer cols đã bỏ.
3. **Formula presence/style:**
   - GP: mọi detail row K (Key) & L (Occurrence) bắt đầu `=`; L chứa `SUMPRODUCT`; K chứa chuỗi ghép + `#` + `L`.
   - Sales: mọi detail row M (Total cost) chứa `SUMIFS` Debit-only (tham chiếu `GP!H` Debit + `GP!K` Key, **không** có `-SUMIFS` Credit); N `=K-M`; O key formula; P occurrence `SUMPRODUCT`.
   - Gate `gp.cogs_credit_zero`: mọi dòng GP COGS Credit = 0/blank; 126/126 dòng 2026-11 pass.
   - Không còn total row 254 trong `Sales by cust`; các công thức/tổng không phụ thuộc row 254 (dùng range detail `$2:$253`/`$2:$407`).
   - Raw GP/Sales: cùng kiểm tra formula presence + cached values.
4. **Formula result == expected:** cached values của Occurrence/Key/Total cost/Gross profit khớp giá trị Python/raw_stats/sales_stats; 80305 #1/#2 đúng; tổng Amount/COGS/GP không đổi (kiểm tra bằng gate tổng over detail rows / Summary / check workbook; không còn row254 trong Sales by cust).
5. **Drag test (bắt buộc cho Occurrence `SUMPRODUCT` + Key/Total cost/Gross profit):** dùng Excel COM copy/AutoFill công thức ô đầu xuống toàn bộ detail rows (GP `L2:L407`, Sales `P2:P253`; raw tương tự nếu Option A) → tất cả detail rows có đúng pattern và cached values khớp Python; không `#REF!/#VALUE!/#NAME?/#DIV/0!`; blank cells nghiệp vụ vẫn trống và được guard xử lý đúng.
6. **Raw cleanup safety:** verify cell-level vs backup: tất cả 406 GP + 252 Sales detail values preserved 1:1 (theo mapping); sheets PL/PL YTD/BS/INV/Inventory adjust/AR Aging/AP Aging 0 diff; formulas+ached raw mới đủ; backup paths/hash.
7. **Regression:** `pytest src/report/tests -q` pass; ruff pass; staged convert PASS all gates; smoke pipeline extracted JSON non-metadata diff 0; independent audit tối đa 1–2 lần → APPROVED; after promote `run.py`/audit PASS; check workbook summary MISMATCH=0.

---

## 7. Rủi ro & rollback

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Flatten raw làm mất/sai dữ liệu các dòng detail hoặc lệch map Name/Amount/Balance | Cao | Map theo source row, verify cell-level từng detail field vs backup; tổng Debit/Credit/Amount/COGS đối chiếu; backup timestamp; audit độc lập |
| Xóa cột/sheet làm downstream đọc sai index | Cao | Kiểm tra header-based của build_viz/extract/audit/prepare; cập nhật converter validation index; chạy smoke + full pipeline + sheet audit |
| Công thức kéo fill bị sai do relative refs/blank rows | Trung bình | Dùng cùng mẫu công thức với `$` mixed refs; test fill/drag bằng COM + cached check; guard blank |
| Total cost formula sai case S=1,G>1 hoặc G=0 | Cao | Q5 = 5A: exact-key SUMIFS Debit-only duy nhất; gate `gp.cogs_credit_zero` (COGS Credit phải 0/blank) + gate cached == Python; `S=1,G>1` raise `MissingDataError`; test synthetic; 2026-11 verify 80305 + G=0 rows |
| Raw bị mở/lock khi ghi bằng COM | Trung bình | Check lock `~$` full/short; DispatchEx riêng; timeout+PID kill; nếu fail dừng, không ghi đè; backup trước |
| Formula bị ghi đè static/không có cached values | Trung bình | Bắt buộc COM recalc trước validate; gates cached/ formula presence; `data_only` check |
| Mất bản gốc raw/input/report | Cao | Backup `99_archive/inputs/...` timestamp + archive `03_audit_check`/`04_reports` trước regenerate; giữ original backup hiện có |
| Blank cells bị điền giá trị giả | Cao | Giữ blank đúng bản chất; nêu rõ trong handoff; không tự bịa dữ liệu kế toán |

### 7.1 Rollback (dự kiến)

1. Raw: copy ngược từ backup trước flatten (ghi path/hash cụ thể khi chạy) về `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`; verify sha256.
2. Input: copy ngược từ backup converter tạo trước promote (`99_archive/inputs/2026-11_FS_pre_raw_conversion_<ts>.xlsx`) về `02_inputs/2026/2026-11_FS.xlsx`; verify sha256.
3. 03/04: copy ngược từ `99_archive/pre_cleanup_formula_2026-11_<ts>/{audit_check,reports}`; verify.
4. Code: revert commit cleanup trên branch `feature/raw-fs-converter` (không push main).

---

## 8. Câu hỏi cần user xác nhận trước khi thực thi

> **Trạng thái feedback 2026-12-26 (Revision 2):**
> - **ĐÃ CHỐT:** Q1 = Option A; Q2 blank cells giữ trống; Q3 bỏ toàn bộ Total/group/total rows + helper cũ, thêm cột Key vào raw; Q4 bỏ total row 254 (theo “bỏ total rows” — báo lại nếu muốn giữ); Q6 Key formula trong raw; Q7 giữ Gross profit formula bình thường; audit tối đa 1–2 lần; Occurrence `SUMPRODUCT` phải kéo/fill-down được.
> - **Q5 = 5A (ĐÃ THỐNG NHẤT — Debit-only):** mọi Sales row dùng duy nhất exact-key `SUMIFS` Debit-only `=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)` (Key đã gồm `#Occurrence`, mỗi row unique; COGS 2026-11 chỉ có Debit, 126/126 Credit trống/0) + gate `gp.cogs_credit_zero`; `S=1, G>1` **raise `MissingDataError`** (không fallback); 2026-11 đã rà soát có 0 case `S=1,G>1` (chỉ 80305 2↔2, 124 base key 1↔1, 126 base key G=0).
> - **TẤT CẢ Q1–Q8 ĐÃ THỐNG NHẤT.** Plan **CHƯA CHẠY**; chờ user xác nhận cuối “chạy theo plan” để bắt đầu.

1. **Phạm vi cleanup khoảng trắng:** **ĐÃ CHỐT — Option A**: cleanup + flatten **cả raw và phase 2** GP/Sales về cùng layout sạch 12/16 cột, bỏ group header/Total rows/spacer/scratch cols; backup raw trước; raw trở thành bảng phẳng giống phase 2.
2. **Blank cells nghiệp vụ** (25 Payment rows GP có Num/Memo trống; 113 Sales rows U/M trống; các ô Debit/Credit/Balance trống theo bản chất): **ĐÃ CHỐT — giữ trống** (không điền placeholder/0; công thức guard/SUMIFS xử lý blank).
3. **Raw cleanup:** **ĐÃ CHỐT** — bỏ toàn bộ helper cũ `Y` (GP), `A`/`Z`/`AA–AD` (Sales), spacer cols và group/Total/TOTAL rows; chỉ giữ dữ liệu detail + cột formulas mới; backup giữ bản gốc.
4. **Total row 254 Sales by cust:** **ĐÃ CHỐT theo Q3 “bỏ total rows”** — bỏ total row 254 ở cả raw và phase 2; tổng K/M/N kiểm tra bằng gates/Summary/check workbook. (Nếu bạn muốn giữ riêng row 254, báo lại trước khi chạy.)
5. **Công thức Total cost — ĐÃ CHỐT (Q5 = 5A, Debit-only):** dùng duy nhất exact-key `SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)` — chỉ lấy **Debit** vì lọc COGS chỉ có Debit (126/126 dòng COGS 2026-11 Credit trống/0); thêm gate `gp.cogs_credit_zero` bắt buộc Credit COGS = 0/blank, nếu khác → FAIL (khi đó mới bổ sung `-SUMIFS` Credit). Key đã gồm `#Occurrence` nên mỗi row unique → đúng cho 1:1 (kể cả 80305 2↔2) và G=0 → 0; `S=1, G>1` **raise `MissingDataError`** (không tự cộng/không fallback). 2026-11 đã rà soát: 0 case `S=1,G>1`; chỉ 80305 2↔2; 124 base key 1↔1; 126 base key G=0.
6. **Công thức Key trong raw:** **ĐÃ CHỐT — có**, thêm cột `Key`/`key` formula vào raw (cùng schema với phase 2).
7. **Gross profit formula:** **ĐÃ CHỐT — giữ** công thức `=Amount - Total cost` bình thường ở cả raw và phase 2.
8. **Quy trình sau khi duyệt:** **ĐÃ CHỐT theo feedback** — chạy code/test → flatten raw (Option A) → staged conversion + gates → smoke + fill/drag test (Occurrence SUMPRODUCT + Key/Total cost/Gross profit) → independent audit **tối đa 1–2 lần** (R1 full; R2 delta chỉ khi cần fix blocking; không thêm reviewer/panel) → promote `02_inputs` (backup) → chạy lại Exco + sheet audit → rebuild check workbook → handoff/commit. **Toàn bộ Q1–Q8 đã thống nhất (Q5=5A); chờ user xác nhận cuối để bắt đầu chạy.**

---

## 9. Trạng thái hiện tại

- **Plan REVISION 3 (2026-12-26) — READY_FOR_FINAL_APPROVAL; CHƯA CHẠY CODE / CHƯA SỬA FILE DỮ LIỆU NÀO.**
- Đã thống nhất toàn bộ: Q1 = Option A (flatten cả raw + phase 2), Q2 blank giữ trống, Q3 bỏ total/group/helper cũ + thêm Key vào raw, Q4 bỏ total row 254, Q5 = 5A (**exact-key `SUMIFS` Debit-only duy nhất** + gate `gp.cogs_credit_zero`; `S=1,G>1` raise `MissingDataError`; 2026-11 có 0 case này), Q6 Key formula trong raw, Q7 giữ Gross profit formula, Occurrence SUMPRODUCT kéo fill-down được, audit tối đa 1–2 lần.
- **Chưa chạy** — chờ user xác nhận cuối “chạy theo plan” để set status APPROVED và thực thi theo phase.

### 9.1 Execution Log — 2026-12-26 (DONE)

- **User duyệt:** “chạy plan” sau khi chốt Q1–Q8 (Q5 = 5A Debit-only SUMIFS + gate `gp.cogs_credit_zero`).
- **Raw flatten:** `python tools/flatten_raw_gp_sales.py --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --backup-dir "99_archive/inputs"` → `FLATTENED`; backup `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_flatten_20261226T132705.xlsx` (sha before `44b8ce31...`); raw sha sau `2c721c78...` (197,613 bytes); GP 407×12, Sales 253×16 (406/252 detail, không total row); verify cell-level: chi tiết giữ nguyên 1:1, các sheet khác formula+cached 0 diff, formulas Key/Occurrence/Total cost/Gross profit + cached đủ; blank cells giữ trống.
- **Raw dry-run lại:** `ALREADY_FLATTENED` + `_verify_flat_raw_integrity` PASS (406/252, formulas+cached).
- **Code/tests:** `src/report/convert_raw_fs.py`, `tests/test_convert_raw_fs.py`, `tools/flatten_raw_gp_sales.py` (mới); `pytest test_convert_raw_fs.py -q` → **40 passed**; `pytest src/report/tests -q` → **66 passed, 3 warnings Kaleido**; ruff pass.
- **Staged conversion:** PASS **44/44 gates** (2.93s); layout sạch 12/16 cột; exact formulas/cached; unique keys 406/406 & 252/252; `gp.cogs_credit_zero` PASS (126/126 COGS Credit trống/0); 80305 34,045.30/5,954.70 & 6,723.94/879.81; totals 2,614,644.12 / 2,290,268.10 / 324,376.02; semantic diff vs input cũ = 0.
- **Fill/drag test Excel COM:** copy/autofill GP K/L & Sales M/N/O/P từ row2→cuối trên bản copy FS + raw: value_diffs=0, formula_bad=0, GP occ 388/12/3/1/1/1, Sales 251/1, keys unique 406/252.
- **Smoke staging:** build_viz → COM recalc → extract JSON vs archive `extracted_data.json`: detailed diff 0.
- **Independent audit:** R1 → `NEEDS_REVISION` (MED1 formula gate yếu; MED2 flatten verify thiếu cached key/dropped cols/ALREADY trust; MED3 group header “Total…” bị skip; MED4 thiếu negative tests; LOW1 docs/constants) — fixed toàn bộ + tests. R2 delta → `NEEDS_REVISION` (MED1 `gp.no_total_rows` reject khách “Total Foods”) — fixed bằng `_gp_total_row_errors` + test; audit dừng ở 2 vòng theo plan (user chốt 1–2 lần). Same-model limitation; user sign-off “chạy plan” đã có.
- **Promote:** `python -m src.report.convert_raw_fs ... --to-inputs` → PASS **44/44 gates**, recalc 2.25s; input mới `02_inputs/2026/2026-11_FS.xlsx` 403,852 bytes sha `952c4f56...`; backup input cũ `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T134243.xlsx` (396,207 bytes sha `61e3d1ab...`); report `logs/2026-11_FS.conversion_report.md/.json` 44 checks PASS, redacted.
- **Pipeline:** `python run.py --period 2026-11 --format exco` → **PIPELINE COMPLETED SUCCESSFULLY in 16.40s**; preflight OK=10/WARN=0/ERROR=0; visual PASS 15 slide; `audit_workbook_integrity --period 2026-11` → OK=25/WARN=0/ERROR=0; official `extracted_data.json` diff vs archive `99_archive/pre_unique_key_2026-11_20261226T010725/audit_check/extracted_data.json` = 0.
- **Check workbook:** rebuilt `output/OCCURRENCE_CHECK_2026-11.xlsx` (122,891 bytes); Summary: GP 406/406 MATCH occ & key, MISMATCH 0, flag=2: 30 rows, occ 388/12/3/1/1/1; Sales 252/252 MATCH occ, 252/252 MATCH key/total cost/gross profit, MISMATCH 0, flag=2: 2 rows, occ 251/1.
- **Archive trước regenerate:** `99_archive/pre_cleanup_formula_2026-11_20261226T134056/{audit_check,reports,archive_manifest.json}`.
- **Handoff chi tiết:** `CLEANUP_FORMULA_AUDIT_HANDOFF_2026-12-26.md`.
