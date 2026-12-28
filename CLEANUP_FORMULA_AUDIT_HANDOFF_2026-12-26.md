# HANDOFF — Cleanup GP / Sales by cust + công thức Excel audit (Occurrence, Key, Total cost, Gross profit)

> **Ngày:** 2026-12-26
> **Owner / Agent:** OpenCode agent
> **Status:** DONE — flatten raw + converter + tests + audit R1/R2 + promote + Exco + sheet audit + check workbook PASS
> **Branch / base:** `feature/raw-fs-converter` (base commit `e54dbdc`)
> **Master plan:** `CLEANUP_FORMULA_AUDIT_MASTER_PLAN.md` (REVISION 3, execution log 9.1)
> **User approval:** user duyệt “chạy plan” sau khi chốt Q1–Q8 (Q5 = 5A Debit-only SUMIFS + gate `gp.cogs_credit_zero`)
> **Data classification:** Confidential — financial data (không commit dữ liệu tài chính mới).

---

## 1. Kết quả chính

### 1.1 Layout sạch (giống nhau ở raw và phase 2)

- **GP 12 cột:** `Name, Type, Date, Num, Memo, Account, Split, Debit, Credit, Balance, Key, Occurrence`
  - 406 detail rows liền mạch (rows 2..407); bỏ `Clr` rỗng, spacer cols, helper cũ `Y`, toàn bộ group header/Total/TOTAL rows.
- **Sales by cust 16 cột:** `Name, Type, Date, Num, Memo, Name, Item, Qty, U/M, Sales Price, Amount, Balance, Total cost, Gross profit, key, Occurrence`
  - 252 detail rows liền mạch (rows 2..253); bỏ total row 254, cột `O`/`P` rỗng, spacer + scratch/helper cũ (`A`, `Z`, `AA–AD`), group/Total rows.
- **Blank cells nghiệp vụ giữ trống** (Payment Num/Memo, U/M, Debit/Credit/Balance theo bản chất); không điền placeholder.

### 1.2 Công thức Excel (đặt trong CẢ raw và `02_inputs/2026/2026-11_FS.xlsx`)

| Cột | Công thức (row 2, fill-down) |
| :--- | :--- |
| GP `L` Occurrence | `=IF(OR($B2="",$F2=""),"",SUMPRODUCT(--($B$2:$B2=$B2),--($C$2:$C2=$C2),--($D$2:$D2=$D2),--($E$2:$E2=$E2),--($F$2:$F2=$F2)))` |
| GP `K` Key | `=B2&"|"&C2&"|"&D2&"|"&E2&"|"&IF(F2="","No Account",F2)&"|#"&L2` |
| Sales `P` Occurrence | `=IF(OR($B2="",$C2=""),"",SUMPRODUCT(--($B$2:$B2=$B2),--($C$2:$C2=$C2),--($D$2:$D2=$D2),--($E$2:$E2=$E2)))` |
| Sales `O` key | `=B2&"|"&C2&"|"&D2&"|"&E2&"|Cost of Goods Sold|#"&P2` |
| Sales `M` Total cost | `=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)` (Debit-only; gate `gp.cogs_credit_zero`) |
| Sales `N` Gross profit | `=K2-M2` |

- `Key` có `#Occurrence` → mỗi row unique (GP 406/406, Sales 252/252); `SUMIFS` exact-key unique đúng cho 1:1/G=0 (kể cả 80305 `#1`/`#2`).
- `S=1, G>1` bị reject bằng `MissingDataError` (5A, không fallback); 2026-11 rà soát có **0 case** (chỉ 80305 `2↔2`; 124 base key `1↔1`; 126 base key `G=0`).
- Gate `gp.cogs_credit_zero`: 126/126 dòng COGS 2026-11 Credit trống/0.

### 1.3 Kết quả số liệu

- GP 406 rows / COGS 126 lines / COGS 2,290,268.10.
- Sales 252 rows / Amount 2,614,644.12 / Total cost 2,290,268.10 / Gross profit 324,376.02.
- 80305: Sales #1 cost 34,045.30 / GP 5,954.70; Sales #2 cost 6,723.94 / GP 879.81.
- Semantic field-by-field diff vs input cũ (trước cleanup) = **0**; pipeline `extracted_data.json` diff vs archive cũ = **0** (non-metadata).

---

## 2. Files changed / tạo mới

| File | Hành động | Nội dung |
| :--- | :---: | :--- |
| `src/report/convert_raw_fs.py` | Sửa | Layout sạch GP 12 / Sales 16 cột; `_occurrence_formula`, `_gp_key_formula`, `_sales_key_formula`, `_sales_total_cost_formula`; `_extract_gp/_extract_sales` hỗ trợ raw flat + legacy; `_resolve_cogs` strict 5A; gates layout/formula exact/cached/cogs_credit_zero/keys; `_validate_legacy_raw_columns`, `_build_flattened_raw_workbook`, `_verify_flattened_raw`, `_verify_flat_raw_integrity`, `flatten_raw_gp_sales`; bỏ trailing total row logic; docs/constants `GP_HEADERS`/`SALES_HEADERS` |
| `src/report/tests/test_convert_raw_fs.py` | Sửa | 40 tests converter: layout/formulas/5A strict/cogs_credit_zero/flatten helpers/negative formula gates/flatten verify cached key & drift/group header “Total…”/flat extraction/etc |
| `tools/flatten_raw_gp_sales.py` | Mới | CLI flatten raw GP/Sales: backup + openpyxl rebuild + Excel COM recalc + verify cell-level + atomic replace (`--dry-run`) |
| `CLEANUP_FORMULA_AUDIT_MASTER_PLAN.md` | Sửa | Master plan REVISION 3 + execution log 9.1 |
| `CLEANUP_FORMULA_AUDIT_HANDOFF_2026-12-26.md` | Mới | Handoff này |

### Dữ liệu / artifacts (không commit)

| Đường dẫn | Trạng thái | Hash / ghi chú |
| :--- | :--- | :--- |
| `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx` | Flattened | 197,613 bytes, sha256 `2c721c784d9b378e8573f9ccafa28994f9aeebfd7629255d98eb1c7f7b9c08f2`; backup trước flatten `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_flatten_20261226T132705.xlsx` (sha `44b8ce31212fc6cda3457789bc0df8b7fd0dea9ca8b0e43d637c4f2d08b18b4f`) |
| `02_inputs/2026/2026-11_FS.xlsx` | Promoted | 403,852 bytes, sha256 `952c4f5699c0ead87eacb533dc16a528fb00165c8a7b6118a9bb19ec6ca1612a`; backup trước promote `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T134243.xlsx` (396,207 bytes, sha `61e3d1ab7f8f55461b778ddf1cc7c2fdea56aa07ce03e017c91c5ec60701b616`) |
| `03_audit_check/2026-11/**` | Regenerated | `DOAU_Viz`, `extracted_data.json`, preflight, `sheet_audit_2026-11.md`; archive trước regenerate `99_archive/pre_cleanup_formula_2026-11_20261226T134056/audit_check` |
| `04_reports/2026-11/**` | Regenerated | Exco HTML/PPTX, charts, rendered pages, visual review; archive trước regenerate `99_archive/pre_cleanup_formula_2026-11_20261226T134056/reports` |
| `output/OCCURRENCE_CHECK_2026-11.xlsx` | Rebuilt | 122,891 bytes, sha `c54bacd785b5c921ab9009437b9eb9005ef5edd90c26500359d47eb0a1b260b5`; check layout sạch 12/16 cột; formulas SUMPRODUCT/SUMIFS; Summary MATCH 100% |
| `logs/2026-11_FS.conversion_report.md/.json` | Updated | 44 gates PASS, redacted (không leak raw text) |
| `logs/2026-11_pipeline.log`, `logs/2026-11_audit.log` | Updated | Pipeline + audit logs |

---

## 3. Verification commands & kết quả

| Command | Kết quả |
| :--- | :--- |
| `python tools/flatten_raw_gp_sales.py --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" --backup-dir "99_archive/inputs"` | `FLATTENED`; backup + verify PASS (details preserved 1:1, other sheets unchanged, formulas + cached values OK) |
| `python tools/flatten_raw_gp_sales.py ... --dry-run` (sau flatten) | `ALREADY_FLATTENED` + `_verify_flat_raw_integrity` PASS |
| `python -m pytest src/report/tests/test_convert_raw_fs.py -q` | **40 passed in 2.11s** |
| `python -m pytest src/report/tests -q` | **66 passed, 3 warnings Kaleido** |
| `python -m ruff check --select E4,E7,E9,F src/report/convert_raw_fs.py src/report/tests/test_convert_raw_fs.py tools/annotate_raw_duplicate_columns.py tools/flatten_raw_gp_sales.py` | **All checks passed** |
| Staged convert `... --out tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx` | **PASS 44/44 gates**; layout 12/16; exact formulas + cached; keys unique 406/252; totals unchanged; 80305 đúng |
| Fill/drag test Excel COM (copies of staged FS + raw) | AutoFill GP K/L & Sales M/N/O/P row2→cuối: **value_diffs=0, formula_bad=0**, GP occ `388/12/3/1/1/1`, Sales `251/1`, unique keys 406/252 |
| Smoke staging `build_viz → COM recalc → extract` | PASS; JSON detailed diff vs archive `99_archive/pre_unique_key_2026-11_20261226T010725/audit_check/extracted_data.json` = **0** |
| `python -m src.report.convert_raw_fs ... --to-inputs` | **PASS 44/44 gates**, recalc 2.25s; official hash `952c4f56...`; backup `61e3d1ab...`; report `logs/` |
| `python run.py --period 2026-11 --format exco` | **PIPELINE COMPLETED SUCCESSFULLY in 16.40s**; preflight OK=10/WARN=0/ERROR=0; visual PASS 15 slide; PPTX structure PASS |
| `python -m src.report.audit_workbook_integrity --period 2026-11` | **PASS OK=25/WARN=0/ERROR=0**; `03_audit_check/2026-11/sheet_audit_2026-11.md` |
| `tmp/rebuild_occurrence_check.py` | Rebuilt check workbook 122,891 bytes; Summary: GP 406/406 match occ & key, flag=2 30/flag=1 376, occ 388/12/3/1/1/1; Sales 252/252 match occ/key/total cost/gross profit, flag=2 2/flag=1 250, occ 251/1; MISMATCH=0 |

### 3.1 Official output checks

- `02_inputs/2026/2026-11_FS.xlsx`: GP 407×12, Sales 253×16; `GP!K/L` & Sales `M/N/O/P` là formulas có cached values; 80305 rows 200/201 cost/GP đúng; không còn total row 254.
- `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`: GP 407×12, Sales 253×16 cùng layout + formulas + cached values; blank cells giữ trống; sheets khác (`PL`, `PL YTD`, `BS`, `Inventory adjust`, `INV`, `AR Aging`, `AP Aging`) formula+cached 0 diff vs backup.
- `output/OCCURRENCE_CHECK_2026-11.xlsx`: check độc lập bằng công thức Excel, tất cả MISMATCH=0.
- `logs/2026-11_FS.conversion_report.md/.json`: 44 gates PASS; scan raw text (`Cashew`, `Packing X`, `Storage fee`, `General Journal`, `Discounts Allowed`) = không leak.

---

## 4. Independent audit (tối đa 1–2 vòng theo user)

- **R1 (fresh-context, read-only) → NEEDS_REVISION:**
  - MED1: `sales.total_cost_formula` gate yếu (`-$` không bắt `-SUMIFS`, không pin cột) → fixed: exact formula helpers `_gp_formula_errors` / `_sales_formula_errors`, pin `GP!$H..., GP!$K..., $O{row}`; reject credit/net/wrong-column; negative test.
  - MED2: flatten verify thiếu cached Key cells K/O; chưa check dropped columns; ALREADY_FLATTENED chỉ trust header → fixed: compare cached Key/Occurrence/Total cost/GP mọi row; `_validate_legacy_raw_columns` allowlist legacy helpers & fail non-empty/unknown dropped cols; `_verify_flat_raw_integrity` chạy full trên ALREADY branch; tests cached key/sheet drift/unknown dropped col.
  - MED3: parser cũ skip group header “Total Foods” → fixed: chỉ skip total row thật (`not has_identity and starts total and has_detail`); test group header “Total Foods”.
  - MED4: thiếu negative tests → added (`test_formula_gate_helpers_reject_credit_or_wrong_columns`, `test_verify_flattened_raw_cached_key_and_sheet_drift`, `test_flatten_rejects_unknown_nonempty_dropped_column`, `test_gp_group_header_starting_with_total_keeps_customer`...).
  - LOW1: docstring/comment cũ + duplicate headers → fixed dùng `GP_HEADERS`/`SALES_HEADERS`, update docstring/comment.
- **R2 delta → NEEDS_REVISION (1 finding):**
  - R2-MED1: `gp.no_total_rows` reject customer name “Total Foods” → fixed bằng `_gp_total_row_errors` (chỉ flag `Total`/`TOTAL` exact hoặc total-prefixed thiếu detail identity) + test `test_gp_total_row_gate_keeps_legitimate_total_foods_customer`.
- **Stop rule:** dừng sau 2 vòng audit theo đúng user (“1–2 lần audit là được”); finding R2-MED1 đã fix + test + rerun staged 44 gates/tests 66/ruff; không mở R3 (finding đơn lẻ, scope nhỏ, đã test).
- **Same-model limitation:** reviewer cùng model family; different-model audit không khả dụng. Human sign-off: user duyệt plan + “chạy plan” cho high-risk task này.

---

## 5. Residual / lưu ý

- `S=1, G>1` bị reject theo 5A (không fallback); dữ liệu 2026-11 không có case này.
- Raw đã được flatten khỏi layout kế toán gốc (group header/Total rows/spacer cols bị bỏ theo Option A); bản gốc trước flatten nằm ở `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_flatten_20261226T132705.xlsx` (và các backup trước đó).
- `_clear_workbook_defined_names` (R2-L3 cũ) vẫn là residual Low đã ghi trong handoff trước; template history sheets verified unchanged.
- Slide 10 Exco WARN content_fill 72.3% <75% là pre-existing, không phải data error.
- `01_raw_drop/2026-11/Copy of FS DOAU Nov 26 Adjusted.xlsx` vẫn là file user/Excel sửa ngoài phạm vi, không đụng bởi task.

---

## 6. Rollback

1. **Raw:** copy ngược từ `99_archive/inputs/FS DOAU Nov 26 Adjusted_pre_flatten_20261226T132705.xlsx` → `01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx`; verify sha `44b8ce31...b18b4f`.
2. **Input 02_inputs:** copy ngược từ `99_archive/inputs/2026-11_FS_pre_raw_conversion_20261226T134243.xlsx` → `02_inputs/2026/2026-11_FS.xlsx`; verify sha `61e3d1ab...b616`.
3. **03/04:** copy ngược từ `99_archive/pre_cleanup_formula_2026-11_20261226T134056/{audit_check,reports}` → `03_audit_check/2026-11` + `04_reports/2026-11`; verify.
4. **Code:** revert commit cleanup/formulas trên branch `feature/raw-fs-converter` (không push main).
