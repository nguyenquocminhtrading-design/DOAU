# MASTER PLAN — Full Automation Monthly Input → Exco PPTX & Nhúng AI vào Monthly Summary

> **Ngày:** 2026-12-24 (Rev 2 — sau khi user duyệt & điều chỉnh; Rev 3 — chốt deck 13 slide)
> **Owner / Agent:** OpenCode agent (plan mode)
> **Status:** APPROVED (Rev 2; cập nhật Rev 3 — 13 slide) — P1 + P2A duyệt làm; P2B & P3 hoãn
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU`
> **Route:** `feature_build_end_to_end` + `financial_accounting_audit` (số liệu traceable) + `chart_data_visualization` (review screenshot)
> **Checklists:** `evals/checklists/code-quality.md`, `file-hygiene.md`, `financial-audit.md`
> **Nguyên tắc:** Không thêm package mới (chỉ dùng thư viện đã có; API client dùng stdlib `urllib`/`requests` nếu cần — chờ duyệt). Không gửi raw Excel/PII ra ngoài. Mọi số trên slide vẫn do pipeline deterministic sinh ra; AI chỉ viết narrative từ payload đã kiểm chứng.
>
> **Rev 3 (2026-12-24):** User chốt deck chuẩn **13 slide** (bỏ Decisions & Appendix) — các tham chiếu 13 slide/ảnh/PNG bên dưới đã cập nhật thành 13; artifact 2026-11 đã regenerate 13 slide, gate 13/13 PASS, PPTX 13 slide.

---

## 0.0. REV 2 — User đã duyệt (2026-12-24) & các điều chỉnh bắt buộc

**User duyệt plan:** Có. Phạm vi chốt theo yêu cầu mới của user:

1. **Nguồn dữ liệu cho AI summary = `03_audit_check/<YYYY-MM>/DOAU_Viz_<YYYY-MM>.xlsx` (workbook đầy đủ, có `Cash_Flow` = CF statement)**, không chỉ `extracted_data.json`. Cụ thể đã kiểm tra `DOAU_Viz_2026-11.xlsx` có 10 sheet: `Monthly_PnL`, `KPI_Summary`, `OPEX_YoY`, `Cash_Flow`, `AR_AP_BS`, `Top_Customer_SKU`, `Raw_Sales_Cust`, `Raw_GP`, `Figure_Calc`, `Audit_Log`; sheet `Cash_Flow` (dòng 3 header `Field_Key | Cash Flow Line Item | YTD | Jan..Nov 2026`, gồm `net_cfo`, `net_cfi`, `net_cff`, `opening_cash`, `closing_cash`, các `wc_delta_*`, `reconciliation_check`...). Summary phải đối chiếu JSON ↔ workbook và ghi nguồn sheet/ô.
2. **Output summary ra file riêng trước** — `04_reports/<YYYY-MM>/exco_ai_summary.md` (+ `.json` lưu nguồn/model/prompt/hash). **Chưa nhúng / chưa thêm slide vào PPTX** ở bước này (A5 hoãn).
3. **Vẫn là chạy tay (manual)** — chỉ chạy khi user yêu cầu; **không** làm scheduler/folder watcher/notification (P3 hoãn).
4. **P2A (agent-on-demand) là phạm vi duyệt** — tôi đọc `DOAU_Viz` + `extracted_data.json` + `exco_visual_review.json/.md` + 13 ảnh slide và viết summary. **P2B (gọi API tự động) hoãn** tới khi user yêu cầu; chưa gửi dữ liệu ra dịch vụ ngoài.
5. **P1 (1 lệnh `--prepare`, auto FS/CF, fail-fast, manifest) được duyệt** làm tiếp theo. Không đổi logic kế toán/13 slide.

**Thứ tự thực hiện Rev 2:** P1 → P2A (làm khi có kỳ 2026-12 hoặc chạy mẫu trên `DOAU_Viz_2026-11.xlsx`). P2B/P3 chỉ mở lại khi user yêu cầu.

---

## 0. Inputs & Evidence đã đọc (2026-12-24)

| Nguồn | Xác nhận |
| :--- | :--- |
| `run.py` | CLI: `--period`, `--format {cfa,exco,all}`, `--skip-recalc`, `--allow-missing-cf`, `--debug`. Bước 1–4: resolve files → `build_viz_workbook` + Excel COM recalc → `extract_from_viz` (fail-fast reconcile) → CFA/Exco. **Không gọi `prepare_monthly_input`.** Không có `--period` thì `input()` hỏi tay. |
| `src/report/input_resolver.py` | FS bắt buộc ở `02_inputs/<YYYY>/<period>_FS.xlsx|xlsm`; CF tìm `<period>_CF.xlsx|xlsm` hoặc sheet `CF` nhúng trong FS, thiếu thì cần `--allow-missing-cf`; baseline 2025 ở `02_inputs/2025/2025_FS` hoặc nhúng trong FS. Hint lỗi đã chỉ đúng lệnh `prepare_monthly_input`. |
| `src/report/prepare_monthly_input.py` | `--period` + `--raw` (bỏ trống thì tự tìm file FS đầu tiên trong `01_raw_drop/<period>/`, bỏ `~$` và file có `_CF`); `--cf` **phải truyền tay** (không auto-detect CF trong raw drop); `--merge-from` cho sheet `007-DOAU data`; `--dry-run`; `--init-month` clone template tháng trước. Ghi `02_inputs/<YYYY>/<period>_FS.xlsx` (đổi sang .xlsx để tránh cảnh báo VBA/external link) và copy CF nếu có. **`diag.missing`/formula error chỉ ghi preflight md, không raise/exit** → vẫn lưu file và chạy tiếp. |
| `docs/01_INPUT_STANDARDS.md` | Quy tắc thư mục/tên file & 8 sheet bắt buộc (`007-DOAU data`, `DOAU 2025`, `CF`, `INV`, `Sales by cust`, `GP`, `AR`, `AP`) + `<M>M YTD`/`PL YTD`; không lỗi công thức, không text trong ô số, không dòng trống giữa bảng. |
| `docs/04_RISK_ASSESSMENT_AND_OPTIMIZATION.md` | Rủi ro đã biết: lệch ngày dòng 3, external link `='[170]NCI & FX'!C47` ở `DOAU 2025`, đổi tên dòng chỉ tiêu, cột AR/AP offset, dòng `TOTAL` của `INV` dịch chuyển, phụ thuộc Excel COM. |
| `run.py` nhánh Exco + `exco_visual_review.py` | Đã tự động: 13 slide HTML → 11 chart SVG → 13 PNG → visual review gate (PASS 13/13) → PPTX → structural check. |
| `EXCO_REPORT_MASTER_PLAN.md` | Kiến trúc 13 slide & gate hiện tại (đã hoàn thành 2026-12-24). |

---

## 1. Trả lời nhanh 2 câu hỏi của bạn

### 1.1. Hierarchy hiện tại đã "full automate" chưa?

**Chưa full từ file thô, nhưng đã full từ `02_inputs` trở đi.** Cụ thể:

| Tầng | Việc phải làm | Hiện trạng | Mức tự động |
| :--- | :--- | :--- | :---: |
| 1. Raw input | Copy file FS (+ CF nếu có) vào `01_raw_drop/<YYYY-MM>/` | Người làm | Thủ công |
| 2. Prepare / validate / normalize | `python -m src.report.prepare_monthly_input --period YYYY-MM` (nhớ `--cf`, có thể `--merge-from`) | Auto-detect FS; **CF phải truyền tay**; lỗi thiếu sheet/formula chỉ cảnh báo, chưa stop | Bán tự động |
| 3. Resolve inputs | `resolve_period_files` | Tự động sau khi có file ở `02_inputs` | ✅ Auto |
| 4. Build `DOAU_Viz` + recalc | `build_viz_workbook` + Excel COM | Tự động trong `run.py` (cần Excel desktop; file không được đang mở) | ✅ Auto |
| 5. Extract + 6 phép đối chiếu | `extract_from_viz` fail-fast | Tự động, dừng ngay nếu lệch | ✅ Auto |
| 6. Exco 13 slide (HTML/PNG/chart) | `generate_exco_report` | Tự động | ✅ Auto |
| 7. Visual review gate + PPTX + structural check | `exco_visual_review` → `export_exco_pptx` | Tự động, FAIL là dừng | ✅ Auto |
| 8. AI summary tháng | — | **Chưa có** | ❌ |
| 9. Lịch chạy / thông báo | — | Chạy tay `run.py` | ❌ |

→ Hiện tại mỗi tháng bạn cần **2 lệnh**: (1) `prepare_monthly_input` (kèm `--cf` nếu có CF), (2) `run.py --period YYYY-MM --format exco`. Từ sau bước prepare là 1 lệnh duy nhất, có gate.

### 1.2. Có nhúng được AI (tôi) để phân tích summary từng tháng không?

**Có.** Có 2 mức, nên làm mức A trước:

- **Mức A — Agent-on-demand (khuyến nghị, làm được ngay, không cần hạ tầng):** sau khi pipeline chạy xong, tôi đọc `extracted_data.json` + `exco_visual_review.json/.md` + 13 ảnh `rendered_pages/exco_slide_*.png` (và có thể `exco_ai_payload.json` do script sinh) rồi viết `04_reports/YYYY-MM/exco_ai_summary.md`: executive summary 6–8 bullet, key drivers, watch items, câu hỏi cho finance/management, bullet nhận xét từng slide. Bạn đọc/duyệt trước khi gửi deck. Không sửa số trên slide, không tự động gửi đi đâu.
- **Mức B — Tích hợp vào 1 lệnh (tùy chọn, cần API):** thêm `--with-ai-summary` → script dựng `exco_ai_payload.json` (chỉ số liệu đã verify + insight có sẵn) → gọi LLM qua API (key đặt trong biến môi trường) hoặc gọi CLI agent → validate → ghi `exco_ai_summary.md/.json`. Nếu AI lỗi/timeout: pipeline deterministic vẫn xong bình thường (chỉ ghi warning, fallback summary rule-based).
- **Mức C — Chạy theo lịch (tùy chọn):** Task Scheduler/folder watcher tự chạy `--prepare --with-ai-summary`, có thể gửi thông báo (email/Telegram) — chỉ nên làm sau khi A/B ổn định.

**Guardrail bắt buộc cho AI (áp dụng cả A và B):**
1. AI **không được tự tính/bịa số**: mọi con số trong summary phải nằm trong payload/số đã verify; validator quét token số trong text AI, số nào không có trong payload → reject/regenerate.
2. Số liệu/công thức/slide vẫn 100% do code deterministic sinh; AI chỉ viết narrative + câu hỏi gợi mở, có nhãn **"AI-assisted draft — verify before distribution"**.
3. Không gửi raw Excel/PDF/ảnh chứa dữ liệu mật ra ngoài nếu bạn không đồng ý; payload chỉ gồm số tổng hợp/aggregate từ `extracted_data.json` + review metrics (không PII, không raw transaction).
4. Lưu vết: model, prompt version, thời điểm, hash payload/input trong footer `exco_ai_summary.md` và `.json`.
5. Fail-safe: AI không khả dụng → vẫn có summary rule-based (chính là các bullet FA takeaway hiện tại).

---

## 2. Mục tiêu & phạm vi

**Mục tiêu:** mỗi tháng bạn chỉ cần làm 1 việc là bỏ file kế toán thô vào `01_raw_drop/<YYYY-MM>/` và chạy **1 lệnh** (hoặc không cần chạy nếu bật scheduler), hệ thống tự:
1. Validate + normalize input (auto-detect FS/CF, fail-fast nếu thiếu sheet/lỗi công thức).
2. Build `DOAU_Viz` + recalc + extract + đối chiếu.
3. Xuất 13-slide Exco HTML/PNG + chart assets + visual review gate + PPTX + structural check.
4. Sinh `exco_ai_summary.md` (AI-assisted, có kiểm chứng số) + ghi manifest/run report.

**In scope:** `run.py`, `prepare_monthly_input.py`, `input_resolver.py`, module mới cho payload/AI summary, thư mục `scripts/` (wrapper chạy tháng), tests, README/docs.
**Out of scope:** thay đổi logic kế toán/extraction, đổi template 13 slide, tự gửi mail/publish khi chưa duyệt, sửa dữ liệu quá khứ, xóa archive.

---

## 3. Luồng tháng mục tiêu (trải nghiệm người dùng)

### 3.1. Hằng tháng bạn làm gì

```text
01_raw_drop/2026-12/
  ├─ Copy of FS DOAU Dec 26 Adjusted.xlsm     (bắt buộc — raw FS)
  └─ 2026-12_CF.xlsm (hoặc tên bất kỳ có "_CF") (khuyến nghị; nếu thiếu → fail hoặc --allow-missing-cf)
```

Rồi chạy **1 lệnh**:

```powershell
python run.py --period 2026-12 --format exco --prepare
```

Kết quả trong `04_reports/2026-12/`:
- `DOAU_Exco_Report_2026-12.pptx` (deliverable)
- `DOAU_Exco_Report_2026-12.html`, `rendered_pages/exco_slide_01..13.png`, `chart_assets/*.svg`, `plotly_charts/*.png`
- `exco_visual_review.md/.json` (gate PASS)
- `exco_ai_summary.md/.json` (AI-assisted draft, khi bật bước AI)
- `run_manifest.json` (các stage, thời gian, file nguồn + sha256, gate status)
- (tùy chọn) `exco_ai_payload.json`

Nếu muốn không gõ lệnh: `scripts/run_monthly.ps1` (wrapper gọi đúng lệnh trên, log + exit code) → Task Scheduler hoặc folder watcher (Phase 3, tùy chọn).

### 3.2. Luồng hệ thống sau khi nâng cấp

```text
[--prepare] prepare_monthly_input
   ├─ auto-detect raw FS + raw CF trong 01_raw_drop/<P>/ (nếu không truyền --raw/--cf)
   ├─ check 8 sheet + YTD + key columns + formula errors + ngày dòng 3 (nếu bổ sung)
   ├─ nếu thiếu/lỗi → RAISE + exit 1 (không ghi đè file cũ) + preflight md nêu cell lỗi
   ├─ nếu thiếu 007-DOAU data → tự inherit từ tháng trước đã finalized (hoặc --merge-from) + cảnh báo trong preflight
   └─ ghi 02_inputs/<YYYY>/<P>_FS.xlsx + <P>_CF.xlsm (copy/chuẩn hóa)
resolve_period_files → build_viz_workbook → Excel COM recalc → extract_from_viz (fail-fast)
   → generate_exco_report (13 slide) → export chart SVGs → render PNG (không PDF)
   → review_exco_visuals (gate) → export_exco_pptx → check_pptx_structure
   → [--with-ai-summary] build payload → AI summary → validate → exco_ai_summary.md/.json
   → run_manifest.json
```

---

## 4. Gap analysis chi tiết & thay đổi cần làm

### 4.1. Gap chặn "full automate từ raw drop" (Phase 1)

| # | Gap hiện tại (evidence) | Sửa gì | File |
| :-: | :--- | :--- | :--- |
| G1 | `run.py` không gọi prepare → user phải nhớ 2 lệnh | Thêm `--prepare`: tự chạy prepare trước khi resolve; thêm `--auto-period` (lấy folder mới nhất trong `01_raw_drop/` nếu không truyền `--period`, không hỏi `input()` khi có `--prepare`) | `run.py` |
| G2 | `prepare_monthly_input` không auto-detect CF trong `01_raw_drop/<P>/`; `--cf` truyền tay | Auto-detect `*_CF*.xlsm|xlsx` (ưu tiên tên bắt đầu `<P>_CF`); nếu có nhiều file CF → lỗi rõ ràng liệt kê file; copy sang `02_inputs/<YYYY>/<P>_CF.xlsm` | `prepare_monthly_input.py` |
| G3 | Lỗi validate (thiếu sheet, formula error, thiếu key column) **không raise** — vẫn lưu `_FS.xlsx` và chạy tiếp → lỗi lộ muộn ở bước extract/COM, khó hiểu | Sau khi ghi preflight md: nếu có `missing`/`error` trong FS → raise `MissingDataError` (exit 1) trước khi lưu; `--dry-run` cũng fail; lỗi CF missing vẫn chỉ warn (trừ khi policy chặn) | `prepare_monthly_input.py` |
| G4 | Nhiều file FS trong raw drop → tự lấy file đầu tiên sorted (có thể sai file "Copy of...") | Nếu >1 file FS: liệt kê và yêu cầu `--raw` chỉ định (trừ khi tên ưu tiên `<P>_FS*`); không đoán bừa | `prepare_monthly_input.py` |
| G5 | Raw FS thiếu `007-DOAU data` → phải nhớ `--merge-from <prev>` | Khi `--merge-from` bỏ trống và thiếu sheet: tự thử inherit từ `02_inputs/<YYYY>/<prev>_FS.xlsm`; nếu có → ghi rõ trong preflight + log; nếu không có → fail với hint. Vẫn giữ `--merge-from` để override | `prepare_monthly_input.py` |
| G6 | Không có manifest/tóm tắt lần chạy | Ghi `04_reports/<P>/run_manifest.json`: period, timestamps, source file + sha256, stages status, gate status, danh sách artifact + size, warnings/errors | `run.py` |
| G7 | Chưa có test cho auto-detect/CF/fail-fast/e2e | Unit test cho prepare (fixture xlsx tối giản), test CLI flags; e2e thực tế dùng Excel COM kiểm tra khi có file tháng mới (không mock COM trong CI) | `tests/` |
| G8 | Docs quy trình tháng vẫn 2 lệnh + nhiều lưu ý | Cập nhật README quickstart thành 1 lệnh; ghi rõ cấu trúc folder raw drop; troubleshooting | `README.md`, `src/report/README.md` |

**Không đổi:** logic `build_viz_workbook`, `extract_from_viz`, công thức 6 phép đối chiếu, nội dung 13 slide, ngưỡng visual gate.

### 4.2. Gap cho AI summary (Phase 2)

| # | Hạng mục | Thiết kế |
| :-: | :--- | :--- |
| A1 | `exco_ai_payload.json` | Script/module mới `src/report/exco_ai_payload.py` (hoặc thêm hàm vào `exco_visual_review.py`): build payload deterministic từ `extracted_data.json` + `exco_visual_review.json`: kpis, deltas (MoM/YoY), top movers, risk flags, bullets FA hiện có theo slide, review metrics, data-quality flags (CF missing, BS cash vs CF cash, inventory aging n/a…), source hashes. **Không chứa raw transaction/PII.** |
| A2 | Agent-on-demand (Mức A) | Quy trình: sau `run.py`, user gọi agent (hoặc tôi tự làm trong session tháng) → đọc `exco_ai_payload.json` + `exco_visual_review.md` + 13 PNG → viết `04_reports/<P>/exco_ai_summary.md` theo template cố định (mục 5). Có thể thêm `exco_ai_summary.json` để lưu model/prompt/hash. |
| A3 | Integrated script (Mức B, optional) | `src/report/exco_ai_summary.py`: CLI `--period YYYY-MM`; đọc payload; gọi LLM qua endpoint cấu hình bằng env (`DOAU_AI_BASE_URL`, `DOAU_AI_API_KEY`, `DOAU_AI_MODEL`) — dùng stdlib `urllib.request` (không cần package mới) hoặc `opencode run` headless nếu bạn dùng OpenCode; prompt versioned ở `src/report/prompts/exco_summary_v1.md`; validator (số phải có trong payload, đủ section, độ dài); fallback rule-based nếu lỗi; ghi `exco_ai_summary.md/.json`. `run.py` thêm flag `--with-ai-summary`; **không chặn** pipeline nếu AI fail (warning + fallback). |
| A4 | AI visual review | Tôi xem 13 ảnh slide (như hôm nay) và thêm mục `## AI visual review (draft)` vào `exco_visual_review.md` hoặc file riêng `exco_ai_review.md`: mỗi slide 1–2 bullet nhận xét cảm quan (mật độ, chữ khó đọc, điểm cần sửa). Không đổi gate số học tự động. |
| A5 | Tùy chọn đưa AI vào PPTX | (Chỉ nếu bạn muốn) thêm slide 14 "Management Discussion Points (AI-assisted draft)" vào sau slide 13 — cần thêm spec & test; mặc định **không** đưa vào PPTX, chỉ file md để duyệt trước. |

---

## 5. Template `exco_ai_summary.md` (đề xuất — bạn duyệt)

```markdown
# Monthly Executive Summary — <YYYY-MM> (AI-assisted draft)
> Generated: <timestamp> | Model/agent: <name/version> | Payload hash: <sha256> | Status: DRAFT — verify before distribution

## 1. Headline (6–8 bullets, mỗi bullet 1 câu, số lấy từ payload)
- Doanh thu tháng / MoM / YTD YoY
- Gross margin tháng vs YTD; COGS vs revenue
- EBITDA tháng/YTD; OPEX MoM
- Cash / NWC / Current Ratio
- AR / Inventory / AP điểm nóng
- Điều kiện tiên quyết / rủi ro lớn nhất

## 2. Key drivers (3–5 bullets)
- Driver tăng/giảm chính (SKU/customer/COGS/OPEX) kèm số

## 3. Cash Flow & Liquidity (bắt buộc — đọc từ `DOAU_Viz_<YYYY-MM>.xlsx` sheet `Cash_Flow`, đối chiếu `extracted_data.json.cash_flow`)
- CFO YTD / CFI / CFF, opening → closing cash, net change, `reconciliation_check`
- Các `wc_delta_*` đáng chú ý (AR, inventory, AP, accrued...) so với balance sheet
- Cảnh báo nếu `cash_and_equiv` (BS) khác `closing_cash` (CF) — nêu rõ "classification to be confirmed"

## 4. Watch items & risks (3–5 bullets)
- Rủi ro thanh khoản, AR quá hạn, tồn kho, margin âm, data gaps cần finance xác nhận

## 5. Questions for Finance / Management (3–5 câu hỏi)
- Câu hỏi hành động (owner/deadline/định nghĩa số liệu)

## 6. Slide-by-slide notes (1 bullet/slide — tùy chọn)
- Slide 04: ...
- ...

## Verification
- Nguồn: `DOAU_Viz_<YYYY-MM>.xlsx` (sheets dùng: `Monthly_PnL`, `KPI_Summary`, `Cash_Flow`, `AR_AP_BS`, `OPEX_YoY`, `Top_Customer_SKU`...) + `extracted_data.json` (hash) + `exco_visual_review.json` (hash)
- Mọi số trong mục 1–3 đã được đối chiếu tự động với payload (JSON ↔ workbook): PASS/FAIL
- Không thay thế số liệu/trên slide gốc; cần người duyệt trước khi gửi Exco.
```

---

## 6. Phases & Steps (đề xuất triển khai theo thứ tự)

| Phase | # | Việc | Output | Gate / Acceptance | Ước lượng |
| :---: | :-: | :--- | :--- | :--- | :---: |
| **P1 — 1 lệnh từ raw drop** | 1 | Sửa `prepare_monthly_input`: auto CF, fail-fast lỗi FS, xử lý nhiều file FS, auto-inherit `007-DOAU data` | Normalizer chắc tay | Unit tests: thiếu sheet/formula error → raise; auto CF copy đúng; 2 file FS → lỗi liệt kê; raw drop 2026-11 mô phỏng chạy pass | 0.5–1 session |
| | 2 | Thêm `--prepare` (+ `--auto-period`) vào `run.py`; gọi prepare trước resolve; manifest JSON | `run_manifest.json` | `python run.py --period 2026-11 --format exco --prepare --allow-missing-cf` (mô phỏng raw drop) → dừng trước bước ghi đè 03_audit; dùng fixture để test | 0.5 session |
| | 3 | Test + cập nhật README quickstart 1 lệnh; ghi rõ CF optional & policy | Docs + tests | `pytest` xanh; README chỉ còn 1 lệnh chuẩn | 0.3 session |
| **P2A — AI summary on-demand** | 4 | `exco_ai_payload.py` + JSON payload + hash; test payload deterministic & không chứa raw rows | `exco_ai_payload.json` | Payload build từ 2026-11 đúng schema; test với fixture | 0.5 session |
| | 5 | Quy trình agent: tôi viết `exco_ai_summary.md` cho 2026-11 (mẫu) + checklist duyệt + gắn vào thói quen tháng | `exco_ai_summary.md` mẫu | Bạn duyệt nội dung mẫu; mọi số verify PASS | 0.3 session |
| | 6 | (Tùy chọn) AI visual bullets vào `exco_visual_review.md` / `exco_ai_review.md` | Review bổ sung | Bạn duyệt format | 0.2 session/tháng |
| **P2B — AI trong 1 lệnh (optional)** | 7 | `exco_ai_summary.py` + prompt v1 + validator + fallback + `--with-ai-summary`; env config; log model/prompt/hash | `exco_ai_summary.md/.json` tự động | Chạy với key thật: PASS; tắt key: fallback + exit 0; số bịa → reject | 1–2 session |
| | 8 | (Tùy chọn) Slide 14 "Management Discussion Points" | PPTX 14 slide | Bạn duyệt; gate vẫn PASS 13 slide gốc | 0.5–1 session |
| **P3 — Lịch chạy / thông báo (optional)** | 9 | `scripts/run-monthly.ps1` + hướng dẫn Task Scheduler / folder watcher; thông báo (nếu chọn kênh) | Script + hướng dẫn | Chạy thử trigger → log + output đúng; không auto-send khi chưa duyệt | 0.5 session |
| **P4 — Chốt** | 10 | Chạy trọn vẹn 1 tháng thật tiếp theo (khi có file mới); đối chiếu số; handoff | Manifest + outputs tháng mới | Chỉ 1 lệnh; 13/13 slide PASS; summary có kiểm chứng; bạn mở PPTX kiểm tra | khi có kỳ mới |

**Tổng:** P1 ~1–1.5 session; P2A ~1 session; P2B ~1–2 session; P3 ~0.5 session.

---

## 7. Test & Verification plan

| Test | Nội dung |
| :--- | :--- |
| `test_prepare_auto_cf_and_fail_fast` | Fixture raw FS (thiếu 1 sheet) → `normalize_and_validate` raise `MissingDataError`, không tạo file; fixture đủ sheet + CF file → tìm đúng CF, copy sang `02_inputs/<YYYY>/<P>_CF.xlsm`; 2 file FS → raise liệt kê tên |
| `test_prepare_inherit_007` | Raw FS thiếu `007-DOAU data`, có `02_inputs/<prev>/<prev>_FS.xlsm` → tự inherit + warning trong preflight |
| `test_run_prepare_flag` | `run.py --prepare` gọi prepare trước resolve (mock/spy), `--auto-period` chọn period mới nhất, không gọi `input()` |
| `test_run_manifest` | Sau chạy (fixture/mocked stages) `run_manifest.json` có stages, sha256, gate status |
| `test_ai_payload_deterministic` | Payload từ fixture: schema keys, hash ổn định, không chứa raw `inventory_skus`/`rows` chi tiết |
| `test_ai_summary_validator` | Text chứa số không có trong payload → reject; thiếu section → reject; API lỗi → fallback rule-based, exit 0 |
| `test_exco_existing` | Giữ 17 test hiện tại xanh (13 slide, review gate, PPTX structure) |

**Verify thật (bắt buộc trước khi tuyên bố full auto):** chạy `--prepare` trên copy raw input của 2026-11 trong thư mục test tạm (không ghi đè `02_inputs/2026/`), so khớp checksum output với bản hiện tại; sau đó kỳ tháng mới đầu tiên chạy với file thật và lưu manifest. Không sửa/ghi đè dữ liệu lịch sử trong `02_inputs`, `03_audit_check`, `01_raw_drop`.

---

## 8. Rủi ro & giảm thiểu

| Rủi ro | Mức | Giảm thiểu |
| :--- | :---: | :--- |
| Tự động ghi đè `02_inputs/<P>_FS.xlsx` bằng file lỗi | Cao | Fail-fast trước khi ghi; ghi file tạm rồi atomic replace; giữ log/preflight; không xóa file cũ khi lỗi |
| Auto-detect nhầm file FS/CF khi folder có nhiều file | Trung bình | Quy tắc tên rõ ràng + lỗi liệt kê file + `--raw/--cf` override; không tự chọn khi mơ hồ |
| Excel COM treo/hộp thoại Update Links/Protected View | Trung bình | Giữ `DisplayAlerts=False`, `AskToUpdateLinks=False`; ghi timeout/retry; tài liệu nhắc đóng file Excel trước khi chạy |
| AI bịa số / sai ngữ cảnh | Cao (nếu không kiểm soát) | Payload whitelist + validator số + nhãn "AI-assisted draft" + người duyệt; AI không ghi đè slide/số |
| Gửi dữ liệu tài chính ra API ngoài | Cao (privacy) | Chỉ gửi payload tổng hợp đã verify (không raw Excel/PII); mặc định tắt; opt-in bằng env; hoặc dùng agent local; log rõ payload gửi gì |
| AI API lỗi/rate limit | Trung bình | Timeout ngắn, retry 1 lần, fallback deterministic, pipeline không fail |
| Model/prompt thay đổi làm output trôi | Thấp | Pin prompt version + model name + hash payload vào footer; lưu `.json` |
| Scheduler chạy khi file đang mở/đang ghi | Trung bình | Watcher kiểm tra không có `~$`/file lock + chờ ổn định 1 phút; log rõ; không auto-gửi |
| Người dùng quên CF → pipeline dừng | Thấp | Error message nêu rõ "thiếu CF: bỏ file *_CF* vào 01_raw_drop/<P>/ hoặc dùng --allow-missing-cf" |

---

## 9. Việc cần bạn chốt trước khi implement (Open decisions) — ĐÃ CHỐT (Rev 2, 2026-12-24)

| # | Quyết định | Trạng thái chốt |
| :-: | :--- | :--- |
| 1 | Một lệnh chuẩn `python run.py --period YYYY-MM --format exco --prepare` (auto FS/CF, fail-fast, inherit `007-DOAU data`) | ✅ **DUYỆT** — làm ở P1 (chạy tay, không scheduler) |
| 2 | CF thiếu: fail mặc định, vẫn có `--allow-missing-cf` | ✅ Theo đề xuất (fail mặc định) |
| 3 | AI summary mức A (agent-on-demand) — không dùng API external ở bước này | ✅ **DUYỆT P2A**; P2B (API/1 lệnh) **hoãn** tới khi user yêu cầu |
| 4 | AI output ra file riêng trước (`exco_ai_summary.md` + `.json`) | ✅ **CHỐT** — không thêm slide vào PPTX giai đoạn này |
| 5 | AI visual review ảnh từng slide | ⏸ Để mở (chỉ làm nếu user yêu cầu trong lần chạy summary) |
| 6 | Quyền riêng tư: không gửi dữ liệu ra API external | ✅ **CHỐT** — chỉ agent local đọc `DOAU_Viz` + artifacts |
| 7 | Lịch chạy/scheduler/thông báo | ⏸ **HOÃN** — vẫn chạy tay; P3 chưa làm |
| + | Nguồn summary phải gồm `03_audit_check/<YYYY-MM>/DOAU_Viz_<YYYY-MM>.xlsx` (CF statement trong sheet `Cash_Flow`) | ✅ **BẮT BUỘC** (điều chỉnh mới của user — xem mục 0.0) |

---

## 10. Definition of Done

- [ ] P1: chỉ với raw FS (+CF) trong `01_raw_drop/<P>/`, lệnh `python run.py --period <P> --format exco --prepare` cho ra `exco_visual_review.md` PASS + PPTX 13 slide + `run_manifest.json`; lỗi input dừng ngay với thông báo rõ, không ghi đè file cũ.
- [ ] P1: `pytest` xanh (17 test hiện tại + test mới); README cập nhật 1 lệnh.
- [ ] P2A: `exco_ai_summary.md` (+ `.json`) viết từ **`DOAU_Viz_<YYYY-MM>.xlsx` (đủ sheet `Cash_Flow`) + `extracted_data.json` + `exco_visual_review.json` + 13 ảnh slide**, ra file riêng; mọi số verify PASS và có nguồn (sheet/ô hoặc JSON key + số liệu CF/CFO/CFI/CFF/cash bridge); user duyệt bản 2026-11.
- [ ] P2B (hoãn): `--with-ai-summary` — chỉ mở khi user yêu cầu.
- [ ] P3 (hoãn): scheduler/script chạy tự động — chỉ mở khi user yêu cầu.
- [ ] Không sửa dữ liệu nguồn; không thêm dependency ngoài duyệt; checklists code-quality/file-hygiene/financial-audit có evidence; handoff ghi rõ file thay đổi + lệnh test + artifact.

---

## 11. Handoff

Sau khi implement: handoff gồm file thay đổi, lệnh test + kết quả, artifact tháng mẫu (`exco_ai_payload.json`, `exco_ai_summary.md`, `run_manifest.json`), quyết định đã chốt mục 9, và hướng dẫn 3 dòng cho tháng tiếp theo.
