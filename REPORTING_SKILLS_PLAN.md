# Plan — Ghi lại kỹ năng Reporting / PPTX / Chart thành Skills & Notes trong `skills-and-tool`

> **Ngày:** 2026-12-24
> **Owner / Agent:** OpenCode agent
> **Status:** IMPLEMENTED (2026-12-24) — user duyệt: chốt **13 slide**, có `SKILL.md` + `NOTES.md`, đặt tại `reporting-hub/`
> **Yêu cầu:** ghi lại thành markdown để học & tái dùng: render HTML, render PPTX (LibreOffice), tạo chart Plotly, tạo box/text editable trong PPTX, pipeline báo cáo tháng + điều kiện, cách chấm điểm/visual gate và đặt làm chuẩn mặc định trong `skills-and-tool`.
> **Workspace nguồn:** `DOAU` (chỉ đọc tham khảo; riêng phần chốt 13 slide đã cập nhật code + regenerate artifacts) · **Workspace đích:** `skills-and-tool` (đã ghi sau khi user duyệt)

---

## 1. Mục tiêu

1. Biến kinh nghiệm thực chiến của pipeline báo cáo DOAU thành bộ **skill markdown** chạy được cho agent + **learning notes** (tiếng Việt) cho user đọc học.
2. Phủ đủ 6 mảng user nêu:
   - Render HTML → PNG/PDF (Playwright Chromium)
   - Render PPTX → PDF/PNG để kiểm tra (LibreOffice headless + PyMuPDF)
   - Tạo chart bằng Plotly (inline SVG + PNG `scale=3` cho PPTX)
   - Tạo box/text/bảng **editable** trong PPTX (native shapes/tables, không phải ảnh)
   - Pipeline báo cáo tháng + điều kiện bắt buộc (fail-fast, traceability, không sửa số nguồn)
   - Cách "chấm điểm" chất lượng slide (visual review gate) và đặt ngưỡng làm mặc định
3. Đăng ký vào hub để lần sau agent tự chọn đúng skill/route (`hub-manifest.json`, `hub-router.json`, `skills-index-summary.json`) và ghi memory pattern tái dùng.
4. **Không** copy số liệu tài chính, PII hay đường dẫn máy cụ thể vào hub; code mẫu được generic hóa.

---

## 2. Phạm vi

**Trong phạm vi**
- Thư mục mới `skills-and-tool/reporting-hub/` gồm 1 umbrella skill + 6 sub-skill, mỗi skill có `SKILL.md` (hướng dẫn cho agent) và `NOTES.md` (bài học cho user).
- Cập nhật metadata hub: `hub-manifest.json`, `mcp-registry/hub-router.json`, `skills-index-summary.json`, `README.md` (mục lục tầng), có thể thêm checklist `evals/checklists/report-deliverable.md`.
- Cập nhật memory: `agent-memory/global/learned-patterns.md` + tạo `agent-memory/projects/doau/{context,decisions,bugs}.md` (và `project-map.json`).
- Chạy `verify-hub.ps1` và `evals/run-evals.ps1` sau khi ghi.

**Ngoài phạm vi (không làm ở bước này)**
- Không sửa `src/`, `run.py`, test hay tái tạo `04_reports/2026-11/`.
- Không implement P1/P2A trong `FULL_AUTOMATION_AND_AI_SUMMARY_PLAN.md` (AI summary) — chỉ ghi nguyên tắc vào notes pipeline.
- Không cài package mới, không viết scheduler/watcher, không gọi API ngoài.
- Không commit/push git cho `skills-and-tool` khi chưa được yêu cầu.
- Không chép raw Excel / số liệu doanh thu, lợi nhuận, cash... vào tài liệu hub.
- Không tạo thêm script chạy trong `skills-and-tool/tools` (chỉ markdown + snippet); nếu user muốn script thực thi, làm ở phase sau.

---

## 3. Cấu trúc dự kiến trong `skills-and-tool`

```text
skills-and-tool/
├── reporting-hub/
│   ├── SKILL.md                         # Umbrella: khi nào dùng, sơ đồ chọn skill, thứ tự pipeline
│   ├── html-render-pipeline/
│   │   ├── SKILL.md                     # Quy trình render HTML -> PNG/PDF + check overflow
│   │   └── NOTES.md
│   ├── plotly-chart-export/
│   │   ├── SKILL.md                     # Inline SVG + Plotly PNG scale=3 + data-chart-spec
│   │   └── NOTES.md
│   ├── pptx-native-export/
│   │   ├── SKILL.md                     # DOM -> PPTX native editable, font embed, table width
│   │   └── NOTES.md
│   ├── pptx-render-verify/
│   │   ├── SKILL.md                     # LibreOffice headless -> PDF -> PNG + kiểm tra font
│   │   └── NOTES.md
│   ├── visual-quality-gate/
│   │   ├── SKILL.md                     # Metrics, ngưỡng mặc định, cách chấm PASS/WARN/FAIL
│   │   └── NOTES.md
│   └── monthly-report-pipeline/
│       ├── SKILL.md                     # Quy trình tháng, điều kiện fail-fast, artifact
│       └── NOTES.md
├── hub-manifest.json                    # Thêm layer id 18: reporting-hub (active)
├── mcp-registry/hub-router.json         # Thêm route report_visual_pipeline
├── skills-index-summary.json            # Thêm 7 entry (umbrella + 6 sub-skill)
├── evals/checklists/report-deliverable.md   # (đề xuất) checklist nghiệm thu báo cáo/slide
├── agent-memory/global/learned-patterns.md  # Thêm PATTERN-004..008
└── agent-memory/projects/doau/          # context.md / decisions.md / bugs.md + project-map.json
```

**Định dạng mỗi skill**
- `SKILL.md`: YAML frontmatter `name` + `description`; khi nào dùng / khi nào không; điều kiện đầu vào; các bước (lệnh + pseudo-code); tiêu chí verify; pitfalls; link tới code DOAU (dùng path tương đối `src/report/...`, không hardcode `C:\Users\...`).
- `NOTES.md`: giải thích tiếng Việt để học — mental model, sơ đồ luồng, đoạn code cốt lõi đã rút gọn, lỗi thường gặp và cách tránh, mini checklist tự kiểm.
- Độ dài gọn (~150–300 dòng/tài liệu), ưu tiên link tới nguồn thay vì dán cả file dài; tuyệt đối không chứa số liệu thực của DOAU.

---

## 4. Nội dung từng module (nguồn kiến thức từ DOAU)

| # | Skill | Nội dung chính sẽ ghi | Nguồn trong DOAU |
| :-: | :--- | :--- | :--- |
| 1 | `html-render-pipeline` | Canvas 16:9 (20×11.25 in ≡ 1920×1080 px @96dpi); Playwright Chromium; chờ `document.fonts.ready` + ảnh + chart spec; tắt animation; screenshot từng `.slide` ra `rendered_pages/exco_slide_NN.png`; kiểm tra overflow/overlap bằng JS trước khi chụp; Exco `export_pdf=False`, CFA có PDF vector; fallback font & lỗi thường gặp | `src/report/render_playwright.py`, `chart_assets.py`, `README.md` |
| 2 | `plotly-chart-export` | `data-chart-spec` là source of truth; `exco_charts.py` sinh cả inline SVG lẫn Plotly spec; render PNG bằng Kaleido `scale=3`, kích thước khớp box DOM; trục/đơn vị/nhãn tường minh, headroom +18%, grid ngang mờ, nền trắng, tránh clip label; naming `plotly_charts/slide_NN_kind_n.png`; xuất SVG rời `chart_assets/` | `src/report/plotly_charts.py`, `exco_charts.py`, `chart_assets.py`; hub `web-design-hub/chart-design-standard/SKILL.md` |
| 3 | `pptx-native-export` | Quy đổi DOM rect → inch (`px/96`); card bo góc → shape; text → text box nhiều paragraph/run; KPI strip/stat tile; bảng → native table; chart → ảnh Plotly; chỉ logo + nền cover (đã che text) là ảnh; **run-level font** `Aptos`/`Aptos Bold`, size theo từng slide (`SLIDE_STYLE_VARS`), line spacing exact `Pt(font_pt×1.2)`, margin 0, word_wrap, vertical anchor; **bảng**: lấy `column_widths` từ đúng 1 hàng (bug selector `tr:first-child th, td` cộng dồn header+body → bảng nửa chiều rộng), cell margin 0.04in; **embed font** hậu xử lý OOXML: thêm `ppt/fonts/fontN.fntdata`, `presentation.xml` (`embedTrueTypeFonts="true"` + `embeddedFontLst`), `.rels`, `[Content_Types].xml` (Extension `fntdata`); đóng file tạm trên Windows trước khi đọc | `src/report/generate_exco_report.py` (`export_exco_pptx`, `_embed_pptx_fonts`, `SLIDE_STYLE_VARS`), `exco_format.py`, `src/report/assets/fonts/` |
| 4 | `pptx-render-verify` | Vì sao cần render lại; LibreOffice headless `soffice --headless --convert-to pdf` với user profile riêng; render PDF → PNG bằng PyMuPDF; kiểm tra PDF font list thấy `Aptos` (chứng minh embed hoạt động); so sánh cạnh nhau với deck reference; lưu ý Windows (full path, timeout, lock profile), PowerPoint COM `0x80080005` không đáng tin | `exco_visual_review.py` (`check_pptx_structure`), `generate_exco_report.py`, script render dùng trong quá trình verify |
| 5 | `visual-quality-gate` | Bộ metrics & ngưỡng mặc định: content fill ≥75%, visual share ≥55% (slide dữ liệu), bottom gap ≤8%, takeaway ≤22%, clip/overlap/overflow = 0, chart chính ≥300 px, table font ≥11.5 px, bullet font ≥13 px; phân loại slide (cover/toc/summary/data) để áp ngưỡng; output `exco_visual_review.md/.json`; FAIL chặn pipeline; `check_pptx_structure` (số slide, cover shapes/pictures, embedded fonts) + `record_pptx_check`; cách hiệu chỉnh ngưỡng từ deck reference; hướng xử lý khi slide fail | `src/report/exco_visual_review.py`, `src/report/tests/test_exco_visual_review.py` |
| 6 | `monthly-report-pipeline` | Quy trình tháng: `01_raw_drop/YYYY-MM` → `prepare_monthly_input` (`--dry-run` rồi apply) → `python run.py --period YYYY-MM --format exco|all`; điều kiện bắt buộc/fail-fast: đủ FS, CF bắt buộc (chỉ override khi có `--allow-missing-cf`), period đúng, extract/reconcile từ `DOAU_Viz` workbook, không hardcode số, không sửa dữ liệu nguồn, tiền dùng `Decimal`; thứ tự: `generate_exco_report` → `export_inline_chart_svgs` → `render_multi_page_report(exco_mode=True, export_pdf=False)` → `review_exco_visuals(expected_slides=15)` → `export_exco_pptx` → `check_pptx_structure` → `record_pptx_check`; nguyên tắc data-quality (không bịa claim aging khi thiếu field, ghi rõ chênh lệch cần xác nhận); quy tắc AI summary (chạy tay, nguồn `DOAU_Viz_YYYY-MM.xlsx` gồm sheet `Cash_Flow`, xuất file riêng trước, không scheduler); lưu ý deck reference 13 slide vs chuẩn 15 slide đang chờ user chốt | `run.py`, `paths.py`, `prepare_monthly_input.py`, `extract_from_viz.py`, `FULL_AUTOMATION_AND_AI_SUMMARY_PLAN.md`, `EXCO_REPORT_MASTER_PLAN.md`, `README.md` |

---

## 5. Đăng ký hub & memory

1. **`hub-manifest.json`**: thêm layer mới `id: 18`, `name: "reporting-hub"`, `status: "active"`, `path: "reporting-hub"`, `entry: "reporting-hub/SKILL.md"`.
2. **`mcp-registry/hub-router.json`**: thêm route `report_visual_pipeline` (intent `reporting`, priority ~65 — không đè `feature_build_end_to_end` 80), trigger keywords: `pptx`, `powerpoint`, `libreoffice`, `render html`, `html sang ảnh`, `plotly png`, `editable pptx`, `slide editable`, `visual review`, `báo cáo tháng exco`, `monthly presentation report`...; protocol trỏ `reporting-hub/SKILL.md` + 6 sub-skill + checklist mới; `skills` liệt kê các skill ID mới + `hub-workflow`, `hub-file-rules`.
3. **`skills-index-summary.json`**: thêm 7 entry (umbrella + 6 sub-skill) đúng path đã tạo.
4. **`evals/checklists/report-deliverable.md`** (đề xuất): checklist nghiệm thu nhanh — render HTML sạch, PPTX đủ slide/native editable/embed font, visual review PASS, số liệu trace được về nguồn, không PII/số liệu thật trong docs.
5. **`README.md`** (và `HUB_MASTER_GUIDE.md` nếu có danh sách tầng): thêm 1 dòng mô tả `reporting-hub` + route mới; giữ thay đổi tối thiểu.
6. **Memory**:
   - `agent-memory/global/learned-patterns.md`: thêm các pattern tái dùng (vd: embed font vào PPTX bằng hậu xử lý OOXML; map DOM rect → native PPTX; verify PPTX bằng LibreOffice + font embedded; bảng native PPTX lấy column width từ 1 hàng; visual gate + hiệu chỉnh ngưỡng theo deck reference).
   - `agent-memory/projects/doau/{context,decisions,bugs}.md`: stack, artifact paths dạng tổng quát, quyết định (15 slide, Exco không xuất PDF, embed Aptos, AI summary manual-only), bug đã gặp (selector column width, khóa file tạm khi embed font, PowerPoint COM lỗi). Không ghi số liệu tài chính/PII; đăng ký project vào `project-map.json` (cần user OK vì chứa workspace path máy này).

---

## 6. Các bước thực hiện & gate

| Bước | Việc | Output | Gate |
| :-: | :--- | :--- | :--- |
| 0 | User duyệt plan này + chốt câu hỏi mục 8 | — | **Approval bắt buộc** (ghi ra ngoài workspace DOAU) |
| 1 | Tạo `reporting-hub/SKILL.md` + skeleton 6 thư mục | Umbrella + cây thư mục | Link nội bộ đúng; không có path máy cụ thể |
| 2 | Viết nội dung 6 sub-skill (`SKILL.md` + `NOTES.md`) theo bảng mục 4 | 13 file markdown | Đối chiếu lại code DOAU: mọi con số/ngưỡng/tên hàm/flow đúng; không có số liệu doanh nghiệp |
| 3 | Cập nhật manifest/router/index/checklist/README | Metadata hub | `verify-hub.ps1` PASS |
| 4 | Cập nhật learned-patterns + project memory DOAU | Memory files | Không PII/số liệu; `verify-hub.ps1` PASS |
| 5 | Kiểm tra tổng thể | Báo cáo handoff | `evals/run-evals.ps1` PASS + rà soát thủ công đường dẫn link & nội dung |

**Kiểm tra tự động sau khi ghi**
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Acer\Desktop\My carrer\skills-and-tool\verify-hub.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Acer\Desktop\My carrer\skills-and-tool\evals\run-evals.ps1"
```
- Quét nhanh tài liệu mới: không chứa `C:\Users\`, không chứa số tiền/số liệu thực, không chứa token/PII; các link tương đối trỏ đúng file tồn tại.
- Không chạy lại pipeline DOAU, không đụng `04_reports/2026-11` → không cần regenerate/verify lại artifacts.

---

## 7. Rủi ro & giảm thiểu

| Rủi ro | Giảm thiểu |
| :--- | :--- |
| Lẫn số liệu tài chính DOAU vào tài liệu hub | Chỉ mô tả phương pháp/quy tắc; dùng placeholder chung; rà soát cuối bằng grep số liệu/path |
| Hardcode đường dẫn máy vào hub (vi phạm hub rules) | Dùng đường dẫn tương đối trong hub; tham chiếu code DOAU theo `src/report/...` |
| Tài liệu trùng lặp/lỗi thời khi code đổi | Ghi ngày + nguồn tham chiếu; ưu tiên link tới file gốc; ghi rõ "áp dụng cho pipeline Exco 15 slide bản 2026-12-24" |
| Đổi metadata hub làm vỡ router/validator | Cập nhật đúng schema hiện có; chạy `verify-hub.ps1` + `evals/run-evals.ps1`; priority route không đè route khác |
| Ghi đè/sửa nhầm file trong hub | Chỉ thêm file mới trong `reporting-hub/`; sửa metadata đúng mục bằng edit tối thiểu; không đụng repo con/vendored skills |
| Việc ngoài workspace bị coi là chưa được phép | Chỉ thực hiện sau khi user duyệt plan này |

---

## 8. Câu hỏi cần user chốt trước khi làm

1. **Vị trí & tên:** tạo hub riêng `reporting-hub/` (giống `web-design-hub/`, khuyến nghị) hay đặt trong `agent-runtime/skills/` để OpenCode tự thấy skill? *(Đề xuất: `reporting-hub/` + đăng ký router/index.)*
2. **Ngôn ngữ:** giải thích tiếng Việt, code/comment/thuật ngữ tiếng Anh (theo rule hiện tại) — ổn không?
3. **Mức chi tiết:** `SKILL.md` (agent dùng được) + `NOTES.md` (bài học cho bạn) cho từng module — hay chỉ cần notes học đơn giản hơn? *(Đề xuất: cả hai.)*
4. **Memory:** có muốn tạo `agent-memory/projects/doau/` + thêm route/checklist mới không, hay chỉ viết notes trong `reporting-hub/`?
5. **Slide 13 vs 15:** ghi chuẩn "15 slide" (hiện tại) hay chờ bạn chốt bỏ slide 14–15 (13 slide) rồi mới viết phần này?
6. **Có cần script mẫu chạy được** (vd helper LibreOffice render) đính vào module không, hay chỉ markdown + snippet?

---

## 9. Definition of Done

- [ ] `reporting-hub/` có đủ umbrella + 6 module, mỗi module có `SKILL.md` + `NOTES.md`, nội dung khớp code DOAU hiện tại.
- [ ] `hub-manifest.json`, `hub-router.json`, `skills-index-summary.json`, README (+ checklist đề xuất) đã cập nhật; `verify-hub.ps1` PASS; `evals/run-evals.ps1` PASS.
- [ ] Memory cập nhật (patterns + project DOAU) không chứa số liệu/PII.
- [ ] Không thay đổi file nào trong DOAU source/artifacts; không có dependency mới.
- [ ] Handoff ghi rõ file tạo/sửa, lệnh verify + kết quả, câu hỏi còn mở.

---

## 10. Handoff dự kiến

Xem `agent-runtime/templates/handoff.md` của hub; báo cáo bằng tiếng Việt, liệt kê file tạo/sửa trong `skills-and-tool`, kết quả `verify-hub.ps1` & `evals/run-evals.ps1`, và xác nhận không đụng tới DOAU artifacts.
