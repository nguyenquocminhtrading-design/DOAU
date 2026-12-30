# CHANGE PLAN — Exco 2026-11 visual tweaks (Slide 4, 8, 10, 15)

> **Date:** 2026-12-30
> **Owner / Agent:** OpenCode agent
> **Status:** DONE — independent audit APPROVED (0 Critical/High/Medium blocking; 4 Low backlog); awaiting user sign-off before merge/ship
> **Workspace:** `C:\Users\Acer\Desktop\Dan on food\DOAU` · branch `feature/exco-yoy-mix-redesign`
> **Risk:** Medium (presentation layout/data-visual only; no new numbers or source changes)

## Requested changes (user)
1. **Slide 4** — Cumulative YTD chart should compare **EBITDA only** (prior year vs current year), not Revenue + EBITDA.
2. **Slide 8** — P&L YoY chart should **drop the 2 EBITDA categories** (EBITDA Nov, EBITDA YTD); keep Rev / GP Nov & YTD.
3. **Slide 10** — COGS Structure table: **remove the Mix 25 → 26 column**; remove the stale footnote reference to YTD mix.
4. **Slide 15** — Thank You slide: **add background image** (factory photo + dark overlay, matching cover), and ensure it is a native background picture in exported PPTX.

## Implementation
- `src/report/exco_charts.py`
  - `quarterly_cumulative_yoy_svg`: series reduced to `EBITDA 2025 ($M)` + `EBITDA 2026 ($M)` (amber/red); title/spec title updated to `Cumulative YTD EBITDA — 2025 vs 2026 ($M)`.
  - `pl_yoy_svg`: removed EBITDA categories/values; now 4 categories `Rev Nov`, `Rev YTD`, `GP Nov`, `GP YTD`; no longer requires prior-year EBITDA for the chart.
- `src/report/generate_exco_report.py`
  - Slide 4 card heading/subtitle → `Cumulative YTD EBITDA — 2025 vs 2026`.
  - Slide 10 COGS table: removed mix cells + `Mix 25 → 26` header; footnote no longer says "YTD mix shown in the table above."
  - Thank You: `.thankyou-body` now layered with `.thankyou-bg` (factory.jpg, 30% opacity), `.thankyou-overlay` (navy gradient), `.thankyou-content` (texts + red rule).
  - `_EXTRACT_JS` adds `is_closing`, `closing_bg`, `closing_rule`; `export_exco_pptx` screenshots the `.thankyou-body` background (content hidden, `omit_background=True`) as a native picture, then draws the red rule shape + native text boxes on top.
- `README.md`: noted the 4 visual tweaks (chart scope, COGS table columns, Thank You background picture).
- Tests: `test_exco_chart_assets.py::test_requested_chart_table_and_thankyou_tweaks`; `test_exco_pptx_export.py` asserts slide 15 has logo + background picture.

## Acceptance criteria / verification
- Slide 4 chart spec has 2 series only, both EBITDA; no Revenue series; card heading "Cumulative YTD EBITDA — 2026 vs 2027" in fixture test.
- Slide 8 chart spec has 4 categories and no EBITDA categories.
- Slide 10 table has 5 columns (`COGS line`, `YTD 2025`, `YTD 2026`, `Δ $`, `Δ %`) in PPTX; "Mix 25" absent.
- Slide 15 HTML contains `thankyou-bg` with data-image URI; PPTX slide 15 has 2 pictures: logo (1.11×0.72 in) + background picture (18.88×9.66 in).
- `python run.py --period 2026-11 --format exco` PASS (OK=10/WARN=0/MISSING=0/ERROR=0); visual review gate PASS 0 FAIL / 0 WARN; PPTX structural check PASS; full pytest PASS.
- Source `SALES/DOAU (6).xlsx` unchanged SHA-256 `1a926d69...53c7`.

## Independent audit (hub-reviewer, fresh context) — APPROVED
- 0 Critical/High/Medium blocking findings; 4 Low backlog (not blocking):
  1. `exco_charts.py` cumulative chart series legend names hardcode 2025/2026 while card heading uses dynamic prior_year/year (pre-existing pattern; fixture run shows heading 2026 vs 2027 with legend 2025/2026).
  2. Test slide 10 only checks absence of Mix 25/stale footnote; could also assert the 5 exact headers.
  3. Test slide 15 only checks 2 pictures; could assert background dimensions/z-order.
  4. Closing-slide background path relies on Playwright `locator.screenshot(omit_background=True)` (verified via export test + rendered images, no issue).
- Same-model limitation: no different-model audit evidence; explicit human sign-off required before merge/ship.
