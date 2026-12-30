"""Monthly visual QA loop for the Exco deck.

Renders/reads the HTML deck with Playwright, measures layout density per slide,
writes ``exco_visual_review.md`` + ``.json`` with short bullet findings and acts
as a gate (FAIL raises). Also checks the exported PPTX structure.
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

# Density thresholds agreed in EXCO_REPORT_MASTER_PLAN.md (section 3.2)
MIN_CONTENT_FILL = 75.0
WARN_CONTENT_FILL = 65.0
MIN_VISUAL_SHARE = 55.0
WARN_VISUAL_SHARE = 45.0
MAX_BOTTOM_GAP = 8.0
WARN_BOTTOM_GAP = 15.0
MAX_TAKEAWAY_SHARE = 22.0
WARN_TAKEAWAY_SHARE = 30.0
MIN_CHART_HEIGHT = 300.0
WARN_CHART_HEIGHT = 240.0
MIN_TABLE_FONT = 11.5
FAIL_TABLE_FONT = 10.5
MIN_BULLET_FONT = 13.0
FAIL_BULLET_FONT = 12.0

CONTROL_SLIDES = {2}
CLOSING_SLIDES = {15}
CHART_HEIGHT_SLIDES = set(range(4, 15))  # slides 4-14 carry the primary charts

METRICS_JS = r"""
el => {
  const body = el.querySelector('.exco-body');
  const rect = e => { const r = e.getBoundingClientRect(); return {x: r.left, y: r.top, right: r.right, bottom: r.bottom, w: r.width, h: r.height}; };
  if (!body) {
    const coverText = (el.querySelector('.cover-content') || el).innerText || '';
    return {
      is_cover: true,
      title: '',
      cover_svg_count: el.querySelectorAll('svg').length,
      cover_chip_count: el.querySelectorAll('.cover-chip,.cover-chips').length,
      cover_kpi_text_count: /\bMoM\b|EBITDA|\bGM\s*[-+$]/.test(coverText) ? 1 : 0
    };
  }
  const br = rect(body);
  const bodyArea = Math.max(1, br.w * br.h);
  const visible = e => { const s = getComputedStyle(e); return s.display !== 'none' && s.visibility !== 'hidden'; };
  const clip = r => ({x: Math.max(r.x, br.x), y: Math.max(r.y, br.y), right: Math.min(r.right, br.right), bottom: Math.min(r.bottom, br.bottom)});
  const toRel = r => ({x: r.x - br.x, y: r.y - br.y, w: Math.max(0, r.right - r.x), h: Math.max(0, r.bottom - r.y)});
  const collect = sel => [...body.querySelectorAll(sel)].filter(visible).map(e => toRel(clip(rect(e)))).filter(r => r.w > 1 && r.h > 1);
  const inkRects = collect('table, svg, .exco-bullets, .kpi-strip, .stat-tile, .agenda-group, .master-footnote, .card-heading');
  const visualRects = collect('table, svg');
  const takeawayRects = collect('.takeaway');
  const unionArea = rects => {
    if (!rects.length) return 0;
    const xs = [...new Set(rects.flatMap(r => [r.x, r.x + r.w]))].sort((a, b) => a - b);
    let area = 0;
    for (let i = 0; i < xs.length - 1; i++) {
      const x0 = xs[i], x1 = xs[i + 1];
      if (x1 - x0 < 0.5) continue;
      const spans = rects.filter(r => r.x <= x0 + 0.5 && r.x + r.w >= x1 - 0.5).map(r => [r.y, r.y + r.h]).sort((a, b) => a[0] - b[0]);
      let covered = 0, curS = null, curE = null;
      for (const [s, e] of spans) {
        if (curS === null) { curS = s; curE = e; }
        else if (s <= curE) { curE = Math.max(curE, e); }
        else { covered += curE - curS; curS = s; curE = e; }
      }
      if (curS !== null) covered += curE - curS;
      area += covered * (x1 - x0);
    }
    return area;
  };
  const contentFill = unionArea(inkRects) / bodyArea * 100;
  const visualShare = unionArea(visualRects) / bodyArea * 100;
  const takeawayShare = unionArea(takeawayRects) / bodyArea * 100;
  const bottom = inkRects.reduce((m, r) => Math.max(m, r.y + r.h), 0);
  const bottomGap = (br.h - bottom) / br.h * 100;

  const textSel = '.exco-header-title,.exco-header-sub,.exco-slide-num,.card-heading,.exco-bullets li,th,td,.stat-value,.stat-label,.takeaway-label,.cover-brand,.cover-tagline,.cover-title,.cover-period';
  const clips = [];
  for (const e of el.querySelectorAll(textSel)) {
    if (!visible(e)) continue;
    if (e.scrollWidth > e.clientWidth + 2 || e.scrollHeight > e.clientHeight + 2) {
      clips.push((e.className || e.tagName) + ': ' + (e.innerText || '').slice(0, 48));
    }
  }

  const blocks = [...new Set([...body.querySelectorAll('table, svg, .exco-bullets, .kpi-strip, .stat-tile, .agenda-group, .card-heading, .takeaway')])].filter(visible);
  const overlaps = [];
  for (let i = 0; i < blocks.length; i++) {
    for (let j = i + 1; j < blocks.length; j++) {
      const a = blocks[i], b = blocks[j];
      if (a.contains(b) || b.contains(a)) continue;
      const ra = rect(a), rb = rect(b);
      const w = Math.min(ra.right, rb.right) - Math.max(ra.x, rb.x);
      const h = Math.min(ra.bottom, rb.bottom) - Math.max(ra.y, rb.y);
      if (w > 3 && h > 3) overlaps.push((a.className || a.tagName) + ' x ' + (b.className || b.tagName));
    }
  }

  let overflowCount = 0;
  for (const e of body.querySelectorAll('*')) {
    if (!visible(e)) continue;
    const r = e.getBoundingClientRect();
    if (r.width < 1 || r.height < 1) continue;
    if (r.bottom > br.bottom + 2 || r.top < br.top - 2 || r.right > br.right + 2 || r.left < br.left - 2) overflowCount++;
  }

  const fontSizes = sel => [...body.querySelectorAll(sel)].filter(visible).map(e => parseFloat(getComputedStyle(e).fontSize)).filter(n => !isNaN(n));
  const tableFonts = [...fontSizes('td'), ...fontSizes('th')];
  const bulletFonts = fontSizes('.exco-bullets li');
  const chartHeights = [...body.querySelectorAll('svg[data-chart-spec]')].filter(visible).map(e => e.getBoundingClientRect().height);
  const takeawayTexts = [...body.querySelectorAll('.takeaway .exco-bullets li, .exco-card.analysis .exco-bullets li')]
    .map(li => li.innerText.replace(/^\u2022\s*/, '').replace(/\s+/g, ' ').trim())
    .filter(Boolean);
  const titleEl = el.querySelector('.exco-header-title');
  return {
    is_cover: false,
    title: titleEl ? titleEl.innerText.trim() : '',
    content_fill_pct: Math.round(contentFill * 10) / 10,
    visual_share_pct: Math.round(visualShare * 10) / 10,
    bottom_gap_pct: Math.round(Math.max(0, bottomGap) * 10) / 10,
    takeaway_share_pct: Math.round(takeawayShare * 10) / 10,
    chart_max_height_px: chartHeights.length ? Math.round(Math.max(...chartHeights)) : 0,
    chart_count: chartHeights.length,
    text_clip_count: clips.length,
    text_clip_details: clips.slice(0, 5),
    overlap_count: overlaps.length,
    overlap_details: overlaps.slice(0, 5),
    overflow_count: overflowCount,
    min_table_font_px: tableFonts.length ? Math.min(...tableFonts) : null,
    min_bullet_font_px: bulletFonts.length ? Math.min(...bulletFonts) : null,
    takeaway_texts: takeawayTexts.slice(0, 4)
  };
}
"""


def _evaluate_slide(
    index: int,
    metrics: dict,
    control_slides: set[int],
    chart_slides: set[int],
    closing_slides: set[int] | None = None,
) -> dict:
    closing = closing_slides if closing_slides is not None else CLOSING_SLIDES
    review: dict = {
        "slide": index,
        "title": metrics.get("title", ""),
        "kind": "cover"
        if metrics.get("is_cover")
        else (
            "closing"
            if index in closing
            else ("control" if index in control_slides else "data")
        ),
        "status": "PASS",
        "fails": [],
        "warns": [],
        "metrics": metrics,
    }
    fails: list[str] = review["fails"]
    warns: list[str] = review["warns"]

    if metrics.get("is_cover"):
        if metrics.get("cover_svg_count", 0):
            fails.append(
                f"cover contains {metrics['cover_svg_count']} inline <svg> (risk of baked text in PPTX)"
            )
        if metrics.get("cover_chip_count", 0):
            fails.append(
                f"cover still shows {metrics['cover_chip_count']} KPI chip element(s) (expected none)"
            )
        if metrics.get("cover_kpi_text_count", 0):
            fails.append("cover still shows KPI chip text (MoM / GM / EBITDA)")
        review["status"] = "FAIL" if fails else "PASS"
        return review

    fill = float(metrics.get("content_fill_pct", 0.0))
    if review["kind"] != "closing":
        if fill < WARN_CONTENT_FILL:
            fails.append(f"content_fill {fill:.1f}% < {WARN_CONTENT_FILL:.0f}%")
        elif fill < MIN_CONTENT_FILL:
            warns.append(f"content_fill {fill:.1f}% < target {MIN_CONTENT_FILL:.0f}%")

    if review["kind"] == "data":
        visual = float(metrics.get("visual_share_pct", 0.0))
        if visual < WARN_VISUAL_SHARE:
            fails.append(f"visual_share {visual:.1f}% < {WARN_VISUAL_SHARE:.0f}%")
        elif visual < MIN_VISUAL_SHARE:
            warns.append(f"visual_share {visual:.1f}% < target {MIN_VISUAL_SHARE:.0f}%")

    gap = float(metrics.get("bottom_gap_pct", 0.0))
    takeaway = float(metrics.get("takeaway_share_pct", 0.0))
    if review["kind"] != "closing":
        if gap > WARN_BOTTOM_GAP:
            fails.append(f"bottom_gap {gap:.1f}% > {WARN_BOTTOM_GAP:.0f}%")
        elif gap > MAX_BOTTOM_GAP:
            warns.append(f"bottom_gap {gap:.1f}% > target {MAX_BOTTOM_GAP:.0f}%")
        if takeaway > WARN_TAKEAWAY_SHARE:
            fails.append(f"takeaway_share {takeaway:.1f}% > {WARN_TAKEAWAY_SHARE:.0f}%")
        elif takeaway > MAX_TAKEAWAY_SHARE:
            warns.append(
                f"takeaway_share {takeaway:.1f}% > target {MAX_TAKEAWAY_SHARE:.0f}%"
            )

    if int(metrics.get("text_clip_count", 0)) > 0:
        fails.append(f"text clipped: {metrics.get('text_clip_details')}")
    if int(metrics.get("overlap_count", 0)) > 0:
        fails.append(f"overlap: {metrics.get('overlap_details')}")
    if int(metrics.get("overflow_count", 0)) > 0:
        fails.append(f"{metrics['overflow_count']} elements overflow the slide body")

    if index in chart_slides:
        height = float(metrics.get("chart_max_height_px", 0.0))
        if height < WARN_CHART_HEIGHT:
            fails.append(
                f"main chart height {height:.0f}px < {WARN_CHART_HEIGHT:.0f}px"
            )
        elif height < MIN_CHART_HEIGHT:
            warns.append(
                f"main chart height {height:.0f}px < target {MIN_CHART_HEIGHT:.0f}px"
            )

    table_font = metrics.get("min_table_font_px")
    if table_font is not None:
        if float(table_font) < FAIL_TABLE_FONT:
            fails.append(f"table font {float(table_font):.1f}px < {FAIL_TABLE_FONT}px")
        elif float(table_font) < MIN_TABLE_FONT:
            warns.append(
                f"table font {float(table_font):.1f}px < target {MIN_TABLE_FONT}px"
            )
    bullet_font = metrics.get("min_bullet_font_px")
    if bullet_font is not None:
        if float(bullet_font) < FAIL_BULLET_FONT:
            fails.append(
                f"bullet font {float(bullet_font):.1f}px < {FAIL_BULLET_FONT}px"
            )
        elif float(bullet_font) < MIN_BULLET_FONT:
            warns.append(
                f"bullet font {float(bullet_font):.1f}px < target {MIN_BULLET_FONT}px"
            )

    review["status"] = "FAIL" if fails else ("WARN" if warns else "PASS")
    return review


def _review_markdown(period: str, reviews: list[dict], generated: str) -> str:
    fails = sum(1 for r in reviews if r["status"] == "FAIL")
    warns = sum(1 for r in reviews if r["status"] == "WARN")
    gate = "FAIL" if fails else "PASS"
    lines = [
        f"# Exco Visual Review — {period}",
        "",
        f"> Generated: {generated} | Gate: **{gate}** | Slides: {len(reviews)} | Fail: {fails} | Warn: {warns}",
        "",
        "## Summary",
        "",
        "| # | Slide | Kind | Fill % | Visual % | Bottom gap % | Takeaway % | Chart px | Clip | Overlap | Status |",
        "| :-: | :--- | :---: | ---: | ---: | ---: | ---: | ---: | :-: | :-: | :---: |",
    ]
    for r in reviews:
        m = r["metrics"]
        title = str(r["title"] or ("Cover" if r["kind"] == "cover" else "")).replace(
            "|", "\\|"
        )
        if len(title) > 58:
            title = title[:55] + "…"
        if r["kind"] == "cover":
            lines.append(
                f"| {r['slide']:02d} | {title} | cover | — | — | — | — | — | — | — | {r['status']} |"
            )
        else:
            lines.append(
                f"| {r['slide']:02d} | {title} | {r['kind']} | {m['content_fill_pct']:.1f} | {m['visual_share_pct']:.1f} | "
                f"{m['bottom_gap_pct']:.1f} | {m['takeaway_share_pct']:.1f} | {int(m['chart_max_height_px'])} | "
                f"{int(m['text_clip_count'])} | {int(m['overlap_count'])} | {r['status']} |"
            )
    lines += ["", "## Slide notes", ""]
    for r in reviews:
        m = r["metrics"]
        heading = f"### Slide {r['slide']:02d} — {r['title'] or 'Cover'}"
        lines.append(heading)
        if r["kind"] == "cover":
            lines.append(
                f"- **Layout:** cover background is a CSS layer (not inline SVG); inline `<svg>` count = {m.get('cover_svg_count', 0)}."
            )
            lines.append(
                f"- **Status:** {r['status']}"
                + (f" — {'; '.join(r['fails'])}" if r["fails"] else "")
            )
            lines.append("")
            continue
        layout_bits = [
            f"fill {m['content_fill_pct']:.1f}% (target ≥ {MIN_CONTENT_FILL:.0f}%)"
        ]
        if r["kind"] == "data":
            layout_bits.append(
                f"visual share {m['visual_share_pct']:.1f}% (target ≥ {MIN_VISUAL_SHARE:.0f}%)"
            )
        else:
            layout_bits.append("control slide (visual share not gated)")
        layout_bits += [
            f"bottom gap {m['bottom_gap_pct']:.1f}% (≤ {MAX_BOTTOM_GAP:.0f}%)",
            f"takeaway {m['takeaway_share_pct']:.1f}% (≤ {MAX_TAKEAWAY_SHARE:.0f}%)",
            f"chart max {int(m['chart_max_height_px'])}px.",
        ]
        lines.append("- **Layout:** " + " · ".join(layout_bits))
        table_font = m.get("min_table_font_px")
        bullet_font = m.get("min_bullet_font_px")
        font_bits = [
            f"min table font {float(table_font):.1f}px"
            if table_font is not None
            else "min table font n/a",
            f"min bullet font {float(bullet_font):.1f}px"
            if bullet_font is not None
            else "min bullet font n/a",
        ]
        lines.append(
            f"- **Checks:** clip {int(m['text_clip_count'])} · overlap {int(m['overlap_count'])} · "
            f"overflow {int(m['overflow_count'])} · " + " · ".join(font_bits) + "."
        )
        issue_parts = [f"FAIL: {item}" for item in r["fails"]] + [
            f"WARN: {item}" for item in r["warns"]
        ]
        lines.append(
            f"- **Status:** {r['status']}"
            + (" — " + "; ".join(issue_parts) if issue_parts else "")
        )
        takeaways = m.get("takeaway_texts") or []
        if takeaways:
            lines.append("- **FA takeaway:**")
            for bullet in takeaways:
                lines.append(f"  - {bullet}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def review_exco_visuals(
    html_path: str | Path,
    output_md: str | Path,
    output_json: str | Path,
    expected_slides: int = 15,
    control_slides: set[int] | None = None,
    chart_slides: set[int] | None = None,
    closing_slides: set[int] | None = None,
) -> list[dict]:
    """Measure every slide, write the review artifacts and raise on FAIL."""
    from playwright.sync_api import sync_playwright

    source = Path(html_path).resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Exco HTML not found: {source}")
    controls = control_slides if control_slides is not None else CONTROL_SLIDES
    charts = chart_slides if chart_slides is not None else CHART_HEIGHT_SLIDES
    closings = closing_slides if closing_slides is not None else CLOSING_SLIDES

    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page(
            viewport={"width": 1280, "height": 720}, device_scale_factor=1
        )
        page.goto(source.as_uri(), wait_until="networkidle")
        slides = page.locator(".exco-slide-container")
        count = slides.count()
        if count != expected_slides:
            browser.close()
            raise RuntimeError(
                f"Exco visual review: expected {expected_slides} slides, found {count} in {source.name}"
            )
        raw = []
        for idx in range(count):
            raw.append(slides.nth(idx).evaluate(METRICS_JS))
        browser.close()

    reviews = [
        _evaluate_slide(idx + 1, metrics, controls, charts, closings)
        for idx, metrics in enumerate(raw)
    ]
    period = source.parent.name or source.stem
    generated = datetime.now().strftime("%Y-%m-%d %H:%M")
    md_path, json_path = Path(output_md), Path(output_json)
    md_path.parent.mkdir(parents=True, exist_ok=True)
    md_path.write_text(_review_markdown(period, reviews, generated), encoding="utf-8")
    fails = [r["slide"] for r in reviews if r["status"] == "FAIL"]
    payload = {
        "period": period,
        "generated": generated,
        "gate": "FAIL" if fails else "PASS",
        "expected_slides": expected_slides,
        "thresholds": {
            "min_content_fill_pct": MIN_CONTENT_FILL,
            "warn_content_fill_pct": WARN_CONTENT_FILL,
            "min_visual_share_pct": MIN_VISUAL_SHARE,
            "warn_visual_share_pct": WARN_VISUAL_SHARE,
            "max_bottom_gap_pct": MAX_BOTTOM_GAP,
            "warn_bottom_gap_pct": WARN_BOTTOM_GAP,
            "max_takeaway_share_pct": MAX_TAKEAWAY_SHARE,
            "warn_takeaway_share_pct": WARN_TAKEAWAY_SHARE,
            "min_chart_height_px": MIN_CHART_HEIGHT,
            "warn_chart_height_px": WARN_CHART_HEIGHT,
        },
        "slides": reviews,
    }
    json_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    if fails:
        raise RuntimeError(
            "Exco visual review failed on slide(s): "
            + ", ".join(f"{n:02d}" for n in fails)
            + f" — see {md_path}"
        )
    return reviews


def check_pptx_structure(pptx_path: str | Path, expected_slides: int = 15) -> dict:
    """Structural assertions for the exported PPTX (cover + slide count + bounds)."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    path = Path(pptx_path)
    issues: list[str] = []
    if not path.is_file():
        return {"ok": False, "issues": [f"PPTX not found: {path}"], "slide_count": 0}
    prs = Presentation(str(path))
    slide_count = len(prs.slides)
    if slide_count != expected_slides:
        issues.append(f"expected {expected_slides} slides, found {slide_count}")
    width, height = prs.slide_width, prs.slide_height
    tolerance = 12700  # 1 pt
    for idx, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.left is None or shape.top is None:
                continue
            if shape.left < -tolerance or shape.top < -tolerance:
                issues.append(f"slide {idx}: shape outside canvas (left/top)")
            if (
                shape.left + shape.width > width + tolerance
                or shape.top + shape.height > height + tolerance
            ):
                issues.append(f"slide {idx}: shape outside canvas (right/bottom)")

    cover_pictures, cover_texts, cover_shapes = 0, [], 0
    if slide_count:
        slide_one = prs.slides[0]
        for shape in slide_one.shapes:
            cover_shapes += 1
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                cover_pictures += 1
            if (
                getattr(shape, "has_text_frame", False)
                and shape.text_frame.text.strip()
            ):
                cover_texts.append(shape.text_frame.text.strip())
        if cover_pictures != 2:
            issues.append(
                f"cover pictures = {cover_pictures} (expected 2: background + logo)"
            )
        for required in ("DAN-D FOODS / DOAU", "Monthly Exco Report"):
            hits = sum(1 for text in cover_texts if required in text)
            if hits != 1:
                issues.append(
                    f"cover text '{required}' appears {hits} times (expected 1)"
                )
        if len(cover_texts) != 4:
            issues.append(
                f"cover text shapes = {len(cover_texts)} (expected 4: brand, tagline, title, period)"
            )
        if cover_shapes != 6:
            issues.append(
                f"cover total shapes = {cover_shapes} (expected 6: 2 pictures + 4 text)"
            )
        kpi_chips = sum(
            1
            for text in cover_texts
            if "MoM" in text or "EBITDA" in text or text.strip().startswith("GM ")
        )
        if kpi_chips:
            issues.append(f"cover still shows {kpi_chips} KPI chip(s) (expected none)")
    import zipfile

    result: dict = {
        "ok": not issues,
        "issues": issues,
        "slide_count": slide_count,
        "cover_pictures": cover_pictures,
        "cover_text_shapes": len(cover_texts),
        "cover_shapes": cover_shapes,
        "embedded_fonts": [],
        "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    with zipfile.ZipFile(path) as zf:
        result["embedded_fonts"] = sorted(
            n for n in zf.namelist() if n.startswith("ppt/fonts/")
        )
    return result


def record_pptx_check(
    output_md: str | Path, output_json: str | Path, result: dict
) -> None:
    """Append the PPTX structural check to the visual review artifacts."""
    md_path = Path(output_md)
    if md_path.is_file():
        text = md_path.read_text(encoding="utf-8").rstrip()
        lines = [
            "",
            "",
            f"## PPTX structural check — {'PASS' if result.get('ok') else 'FAIL'}",
            "",
            f"- Slides: {result.get('slide_count')} · cover pictures: {result.get('cover_pictures')} · "
            f"cover text shapes: {result.get('cover_text_shapes')} · cover total shapes: {result.get('cover_shapes')}.",
            f"- Issues: {'none' if not result.get('issues') else '; '.join(result['issues'])}.",
            "",
        ]
        md_path.write_text(text + "\n".join(lines), encoding="utf-8")
    json_path = Path(output_json)
    if json_path.is_file():
        payload = json.loads(json_path.read_text(encoding="utf-8"))
        payload["pptx_check"] = result
        json_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )
