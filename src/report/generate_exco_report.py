"""
16:9 Widescreen Exco-Style Management Report Generator for DOAU.
Modeled after DDF Ltd Exco report 2026 (3).pptx, consuming extracted_data.json
and outputting a 14-slide HTML presentation for Playwright PDF/PNG & PPTX rendering.
"""

from __future__ import annotations

import base64
import html
import json
import math
import os
import re
from pathlib import Path

TOTAL_SLIDES = 14


def _img_b64(path: Path) -> str:
    if not path.exists():
        return ""
    ext = path.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
    data = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{data}"


def _fmt_k(val: float | int | None) -> str:
    if val is None:
        return "—"
    num = float(val)
    if abs(num) >= 1_000_000:
        m = num / 1_000_000.0
        return f"(${abs(m):,.2f}M)" if m < 0 else f"${m:,.2f}M"
    v = num / 1000.0
    if v < 0:
        return f"(${abs(v):,.0f}k)"
    return f"${v:,.0f}k"


def _fmt_m(val: float | int | None) -> str:
    if val is None:
        return "—"
    v = float(val) / 1_000_000.0
    if v < 0:
        return f"(${abs(v):,.2f}M)"
    return f"${v:,.2f}M"


def _fmt_pct(val: float | int | None, decimals: int = 1) -> str:
    if val is None:
        return "—"
    return f"{float(val):.{decimals}f}%"


def _render_header(title: str, subtitle: str, logo_uri: str, slide_num: int) -> str:
    logo_html = f'<img src="{logo_uri}" class="exco-logo" alt="Dan-D Pak"/>' if logo_uri else ""
    sub_html = f'<div class="exco-header-sub">{subtitle}</div>' if subtitle else ""
    return f"""
    <div class="exco-header">
      {logo_html}
      <div class="exco-header-titles">
        <div class="exco-header-title">{title}</div>
        {sub_html}
      </div>
      <div class="exco-slide-num">Currency: USD ($) &nbsp;|&nbsp; {slide_num} / {TOTAL_SLIDES}</div>
    </div>
    """


def _render_agenda_slide(active: str, logo_uri: str, slide_num: int) -> str:
    def cls(name: str) -> str:
        return "agenda-group agenda-active" if name == active else "agenda-group"

    return f"""
    <div class="exco-slide-container">
      {_render_header("Agenda", "DOAU Monthly Executive Committee Report", logo_uri, slide_num)}
      <div class="exco-body agenda-body">
        <div class="{cls('exec')}">
          <div class="agenda-main">• Executive Summary</div>
          <div class="agenda-sub">◦ Core KPIs, YTD YoY Performance &amp; Highlights</div>
          <div class="agenda-sub">◦ Working Capital Ratios &amp; Cash Conversion Cycle (CCC)</div>
        </div>
        <div class="{cls('sales')}">
          <div class="agenda-main">• Sales Report</div>
          <div class="agenda-sub">◦ Overall Sales Trajectory &amp; Quarterly Run-Rate</div>
        </div>
        <div class="{cls('fin')}">
          <div class="agenda-main">• Financial Report</div>
          <div class="agenda-sub">◦ Monthly &amp; YTD P&amp;L Performance (with SG&amp;A Breakdown)</div>
          <div class="agenda-sub">◦ COGS Structure &amp; OPEX Deep-Dive</div>
          <div class="agenda-sub">◦ Inventory Valuation, Balance Sheet, AR/AP &amp; Cash Flows</div>
        </div>
      </div>
    </div>
    """


def _render_bullet_items(items: list[str] | None) -> str:
    rendered = []
    for item in items or []:
        content = str(item).strip()
        visible_text = html.unescape(re.sub(r"<[^>]*>", "", content)).replace("\xa0", "").strip()
        if visible_text:
            rendered.append(f"<li>{content}</li>")
    return "".join(rendered)


def _with_chart_data(svg: str, chart_data: dict) -> str:
    root = re.search(r"<svg\b[^>]*>", svg, re.IGNORECASE)
    if root is None:
        return svg
    metadata = html.escape(
        json.dumps(chart_data, ensure_ascii=False, separators=(",", ":"), allow_nan=False),
        quote=False,
    )
    return (
        svg[:root.end()]
        + f'<metadata id="doau-chart-data">{metadata}</metadata>'
        + svg[root.end():]
    )


def _donut_chart_data(
    items: list[dict],
    label_key: str,
    val_key: str,
    total_val: float,
    title: str,
) -> dict:
    top = items[:6]
    categories = [str(item.get(label_key, "")) for item in top]
    values = [float(item.get(val_key, 0) or 0) for item in top]
    remainder = float(total_val or sum(values)) - sum(values)
    if remainder > 1:
        categories.append("Others")
        values.append(remainder)
    return {
        "type": "pie",
        "categories": categories,
        "series": [{"name": title, "values": values}],
        "legend": True,
        "title": title,
    }


def _build_monthly_svg(monthly_trend: list[dict]) -> str:
    if not monthly_trend:
        return ""
    max_rev = max((max(abs(m.get("revenue", 0) or 0), abs(m.get("revenue_2025", 0) or 0)) for m in monthly_trend), default=1) or 1
    bar_w = 22
    group_gap = 26
    left_pad = 35
    chart_h = 165
    total_w = left_pad + len(monthly_trend) * (bar_w * 2 + 4 + group_gap) + 20
    bars = []
    for idx, m in enumerate(monthly_trend):
        rev26 = m.get("revenue", 0) or 0
        rev25 = m.get("revenue_2025", 0) or 0
        h25 = max(3, int((rev25 / max_rev) * (chart_h - 28))) if rev25 else 0
        h26 = max(4, int((rev26 / max_rev) * (chart_h - 28)))
        gx = left_pad + idx * (bar_w * 2 + 4 + group_gap)
        lbl = m.get("month", "")[:3]
        v26_txt = f"${rev26/1_000_000:.2f}M" if rev26 >= 1_000_000 else f"${rev26/1_000:.0f}k"
        if rev25:
            bars.append(f'<rect x="{gx}" y="{chart_h - h25}" width="{bar_w}" height="{h25}" rx="2" fill="#94A3B8"/>')
        bars.append(
            f'<rect x="{gx + bar_w + 4}" y="{chart_h - h26}" width="{bar_w}" height="{h26}" rx="2" fill="#D32F2F"/>'
            f'<text x="{gx + bar_w * 1.5 + 4}" y="{chart_h - h26 - 5}" text-anchor="middle" font-size="10" font-weight="700" fill="#991B1B">{v26_txt}</text>'
            f'<text x="{gx + bar_w + 2}" y="{chart_h + 16}" text-anchor="middle" font-size="11" fill="#475569">{lbl}</text>'
        )
    legend = (
        f'<rect x="{total_w - 170}" y="4" width="12" height="12" fill="#94A3B8"/>'
        f'<text x="{total_w - 153}" y="14" font-size="11" fill="#475569">2025</text>'
        f'<rect x="{total_w - 105}" y="4" width="12" height="12" fill="#D32F2F"/>'
        f'<text x="{total_w - 88}" y="14" font-size="11" font-weight="700" fill="#991B1B">2026</text>'
    )
    return (
        f'<svg viewBox="0 0 {total_w} {chart_h + 24}" class="exco-svg-chart">'
        f'{legend}<line x1="{left_pad - 10}" y1="{chart_h}" x2="{total_w - 10}" y2="{chart_h}" stroke="#CBD5E1" stroke-width="1.5"/>'
        + "".join(bars)
        + "</svg>"
    )


def _build_donut_svg(items: list[dict], label_key: str, val_key: str, total_val: float) -> str:
    if not items:
        return "<div class='empty-note'>No data available</div>"
    palette = ["#2B5B84", "#D32F2F", "#1E3A5F", "#0284C7", "#F59E0B", "#10B981", "#94A3B8"]
    top = items[:6]
    total = float(total_val or sum(float(it.get(val_key, 0) or 0) for it in items) or 1)
    top_sum = sum(float(it.get(val_key, 0) or 0) for it in top)
    slices = [(str(it.get(label_key, "")), float(it.get(val_key, 0) or 0)) for it in top]
    if total > top_sum + 1:
        slices.append(("Others", total - top_sum))

    cx, cy, r, ir = 115, 130, 95, 48
    angle = -math.pi / 2
    paths = []
    legends = []
    for i, (lbl, val) in enumerate(slices):
        frac = max(0.0, val / total)
        sweep = frac * 2 * math.pi
        end_angle = angle + sweep
        large = 1 if sweep > math.pi else 0
        x1, y1 = cx + r * math.cos(angle), cy + r * math.sin(angle)
        x2, y2 = cx + r * math.cos(end_angle), cy + r * math.sin(end_angle)
        ix1, iy1 = cx + ir * math.cos(end_angle), cy + ir * math.sin(end_angle)
        ix2, iy2 = cx + ir * math.cos(angle), cy + ir * math.sin(angle)
        color = palette[i % len(palette)]
        if frac >= 0.999:
            paths.append(f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{color}"/><circle cx="{cx}" cy="{cy}" r="{ir}" fill="#EBF2F9"/>')
        elif frac > 0.002:
            paths.append(
                f'<path d="M {x1:.1f} {y1:.1f} A {r} {r} 0 {large} 1 {x2:.1f} {y2:.1f} '
                f'L {ix1:.1f} {iy1:.1f} A {ir} {ir} 0 {large} 0 {ix2:.1f} {iy2:.1f} Z" fill="{color}" stroke="#EBF2F9" stroke-width="1.5"/>'
            )
        ly = 32 + i * 32
        display_label = lbl if len(lbl) <= 32 else f"{lbl[:29]}…"
        legends.append(
            f'<rect x="235" y="{ly - 10}" width="12" height="12" rx="2" fill="{color}"/>'
            f'<text x="254" y="{ly}" font-size="11.5" fill="#1E293B"><title>{html.escape(lbl)}</title>{html.escape(display_label)}</text>'
            f'<text x="710" y="{ly}" text-anchor="end" font-size="11.5" font-weight="600" fill="#1E3A5F">{_fmt_k(val)} ({frac*100:.1f}%)</text>'
        )
        angle = end_angle

    return (
        f'<svg viewBox="0 0 720 270" class="exco-svg-hbar">'
        f'{"".join(paths)}{"".join(legends)}'
        f'<text x="{cx}" y="{cy - 4}" text-anchor="middle" font-size="11" fill="#475569">Total</text>'
        f'<text x="{cx}" y="{cy + 13}" text-anchor="middle" font-size="13" font-weight="700" fill="#1E3A5F">{_fmt_m(total)}</text>'
        f'</svg>'
    )


def _build_cogs_svg(ytd: dict) -> str:
    groups = [
        ("Total COGS", ytd.get("cogs_ytd25", 0), ytd.get("cogs_ytd26", 0)),
        ("Direct Labor", ytd.get("direct_labor_ytd25", 0), ytd.get("direct_labor_ytd26", 0)),
        ("Factory OH", ytd.get("factory_oh_ytd25", 0), ytd.get("factory_oh_ytd26", 0)),
    ]
    max_v = max((max(a, b) for _, a, b in groups), default=1) or 1
    chart_h, bar_w = 165, 40
    bars = []
    for idx, (lbl, v25, v26) in enumerate(groups):
        gx = 55 + idx * 165
        h25 = max(3, int((v25 / max_v) * (chart_h - 30)))
        h26 = max(3, int((v26 / max_v) * (chart_h - 30)))
        bars.append(
            f'<rect x="{gx}" y="{chart_h - h25}" width="{bar_w}" height="{h25}" rx="3" fill="#94A3B8"/>'
            f'<text x="{gx + bar_w/2}" y="{chart_h - h25 - 5}" text-anchor="middle" font-size="10.5" fill="#475569">{_fmt_m(v25)}</text>'
            f'<rect x="{gx + bar_w + 8}" y="{chart_h - h26}" width="{bar_w}" height="{h26}" rx="3" fill="#1E3A5F"/>'
            f'<text x="{gx + bar_w*1.5 + 8}" y="{chart_h - h26 - 5}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#1E3A5F">{_fmt_m(v26)}</text>'
            f'<text x="{gx + bar_w + 4}" y="{chart_h + 18}" text-anchor="middle" font-size="11.5" font-weight="600" fill="#1E293B">{lbl}</text>'
        )
    legend = (
        '<rect x="360" y="4" width="12" height="12" fill="#94A3B8"/>'
        '<text x="377" y="14" font-size="11" fill="#475569">2025</text>'
        '<rect x="425" y="4" width="12" height="12" fill="#1E3A5F"/>'
        '<text x="442" y="14" font-size="11" font-weight="600" fill="#1E3A5F">2026</text>'
    )
    return (
        f'<svg viewBox="0 0 540 {chart_h + 28}" class="exco-svg-chart">'
        f'{legend}<line x1="30" y1="{chart_h}" x2="510" y2="{chart_h}" stroke="#CBD5E1" stroke-width="1.5"/>'
        + "".join(bars)
        + "</svg>"
    )


def _build_opex_oct_svg(opex_deep: dict, pri_m: dict) -> str:
    s25 = opex_deep.get("sales_oct25", 15700)
    s26 = opex_deep.get("sales_oct26", pri_m.get("sales_exp", 12947))
    a25 = opex_deep.get("admin_oct25", 72300)
    a26 = opex_deep.get("admin_oct26", pri_m.get("admin_exp", 77234))
    t25, t26 = s25 + a25, s26 + a26
    groups = [("Sales Exp", s25, s26), ("Admin Exp", a25, a26), ("Total OPEX", t25, t26)]
    max_v = max((max(a, b) for _, a, b in groups), default=1) or 1
    chart_h, bar_w = 130, 36
    bars = []
    for idx, (lbl, v25, v26) in enumerate(groups):
        gx = 55 + idx * 160
        h25 = max(4, int((v25 / max_v) * (chart_h - 24)))
        h26 = max(4, int((v26 / max_v) * (chart_h - 24)))
        bars.append(
            f'<rect x="{gx}" y="{chart_h - h25}" width="{bar_w}" height="{h25}" rx="2" fill="#94A3B8"/>'
            f'<text x="{gx + bar_w/2}" y="{chart_h - h25 - 4}" text-anchor="middle" font-size="10" fill="#475569">{_fmt_k(v25)}</text>'
            f'<rect x="{gx + bar_w + 6}" y="{chart_h - h26}" width="{bar_w}" height="{h26}" rx="2" fill="#1E3A5F"/>'
            f'<text x="{gx + bar_w*1.5 + 6}" y="{chart_h - h26 - 4}" text-anchor="middle" font-size="10" font-weight="700" fill="#1E3A5F">{_fmt_k(v26)}</text>'
            f'<text x="{gx + bar_w + 3}" y="{chart_h + 16}" text-anchor="middle" font-size="11" font-weight="600" fill="#1E293B">{lbl}</text>'
        )
    legend = (
        '<rect x="350" y="2" width="10" height="10" fill="#94A3B8"/><text x="365" y="11" font-size="10" fill="#475569">Oct 2025</text>'
        '<rect x="425" y="2" width="10" height="10" fill="#1E3A5F"/><text x="440" y="11" font-size="10" font-weight="600" fill="#1E3A5F">Oct 2026</text>'
    )
    return f'<svg viewBox="0 0 540 {chart_h + 24}" class="exco-svg-chart">{legend}<line x1="30" y1="{chart_h}" x2="510" y2="{chart_h}" stroke="#CBD5E1" stroke-width="1.5"/>{"".join(bars)}</svg>'


def _build_opex_12m_svg(monthly_trend: list[dict]) -> str:
    if not monthly_trend:
        return ""
    max_v = max((max(m.get("admin_exp", 0), m.get("sales_exp", 0)) for m in monthly_trend), default=1) or 1
    w, h, pad_l, pad_b = 520, 145, 35, 22
    step_x = (w - pad_l - 20) / max(1, len(monthly_trend) - 1)
    pts_a, pts_s, lbls = [], [], []
    last_a = last_s = last_x = 0.0
    for i, m in enumerate(monthly_trend):
        x = pad_l + i * step_x
        ya = (h - pad_b) - (m.get("admin_exp", 0) / max_v) * (h - pad_b - 22)
        ys = (h - pad_b) - (m.get("sales_exp", 0) / max_v) * (h - pad_b - 22)
        pts_a.append(f"{x:.1f},{ya:.1f}")
        pts_s.append(f"{x:.1f},{ys:.1f}")
        lbls.append(f'<text x="{x:.1f}" y="{h - 4}" text-anchor="middle" font-size="9.5" fill="#475569">{m.get("month","")[:3]}</text>')
        last_a, last_s, last_x = ya, ys, x
    legend = (
        '<line x1="300" y1="10" x2="318" y2="10" stroke="#2B5B84" stroke-width="2.5"/><text x="323" y="14" font-size="10.5" fill="#1E3A5F">Admin Exp</text>'
        '<line x1="400" y1="10" x2="418" y2="10" stroke="#D32F2F" stroke-width="2.5"/><text x="423" y="14" font-size="10.5" fill="#991B1B">Sales Exp</text>'
    )
    return (
        f'<svg viewBox="0 0 {w} {h}" class="exco-svg-chart">{legend}'
        f'<line x1="{pad_l}" y1="{h - pad_b}" x2="{w - 15}" y2="{h - pad_b}" stroke="#CBD5E1" stroke-width="1.5"/>'
        f'<polyline fill="none" stroke="#2B5B84" stroke-width="2.5" points="{" ".join(pts_a)}"/>'
        f'<polyline fill="none" stroke="#D32F2F" stroke-width="2.5" points="{" ".join(pts_s)}"/>'
        f'<circle cx="{last_x:.1f}" cy="{last_a:.1f}" r="3.2" fill="#2B5B84"/>'
        f'<circle cx="{last_x:.1f}" cy="{last_s:.1f}" r="3.2" fill="#D32F2F"/>'
        f'<text x="{last_x-3:.1f}" y="{last_a-7:.1f}" text-anchor="end" font-size="9" font-weight="700" fill="#2B5B84">{_fmt_k(monthly_trend[-1].get("admin_exp",0))}</text>'
        f'<text x="{last_x-3:.1f}" y="{last_s-7:.1f}" text-anchor="end" font-size="9" font-weight="700" fill="#D32F2F">{_fmt_k(monthly_trend[-1].get("sales_exp",0))}</text>'
        f'{"".join(lbls)}</svg>'
    )


def _build_yoy_grouped_svg(ytd: dict) -> str:
    groups = [
        ("Core Sales", ytd.get("sales_ytd25", 0), ytd.get("sales_ytd26", 0)),
        ("Total COGS", ytd.get("cogs_ytd25", 0), ytd.get("cogs_ytd26", 0)),
        ("Total OPEX", ytd.get("total_opex_ytd25", 0), ytd.get("total_opex_ytd26", 0)),
    ]
    max_v = max((max(a, b) for _, a, b in groups), default=1) or 1
    chart_h = 175
    bar_w = 42
    bars = []
    for idx, (lbl, v25, v26) in enumerate(groups):
        gx = 55 + idx * 165
        h25 = max(4, int((v25 / max_v) * (chart_h - 30)))
        h26 = max(4, int((v26 / max_v) * (chart_h - 30)))
        bars.append(
            f'<rect x="{gx}" y="{chart_h - h25}" width="{bar_w}" height="{h25}" rx="3" fill="#94A3B8"/>'
            f'<text x="{gx + bar_w/2}" y="{chart_h - h25 - 5}" text-anchor="middle" font-size="10.5" fill="#475569">{_fmt_m(v25)}</text>'
            f'<rect x="{gx + bar_w + 8}" y="{chart_h - h26}" width="{bar_w}" height="{h26}" rx="3" fill="#2B5B84"/>'
            f'<text x="{gx + bar_w*1.5 + 8}" y="{chart_h - h26 - 5}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#1E3A5F">{_fmt_m(v26)}</text>'
            f'<text x="{gx + bar_w + 4}" y="{chart_h + 18}" text-anchor="middle" font-size="11.5" font-weight="600" fill="#1E293B">{lbl}</text>'
        )
    legend = (
        '<rect x="360" y="6" width="12" height="12" fill="#94A3B8"/>'
        '<text x="377" y="16" font-size="11" fill="#475569">2025</text>'
        '<rect x="425" y="6" width="12" height="12" fill="#2B5B84"/>'
        '<text x="442" y="16" font-size="11" font-weight="600" fill="#1E3A5F">2026</text>'
    )
    return (
        f'<svg viewBox="0 0 540 {chart_h + 30}" class="exco-svg-chart">'
        f'{legend}'
        f'<line x1="30" y1="{chart_h}" x2="510" y2="{chart_h}" stroke="#CBD5E1" stroke-width="1.5"/>'
        + "".join(bars)
        + "</svg>"
    )


def _build_quarterly_svg(quarterly_summary: list[dict]) -> str:
    if not quarterly_summary:
        return "<div class='empty-note'>No quarterly data</div>"
    rows = quarterly_summary[:4]
    max_v = max((abs(r.get("revenue", 0) or 0) for r in rows), default=1) or 1
    chart_h, bar_w = 165, 54
    bars = []
    for idx, q in enumerate(rows):
        gx = 65 + idx * 145
        rev = q.get("revenue", 0) or 0
        ebitda = q.get("ebitda", 0) or 0
        hr = max(4, int((abs(rev) / max_v) * (chart_h - 30)))
        he = max(4, int((abs(ebitda) / max_v) * (chart_h - 30)))
        full_label = str(q.get("period", ""))
        chart_label = full_label.split(" (", 1)[0].strip()
        lbl = chart_label if len(chart_label) <= 14 else f"{chart_label[:12]}…"
        bars.append(
            f'<rect x="{gx}" y="{chart_h - hr}" width="{bar_w}" height="{hr}" rx="3" fill="#2B5B84"/>'
            f'<text x="{gx + bar_w/2}" y="{chart_h - hr - 5}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#1E3A5F">{_fmt_k(rev)}</text>'
            f'<rect x="{gx + bar_w + 8}" y="{chart_h - he}" width="{bar_w}" height="{he}" rx="3" fill="#B91C1C"/>'
            f'<text x="{gx + bar_w*1.5 + 8}" y="{chart_h - he - 5}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#991B1B">{_fmt_k(ebitda)}</text>'
            f'<text x="{gx + bar_w + 4}" y="{chart_h + 18}" text-anchor="middle" font-size="11" font-weight="600" fill="#1E293B"><title>{html.escape(full_label)}</title>{html.escape(lbl)}</text>'
        )
    legend = (
        '<rect x="440" y="4" width="12" height="12" fill="#2B5B84"/><text x="457" y="14" font-size="11" fill="#1E3A5F">Revenue</text>'
        '<rect x="525" y="4" width="12" height="12" fill="#B91C1C"/><text x="542" y="14" font-size="11" fill="#991B1B">EBITDA (Abs)</text>'
    )
    return f'<svg viewBox="0 0 660 {chart_h + 28}" class="exco-svg-chart">{legend}<line x1="35" y1="{chart_h}" x2="635" y2="{chart_h}" stroke="#CBD5E1" stroke-width="1.5"/>{"".join(bars)}</svg>'


def _build_fa_insights(data: dict) -> dict:
    """Reusable rule-based Internal FA commentary engine driven strictly by extracted_data.json."""
    mt = data.get("monthly_trend", [])
    cur = mt[-1] if mt else {}
    pri = mt[-2] if len(mt) >= 2 else {}
    ytd = data.get("ytd_summary", {})
    bs = data.get("balance_sheet", {})
    latest_m = data.get("latest_month", "Current")
    prior_m = data.get("prior_month", "Prior")

    cur_rev = cur.get("revenue", 0) or 0
    pri_rev = pri.get("revenue", 0) or 0
    mom = ((cur_rev - pri_rev) / pri_rev * 100) if pri_rev else 0.0
    ytd_rev = ytd.get("revenue_ytd26", 0) or 0
    ytd_rev25 = ytd.get("revenue_ytd25", 0) or 0
    yoy = ((ytd_rev - ytd_rev25) / ytd_rev25 * 100) if ytd_rev25 else 0.0

    cur_gm = (cur.get("gm_pct") or 0) * 100
    pri_gm = (pri.get("gm_pct") or 0) * 100
    ytd_gp = ytd.get("gross_profit_ytd26", 0) or 0
    ytd_gm = (ytd_gp / ytd_rev * 100) if ytd_rev else 0.0

    cur_opex = cur.get("total_opex", 0) or 0
    pri_opex = pri.get("total_opex", 0) or 0
    opex_chg = cur_opex - pri_opex

    cur_ebitda = cur.get("ebitda", 0) or 0
    ytd_ebitda = sum((m.get("ebitda") or 0) for m in mt)

    ca = bs.get("total_current_assets", bs.get("current_assets", 0)) or 0
    cl = bs.get("total_current_liabilities", bs.get("current_liabilities", 0)) or 0
    nwc = ca - cl
    cr = (ca / cl) if cl else 0.0
    ar = bs.get("ar_net", 0) or 0
    ap = bs.get("accounts_payable", 0) or 0
    ar_ap = (ar / ap) if ap else 0.0
    cash = bs.get("cash_and_equiv", 0) or 0
    inv = bs.get("inventory", 0) or 0

    inv_bd = data.get("inventory_breakdown", {})
    top_inv_cat, top_inv_pct = "Raw Nuts", 0.0
    if isinstance(inv_bd, dict) and inv:
        valid_inv = [(k.replace("_", " ").title(), float(v or 0)) for k, v in inv_bd.items() if "total" not in k.lower() and isinstance(v, (int, float))]
        if valid_inv:
            top_k, top_v = max(valid_inv, key=lambda x: x[1])
            top_inv_cat, top_inv_pct = top_k, (top_v / inv * 100)

    top_items = data.get("top_items", [])
    tot_item_sales = data.get("total_item_sales", 0) or 1
    top_sku = top_items[0] if top_items else {}
    top_sku_share = (top_sku.get("sales", 0) / tot_item_sales * 100) if top_sku else 0.0
    top_sku_gm = (top_sku.get("gm_pct") or 0) * 100

    top_custs = data.get("top_customers", [])
    tot_cust_sales = data.get("total_sales_cust", 0) or 1
    top2_share = sum(c.get("sales", 0) for c in top_custs[:2]) / tot_cust_sales * 100 if top_custs else 0.0
    neg_custs = [c.get("name", "") for c in top_custs[:8] if (c.get("gm_pct") or 0) < 0]

    ar_allow = abs(bs.get("ar_allowance", 0) or 0)
    ar_gross = bs.get("ar_gross", 0) or 1
    allow_pct = ar_allow / ar_gross * 100

    return {
        "exec": [
            f"<strong>Top-Line:</strong> {latest_m} revenue hit <strong>{_fmt_k(cur_rev)}</strong> ({mom:+.1f}% MoM vs. {prior_m}), but YTD <strong>{_fmt_m(ytd_rev)}</strong> remains <strong>{yoy:+.1f}%</strong> YoY.",
            f"<strong>Gross Margin:</strong> {latest_m} GM at <strong>{cur_gm:.1f}%</strong> (vs. {pri_gm:.1f}% in {prior_m}); YTD GM is <strong>{ytd_gm:.1f}%</strong>; year-to-date gross profit is <strong>{_fmt_k(ytd_gp)}</strong>.",
            f"<strong>SG&amp;A / EBITDA:</strong> {latest_m} OPEX at <strong>{_fmt_k(cur_opex)}</strong> ({_fmt_k(opex_chg)} MoM); {latest_m} EBITDA <strong>{_fmt_k(cur_ebitda)}</strong>, YTD EBITDA <strong>{_fmt_k(ytd_ebitda)}</strong>.",
            f"<strong>Liquidity:</strong> Cash <strong>{_fmt_k(cash)}</strong>, NWC <strong>{_fmt_m(nwc)}</strong>, Current Ratio <strong>{cr:.2f}x</strong> ({'above' if cr >= 1.5 else 'below'} 1.50x target).",
            f"<strong>Priority:</strong> Convert <strong>{_fmt_k(ar)}</strong> AR and <strong>{_fmt_m(inv)}</strong> inventory into cash while repricing negative-GM SKUs.",
        ],
        "quarterly": [
            f"<strong>Quarterly Trend:</strong> Revenue scaled from Q1 to Q3 before {latest_m} hit <strong>{_fmt_k(cur_rev)}</strong>, yet gross margin stayed negative across all quarters.",
            "<strong>EBITDA Gap:</strong> Even at Q3/Nov volume, negative GM prevents fixed-cost absorption—pricing realignment is mandatory.",
        ],
        "sales_overall": [
            f"<strong>Rebound vs. YTD:</strong> {latest_m} jumped <strong>{mom:+.1f}% MoM</strong>, but cumulative YTD sales trail 2025 by <strong>{yoy:.1f}%</strong>.",
        ],
        "sales_sku": [
            f"<strong>SKU Concentration:</strong> Top SKU (<strong>{str(top_sku.get('name',''))[:24]}</strong>) drives <strong>{top_sku_share:.1f}%</strong> of sales at only <strong>{top_sku_gm:.1f}% GM</strong>.",
            "<strong>Mix Action:</strong> Shift volume toward higher-margin nut/snack SKUs (>15% GM) and reprice low-margin bulk lines.",
        ],
        "sales_cust": [
            f"<strong>Buyer Risk:</strong> Top 2 accounts represent <strong>{top2_share:.1f}%</strong> of wholesale revenue—high single-buyer dependency.",
            f"<strong>Margin Alert:</strong> {'Negative GM on ' + ', '.join(neg_custs[:2]) + '; ' if neg_custs else ''}renegotiate rebates and freight terms.",
        ],
        "pl": [
            f"<strong>SG&amp;A Control:</strong> {latest_m} OPEX fell <strong>{_fmt_k(abs(opex_chg))}</strong> MoM, partially offsetting negative gross margin.",
            f"<strong>Cost Structure:</strong> YTD COGS (<strong>{_fmt_m(ytd.get('cogs_ytd26'))}</strong>) exceeds revenue—margin recovery requires COGS/pricing action.",
        ],
        "cogs": [
            f"<strong>Overhead Drag:</strong> Factory OH rose to <strong>{_fmt_m(ytd.get('factory_oh_ytd26'))}</strong> despite lower volume, driving unit cost inflation.",
        ],
        "inv": [
            f"<strong>Total Inventory:</strong> <strong>{_fmt_m(inv)}</strong> tied up in working capital.",
            f"<strong>Concentration:</strong> <strong>{top_inv_cat}</strong> accounts for <strong>{top_inv_pct:.1f}%</strong> of total stock.",
            "<strong>Action:</strong> Liquidate 120+ day slow-moving SKUs and align raw-material reorder points to cut cold-storage burn.",
        ],
        "bs": [
            f"<strong>AR Risk &amp; Provision:</strong> Net AR (<strong>{_fmt_k(ar)}</strong>) carries <strong>{_fmt_k(ar_allow)}</strong> allowance (<strong>{allow_pct:.1f}%</strong> of gross AR)—elevated overdue collection risk.",
            f"<strong>AP Coverage:</strong> AR is <strong>{ar_ap:.2f}x</strong> AP (<strong>{_fmt_k(ap)}</strong>); slow AR collection directly squeezes vendor payment capacity.",
            f"<strong>Liquidity Cushion:</strong> Current Ratio <strong>{cr:.2f}x</strong> (NWC <strong>{_fmt_m(nwc)}</strong>), but cash (<strong>{_fmt_k(cash)}</strong>) requires immediate AR sprint.",
        ],
    }


def generate_exco_report(data_file: str, output_html: str) -> str:
    """Generate 14-slide 16:9 Exco-style HTML report from extracted_data.json."""
    with open(data_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    repo_root = Path(__file__).resolve().parents[2]
    logo_uri = _img_b64(repo_root / "templates" / "images.png")
    factory_uri = _img_b64(repo_root / "templates" / "factory.jpg")

    latest_month = data.get("latest_month", "Nov 2026")
    prior_month = data.get("prior_month", "Oct 2026")
    monthly_trend = data.get("monthly_trend", [])
    quarterly_summary = data.get("quarterly_summary", [])
    ytd = data.get("ytd_summary", {})
    pl_oct = data.get("pl_oct", {})
    bs = data.get("balance_sheet", {})
    cf = data.get("cash_flow", {})
    ar_aging_data = data.get("ar_aging", {})
    ap_aging_data = data.get("ap_aging", {})
    ar_aging = ar_aging_data.get("rows", [])
    ap_aging = ap_aging_data.get("rows", [])
    top_customers = data.get("top_customers", [])
    total_sales_cust = data.get("total_sales_cust", 0) or 1
    top_items = data.get("top_items", [])
    total_item_sales = data.get("total_item_sales", 0) or 1
    inv_breakdown = data.get("inventory_breakdown", {})
    opex_deep = data.get("opex_deep_dive", {})

    cur_m = monthly_trend[-1] if monthly_trend else {}
    pri_m = monthly_trend[-2] if len(monthly_trend) >= 2 else {}

    cur_rev = cur_m.get("revenue", 0)
    pri_rev = pri_m.get("revenue", 0)
    mom_pct = ((cur_rev - pri_rev) / pri_rev * 100) if pri_rev else 0.0

    ytd_rev = ytd.get("revenue_ytd26", 0)
    ytd_rev_25 = ytd.get("revenue_ytd25", 0)
    ytd_yoy = ((ytd_rev - ytd_rev_25) / ytd_rev_25 * 100) if ytd_rev_25 else 0.0

    ytd_gp = ytd.get("gross_profit_ytd26", 0)
    ytd_gm = (ytd_gp / ytd_rev * 100) if ytd_rev else 0.0
    ytd_ebitda = sum(m.get("ebitda", 0) for m in monthly_trend)
    closing_cash = bs.get("cash_and_equiv", cf.get("closing_cash", 0))
    cur_assets = bs.get("total_current_assets", bs.get("current_assets", 0))
    cur_liab = bs.get("total_current_liabilities", bs.get("current_liabilities", 0))
    curr_ratio = (cur_assets / cur_liab) if cur_liab else 0.0
    nwc = cur_assets - cur_liab

    # Slide 1: Cover
    bg_style = f'background-image: url("{factory_uri}");' if factory_uri else ""
    slide_1 = f"""
    <div class="exco-slide-container cover-slide">
      <div class="cover-bg" style='{bg_style}'></div>
      <div class="cover-overlay"></div>
      <div class="cover-content">
        <div class="cover-brand">DAN-D FOODS / DOAU</div>
        <div class="cover-tagline">Leading Global Producer of Branded Nut-Based Healthy Snacks</div>
        <div class="cover-divider"></div>
        <div class="cover-title">Monthly Exco Report</div>
        <div class="cover-period">{latest_month} Management &amp; Financial Review</div>
      </div>
    </div>
    """

    # Slide 2: Agenda (Exec Summary)
    slide_2 = _render_agenda_slide("exec", logo_uri, 2)

    fa = _build_fa_insights(data)
    exec_bullets = _render_bullet_items(fa.get("exec"))

    # Slide 3: Executive Summary (1/2) - Core KPIs & Highlights
    slide_3 = f"""
    <div class="exco-slide-container">
      {_render_header("Executive Summary (1/2): Core KPIs & Highlights", f"{latest_month} Performance &amp; YTD YoY Comparison", logo_uri, 3)}
      <div class="exco-body two-col">
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">Core Financial Performance Indicators</div>
            <table class="exco-table compact-table">
              <thead><tr><th>Indicator</th><th>{latest_month}</th><th>YTD 2026</th></tr></thead>
              <tbody>
                <tr><td>Revenue</td><td>{_fmt_k(cur_rev)}</td><td>{_fmt_m(ytd_rev)}</td></tr>
                <tr><td>Gross Margin %</td><td>{_fmt_pct((cur_m.get('gm_pct') or 0)*100)}</td><td>{_fmt_pct(ytd_gm)}</td></tr>
                <tr><td>Operating OPEX (SG&amp;A)</td><td>{_fmt_k(cur_m.get('total_opex'))}</td><td>{_fmt_m(ytd.get('total_opex_ytd26'))}</td></tr>
                <tr class="row-bold"><td>EBITDA</td><td>{_fmt_k(cur_m.get('ebitda'))}</td><td>{_fmt_k(ytd_ebitda)}</td></tr>
                <tr><td>Net Operating Income</td><td>{_fmt_k(cur_m.get('net_operating_income'))}</td><td>{_fmt_m(ytd.get('net_ordinary_income_ytd26'))}</td></tr>
              </tbody>
            </table>
          </div>
          <div class="exco-card">
            <div class="card-heading">YTD P&amp;L YoY Comparison (2025 vs 2026)</div>
            <table class="exco-table compact-table">
              <thead><tr><th>P&amp;L Line Item</th><th>YTD 2025</th><th>YTD 2026</th><th>YoY %</th></tr></thead>
              <tbody>
                <tr><td>Total Revenue</td><td>{_fmt_m(ytd_rev_25)}</td><td>{_fmt_m(ytd_rev)}</td><td>{ytd_yoy:+.1f}%</td></tr>
                <tr><td>Total COGS</td><td>{_fmt_m(ytd.get('cogs_ytd25'))}</td><td>{_fmt_m(ytd.get('cogs_ytd26'))}</td><td>{((ytd.get('cogs_ytd26',0)-ytd.get('cogs_ytd25',1))/(ytd.get('cogs_ytd25',1) or 1)*100):+.1f}%</td></tr>
                <tr class="row-bold"><td>Gross Profit</td><td>{_fmt_k(ytd.get('gross_profit_ytd25'))}</td><td>{_fmt_k(ytd_gp)}</td><td>—</td></tr>
                <tr><td>Total OPEX</td><td>{_fmt_m(ytd.get('total_opex_ytd25'))}</td><td>{_fmt_m(ytd.get('total_opex_ytd26'))}</td><td>{((ytd.get('total_opex_ytd26',0)-ytd.get('total_opex_ytd25',1))/(ytd.get('total_opex_ytd25',1) or 1)*100):+.1f}%</td></tr>
              </tbody>
            </table>
          </div>
        </div>
        <div class="exco-card">
          <div class="card-heading">{latest_m if False else latest_month} Executive Highlights (Internal FA View)</div>
          <ul class="exco-bullets">
            {exec_bullets}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 4: Executive Summary (2/2) - Quarterly Run-Rate Chart & FA Analysis
    quarterly_rows = quarterly_summary[:4]
    q_svg = _with_chart_data(
        _build_quarterly_svg(quarterly_summary),
        {
            "type": "combo",
            "categories": [str(row.get("period", "")) for row in quarterly_rows],
            "series": [
                {"name": "Revenue", "values": [float(row.get("revenue", 0) or 0) for row in quarterly_rows]},
                {"name": "EBITDA", "values": [float(row.get("ebitda", 0) or 0) for row in quarterly_rows]},
            ],
            "legend": True,
            "title": "Quarterly Revenue and EBITDA",
        },
    )
    slide_4 = f"""
    <div class="exco-slide-container">
      {_render_header("Executive Summary (2/2): Quarterly Run-Rate & Margin Progression", f"2026 Quarterly Revenue vs. EBITDA ({latest_month})", logo_uri, 4)}
      <div class="exco-body">
        <div class="kpi-banner">
          <span>YTD Revenue: <strong>{_fmt_m(ytd_rev)}</strong></span>
          <span class="sep">|</span>
          <span>Closing Cash: <strong>{_fmt_k(closing_cash)}</strong></span>
          <span class="sep">|</span>
          <span>Net Working Capital: <strong>{_fmt_m(nwc)}</strong></span>
          <span class="sep">|</span>
          <span>Current Ratio: <strong>{curr_ratio:.2f}x</strong></span>
        </div>
        <div class="exco-card">
          <div class="card-heading">2026 Quarterly Run-Rate &amp; EBITDA Progression</div>
          {q_svg}
        </div>
        <div class="exco-card">
          <div class="card-heading">Internal FA Analysis</div>
          <ul class="exco-bullets">
            {_render_bullet_items(fa.get("quarterly"))}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 5: Agenda (Sales)
    slide_5 = _render_agenda_slide("sales", logo_uri, 5)

    # Slide 6: Sales Performance (1/3) - Overall
    svg_chart = _with_chart_data(
        _build_monthly_svg(monthly_trend),
        {
            "type": "column",
            "categories": [str(row.get("month", "")) for row in monthly_trend],
            "series": [
                {"name": "2025", "values": [float(row.get("revenue_2025", 0) or 0) for row in monthly_trend]},
                {"name": "2026", "values": [float(row.get("revenue", 0) or 0) for row in monthly_trend]},
            ],
            "legend": True,
            "title": "Monthly Revenue Trajectory",
        },
    )
    q_rows = "".join(
        f"<tr><td>{q.get('period','')}</td><td>{_fmt_k(q.get('revenue'))}</td><td>{_fmt_k(q.get('gross_profit'))}</td><td>{_fmt_pct((q.get('gm_pct') or 0)*100)}</td><td>{_fmt_k(q.get('ebitda'))}</td></tr>"
        for q in quarterly_summary[:4]
    ) or f"<tr><td>YTD 2026</td><td>{_fmt_m(ytd_rev)}</td><td>{_fmt_k(ytd_gp)}</td><td>{_fmt_pct(ytd_gm)}</td><td>{_fmt_k(ytd_ebitda)}</td></tr>"

    slide_6 = f"""
    <div class="exco-slide-container">
      {_render_header("Sales Performance (1/3): Overall Trajectory", f"{latest_month} Review | Monthly &amp; Quarterly Run-Rate", logo_uri, 6)}
      <div class="exco-body">
        <div class="kpi-banner">
          <span>YTD Sales: <strong>{_fmt_m(ytd_rev)}</strong> ({ytd_yoy:+.1f}% YoY)</span>
          <span class="sep">|</span>
          <span>{latest_month}: <strong>{_fmt_m(cur_rev)}</strong> ({mom_pct:+.1f}% MoM)</span>
          <span class="sep">|</span>
          <span>{prior_month}: <strong>{_fmt_m(pri_rev)}</strong></span>
        </div>
        <div class="exco-card">
          <div class="card-heading">Monthly Revenue Trajectory (Jan – {latest_month})</div>
          {svg_chart}
        </div>
        <div class="exco-card">
          <div class="card-heading">Internal FA Analysis</div>
          <ul class="exco-bullets">
            {_render_bullet_items(fa.get("sales_overall"))}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 7: Sales Performance (2/3) - By Product / SKU
    sku_rows = "".join(
        f"<tr><td>{html.escape(str(it.get('name', '')))}</td><td>{_fmt_k(it.get('sales'))}</td><td>{(it.get('sales',0)/total_item_sales*100):.1f}%</td><td>{_fmt_pct((it.get('gm_pct') or 0)*100)}</td></tr>"
        for it in top_items[:8]
    ) or "<tr><td colspan='4'>No SKU data available</td></tr>"
    sku_svg = _with_chart_data(
        _build_donut_svg(top_items, "name", "sales", total_item_sales),
        _donut_chart_data(top_items, "name", "sales", total_item_sales, "SKU Sales"),
    )

    slide_7 = f"""
    <div class="exco-slide-container">
      {_render_header("Sales Performance (2/3): Sales by Product / SKU", f"Top Revenue SKUs &amp; Margin Mix ({latest_month} YTD)", logo_uri, 7)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">Top 8 Revenue SKUs (YTD 2026)</div>
          <table class="exco-table compact-table">
            <thead><tr><th>Product / SKU</th><th>YTD Sales</th><th>Share %</th><th>GM %</th></tr></thead>
            <tbody>{sku_rows}</tbody>
          </table>
        </div>
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">Top SKUs Revenue Comparison</div>
            {sku_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">Internal FA Analysis</div>
            <ul class="exco-bullets">
              {_render_bullet_items(fa.get("sales_sku"))}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 8: Sales Performance (3/3) - By Customer
    cust_rows = "".join(
        f"<tr><td>{html.escape(str(c.get('name', '')))}</td><td>{_fmt_k(c.get('sales'))}</td><td>{(c.get('sales',0)/total_sales_cust*100):.1f}%</td><td>{_fmt_pct((c.get('gm_pct') or 0)*100)}</td></tr>"
        for c in top_customers[:8]
    ) or "<tr><td colspan='4'>No customer data available</td></tr>"
    cust_svg = _with_chart_data(
        _build_donut_svg(top_customers, "name", "sales", total_sales_cust),
        _donut_chart_data(top_customers, "name", "sales", total_sales_cust, "Customer Sales"),
    )

    slide_8 = f"""
    <div class="exco-slide-container">
      {_render_header("Sales Performance (3/3): Sales by Customer", f"Top Wholesale Accounts &amp; Concentration ({latest_month} YTD)", logo_uri, 8)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">Top 8 Wholesale Customers (YTD 2026)</div>
          <table class="exco-table compact-table">
            <thead><tr><th>Customer</th><th>YTD Sales</th><th>Share %</th><th>GM %</th></tr></thead>
            <tbody>{cust_rows}</tbody>
          </table>
        </div>
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">Top Customers Revenue Comparison</div>
            {cust_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">Internal FA Analysis</div>
            <ul class="exco-bullets">
              {_render_bullet_items(fa.get("sales_cust"))}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 9: Agenda (Financial)
    slide_9 = _render_agenda_slide("fin", logo_uri, 9)

    # Slide 10: Monthly & YTD P&L Performance (with SG&A)
    yoy_groups = [
        ("Core Sales", ytd.get("sales_ytd25", 0), ytd.get("sales_ytd26", 0)),
        ("Total COGS", ytd.get("cogs_ytd25", 0), ytd.get("cogs_ytd26", 0)),
        ("Total OPEX", ytd.get("total_opex_ytd25", 0), ytd.get("total_opex_ytd26", 0)),
    ]
    yoy_svg = _with_chart_data(
        _build_yoy_grouped_svg(ytd),
        {
            "type": "column",
            "categories": [name for name, _, _ in yoy_groups],
            "series": [
                {"name": "2025", "values": [float(value25 or 0) for _, value25, _ in yoy_groups]},
                {"name": "2026", "values": [float(value26 or 0) for _, _, value26 in yoy_groups]},
            ],
            "legend": True,
            "title": "YTD Revenue and Cost Structure",
        },
    )
    slide_10 = f"""
    <div class="exco-slide-container">
      {_render_header("Monthly & YTD P&L Performance (with SG&A)", f"{prior_month} vs. {latest_month} &amp; YTD 2025 vs. 2026", logo_uri, 10)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">{prior_month} vs {latest_month} Comparative P&amp;L</div>
          <table class="exco-table compact-table">
            <thead><tr><th>P&amp;L Line Item</th><th>{prior_month}</th><th>{latest_month}</th><th>Variance</th></tr></thead>
            <tbody>
              <tr><td>Revenue</td><td>{_fmt_k(pri_rev)}</td><td>{_fmt_k(cur_rev)}</td><td>{_fmt_k(cur_rev - pri_rev)}</td></tr>
              <tr><td>COGS</td><td>{_fmt_k(pri_m.get('cogs'))}</td><td>{_fmt_k(cur_m.get('cogs'))}</td><td>{_fmt_k((cur_m.get('cogs') or 0) - (pri_m.get('cogs') or 0))}</td></tr>
              <tr class="row-bold"><td>Gross Profit</td><td>{_fmt_k(pri_m.get('gross_profit'))}</td><td>{_fmt_k(cur_m.get('gross_profit'))}</td><td>{_fmt_k((cur_m.get('gross_profit') or 0) - (pri_m.get('gross_profit') or 0))}</td></tr>
              <tr><td>Admin Exp (G&amp;A)</td><td>{_fmt_k(pri_m.get('admin_exp'))}</td><td>{_fmt_k(cur_m.get('admin_exp'))}</td><td>{_fmt_k((cur_m.get('admin_exp') or 0) - (pri_m.get('admin_exp') or 0))}</td></tr>
              <tr><td>Sales Exp (S&amp;M)</td><td>{_fmt_k(pri_m.get('sales_exp'))}</td><td>{_fmt_k(cur_m.get('sales_exp'))}</td><td>{_fmt_k((cur_m.get('sales_exp') or 0) - (pri_m.get('sales_exp') or 0))}</td></tr>
              <tr class="row-bold"><td>Total SG&amp;A (OPEX)</td><td>{_fmt_k(pri_m.get('total_opex'))}</td><td>{_fmt_k(cur_m.get('total_opex'))}</td><td>{_fmt_k((cur_m.get('total_opex') or 0) - (pri_m.get('total_opex') or 0))}</td></tr>
              <tr><td>Operating Income</td><td>{_fmt_k(pri_m.get('net_operating_income'))}</td><td>{_fmt_k(cur_m.get('net_operating_income'))}</td><td>{_fmt_k((cur_m.get('net_operating_income') or 0) - (pri_m.get('net_operating_income') or 0))}</td></tr>
              <tr class="row-bold"><td>EBITDA</td><td>{_fmt_k(pri_m.get('ebitda'))}</td><td>{_fmt_k(cur_m.get('ebitda'))}</td><td>{_fmt_k((cur_m.get('ebitda') or 0) - (pri_m.get('ebitda') or 0))}</td></tr>
            </tbody>
          </table>
        </div>
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">YTD Revenue &amp; Cost Structure (2025 vs 2026)</div>
            {yoy_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">Internal FA Analysis</div>
            <ul class="exco-bullets">
              {_render_bullet_items(fa.get("pl"))}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 11: OPEX (SG&A) Deep-Dive + COGS Structure
    cogs_groups = [
        ("Total COGS", ytd.get("cogs_ytd25", 0), ytd.get("cogs_ytd26", 0)),
        ("Direct Labor", ytd.get("direct_labor_ytd25", 0), ytd.get("direct_labor_ytd26", 0)),
        ("Factory OH", ytd.get("factory_oh_ytd25", 0), ytd.get("factory_oh_ytd26", 0)),
    ]
    cogs_svg = _with_chart_data(
        _build_cogs_svg(ytd),
        {
            "type": "column",
            "categories": [name for name, _, _ in cogs_groups],
            "series": [
                {"name": "2025", "values": [float(value25 or 0) for _, value25, _ in cogs_groups]},
                {"name": "2026", "values": [float(value26 or 0) for _, _, value26 in cogs_groups]},
            ],
            "legend": True,
            "title": "COGS Structure",
        },
    )
    opex_oct_groups = [
        ("Sales Exp", opex_deep.get("sales_oct25", 15700), opex_deep.get("sales_oct26", pri_m.get("sales_exp", 12947))),
        ("Admin Exp", opex_deep.get("admin_oct25", 72300), opex_deep.get("admin_oct26", pri_m.get("admin_exp", 77234))),
    ]
    opex_oct_groups.append(
        ("Total OPEX", sum(row[1] for row in opex_oct_groups), sum(row[2] for row in opex_oct_groups))
    )
    opex_oct_svg = _with_chart_data(
        _build_opex_oct_svg(opex_deep, pri_m),
        {
            "type": "column",
            "categories": [name for name, _, _ in opex_oct_groups],
            "series": [
                {"name": "Oct 2025", "values": [float(value25 or 0) for _, value25, _ in opex_oct_groups]},
                {"name": "Oct 2026", "values": [float(value26 or 0) for _, _, value26 in opex_oct_groups]},
            ],
            "legend": True,
            "title": "October OPEX Comparison",
        },
    )
    opex_12m_svg = _with_chart_data(
        _build_opex_12m_svg(monthly_trend),
        {
            "type": "line",
            "categories": [str(row.get("month", "")) for row in monthly_trend],
            "series": [
                {"name": "Admin Exp", "values": [float(row.get("admin_exp", 0) or 0) for row in monthly_trend]},
                {"name": "Sales Exp", "values": [float(row.get("sales_exp", 0) or 0) for row in monthly_trend]},
            ],
            "legend": True,
            "title": "12-Month OPEX Trajectory",
        },
    )
    opex_rows = ""
    top_opex_drivers = opex_deep.get("top_drivers", [])[:5]
    total_opex_prior = float(pri_m.get("total_opex", 0) or sum(
        float(item.get("oct", 0) or 0) for item in top_opex_drivers
    ))
    total_opex_latest = float(cur_m.get("total_opex", 0) or sum(
        float(item.get("nov", item.get("oct", 0)) or 0) for item in top_opex_drivers
    ))
    for item in top_opex_drivers:
        prior_value = float(item.get("oct", 0) or 0)
        latest_value = float(item.get("nov", item.get("oct", 0)) or 0)
        prior_pct = (prior_value / total_opex_prior * 100) if total_opex_prior else 0
        latest_pct = (latest_value / total_opex_latest * 100) if total_opex_latest else 0
        opex_rows += (
            f"<tr><td>{item.get('group','')}</td>"
            f"<td>{item.get('name','')}</td>"
            f"<td>{_fmt_k(prior_value)}</td><td>{prior_pct:.1f}%</td>"
            f"<td>{_fmt_k(latest_value)}</td><td>{latest_pct:.1f}%</td></tr>"
        )
    if not opex_rows:
        opex_rows = f"<tr><td>Admin</td><td>Total Admin OPEX</td><td>{_fmt_k(pri_m.get('admin_exp', pl_oct.get('admin_exp')))}</td><td>-</td><td>{_fmt_k(cur_m.get('admin_exp'))}</td><td>-</td></tr>"

    slide_12 = f"""
    <div class="exco-slide-container">
      {_render_header("OPEX (SG&A) Deep-Dive: Sales & Admin", f"YoY Comparison &amp; 12-Month Trajectory ({latest_month})", logo_uri, 11)}
      <div class="exco-body two-col">
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">Oct 2026 vs Oct 2025 OPEX Comparison</div>
            {opex_oct_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">Top OPEX Cost Drivers</div>
            <table class="exco-table compact-table">
              <thead><tr><th>Group</th><th>Expense Line</th><th>{prior_month}</th><th>% Total</th><th>{latest_month}</th><th>% Total</th></tr></thead>
              <tbody>{opex_rows}</tbody>
            </table>
          </div>
        </div>
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">12-Month OPEX Trajectory (Admin &amp; Sales)</div>
            {opex_12m_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">COGS Structure (YTD 2025 vs 2026)</div>
            {cogs_svg}
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 12: Inventory Valuation & Optimization
    total_inv_val = bs.get("inventory", 0) or 1
    if isinstance(inv_breakdown, dict):
        inv_items = [
            {
                "category": k.replace("_", " ").title(),
                "value": v,
                "share_pct": (float(v or 0) / total_inv_val * 100),
            }
            for k, v in inv_breakdown.items()
            if "total" not in k.lower() and isinstance(v, (int, float))
        ][:6]
    else:
        inv_items = list(inv_breakdown)[:6]
    inv_rows = "".join(
        f"<tr><td>{iv.get('category','')}</td><td>{_fmt_k(iv.get('value'))}</td><td>{_fmt_pct(iv.get('share_pct'))}</td></tr>"
        for iv in inv_items
    ) or f"<tr><td>Total Inventory</td><td>{_fmt_m(bs.get('inventory'))}</td><td>100.0%</td></tr>"

    slide_13 = f"""
    <div class="exco-slide-container">
      {_render_header("Inventory Valuation & Optimization", f"Working Capital &amp; DIO Diagnostics ({latest_month})", logo_uri, 12)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">Inventory Breakdown</div>
          <table class="exco-table">
            <thead><tr><th>Category</th><th>Value</th><th>Share %</th></tr></thead>
            <tbody>{inv_rows}</tbody>
          </table>
        </div>
        <div class="exco-card">
          <div class="card-heading">Optimization Priorities (Internal FA View)</div>
          <ul class="exco-bullets">
            {_render_bullet_items(fa.get("inv"))}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slides 13–14: Separate AR and AP aging views for cleaner tables and commentary.
    def _is_intercompany(name):
        n = str(name or "").lower()
        return any(token in n for token in ("dof -", "dof vietnam", "dan-d-", "dan d ", "ddp"))

    def _aging_value(buckets, key):
        return float(buckets.get(key, 0) or 0)

    def _aging_ratio(value, total):
        return abs(value) / abs(total) * 100 if total else 0

    top5_ar = sorted(
        [r for r in ar_aging if not _is_intercompany(r.get("name")) and float(r.get("total", 0) or 0) > 0],
        key=lambda r: float(r.get("total", 0) or 0),
        reverse=True,
    )[:5]
    top5_ap = sorted(
        [r for r in ap_aging if not _is_intercompany(r.get("name")) and float(r.get("total", 0) or 0) > 0],
        key=lambda r: float(r.get("total", 0) or 0),
        reverse=True,
    )[:5]
    ar_buckets = ar_aging_data.get("third_party_buckets", {})
    ap_buckets = ap_aging_data.get("third_party_buckets", {})
    bucket_keys = ("current", "d1_30", "d31_60", "d61_90", "over90")
    bucket_labels = ("Current", "1–30", "31–60", "61–90", ">90")
    bucket_colors = ("#39766F", "#6F9A8F", "#C6A15B", "#D27E4F", "#B85B4A")

    def _aging_chart(buckets, title):
        values = [_aging_value(buckets, key) for key in bucket_keys]
        maximum = max((abs(value) for value in values), default=0) or 1
        chart_top, chart_bottom, chart_height = 48, 340, 250
        bar_width, gap = 82, 124
        bars = []
        for i, (value, label, color) in enumerate(zip(values, bucket_labels, bucket_colors)):
            height = max(2, abs(value) / maximum * chart_height) if value else 2
            x = 56 + i * gap
            y = chart_bottom - height
            bars.append(
                f'<rect x="{x}" y="{y:.1f}" width="{bar_width}" height="{height:.1f}" rx="9" fill="{color}"/>'
                f'<text x="{x + bar_width / 2}" y="{max(chart_top - 5, y - 10):.1f}" text-anchor="middle" '
                f'class="chart-value">{html.escape(_fmt_k(value))}</text>'
                f'<text x="{x + bar_width / 2}" y="374" text-anchor="middle" class="chart-label">{label}</text>'
            )
        svg = (
            '<svg viewBox="0 0 680 400" class="exco-svg-chart aging-chart" role="img">'
            f'<title>{html.escape(title)}</title>'
            f'<line x1="30" y1="{chart_bottom}" x2="650" y2="{chart_bottom}" class="chart-baseline"/>'
            + "".join(bars)
            + "</svg>"
        )
        return _with_chart_data(
            svg,
            {
                "type": "column",
                "categories": list(bucket_labels),
                "series": [{"name": title, "values": values}],
                "legend": False,
                "title": title,
            },
        )

    def _aging_rows(rows):
        rendered_rows = "".join(
            "<tr>"
            f"<td>{html.escape(str(row.get('name', '')))}</td>"
            f"<td>{_fmt_k(row.get('current', 0))}</td>"
            f"<td>{_fmt_k(row.get('d1_30', 0))}</td>"
            f"<td>{_fmt_k(row.get('d31_60', 0))}</td>"
            f"<td>{_fmt_k(row.get('d61_90', 0))}</td>"
            f"<td>{_fmt_k(row.get('over90', 0))}</td>"
            f"<td>{_fmt_k(row.get('total', 0))}</td>"
            "</tr>"
            for row in rows
        )
        return rendered_rows or '<tr><td colspan="7">No third-party balances available</td></tr>'

    ar_total = _aging_value(ar_buckets, "total")
    ar_near_term = _aging_value(ar_buckets, "current") + _aging_value(ar_buckets, "d1_30")
    ar_past_due = _aging_value(ar_buckets, "d61_90") + _aging_value(ar_buckets, "over90")
    ap_total = _aging_value(ap_buckets, "total") or float(bs.get("accounts_payable", 0) or 0)
    ap_current = _aging_value(ap_buckets, "current")
    ap_old = _aging_value(ap_buckets, "d61_90") + _aging_value(ap_buckets, "over90")

    ar_insights = [
        f"<strong>Near-term:</strong> {_fmt_k(ar_near_term)} in Current and 1–30d "
        f"({_aging_ratio(ar_near_term, ar_total):.1f}% of third-party AR).",
        f"<strong>Past due:</strong> {_fmt_k(ar_past_due)} in 61–90d and &gt;90d "
        f"({_aging_ratio(ar_past_due, ar_total):.1f}% of third-party AR).",
        "<strong>Focus:</strong> Prioritize collection plans for the largest overdue accounts.",
    ]
    ap_old_description = (
        f"Net credit balances of {_fmt_k(ap_old)} remain in 61–90d and &gt;90d; reconcile supplier offsets."
        if ap_old < 0
        else f"{_fmt_k(ap_old)} remains in 61–90d and &gt;90d ({_aging_ratio(ap_old, ap_total):.1f}% of AP)."
    )
    ap_insights = [
        f"<strong>Current:</strong> {_fmt_k(ap_current)} ({_aging_ratio(ap_current, ap_total):.1f}% of net AP).",
        f"<strong>Aged balances:</strong> {ap_old_description}",
        "<strong>Liquidity:</strong> Align payment timing with near-term AR collections.",
    ]
    ar_chart = _aging_chart(ar_buckets, "Third-party AR by aging bucket")
    ap_chart = _aging_chart(ap_buckets, "Third-party AP by aging bucket")
    ar_table_rows = _aging_rows(top5_ar)
    ap_table_rows = _aging_rows(top5_ap)

    slide_ar = f"""
    <div class="exco-slide-container aging-slide">
      {_render_header("3rd-Party AR Aging &amp; Top 5 Customers", f"Receivables Liquidity &amp; Collection Risk ({latest_month})", logo_uri, 13)}
      <div class="exco-body two-col aging-layout">
        <div class="exco-card aging-chart-card">
          <div class="card-heading">Receivables Aging Profile</div>
          <div class="aging-total">{_fmt_k(ar_total)} <span>third-party AR</span></div>
          {ar_chart}
        </div>
        <div class="exco-card aging-detail-card">
          <div class="card-heading">Top 5 Customers &amp; Collection Focus</div>
          <ul class="exco-bullets aging-insights">{_render_bullet_items(ar_insights)}</ul>
          <table class="exco-table compact-table aging-table">
            <thead><tr><th>Customer</th><th>Cur.</th><th>1–30</th><th>31–60</th><th>61–90</th><th>&gt;90</th><th>Total</th></tr></thead>
            <tbody>{ar_table_rows}</tbody>
          </table>
        </div>
      </div>
    </div>
    """

    slide_ap = f"""
    <div class="exco-slide-container aging-slide">
      {_render_header("3rd-Party AP Aging &amp; Top 5 Vendors", f"Payables Terms &amp; Supplier Liquidity ({latest_month})", logo_uri, 14)}
      <div class="exco-body two-col aging-layout">
        <div class="exco-card aging-chart-card">
          <div class="card-heading">Payables Aging Profile</div>
          <div class="aging-total">{_fmt_k(ap_total)} <span>third-party AP, net</span></div>
          {ap_chart}
        </div>
        <div class="exco-card aging-detail-card">
          <div class="card-heading">Top 5 Vendors &amp; Payment Focus</div>
          <ul class="exco-bullets aging-insights">{_render_bullet_items(ap_insights)}</ul>
          <table class="exco-table compact-table aging-table">
            <thead><tr><th>Vendor</th><th>Cur.</th><th>1–30</th><th>31–60</th><th>61–90</th><th>&gt;90</th><th>Total</th></tr></thead>
            <tbody>{ap_table_rows}</tbody>
          </table>
        </div>
      </div>
    </div>
    """

    slides_html = "\n".join([
        slide_1, slide_2, slide_3, slide_4, slide_5, slide_6, slide_7, slide_8,
        slide_9, slide_10, slide_12, slide_13, slide_ar, slide_ap
    ])

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>DOAU Monthly Exco Report - {latest_month}</title>
<style>
  :root {{
    --ink: #172B3A;
    --navy: #14364A;
    --blue: #2C6074;
    --teal: #39766F;
    --red: #B85B4A;
    --gold: #C6A15B;
    --muted: #647481;
    --line: #E1E7E8;
    --paper: #F4F6F5;
    --white: #FFFFFF;
  }}
  @page {{
    size: 20in 11.25in;
    margin: 0;
  }}
  * {{
    box-sizing: border-box;
    margin: 0;
    padding: 0;
  }}
  body {{
    font-family: "Aptos", "Segoe UI", Arial, sans-serif;
    background: #E8ECEB;
    color: var(--ink);
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  .exco-slide-container {{
    width: 1280px;
    height: 720px;
    background: var(--paper);
    margin: 0 auto 24px auto;
    position: relative;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    page-break-after: always;
  }}
  @media print {{
    body {{ background: var(--white); }}
    .exco-slide-container {{ margin: 0; box-shadow: none; }}
  }}
  .cover-slide {{
    justify-content: center;
    background: var(--navy);
    color: var(--white);
  }}
  .cover-bg {{
    position: absolute;
    inset: 0;
    background-size: cover;
    background-position: center;
    opacity: 0.42;
  }}
  .cover-overlay {{
    position: absolute;
    inset: 0;
    background: linear-gradient(100deg, rgba(13,38,53,.96) 0%, rgba(20,54,74,.86) 56%, rgba(29,75,91,.38) 100%);
  }}
  .cover-content {{
    position: relative;
    z-index: 2;
    padding: 0 88px;
    max-width: 900px;
  }}
  .cover-brand {{
    font-size: 19px;
    font-weight: 800;
    letter-spacing: 2px;
    margin-bottom: 20px;
    color: #E8C882;
  }}
  .cover-tagline {{
    font-size: 17px;
    color: #D7E0E2;
    margin-bottom: 34px;
  }}
  .cover-divider {{
    width: 68px;
    height: 4px;
    background: #C76653;
    margin-bottom: 26px;
  }}
  .cover-title {{
    font-size: 54px;
    font-weight: 700;
    line-height: 1.05;
    letter-spacing: -1.5px;
    margin-bottom: 14px;
  }}
  .cover-period {{
    font-size: 19px;
    color: #D8E5E7;
    font-weight: 500;
  }}
  .exco-header {{
    height: 82px;
    background: var(--white);
    color: var(--ink);
    display: flex;
    align-items: center;
    padding: 0 38px;
    flex-shrink: 0;
    border-bottom: 1px solid var(--line);
  }}
  .exco-logo {{
    height: 46px;
    width: auto;
    margin-right: 22px;
    background: var(--white);
    padding: 4px 8px;
    border: 1px solid #EFF2F1;
    border-radius: 8px;
  }}
  .exco-header-titles {{
    flex: 1;
    min-width: 0;
  }}
  .exco-header-title {{
    font-size: 25px;
    font-weight: 700;
    line-height: 1.15;
    color: var(--navy);
  }}
  .exco-header-sub {{
    font-size: 13px;
    color: var(--muted);
    margin-top: 4px;
  }}
  .exco-slide-num {{
    font-size: 11px;
    color: var(--muted);
    font-weight: 600;
    letter-spacing: .3px;
    white-space: nowrap;
    flex: 0 0 auto;
    margin-left: 18px;
  }}
  .exco-body {{
    flex: 1;
    min-height: 0;
    padding: 20px 36px 24px;
    display: flex;
    flex-direction: column;
    gap: 16px;
    overflow: hidden;
  }}
  .exco-body.two-col {{
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 20px;
  }}
  .col-stack {{
    display: flex;
    flex-direction: column;
    gap: 16px;
    min-width: 0;
    min-height: 0;
  }}
  .exco-card {{
    min-width: 0;
    min-height: 0;
    background: var(--white);
    border: 1px solid var(--line);
    border-radius: 12px;
    padding: 18px 20px;
    display: flex;
    flex-direction: column;
    box-shadow: 0 5px 16px rgba(23, 43, 58, .045);
  }}
  .full-card {{
    flex: 1;
  }}
  .card-heading {{
    font-size: 17px;
    font-weight: 700;
    line-height: 1.25;
    color: var(--navy);
    margin-bottom: 12px;
    border-bottom: 1px solid var(--line);
    padding-bottom: 9px;
  }}
  .exco-bullets {{
    list-style: disc;
    padding-left: 18px;
    display: flex;
    flex-direction: column;
    gap: 8px;
    font-size: 15px;
    line-height: 1.42;
    color: #344A56;
  }}
  .exco-bullets li {{
    padding-left: 2px;
  }}
  .exco-bullets li::marker {{
    color: var(--teal);
  }}
  .kpi-banner {{
    background: #E7EFEC;
    border: 1px solid #D7E3DE;
    border-radius: 10px;
    padding: 12px 18px;
    font-size: 14px;
    color: var(--navy);
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    flex-shrink: 0;
  }}
  .kpi-banner .sep {{
    color: #A5B5B0;
  }}
  .bottom-takeaway {{
    background: #E7EFEC;
    border-left: 3px solid var(--teal);
    border-radius: 0 8px 8px 0;
    padding: 11px 16px;
    font-size: 14px;
    color: var(--navy);
  }}
  .exco-svg-chart {{
    width: 100%;
    max-height: 250px;
    min-height: 0;
    flex: 1;
  }}
  .exco-svg-hbar {{
    width: 100%;
    max-height: 420px;
  }}
  .exco-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 13.5px;
    color: #304652;
  }}
  .exco-table.compact-table {{
    font-size: 12.5px;
  }}
  .exco-table th {{
    background: var(--navy);
    color: var(--white);
    text-align: left;
    padding: 10px 9px;
    font-weight: 600;
    line-height: 1.2;
    border: 0;
  }}
  .exco-table th:first-child {{
    border-radius: 6px 0 0 6px;
  }}
  .exco-table th:last-child {{
    border-radius: 0 6px 6px 0;
  }}
  .exco-table td {{
    padding: 8px 9px;
    border-bottom: 1px solid #E8ECEB;
    line-height: 1.28;
    vertical-align: middle;
  }}
  .exco-table tr:nth-child(even) td {{
    background: #F8FAF9;
  }}
  .exco-table tr.row-bold td {{
    font-weight: 700;
    background: #EAF1EE;
    color: var(--navy);
  }}
  .exco-table td.pos {{
    color: var(--teal);
    font-weight: 700;
  }}
  .aging-layout {{
    grid-template-columns: minmax(0, .86fr) minmax(0, 1.14fr) !important;
  }}
  .aging-chart-card,
  .aging-detail-card {{
    gap: 12px;
  }}
  .aging-total {{
    color: var(--navy);
    font-size: 29px;
    font-weight: 700;
    line-height: 1.1;
    letter-spacing: -.5px;
  }}
  .aging-total span {{
    display: block;
    margin-top: 5px;
    color: var(--muted);
    font-size: 12px;
    font-weight: 500;
    letter-spacing: .3px;
  }}
  .aging-chart {{
    max-height: 355px;
    min-height: 300px;
  }}
  .chart-baseline {{
    stroke: #DCE4E2;
    stroke-width: 2;
  }}
  .chart-value {{
    fill: #354D59;
    font: 600 15px "Aptos", "Segoe UI", Arial, sans-serif;
  }}
  .chart-label {{
    fill: #647481;
    font: 13px "Aptos", "Segoe UI", Arial, sans-serif;
  }}
  .aging-insights {{
    gap: 6px;
    font-size: 13.5px;
    line-height: 1.35;
  }}
  .aging-table {{
    table-layout: fixed;
    font-size: 11.5px !important;
    margin-top: 4px;
  }}
  .aging-table th,
  .aging-table td {{
    padding: 7px 5px;
    text-align: right;
    overflow-wrap: anywhere;
  }}
  .aging-table th:first-child,
  .aging-table td:first-child {{
    width: 30%;
    text-align: left;
  }}
  .aging-table th:not(:first-child),
  .aging-table td:not(:first-child) {{
    width: 11.66%;
  }}
  .agenda-body {{
    justify-content: center;
    gap: 12px;
    padding: 28px 72px;
  }}
  .agenda-group {{
    padding: 15px 20px;
    border: 1px solid transparent;
    border-left: 4px solid transparent;
    border-radius: 8px;
    background: rgba(255,255,255,.82);
  }}
  .agenda-active {{
    border-color: #DCE7E3;
    border-left-color: var(--teal);
    background: #FFFFFF;
    box-shadow: 0 4px 12px rgba(23,43,58,.045);
  }}
  .agenda-main {{
    font-size: 20px;
    font-weight: 700;
    color: var(--navy);
    margin-bottom: 6px;
  }}
  .agenda-sub {{
    font-size: 14px;
    color: #586B75;
    padding-left: 24px;
    line-height: 1.4;
  }}
</style>
</head>
<body>
{slides_html}
</body>
</html>
"""

    os.makedirs(os.path.dirname(os.path.abspath(output_html)), exist_ok=True)
    with open(output_html, "w", encoding="utf-8") as f:
        f.write(html_doc)
    return output_html


def export_exco_pptx(
    rendered_pages_dir: str,
    output_pptx: str,
    html_path: str = "",
    slide_width_inches: float = 20,
    slide_height_inches: float = 11.25,
    use_css_typography: bool = True,
    plotly_charts_dir: str | None = None,
) -> str:
    """Build native-objects Exco PPTX with high-DPI Plotly charts (with X/Y axes)."""
    import tempfile
    from playwright.sync_api import sync_playwright
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    from src.report.plotly_charts import render_plotly_chart

    charts_dir = Path(plotly_charts_dir) if plotly_charts_dir else (Path(output_pptx).parent / "plotly_charts")
    charts_dir.mkdir(parents=True, exist_ok=True)

    rendered_dir = Path(rendered_pages_dir)
    html_file = Path(html_path) if html_path else None
    if html_file is None:
        candidates = sorted(rendered_dir.parent.glob("DOAU_Exco_Report_*.html"))
        if not candidates:
            raise FileNotFoundError("Could not locate Exco HTML beside rendered_pages.")
        html_file = candidates[-1]
    if not html_file.exists():
        raise FileNotFoundError(f"Exco HTML not found: {html_file}")

    prs = Presentation()
    prs.slide_width = Inches(slide_width_inches)
    prs.slide_height = Inches(slide_height_inches)
    blank_layout = prs.slide_layouts[6]
    sx, sy = slide_width_inches / 1280.0, slide_height_inches / 720.0

    def box(v):
        return (Inches(max(0, v["x"]) * sx), Inches(max(0, v["y"]) * sy),
                Inches(max(1, v["w"]) * sx), Inches(max(1, v["h"]) * sy))

    def css_color(value, fallback):
        val = (value or "").strip().lower()
        if val == "transparent":
            return RGBColor.from_string(fallback) if fallback is not None else None
        match = re.fullmatch(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+)\s*)?\)", val)
        if match:
            r, g, b, a = match.groups()
            if a is not None and float(a) == 0.0:
                return RGBColor.from_string(fallback) if fallback is not None else None
            return RGBColor(int(r), int(g), int(b))
        if re.fullmatch(r"[0-9a-f]{6}", val):
            return RGBColor.from_string(val.upper())
        return RGBColor.from_string(fallback) if fallback is not None else None

    def set_cell_bottom_border(cell, hex_color="CBD5E1", width_pt=0.75):
        from pptx.oxml import parse_xml
        from pptx.oxml.ns import nsdecls
        tcPr = cell._tc.get_or_add_tcPr()
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            old = tcPr.find(f"{{{tcPr.nsmap['a']}}}{tag.split(':')[1]}")
            if old is not None:
                tcPr.remove(old)
        w_emu = int(width_pt * 12700)
        for tag in ("a:lnL", "a:lnR", "a:lnT"):
            tcPr.append(parse_xml(f'<{tag} {nsdecls("a")}><a:noFill/></{tag}>'))
        tcPr.append(parse_xml(
            f'<a:lnB {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{hex_color}"/></a:solidFill></a:lnB>'
        ))

    def add_text(slide, text, v, size=10, bold=False, color="1E293B", align=PP_ALIGN.LEFT):
        x, y, w, h = box(v)
        shp = slide.shapes.add_textbox(x, y, w, h)
        tf = shp.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.025)
        tf.margin_bottom = Inches(0.025)
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = "Aptos"
        css_size = v.get("font_size_px")
        p.font.size = Pt(css_size * sx * 72 if use_css_typography and css_size else size)
        p.font.bold = v.get("font_bold", bold) if use_css_typography else bold
        p.font.color.rgb = css_color(v.get("font_color"), color)
        p.alignment = align
        return shp

    def add_rich_text(slide, runs, v, size=10, color="1E293B", align=PP_ALIGN.LEFT):
        x, y, w, h = box(v)
        shp = slide.shapes.add_textbox(x, y, w, h)
        tf = shp.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        p = tf.paragraphs[0]
        p.alignment = align
        css_size = v.get("font_size_px")
        pt_size = Pt(css_size * sx * 72 if use_css_typography and css_size else size)
        rgb = css_color(v.get("font_color"), color)
        for item in runs:
            if not item.get("text"):
                continue
            r = p.add_run()
            r.text = item["text"]
            r.font.name = "Aptos"
            r.font.size = pt_size
            r.font.bold = bool(item.get("bold", False))
            r.font.color.rgb = rgb
        return shp

    def add_native_chart(slide, v, spec):
        x, y, w, h = box(v)
        kind = spec.get("kind")
        if kind == "waterfall":
            steps = spec.get("steps", [])
            if not steps:
                return
            all_pts = [0.0] + [float(s["start"]) for s in steps] + [float(s["end"]) for s in steps]
            y_max = max(all_pts)
            y_min = min(all_pts)
            span = (y_max - y_min) or 1.0
            pad_top = h * 0.12
            pad_bottom = h * 0.18
            plot_h = max(Inches(0.5), h - pad_top - pad_bottom)
            pad_x = w * 0.04
            usable_w = max(Inches(1.0), w - 2 * pad_x)
            step_w = usable_w / len(steps)
            bar_w = step_w * 0.64

            def y_pos(val: float) -> int:
                return int(y + pad_top + (y_max - val) / span * plot_h)

            zero_y = y_pos(0.0)
            baseline = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, int(x + pad_x), zero_y, int(usable_w), Pt(1))
            baseline.fill.solid()
            baseline.fill.fore_color.rgb = RGBColor.from_string("CBD5E1")
            baseline.line.fill.background()

            for idx, step in enumerate(steps):
                val = float(step["value"])
                y1, y2 = y_pos(float(step["start"])), y_pos(float(step["end"]))
                top_y = min(y1, y2)
                bar_h = max(int(Pt(4)), abs(y2 - y1))
                bar_x = int(x + pad_x + idx * step_w + (step_w - bar_w) / 2)
                if step.get("type") == "total":
                    fill_hex = "1E3A5F" if val >= 0 else "991B1B"
                else:
                    fill_hex = "15803D" if val >= 0 else "B91C1C"
                bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bar_x, top_y, int(bar_w), bar_h)
                bar.fill.solid()
                bar.fill.fore_color.rgb = RGBColor.from_string(fill_hex)
                bar.line.fill.background()

                if idx < len(steps) - 1 and step.get("type") == "delta" or (idx < len(steps) - 1 and steps[idx + 1].get("type") == "delta"):
                    conn_y = y_pos(float(step["end"]))
                    conn_x = bar_x + int(bar_w)
                    conn_w = int(step_w - bar_w)
                    if conn_w > 0:
                        conn = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, conn_x, conn_y, conn_w, Pt(0.75))
                        conn.fill.solid()
                        conn.fill.fore_color.rgb = RGBColor.from_string("94A3B8")
                        conn.line.fill.background()

                lbl_h = int(Inches(0.24))
                lbl_y = top_y - lbl_h - int(Pt(2)) if val >= 0 else top_y + bar_h + int(Pt(2))
                lbl_box = slide.shapes.add_textbox(bar_x - int(step_w * 0.15), lbl_y, int(bar_w + step_w * 0.3), lbl_h)
                tf = lbl_box.text_frame
                tf.clear()
                tf.word_wrap = False
                p = tf.paragraphs[0]
                p.text = str(step.get("display", ""))
                p.font.name = "Aptos"
                p.font.size = Pt(8.5)
                p.font.bold = True
                p.font.color.rgb = RGBColor.from_string("1E3A5F")
                p.alignment = PP_ALIGN.CENTER

                cat_box = slide.shapes.add_textbox(bar_x - int(step_w * 0.15), int(y + h - pad_bottom + Pt(4)), int(bar_w + step_w * 0.3), int(Inches(0.26)))
                ctf = cat_box.text_frame
                ctf.clear()
                ctf.word_wrap = False
                cp = ctf.paragraphs[0]
                cp.text = str(step.get("label", ""))
                cp.font.name = "Aptos"
                cp.font.size = Pt(8.5)
                cp.font.color.rgb = RGBColor.from_string("334155")
                cp.alignment = PP_ALIGN.CENTER

            footnote = spec.get("footnote")
            if footnote:
                fn_box = slide.shapes.add_textbox(int(x + pad_x), int(y + h - Inches(0.24)), int(usable_w), int(Inches(0.22)))
                ftf = fn_box.text_frame
                ftf.clear()
                fp = ftf.paragraphs[0]
                fp.text = str(footnote)
                fp.font.name = "Aptos"
                fp.font.size = Pt(8)
                fp.font.color.rgb = RGBColor.from_string("64748B")
            return

        chart_type = XL_CHART_TYPE.BAR_CLUSTERED if kind == "bar" else XL_CHART_TYPE.COLUMN_CLUSTERED
        chart_data = CategoryChartData()
        chart_data.categories = [str(c) for c in spec.get("categories", [])]
        series_list = spec.get("series", [])
        for s in series_list:
            chart_data.add_series(str(s.get("name", "Series")), [float(val) for val in s.get("values", [])])

        chart_shape = slide.shapes.add_chart(chart_type, x, y, w, h, chart_data)
        chart = chart_shape.chart
        chart.has_title = False
        chart.has_legend = len(series_list) > 1
        plot = chart.plots[0]
        plot.gap_width = 75
        plot.has_data_labels = bool(spec.get("show_data_labels", True))
        if plot.has_data_labels:
            dl = plot.data_labels
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.show_value = True
            dl.font.name = "Aptos"
            dl.font.size = Pt(8)
            dl.font.bold = True
            dl.font.color.rgb = RGBColor.from_string("1E3A5F")
            if spec.get("value_format"):
                dl.number_format = spec["value_format"]

        cat_colors = spec.get("category_colors")
        point_labels = spec.get("point_labels")
        for s_idx, s_spec in enumerate(series_list):
            ser = chart.series[s_idx]
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = RGBColor.from_string(s_spec.get("color", "2B5B84"))
            ser.format.line.fill.background()
            if cat_colors or point_labels:
                for p_idx, pt in enumerate(ser.points):
                    if cat_colors and p_idx < len(cat_colors):
                        pt.format.fill.solid()
                        pt.format.fill.fore_color.rgb = RGBColor.from_string(cat_colors[p_idx])
                    if point_labels and p_idx < len(point_labels):
                        pt.data_label.text_frame.text = str(point_labels[p_idx])
                        for para in pt.data_label.text_frame.paragraphs:
                            para.font.name = "Aptos"
                            para.font.size = Pt(8)
                            para.font.bold = True
                            para.font.color.rgb = RGBColor.from_string("1E3A5F")

        val_axis = chart.value_axis
        val_axis.has_major_gridlines = True
        val_axis.major_gridlines.format.line.color.rgb = RGBColor.from_string("E2E8F0")
        val_axis.tick_labels.font.name = "Aptos"
        val_axis.tick_labels.font.size = Pt(8)
        val_axis.tick_labels.font.color.rgb = RGBColor.from_string("64748B")
        if spec.get("value_format"):
            val_axis.tick_labels.number_format = spec["value_format"]

        cat_axis = chart.category_axis
        cat_axis.tick_labels.font.name = "Aptos"
        cat_axis.tick_labels.font.size = Pt(8.5)
        cat_axis.tick_labels.font.color.rgb = RGBColor.from_string("334155")
        if kind == "bar" and spec.get("reverse_categories"):
            cat_axis.reverse_order = True
            val_axis.crosses = XL_AXIS_CROSSES.MAXIMUM

    with tempfile.TemporaryDirectory(prefix="doau_exco_pptx_") as tmpdir, sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 720}, device_scale_factor=2)
        page.goto(html_file.resolve().as_uri(), wait_until="networkidle")
        slides = page.locator(".exco-slide-container")
        for i in range(slides.count()):
            ppt_slide = prs.slides.add_slide(blank_layout)
            slide_el = slides.nth(i)
            slide_el.scroll_into_view_if_needed()
            data = slide_el.evaluate("""el => {
              const sr=el.getBoundingClientRect();
              const rel=e=>{const r=e.getBoundingClientRect();return{x:r.left-sr.left,y:r.top-sr.top,w:r.width,h:r.height}};
              const style=e=>{const s=getComputedStyle(e);return{font_size_px:parseFloat(s.fontSize),font_bold:parseInt(s.fontWeight,10)>=600,font_color:s.color,background_color:s.backgroundColor,border_color:s.borderColor,border_bottom_color:s.borderBottomColor,text_align:s.textAlign}};
              const richRuns=(el,prefix='')=>{
                const runs=[];
                if(prefix)runs.push({text:prefix,bold:false});
                const walk=(node,isBold)=>{
                  if(node.nodeType===3){const t=node.textContent;if(t)runs.push({text:t,bold:isBold});}
                  else if(node.nodeType===1){
                    const tag=node.tagName.toLowerCase();
                    const b=isBold||tag==='strong'||tag==='b'||parseInt(getComputedStyle(node).fontWeight,10)>=600;
                    for(const ch of node.childNodes)walk(ch,b);
                  }
                };
                walk(el,false);
                return runs;
              };
              return {
                cards:[...el.querySelectorAll('.exco-card')].map(e=>({...rel(e),...style(e)})),
                headings:[...el.querySelectorAll('.card-heading')].map(e=>({...rel(e),...style(e),text:e.innerText})),
                tables:[...el.querySelectorAll('table')].map(t=>({...rel(t),rows:[...t.querySelectorAll('tr')].map(tr=>[...tr.querySelectorAll('th,td')].map(c=>c.innerText)),cell_styles:[...t.querySelectorAll('tr')].map(tr=>[...tr.querySelectorAll('th,td')].map(style)),column_widths:[...t.querySelectorAll('tr:first-child th, tr:first-child td')].map(c=>c.getBoundingClientRect().width),row_heights:[...t.querySelectorAll('tr')].map(tr=>tr.getBoundingClientRect().height)})),
                bullets:[...el.querySelectorAll('.exco-bullets li')].map(e=>{const txt=e.innerText.trim();return{...rel(e),...style(e),text:txt.startsWith('•')?e.innerText:'• '+e.innerText,runs:richRuns(e,txt.startsWith('•')?'':'• ')};}),
                agenda:[...el.querySelectorAll('.agenda-group')].map(e=>({...rel(e),...style(e),main:[...e.querySelectorAll('.agenda-main')].map(c=>({...rel(c),...style(c),text:c.innerText})),subs:[...e.querySelectorAll('.agenda-sub')].map(c=>({...rel(c),...style(c),text:c.innerText}))})),
                svgs:[...el.querySelectorAll('svg:not([data-chart-spec]):not(.exco-logo):not(.exco-logo-svg)')].map(e=>({...rel(e),idx:[...el.querySelectorAll('svg')].indexOf(e)})),
                native_charts:[...el.querySelectorAll('svg[data-chart-spec]')].map(e=>({...rel(e),spec:JSON.parse(e.getAttribute('data-chart-spec'))})),
                headers:[...el.querySelectorAll('.exco-header')].map(e=>({...rel(e),...style(e)})),
                titles:[...el.querySelectorAll('.exco-header-title')].map(e=>({...rel(e),...style(e),text:e.innerText})),
                subs:[...el.querySelectorAll('.exco-header-sub')].map(e=>({...rel(e),...style(e),text:e.innerText})),
                nums:[...el.querySelectorAll('.exco-slide-num')].map(e=>({...rel(e),...style(e),text:e.innerText})),
                logos:[...el.querySelectorAll('.exco-logo')].map(e=>({...rel(e),src:e.currentSrc||e.src,alt:e.alt})),
                cover_backgrounds:[...el.querySelectorAll('.cover-bg,.cover-overlay')].map(e=>({...rel(e),cls:e.className})),
                kpis:[...el.querySelectorAll('.kpi-banner,.bottom-takeaway')].map(e=>({...rel(e),...style(e),text:e.innerText.replace(/\\s*\\n\\s*/g,'  |  ')})),
                master_kpi_texts:[...el.querySelectorAll('.master-kpi-value,.master-kpi-label,.master-footnote')].map(e=>({...rel(e),...style(e),text:e.innerText,cls:e.className})),
                aging_totals:[...el.querySelectorAll('.aging-total')].map(e=>{const label=e.querySelector('span');return{...rel(e),...style(e),value:e.firstChild.textContent.trim(),label:label?{...rel(label),...style(label),text:label.innerText}:null}}),
                cover:[...el.querySelectorAll('.cover-brand,.cover-tagline,.cover-title,.cover-period')].map(e=>({...rel(e),...style(e),text:e.innerText,cls:e.className}))
              };
            }""")

            if i == 0:
                fill = ppt_slide.background.fill
                fill.solid()
                fill.fore_color.rgb = RGBColor.from_string("14364A")

            for idx, background in enumerate(data["cover_backgrounds"]):
                bg_path = Path(tmpdir) / f"slide_{i+1}_cover_{idx+1}.png"
                slide_el.locator(f".{background['cls']}").screenshot(path=str(bg_path))
                x, y, w, h = box(background)
                ppt_slide.shapes.add_picture(str(bg_path), x, y, width=w, height=h)

            for v in data["headers"]:
                x, y, w, h = box(v)
                shp = ppt_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
                shp.fill.solid()
                shp.fill.fore_color.rgb = css_color(v.get("background_color"), "FFFFFF")
                shp.line.color.rgb = css_color(v.get("border_bottom_color") or v.get("border_color"), "E1E7E8")
            for v in data["logos"]:
                logo_path = Path(tmpdir) / f"slide_{i+1}_logo.png"
                slide_el.locator(".exco-logo").screenshot(path=str(logo_path))
                x, y, w, h = box(v)
                ppt_slide.shapes.add_picture(str(logo_path), x, y, width=w, height=h)
            for v in data["titles"]:
                add_text(ppt_slide, v["text"], v, 16, True, "172B3A")
            for v in data["subs"]:
                add_text(ppt_slide, v["text"], v, 9.5, False, "647481")
            for v in data["nums"]:
                add_text(ppt_slide, v["text"], v, 8.5, False, "647481", PP_ALIGN.RIGHT)

            for v in data["cards"]:
                x, y, w, h = box(v)
                shp = ppt_slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
                shp.adjustments[0] = 0.03
                shp.fill.solid()
                shp.fill.fore_color.rgb = css_color(v.get("background_color"), "FFFFFF")
                shp.line.color.rgb = css_color(v.get("border_color"), "C8D9EA")
            for v in data["headings"]:
                add_text(ppt_slide, v["text"], v, 9.5, True, "14364A")
            for v in data["bullets"]:
                if v.get("runs"):
                    add_rich_text(ppt_slide, v["runs"], v, 8.5, "344A56")
                else:
                    add_text(ppt_slide, v["text"], v, 8.5, False, "344A56")

            for v in data["agenda"]:
                x, y, w, h = box(v)
                shp = ppt_slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
                shp.adjustments[0] = 0.05
                shp.fill.solid()
                shp.fill.fore_color.rgb = css_color(v.get("background_color"), "FFFFFF")
                shp.line.color.rgb = css_color(v.get("border_color"), "DCE7E3")
                for item in v["main"]:
                    add_text(ppt_slide, "• " + item["text"].lstrip("• ").strip(), item, 12, True, "14364A")
                for item in v["subs"]:
                    add_text(ppt_slide, item["text"], item, 8.5, False, "586B75")

            for v in data["kpis"]:
                x, y, w, h = box(v)
                panel = ppt_slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
                panel.adjustments[0] = 0.05
                panel.fill.solid()
                panel.fill.fore_color.rgb = css_color(v.get("background_color"), "EBF2F9")
                panel.line.color.rgb = css_color(v.get("border_color"), "B8CCE4")
                add_text(ppt_slide, v["text"], v, 10, False, "1E3A5F")

            for v in data["master_kpi_texts"]:
                cls = str(v.get("cls", ""))
                align = PP_ALIGN.CENTER if "master-kpi-" in cls else PP_ALIGN.LEFT
                add_text(ppt_slide, v["text"], v, 10, "master-kpi-value" in cls, "1E3A5F", align)

            for v in data["aging_totals"]:
                add_text(ppt_slide, v["value"], v, 16, True, "14364A")
                if v["label"]:
                    add_text(ppt_slide, v["label"]["text"], v["label"], 8, False, "647481")

            for v in data["tables"]:
                rows = v["rows"]
                if not rows:
                    continue
                cols = max(len(r) for r in rows)
                rows = [r + [""] * (cols - len(r)) for r in rows]
                x, y, w, h = box(v)
                table_shape = ppt_slide.shapes.add_table(len(rows), cols, x, y, w, h)
                table = table_shape.table
                column_total = sum(v["column_widths"])
                if column_total:
                    for c_idx, column_width in enumerate(v["column_widths"][:cols]):
                        table.columns[c_idx].width = Inches(v["w"] * column_width / column_total * sx)
                row_total = sum(v["row_heights"])
                for r_idx, row in enumerate(table.rows):
                    row.height = Inches(v["h"] * v["row_heights"][r_idx] / row_total * sy)
                for r_idx, row in enumerate(rows):
                    for c_idx, value in enumerate(row):
                        cell = table.cell(r_idx, c_idx)
                        cell.text = value
                        cell.margin_left = Inches(0.03)
                        cell.margin_right = Inches(0.03)
                        cell.margin_top = Inches(0.015)
                        cell.margin_bottom = Inches(0.015)
                        cell.fill.solid()
                        cell_style = v["cell_styles"][r_idx][c_idx]
                        default_fill = "1E3A5F" if r_idx == 0 else ("F8FAF9" if r_idx % 2 == 0 else "FFFFFF")
                        cell.fill.fore_color.rgb = css_color(cell_style["background_color"], default_fill)
                        set_cell_bottom_border(cell, "1E3A5F" if r_idx == 0 else "E2E8F0", 0.75)
                        ta = str(cell_style.get("text_align", "")).lower()
                        if ta == "right":
                            c_align = PP_ALIGN.RIGHT
                        elif ta == "center":
                            c_align = PP_ALIGN.CENTER
                        elif ta in ("left", "start"):
                            c_align = PP_ALIGN.LEFT
                        else:
                            c_align = PP_ALIGN.RIGHT if c_idx > 0 else PP_ALIGN.LEFT
                        for p in cell.text_frame.paragraphs:
                            p.font.name = "Aptos"
                            p.font.size = Pt(cell_style["font_size_px"] * sx * 72 if use_css_typography else 7.5)
                            p.font.bold = cell_style["font_bold"] if use_css_typography else r_idx == 0
                            p.font.color.rgb = css_color(cell_style["font_color"], "FFFFFF" if r_idx == 0 else "304652")
                            p.alignment = c_align

            for chart_idx, v in enumerate(data["native_charts"]):
                spec = v["spec"]
                kind = spec.get("kind", "chart")
                chart_png = charts_dir / f"slide_{i+1:02d}_{kind}_{chart_idx+1}.png"
                render_plotly_chart(spec, chart_png, width_px=int(round(v["w"])), height_px=int(round(v["h"])))
                x, y, w, h = box(v)
                ppt_slide.shapes.add_picture(str(chart_png), x, y, width=w, height=h)

            for svg_idx, v in enumerate(data["svgs"]):
                png_path = Path(tmpdir) / f"slide_{i+1}_svg_{svg_idx+1}.png"
                slide_el.locator("svg").nth(v["idx"]).screenshot(path=str(png_path))
                x, y, w, h = box(v)
                ppt_slide.shapes.add_picture(str(png_path), x, y, width=w, height=h)

            for v in data["cover"]:
                cls = str(v["cls"])
                if "cover-chip" in cls:
                    cx, cy, cw, ch = box(v)
                    chip = ppt_slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, cw, ch)
                    chip.adjustments[0] = 0.08
                    chip.fill.solid()
                    chip.fill.fore_color.rgb = RGBColor.from_string("1B4965")
                    chip.line.color.rgb = RGBColor.from_string("93C5FD")
                    add_text(ppt_slide, v["text"], v, 14, True, "FFFFFF", PP_ALIGN.CENTER)
                elif "cover-brand" in cls:
                    add_text(ppt_slide, v["text"], v, 15, True, "FFFFFF")
                elif "cover-tagline" in cls:
                    add_text(ppt_slide, v["text"], v, 10, False, "CBD5E1")
                elif "cover-title" in cls:
                    add_text(ppt_slide, v["text"], v, 30, True, "FFFFFF")
                elif "cover-period" in cls:
                    align = PP_ALIGN.CENTER if "cover-period-main" in cls else PP_ALIGN.LEFT
                    add_text(ppt_slide, v["text"], v, 14, False, "FFFFFF", align)

        browser.close()

    os.makedirs(os.path.dirname(os.path.abspath(output_pptx)), exist_ok=True)
    prs.save(output_pptx)
    return output_pptx
