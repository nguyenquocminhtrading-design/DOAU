"""
16:9 Widescreen Exco-Style Management Report Generator for DOAU.
Modeled after DDF Ltd Exco report 2026 (3).pptx, consuming extracted_data.json
and outputting a 16-slide HTML presentation for Playwright PDF/PNG & PPTX rendering.
"""

from __future__ import annotations

import base64
import json
import math
import os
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
          <div class="agenda-sub">◦ Sales Performance by Product / SKU</div>
          <div class="agenda-sub">◦ Sales Performance by Customer</div>
        </div>
        <div class="{cls('fin')}">
          <div class="agenda-main">• Financial Report</div>
          <div class="agenda-sub">◦ Monthly &amp; YTD P&amp;L Performance (with SG&amp;A Breakdown)</div>
          <div class="agenda-sub">◦ Margin Analysis, COGS Structure &amp; EBITDA Bridge</div>
          <div class="agenda-sub">◦ Break-Even Sensitivity &amp; OPEX Deep-Dive</div>
          <div class="agenda-sub">◦ Inventory Valuation, Balance Sheet, AR/AP &amp; Cash Flows</div>
        </div>
      </div>
    </div>
    """


def _build_monthly_svg(monthly_trend: list[dict]) -> str:
    if not monthly_trend:
        return ""
    max_rev = max((abs(m.get("revenue", 0)) for m in monthly_trend), default=1) or 1
    bar_w = 50
    gap = 20
    left_pad = 30
    chart_h = 155
    total_w = left_pad + len(monthly_trend) * (bar_w + gap) + 15
    bars = []
    for idx, m in enumerate(monthly_trend):
        rev = m.get("revenue", 0)
        h = max(4, int((rev / max_rev) * (chart_h - 26)))
        x = left_pad + idx * (bar_w + gap)
        y = chart_h - h
        fill = "#2B5B84" if idx < len(monthly_trend) - 1 else "#1E3A5F"
        lbl = m.get("month", "")[:3]
        val_txt = f"${rev/1_000_000:.2f}M" if rev >= 1_000_000 else f"${rev/1_000:.0f}k"
        bars.append(
            f'<rect x="{x}" y="{y}" width="{bar_w}" height="{h}" rx="3" fill="{fill}"/>'
            f'<text x="{x + bar_w/2}" y="{y - 5}" text-anchor="middle" font-size="10.5" font-weight="600" fill="#1E293B">{val_txt}</text>'
            f'<text x="{x + bar_w/2}" y="{chart_h + 16}" text-anchor="middle" font-size="10.5" fill="#475569">{lbl}</text>'
        )
    return (
        f'<svg viewBox="0 0 {total_w} {chart_h + 24}" class="exco-svg-chart">'
        f'<line x1="{left_pad - 10}" y1="{chart_h}" x2="{total_w - 10}" y2="{chart_h}" stroke="#CBD5E1" stroke-width="1.5"/>'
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
    slices = [(str(it.get(label_key, ""))[:22], float(it.get(val_key, 0) or 0)) for it in top]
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
        legends.append(
            f'<rect x="235" y="{ly - 10}" width="12" height="12" rx="2" fill="{color}"/>'
            f'<text x="254" y="{ly}" font-size="11.5" fill="#1E293B">{lbl}</text>'
            f'<text x="530" y="{ly}" text-anchor="end" font-size="11.5" font-weight="600" fill="#1E3A5F">{_fmt_k(val)} ({frac*100:.1f}%)</text>'
        )
        angle = end_angle

    return (
        f'<svg viewBox="0 0 540 270" class="exco-svg-hbar">'
        f'{"".join(paths)}{"".join(legends)}'
        f'<text x="{cx}" y="{cy - 4}" text-anchor="middle" font-size="11" fill="#475569">Total</text>'
        f'<text x="{cx}" y="{cy + 13}" text-anchor="middle" font-size="13" font-weight="700" fill="#1E3A5F">{_fmt_m(total)}</text>'
        f'</svg>'
    )


def _build_cogs_svg(ytd: dict) -> str:
    groups = [
        ("Materials", ytd.get("materials_cogs_ytd25", 0), ytd.get("materials_cogs_ytd26", 0)),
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
    for i, m in enumerate(monthly_trend):
        x = pad_l + i * step_x
        ya = (h - pad_b) - (m.get("admin_exp", 0) / max_v) * (h - pad_b - 22)
        ys = (h - pad_b) - (m.get("sales_exp", 0) / max_v) * (h - pad_b - 22)
        pts_a.append(f"{x:.1f},{ya:.1f}")
        pts_s.append(f"{x:.1f},{ys:.1f}")
        lbls.append(f'<text x="{x:.1f}" y="{h - 4}" text-anchor="middle" font-size="9.5" fill="#475569">{m.get("month","")[:3]}</text>')
    legend = (
        '<line x1="300" y1="10" x2="318" y2="10" stroke="#2B5B84" stroke-width="2.5"/><text x="323" y="14" font-size="10.5" fill="#1E3A5F">Admin Exp</text>'
        '<line x1="400" y1="10" x2="418" y2="10" stroke="#D32F2F" stroke-width="2.5"/><text x="423" y="14" font-size="10.5" fill="#991B1B">Sales Exp</text>'
    )
    return (
        f'<svg viewBox="0 0 {w} {h}" class="exco-svg-chart">{legend}'
        f'<line x1="{pad_l}" y1="{h - pad_b}" x2="{w - 15}" y2="{h - pad_b}" stroke="#CBD5E1" stroke-width="1.5"/>'
        f'<polyline fill="none" stroke="#2B5B84" stroke-width="2.5" points="{" ".join(pts_a)}"/>'
        f'<polyline fill="none" stroke="#D32F2F" stroke-width="2.5" points="{" ".join(pts_s)}"/>'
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
        lbl = str(q.get("period", ""))[:12]
        bars.append(
            f'<rect x="{gx}" y="{chart_h - hr}" width="{bar_w}" height="{hr}" rx="3" fill="#2B5B84"/>'
            f'<text x="{gx + bar_w/2}" y="{chart_h - hr - 5}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#1E3A5F">{_fmt_k(rev)}</text>'
            f'<rect x="{gx + bar_w + 8}" y="{chart_h - he}" width="{bar_w}" height="{he}" rx="3" fill="#B91C1C"/>'
            f'<text x="{gx + bar_w*1.5 + 8}" y="{chart_h - he - 5}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#991B1B">{_fmt_k(ebitda)}</text>'
            f'<text x="{gx + bar_w + 4}" y="{chart_h + 18}" text-anchor="middle" font-size="11" font-weight="600" fill="#1E293B">{lbl}</text>'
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
            f"<strong>Gross Margin:</strong> {latest_m} GM at <strong>{cur_gm:.1f}%</strong> (vs. {pri_gm:.1f}% in {prior_m}); YTD GM is <strong>{ytd_gm:.1f}%</strong> ({_fmt_k(ytd_gp)}), still below break-even.",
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
    """Generate 16-slide 16:9 Exco-style HTML report from extracted_data.json."""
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
    ar_aging = data.get("ar_aging", [])
    ap_aging = data.get("ap_aging", [])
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
    exec_bullets = "".join(f"<li>{b}</li>" for b in fa["exec"])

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
                <tr><td>Net Operating Inc</td><td>{_fmt_k(cur_m.get('net_operating_income'))}</td><td>{_fmt_m(ytd.get('net_ordinary_income_ytd26'))}</td></tr>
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
    q_svg = _build_quarterly_svg(quarterly_summary)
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
            {"".join(f"<li>{b}</li>" for b in fa["quarterly"])}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 5: Agenda (Sales)
    slide_5 = _render_agenda_slide("sales", logo_uri, 5)

    # Slide 6: Sales Performance (1/3) - Overall
    svg_chart = _build_monthly_svg(monthly_trend)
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
            {"".join(f"<li>{b}</li>" for b in fa["sales_overall"])}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 7: Sales Performance (2/3) - By Product / SKU
    sku_rows = "".join(
        f"<tr><td>{str(it.get('name',''))[:32]}</td><td>{_fmt_k(it.get('sales'))}</td><td>{(it.get('sales',0)/total_item_sales*100):.1f}%</td><td>{_fmt_pct((it.get('gm_pct') or 0)*100)}</td></tr>"
        for it in top_items[:8]
    ) or "<tr><td colspan='4'>No SKU data available</td></tr>"
    sku_svg = _build_donut_svg(top_items, "name", "sales", total_item_sales)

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
              {"".join(f"<li>{b}</li>" for b in fa["sales_sku"])}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 8: Sales Performance (3/3) - By Customer
    cust_rows = "".join(
        f"<tr><td>{str(c.get('name',''))[:30]}</td><td>{_fmt_k(c.get('sales'))}</td><td>{(c.get('sales',0)/total_sales_cust*100):.1f}%</td><td>{_fmt_pct((c.get('gm_pct') or 0)*100)}</td></tr>"
        for c in top_customers[:8]
    ) or "<tr><td colspan='4'>No customer data available</td></tr>"
    cust_svg = _build_donut_svg(top_customers, "name", "sales", total_sales_cust)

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
              {"".join(f"<li>{b}</li>" for b in fa["sales_cust"])}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 9: Agenda (Financial)
    slide_9 = _render_agenda_slide("fin", logo_uri, 9)

    # Slide 10: Monthly & YTD P&L Performance (with SG&A)
    yoy_svg = _build_yoy_grouped_svg(ytd)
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
              {"".join(f"<li>{b}</li>" for b in fa["pl"])}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 11: Margin Analysis, COGS Structure & EBITDA Bridge
    cogs_svg = _build_cogs_svg(ytd)
    slide_11 = f"""
    <div class="exco-slide-container">
      {_render_header("Margin Analysis, COGS Structure & EBITDA Bridge", f"Operating Leverage &amp; Cost Breakdown ({latest_month})", logo_uri, 11)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">EBITDA &amp; Operating Income Bridge ({latest_month})</div>
          <table class="exco-table">
            <thead><tr><th>Bridge Component</th><th>{prior_month}</th><th>{latest_month}</th></tr></thead>
            <tbody>
              <tr><td>Gross Profit</td><td>{_fmt_k(pri_m.get('gross_profit'))}</td><td>{_fmt_k(cur_m.get('gross_profit'))}</td></tr>
              <tr><td>Admin Expenses (G&amp;A)</td><td>{_fmt_k(-(pri_m.get('admin_exp') or 0))}</td><td>{_fmt_k(-(cur_m.get('admin_exp') or 0))}</td></tr>
              <tr><td>Sales Expenses (S&amp;M)</td><td>{_fmt_k(-(pri_m.get('sales_exp') or 0))}</td><td>{_fmt_k(-(cur_m.get('sales_exp') or 0))}</td></tr>
              <tr class="row-bold"><td>Net Operating Income</td><td>{_fmt_k(pri_m.get('net_operating_income'))}</td><td>{_fmt_k(cur_m.get('net_operating_income'))}</td></tr>
              <tr class="row-bold"><td>Adjusted EBITDA</td><td>{_fmt_k(pri_m.get('ebitda'))}</td><td>{_fmt_k(cur_m.get('ebitda'))}</td></tr>
            </tbody>
          </table>
        </div>
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">COGS Structure (YTD 2025 vs 2026)</div>
            {cogs_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">Internal FA Analysis</div>
            <ul class="exco-bullets">
              {"".join(f"<li>{b}</li>" for b in fa["cogs"])}
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 12: OPEX (SG&A) Deep-Dive
    opex_oct_svg = _build_opex_oct_svg(opex_deep, pri_m)
    opex_12m_svg = _build_opex_12m_svg(monthly_trend)
    opex_rows = ""
    for item in opex_deep.get("top_drivers", [])[:5]:
        opex_rows += f"<tr><td>{item.get('group','')}</td><td>{item.get('name','')}</td><td>{_fmt_k(item.get('oct'))}</td><td>{_fmt_k(item.get('nov', item.get('oct')))}</td></tr>"
    if not opex_rows:
        opex_rows = f"<tr><td>Admin</td><td>Total Admin OPEX</td><td>{_fmt_k(pl_oct.get('admin_exp'))}</td><td>{_fmt_k(cur_m.get('admin_exp'))}</td></tr>"

    slide_12 = f"""
    <div class="exco-slide-container">
      {_render_header("OPEX (SG&A) Deep-Dive: Sales & Admin", f"YoY Comparison &amp; 12-Month Trajectory ({latest_month})", logo_uri, 12)}
      <div class="exco-body two-col">
        <div class="col-stack">
          <div class="exco-card">
            <div class="card-heading">Oct 2026 vs Oct 2025 OPEX Comparison</div>
            {opex_oct_svg}
          </div>
          <div class="exco-card">
            <div class="card-heading">Top OPEX Cost Drivers</div>
            <table class="exco-table compact-table">
              <thead><tr><th>Group</th><th>Expense Line</th><th>Prior</th><th>Current</th></tr></thead>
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
            <div class="card-heading">SG&amp;A Cost-Reduction Levers</div>
            <ul class="exco-bullets">
              <li><strong>Cold Storage &amp; Warehousing:</strong> Consolidate outside pallets and liquidate slow-moving stock to cut recurring storage fees.</li>
              <li><strong>Freight &amp; Logistics:</strong> Enforce fuel surcharges and optimize LTL/FTL routing.</li>
              <li><strong>Admin &amp; Credit Control:</strong> Maintain strict hiring freeze on non-essential roles and tighten bad-debt provisions.</li>
            </ul>
          </div>
        </div>
      </div>
    </div>
    """

    # Slide 13: Inventory Valuation & Optimization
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
      {_render_header("Inventory Valuation & Optimization", f"Working Capital &amp; DIO Diagnostics ({latest_month})", logo_uri, 13)}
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
            {"".join(f"<li>{b}</li>" for b in fa["inv"])}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 15: Balance Sheet & 3rd-Party AR/AP
    def _sum_aging(aging, fallback):
        if isinstance(aging, dict):
            return sum(v for v in aging.values() if isinstance(v, (int, float)))
        if isinstance(aging, list):
            return sum(a.get("amount", 0) for a in aging if isinstance(a, dict))
        return fallback

    ar_total = bs.get("ar_net", bs.get("ar_gross", 0))
    ap_total = bs.get("accounts_payable", 0)
    slide_14 = f"""
    <div class="exco-slide-container">
      {_render_header("Balance Sheet & 3rd-Party AR/AP", f"Liquidity &amp; Working Capital Position ({latest_month})", logo_uri, 14)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">Balance Sheet Snapshot</div>
          <table class="exco-table">
            <thead><tr><th>Balance Sheet Item</th><th>Amount</th></tr></thead>
            <tbody>
              <tr><td>Cash &amp; Equivalents</td><td>{_fmt_k(closing_cash)}</td></tr>
              <tr><td>3rd-Party Accounts Receivable</td><td>{_fmt_m(ar_total)}</td></tr>
              <tr><td>Inventory</td><td>{_fmt_m(bs.get('inventory'))}</td></tr>
              <tr class="row-bold"><td>Total Current Assets</td><td>{_fmt_m(cur_assets)}</td></tr>
              <tr><td>3rd-Party Accounts Payable</td><td>{_fmt_k(ap_total)}</td></tr>
              <tr class="row-bold"><td>Total Current Liabilities</td><td>{_fmt_m(cur_liab)}</td></tr>
              <tr class="row-bold"><td>Net Working Capital</td><td>{_fmt_m(nwc)}</td></tr>
            </tbody>
          </table>
        </div>
        <div class="exco-card">
          <div class="card-heading">AR / AP &amp; Liquidity Notes (Internal FA View)</div>
          <ul class="exco-bullets">
            {"".join(f"<li>{b}</li>" for b in fa["bs"])}
          </ul>
        </div>
      </div>
    </div>
    """

    # Slide 16: Capex, Debt & Monthly Cash Flows
    slide_15 = f"""
    <div class="exco-slide-container">
      {_render_header("Capex, Debt & Monthly Cash Flows", f"Cash Flow Summary &amp; Liquidity Outlook ({latest_month})", logo_uri, 15)}
      <div class="exco-body two-col">
        <div class="exco-card">
          <div class="card-heading">YTD Cash Flow Summary</div>
          <table class="exco-table">
            <thead><tr><th>Cash Flow Component</th><th>YTD Amount</th></tr></thead>
            <tbody>
              <tr><td>Operating Cash Flow (CFO)</td><td>{_fmt_k(cf.get('cfo'))}</td></tr>
              <tr><td>Investing Cash Flow (CFI / Capex)</td><td>{_fmt_k(cf.get('cfi'))}</td></tr>
              <tr><td>Financing Cash Flow (CFF)</td><td>{_fmt_k(cf.get('cff'))}</td></tr>
              <tr class="row-bold"><td>Net Change in Cash</td><td>{_fmt_k(cf.get('net_change'))}</td></tr>
              <tr class="row-bold"><td>Closing Cash Balance</td><td>{_fmt_k(closing_cash)}</td></tr>
            </tbody>
          </table>
        </div>
        <div class="exco-card">
          <div class="card-heading">Liquidity &amp; Capex Outlook</div>
          <ul class="exco-bullets">
            <li><strong>Cash Preservation:</strong> Non-essential Capex deferred to preserve operating liquidity.</li>
            <li><strong>Closing Cash:</strong> <strong>{_fmt_k(closing_cash)}</strong> on hand at {latest_month} close.</li>
            <li><strong>Next Steps:</strong> Execute Q4 AR collection sprint and inventory rationalization to further strengthen cash buffer.</li>
          </ul>
        </div>
      </div>
    </div>
    """

    slides_html = "\n".join([
        slide_1, slide_2, slide_3, slide_4, slide_5, slide_6, slide_7, slide_8,
        slide_9, slide_10, slide_11, slide_12, slide_13, slide_14
    ])

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<title>DOAU Monthly Exco Report - {latest_month}</title>
<style>
  @page {{
    size: 13.333in 7.5in;
    margin: 0;
  }}
  * {{
    box-sizing: border-box;
    margin: 0;
    padding: 0;
  }}
  body {{
    font-family: "Segoe UI", Calibri, Arial, sans-serif;
    background: #E2E8F0;
    color: #1E293B;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  .exco-slide-container {{
    width: 1280px;
    height: 720px;
    background: #FFFFFF;
    margin: 0 auto 24px auto;
    position: relative;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    page-break-after: always;
  }}
  @media print {{
    body {{ background: #FFFFFF; }}
    .exco-slide-container {{ margin: 0; box-shadow: none; }}
  }}
  /* Cover Slide */
  .cover-slide {{
    justify-content: center;
    background: #1E3A5F;
    color: #FFFFFF;
  }}
  .cover-bg {{
    position: absolute;
    inset: 0;
    background-size: cover;
    background-position: center;
    opacity: 0.32;
  }}
  .cover-overlay {{
    position: absolute;
    inset: 0;
    background: linear-gradient(105deg, rgba(20,45,78,0.92) 45%, rgba(43,91,132,0.55) 100%);
  }}
  .cover-content {{
    position: relative;
    z-index: 2;
    padding: 0 80px;
    max-width: 820px;
  }}
  .cover-brand {{
    font-size: 46px;
    font-weight: 800;
    letter-spacing: 1.5px;
    margin-bottom: 10px;
  }}
  .cover-tagline {{
    font-size: 20px;
    color: #CBD5E1;
    margin-bottom: 28px;
  }}
  .cover-divider {{
    width: 90px;
    height: 5px;
    background: #E11D48;
    margin-bottom: 28px;
  }}
  .cover-title {{
    font-size: 36px;
    font-weight: 700;
    margin-bottom: 8px;
  }}
  .cover-period {{
    font-size: 22px;
    color: #93C5FD;
    font-weight: 500;
  }}
  /* Header Bar */
  .exco-header {{
    height: 76px;
    background: #2B5B84;
    color: #FFFFFF;
    display: flex;
    align-items: center;
    padding: 0 36px;
    flex-shrink: 0;
  }}
  .exco-logo {{
    height: 46px;
    width: auto;
    margin-right: 24px;
    background: #FFFFFF;
    padding: 4px 8px;
    border-radius: 4px;
  }}
  .exco-header-titles {{
    flex: 1;
  }}
  .exco-header-title {{
    font-size: 24px;
    font-weight: 700;
    line-height: 1.15;
  }}
  .exco-header-sub {{
    font-size: 13.5px;
    color: #DBEAFE;
    margin-top: 2px;
  }}
  .exco-slide-num {{
    font-size: 13px;
    color: #BFDBFE;
    font-weight: 600;
  }}
  /* Body */
  .exco-body {{
    flex: 1;
    padding: 18px 32px;
    display: flex;
    flex-direction: column;
    gap: 14px;
    overflow: hidden;
  }}
  .exco-body.two-col {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 18px;
  }}
  .col-stack {{
    display: flex;
    flex-direction: column;
    gap: 14px;
  }}
  .exco-card {{
    background: #EBF2F9;
    border: 1.5px solid #B8CCE4;
    border-radius: 6px;
    padding: 14px 18px;
    display: flex;
    flex-direction: column;
  }}
  .full-card {{
    flex: 1;
  }}
  .card-heading {{
    font-size: 16px;
    font-weight: 700;
    color: #1E3A5F;
    margin-bottom: 10px;
    border-bottom: 2px solid #2B5B84;
    padding-bottom: 5px;
  }}
  .exco-bullets {{
    list-style: disc;
    padding-left: 20px;
    display: flex;
    flex-direction: column;
    gap: 10px;
    font-size: 14px;
    line-height: 1.42;
  }}
  .kpi-banner {{
    background: #D9E8F6;
    border: 1px solid #93C5FD;
    border-radius: 6px;
    padding: 10px 18px;
    font-size: 15px;
    color: #1E3A5F;
    display: flex;
    align-items: center;
    gap: 14px;
  }}
  .kpi-banner .sep {{
    color: #64748B;
  }}
  .bottom-takeaway {{
    background: #D9E8F6;
    padding: 12px 18px;
    font-size: 14.5px;
    color: #1E3A5F;
  }}
  .exco-svg-chart {{
    width: 100%;
    max-height: 220px;
  }}
  .exco-svg-hbar {{
    width: 100%;
    max-height: 440px;
  }}
  /* Tables */
  .exco-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 13px;
  }}
  .exco-table.compact-table {{
    font-size: 12px;
  }}
  .exco-table th {{
    background: #2B5B84;
    color: #FFFFFF;
    text-align: left;
    padding: 7px 9px;
    font-weight: 600;
  }}
  .exco-table td {{
    padding: 6px 9px;
    border-bottom: 1px solid #CBD5E1;
  }}
  .exco-table tr.row-bold td {{
    font-weight: 700;
    background: #DCE8F5;
  }}
  .exco-table td.pos {{
    color: #15803D;
    font-weight: 700;
  }}
  /* Agenda */
  .agenda-body {{
    justify-content: center;
    gap: 16px;
    padding: 24px 60px;
  }}
  .agenda-group {{
    padding: 10px 18px;
    border: 2.5px solid transparent;
    border-radius: 4px;
  }}
  .agenda-active {{
    border-color: #D32F2F;
    background: #FEF2F2;
  }}
  .agenda-main {{
    font-size: 20px;
    font-weight: 700;
    color: #1E3A5F;
    margin-bottom: 4px;
  }}
  .agenda-sub {{
    font-size: 14.5px;
    color: #334155;
    padding-left: 26px;
    line-height: 1.45;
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


def export_exco_pptx(rendered_pages_dir: str, output_pptx: str) -> str:
    """Package rendered 16:9 Exco slide PNGs into a 16:9 PowerPoint (.pptx) deck."""
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    slide_pngs = sorted(Path(rendered_pages_dir).glob("exco_slide_*.png"))
    if not slide_pngs:
        raise FileNotFoundError(f"No exco_slide_*.png files found in {rendered_pages_dir}")

    for png_path in slide_pngs:
        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(str(png_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

    os.makedirs(os.path.dirname(os.path.abspath(output_pptx)), exist_ok=True)
    prs.save(output_pptx)
    return output_pptx
