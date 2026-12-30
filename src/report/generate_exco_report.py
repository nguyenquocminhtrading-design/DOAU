"""15-slide 16:9 Exco-style monthly report generator for DOAU.

Consumes ``extracted_data.json`` and produces a data-driven HTML deck (inline SVG
charts + Plotly chart specs) that is rendered to PNG/PPTX. Every headline and
bullet is computed from the JSON; no month-specific literals live in this file.
"""

from __future__ import annotations

import base64
import calendar
import html
import json
import os
import re
import struct
from datetime import datetime
from pathlib import Path

from src.report.exco_charts import (
    aging_svg,
    cash_bridge_svg,
    cogs_monthly_svg,
    cogs_yoy_svg,
    gross_profit_yoy_svg,
    hbar_svg,
    mix_shift_svg,
    monthly_sales_svg,
    opex_monthly_svg,
    opex_yoy_svg,
    pl_yoy_svg,
    pnl_waterfall_svg,
    prior_year_map,
    prior_year_ytd_records,
    quarterly_cumulative_yoy_svg,
    quarterly_svg,
    recent_trend_svg,
    short_month,
    waterfall_svg,
)
from src.report.exco_format import esc, fmt_delta, fmt_k, fmt_m, pct, pct_change
from src.report.exco_insights import (
    aging_bullets,
    aging_rows,
    cash_bullets,
    cashflow_driver_view,
    cashflow_summary,
    cashflow_waterfall_steps,
    cogs_structure_bullets,
    customer_bullets,
    exec_highlights,
    inventory_bullets,
    inventory_items,
    item_share,
    monthly_sales_bullets,
    opex_bullets,
    pl_bullets,
    quarterly_bullets,
    sku_bullets,
    title_aging,
    title_cash,
    title_cogs_structure,
    title_customer,
    title_inventory,
    title_monthly,
    title_opex,
    title_pl,
    title_quarterly,
    title_sku,
    top_customers,
    top_items,
)

TOTAL_SLIDES = 15
COVER_BG_BRAND = "DAN-D FOODS / DOAU"
COVER_TAGLINE = "Leading Global Producer of Branded Nut-Based Healthy Snacks"

# Single source of truth for numbered agenda sections (TOC + slide headers).
AGENDA_SECTIONS: list[dict[str, object]] = [
    {
        "number": "01",
        "label": "Executive Summary",
        "slides": "Slides 3–4",
        "detail": "What happened and why",
    },
    {
        "number": "02",
        "label": "Sales",
        "slides": "Slides 5–7",
        "detail": "Revenue trajectory, SKU and customer mix",
    },
    {
        "number": "03",
        "label": "Financial",
        "slides": "Slides 8–10",
        "detail": "P&L, OPEX and COGS structure",
    },
    {
        "number": "04",
        "label": "Inventory / AR / AP",
        "slides": "Slides 11–13",
        "detail": "Working capital assets and payables",
    },
    {
        "number": "05",
        "label": "Cash Flow",
        "slides": "Slide 14",
        "detail": "Cash flow drivers and cash bridge",
    },
]
SLIDE_SECTION: dict[int, tuple[str, str]] = {
    3: ("01", "Executive Summary"),
    4: ("01", "Executive Summary"),
    5: ("02", "Sales"),
    6: ("02", "Sales"),
    7: ("02", "Sales"),
    8: ("03", "Financial"),
    9: ("03", "Financial"),
    10: ("03", "Financial"),
    11: ("04", "Inventory / AR / AP"),
    12: ("04", "Inventory / AR / AP"),
    13: ("04", "Inventory / AR / AP"),
    14: ("05", "Cash Flow"),
}


def _month_end_label(month_label: str) -> str:
    """Return e.g. '30 Nov 2026' for 'Nov 2026'."""
    try:
        dt = datetime.strptime(month_label.strip(), "%b %Y")
    except ValueError:
        return month_label
    last_day = calendar.monthrange(dt.year, dt.month)[1]
    return dt.strftime(f"{last_day} %b %Y")


EXCO_CSS = """
@page { size: 13.333in 7.5in; margin: 0; }
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: "Aptos", "Segoe UI", Calibri, Arial, sans-serif; background: #E2E8F0; color: #1E293B; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.exco-slide-container { width: 1280px; height: 720px; background: #F8FAFC; margin: 0 auto 24px auto; position: relative; overflow: hidden; display: flex; flex-direction: column; page-break-after: always; }
@media print { body { background: #FFFFFF; } .exco-slide-container { margin: 0; } }

/* Cover */
.cover-slide { background: #142D4E; color: #FFFFFF; }
.cover-bg { position: absolute; inset: 0; background-size: cover; background-position: center; opacity: 0.30; }
.cover-overlay { position: absolute; inset: 0; background: linear-gradient(105deg, rgba(20,45,78,0.94) 40%, rgba(43,91,132,0.58) 100%); }
.cover-content { position: relative; z-index: 2; height: 100%; display: flex; flex-direction: column; justify-content: center; align-items: flex-start; padding: 0 84px; }
.cover-brand { font-size: 52px; font-weight: 700; letter-spacing: 1.2px; line-height: 1.25; }
.cover-tagline { font-size: 21px; color: #CBD5E1; margin-top: 10px; line-height: 1.2; }
.cover-divider { width: 96px; height: 5px; background: #E11D48; margin: 26px 0 22px 0; }
.cover-title { font-size: 44px; font-weight: 700; line-height: 1.2; }
.cover-period { font-size: 23px; color: #93C5FD; font-weight: 500; margin-top: 8px; line-height: 1.2; }

/* Header */
.exco-header { height: 76px; background: #1E3A5F; color: #FFFFFF; display: flex; align-items: center; padding: 0 28px; gap: 18px; flex-shrink: 0; border-bottom: 2px solid #93C5FD; }
.exco-logo { height: 46px; width: auto; margin-right: 6px; background: transparent; padding: 0; border-radius: 0; object-fit: contain; }
.cover-logo { height: 64px; width: auto; margin: 0 0 18px 0; align-self: flex-start; }
.exco-header-titles { flex: 1; min-width: 0; }
.exco-header-title { font-size: var(--title-size, 23px); font-weight: 700; line-height: 1.2; white-space: nowrap; }
.exco-header-sub { font-size: var(--sub-size, 13.5px); color: #DBEAFE; margin-top: 1px; white-space: nowrap; line-height: 1.2; }
.exco-slide-num { font-size: var(--num-size, 12.5px); color: #BFDBFE; font-weight: 700; white-space: nowrap; text-align: right; line-height: 1.2; }

/* Body & layout */
.exco-body { flex: 1; min-height: 0; padding: 12px 36px 14px 36px; display: flex; flex-direction: column; gap: 10px; overflow: hidden; }
.two-col { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 12px; flex: 1; min-height: 0; }
.two-col.left-wide { grid-template-columns: minmax(0, 46fr) minmax(0, 54fr); }
.two-col.left-narrow { grid-template-columns: minmax(0, 42fr) minmax(0, 58fr); }
.col-stack { display: flex; flex-direction: column; gap: 10px; min-height: 0; min-width: 0; }
.grow { flex: 1 1 0; min-height: 0; min-width: 0; }
.exco-card { background: #FFFFFF; border: 1px solid #C8D9EA; border-radius: 12px; padding: 8px 12px; display: flex; flex-direction: column; min-height: 0; min-width: 0; box-shadow: 0 6px 18px rgba(30,58,95,0.07); }
.cogs-top { display: grid; grid-template-columns: minmax(0, 46fr) minmax(0, 54fr); gap: 12px; flex: 0 0 186px; min-height: 0; }
.thankyou-body { position: relative; overflow: hidden; flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center; background: #142D4E; border-radius: 14px; color: #FFFFFF; padding: 48px; }
.thankyou-bg { position: absolute; inset: 0; background-size: cover; background-position: center; opacity: 0.30; }
.thankyou-overlay { position: absolute; inset: 0; background: linear-gradient(105deg, rgba(20,45,78,0.94) 40%, rgba(43,91,132,0.58) 100%); }
.thankyou-content { position: relative; z-index: 2; width: 100%; height: 100%; display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center; gap: 14px; }
.thankyou-body .stat-label { color: #BFDBFE; font-size: 18px; letter-spacing: 0.12em; }
.thankyou-body .stat-value { color: #FFFFFF; font-size: 64px; line-height: 1.3; overflow: visible; width: 100%; white-space: normal; text-align: center; }
.thankyou-body .master-footnote { color: #DBEAFE; font-size: 18px; }
.thankyou-rule { width: 110px; height: 5px; background: #E11D48; border-radius: 3px; margin: 8px 0; }
.card-heading { font-size: var(--heading-size, 16px); font-weight: 700; color: #1E3A5F; line-height: 1.2; border-bottom: 1px solid #D9E6F2; padding-bottom: 4px; margin-bottom: 6px; flex-shrink: 0; }
.table-wrap { flex: 1; min-height: 0; display: flex; flex-direction: column; }
.table-wrap > table { flex: 1; height: 100%; }
.exco-table { width: 100%; border-collapse: collapse; }
.exco-table th { background: #1E3A5F; color: #FFFFFF; font-weight: 700; font-size: var(--th-size, 12px); line-height: 1.2; padding: 4px 6px; text-align: left; white-space: nowrap; }
.exco-table td { font-size: var(--td-size, 12.5px); line-height: 1.2; padding: 4px 6px; border-bottom: 1px solid #E2E8F0; color: #1E293B; }
.exco-table th.num, .exco-table td.num { text-align: right; }
.exco-table tbody tr:nth-child(even) td { background: #F8FAFC; }
.exco-table td.neg { color: #B91C1C; font-weight: 700; }
.exco-table tr.row-bold td { font-weight: 700; background: #EBF2F9; color: #1E3A5F; }
.exco-table tr.total-row td { font-weight: 700; background: #EBF2F9; color: #1E3A5F; }
.exco-table.action-table td:first-child { font-weight: 700; color: #1E3A5F; }
.exco-bullets { list-style: disc; padding-left: 18px; display: flex; flex-direction: column; gap: 6px; font-size: var(--bullet-size, 14px); line-height: 1.2; color: #1E293B; }
.exco-bullets strong { font-weight: 700; }
.exco-bullets.compact { font-size: var(--compact-bullet-size, 13px); line-height: 1.2; gap: 4px; margin-bottom: 6px; flex-shrink: 0; }
.chart-wrap { flex: 1; min-height: 0; min-width: 0; display: flex; align-items: center; justify-content: center; }
.exco-svg-chart { width: 100%; height: 100%; display: block; }
.kpi-strip { display: flex; align-items: center; white-space: nowrap; background: #EBF2F9; border: 1px solid #B8CCE4; border-radius: 10px; padding: 8px 16px; font-size: var(--kpi-size, 14.5px); line-height: 1.2; color: #1E3A5F; flex-shrink: 0; }
.kpi-strip .kpi-label { color: #475569; }
.kpi-strip strong { font-weight: 700; color: #1E3A5F; }
.kpi-strip .sep { color: #94A3B8; margin: 0 12px; }
.takeaway { flex-direction: row; align-items: flex-start; gap: 16px; padding: 8px 16px 9px 16px; border-left: 5px solid #1E3A5F; flex-shrink: 0; }
.takeaway-label { font-size: var(--takeaway-label-size, 12px); font-weight: 700; letter-spacing: 0.04em; text-transform: uppercase; color: #1E3A5F; white-space: nowrap; padding-top: 1px; flex-shrink: 0; line-height: 1.2; }
.takeaway .exco-bullets { flex-direction: row; gap: 22px; padding-left: 16px; font-size: var(--takeaway-bullet-size, 13.5px); line-height: 1.2; flex: 1; }
.takeaway .exco-bullets li { flex: 1 1 0; }
.takeaway-stacked { flex-direction: column; align-items: stretch; gap: 4px; padding: 0 0 0 14px; border-left: 4px solid #1E3A5F; flex-shrink: 0; }
.takeaway-stacked .takeaway-label { padding-top: 0; }
.takeaway-stacked .exco-bullets { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 4px 18px; padding-left: 16px; font-size: var(--takeaway-bullet-size, 13.5px); line-height: 1.2; }
.stat-row { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 12px; flex-shrink: 0; }
.stat-tile { align-items: center; justify-content: center; text-align: center; padding: 10px 14px; gap: 3px; }
.stat-label { font-size: var(--stat-label-size, 12px); color: #475569; font-weight: 700; letter-spacing: 0.04em; text-transform: uppercase; line-height: 1.2; }
.stat-value { font-size: var(--stat-value-size, 24px); font-weight: 700; color: #1E3A5F; line-height: 1.2; white-space: nowrap; }
.stat-value.neg { color: #B91C1C; }
.master-footnote { font-size: 11px; color: #64748B; line-height: 1.2; flex-shrink: 0; }
.toc-grid { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); grid-template-rows: repeat(3, minmax(0, 1fr)); gap: 14px; }
.agenda-group { background: #FFFFFF; border: 1px solid #C8D9EA; border-radius: 12px; padding: 18px 22px; box-shadow: 0 6px 18px rgba(30,58,95,0.07); display: flex; flex-direction: column; justify-content: center; min-height: 0; }
.agenda-main { font-size: var(--agenda-main-size, 20px); font-weight: 700; color: #1E3A5F; line-height: 1.2; }
.agenda-sub { font-size: var(--agenda-sub-size, 14px); color: #475569; margin-top: 7px; line-height: 1.2; }
.agenda-group.info-card { background: #EBF2F9; border-color: #B8CCE4; }
.agenda-group.info-card .agenda-main { font-size: var(--info-main-size, 17px); line-height: 1.15; }
.agenda-group.info-card .agenda-sub { font-size: var(--info-sub-size, 13px); margin-top: var(--info-sub-mt, 4px); line-height: var(--info-sub-lh, 1.2); }
"""

# Per-slide typography overrides ported from the user-approved 2026-11 Exco deck.
SLIDE_STYLE_VARS: dict[int, dict[str, str]] = {
    2: {
        "title-size": "30.1px",
        "sub-size": "20.6px",
        "num-size": "19.6px",
        "agenda-main-size": "27.1px",
        "agenda-sub-size": "21.1px",
        "info-main-size": "24.1px",
        "info-sub-size": "20.1px",
        "info-sub-lh": "1.08",
        "info-sub-mt": "1px",
    },
    3: {
        "title-size": "22.99px",
        "sub-size": "17.04px",
        "num-size": "15.16px",
        "bullet-size": "15.4px",
        "th-size": "18.21px",
        "td-size": "18.71px",
    },
    4: {
        "title-size": "25.65px",
        "sub-size": "16.15px",
        "num-size": "15.16px",
        "kpi-size": "15.5px",
        "takeaway-bullet-size": "17.93px",
        "takeaway-label-size": "16.44px",
    },
    5: {
        "title-size": "26.54px",
        "sub-size": "17.04px",
        "num-size": "16.04px",
        "kpi-size": "18.04px",
        "takeaway-bullet-size": "17.04px",
        "takeaway-label-size": "15.55px",
    },
    6: {
        "title-size": "26.54px",
        "sub-size": "17.04px",
        "num-size": "16.04px",
        "bullet-size": "17.55px",
        "th-size": "15.55px",
        "td-size": "16.04px",
    },
    7: {
        "title-size": "24.76px",
        "sub-size": "15.26px",
        "num-size": "14.27px",
        "bullet-size": "15.77px",
        "th-size": "15.55px",
        "td-size": "16.04px",
    },
    8: {
        "title-size": "25.65px",
        "sub-size": "16.15px",
        "num-size": "15.16px",
        "bullet-size": "15.77px",
        "th-size": "19.1px",
        "td-size": "19.6px",
    },
    9: {
        "title-size": "24.76px",
        "sub-size": "14.8px",
        "num-size": "14.27px",
        "takeaway-bullet-size": "13.5px",
        "takeaway-label-size": "14.5px",
        "th-size": "13.2px",
        "td-size": "15.2px",
    },
    10: {
        "title-size": "24.76px",
        "sub-size": "14.8px",
        "num-size": "14.27px",
        "th-size": "13.2px",
        "td-size": "15.2px",
        "bullet-size": "13.5px",
    },
    11: {"bullet-size": "14.88px", "th-size": "17.32px", "td-size": "17.82px"},
    12: {"compact-bullet-size": "13px", "th-size": "14.66px", "td-size": "15.16px"},
    13: {
        "title-size": "24.76px",
        "sub-size": "15.26px",
        "num-size": "14.27px",
        "compact-bullet-size": "15.65px",
        "th-size": "15.55px",
        "td-size": "16.04px",
    },
    14: {"kpi-size": "14.2px", "th-size": "13px", "td-size": "14px"},
}


def _img_b64(path: Path) -> str:
    if not path.exists():
        return ""
    ext = path.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
    data = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{data}"


def _render_header(title: str, subtitle: str, logo_uri: str, slide_num: int) -> str:
    logo_html = (
        f'<img src="{logo_uri}" class="exco-logo" alt="Dan-D Pak"/>' if logo_uri else ""
    )
    sub_html = f'<div class="exco-header-sub">{subtitle}</div>' if subtitle else ""
    return (
        f'<div class="exco-header">{logo_html}'
        f'<div class="exco-header-titles"><div class="exco-header-title">{title}</div>{sub_html}</div>'
        f'<div class="exco-slide-num">USD ($) &nbsp;|&nbsp; {slide_num} / {TOTAL_SLIDES}</div></div>'
    )


def _slide(
    slide_num: int, title: str, subtitle: str, logo_uri: str, body_html: str
) -> str:
    variables = SLIDE_STYLE_VARS.get(slide_num, {})
    vars_attr = (
        ' style="'
        + ";".join(f"--{key}:{value}" for key, value in variables.items())
        + '"'
        if variables
        else ""
    )
    section = SLIDE_SECTION.get(slide_num)
    if section:
        number, label = section
        subtitle = (
            f"{number} · {label} | {subtitle}" if subtitle else f"{number} · {label}"
        )
    return (
        f'<div class="exco-slide-container s{slide_num:02d}"{vars_attr}>{_render_header(title, subtitle, logo_uri, slide_num)}'
        f'<div class="exco-body">{body_html}</div></div>'
    )


def _render_bullet_items(items: list[str] | None) -> str:
    rendered = []
    for item in items or []:
        content = str(item).strip()
        visible = (
            html.unescape(re.sub(r"<[^>]*>", "", content)).replace("\xa0", " ").strip()
        )
        if visible:
            rendered.append(f"<li>{content}</li>")
    return "".join(rendered)


def _td(value: object, num: bool = False, cls: str = "") -> str:
    klass = " ".join(part for part in ("num" if num else "", cls) if part)
    return f'<td class="{klass}">{value}</td>' if klass else f"<td>{value}</td>"


def _th(value: object, num: bool = False) -> str:
    return f'<th class="num">{value}</th>' if num else f"<th>{value}</th>"


def _thead(headers: list[tuple[str, bool]]) -> str:
    return (
        "<thead><tr>"
        + "".join(_th(label, num) for label, num in headers)
        + "</tr></thead>"
    )


def _tr(cells: list[str], cls: str = "") -> str:
    return (
        f'<tr class="{cls}">' + "".join(cells) + "</tr>"
        if cls
        else "<tr>" + "".join(cells) + "</tr>"
    )


def _kpi_strip(items: list[tuple[str, str]]) -> str:
    parts: list[str] = []
    for idx, (label, value) in enumerate(items):
        if idx:
            parts.append('<span class="sep"> | </span>')
        parts.append(
            f'<span class="kpi-item"><span class="kpi-label">{esc(label)}:</span> <strong>{value}</strong></span>'
        )
    return f'<div class="kpi-strip">{"".join(parts)}</div>'


def _takeaway(bullets: list[str], label: str = "FA takeaway") -> str:
    return (
        f'<div class="exco-card takeaway"><div class="takeaway-label">{esc(label)}</div>'
        f'<ul class="exco-bullets">{_render_bullet_items(bullets)}</ul></div>'
    )


def _takeaway_block(bullets: list[str], label: str = "FA takeaway") -> str:
    return (
        f'<div class="takeaway takeaway-stacked"><div class="takeaway-label">{esc(label)}</div>'
        f'<ul class="exco-bullets">{_render_bullet_items(bullets)}</ul></div>'
    )


def _card_style(style: str, heading_size: float | None) -> str:
    if heading_size is None:
        return style
    extra = f"--heading-size:{heading_size}px"
    return f"{style};{extra}" if style else extra


def _analysis_card(
    bullets: list[str],
    heading_html: str,
    style: str = "flex:1",
    compact: bool = False,
    heading_size: float | None = None,
    slot_id: str = "",
) -> str:
    ul_cls = "exco-bullets compact" if compact else "exco-bullets"
    card_style = _card_style(style, heading_size)
    slot_attr = (
        f' data-ai-slot="{slot_id}" data-ai-items="{len(bullets)}"' if slot_id else ""
    )
    return (
        f'<div class="exco-card analysis" style="{card_style}"{slot_attr}><div class="card-heading">{heading_html}</div>'
        f'<ul class="{ul_cls}">{_render_bullet_items(bullets)}</ul></div>'
    )


def _chart_card(
    heading_html: str,
    svg: str,
    extra_cls: str = "grow",
    style: str = "",
    heading_size: float | None = None,
    footnote: str = "",
) -> str:
    cls = "exco-card" + (f" {extra_cls}" if extra_cls else "")
    card_style = _card_style(style, heading_size)
    style_attr = f' style="{card_style}"' if card_style else ""
    note_html = f'<div class="master-footnote">{footnote}</div>' if footnote else ""
    return (
        f'<div class="{cls}"{style_attr}><div class="card-heading">{heading_html}</div>'
        f'<div class="chart-wrap">{svg}</div>{note_html}</div>'
    )


def _table_card(
    heading_html: str,
    table_html: str,
    *,
    extra_cls: str = "",
    style: str = "",
    heading_size: float | None = None,
) -> str:
    cls = "exco-card" + (f" {extra_cls}" if extra_cls else "")
    card_style = _card_style(style, heading_size)
    style_attr = f' style="{card_style}"' if card_style else ""
    return (
        f'<div class="{cls}"{style_attr}><div class="card-heading">{heading_html}</div>'
        f"{table_html}</div>"
    )


def _table(thead: str, rows: list[str]) -> str:
    return f'<div class="table-wrap"><table class="exco-table">{thead}<tbody>{"".join(rows)}</tbody></table></div>'


# ---------------------------------------------------------------------------
# Slide builders
# ---------------------------------------------------------------------------
def _slide_cover(ctx: dict) -> str:
    bg_style = (
        f'background-image: url("{ctx["factory_uri"]}");' if ctx["factory_uri"] else ""
    )
    logo_html = (
        f'<img src="{ctx["logo_uri"]}" class="exco-logo cover-logo" alt="Dan-D Pak"/>'
        if ctx.get("logo_uri")
        else ""
    )
    return (
        '<div class="exco-slide-container cover-slide">'
        f"<div class=\"cover-bg\" style='{bg_style}'></div>"
        '<div class="cover-overlay"></div>'
        '<div class="cover-content">'
        f"{logo_html}"
        f'<div class="cover-brand">{COVER_BG_BRAND}</div>'
        f'<div class="cover-tagline">{COVER_TAGLINE}</div>'
        '<div class="cover-divider"></div>'
        '<div class="cover-title">Monthly Exco Report</div>'
        f'<div class="cover-period">{esc(ctx["latest_month"])} Management &amp; Financial Review</div>'
        "</div></div>"
    )


def _slide_toc(ctx: dict) -> str:
    sections = [
        (
            f"{section['number']} {esc(str(section['label']))}",
            f"{esc(str(section['slides']))} | {esc(str(section['detail']))}",
        )
        for section in AGENDA_SECTIONS
    ]
    cards = [
        f'<div class="agenda-group"><div class="agenda-main">{main}</div>'
        f'<div class="agenda-sub">{sub}</div></div>'
        for main, sub in sections
    ]
    meta = ctx["meta"]
    viz_name = meta.get("viz_workbook") or "DOAU_Viz"
    cards.append(
        '<div class="agenda-group info-card"><div class="agenda-main">Report Basis</div>'
        f'<div class="agenda-sub">Reporting period: {esc(ctx["latest_month"])}</div>'
        '<div class="agenda-sub">Currency: USD ($)</div>'
        f'<div class="agenda-sub">Source: {esc(viz_name)} → extracted_data.json</div>'
        '<div class="agenda-sub">Unaudited | Internal Exco use only</div></div>'
    )
    body = f'<div class="toc-grid">{"".join(cards)}</div>'
    return _slide(
        2,
        "Table of Contents",
        "One agenda for the full Exco story",
        ctx["logo_uri"],
        body,
    )


def _slide_exec(ctx: dict) -> str:
    data, cur, ytd = ctx["data"], ctx["cur"], ctx["ytd"]
    latest, year, prior_year = ctx["latest_month"], ctx["year"], ctx["prior_year"]
    ytd_gm = ctx["ytd_gm"]
    rev25 = float(ytd.get("revenue_ytd25") or 0.0)
    rev26 = float(ytd.get("revenue_ytd26") or 0.0)
    gp25 = float(ytd.get("gross_profit_ytd25") or 0.0)
    gp26 = float(ytd.get("gross_profit_ytd26") or 0.0)
    opx25 = float(ytd.get("total_opex_ytd25") or 0.0)
    opx26 = float(ytd.get("total_opex_ytd26") or 0.0)
    noi25 = float(ytd.get("net_ordinary_income_ytd25") or 0.0)
    noi26 = float(ytd.get("net_ordinary_income_ytd26") or 0.0)
    eb25 = float(ctx.get("ytd_ebitda_prior") or 0.0)
    eb26 = float(ctx["ytd_ebitda"])
    py_gm = ytd.get("gross_margin_ytd25")
    py_gm = float(py_gm) if py_gm is not None else (gp25 / rev25 if rev25 else 0.0)
    rows: list[str] = []

    def add_row(
        label: str,
        latest_val: str,
        v25: float,
        v26: float,
        *,
        fmt,
        bold: bool = False,
        delta_cls: str = "",
    ):
        delta = v26 - v25
        rows.append(
            _tr(
                [
                    _td(label),
                    _td(latest_val, True),
                    _td(fmt(v25), True),
                    _td(fmt(v26), True),
                    _td(fmt_delta(delta), True, delta_cls),
                ],
                cls="row-bold" if bold else "",
            )
        )

    add_row(
        "Revenue",
        fmt_k(cur.get("revenue")),
        rev25,
        rev26,
        fmt=fmt_m,
        delta_cls="neg" if rev26 < rev25 else "",
    )
    add_row(
        "Gross Profit",
        fmt_k(cur.get("gross_profit")),
        gp25,
        gp26,
        fmt=fmt_k,
        delta_cls="neg" if gp26 < gp25 else "",
    )
    gm_delta_pp = (ytd_gm - py_gm) * 100.0
    rows.append(
        _tr(
            [
                _td("Gross Margin %"),
                _td(pct(cur.get("gm_pct")), True),
                _td(pct(py_gm), True),
                _td(pct(ytd_gm), True),
                _td(f"{gm_delta_pp:+.1f}pp", True, "neg" if gm_delta_pp < 0 else ""),
            ]
        )
    )
    add_row(
        "Operating OPEX (SG&amp;A)",
        fmt_k(cur.get("total_opex")),
        opx25,
        opx26,
        fmt=fmt_m,
        delta_cls="neg" if opx26 > opx25 else "",
    )
    add_row(
        "EBITDA",
        fmt_k(cur.get("ebitda")),
        eb25,
        eb26,
        fmt=fmt_k,
        bold=True,
        delta_cls="neg" if eb26 < eb25 else "",
    )
    add_row(
        "Net Operating Income",
        fmt_k(cur.get("net_operating_income")),
        noi25,
        noi26,
        fmt=fmt_k,
        delta_cls="neg" if noi26 < noi25 else "",
    )
    table = _table(
        _thead(
            [
                ("Indicator", False),
                (latest, True),
                (f"YTD {prior_year}", True),
                (f"YTD {year}", True),
                ("YoY Δ", True),
            ]
        ),
        rows,
    )
    left = _table_card(
        "Performance Scorecard — Latest Month &amp; YTD YoY",
        table,
        style="flex:1;--th-size:16px;--td-size:17.5px",
        heading_size=20.0,
    )
    right = (
        '<div class="col-stack">'
        f"{_analysis_card(exec_highlights(data), esc(f'{latest} Executive Highlights (Internal FA View)'), style='flex:0 0 auto', slot_id='s03.highlights')}"
        f"{_chart_card(esc(f'Gross Profit — {prior_year} vs {year} (monthly)'), gross_profit_yoy_svg(data), extra_cls='', style='flex:1', heading_size=17.5)}"
        "</div>"
    )
    body = f'<div class="two-col left-wide">{left}{right}</div>'
    return _slide(
        3,
        "Executive Summary",
        "Performance scorecard and prior-year comparison",
        ctx["logo_uri"],
        body,
    )


def _slide_quarterly(ctx: dict) -> str:
    data = ctx["data"]
    ytd = ctx["ytd"]
    latest_short = ctx["latest_short"]
    year = ctx["year"]
    prior_year = ctx["prior_year"]
    rev25 = float(ytd.get("revenue_ytd25") or 0.0)
    rev26 = float(ytd.get("revenue_ytd26") or 0.0)
    rev_yoy = pct_change(rev26, rev25)
    eb25 = float(ctx.get("ytd_ebitda_prior") or 0.0)
    eb26 = float(ctx["ytd_ebitda"])
    py_month = prior_year_map(data).get(latest_short, {})
    py_rev = float(py_month.get("revenue") or 0.0)
    cur_rev = float(ctx["cur"].get("revenue") or 0.0)
    month_yoy = pct_change(cur_rev, py_rev)
    rev_yoy_txt = f" ({rev_yoy * 100:+.1f}% YoY)" if rev_yoy is not None else ""
    month_yoy_txt = f" ({month_yoy * 100:+.1f}% YoY)" if month_yoy is not None else ""
    kpi = _kpi_strip(
        [
            (
                f"YTD Revenue (Jan–{latest_short})",
                f"{fmt_m(rev26)}{rev_yoy_txt}",
            ),
            ("YTD EBITDA", f"{fmt_k(eb26)} vs {fmt_k(eb25)} {prior_year}"),
            (
                f"{latest_short} Revenue",
                f"{fmt_k(cur_rev)} vs {fmt_k(py_rev)}{month_yoy_txt}",
            ),
        ]
    )
    chart = _chart_card(
        esc(f"Cumulative YTD EBITDA — {prior_year} vs {year}"),
        quarterly_cumulative_yoy_svg(data),
        heading_size=18.66,
    )
    kpi_note = (
        f'<div class="master-footnote">Cumulative YTD through {latest_short} for both years (like-for-like); '
        f"{prior_year} and {year} both cover Jan–{latest_short}. "
        "Q4 is shown only as QTD when the quarter is incomplete.</div>"
    )
    body = f"{kpi}{kpi_note}{chart}{_takeaway(quarterly_bullets(data))}"
    return _slide(
        4,
        "Quarterly Run-Rate",
        f"Cumulative YTD EBITDA | {prior_year} vs {year}",
        ctx["logo_uri"],
        body,
    )


def _slide_monthly(ctx: dict) -> str:
    data, ytd, cur, pri = ctx["data"], ctx["ytd"], ctx["cur"], ctx["pri"]
    mom = pct_change(cur.get("revenue"), pri.get("revenue")) or 0.0
    yoy = ytd.get("revenue_chg_pct")
    if yoy is None:
        yoy = pct_change(ytd.get("revenue_ytd26"), ytd.get("revenue_ytd25")) or 0.0
    kpi = _kpi_strip(
        [
            (
                "YTD Sales",
                f"{fmt_m(ytd.get('revenue_ytd26'))} ({float(yoy) * 100:+.1f}% YoY)",
            ),
            (
                ctx["latest_month"],
                f"{fmt_m(cur.get('revenue'))} ({mom * 100:+.1f}% MoM)",
            ),
            (ctx["prior_month"], fmt_m(pri.get("revenue"))),
        ]
    )
    trend = data.get("monthly_trend") or []
    first = short_month(trend[0].get("month")) if trend else ""
    last = short_month(trend[-1].get("month")) if trend else ""
    heading = esc(f"Monthly Revenue Trajectory ({first} – {last} {ctx['year']})")
    body = f"{kpi}{_chart_card(heading, monthly_sales_svg(data))}{_takeaway(monthly_sales_bullets(data))}"
    return _slide(
        5,
        "Monthly Revenue Trajectory",
        "YTD context and prior-year comparison",
        ctx["logo_uri"],
        body,
    )


def _top5_rows(data: dict, kind: str) -> tuple[list[dict], list[dict]]:
    """Return Top 5 rows for prior/current November by eligible sales.

    Prefers the explicit ``sales_top5_nov`` block extracted from DOAU_Viz;
    falls back to deriving the ranking from ``sales_mix_yoy`` rows.
    """
    top = data.get("sales_top5_nov") or {}
    keys = (
        ("skus_2025", "skus_2026")
        if kind == "items"
        else ("customers_2025", "customers_2026")
    )
    if top.get("available") and top.get(keys[0]) and top.get(keys[1]):
        return top[keys[0]], top[keys[1]]
    mix = data.get("sales_mix_yoy") or {}
    mix_rows = [r for r in (mix.get(kind) or []) if r.get("name")]

    def _pick(year: str) -> list[dict]:
        sales_key = f"sales_{year}"
        share_key = f"share_{year}"
        gm_key = f"gm_pct_{year}"
        picked = sorted(
            [r for r in mix_rows if float(r.get(sales_key) or 0.0) > 0],
            key=lambda r: (
                -float(r.get(sales_key) or 0.0),
                str(r.get("name", "")).casefold(),
            ),
        )[:5]
        return [
            {
                "rank": idx,
                "name": r.get("name", ""),
                "code": r.get("code", ""),
                "sales": float(r.get(sales_key) or 0.0),
                "share": float(r.get(share_key) or 0.0),
                "gm_pct": float(r.get(gm_key) or 0.0),
            }
            for idx, r in enumerate(picked, start=1)
        ]

    return _pick("2025"), _pick("2026")


def _top5_table_html(rows: list[dict], is_sku: bool) -> str:
    label = "Product / SKU" if is_sku else "Customer"
    body = []
    for idx, row in enumerate(rows[:5], start=1):
        sales = float(row.get("sales") or 0.0)
        gm = float(row.get("gm_pct") or 0.0)
        body.append(
            _tr(
                [
                    _td(str(idx), True),
                    _td(esc(row.get("name"))),
                    _td(_mix_money(sales), True),
                    _td(_mix_share(row.get("share"), sales), True),
                    _td(
                        pct(gm) if sales > 0 else "—",
                        True,
                        "neg" if gm < 0 and sales > 0 else "",
                    ),
                ]
            )
        )
    table = _table(
        _thead(
            [
                ("#", True),
                (label, False),
                ("Sales", True),
                ("Share %", True),
                ("GM %", True),
            ]
        ),
        body,
    )
    return table


def _mix_footnote_suffix(data: dict, ctx: dict) -> str:
    mix_source = (data.get("sales_mix_yoy") or {}).get("source") or {}
    cov25 = (data.get("sales_mix_yoy") or {}).get("coverage_2025")
    cov26 = (data.get("sales_mix_yoy") or {}).get("coverage_2026")
    cov_txt = (
        f" Coverage vs FS revenue: {cov25 * 100:.1f}% ({ctx['prior_year']}) / {cov26 * 100:.1f}% ({ctx['year']})."
        if cov25 is not None and cov26 is not None
        else ""
    )
    src_file = mix_source.get("file") or "DOAU (6).xlsx"
    src_sheet = mix_source.get("sheet") or str(ctx["prior_year"])
    return src_file, src_sheet, cov_txt


def _slide_sku(ctx: dict) -> str:
    data = ctx["data"]
    items, total = top_items(data)
    total_revenue = float(ctx["cur"].get("revenue") or 0.0)
    mix_items = [
        r
        for r in ((data.get("sales_mix_yoy") or {}).get("items") or [])
        if r.get("name")
    ]
    if mix_items:
        skus_25, skus_26 = _top5_rows(data, "items")
        left = (
            '<div class="col-stack">'
            + _table_card(
                f"Top 5 SKUs — {ctx['latest_short']} {ctx['prior_year']} (Third-Party Eligible)",
                _top5_table_html(skus_25, True),
                style="flex:1;--th-size:13px;--td-size:13.5px",
                heading_size=16,
            )
            + _table_card(
                f"Top 5 SKUs — {ctx['latest_month']} (Third-Party Eligible)",
                _top5_table_html(skus_26, True),
                style="flex:1;--th-size:13px;--td-size:13.5px",
                heading_size=16,
            )
            + "</div>"
        )
        movers = [
            {
                "label": r.get("name", ""),
                "value": float(r.get("delta_share_pp") or 0.0),
                "display": _mix_delta_pp(r.get("delta_share_pp")),
                "color": "#2B5B84"
                if float(r.get("delta_share_pp") or 0.0) >= -0.05
                else "#B91C1C",
            }
            for r in mix_items
        ]
        right = (
            '<div class="col-stack">'
            f"{_chart_card(esc('SKU Mix Shift — Δ share (pp)'), mix_shift_svg(movers, 'SKU mix shift'), extra_cls='', style='flex:1', heading_size=17.5)}"
            f"{_analysis_card(sku_bullets(data), 'Internal FA Analysis', style='flex:0 0 auto;--bullet-size:16.2px', heading_size=17.5)}"
            "</div>"
        )
        src_file, src_sheet, cov_txt = _mix_footnote_suffix(data, ctx)
        sku_note = (
            f"Tables = Top 5 SKUs (third-party eligible sales, {ctx['latest_short']} {ctx['prior_year']} vs {ctx['latest_month']}); "
            f"Chart = mix shift (Δ share pp, {ctx['latest_short']} {ctx['prior_year']} vs {ctx['latest_month']}). "
            f"Share = % of eligible sales; intercompany and cost = 0 rows excluded; "
            f"source: {src_file} sheet {src_sheet} ({ctx['latest_short']} {ctx['prior_year']}) + {ctx['latest_month']} Sales by cust."
            f"{cov_txt}"
        )
        body = (
            f'<div class="two-col">{left}{right}</div>'
            f'<div class="master-footnote">{esc(sku_note)}</div>'
        )
        return _slide(
            6,
            "Sales by SKU",
            f"Third-party only | Top 5 {ctx['latest_short']} {ctx['prior_year']} vs {ctx['latest_month']} | mix shift",
            ctx["logo_uri"],
            body,
        )
    rows = []
    for item in items:
        gm = float(item.get("gm_pct") or 0.0)
        rows.append(
            _tr(
                [
                    _td(esc(item.get("name"))),
                    _td(fmt_k(item.get("sales")), True),
                    _td(
                        pct(
                            float(item.get("sales") or 0.0) / total_revenue
                            if total_revenue
                            else 0.0
                        ),
                        True,
                    ),
                    _td(pct(gm), True, "neg" if gm < 0 else ""),
                ]
            )
        )
    table = _table(
        _thead(
            [
                ("Product / SKU", False),
                (f"{ctx['latest_month']} Sales", True),
                ("Share %", True),
                ("GM %", True),
            ]
        ),
        rows,
    )
    left = _table_card(
        f"Top 8 SKUs — Third-Party Sales ({ctx['latest_month']})",
        table,
        heading_size=19.55,
    )
    chart_items = [
        {
            "label": item.get("name", ""),
            "value": float(item.get("sales") or 0.0),
            "display": f"{fmt_k(item.get('sales'))} ({(float(item.get('sales') or 0.0) / total_revenue * 100 if total_revenue else 0):.1f}%)",
        }
        for item in items
    ]
    right = (
        '<div class="col-stack">'
        f"{_chart_card(esc(f'Top 8 SKUs: Third-Party Revenue & Share'), hbar_svg(chart_items, 'Top SKU revenue'), extra_cls='', style='flex:1')}"
        f"{_analysis_card(sku_bullets(data), 'Internal FA Analysis', style='flex:0 0 auto', heading_size=19.55)}"
        "</div>"
    )
    dq_sales = (data.get("data_quality") or {}).get("sales_by_cust") or {}
    intercompany = float(dq_sales.get("intercompany_sales") or 0.0)
    other_adj = total_revenue - total - intercompany
    other_txt = (
        f"(${abs(other_adj) / 1000:,.1f}K)"
        if other_adj < 0
        else f"${other_adj / 1000:,.1f}K"
    )
    sku_note = (
        f"Third-party eligible sales {fmt_m(total)} + Intercompany sales (excluded) {fmt_k(intercompany)} "
        f"+ Other revenue &amp; adjustments {other_txt} = Total Revenue {fmt_m(total_revenue)}. "
        f"Charts show third-party sales only; share % is on Total Revenue; {ctx['latest_month']} eligible rows (cost != 0). "
        f"Prior-year {ctx['latest_short']} {ctx['prior_year']} sales detail not supplied — YoY mix comparison pending."
    )
    body = (
        f'<div class="two-col left-wide">{left}{right}</div>'
        f'<div class="master-footnote">{sku_note}</div>'
    )
    return _slide(
        6,
        "Sales by SKU",
        f"Third-party only | {ctx['latest_month']} eligible rows (cost != 0); internal companies excluded",
        ctx["logo_uri"],
        body,
    )


def _slide_customer(ctx: dict) -> str:
    data = ctx["data"]
    items, total = top_customers(data)
    total_revenue = float(ctx["cur"].get("revenue") or 0.0)
    mix_rows = [
        r
        for r in ((data.get("sales_mix_yoy") or {}).get("customers") or [])
        if r.get("name")
    ]
    if mix_rows:
        cust_25, cust_26 = _top5_rows(data, "customers")
        left = (
            '<div class="col-stack">'
            + _table_card(
                f"Top 5 Customers — {ctx['latest_short']} {ctx['prior_year']} (Third-Party Eligible)",
                _top5_table_html(cust_25, False),
                style="flex:1;--th-size:13px;--td-size:13.5px",
                heading_size=16,
            )
            + _table_card(
                f"Top 5 Customers — {ctx['latest_month']} (Third-Party Eligible)",
                _top5_table_html(cust_26, False),
                style="flex:1;--th-size:13px;--td-size:13.5px",
                heading_size=16,
            )
            + "</div>"
        )
        movers = [
            {
                "label": r.get("name", ""),
                "value": float(r.get("delta_share_pp") or 0.0),
                "display": _mix_delta_pp(r.get("delta_share_pp")),
                "color": "#2B5B84"
                if float(r.get("delta_share_pp") or 0.0) >= -0.05
                else "#B91C1C",
            }
            for r in mix_rows
        ]
        right = (
            '<div class="col-stack">'
            f"{_chart_card(esc('Customer Mix Shift — Δ share (pp)'), mix_shift_svg(movers, 'Customer mix shift'), extra_cls='', style='flex:1', heading_size=17.5)}"
            f"{_analysis_card(customer_bullets(data), 'Internal FA Analysis', style='flex:0 0 auto', heading_size=17.5)}"
            "</div>"
        )
        src_file, src_sheet, cov_txt = _mix_footnote_suffix(data, ctx)
        cust_note = (
            f"Tables = Top 5 Customers (third-party eligible sales, {ctx['latest_short']} {ctx['prior_year']} vs {ctx['latest_month']}); "
            f"Chart = mix shift (Δ share pp, {ctx['latest_short']} {ctx['prior_year']} vs {ctx['latest_month']}). "
            f"Share = % of eligible sales; intercompany and cost = 0 rows excluded; "
            f"source: {src_file} sheet {src_sheet} ({ctx['latest_short']} {ctx['prior_year']}) + {ctx['latest_month']} Sales by cust."
            f"{cov_txt}"
        )
        body = (
            f'<div class="two-col">{left}{right}</div>'
            f'<div class="master-footnote">{esc(cust_note)}</div>'
        )
        return _slide(
            7,
            "Sales by Customer",
            f"Third-party only | Top 5 {ctx['latest_short']} {ctx['prior_year']} vs {ctx['latest_month']} | mix shift",
            ctx["logo_uri"],
            body,
        )
    rows = []
    for item in items:
        gm = float(item.get("gm_pct") or 0.0)
        rows.append(
            _tr(
                [
                    _td(esc(item.get("name"))),
                    _td(fmt_k(item.get("sales")), True),
                    _td(
                        pct(
                            float(item.get("sales") or 0.0) / total_revenue
                            if total_revenue
                            else 0.0
                        ),
                        True,
                    ),
                    _td(pct(gm), True, "neg" if gm < 0 else ""),
                ]
            )
        )
    table = _table(
        _thead(
            [
                ("Customer", False),
                (f"{ctx['latest_month']} Sales", True),
                ("Share %", True),
                ("GM %", True),
            ]
        ),
        rows,
    )
    left = _table_card(
        f"Top 8 Third-Party Customers ({ctx['latest_month']})",
        table,
        heading_size=19.55,
    )
    chart_items = [
        {
            "label": item.get("name", ""),
            "value": float(item.get("sales") or 0.0),
            "display": f"{fmt_k(item.get('sales'))} ({(float(item.get('sales') or 0.0) / total_revenue * 100 if total_revenue else 0):.1f}%)",
            "color": "#B91C1C" if float(item.get("gm_pct") or 0.0) < 0 else "#2B5B84",
        }
        for item in items
    ]
    right = (
        '<div class="col-stack">'
        f"{_chart_card(esc('Top 8 Third-Party Customers: Revenue & Share'), hbar_svg(chart_items, 'Top customer revenue'), extra_cls='', style='flex:1')}"
        f"{_analysis_card(customer_bullets(data), 'Internal FA Analysis', style='flex:0 0 auto', heading_size=17.77)}"
        "</div>"
    )
    dq_sales = (data.get("data_quality") or {}).get("sales_by_cust") or {}
    intercompany = float(dq_sales.get("intercompany_sales") or 0.0)
    other_adj = total_revenue - total - intercompany
    other_txt = (
        f"(${abs(other_adj) / 1000:,.1f}K)"
        if other_adj < 0
        else f"${other_adj / 1000:,.1f}K"
    )
    cust_note = (
        f"Third-party eligible sales {fmt_m(total)} + Intercompany sales (excluded) {fmt_k(intercompany)} "
        f"+ Other revenue &amp; adjustments {other_txt} = Total Revenue {fmt_m(total_revenue)}. "
        f"Charts show third-party sales only; share % is on Total Revenue; {ctx['latest_month']} eligible rows (cost != 0). "
        f"Prior-year {ctx['latest_short']} {ctx['prior_year']} customer detail not supplied — YoY mix comparison pending."
    )
    body = (
        f'<div class="two-col left-wide">{left}{right}</div>'
        f'<div class="master-footnote">{cust_note}</div>'
    )
    return _slide(
        7,
        "Sales by Customer",
        f"Third-party only | {ctx['latest_month']} eligible rows (cost != 0); internal companies excluded",
        ctx["logo_uri"],
        body,
    )


def _slide_pl(ctx: dict) -> str:
    data, cur = ctx["data"], ctx["cur"]
    trend = data.get("monthly_trend") or []
    prior_map = prior_year_map(data)
    py = prior_map.get(short_month(cur.get("month")), {})
    py_ytd = prior_year_ytd_records(data)
    latest_short, prior_year = ctx["latest_short"], ctx["prior_year"]
    lines = [
        ("Revenue", "revenue"),
        ("COGS", "cogs"),
        ("Gross Profit", "gross_profit"),
        ("Admin Exp (SG&amp;A)", "admin_exp"),
        ("Sales Exp (S&amp;M)", "sales_exp"),
        ("Total SG&amp;A (OPEX)", "total_opex"),
        ("Operating Income", "net_operating_income"),
        ("EBITDA", "ebitda"),
    ]
    bold = {"Gross Profit", "Total SG&amp;A (OPEX)", "EBITDA"}
    rows = []
    for label, key in lines:
        v_py = float(py.get(key) or 0.0)
        v_cur = float(cur.get(key) or 0.0)
        v_py_ytd = sum(float(m.get(key) or 0.0) for m in py_ytd)
        v_cur_ytd = sum(float(m.get(key) or 0.0) for m in trend)
        d_py = v_cur - v_py
        d_ytd = v_cur_ytd - v_py_ytd
        rows.append(
            _tr(
                [
                    _td(label),
                    _td(fmt_k(v_py), True),
                    _td(fmt_k(v_cur), True),
                    _td(fmt_delta(d_py), True, "neg" if d_py < 0 else ""),
                    _td(fmt_k(v_py_ytd), True),
                    _td(fmt_k(v_cur_ytd), True),
                    _td(fmt_delta(d_ytd), True, "neg" if d_ytd < 0 else ""),
                ],
                cls="row-bold" if label in bold else "",
            )
        )
    table = _table(
        _thead(
            [
                ("P&amp;L Line Item", False),
                (f"{latest_short} {prior_year}", True),
                (f"{latest_short} {ctx['year']}", True),
                ("YoY Δ", True),
                (f"YTD {prior_year}", True),
                (f"YTD {ctx['year']}", True),
                ("YoY Δ", True),
            ]
        ),
        rows,
    )
    left = _table_card(
        esc(f"P&L Comparison — {latest_short} and YTD ({prior_year} vs {ctx['year']})"),
        table,
        style="--th-size:12.5px;--td-size:13.5px",
        heading_size=17.5,
    )
    chart_heading = f"P&L YoY — {latest_short} and YTD ({prior_year} vs {ctx['year']})"
    right = (
        '<div class="col-stack">'
        f"{_chart_card(esc(chart_heading), pl_yoy_svg(data), extra_cls='', style='flex:1', heading_size=17.5)}"
        f"{_analysis_card(pl_bullets(data), 'Internal FA Analysis', style='flex:0 0 auto', heading_size=16.5)}"
        "</div>"
    )
    body = f'<div class="two-col left-wide">{left}{right}</div>'
    return _slide(
        8,
        "Monthly &amp; YTD P&amp;L",
        f"Nov/YTD comparison vs prior year ({prior_year} vs {ctx['year']})",
        ctx["logo_uri"],
        body,
    )


def _same_month(series: list[dict], target_short: str) -> dict:
    for item in series:
        if short_month(item.get("month")).lower() == target_short.lower():
            return item
    return series[-1] if series else {}


def _mix_money(value: object) -> str:
    return "—" if abs(float(value or 0.0)) < 0.5 else fmt_k(value)


def _mix_share(share: object, sales: object) -> str:
    return "—" if float(sales or 0.0) <= 0.0 else pct(share)


def _mix_delta_pp(value: object) -> str:
    num = float(value or 0.0)
    return "0.0pp" if abs(num) < 0.05 else f"{num:+.1f}pp"


def _slide_opex(ctx: dict) -> str:
    data = ctx["data"]
    opex_deep = data.get("opex_deep_dive") or {}
    latest_short = short_month(ctx["latest_month"])
    o25 = _same_month(opex_deep.get("series_2025") or [], latest_short)
    o26 = _same_month(opex_deep.get("series_2026") or [], latest_short)
    total_opex = float(ctx["cur"].get("total_opex") or 0.0) or 1.0
    opex_rows = []
    for label, key in [
        ("Admin", "admin_exp"),
        ("Sales", "sales_exp"),
        ("Total", "total_opex"),
    ]:
        v25, v26 = float(o25.get(key) or 0.0), float(o26.get(key) or 0.0)
        yoy = ((v26 - v25) / v25 * 100.0) if v25 else 0.0
        opex_rows.append(
            _tr(
                [
                    _td(label),
                    _td(fmt_k(v25), True),
                    _td(fmt_k(v26), True),
                    _td(fmt_delta(v26 - v25), True, "neg" if v26 < v25 else ""),
                    _td(f"{yoy:+.1f}%", True, "neg" if yoy < 0 else ""),
                ],
                cls="total-row" if label == "Total" else "",
            )
        )
    table_opex = _table(
        _thead(
            [
                ("Expense", False),
                (
                    esc(str(o25.get("month") or f"{latest_short} {ctx['prior_year']}")),
                    True,
                ),
                (esc(str(o26.get("month") or ctx["latest_month"])), True),
                ("Δ $", True),
                ("YoY %", True),
            ]
        ),
        opex_rows,
    )

    def _dcurrent(d: dict) -> float:
        return float(d.get("current", d.get("nov", 0.0)) or 0.0)

    def _dprior(d: dict) -> float:
        return float(d.get("prior_year", d.get("oct", 0.0)) or 0.0)

    drivers = sorted(opex_deep.get("top_drivers") or [], key=_dcurrent, reverse=True)[
        :6
    ]
    driver_rows = []
    for d in drivers:
        prior_v, cur_v = _dprior(d), _dcurrent(d)
        yoy = ((cur_v - prior_v) / prior_v * 100.0) if prior_v else 0.0
        yoy_txt = f"{yoy:+.1f}%" if prior_v else "n/a"
        driver_rows.append(
            _tr(
                [
                    _td(esc(d.get("name"))),
                    _td(fmt_k(prior_v), True),
                    _td(fmt_k(cur_v), True),
                    _td(yoy_txt, True, "neg" if prior_v and yoy > 0 else ""),
                    _td(f"{cur_v / total_opex * 100:.1f}%", True),
                ]
            )
        )
    table_drivers = _table(
        _thead(
            [
                ("Expense Line", False),
                (f"{latest_short} {ctx['prior_year']}", True),
                (f"{latest_short} {ctx['year']}", True),
                ("YoY %", True),
                ("% of OPEX", True),
            ]
        ),
        driver_rows,
    )
    left = (
        '<div class="col-stack">'
        f"{_table_card(esc(f'OPEX: {latest_short} {ctx["prior_year"]} vs {latest_short} {ctx["year"]}'), table_opex, style='flex:0.85;--th-size:11.5px;--td-size:12.8px', heading_size=16.0)}"
        f"{_table_card(esc(f'Top OPEX Cost Drivers — {latest_short} {ctx["prior_year"]} vs {latest_short} {ctx["year"]}'), table_drivers, style='flex:1.65;--th-size:11.5px;--td-size:12.8px', heading_size=16.0)}"
        "</div>"
    )
    opex_note = esc(
        f"Monthly total OPEX (Jan–{ctx['latest_short']} both years); USD ($K)."
    )
    right = (
        '<div class="col-stack">'
        f"{_chart_card(esc(f'Total OPEX — {ctx["prior_year"]} vs {ctx["year"]} (monthly)'), opex_yoy_svg(data), extra_cls='grow', footnote=opex_note, heading_size=17.5)}"
        f"{_takeaway_block(opex_bullets(data))}"
        "</div>"
    )
    body = f'<div class="two-col left-narrow">{left}{right}</div>'
    return _slide(
        9,
        "OPEX Deep-Dive",
        f"{latest_short} {ctx['prior_year']} vs {latest_short} {ctx['year']} drivers and monthly OPEX",
        ctx["logo_uri"],
        body,
    )


def _slide_cogs(ctx: dict) -> str:
    data, ytd = ctx["data"], ctx["ytd"]
    dl25 = float(ytd.get("direct_labor_ytd25") or 0.0)
    dl26 = float(ytd.get("direct_labor_ytd26") or 0.0)
    oh25 = float(ytd.get("factory_oh_ytd25") or 0.0)
    oh26 = float(ytd.get("factory_oh_ytd26") or 0.0)
    total25, total26 = dl25 + oh25, dl26 + oh26
    cogs_rows = []
    for label, v25, v26, is_total in [
        ("Direct Labor", dl25, dl26, False),
        ("Factory OH", oh25, oh26, False),
        ("Total DL + OH", total25, total26, True),
    ]:
        delta = v26 - v25
        delta_pct = f"{delta / v25 * 100:+.1f}%" if v25 else "?"
        cogs_rows.append(
            _tr(
                [
                    _td(label),
                    _td(fmt_m(v25), True),
                    _td(fmt_m(v26), True),
                    _td(fmt_delta(delta), True, "neg" if delta < 0 else ""),
                    _td(delta_pct, True, "neg" if delta < 0 else ""),
                ],
                cls="total-row" if is_total else "",
            )
        )
    table_cogs = _table(
        _thead(
            [
                ("COGS line", False),
                (f"YTD {ctx['prior_year']}", True),
                (f"YTD {ctx['year']}", True),
                ("Δ $", True),
                ("Δ %", True),
            ]
        ),
        cogs_rows,
    )
    top = (
        '<div class="cogs-top">'
        f"{_table_card(esc(f'COGS Structure - DL + OH (YTD {ctx["prior_year"]} vs {ctx["year"]})'), table_cogs, style='--th-size:11.8px;--td-size:13.4px', heading_size=17.2)}"
        f"{_analysis_card(cogs_structure_bullets(data), 'COGS Analysis (YTD + monthly trend)', style='--bullet-size:13.0px', compact=True, heading_size=17.2)}"
        "</div>"
    )
    chart = _chart_card(
        esc(f"COGS Direct Labor + Factory OH — {ctx['prior_year']} vs {ctx['year']}"),
        cogs_yoy_svg(data),
        extra_cls="grow",
        heading_size=17.2,
        footnote=esc(
            f"Monthly Direct Labor + Factory OH (Jan–{ctx['latest_short']} both years); USD ($K)."
        ),
    )
    body = f"{top}{chart}"
    return _slide(
        10,
        "COGS Structure",
        f"YTD and monthly {ctx['prior_year']} vs {ctx['year']} for Direct Labor & Factory OH",
        ctx["logo_uri"],
        body,
    )


def _slide_inventory(ctx: dict) -> str:
    data = ctx["data"]
    items, total = inventory_items(data)
    rows = [
        _tr(
            [
                _td(esc(label)),
                _td(fmt_k(value), True),
                _td(pct(value / total if total else 0.0), True),
            ]
        )
        for label, value in items
    ]
    rows.append(
        _tr(
            [_td("Total"), _td(fmt_m(total), True), _td("100.0%", True)],
            cls="total-row",
        )
    )
    table = _table(
        _thead([("Category", False), ("Value", True), ("Share %", True)]), rows
    )
    left = _table_card("Inventory Breakdown", table, heading_size=21.32)
    chart_items = [
        {
            "label": label,
            "value": value,
            "display": f"{fmt_k(value)} ({value / total * 100:.1f}%)"
            if total
            else fmt_k(value),
            "color": "#1E3A5F" if idx == 0 else "#2B5B84",
        }
        for idx, (label, value) in enumerate(items)
    ]
    right = (
        '<div class="col-stack">'
        f"{_chart_card('Inventory Mix by Category', hbar_svg(chart_items, 'Inventory mix by category'), extra_cls='', style='flex:1', heading_size=21.32)}"
        f"{_analysis_card(inventory_bullets(data), 'Optimization Priorities (Internal FA View)', style='flex:0 0 auto', heading_size=20.44)}"
        "</div>"
    )
    body = f'<div class="two-col left-wide">{left}{right}</div>'
    return _slide(
        11,
        "Inventory Valuation",
        "Expiry / SKU aging data gap flagged",
        ctx["logo_uri"],
        body,
    )


def _slide_aging(ctx: dict, kind: str, slide_num: int) -> str:
    data = ctx["data"]
    top_rows, other, buckets = aging_rows(data, kind)
    total = float(buckets.get("total") or 0.0)
    entity_col = "Customer" if kind == "ar" else "Vendor"
    chart_heading = (
        f"AR Aging (excl. Intercompany) — Days Past Due; Total {fmt_m(total)}"
        if kind == "ar"
        else f"AP Aging (excl. Intercompany) — Days Past Due; Net {fmt_m(total)}"
    )
    left = _chart_card(
        chart_heading,
        aging_svg(data, kind),
        heading_size=17.77 if kind == "ap" else None,
    )
    rows = []
    for row in top_rows:
        rows.append(
            _tr(
                [
                    _td(esc(row.get("name"))),
                    *[
                        _td(
                            fmt_k(row.get(key)),
                            True,
                            "neg" if float(row.get(key) or 0.0) < 0 else "",
                        )
                        for key in (
                            "current",
                            "d1_30",
                            "d31_60",
                            "d61_90",
                            "over90",
                            "total",
                        )
                    ],
                ]
            )
        )
    rows.append(
        _tr(
            [
                _td("Other"),
                *[_td("-", True) for _ in range(5)],
                _td(fmt_k(other), True, "neg" if other < 0 else ""),
            ]
        )
    )
    rows.append(
        _tr(
            [
                _td("Total"),
                *[
                    _td(fmt_k(buckets.get(key)), True)
                    for key in (
                        "current",
                        "d1_30",
                        "d31_60",
                        "d61_90",
                        "over90",
                        "total",
                    )
                ],
            ],
            cls="total-row",
        )
    )
    table = _table(
        _thead(
            [
                (entity_col, False),
                ("Current", True),
                ("1–30 DPD", True),
                ("31–60", True),
                ("61–90", True),
                (">90", True),
                ("Total", True),
            ]
        ),
        rows,
    )
    heading = (
        "AR Internal FA Commentary &amp; Top 5 Overdue"
        if kind == "ar"
        else "AP Internal FA Commentary &amp; Top 5 Vendors"
    )
    analysis_style = "flex:1;--heading-size:18.66px" if kind == "ap" else "flex:1"
    right = (
        f'<div class="exco-card analysis" style="{analysis_style}"><div class="card-heading">{heading}</div>'
        f'<ul class="exco-bullets compact">{_render_bullet_items(aging_bullets(data, kind))}</ul>'
        f"{table}</div>"
    )
    footnote = (
        "Current = not yet due; 1–30, 31–60, 61–90 and >90 = days past due (DPD). Ex-intercompany only."
        if kind == "ar"
        else "Days past due (DPD); negatives in >90 are supplier credits/advances, not overdue payables. Ex-intercompany only."
    )
    body = (
        f'<div class="two-col">{left}{right}</div>'
        f'<div class="master-footnote">{esc(footnote)}</div>'
    )
    return _slide(
        slide_num,
        "AR Aging" if kind == "ar" else "AP Aging",
        "Ex-intercompany | DPD buckets; top 5 accounts"
        if kind == "ar"
        else "Ex-intercompany | DPD buckets; negatives are supplier credits/advances",
        ctx["logo_uri"],
        body,
    )


def _slide_cashflow_snapshot(ctx: dict) -> str:
    data = ctx["data"]
    top_n = 6
    view = cashflow_driver_view(data, top_n=top_n)
    rows: list[str] = []
    for item in view["top"] + [
        {
            "label": "Other CFO items",
            "nov": view["other_nov"],
            "oct": view["other_oct"],
            "variance": view["other_variance"],
        }
    ]:
        rows.append(
            _tr(
                [
                    _td(esc(item["label"])),
                    _td(fmt_k(item["nov"]), True, "neg" if item["nov"] < 0 else ""),
                    _td(fmt_k(item["oct"]), True, "neg" if item["oct"] < 0 else ""),
                    _td(
                        fmt_k(item["variance"]),
                        True,
                        "neg" if item["variance"] < 0 else "",
                    ),
                ]
            )
        )
    rows.append(
        _tr(
            [
                _td("Total Net CFO"),
                _td(
                    fmt_k(view["total_nov"]),
                    True,
                    "neg" if view["total_nov"] < 0 else "",
                ),
                _td(
                    fmt_k(view["total_oct"]),
                    True,
                    "neg" if view["total_oct"] < 0 else "",
                ),
                _td(
                    fmt_k(view["total_variance"]),
                    True,
                    "neg" if view["total_variance"] < 0 else "",
                ),
            ],
            cls="total-row",
        )
    )
    table = _table(
        _thead(
            [
                ("CFO Driver", False),
                (f"YTD {ctx['latest_month']}", True),
                (f"YTD {ctx['prior_month']}", True),
                ("Variance", True),
            ]
        ),
        rows,
    )
    left = _table_card(
        f"CFO Drivers - Top {top_n} (YTD {ctx['latest_month']} vs YTD {ctx['prior_month']})",
        table,
        style="flex:1;--th-size:13px;--td-size:14px",
        heading_size=17.4,
    )
    steps = cashflow_waterfall_steps(data, top_n=top_n)
    waterfall = waterfall_svg(
        steps,
        f"Cash Flow Bridge (YTD Jan-{ctx['latest_short']} {ctx['year']})",
        width=760,
        height=390,
    )
    right = _chart_card(
        esc(f"Cash Flow Bridge (YTD Jan-{ctx['latest_short']} {ctx['year']})"),
        waterfall,
        extra_cls="",
        style="flex:1;--heading-size:17.4px",
        heading_size=17.4,
        footnote="Top CFO drivers ranked by absolute YTD impact; Other CFO = remaining drivers. CFI/CFF shown as net totals.",
    )
    kpi = _kpi_strip(
        [
            ("Opening Cash", fmt_k(view["opening_cash"])),
            ("Net CFO", fmt_k(view["total_nov"])),
            ("Net CFI", fmt_k(view["net_cfi"])),
            ("Net CFF", fmt_k(view["net_cff"])),
            ("Closing Cash", fmt_k(view["closing_cash"])),
        ]
    )
    prior_short = short_month(ctx["prior_month"])
    footnote = (
        f"YTD {ctx['latest_month']} = Jan-{ctx['latest_short']} {ctx['year']}; "
        f"YTD {ctx['prior_month']} = Jan-{prior_short} {ctx['year']}; "
        f"Variance = YTD {ctx['latest_month']} minus YTD {ctx['prior_month']} ({ctx['latest_month']} movement). "
        f"Opening cash {fmt_k(view['opening_cash'])} + CFO drivers + Net CFI {fmt_k(view['net_cfi'])} "
        f"+ Net CFF {fmt_k(view['net_cff'])} = Closing cash {fmt_k(view['closing_cash'])}."
    )
    body = (
        f"{kpi}"
        f'<div class="two-col left-wide">{left}{right}</div>'
        f'<div class="master-footnote">{esc(footnote)}</div>'
    )
    return _slide(
        14,
        "Cash Flow Snapshot",
        esc(
            f"YTD cash flow detail | YTD {ctx['latest_month']} vs YTD {ctx['prior_month']} | operating, investing & financing cash flows"
        ),
        ctx["logo_uri"],
        body,
    )


def data_cf(ctx: dict) -> dict:
    return ctx["data"].get("cash_flow") or {}


def _slide_thank_you(ctx: dict) -> str:
    bg_style = (
        f'background-image: url("{ctx["factory_uri"]}");'
        if ctx.get("factory_uri")
        else ""
    )
    body = (
        '<div class="thankyou-body">'
        f"<div class=\"thankyou-bg\" style='{bg_style}'></div>"
        '<div class="thankyou-overlay"></div>'
        '<div class="thankyou-content">'
        '<div class="stat-label">DOAU · MONTHLY EXCO REPORT</div>'
        '<div class="stat-value">Thank You</div>'
        '<div class="thankyou-rule"></div>'
        '<div class="master-footnote">Questions &amp; Discussion</div>'
        f'<div class="master-footnote">{esc(ctx["latest_month"])} · Internal | Unaudited</div>'
        "</div></div>"
    )
    return _slide(
        TOTAL_SLIDES,
        "Thank You",
        "",
        ctx["logo_uri"],
        body,
    )


def generate_exco_report(data_file: str, output_html: str) -> str:
    """Generate the 15-slide 16:9 Exco HTML report from extracted_data.json."""
    with open(data_file, "r", encoding="utf-8") as handle:
        data = json.load(handle)

    repo_root = Path(__file__).resolve().parents[2]
    logo_uri = _img_b64(repo_root / "templates" / "dan-d-pak-no-bg.png")
    if not logo_uri:
        logo_uri = _img_b64(repo_root / "templates" / "images.png")
    factory_uri = _img_b64(repo_root / "templates" / "factory.jpg")

    trend = data.get("monthly_trend") or [{}]
    cur = trend[-1]
    pri = trend[-2] if len(trend) >= 2 else cur
    latest_month = str(data.get("latest_month") or cur.get("month") or "")
    prior_month = str(data.get("prior_month") or pri.get("month") or latest_month)
    year_match = re.search(r"(\d{4})", latest_month)
    year = year_match.group(1) if year_match else ""
    prior_year = str(int(year) - 1) if year else ""
    latest_short = short_month(latest_month)
    as_of_label = _month_end_label(latest_month)
    as_of_short = as_of_label.replace(f" {year}", "") if year else as_of_label
    ytd = data.get("ytd_summary") or {}
    bs = data.get("balance_sheet") or {}
    ytd_rev = float(ytd.get("revenue_ytd26") or 0.0)
    ytd_gm = float(ytd.get("gross_profit_ytd26") or 0.0) / ytd_rev if ytd_rev else 0.0
    ca = float(bs.get("total_current_assets") or 0.0)
    cl = float(bs.get("total_current_liabilities") or 0.0)

    ctx = {
        "data": data,
        "logo_uri": logo_uri,
        "factory_uri": factory_uri,
        "cur": cur,
        "pri": pri,
        "ytd": ytd,
        "bs": bs,
        "meta": data.get("report_metadata") or {},
        "latest_month": latest_month,
        "prior_month": prior_month,
        "latest_short": latest_short,
        "as_of_label": as_of_label,
        "as_of_short": as_of_short,
        "year": year,
        "prior_year": prior_year,
        "ytd_gm": ytd_gm,
        "ytd_ebitda": sum(float(m.get("ebitda") or 0.0) for m in trend),
        "ytd_ebitda_prior": (
            float(ytd.get("ebitda_ytd25"))
            if ytd.get("ebitda_ytd25") is not None
            else sum(
                float(m.get("ebitda") or 0.0)
                for m in prior_year_ytd_records(data)
                if "ebitda" in m
            )
        ),
        "nwc": ca - cl,
        "cr": (ca / cl) if cl else 0.0,
    }

    slides = [
        _slide_cover(ctx),
        _slide_toc(ctx),
        _slide_exec(ctx),
        _slide_quarterly(ctx),
        _slide_monthly(ctx),
        _slide_sku(ctx),
        _slide_customer(ctx),
        _slide_pl(ctx),
        _slide_opex(ctx),
        _slide_cogs(ctx),
        _slide_inventory(ctx),
        _slide_aging(ctx, "ar", 12),
        _slide_aging(ctx, "ap", 13),
        _slide_cashflow_snapshot(ctx),
        _slide_thank_you(ctx),
    ]
    if len(slides) != TOTAL_SLIDES:
        raise ValueError(f"Expected {TOTAL_SLIDES} Exco slides, built {len(slides)}")

    document = (
        '<!DOCTYPE html>\n<html lang="en">\n<head>\n<meta charset="UTF-8">\n'
        f"<title>DOAU Monthly Exco Report - {esc(latest_month)}</title>\n"
        f"<style>{EXCO_CSS}</style>\n</head>\n<body>\n"
        + "\n".join(slides)
        + "\n</body>\n</html>\n"
    )
    out_path = Path(output_html)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(document, encoding="utf-8")
    return str(out_path)


# ---------------------------------------------------------------------------
# Native-editable PowerPoint export (Plotly PNG charts + native text/tables)
# ---------------------------------------------------------------------------
_EXTRACT_JS = r"""
el => {
  const sr = el.getBoundingClientRect();
  const rel = e => { const r = e.getBoundingClientRect(); return {x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height}; };
  const style = e => { const s = getComputedStyle(e); return {font_size_px: parseFloat(s.fontSize), font_bold: parseInt(s.fontWeight, 10) >= 600, font_color: s.color, background_color: s.backgroundColor, border_color: s.borderColor, border_bottom_color: s.borderBottomColor, text_align: s.textAlign}; };
  const richRuns = (el, prefix = '') => {
    const runs = [];
    if (prefix) runs.push({text: prefix, bold: false});
    const walk = (node, isBold) => {
      if (node.nodeType === 3) { const t = node.textContent; if (t) runs.push({text: t, bold: isBold}); }
      else if (node.nodeType === 1) {
        const tag = node.tagName.toLowerCase();
        const b = isBold || tag === 'strong' || tag === 'b' || parseInt(getComputedStyle(node).fontWeight, 10) >= 600;
        for (const ch of node.childNodes) walk(ch, b);
      }
    };
    walk(el, false);
    return runs;
  };
  return {
    is_cover: !!el.querySelector('.cover-content'),
    is_closing: !!el.querySelector('.thankyou-body'),
    closing_bg: (() => { const e = el.querySelector('.thankyou-body'); return e ? rel(e) : null; })(),
    closing_rule: (() => { const e = el.querySelector('.thankyou-rule'); return e ? rel(e) : null; })(),
    cards: [...el.querySelectorAll('.exco-card')].map(e => ({...rel(e), ...style(e), cls: e.className})),
    headings: [...el.querySelectorAll('.card-heading')].map(e => ({...rel(e), ...style(e), text: e.innerText})),
    tables: [...el.querySelectorAll('table')].map(t => ({
      ...rel(t),
      rows: [...t.querySelectorAll('tr')].map(tr => [...tr.querySelectorAll('th,td')].map(c => c.innerText)),
      cell_styles: [...t.querySelectorAll('tr')].map(tr => [...tr.querySelectorAll('th,td')].map(style)),
      column_widths: [...t.querySelector('tr').querySelectorAll('th,td')].map(c => c.getBoundingClientRect().width),
      row_heights: [...t.querySelectorAll('tr')].map(tr => tr.getBoundingClientRect().height)
    })),
    bullets: [...el.querySelectorAll('.exco-bullets li')].map(e => {
      const txt = e.innerText.trim();
      return {...rel(e), ...style(e), text: txt.startsWith('•') ? e.innerText : '• ' + e.innerText, runs: richRuns(e, txt.startsWith('•') ? '' : '• ')};
    }),
    agenda: [...el.querySelectorAll('.agenda-group')].map(e => ({...rel(e), ...style(e), main: [...e.querySelectorAll('.agenda-main')].map(c => ({...rel(c), ...style(c), text: c.innerText})), subs: [...e.querySelectorAll('.agenda-sub')].map(c => ({...rel(c), ...style(c), text: c.innerText}))})),
    headers: [...el.querySelectorAll('.exco-header')].map(e => ({...rel(e), ...style(e)})),
    titles: [...el.querySelectorAll('.exco-header-title')].map(e => ({...rel(e), ...style(e), text: e.innerText})),
    subs: [...el.querySelectorAll('.exco-header-sub')].map(e => ({...rel(e), ...style(e), text: e.innerText})),
    nums: [...el.querySelectorAll('.exco-slide-num')].map(e => ({...rel(e), ...style(e), text: e.innerText})),
    logos: [...el.querySelectorAll('.exco-logo')].map(e => ({...rel(e)})),
    kpis: [...el.querySelectorAll('.kpi-strip')].map(e => ({...rel(e), ...style(e), runs: richRuns(e)})),
    free_texts: [...el.querySelectorAll('.stat-label,.stat-value,.takeaway-label,.master-footnote')].map(e => ({...rel(e), ...style(e), text: e.innerText, cls: e.className})),
    cover: [...el.querySelectorAll('.cover-brand,.cover-tagline,.cover-title,.cover-period')].map(e => ({...rel(e), ...style(e), text: e.innerText, cls: e.className})),
    native_charts: [...el.querySelectorAll('svg[data-chart-spec]')].map(e => ({...rel(e), view_w: e.viewBox.baseVal.width, view_h: e.viewBox.baseVal.height, spec: JSON.parse(e.getAttribute('data-chart-spec'))})),
    svgs: [...el.querySelectorAll('svg:not([data-chart-spec]):not(.exco-logo):not(.exco-logo-svg)')].map(e => ({...rel(e)}))
  };
}
"""


def _png_dimensions(path: Path) -> tuple[int, int]:
    """Read PNG pixel width/height from the IHDR header."""
    with open(path, "rb") as fh:
        header = fh.read(24)
    if len(header) < 24 or header[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError(f"Not a valid PNG file: {path}")
    width, height = struct.unpack(">II", header[16:24])
    if width <= 0 or height <= 0:
        raise ValueError(f"Invalid PNG dimensions in {path}: {width}x{height}")
    return width, height


def export_exco_pptx(
    rendered_pages_dir: str,
    output_pptx: str,
    html_path: str = "",
    slide_width_inches: float = 20,
    slide_height_inches: float = 11.25,
    use_css_typography: bool = True,
    plotly_charts_dir: str | None = None,
    chart_device_scale_factor: int = 4,
) -> str:
    """Build native-objects Exco PPTX with high-DPI Plotly charts (with X/Y axes)."""
    import tempfile

    from playwright.sync_api import sync_playwright
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    from src.report.plotly_charts import render_plotly_chart

    charts_dir = (
        Path(plotly_charts_dir)
        if plotly_charts_dir
        else (Path(output_pptx).parent / "plotly_charts")
    )
    charts_dir.mkdir(parents=True, exist_ok=True)
    # Every run is a clean chart rebuild: remove stale chart PNGs/temp files so
    # a chart removed from the deck cannot survive as an old image.
    for stale_pattern in ("slide_*_*.png", "slide_*.tmp*.png"):
        for stale in charts_dir.glob(stale_pattern):
            try:
                stale.unlink()
            except OSError:
                pass
    manifest_path = charts_dir / "chart_manifest.json"
    if manifest_path.exists():
        try:
            manifest_path.unlink()
        except OSError:
            pass
    chart_manifest: list[dict] = []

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

    def box(v: dict):
        return (
            Inches(max(0, v["x"]) * sx),
            Inches(max(0, v["y"]) * sy),
            Inches(max(1, v["w"]) * sx),
            Inches(max(1, v["h"]) * sy),
        )

    def css_color(value, fallback):
        val = (value or "").strip().lower()
        if val == "transparent":
            return RGBColor.from_string(fallback) if fallback is not None else None
        match = re.fullmatch(
            r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+)\s*)?\)", val
        )
        if match:
            r, g, b, a = match.groups()
            if a is not None and float(a) == 0.0:
                return RGBColor.from_string(fallback) if fallback is not None else None
            return RGBColor(int(r), int(g), int(b))
        if re.fullmatch(r"[0-9a-f]{6}", val):
            return RGBColor.from_string(val.upper())
        return RGBColor.from_string(fallback) if fallback is not None else None

    def alignment(value, default):
        return {
            "center": PP_ALIGN.CENTER,
            "right": PP_ALIGN.RIGHT,
            "end": PP_ALIGN.RIGHT,
            "left": PP_ALIGN.LEFT,
            "start": PP_ALIGN.LEFT,
        }.get(str(value or "").strip().lower(), default)

    def set_cell_bottom_border(cell, hex_color="CBD5E1", width_pt=0.75):
        from pptx.oxml import parse_xml
        from pptx.oxml.ns import nsdecls

        tc_pr = cell._tc.get_or_add_tcPr()
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            old = tc_pr.find(f"{{{tc_pr.nsmap['a']}}}{tag.split(':')[1]}")
            if old is not None:
                tc_pr.remove(old)
        w_emu = int(width_pt * 12700)
        for tag in ("a:lnL", "a:lnR", "a:lnT"):
            tc_pr.append(parse_xml(f"<{tag} {nsdecls('a')}><a:noFill/></{tag}>"))
        tc_pr.append(
            parse_xml(
                f'<a:lnB {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
                f'<a:solidFill><a:srgbClr val="{hex_color}"/></a:solidFill></a:lnB>'
            )
        )

    def add_text(
        slide, text, v, size=10, bold=False, color="1E293B", align=PP_ALIGN.LEFT
    ):
        x, y, w, h = box(v)
        shape = slide.shapes.add_textbox(x, y, w, h)
        tf = shape.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        css_size = v.get("font_size_px")
        pt_value = (
            css_size * sx * 72 if use_css_typography and css_size else float(size)
        )
        p.line_spacing = Pt(pt_value * 1.2)
        is_bold = bool(v.get("font_bold", bold)) if use_css_typography else bold
        run.font.name = "Aptos Bold" if is_bold else "Aptos"
        run.font.size = Pt(pt_value)
        run.font.bold = is_bold
        run.font.color.rgb = css_color(v.get("font_color"), color)
        return shape

    def add_rich_text(slide, runs, v, size=10, color="1E293B", align=PP_ALIGN.LEFT):
        x, y, w, h = box(v)
        shape = slide.shapes.add_textbox(x, y, w, h)
        tf = shape.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        css_size = v.get("font_size_px")
        pt_value = (
            css_size * sx * 72 if use_css_typography and css_size else float(size)
        )
        p.line_spacing = Pt(pt_value * 1.2)
        pt_size = Pt(pt_value)
        rgb = css_color(v.get("font_color"), color)
        for item in runs:
            if not item.get("text"):
                continue
            run = p.add_run()
            run.text = item["text"]
            is_bold = bool(item.get("bold", False))
            run.font.name = "Aptos Bold" if is_bold else "Aptos"
            run.font.size = pt_size
            run.font.bold = is_bold
            run.font.color.rgb = rgb
        return shape

    with (
        tempfile.TemporaryDirectory(prefix="doau_exco_pptx_") as tmpdir,
        sync_playwright() as pw,
    ):
        browser = pw.chromium.launch()
        page = browser.new_page(
            viewport={"width": 1280, "height": 720}, device_scale_factor=2
        )
        page.goto(html_file.resolve().as_uri(), wait_until="networkidle")
        chart_dpr = max(1, int(chart_device_scale_factor))
        if chart_dpr == 2:
            chart_page = page
        else:
            # Charts are embedded as raster PNGs in PPTX, so capture them at a
            # higher device scale (default 4x = ~256 DPI at slide size) to keep
            # labels crisp when PowerPoint scales/zooms the deck.
            chart_page = browser.new_page(
                viewport={"width": 1280, "height": 720},
                device_scale_factor=chart_dpr,
            )
            chart_page.goto(html_file.resolve().as_uri(), wait_until="networkidle")
            chart_page.evaluate("() => document.fonts.ready")
        chart_slides = chart_page.locator(".exco-slide-container")
        slides = page.locator(".exco-slide-container")
        for i in range(slides.count()):
            ppt_slide = prs.slides.add_slide(blank_layout)
            slide_el = slides.nth(i)
            slide_el.scroll_into_view_if_needed()
            data = slide_el.evaluate(_EXTRACT_JS)

            if data["is_cover"]:
                bg_path = Path(tmpdir) / f"slide_{i + 1:02d}_cover_bg.png"
                slide_el.evaluate(
                    "el => { const c = el.querySelector('.cover-content'); if (c) c.style.visibility = 'hidden'; }"
                )
                slide_el.screenshot(path=str(bg_path))
                slide_el.evaluate(
                    "el => { const c = el.querySelector('.cover-content'); if (c) c.style.visibility = ''; }"
                )
                ppt_slide.shapes.add_picture(
                    str(bg_path), 0, 0, width=prs.slide_width, height=prs.slide_height
                )
                logo_source = (
                    Path(__file__).resolve().parents[2]
                    / "templates"
                    / "dan-d-pak-no-bg.png"
                )
                for logo_idx, v in enumerate(data["logos"]):
                    x, y, w, h = box(v)
                    if logo_source.is_file():
                        ppt_slide.shapes.add_picture(
                            str(logo_source),
                            x,
                            y,
                            width=w,
                            height=h,
                        )
                    else:
                        logo_path = (
                            Path(tmpdir)
                            / f"slide_{i + 1:02d}_cover_logo_{logo_idx + 1}.png"
                        )
                        slide_el.locator(".exco-logo").nth(logo_idx).screenshot(
                            path=str(logo_path), omit_background=True
                        )
                        ppt_slide.shapes.add_picture(
                            str(logo_path), x, y, width=w, height=h
                        )
                for v in data["cover"]:
                    cls = str(v.get("cls", ""))
                    add_text(
                        ppt_slide,
                        v["text"],
                        v,
                        14,
                        "cover-title" in cls or "cover-brand" in cls,
                        "FFFFFF",
                    )
                continue

            if data.get("is_closing") and data.get("closing_bg"):
                x, y, w, h = box(data["closing_bg"])
                bg_path = Path(tmpdir) / f"slide_{i + 1:02d}_closing_bg.png"
                slide_el.evaluate(
                    "el => { const c = el.querySelector('.thankyou-content'); if (c) c.style.visibility = 'hidden'; }"
                )
                slide_el.locator(".thankyou-body").screenshot(
                    path=str(bg_path), omit_background=True
                )
                slide_el.evaluate(
                    "el => { const c = el.querySelector('.thankyou-content'); if (c) c.style.visibility = ''; }"
                )
                ppt_slide.shapes.add_picture(str(bg_path), x, y, width=w, height=h)
                rule_v = data.get("closing_rule")
                if rule_v:
                    rx, ry, rw, rh = box(rule_v)
                    rule = ppt_slide.shapes.add_shape(
                        MSO_SHAPE.RECTANGLE, rx, ry, rw, rh
                    )
                    rule.fill.solid()
                    rule.fill.fore_color.rgb = RGBColor.from_string("E11D48")
                    rule.line.fill.background()

            for v in data["headers"]:
                x, y, w, h = box(v)
                bar = ppt_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
                bar.fill.solid()
                bar.fill.fore_color.rgb = css_color(v.get("background_color"), "1E3A5F")
                bar.line.fill.background()
                stripe = ppt_slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, x, int(y + h - Pt(2)), w, Pt(2)
                )
                stripe.fill.solid()
                stripe.fill.fore_color.rgb = css_color(
                    v.get("border_bottom_color"), "93C5FD"
                )
                stripe.line.fill.background()

            logo_source = (
                Path(__file__).resolve().parents[2]
                / "templates"
                / "dan-d-pak-no-bg.png"
            )
            for logo_idx, v in enumerate(data["logos"]):
                x, y, w, h = box(v)
                if logo_source.is_file():
                    ppt_slide.shapes.add_picture(
                        str(logo_source), x, y, width=w, height=h
                    )
                else:
                    logo_path = (
                        Path(tmpdir) / f"slide_{i + 1:02d}_logo_{logo_idx + 1}.png"
                    )
                    slide_el.locator(".exco-logo").nth(logo_idx).screenshot(
                        path=str(logo_path), omit_background=True
                    )
                    ppt_slide.shapes.add_picture(
                        str(logo_path), x, y, width=w, height=h
                    )
            for v in data["titles"]:
                add_text(
                    ppt_slide,
                    v["text"],
                    v,
                    16,
                    True,
                    "FFFFFF",
                    alignment(v.get("text_align"), PP_ALIGN.LEFT),
                )
            for v in data["subs"]:
                add_text(
                    ppt_slide,
                    v["text"],
                    v,
                    9.5,
                    False,
                    "DBEAFE",
                    alignment(v.get("text_align"), PP_ALIGN.LEFT),
                )
            for v in data["nums"]:
                add_text(
                    ppt_slide,
                    v["text"],
                    v,
                    8.5,
                    False,
                    "BFDBFE",
                    alignment(v.get("text_align"), PP_ALIGN.RIGHT),
                )

            for v in data["cards"]:
                x, y, w, h = box(v)
                card = ppt_slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h
                )
                card.adjustments[0] = 0.06
                card.fill.solid()
                card.fill.fore_color.rgb = css_color(
                    v.get("background_color"), "FFFFFF"
                )
                card.line.color.rgb = css_color(v.get("border_color"), "C8D9EA")
                if "takeaway" in str(v.get("cls", "")):
                    accent = ppt_slide.shapes.add_shape(
                        MSO_SHAPE.RECTANGLE, x, y, Pt(3.2), h
                    )
                    accent.fill.solid()
                    accent.fill.fore_color.rgb = RGBColor.from_string("1E3A5F")
                    accent.line.fill.background()

            for v in data["agenda"]:
                x, y, w, h = box(v)
                card = ppt_slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h
                )
                card.adjustments[0] = 0.06
                card.fill.solid()
                card.fill.fore_color.rgb = css_color(
                    v.get("background_color"), "FFFFFF"
                )
                card.line.color.rgb = css_color(v.get("border_color"), "C8D9EA")
                for item in v["main"]:
                    add_text(ppt_slide, item["text"], item, 12, True, "1E3A5F")
                for item in v["subs"]:
                    add_text(ppt_slide, item["text"], item, 8.5, False, "475569")

            chart_nodes = chart_slides.nth(i).locator("svg[data-chart-spec]")
            for chart_idx, v in enumerate(data["native_charts"]):
                spec = v["spec"]
                kind = spec.get("kind", "chart")
                chart_png = charts_dir / f"slide_{i + 1:02d}_{kind}_{chart_idx + 1}.png"
                # Capture the exact SVG rendered in HTML at high DPI so the PPTX
                # chart has the same geometry/aspect/axis labels as the deck
                # without blurry text or Plotly re-layout glitches.
                chart_nodes.nth(chart_idx).screenshot(
                    path=str(chart_png), omit_background=True
                )
                img_w, img_h = _png_dimensions(chart_png)
                chart_manifest.append(
                    {
                        "slide": i + 1,
                        "chart_index": chart_idx + 1,
                        "kind": kind,
                        "file": chart_png.name,
                        "pixel_width": img_w,
                        "pixel_height": img_h,
                        "box_width_px": round(float(v.get("w") or 0), 2),
                        "box_height_px": round(float(v.get("h") or 0), 2),
                        "view_width": round(float(v.get("view_w") or 0), 2),
                        "view_height": round(float(v.get("view_h") or 0), 2),
                        "generated_at": datetime.now().isoformat(timespec="seconds"),
                    }
                )
                x, y, w, h = box(v)
                # Fit inside the layout box using the PNG's real aspect ratio so
                # integer pixel rounding can never stretch/squish the chart.
                fit = min(w / img_w, h / img_h)
                pic_w = max(1, int(round(img_w * fit)))
                pic_h = max(1, int(round(img_h * fit)))
                pic_x = x + (w - pic_w) // 2
                pic_y = y + (h - pic_h) // 2
                ppt_slide.shapes.add_picture(
                    str(chart_png),
                    pic_x,
                    pic_y,
                    width=pic_w,
                    height=pic_h,
                )

            for v in data["tables"]:
                rows = v["rows"]
                if not rows:
                    continue
                cols = max(len(r) for r in rows)
                rows = [r + [""] * (cols - len(r)) for r in rows]
                x, y, w, h = box(v)
                table_shape = ppt_slide.shapes.add_table(len(rows), cols, x, y, w, h)
                table = table_shape.table
                column_total = sum(v["column_widths"]) or 1.0
                for c_idx, column_width in enumerate(v["column_widths"][:cols]):
                    table.columns[c_idx].width = Inches(
                        v["w"] * column_width / column_total * sx
                    )
                row_total = sum(v["row_heights"]) or 1.0
                for r_idx, row in enumerate(table.rows):
                    row.height = Inches(
                        v["h"] * v["row_heights"][r_idx] / row_total * sy
                    )
                for r_idx, row in enumerate(rows):
                    for c_idx, value in enumerate(row):
                        cell = table.cell(r_idx, c_idx)
                        cell.text = value
                        cell.margin_left = Inches(0.04)
                        cell.margin_right = Inches(0.04)
                        cell.margin_top = Inches(0.04)
                        cell.margin_bottom = Inches(0.04)
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                        cell_style = v["cell_styles"][r_idx][c_idx]
                        default_fill = "1E3A5F" if r_idx == 0 else "FFFFFF"
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = css_color(
                            cell_style.get("background_color"), default_fill
                        )
                        set_cell_bottom_border(
                            cell, "93C5FD" if r_idx == 0 else "E2E8F0", 0.75
                        )
                        align = alignment(
                            cell_style.get("text_align"),
                            PP_ALIGN.RIGHT if c_idx > 0 else PP_ALIGN.LEFT,
                        )
                        pt_value = (
                            cell_style["font_size_px"] * sx * 72
                            if use_css_typography
                            else 7.5
                        )
                        pt_size = Pt(pt_value)
                        bold_flag = (
                            cell_style["font_bold"]
                            if use_css_typography
                            else r_idx == 0
                        )
                        rgb = css_color(
                            cell_style["font_color"],
                            "FFFFFF" if r_idx == 0 else "304652",
                        )
                        for p in cell.text_frame.paragraphs:
                            p.alignment = align
                            p.line_spacing = Pt(pt_value * 1.2)
                            for run in p.runs:
                                run.font.name = "Aptos Bold" if bold_flag else "Aptos"
                                run.font.size = pt_size
                                run.font.bold = bold_flag
                                run.font.color.rgb = rgb

            for v in data["headings"]:
                add_text(ppt_slide, v["text"], v, 9.5, True, "1E3A5F")
            for v in data["bullets"]:
                add_rich_text(ppt_slide, v["runs"], v, 8.5, "1E293B", PP_ALIGN.LEFT)
            for v in data["kpis"]:
                x, y, w, h = box(v)
                panel = ppt_slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h
                )
                panel.adjustments[0] = 0.16
                panel.fill.solid()
                panel.fill.fore_color.rgb = css_color(
                    v.get("background_color"), "EBF2F9"
                )
                panel.line.color.rgb = css_color(v.get("border_color"), "B8CCE4")
                add_rich_text(ppt_slide, v["runs"], v, 10, "1E3A5F", PP_ALIGN.LEFT)
            for v in data["free_texts"]:
                cls = str(v.get("cls", ""))
                align = alignment(v.get("text_align"), PP_ALIGN.LEFT)
                add_text(
                    ppt_slide, v["text"], v, 10, "stat-value" in cls, "1E293B", align
                )

            for svg_idx, v in enumerate(data["svgs"]):
                png_path = Path(tmpdir) / f"slide_{i + 1:02d}_svg_{svg_idx + 1}.png"
                slide_el.locator("svg:not([data-chart-spec])").nth(svg_idx).screenshot(
                    path=str(png_path)
                )
                x, y, w, h = box(v)
                ppt_slide.shapes.add_picture(str(png_path), x, y, width=w, height=h)

        if chart_page is not page:
            chart_page.close()
        browser.close()

    manifest_path.write_text(
        json.dumps(
            {
                "period_html": html_file.name,
                "generated_at": datetime.now().isoformat(timespec="seconds"),
                "chart_count": len(chart_manifest),
                "charts": chart_manifest,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    os.makedirs(os.path.dirname(os.path.abspath(output_pptx)), exist_ok=True)
    prs.save(output_pptx)
    _embed_pptx_fonts(output_pptx)
    return output_pptx


_FONT_ASSETS_DIR = Path(__file__).resolve().parent / "assets" / "fonts"
_EMBED_FONTS = (("Aptos", "Aptos.fntdata"), ("Aptos Bold", "Aptos Bold.fntdata"))


def _embed_pptx_fonts(pptx_path: str | Path) -> bool:
    """Embed Aptos regular + bold fonts so the deck renders identically without local install."""
    import tempfile
    import zipfile

    from lxml import etree

    path = Path(pptx_path)
    sources: list[tuple[str, Path]] = []
    for face, filename in _EMBED_FONTS:
        asset = _FONT_ASSETS_DIR / filename
        if not asset.is_file():
            return False
        sources.append((face, asset))

    ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"

    with zipfile.ZipFile(path) as zin:
        entries = list(zin.infolist())
        data = {info.filename: zin.read(info.filename) for info in entries}
    if "ppt/fonts/font1.fntdata" in data:
        return True

    rels_name = "ppt/_rels/presentation.xml.rels"
    rels = etree.fromstring(data[rels_name])
    used = {rel.get("Id") for rel in rels}
    font_parts: list[tuple[str, bytes]] = []
    font_rids: list[tuple[str, str]] = []
    for idx, (face, asset) in enumerate(sources, start=1):
        rid = f"rIdFont{idx}"
        while rid in used:
            rid += "x"
        used.add(rid)
        font_rids.append((face, rid))
        part_name = f"ppt/fonts/font{idx}.fntdata"
        font_parts.append((part_name, asset.read_bytes()))
        rel = etree.SubElement(rels, f"{{{ns_rel}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", f"{ns_r}/font")
        rel.set("Target", f"fonts/font{idx}.fntdata")
    data[rels_name] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    pres = etree.fromstring(data["ppt/presentation.xml"])
    pres.set("embedTrueTypeFonts", "true")
    pres.set("saveSubsetFonts", "1")
    for old in pres.findall(f"{{{ns_p}}}embeddedFontLst"):
        pres.remove(old)
    lst = etree.Element(f"{{{ns_p}}}embeddedFontLst")
    for face, rid in font_rids:
        ef = etree.SubElement(lst, f"{{{ns_p}}}embeddedFont")
        font_el = etree.SubElement(ef, f"{{{ns_p}}}font")
        font_el.set("typeface", face)
        font_el.set("charset", "1")
        font_el.set("panose", "020B0004020202020204")
        regular = etree.SubElement(ef, f"{{{ns_p}}}regular")
        regular.set(f"{{{ns_r}}}id", rid)
    notes = pres.find(f"{{{ns_p}}}notesSz")
    if notes is not None:
        notes.addnext(lst)
    else:
        pres.insert(0, lst)
    data["ppt/presentation.xml"] = etree.tostring(
        pres, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    ct = etree.fromstring(data["[Content_Types].xml"])
    has_font_ct = any(
        el.get("Extension") == "fntdata" for el in ct.findall(f"{{{ns_ct}}}Default")
    )
    if not has_font_ct:
        el = etree.SubElement(ct, f"{{{ns_ct}}}Default")
        el.set("Extension", "fntdata")
        el.set("ContentType", "application/x-fontdata")
    data["[Content_Types].xml"] = etree.tostring(
        ct, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    fd, tmp_name = tempfile.mkstemp(suffix=".pptx", dir=str(path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in entries:
                zout.writestr(info.filename, data[info.filename])
            for part_name, blob in font_parts:
                zout.writestr(part_name, blob)
        os.replace(tmp_path, path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()
    return True
