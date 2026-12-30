"""Exco chart builders: inline HTML SVG + matching Plotly chart spec.

Every chart returns an ``<svg data-chart-spec="...">`` node. The SVG is rendered in
the HTML deck while the embedded JSON spec is rendered by Plotly for the PPTX.
"""

from __future__ import annotations

import html
import json
import math
import re

from src.report.aging_scope import resolve_ex_intercompany_buckets
from src.report.exco_format import esc, fmt_k, fmt_m

NAVY = "#1E3A5F"
BLUE = "#2B5B84"
AMBER = "#D97706"
GREEN = "#15803D"
RED = "#B91C1C"
DARK_RED = "#991B1B"
GRID = "#E2E8F0"
AXIS = "#CBD5E1"
SLATE = "#94A3B8"
MONTHS = [
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
]


def chart_spec_attr(spec: dict) -> str:
    payload = html.escape(
        json.dumps(spec, ensure_ascii=False, separators=(",", ":"), allow_nan=False),
        quote=True,
    )
    return f'data-chart-spec="{payload}"'


def short_month(label: object) -> str:
    parts = str(label).strip().split()
    return parts[0][:3] if parts else str(label)


def month_parts(label: object) -> tuple[int, int] | None:
    match = re.match(r"^\s*([A-Za-z]{3})[A-Za-z]*\s+(\d{4})", str(label))
    if not match:
        return None
    mon = match.group(1).title()
    if mon not in MONTHS:
        return None
    return int(match.group(2)), MONTHS.index(mon) + 1


def month_year(label: object) -> int | None:
    parts = month_parts(label)
    return parts[0] if parts else None


def nice_axis(lo: float, hi: float, target: int = 4) -> tuple[float, float, float]:
    """Return a clean (start, end, step) axis covering [lo, hi] with 4-6 ticks."""
    if hi <= lo:
        hi = lo + 1.0
    span = hi - lo
    raw = span / max(1, target)
    magnitude = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1.0
    fallback: tuple[float, float, float] | None = None
    for mult in (1, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10, 12, 20):
        step = mult * magnitude
        start = math.floor(lo / step + 1e-9) * step
        end = math.ceil(hi / step - 1e-9) * step
        count = int(round((end - start) / step))
        if target <= count <= target + 2:
            return float(start), float(end), float(step)
        if fallback is None or abs(count - target) < abs(
            int(round((fallback[1] - fallback[0]) / fallback[2])) - target
        ):
            fallback = (float(start), float(end), float(step))
    assert fallback is not None
    return fallback


def _money_axis_label(value: float, unit: str, decimals: int = 1) -> str:
    sign = "-" if value < 0 else ""
    if abs(value) < (0.5 * 10 ** (-decimals)):
        return "$0"
    return f"{sign}${abs(value):,.{decimals}f}{unit}"


def quarter_rows(data: dict) -> list[dict]:
    """Return comparable quarter rows (completed quarters + latest quarter QTD)."""
    rows: list[dict] = []
    for item in data.get("quarterly_summary") or []:
        period = str(item.get("period", "")).strip()
        if re.match(r"^Q[1-4]\b", period, re.IGNORECASE):
            rows.append(
                {
                    "label": period[:2].upper(),
                    "revenue": float(item.get("revenue") or 0.0),
                    "ebitda": float(item.get("ebitda") or 0.0),
                }
            )
    trend = data.get("monthly_trend") or []
    if not trend:
        return rows
    parts = month_parts(trend[-1].get("month"))
    if not parts:
        return rows
    year, month = parts
    q_num = (month - 1) // 3 + 1
    q_months = [
        m
        for m in trend
        if (mp := month_parts(m.get("month")))
        and mp[0] == year
        and (mp[1] - 1) // 3 + 1 == q_num
    ]
    if (
        not q_months
        or any(r["label"] == f"Q{q_num}" for r in rows)
        or len(q_months) >= 3
    ):
        return rows
    rows.append(
        {
            "label": f"Q{q_num} QTD",
            "revenue": sum(float(m.get("revenue") or 0.0) for m in q_months),
            "ebitda": sum(float(m.get("ebitda") or 0.0) for m in q_months),
        }
    )
    return rows


def _empty_svg(message: str) -> str:
    return (
        '<svg viewBox="0 0 400 200" class="exco-svg-chart" role="img" preserveAspectRatio="xMidYMid meet">'
        f'<text x="200" y="104" text-anchor="middle" font-size="14" fill="#64748B">{esc(message)}</text></svg>'
    )


def _wrap_two(text: str, width: int = 30) -> tuple[str, str | None]:
    words = str(text).split()
    if not words:
        return "", None
    first = words[0]
    idx = 1
    while idx < len(words) and len(first) + 1 + len(words[idx]) <= width:
        first += " " + words[idx]
        idx += 1
    if idx >= len(words):
        return first, None
    rest = " ".join(words[idx:])
    if len(rest) > width:
        rest = rest[: width - 1].rstrip() + "…"
    return first, rest


def _column_svg(
    categories: list[str],
    series: list[dict],
    spec: dict,
    *,
    width: int = 760,
    height: int = 380,
    tick_fmt,
    title: str = "",
    label_font_size: float = 10.0,
) -> str:
    n = max(1, len(categories))
    fs = max(1.0, min(1.5, width / 760.0))
    values = [float(v) for s in series for v in s["values"]]
    y_max = max(values + [0.0])
    y_min = min(values + [0.0])
    span = (y_max - y_min) or 1.0
    raw_hi = y_max + span * 0.14
    raw_lo = y_min - span * 0.10 if y_min < 0 else 0.0
    lo, hi, step = nice_axis(raw_lo, raw_hi, 4)
    if y_min >= 0:
        lo = min(lo, 0.0)
    left, right = 66.0 * fs, 18.0
    top = (38.0 if len(series) > 1 else 26.0) * fs
    bottom = 42.0 * fs
    plot_w = width - left - right
    plot_h = height - top - bottom

    def y_px(val: float) -> float:
        return top + (hi - val) / (hi - lo) * plot_h

    zero_y = y_px(0.0)
    parts: list[str] = []
    tick_value = lo
    while tick_value <= hi + step * 0.001:
        yy = y_px(tick_value)
        parts.append(
            f'<line x1="{left:.1f}" y1="{yy:.1f}" x2="{width - right:.1f}" y2="{yy:.1f}" stroke="{GRID}" stroke-width="1"/>'
        )
        parts.append(
            f'<text x="{left - 8:.1f}" y="{yy + 3.5 * fs:.1f}" text-anchor="end" font-size="{10 * fs:.1f}" fill="#64748B">{esc(tick_fmt(tick_value))}</text>'
        )
        tick_value += step
    if lo < 0 < hi:
        parts.append(
            f'<line x1="{left:.1f}" y1="{zero_y:.1f}" x2="{width - right:.1f}" y2="{zero_y:.1f}" stroke="{SLATE}" stroke-width="1.3"/>'
        )
    group_w = plot_w / n
    ns = max(1, len(series))
    bar_w = min(46.0 * fs, group_w * 0.62 / ns)
    inner = bar_w * ns + 6.0 * fs * (ns - 1)
    for idx, cat in enumerate(categories):
        gx = left + idx * group_w + (group_w - inner) / 2.0
        for s_idx, s in enumerate(series):
            val = float(s["values"][idx])
            bx = gx + s_idx * (bar_w + 6.0 * fs)
            vy = y_px(val)
            bar_top = min(vy, zero_y)
            bar_h = max(2.0, abs(vy - zero_y))
            color = s["colors"][idx] if s.get("colors") else s.get("color", BLUE)
            parts.append(
                f'<rect x="{bx:.1f}" y="{bar_top:.1f}" width="{bar_w:.1f}" height="{bar_h:.1f}" rx="3" fill="{color}"/>'
            )
            labels = s.get("labels")
            if labels and labels[idx]:
                label_y = bar_top - 6 * fs if val >= 0 else bar_top + bar_h + 12 * fs
                label_color = DARK_RED if val < 0 else NAVY
                parts.append(
                    f'<text x="{bx + bar_w / 2:.1f}" y="{label_y:.1f}" text-anchor="middle" '
                    f'font-size="{label_font_size * fs:.1f}" font-weight="700" fill="{label_color}">{esc(labels[idx])}</text>'
                )
        parts.append(
            f'<text x="{left + idx * group_w + group_w / 2:.1f}" y="{height - 14 * fs:.1f}" '
            f'text-anchor="middle" transform="rotate(0)" font-size="{11 * fs:.1f}" '
            f'fill="#334155">{esc(cat)}</text>'
        )
    if len(series) > 1:
        lx = width - right - 6.0 * fs
        for s in reversed(series):
            label = str(s.get("name", ""))
            text_w = len(label) * 6.0 * fs + 22.0 * fs
            lx -= text_w
            parts.append(
                f'<rect x="{lx:.1f}" y="{10 * fs:.1f}" width="{11 * fs:.1f}" height="{11 * fs:.1f}" rx="2" fill="{s.get("color", BLUE)}"/>'
            )
            parts.append(
                f'<text x="{lx + 16 * fs:.1f}" y="{20 * fs:.1f}" font-size="{11 * fs:.1f}" fill="#475569">{esc(label)}</text>'
            )
    body = "".join(parts)
    return (
        f'<svg viewBox="0 0 {width} {height}" class="exco-svg-chart" role="img" '
        f'preserveAspectRatio="xMidYMid meet" {chart_spec_attr(spec)}>'
        f"<title>{esc(title)}</title>{body}</svg>"
    )


def quarterly_svg(data: dict) -> str:
    rows = quarter_rows(data)
    if not rows:
        return _empty_svg("Quarterly data unavailable")
    cats = [r["label"] for r in rows]
    series = [
        {
            "name": "Revenue ($M)",
            "values": [round(r["revenue"] / 1_000_000.0, 2) for r in rows],
            "labels": [fmt_m(r["revenue"]) for r in rows],
            "color": BLUE,
        },
        {
            "name": "EBITDA ($M)",
            "values": [round(r["ebitda"] / 1_000_000.0, 2) for r in rows],
            "labels": [fmt_k(r["ebitda"]) for r in rows],
            "color": RED,
        },
    ]
    spec = {
        "kind": "column",
        "title": "Quarterly Revenue & EBITDA ($M)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "value_format": '$#,##0.00"M"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=1160,
        height=420,
        tick_fmt=lambda v: _money_axis_label(v, "M", 1),
        title="Quarterly revenue and EBITDA",
    )


def recent_trend_svg(data: dict, months: int = 6) -> str:
    trend = (data.get("monthly_trend") or [])[-months:]
    if not trend:
        return _empty_svg("Monthly data unavailable")
    cats = [short_month(m.get("month")) for m in trend]
    rev_vals = [round(float(m.get("revenue") or 0) / 1e6, 2) for m in trend]
    ebitda_vals = [round(float(m.get("ebitda") or 0) / 1e6, 2) for m in trend]
    rev_labels = [fmt_m(m.get("revenue")) for m in trend]
    ebitda_labels = [fmt_k(m.get("ebitda")) for m in trend]
    series = [
        {
            "name": "Revenue ($M)",
            "values": rev_vals,
            "labels": rev_labels,
            "color": BLUE,
        },
        {
            "name": "EBITDA ($M)",
            "values": ebitda_vals,
            "labels": ebitda_labels,
            "color": RED,
        },
    ]
    spec = {
        "kind": "column",
        "title": "Recent monthly revenue and EBITDA ($M)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "value_format": '$#,##0.0"M"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=620,
        height=386,
        tick_fmt=lambda v: _money_axis_label(v, "M", 1),
        title="Recent monthly revenue and EBITDA",
    )


def monthly_sales_svg(data: dict) -> str:
    trend = data.get("monthly_trend") or []
    if not trend:
        return _empty_svg("Monthly sales unavailable")
    prior_by_month = {
        short_month(m.get("month")): float(m.get("revenue") or 0)
        for m in data.get("monthly_trend_2025") or []
    }
    cats = [short_month(m.get("month")) for m in trend]
    has_prior = bool(prior_by_month) and all(cat in prior_by_month for cat in cats)
    cur_vals = [round(float(m.get("revenue") or 0) / 1e6, 2) for m in trend]
    cur_labels = [
        fmt_m(m.get("revenue"))
        if abs(float(m.get("revenue") or 0)) >= 1_000_000
        else fmt_k(m.get("revenue"))
        for m in trend
    ]
    series: list[dict] = []
    spec_series: list[dict] = []
    if has_prior:
        prior_vals = [round(prior_by_month[cat] / 1e6, 2) for cat in cats]
        prior_labels = [
            fmt_m(prior_by_month[cat])
            if abs(prior_by_month[cat]) >= 1_000_000
            else fmt_k(prior_by_month[cat])
            for cat in cats
        ]
        series.append(
            {
                "name": "2025",
                "values": prior_vals,
                "labels": prior_labels,
                "color": SLATE,
            }
        )
        spec_series.append(
            {
                "name": "2025 Revenue ($M)",
                "values": prior_vals,
                "color": SLATE.lstrip("#"),
                "point_labels": prior_labels,
            }
        )
    series.append(
        {"name": "2026", "values": cur_vals, "labels": cur_labels, "color": RED}
    )
    spec_series.append(
        {
            "name": "2026 Revenue ($M)",
            "values": cur_vals,
            "color": RED.lstrip("#"),
            "point_labels": cur_labels,
        }
    )
    spec = {
        "kind": "column",
        "title": "Monthly revenue trajectory ($M)",
        "categories": cats,
        "series": spec_series,
        "show_data_labels": True,
        "value_format": '$#,##0.00"M"',
        "legend": len(spec_series) > 1,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=1160,
        height=420,
        tick_fmt=lambda v: _money_axis_label(v, "M", 1),
        title="Monthly revenue trajectory",
    )


def opex_monthly_svg(data: dict) -> str:
    series26 = (data.get("opex_deep_dive") or {}).get("series_2026") or []
    if not series26:
        return _empty_svg("OPEX monthly data unavailable")
    cats = [short_month(m.get("month")) for m in series26]
    admin = [round(float(m.get("admin_exp") or 0) / 1000.0, 1) for m in series26]
    sales = [round(float(m.get("sales_exp") or 0) / 1000.0, 1) for m in series26]
    admin_labels = [fmt_k(m.get("admin_exp")) for m in series26]
    sales_labels = [fmt_k(m.get("sales_exp")) for m in series26]
    series = [
        {
            "name": "Admin OPEX ($K)",
            "values": admin,
            "labels": admin_labels,
            "color": BLUE,
        },
        {
            "name": "Sales OPEX ($K)",
            "values": sales,
            "labels": sales_labels,
            "color": AMBER,
        },
    ]
    spec = {
        "kind": "column",
        "title": "Admin vs Sales OPEX by month ($K)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0"K"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=700,
        height=340,
        tick_fmt=lambda v: f"${v:,.0f}K",
        title="Admin and sales OPEX by month",
        label_font_size=8.0,
    )


def cogs_monthly_svg(data: dict) -> str:
    rows = data.get("cogs_monthly") or []
    if not rows:
        return _empty_svg("Monthly Direct Labor and Factory OH unavailable")
    cats = [short_month(m.get("month")) for m in rows]
    first_lbl, last_lbl = (
        str(rows[0].get("month") or ""),
        str(rows[-1].get("month") or ""),
    )
    period_txt = f"{cats[0]}–{cats[-1]} {str(last_lbl).split()[-1]}".strip()
    dl_labels = [fmt_k(m.get("direct_labor")) for m in rows]
    oh_labels = [fmt_k(m.get("factory_oh")) for m in rows]
    dl_vals = [round(float(m.get("direct_labor") or 0) / 1000.0, 1) for m in rows]
    oh_vals = [round(float(m.get("factory_oh") or 0) / 1000.0, 1) for m in rows]
    series = [
        {
            "name": "Direct Labor ($K)",
            "values": dl_vals,
            "labels": dl_labels,
            "color": BLUE,
        },
        {
            "name": "Factory OH ($K)",
            "values": oh_vals,
            "labels": oh_labels,
            "color": AMBER,
        },
    ]
    spec = {
        "kind": "column",
        "title": "Direct Labor and Factory OH by month ($K)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0"K"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=1160,
        height=360,
        tick_fmt=lambda v: _money_axis_label(v, "K", 0),
        title=f"Monthly Direct Labor and Factory OH ({period_txt})",
        label_font_size=8.0,
    )


def hbar_svg(items: list[dict], title: str) -> str:
    """Horizontal bar chart. items: {label, value (USD), display, color?}."""
    if not items:
        return _empty_svg("Chart data unavailable")
    n = len(items)
    width, height = 620, 320
    top = 10.0
    row_h = (height - 2 * top) / n
    bar_h = min(24.0, row_h * 0.60)
    label_x = 244.0
    bar_x = 254.0
    bar_max = 232.0
    maximum = max(abs(float(it["value"])) for it in items) or 1.0
    parts: list[str] = []
    for idx, item in enumerate(items):
        cy = top + idx * row_h + row_h / 2.0
        line1, line2 = _wrap_two(str(item["label"]), 32)
        if line2:
            parts.append(
                f'<text x="{label_x:.1f}" y="{cy - 1:.1f}" text-anchor="end" font-size="10.5" fill="#334155">{esc(line1)}</text>'
            )
            parts.append(
                f'<text x="{label_x:.1f}" y="{cy + 11:.1f}" text-anchor="end" font-size="10.5" fill="#334155">{esc(line2)}</text>'
            )
        else:
            parts.append(
                f'<text x="{label_x:.1f}" y="{cy + 3.5:.1f}" text-anchor="end" font-size="10.5" fill="#334155">{esc(line1)}</text>'
            )
        width_px = max(2.0, abs(float(item["value"])) / maximum * bar_max)
        color = item.get("color", BLUE)
        parts.append(
            f'<rect x="{bar_x:.1f}" y="{cy - bar_h / 2:.1f}" width="{width_px:.1f}" height="{bar_h:.1f}" rx="4" fill="{color}"/>'
        )
        parts.append(
            f'<text x="{width - 4:.1f}" y="{cy + 3.5:.1f}" text-anchor="end" font-size="10.5" font-weight="700" fill="{NAVY}">{esc(item["display"])}</text>'
        )
    spec = {
        "kind": "bar",
        "title": title,
        "categories": [str(it["label"]) for it in items],
        "series": [
            {
                "name": "Value ($K)",
                "values": [round(float(it["value"]) / 1000.0, 1) for it in items],
                "color": BLUE.lstrip("#"),
                "point_labels": [str(it["display"]) for it in items],
            }
        ],
        "value_format": '$#,##0"K"',
        "show_data_labels": True,
        "reverse_categories": True,
    }
    return (
        f'<svg viewBox="0 0 {width} {height}" class="exco-svg-chart" role="img" '
        f'preserveAspectRatio="xMidYMid meet" {chart_spec_attr(spec)}>'
        f"<title>{esc(title)}</title>{''.join(parts)}</svg>"
    )


def waterfall_bounds(points: list[float]) -> tuple[float, float, float]:
    high, low = max(points), min(points)
    pad = (high - low or 1.0) * 0.14
    return nice_axis(low - pad, high + pad, 4)


def waterfall_svg(
    steps: list[dict],
    title: str,
    footnote: str = "",
    width: int | None = None,
    height: int | None = None,
) -> str:
    if not steps:
        return _empty_svg("Waterfall data unavailable")
    width = int(width or 700)
    height = int(height or (336 if footnote else 304))
    points = (
        [0.0]
        + [float(s.get("start", 0.0)) for s in steps]
        + [float(s.get("end", 0.0)) for s in steps]
    )
    lo, hi, step = waterfall_bounds(points)
    use_m = max(abs(hi), abs(lo)) >= 1_000_000
    scale = 1_000_000.0 if use_m else 1000.0
    suffix = "M" if use_m else "K"
    left, right = 64.0, 14.0
    top = 26.0
    bottom = height - (58.0 if footnote else 36.0)
    plot_w = width - left - right
    plot_h = bottom - top

    def y_px(val: float) -> float:
        return top + (hi - val) / (hi - lo) * plot_h

    zero_y = y_px(0.0)
    parts: list[str] = []
    tick_value = lo
    while tick_value <= hi + step * 0.001:
        yy = y_px(tick_value)
        parts.append(
            f'<line x1="{left:.1f}" y1="{yy:.1f}" x2="{width - right:.1f}" y2="{yy:.1f}" stroke="{GRID}" stroke-width="1"/>'
        )
        sign = "-" if tick_value < 0 else ""
        label = (
            "$0"
            if abs(tick_value) < step * 0.001
            else f"{sign}${abs(tick_value) / scale:,.1f}{suffix}"
        )
        parts.append(
            f'<text x="{left - 8:.1f}" y="{yy + 3.5:.1f}" text-anchor="end" font-size="10" fill="#64748B">{label}</text>'
        )
        tick_value += step
    parts.append(
        f'<line x1="{left:.1f}" y1="{zero_y:.1f}" x2="{width - right:.1f}" y2="{zero_y:.1f}" stroke="{SLATE}" stroke-width="1.3"/>'
    )
    n = len(steps)
    step_w = plot_w / n
    bar_w = min(54.0, step_w * 0.60)
    for idx, item in enumerate(steps):
        val = float(item.get("value") or 0.0)
        y1, y2 = (
            y_px(float(item.get("start") or 0.0)),
            y_px(float(item.get("end") or 0.0)),
        )
        bar_top = min(y1, y2)
        bar_h = max(3.0, abs(y2 - y1))
        bx = left + idx * step_w + (step_w - bar_w) / 2.0
        if item.get("type") == "total":
            color = NAVY if val >= 0 else DARK_RED
        else:
            color = GREEN if val >= 0 else RED
        parts.append(
            f'<rect x="{bx:.1f}" y="{bar_top:.1f}" width="{bar_w:.1f}" height="{bar_h:.1f}" rx="3" fill="{color}"/>'
        )
        if idx < n - 1:
            connector_y = y_px(float(item.get("end") or 0.0))
            next_x = left + (idx + 1) * step_w + (step_w - bar_w) / 2.0
            parts.append(
                f'<line x1="{bx + bar_w:.1f}" y1="{connector_y:.1f}" x2="{next_x:.1f}" y2="{connector_y:.1f}" stroke="{SLATE}" stroke-width="1" stroke-dasharray="2 2"/>'
            )
        label_y = bar_top - 6 if val >= 0 else bar_top + bar_h + 12
        parts.append(
            f'<text x="{bx + bar_w / 2:.1f}" y="{label_y:.1f}" text-anchor="middle" font-size="9.5" '
            f'font-weight="700" fill="{DARK_RED if val < 0 else NAVY}">{esc(item.get("display", ""))}</text>'
        )
        parts.append(
            f'<text x="{bx + bar_w / 2:.1f}" y="{bottom + 16:.1f}" text-anchor="middle" font-size="9.5" '
            f'fill="#334155">{esc(item.get("label", ""))}</text>'
        )
    if footnote:
        parts.append(
            f'<text x="{left:.1f}" y="{height - 8:.1f}" font-size="9" fill="#64748B">{esc(footnote)}</text>'
        )
    spec = {"kind": "waterfall", "title": title, "steps": steps, "footnote": footnote}
    return (
        f'<svg viewBox="0 0 {width} {height}" class="exco-svg-chart" role="img" '
        f'preserveAspectRatio="xMidYMid meet" {chart_spec_attr(spec)}>'
        f"<title>{esc(title)}</title>{''.join(parts)}</svg>"
    )


def pnl_waterfall_svg(data: dict) -> str:
    cur = (data.get("monthly_trend") or [{}])[-1]
    revenue = float(cur.get("revenue") or 0.0)
    cogs = float(cur.get("cogs") or 0.0)
    gp = float(cur.get("gross_profit") or 0.0)
    sga = float(cur.get("total_opex") or 0.0)
    interest = float(cur.get("interest") or 0.0)
    net = float(cur.get("net_operating_income") or 0.0)
    ebitda = float(cur.get("ebitda") or 0.0)
    da_int = ebitda - net
    steps = [
        {
            "label": "Revenue",
            "value": revenue,
            "type": "total",
            "start": 0.0,
            "end": revenue,
            "display": fmt_m(revenue),
        },
        {
            "label": "COGS",
            "value": -cogs,
            "type": "delta",
            "start": revenue,
            "end": gp,
            "display": fmt_m(-cogs),
        },
        {
            "label": "Gross Profit",
            "value": gp,
            "type": "total",
            "start": 0.0,
            "end": gp,
            "display": fmt_k(gp),
        },
        {
            "label": "SG&A",
            "value": -sga,
            "type": "delta",
            "start": gp,
            "end": gp - sga,
            "display": fmt_k(-sga),
        },
        {
            "label": "Interest",
            "value": -interest,
            "type": "delta",
            "start": gp - sga,
            "end": net,
            "display": fmt_k(-interest),
        },
        {
            "label": "Operating",
            "value": net,
            "type": "total",
            "start": 0.0,
            "end": net,
            "display": fmt_k(net),
        },
        {
            "label": "Int & D&A",
            "value": da_int,
            "type": "delta",
            "start": net,
            "end": ebitda,
            "display": fmt_k(da_int),
        },
        {
            "label": "EBITDA",
            "value": ebitda,
            "type": "total",
            "start": 0.0,
            "end": ebitda,
            "display": fmt_k(ebitda),
        },
    ]
    return waterfall_svg(steps, f"{cur.get('month', 'Latest month')} P&L Waterfall")


def cash_bridge_svg(data: dict) -> str:
    cf = data.get("cash_flow") or {}
    opening = float(cf.get("opening_cash") or 0.0)
    cfo = float(cf.get("net_cfo") or 0.0)
    cfi = float(cf.get("net_cfi") or 0.0)
    cff = float(cf.get("net_cff") or 0.0)
    closing = float(cf.get("closing_cash") or 0.0) or opening + cfo + cfi + cff
    after_cfo = opening + cfo
    after_cfi = after_cfo + cfi
    after_cff = after_cfi + cff
    steps = [
        {
            "label": "Opening Cash",
            "value": opening,
            "type": "total",
            "start": 0.0,
            "end": opening,
            "display": fmt_k(opening),
        },
        {
            "label": "Net CFO",
            "value": cfo,
            "type": "delta",
            "start": opening,
            "end": after_cfo,
            "display": fmt_k(cfo),
        },
        {
            "label": "Net CFI",
            "value": cfi,
            "type": "delta",
            "start": after_cfo,
            "end": after_cfi,
            "display": fmt_k(cfi),
        },
        {
            "label": "Net CFF",
            "value": cff,
            "type": "delta",
            "start": after_cfi,
            "end": after_cff,
            "display": fmt_k(cff),
        },
        {
            "label": "Closing Cash",
            "value": closing,
            "type": "total",
            "start": 0.0,
            "end": closing,
            "display": fmt_k(closing),
        },
    ]
    return waterfall_svg(
        steps,
        "Cash Flow Bridge (YTD)",
        "Indirect method: opening + CFO + CFI + CFF = closing cash.",
    )


def aging_svg(data: dict, kind: str) -> str:
    buckets = resolve_ex_intercompany_buckets(data.get(f"{kind}_aging") or {}, kind)
    items = [
        ("Current", "current", "current_pct"),
        ("1–30d", "d1_30", "d1_30_pct"),
        ("31–60d", "d31_60", "d31_60_pct"),
        ("61–90d", "d61_90", "d61_90_pct"),
        (">90d", "over90", "over90_pct"),
    ]
    total = float(buckets.get("total") or 0.0)
    show_share = total > 0
    cats: list[str] = []
    values: list[float] = []
    labels: list[str] = []
    colors: list[str] = []
    for label, key, pct_key in items:
        val = float(buckets.get(key) or 0.0)
        cats.append(label)
        values.append(round(val / 1000.0, 1))
        if show_share:
            share = buckets.get(pct_key)
            share = (
                float(share) if share is not None else (val / total if total else 0.0)
            )
            labels.append(f"{fmt_k(val)} ({share * 100:.1f}%)")
        else:
            labels.append(fmt_k(val))
        colors.append(
            RED if (val < 0 or (kind == "ar" and label in ("61–90d", ">90d"))) else BLUE
        )
    if kind == "ar":
        series_name = "3rd-party AR ($K)"
        spec_title = "3rd-Party AR Aging ($K)"
        svg_title = "3rd-party AR aging"
    else:
        series_name = "AP excl. intercompany ($K)"
        spec_title = "AP Aging excl. Intercompany ($K)"
        svg_title = "AP aging excluding intercompany"
    series = [
        {
            "name": series_name,
            "values": values,
            "labels": labels,
            "colors": colors,
        }
    ]
    spec = {
        "kind": "column",
        "title": spec_title,
        "categories": cats,
        "series": [
            {
                "name": series_name,
                "values": values,
                "color": BLUE.lstrip("#"),
                "point_labels": labels,
            }
        ],
        "category_colors": [c.lstrip("#") for c in colors],
        "value_format": '$#,##0"K"',
        "show_data_labels": True,
        "legend": False,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=600,
        height=540,
        tick_fmt=lambda v: _money_axis_label(v, "K", 0),
        title=svg_title,
    )


# ---------------------------------------------------------------------------
# YoY / mix comparison charts (2025 vs 2026)
# ---------------------------------------------------------------------------
def prior_year_map(data: dict) -> dict[str, dict]:
    """Map short month name -> prior-year monthly record."""
    out: dict[str, dict] = {}
    for item in data.get("monthly_trend_2025") or []:
        key = short_month(item.get("month"))
        if key:
            out[key] = item
    return out


def prior_year_ytd_records(data: dict) -> list[dict]:
    """Prior-year monthly records matching the months in the current trend."""
    prior = prior_year_map(data)
    out: list[dict] = []
    for item in data.get("monthly_trend") or []:
        rec = prior.get(short_month(item.get("month")))
        if rec is not None:
            out.append(rec)
    return out


def cumulative_yoy_rows(data: dict) -> list[dict]:
    """Return cumulative YTD YoY rows (Q1/H1/9M/YTD), deriving if needed."""
    rows = data.get("cumulative_yoy") or []
    if rows:
        return rows
    trend = data.get("monthly_trend") or []
    prior_map = prior_year_map(data)
    if not trend:
        return []
    derived: list[dict] = []
    endpoints = [
        (f"Q1 YTD", min(3, len(trend))),
        ("H1 YTD", min(6, len(trend))),
        ("9M YTD", min(9, len(trend))),
        (f"YTD {short_month(trend[-1].get('month'))}", len(trend)),
    ]
    seen: set[int] = set()
    for label, count in endpoints:
        if count <= 0 or count in seen:
            continue
        seen.add(count)
        cur = trend[:count]
        prior = [prior_map.get(short_month(m.get("month")), {}) for m in cur]
        if not all(prior):
            continue
        derived.append(
            {
                "period": label,
                "revenue_2025": sum(float(m.get("revenue") or 0.0) for m in prior),
                "revenue_2026": sum(float(m.get("revenue") or 0.0) for m in cur),
                "ebitda_2025": sum(float(m.get("ebitda") or 0.0) for m in prior),
                "ebitda_2026": sum(float(m.get("ebitda") or 0.0) for m in cur),
            }
        )
    return derived


def gross_profit_yoy_svg(data: dict) -> str:
    trend = data.get("monthly_trend") or []
    prior = prior_year_map(data)
    if not trend or not prior:
        return _empty_svg("Gross profit prior-year data unavailable")
    cats = [short_month(m.get("month")) for m in trend]
    if not all(cat in prior and "gross_profit" in prior[cat] for cat in cats):
        return _empty_svg("Gross profit prior-year data unavailable")
    v25 = [round(float(prior[cat]["gross_profit"]) / 1000.0, 1) for cat in cats]
    v26 = [round(float(m.get("gross_profit") or 0.0) / 1000.0, 1) for m in trend]
    l25 = [fmt_k(prior[cat]["gross_profit"]) for cat in cats]
    l26 = [fmt_k(m.get("gross_profit")) for m in trend]
    series = [
        {"name": "2025 GP ($K)", "values": v25, "labels": l25, "color": SLATE},
        {"name": "2026 GP ($K)", "values": v26, "labels": l26, "color": BLUE},
    ]
    spec = {
        "kind": "column",
        "title": "Gross Profit — 2025 vs 2026 ($K)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0"K"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=620,
        height=386,
        tick_fmt=lambda v: _money_axis_label(v, "K", 0),
        title="Gross profit 2025 vs 2026",
        label_font_size=8.0,
    )


def quarterly_cumulative_yoy_svg(data: dict) -> str:
    rows = cumulative_yoy_rows(data)
    if not rows:
        return _empty_svg("Cumulative YoY data unavailable")
    cats = []
    for row in rows:
        label = str(row.get("period") or "").strip()
        if label.lower().startswith("q1"):
            cats.append("Q1 YTD")
        elif label.lower().startswith("h1"):
            cats.append("H1 YTD")
        elif label.lower().startswith("9m"):
            cats.append("9M YTD")
        else:
            cats.append(label or "YTD")
    keys = [
        ("revenue_2025", "Revenue 2025 ($M)", BLUE, "#94A3B8"),
        ("revenue_2026", "Revenue 2026 ($M)", BLUE, None),
        ("ebitda_2025", "EBITDA 2025 ($M)", AMBER, None),
        ("ebitda_2026", "EBITDA 2026 ($M)", RED, None),
    ]
    # Revenue 2025 slate, Revenue 2026 blue, EBITDA 2025 amber, EBITDA 2026 red.
    colors = [SLATE, BLUE, AMBER, RED]
    series = []
    for idx, (key, name, _c, _alt) in enumerate(keys):
        vals = [round(float(r.get(key) or 0.0) / 1_000_000.0, 2) for r in rows]
        labels = [fmt_m(r.get(key)) for r in rows]
        series.append(
            {
                "name": name,
                "values": vals,
                "labels": labels,
                "color": colors[idx],
            }
        )
    spec = {
        "kind": "column",
        "title": "Cumulative YTD Revenue & EBITDA — 2025 vs 2026 ($M)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0.00"M"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=1160,
        height=420,
        tick_fmt=lambda v: _money_axis_label(v, "M", 1),
        title="Cumulative YTD revenue and EBITDA 2025 vs 2026",
        label_font_size=8.5,
    )


def mix_shift_svg(items: list[dict], title: str = "Mix shift") -> str:
    """Diverging horizontal bars for share change (pp)."""
    rows = [it for it in (items or []) if it.get("label")]
    if not rows:
        return _empty_svg("Prior-year mix detail unavailable")
    rows = sorted(
        rows, key=lambda it: abs(float(it.get("value") or 0.0)), reverse=True
    )[:8]
    width, height = 620, 340
    top = 8.0
    row_h = (height - 2 * top) / len(rows)
    bar_h = min(22.0, row_h * 0.58)
    label_x = 204.0
    zero_x = 330.0
    max_half = 115.0
    max_abs = (
        max((abs(float(it.get("value") or 0.0)) for it in rows), default=1.0) or 1.0
    )
    parts: list[str] = [
        f'<line x1="{zero_x:.1f}" y1="{top:.1f}" x2="{zero_x:.1f}" y2="{height - top:.1f}" stroke="{AXIS}" stroke-width="1.2"/>'
    ]
    for idx, it in enumerate(rows):
        cy = top + idx * row_h + row_h / 2.0
        line1, line2 = _wrap_two(str(it.get("label")), 30)
        if line2:
            parts.append(
                f'<text x="{label_x:.1f}" y="{cy - 1:.1f}" text-anchor="end" font-size="10" fill="#334155">{esc(line1)}</text>'
            )
            parts.append(
                f'<text x="{label_x:.1f}" y="{cy + 10.5:.1f}" text-anchor="end" font-size="10" fill="#334155">{esc(line2)}</text>'
            )
        else:
            parts.append(
                f'<text x="{label_x:.1f}" y="{cy + 3.5:.1f}" text-anchor="end" font-size="10" fill="#334155">{esc(line1)}</text>'
            )
        val = float(it.get("value") or 0.0)
        width_px = max(2.0, abs(val) / max_abs * max_half)
        x0 = zero_x if val >= 0 else zero_x - width_px
        color = it.get("color") or (BLUE if val >= 0 else RED)
        parts.append(
            f'<rect x="{x0:.1f}" y="{cy - bar_h / 2:.1f}" width="{width_px:.1f}" height="{bar_h:.1f}" rx="3" fill="{color}"/>'
        )
        display = str(it.get("display") or f"{val:+.1f}pp")
        anchor = "start" if val >= 0 else "end"
        tx = (zero_x + width_px + 6) if val >= 0 else (zero_x - width_px - 6)
        parts.append(
            f'<text x="{tx:.1f}" y="{cy + 3.5:.1f}" text-anchor="{anchor}" font-size="10" font-weight="700" fill="{NAVY}">{esc(display)}</text>'
        )
    spec = {
        "kind": "bar",
        "title": title,
        "categories": [str(it.get("label")) for it in rows],
        "series": [
            {
                "name": "Δ share (pp)",
                "values": [round(float(it.get("value") or 0.0), 2) for it in rows],
                "color": BLUE.lstrip("#"),
                "point_labels": [str(it.get("display") or "") for it in rows],
            }
        ],
        "show_data_labels": True,
        "legend": False,
    }
    return (
        f'<svg viewBox="0 0 {width} {height}" class="exco-svg-chart" role="img" '
        f'preserveAspectRatio="xMidYMid meet" {chart_spec_attr(spec)}>'
        f"<title>{esc(title)}</title>{''.join(parts)}</svg>"
    )


def pl_yoy_svg(data: dict) -> str:
    trend = data.get("monthly_trend") or []
    prior_map = prior_year_map(data)
    if not trend or not prior_map:
        return _empty_svg("Prior-year P&L detail unavailable")
    cur = trend[-1]
    cur_short = short_month(cur.get("month"))
    py = prior_map.get(cur_short)
    if not py or "gross_profit" not in py or "ebitda" not in py:
        return _empty_svg("Prior-year P&L detail unavailable")
    prior_ytd = prior_year_ytd_records(data)
    if not prior_ytd:
        return _empty_svg("Prior-year P&L detail unavailable")
    ytd25_rev = sum(float(m.get("revenue") or 0.0) for m in prior_ytd)
    ytd26_rev = sum(float(m.get("revenue") or 0.0) for m in trend)
    ytd25_gp = sum(float(m.get("gross_profit") or 0.0) for m in prior_ytd)
    ytd26_gp = sum(float(m.get("gross_profit") or 0.0) for m in trend)
    ytd25_eb = sum(float(m.get("ebitda") or 0.0) for m in prior_ytd)
    ytd26_eb = sum(float(m.get("ebitda") or 0.0) for m in trend)
    cats = [
        f"Rev {cur_short}",
        "Rev YTD",
        f"GP {cur_short}",
        "GP YTD",
        f"EBITDA {cur_short}",
        "EBITDA YTD",
    ]
    v25 = [
        float(py.get("revenue") or 0.0),
        ytd25_rev,
        float(py.get("gross_profit") or 0.0),
        ytd25_gp,
        float(py.get("ebitda") or 0.0),
        ytd25_eb,
    ]
    v26 = [
        float(cur.get("revenue") or 0.0),
        ytd26_rev,
        float(cur.get("gross_profit") or 0.0),
        ytd26_gp,
        float(cur.get("ebitda") or 0.0),
        ytd26_eb,
    ]
    series = [
        {
            "name": "2025 ($M)",
            "values": [round(v / 1e6, 2) for v in v25],
            "labels": [fmt_m(v) for v in v25],
            "color": SLATE,
        },
        {
            "name": "2026 ($M)",
            "values": [round(v / 1e6, 2) for v in v26],
            "labels": [fmt_m(v) for v in v26],
            "color": BLUE,
        },
    ]
    spec = {
        "kind": "column",
        "title": f"P&L YoY — {cur_short} and YTD 2025 vs 2026 ($M)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0.00"M"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=700,
        height=386,
        tick_fmt=lambda v: _money_axis_label(v, "M", 1),
        title="P&L YoY comparison",
        label_font_size=8.5,
    )


def opex_yoy_svg(data: dict) -> str:
    opex = data.get("opex_deep_dive") or {}
    s26 = opex.get("series_2026") or []
    s25 = opex.get("series_2025") or []
    if not s26:
        return _empty_svg("OPEX monthly data unavailable")
    prior = {short_month(m.get("month")): m for m in s25}
    cats = [short_month(m.get("month")) for m in s26]
    if not all(cat in prior for cat in cats):
        return _empty_svg("Prior-year OPEX monthly data unavailable")
    v25 = [
        round(float(prior[cat].get("total_opex") or 0.0) / 1000.0, 1) for cat in cats
    ]
    v26 = [round(float(m.get("total_opex") or 0.0) / 1000.0, 1) for m in s26]
    l25 = [fmt_k(prior[cat].get("total_opex")) for cat in cats]
    l26 = [fmt_k(m.get("total_opex")) for m in s26]
    series = [
        {"name": "2025 OPEX ($K)", "values": v25, "labels": l25, "color": SLATE},
        {"name": "2026 OPEX ($K)", "values": v26, "labels": l26, "color": AMBER},
    ]
    spec = {
        "kind": "column",
        "title": "Total OPEX by month — 2025 vs 2026 ($K)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0"K"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=700,
        height=340,
        tick_fmt=lambda v: f"${v:,.0f}K",
        title="Total OPEX by month 2025 vs 2026",
        label_font_size=7.5,
    )


def cogs_yoy_svg(data: dict) -> str:
    rows = data.get("cogs_monthly") or []
    if not rows or not all(
        "direct_labor_2025" in m and "factory_oh_2025" in m for m in rows
    ):
        return _empty_svg("Prior-year monthly COGS detail unavailable")
    cats = [short_month(m.get("month")) for m in rows]
    v25 = [
        round(
            (
                float(m.get("direct_labor_2025") or 0.0)
                + float(m.get("factory_oh_2025") or 0.0)
            )
            / 1000.0,
            1,
        )
        for m in rows
    ]
    v26 = [
        round(
            (float(m.get("direct_labor") or 0.0) + float(m.get("factory_oh") or 0.0))
            / 1000.0,
            1,
        )
        for m in rows
    ]
    l25 = [
        fmt_k(
            float(m.get("direct_labor_2025") or 0.0)
            + float(m.get("factory_oh_2025") or 0.0)
        )
        for m in rows
    ]
    l26 = [
        fmt_k(float(m.get("direct_labor") or 0.0) + float(m.get("factory_oh") or 0.0))
        for m in rows
    ]
    series = [
        {"name": "2025 DL + OH ($K)", "values": v25, "labels": l25, "color": SLATE},
        {"name": "2026 DL + OH ($K)", "values": v26, "labels": l26, "color": BLUE},
    ]
    spec = {
        "kind": "column",
        "title": "Direct Labor + Factory OH by month — 2025 vs 2026 ($K)",
        "categories": cats,
        "series": [
            {
                "name": s["name"],
                "values": s["values"],
                "color": s["color"].lstrip("#"),
                "point_labels": s["labels"],
            }
            for s in series
        ],
        "show_data_labels": True,
        "data_label_size": 8,
        "value_format": '$#,##0"K"',
        "legend": True,
    }
    return _column_svg(
        cats,
        series,
        spec,
        width=1160,
        height=360,
        tick_fmt=lambda v: _money_axis_label(v, "K", 0),
        title="Monthly Direct Labor and Factory OH 2025 vs 2026",
        label_font_size=8.0,
    )
