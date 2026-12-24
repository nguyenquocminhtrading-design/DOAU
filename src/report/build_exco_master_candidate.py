from __future__ import annotations

import copy
import html
import json
from pathlib import Path

from lxml import etree


ROOT = Path(__file__).resolve().parents[2]
SOURCE_HTML = ROOT / "04_reports" / "2026-11" / "DOAU_Exco_Report_2026-11_ghost_fixed.html"
DATA_JSON = ROOT / "03_audit_check" / "2026-11" / "extracted_data.json"
OUTPUT_HTML = ROOT / "04_reports" / "2026-11" / "DOAU_Exco_Report_2026-11_master_candidate.html"
OUTPUT_PPTX = ROOT / "04_reports" / "2026-11" / "DOAU_Exco_Report_2026-11_master_candidate.pptx"

MASTER_CSS = """
<style id="master-candidate-css">
.master-candidate .exco-header {
  background: #1E3A5F !important;
  border-bottom: 2px solid #93C5FD;
}
.master-candidate .exco-header-title {
  color: #FFFFFF !important;
  font-size: 26px !important;
  font-weight: 700 !important;
  letter-spacing: -0.2px;
}
.master-candidate .exco-header-sub,
.master-candidate .exco-slide-num {
  color: #DBEAFE !important;
}
.master-candidate .exco-body {
  padding: 26px 48px 30px !important;
  background: #F8FAFC;
}
.master-candidate .exco-card {
  border: 1px solid #C8D9EA !important;
  border-radius: 12px !important;
  background: #FFFFFF !important;
  box-shadow: 0 8px 22px rgba(30, 58, 95, 0.08);
}
.master-candidate .card-heading {
  color: #1E3A5F !important;
  font-size: 18px !important;
  border-bottom: 1px solid #D9E6F2;
  padding-bottom: 8px;
}
.master-candidate .exco-table {
  font-size: 12px !important;
}
.master-candidate .exco-table th {
  background: #1E3A5F !important;
  color: #FFFFFF !important;
}
.master-candidate .exco-bullets {
  font-size: 14px !important;
  line-height: 1.45 !important;
}
.master-candidate .kpi-banner {
  background: #EBF2F9 !important;
  border: 1px solid #B8CCE4 !important;
  border-radius: 10px;
}
.master-candidate .master-kpi-card {
  min-height: 118px;
  display: flex;
  flex-direction: column;
  justify-content: center;
  text-align: center;
}
.master-candidate .master-kpi-value {
  color: #1E3A5F;
  font-size: 30px;
  font-weight: 700;
  line-height: 1.15;
}
.master-candidate .master-kpi-label {
  color: #475569;
  font-size: 14px;
  margin-top: 8px;
}
.master-candidate .master-confirm {
  color: #B45309;
  font-weight: 700;
}
.master-candidate .master-grid-4 {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 18px;
  margin-top: 18px;
}
.master-candidate .master-grid-2 {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 18px;
}
.master-candidate .master-action-table td:first-child {
  font-weight: 700;
  color: #1E3A5F;
}
.master-candidate .master-footnote {
  color: #64748B;
  font-size: 11px;
  line-height: 1.35;
  margin-top: 10px;
}
.master-candidate .cover-chip {
  position: absolute;
  width: 235px;
  height: 72px;
  padding: 12px 16px;
  border: 1px solid rgba(147, 197, 253, 0.75);
  border-radius: 10px;
  background: rgba(255, 255, 255, 0.10);
  color: #FFFFFF;
  font-size: 20px;
  font-weight: 700;
  text-align: center;
  line-height: 1.25;
}
.master-candidate.cover-slide .cover-content {
  position: static !important;
}
.master-candidate.cover-slide .cover-title {
  position: absolute;
  left: 80px;
  top: 370px;
  width: 660px;
}
.master-candidate .cover-chip-1 { left: 192px; top: 492px; }
.master-candidate .cover-chip-2 { left: 522px; top: 492px; }
.master-candidate .cover-chip-3 { left: 852px; top: 492px; }
.master-candidate .cover-period-main {
  position: absolute;
  top: 430px !important;
  left: 0 !important;
  width: 1280px !important;
  text-align: center !important;
}
.master-candidate .master-toc {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 18px;
  padding: 18px 0;
}
.master-candidate .master-toc .agenda-group {
  min-height: 92px;
  padding: 18px 22px;
  border: 1px solid #C8D9EA;
  border-radius: 12px;
  background: #FFFFFF;
  box-shadow: 0 6px 18px rgba(30, 58, 95, 0.07);
}
.master-candidate .master-toc .agenda-main {
  color: #1E3A5F;
  font-size: 19px;
  font-weight: 700;
}
.master-candidate .master-toc .agenda-sub {
  color: #475569;
  font-size: 14px;
  margin-top: 8px;
}
</style>
"""


def _html_parser() -> etree.HTMLParser:
    return etree.HTMLParser(remove_blank_text=False)


def _parse_fragment(fragment: str) -> etree._Element:
    wrapped = etree.fromstring(f"<div>{fragment}</div>", parser=_html_parser())
    return wrapped.xpath("//div")[0]


def _parse_fragment_element(fragment: str) -> etree._Element:
    wrapper = _parse_fragment(fragment)
    return list(wrapper)[0]


def _append_fragment(parent: etree._Element, fragment: str) -> None:
    wrapper = _parse_fragment(fragment)
    for child in list(wrapper):
        parent.append(copy.deepcopy(child))


def _set_text(element: etree._Element, text: str) -> None:
    for child in list(element):
        element.remove(child)
    element.text = text


def _replace_body(slide: etree._Element, body_html: str, body_class: str = "exco-body") -> None:
    bodies = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-body ")]')
    if bodies:
        body = bodies[0]
        body.set("class", body_class)
        for child in list(body):
            body.remove(child)
    else:
        headers = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-header ")]')
        header = headers[0] if headers else None
        for child in list(slide):
            if child is not header:
                slide.remove(child)
        if header is not None:
            for node in [header, *header.xpath(".//*")]:
                if "style" in node.attrib:
                    del node.attrib["style"]
        body = etree.SubElement(slide, "div", {"class": body_class})
    _append_fragment(body, body_html)


def _replace_element(slide: etree._Element, selector: str, fragment: str) -> None:
    element = slide.xpath(selector)[0]
    parent = element.getparent()
    replacement = _parse_fragment_element(fragment)
    parent.replace(element, replacement)


def _set_header(slide: etree._Element, title: str, subtitle: str, slide_num: int) -> None:
    title_node = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-header-title ")][1]')[0]
    subtitle_node = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-header-sub ")][1]')[0]
    num_node = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-slide-num ")][1]')[0]
    _set_text(title_node, title)
    _set_text(subtitle_node, subtitle)
    _set_text(num_node, f"Currency: USD ($) | {slide_num} / 16")


def _clone_header(source_slide: etree._Element) -> etree._Element:
    header = copy.deepcopy(source_slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-header ")][1]')[0])
    logo = header.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-logo-svg ")][1]')
    if logo:
        logo[0].set("class", "exco-logo-svg exco-logo")
    return header


def _make_slide(source_header: etree._Element, title: str, subtitle: str, slide_num: int, body_html: str, body_class: str = "exco-body") -> etree._Element:
    slide = etree.Element("div", {"class": "exco-slide-container master-candidate"})
    slide.append(copy.deepcopy(source_header))
    _set_header(slide, title, subtitle, slide_num)
    body = etree.Element("div", {"class": body_class})
    _append_fragment(body, body_html)
    slide.append(body)
    return slide


def _fmt_k(value: float) -> str:
    value = float(value or 0)
    if value < 0:
        return f"(${abs(value) / 1000:.0f}K)"
    return f"${value / 1000:.0f}K"


def _fmt_m(value: float) -> str:
    value = float(value or 0)
    if value < 0:
        return f"(${abs(value) / 1_000_000:.2f}M)"
    return f"${value / 1_000_000:.2f}M"


def _fmt_pct(value: float) -> str:
    return f"{float(value or 0) * 100:.1f}%"


def _fmt_money(value: float) -> str:
    return _fmt_m(value) if abs(float(value or 0)) >= 1_000_000 else _fmt_k(value)


def _safe(value: object) -> str:
    return html.escape(str(value))


def _chart_spec_attr(spec: dict) -> str:
    return f'data-chart-spec="{_safe(json.dumps(spec, separators=(",", ":")))}"'


def _hbar_svg(items: list[dict], title: str) -> str:
    if not items:
        return '<svg viewBox="0 0 540 300" class="exco-svg-hbar"></svg>'
    maximum = max(float(item["value"]) for item in items) or 1
    rows = []
    for index, item in enumerate(items):
        y = 30 + index * 34
        width = float(item["value"]) / maximum * 195
        raw_lbl = str(item["label"])
        short_lbl = raw_lbl if len(raw_lbl) <= 30 else raw_lbl[:29] + "…"
        rows.append(
            f'<text x="0" y="{y + 15}" font-size="11" fill="#334155">{_safe(short_lbl)}</text>'
            f'<rect x="215" y="{y}" width="{width:.1f}" height="22" rx="4" fill="#2B5B84"/>'
            f'<text x="534" y="{y + 15}" text-anchor="end" font-size="11" font-weight="700" fill="#1E3A5F">'
            f'{_safe(item["display"])}</text>'
        )
    spec = {
        "kind": "bar",
        "title": title,
        "categories": [str(item["label"]) for item in items],
        "series": [
            {
                "name": "Sales ($K)",
                "values": [round(float(item["value"]) / 1000.0, 1) for item in items],
                "color": "2B5B84",
            }
        ],
        "value_format": '$#,##0"K"',
        "show_data_labels": True,
        "reverse_categories": True,
        "point_labels": [str(item["display"]) for item in items],
    }
    return (
        f'<svg viewBox="0 0 540 300" class="exco-svg-hbar" role="img" {_chart_spec_attr(spec)}>'
        f'<title>{_safe(title)}</title>' + "".join(rows) + "</svg>"
    )


def _quarterly_svg(data: dict) -> str:
    monthly = data["monthly_trend"]
    q1 = data["quarterly_summary"][0]
    q2 = data["quarterly_summary"][1]
    q3 = data["quarterly_summary"][2]
    q4_rev = monthly[-2]["revenue"] + monthly[-1]["revenue"]
    q4_ebitda = monthly[-2]["ebitda"] + monthly[-1]["ebitda"]
    values = [
        ("Q1", q1["revenue"], q1["ebitda"]),
        ("Q2", q2["revenue"], q2["ebitda"]),
        ("Q3", q3["revenue"], q3["ebitda"]),
        ("Q4 QTD", q4_rev, q4_ebitda),
    ]
    maximum = max(item[1] for item in values) or 1
    bars = []
    for index, (label, revenue, ebitda) in enumerate(values):
        x = 75 + index * 155
        height = revenue / maximum * 220
        y = 300 - height
        bars.append(
            f'<rect x="{x}" y="{y:.1f}" width="72" height="{height:.1f}" rx="5" fill="#2B5B84"/>'
            f'<text x="{x + 36}" y="{y - 9:.1f}" text-anchor="middle" font-size="11" font-weight="700" fill="#1E3A5F">{_fmt_m(revenue)}</text>'
            f'<text x="{x + 36}" y="326" text-anchor="middle" font-size="11" fill="#334155">{label}</text>'
            f'<text x="{x + 36}" y="345" text-anchor="middle" font-size="10" fill="#991B1B">EBITDA {_fmt_k(ebitda)}</text>'
        )
    spec = {
        "kind": "column",
        "title": "Quarterly Revenue ($M)",
        "categories": [f"{label}\nEBITDA {_fmt_k(ebitda)}" for label, _, ebitda in values],
        "series": [
            {
                "name": "Revenue ($M)",
                "values": [round(float(revenue) / 1_000_000.0, 2) for _, revenue, _ in values],
                "color": "2B5B84",
            }
        ],
        "value_format": '$#,##0.00"M"',
        "show_data_labels": True,
        "point_labels": [_fmt_m(revenue) for _, revenue, _ in values],
    }
    return (
        f'<svg viewBox="0 0 700 370" class="exco-svg-chart" role="img" {_chart_spec_attr(spec)}>'
        '<title>Quarterly revenue and EBITDA</title>'
        '<line x1="35" y1="300" x2="660" y2="300" stroke="#CBD5E1" stroke-width="2"/>'
        + "".join(bars)
        + "</svg>"
    )


def _waterfall_svg(data: dict) -> str:
    cur = data["monthly_trend"][-1]
    revenue = float(cur["revenue"])
    cogs = float(cur["cogs"])
    gp = float(cur["gross_profit"])
    sga = float(cur["total_opex"])
    interest = float(cur["interest"])
    net = float(cur["net_operating_income"])
    da_int = float(cur["ebitda"]) - net
    ebitda = float(cur["ebitda"])
    steps = [
        {"label": "Revenue", "value": revenue, "type": "total", "start": 0.0, "end": revenue, "display": _fmt_m(revenue)},
        {"label": "COGS", "value": -cogs, "type": "delta", "start": revenue, "end": gp, "display": _fmt_m(-cogs)},
        {"label": "GP", "value": gp, "type": "total", "start": 0.0, "end": gp, "display": _fmt_k(gp)},
        {"label": "SG&A", "value": -sga, "type": "delta", "start": gp, "end": gp - sga, "display": _fmt_k(-sga)},
        {"label": "Interest", "value": -interest, "type": "delta", "start": gp - sga, "end": net, "display": _fmt_k(-interest)},
        {"label": "Operating", "value": net, "type": "total", "start": 0.0, "end": net, "display": _fmt_k(net)},
        {"label": "Int & D&A", "value": da_int, "type": "delta", "start": net, "end": ebitda, "display": _fmt_k(da_int)},
        {"label": "EBITDA", "value": ebitda, "type": "total", "start": 0.0, "end": ebitda, "display": _fmt_k(ebitda)},
    ]
    all_pts = [0.0] + [s["start"] for s in steps] + [s["end"] for s in steps]
    y_max = max(all_pts)
    y_min = min(all_pts)
    span = (y_max - y_min) or 1.0
    plot_top, plot_bottom = 35.0, 255.0
    plot_h = plot_bottom - plot_top

    def y_px(val: float) -> float:
        return plot_top + (y_max - val) / span * plot_h

    zero_y = y_px(0.0)
    bars = []
    for index, step in enumerate(steps):
        x = 28 + index * 82
        y1, y2 = y_px(step["start"]), y_px(step["end"])
        top_y = min(y1, y2)
        height = max(4.0, abs(y2 - y1))
        if step["type"] == "total":
            color = "#1E3A5F" if step["value"] >= 0 else "#991B1B"
        else:
            color = "#15803D" if step["value"] >= 0 else "#B91C1C"
        label_y = top_y - 7 if step["value"] >= 0 else top_y + height + 12
        bars.append(
            f'<rect x="{x}" y="{top_y:.1f}" width="58" height="{height:.1f}" rx="4" fill="{color}"/>'
            f'<text x="{x + 29}" y="{label_y:.1f}" text-anchor="middle" font-size="10" font-weight="700" fill="#1E3A5F">{_safe(step["display"])}</text>'
            f'<text x="{x + 29}" y="282" text-anchor="middle" font-size="9" fill="#334155">{_safe(step["label"])}</text>'
        )
    spec = {
        "kind": "waterfall",
        "title": "Nov 2026 P&L Waterfall",
        "steps": steps,
        "footnote": "Bridge: GP - SG&A - Interest = Operating Income; Operating + Int & D&A = EBITDA.",
    }
    return (
        f'<svg viewBox="0 0 700 310" class="exco-svg-chart" role="img" {_chart_spec_attr(spec)}>'
        '<title>November P&L waterfall</title>'
        f'<line x1="25" y1="{zero_y:.1f}" x2="675" y2="{zero_y:.1f}" stroke="#CBD5E1" stroke-width="1.5"/>'
        + "".join(bars)
        + '<text x="25" y="302" font-size="10" fill="#64748B">Bridge: GP − SG&amp;A − Interest = Operating Income; Operating + Int &amp; D&amp;A = EBITDA.</text>'
        + "</svg>"
    )


def _replace_table_rows(table: etree._Element, rows: list[list[str]]) -> None:
    tbody = table.xpath(".//tbody")[0]
    for child in list(tbody):
        tbody.remove(child)
    for row_values in rows:
        row = etree.SubElement(tbody, "tr")
        for value in row_values:
            cell = etree.SubElement(row, "td")
            cell.text = value


def _replace_bullets(slide: etree._Element, bullets: list[str]) -> None:
    ul = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-bullets ")][1]')[0]
    for child in list(ul):
        ul.remove(child)
    for bullet in bullets:
        li = etree.SubElement(ul, "li")
        _append_fragment(li, bullet)


def _patch_cover(slide: etree._Element, data: dict) -> None:
    cur = data["monthly_trend"][-1]
    current = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " cover-period ")][1]')
    if current:
        current[0].set("class", "cover-period cover-period-main")
    content = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " cover-content ")][1]')[0]
    for index, text in enumerate([
        f"Revenue {_fmt_m(cur['revenue'])} | +91.4% MoM",
        f"GM {_fmt_pct(cur['gm_pct'])}",
        f"YTD EBITDA {_fmt_money(sum(m['ebitda'] for m in data['monthly_trend']))}",
    ], start=1):
        chip = etree.Element("div", {"class": f"cover-period cover-chip cover-chip-{index}"})
        chip.text = text
        content.append(chip)


def _patch_slide_3(slide: etree._Element) -> None:
    _set_header(slide, "Nov revenue +91.4% MoM; GM -2.8%, YTD EBITDA ($1.57M)",
                "Executive Summary | Source figures preserved; target/budget remains to be confirmed", 3)
    _replace_bullets(slide, [
        "<strong>Top-line:</strong> Nov revenue hit <strong>$2.60M</strong> (+91.4% MoM), but YTD sales remain <strong>-17.9%</strong> YoY.",
        "<strong>Margin:</strong> Nov GM improved to <strong>-2.8%</strong>, but YTD GM remains <strong>-4.8%</strong>; reprice negative-GM SKUs.",
        "<strong>Liquidity:</strong> Cash <strong>$663K</strong>, NWC <strong>$3.34M</strong>, and Current Ratio <strong>1.90x</strong>; cash conversion remains the priority.",
    ])


def _patch_slide_4(slide: etree._Element, data: dict) -> None:
    _set_header(slide, "Revenue scaled since Q1, but gross margin stayed negative in every quarter",
                "2026 Quarterly Revenue vs. EBITDA | Q4 QTD = Oct–Nov 2026", 4)
    _replace_element(slide, './/*[contains(concat(" ", normalize-space(@class), " "), " exco-svg-chart ")][1]', _quarterly_svg(data))


def _monthly_yoy_svg(data: dict) -> str:
    monthly = data["monthly_trend"]
    rev25_by_m = {m["month"].split()[0]: float(m["revenue"]) for m in data.get("monthly_trend_2025", [])}
    has_25 = len(rev25_by_m) > 0
    vals_26 = [float(m["revenue"]) for m in monthly]
    vals_25 = [rev25_by_m.get(m["month"].split()[0], 0.0) for m in monthly] if has_25 else []
    maximum = max(vals_26 + vals_25) or 1.0
    plot_top, plot_bottom = 44.0, 168.0
    plot_h = plot_bottom - plot_top
    bars = []
    for idx, m in enumerate(monthly):
        m_short = m["month"].split()[0]
        v26 = vals_26[idx]
        cx = 56 + idx * 74
        if has_25:
            v25 = vals_25[idx]
            h25 = v25 / maximum * plot_h
            h26 = v26 / maximum * plot_h
            y25 = plot_bottom - h25
            y26 = plot_bottom - h26
            lbl26 = _fmt_m(v26) if v26 >= 1_000_000 else _fmt_k(v26)
            bars.append(
                f'<rect x="{cx - 22}" y="{y25:.1f}" width="20" height="{max(2.0, h25):.1f}" rx="2" fill="#94A3B8"/>'
                f'<rect x="{cx + 1}" y="{y26:.1f}" width="20" height="{max(2.0, h26):.1f}" rx="2" fill="#B91C1C"/>'
                f'<text x="{cx + 11}" y="{y26 - 6:.1f}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#1E3A5F">{lbl26}</text>'
                f'<text x="{cx}" y="184" text-anchor="middle" font-size="10" fill="#334155">{m_short}</text>'
            )
        else:
            h26 = v26 / maximum * plot_h
            y26 = plot_bottom - h26
            lbl26 = _fmt_m(v26) if v26 >= 1_000_000 else _fmt_k(v26)
            bars.append(
                f'<rect x="{cx - 12}" y="{y26:.1f}" width="24" height="{max(2.0, h26):.1f}" rx="2" fill="#B91C1C"/>'
                f'<text x="{cx}" y="{y26 - 6:.1f}" text-anchor="middle" font-size="10" font-weight="700" fill="#1E3A5F">{lbl26}</text>'
                f'<text x="{cx}" y="184" text-anchor="middle" font-size="10" fill="#334155">{m_short}</text>'
            )
    legend = (
        '<rect x="705" y="4" width="12" height="12" rx="2" fill="#94A3B8"/>'
        '<text x="722" y="14" font-size="11" fill="#475569">2025</text>'
        '<rect x="768" y="4" width="12" height="12" rx="2" fill="#B91C1C"/>'
        '<text x="785" y="14" font-size="11" font-weight="700" fill="#1E3A5F">2026</text>'
    ) if has_25 else (
        '<rect x="768" y="4" width="12" height="12" rx="2" fill="#B91C1C"/>'
        '<text x="785" y="14" font-size="11" font-weight="700" fill="#1E3A5F">2026</text>'
    )
    series = []
    if has_25:
        series.append({"name": "2025 Revenue ($M)", "values": [round(v / 1_000_000.0, 2) for v in vals_25], "color": "94A3B8"})
    series.append({"name": "2026 Revenue ($M)", "values": [round(v / 1_000_000.0, 2) for v in vals_26], "color": "B91C1C"})
    spec = {
        "kind": "column",
        "title": "Monthly Revenue Trajectory ($M)",
        "categories": [m["month"].split()[0] for m in monthly],
        "series": series,
        "value_format": '$#,##0.00"M"',
        "show_data_labels": not has_25,
    }
    return (
        f'<svg viewBox="0 0 869 195" class="exco-svg-chart" role="img" {_chart_spec_attr(spec)}>'
        '<title>Monthly Revenue Trajectory</title>'
        + legend
        + f'<line x1="25" y1="{plot_bottom:.1f}" x2="845" y2="{plot_bottom:.1f}" stroke="#CBD5E1" stroke-width="1.5"/>'
        + "".join(bars)
        + "</svg>"
    )


def _patch_slide_6(slide: etree._Element, data: dict) -> None:
    _set_header(slide, "Nov rebounded +91.4% MoM, yet YTD sales remain 17.9% below 2025",
                "Sales Performance | Monthly and YTD trajectory", 6)
    _replace_element(slide, './/*[contains(concat(" ", normalize-space(@class), " "), " exco-svg-chart ")][1]', _monthly_yoy_svg(data))


def _patch_sales_header(slide: etree._Element, kind: str) -> None:
    if kind == "top_items":
        _set_header(slide, "Top SKU = 34.5% of tracked sales at only 1.7% GM",
                    "Sales by SKU | Source denominator remains to be confirmed", 7)
    else:
        _set_header(slide, "Two accounts = 82.3% of wholesale revenue; Wal-Mart earns only 3.3% GM",
                    "Sales by Customer | Wholesale basis remains to be confirmed", 8)


def _patch_sales_chart(slide: etree._Element, data: dict, key: str) -> None:
    items = data[key][:8]
    total = data["total_item_sales" if key == "top_items" else "total_sales_cust"]
    chart_items = [
        {
            "label": item["name"],
            "value": float(item["sales"]),
            "display": f"{_fmt_k(item['sales'])} ({item['sales'] / total * 100:.1f}%)",
        }
        for item in items
    ]
    title = "Top SKU sales" if key == "top_items" else "Top customer sales"
    _replace_element(slide, './/*[contains(concat(" ", normalize-space(@class), " "), " exco-svg-hbar ")][1]', _hbar_svg(chart_items, title))


def _patch_slide_10(slide: etree._Element, data: dict) -> None:
    _set_header(slide, "SG&A is under control; the gap is COGS exceeding revenue",
                "Monthly & YTD P&L | Source bridge gap remains to be confirmed", 9)
    headings = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " card-heading ")]')
    if len(headings) > 1:
        _set_text(headings[1], "Nov 2026 P&L Waterfall")
    _replace_element(slide, './/*[contains(concat(" ", normalize-space(@class), " "), " exco-svg-chart ")][1]', _waterfall_svg(data))


def _patch_slide_11(slide: etree._Element, data: dict) -> None:
    _set_header(slide, "Payroll is 35% of OPEX and fell YoY; bad debt is flat at $11K",
                "COGS Structure & OPEX Deep-Dive | Nov 2025 vs Nov 2026", 10)
    body_html = """
    <div class="col-stack">
      <div class="exco-card">
        <div class="card-heading">Nov 2025 vs Nov 2026 OPEX</div>
        <table class="exco-table compact-table">
          <thead><tr><th>Expense</th><th>Nov 2025</th><th>Nov 2026</th><th>Change</th></tr></thead>
          <tbody>{opex_rows}</tbody>
        </table>
      </div>
      <div class="exco-card">
        <div class="card-heading">Top OPEX Cost Drivers (Nov 2026)</div>
        <table class="exco-table compact-table">
          <thead><tr><th>Expense Line</th><th>Nov 2026</th><th>% of OPEX</th></tr></thead>
          <tbody>{driver_rows}</tbody>
        </table>
      </div>
    </div>
    <div class="col-stack">
      <div class="exco-card">
        <div class="card-heading">COGS Structure (YTD 2025 vs 2026)</div>
        <table class="exco-table compact-table">
          <thead><tr><th>COGS line</th><th>YTD 2025</th><th>YTD 2026</th></tr></thead>
          <tbody>{cogs_rows}</tbody>
        </table>
      </div>
      <div class="exco-card">
        <div class="card-heading">Internal FA Analysis</div>
        <ul class="exco-bullets">
          <li><strong>Payroll:</strong> Nov 2026 payroll fell vs Nov 2025, but bad debt remained flat.</li>
          <li><strong>Collection link:</strong> $642K of AR is 61+ days overdue; align collection actions with OPEX discipline.</li>
        </ul>
      </div>
    </div>
    """
    opex_2025 = data["opex_deep_dive"]["series_2025"][-2]
    opex_2026 = data["opex_deep_dive"]["series_2026"][-1]
    opex_rows = "".join(
        f"<tr><td>{name}</td><td>{_fmt_k(v25)}</td><td>{_fmt_k(v26)}</td><td>{_fmt_k(v26-v25)}</td></tr>"
        for name, v25, v26 in [
            ("Admin", opex_2025["admin_exp"], opex_2026["admin_exp"]),
            ("Sales", opex_2025["sales_exp"], opex_2026["sales_exp"]),
            ("Total", opex_2025["total_opex"], opex_2026["total_opex"]),
        ]
    )
    drivers = sorted(data["opex_deep_dive"]["top_drivers"], key=lambda item: float(item["nov"]), reverse=True)
    total_opex = data["monthly_trend"][-1]["total_opex"]
    driver_rows = "".join(
        f"<tr><td>{_safe(item['name'])}</td><td>{_fmt_k(item['nov'])}</td><td>{item['nov']/total_opex*100:.1f}%</td></tr>"
        for item in drivers
    )
    ytd = data["ytd_summary"]
    cogs_rows = "".join(
        f"<tr><td>{name}</td><td>{_fmt_k(v25)}</td><td>{_fmt_k(v26)}</td></tr>"
        for name, v25, v26 in [
            ("Total COGS", ytd["cogs_ytd25"], ytd["cogs_ytd26"]),
            ("Direct Labor", ytd["direct_labor_ytd25"], ytd["direct_labor_ytd26"]),
            ("Factory OH", ytd["factory_oh_ytd25"], ytd["factory_oh_ytd26"]),
        ]
    )
    _replace_body(slide, body_html.format(opex_rows=opex_rows, driver_rows=driver_rows, cogs_rows=cogs_rows), "exco-body two-col")


def _patch_inventory(slide: etree._Element, data: dict) -> None:
    _set_header(slide, "$2.80M inventory, 57% raw nuts: liquidate 120+ day slow movers",
                "Inventory Valuation & Optimization | Other / WIP / Reserve reconciled", 11)
    inv = data["inventory_breakdown"]
    table = slide.xpath('.//table')[0]
    rows = [
        ["Raw Nuts", _fmt_k(inv["raw_nuts"]), _fmt_pct(inv["raw_nuts"] / inv["bs_total_inventory"])],
        ["Raw Ingredients", _fmt_k(inv["raw_ingredients"]), _fmt_pct(inv["raw_ingredients"] / inv["bs_total_inventory"])],
        ["Raw Fruits", _fmt_k(inv["raw_fruits"]), _fmt_pct(inv["raw_fruits"] / inv["bs_total_inventory"])],
        ["Packaging", _fmt_k(inv["packaging"]), _fmt_pct(inv["packaging"] / inv["bs_total_inventory"])],
        ["Finished Goods Bulk", _fmt_k(inv["finished_goods_bulk"]), _fmt_pct(inv["finished_goods_bulk"] / inv["bs_total_inventory"])],
        ["Finished Goods Pack", _fmt_k(inv["finished_goods_pack"]), _fmt_pct(inv["finished_goods_pack"] / inv["bs_total_inventory"])],
        ["Other / WIP / Reserve", _fmt_k(inv["bs_total_inventory"] - sum(inv[k] for k in ("raw_nuts", "raw_ingredients", "raw_fruits", "packaging", "finished_goods_bulk", "finished_goods_pack"))), _fmt_pct((inv["bs_total_inventory"] - sum(inv[k] for k in ("raw_nuts", "raw_ingredients", "raw_fruits", "packaging", "finished_goods_bulk", "finished_goods_pack"))) / inv["bs_total_inventory"])],
        ["Total", _fmt_m(inv["bs_total_inventory"]), "100.0%"],
    ]
    _replace_table_rows(table, rows)


def _aging_svg(buckets: dict, kind: str) -> str:
    items = [
        ("Current", float(buckets["current"]), float(buckets["current_pct"])),
        ("1–30d", float(buckets["d1_30"]), float(buckets["d1_30_pct"])),
        ("31–60d", float(buckets["d31_60"]), float(buckets["d31_60_pct"])),
        ("61–90d", float(buckets["d61_90"]), float(buckets["d61_90_pct"])),
        (">90d", float(buckets["over90"]), float(buckets["over90_pct"])),
    ]
    all_vals = [0.0] + [v for _, v, _ in items]
    y_max = max(all_vals)
    y_min = min(all_vals)
    span = (y_max - y_min) or 1.0
    plot_top, plot_bottom = 34.0, 232.0
    plot_h = plot_bottom - plot_top

    def y_px(val: float) -> float:
        return plot_top + (y_max - val) / span * plot_h

    zero_y = y_px(0.0)
    bars = []
    for index, (label, val, pct) in enumerate(items):
        x = 34 + index * 98
        y_val = y_px(val)
        top_y = min(zero_y, y_val)
        height = max(4.0, abs(y_val - zero_y))
        color = "#B91C1C" if (val < 0 or (kind == "ar" and label in ("61–90d", ">90d"))) else "#2B5B84"
        val_txt = _fmt_k(val)
        pct_txt = f"({pct * 100:.1f}%)"
        label_y = top_y - 16 if val >= 0 else top_y + height + 13
        bars.append(
            f'<rect x="{x}" y="{top_y:.1f}" width="62" height="{height:.1f}" rx="4" fill="{color}"/>'
            f'<text x="{x + 31}" y="{label_y:.1f}" text-anchor="middle" font-size="10" font-weight="700" fill="#1E3A5F">{_safe(val_txt)}</text>'
            f'<text x="{x + 31}" y="{label_y + 11:.1f}" text-anchor="middle" font-size="9" fill="#475569">{_safe(pct_txt)}</text>'
            f'<text x="{x + 31}" y="294" text-anchor="middle" font-size="10" fill="#334155">{_safe(label)}</text>'
        )
    spec = {
        "kind": "column",
        "title": f"3rd-Party {kind.upper()} Aging ($K)",
        "categories": [label for label, _, _ in items],
        "series": [
            {
                "name": f"{kind.upper()} Balance ($K)",
                "values": [round(val / 1000.0, 1) for _, val, _ in items],
                "color": "2B5B84",
            }
        ],
        "category_colors": [
            "B91C1C" if (val < 0 or (kind == "ar" and label in ("61–90d", ">90d"))) else "2B5B84"
            for label, val, _ in items
        ],
        "value_format": '$#,##0"K"',
        "show_data_labels": True,
        "point_labels": [f"{_fmt_k(val)} ({pct * 100:.1f}%)" for _, val, pct in items],
    }
    return (
        f'<svg viewBox="0 0 540 305" class="exco-svg-chart" role="img" {_chart_spec_attr(spec)}>'
        f'<title>3rd-Party {kind.upper()} Aging</title>'
        f'<line x1="20" y1="{zero_y:.1f}" x2="520" y2="{zero_y:.1f}" stroke="#CBD5E1" stroke-width="1.5"/>'
        + "".join(bars)
        + "</svg>"
    )


def _patch_aging(slide: etree._Element, data: dict, kind: str, slide_num: int) -> None:
    aging = data[f"{kind}_aging"]
    buckets = aging["third_party_buckets"]
    rows = aging["rows"]
    intercompany = ("dof", "dan-d", "dan d", "ddp")
    rows = [row for row in rows if not any(token in str(row.get("name", "")).lower() for token in intercompany)]
    if kind == "ar":
        title = "71% of AR is current/1–30d; $642K is 61+ days overdue"
        subtitle = "AR Aging | Top 5 overdue accounts, Other and Total"
        left_heading = "3rd-Party AR Aging"
        right_heading = "AR Internal FA Commentary & Top 5 AR"
        entity_col = "Customer"
        bullets = [
            "<strong>Concentration:</strong> Current ($952K) + 1–30d ($1.59M) represent 71.4% of net 3rd-party AR.",
            "<strong>Overdue Risk:</strong> $642K (18.1%) sits in 61–90d and &gt;90d buckets—enforce credit holds.",
            "<strong>Action:</strong> Accelerate 1–30d collections to release working capital and reduce DSO.",
        ]
        sorted_rows = sorted(rows, key=lambda row: float(row["d61_90"] + row["over90"]), reverse=True)[:5]
    else:
        title = "53% of AP is current; $750K >90d needs reconciliation"
        subtitle = "AP Aging | Top 5 vendors, Other and Total"
        left_heading = "3rd-Party AP Aging"
        right_heading = "AP Internal FA Commentary & Top 5 AP"
        entity_col = "Vendor"
        bullets = [
            "<strong>Current Payables:</strong> $2.01M (88.8% of net 3rd-party AP; 53% gross) is within vendor terms.",
            "<strong>&gt;90d Balance:</strong> ($750K) credit balance requires reconciliation with key nut suppliers.",
            "<strong>Liquidity Sync:</strong> Align AP payment schedule with 1–30d AR collection inflows.",
        ]
        sorted_rows = sorted(rows, key=lambda row: float(row["total"]), reverse=True)[:5]

    table_rows = [
        [
            _safe(row["name"]),
            _fmt_k(row["current"]),
            _fmt_k(row["d1_30"]),
            _fmt_k(row["d31_60"]),
            _fmt_k(row["d61_90"]),
            _fmt_k(row["over90"]),
            _fmt_k(row["total"]),
        ]
        for row in sorted_rows
    ]
    table_rows.append(["Other", "-", "-", "-", "-", "-", _fmt_k(buckets["total"] - sum(row["total"] for row in sorted_rows))])
    table_rows.append([
        "Total",
        _fmt_k(buckets["current"]),
        _fmt_k(buckets["d1_30"]),
        _fmt_k(buckets["d31_60"]),
        _fmt_k(buckets["d61_90"]),
        _fmt_k(buckets["over90"]),
        _fmt_k(buckets["total"]),
    ])

    rows_html = "".join(
        "<tr>" + "".join(f"<td>{cell}</td>" for cell in row) + "</tr>"
        for row in table_rows
    )
    bullets_html = "".join(f"<li>{b}</li>" for b in bullets)
    total_str = _fmt_m(buckets["total"]) if abs(buckets["total"]) >= 1_000_000 else _fmt_k(buckets["total"])
    body = f"""
    <div class="master-grid-2">
      <div class="exco-card">
        <div class="card-heading">{left_heading}</div>
        <div class="kpi-banner"><span>Total 3rd-Party {kind.upper()}</span><strong>{total_str}</strong></div>
        {_aging_svg(buckets, kind)}
      </div>
      <div class="exco-card">
        <div class="card-heading">{right_heading}</div>
        <ul class="exco-bullets">{bullets_html}</ul>
        <table class="exco-table compact-table">
          <thead>
            <tr><th>{entity_col}</th><th>Current</th><th>1–30d</th><th>31–60d</th><th>61–90d</th><th>&gt;90d</th><th>Total</th></tr>
          </thead>
          <tbody>{rows_html}</tbody>
        </table>
      </div>
    </div>
    """
    slide.set("class", "exco-slide-container master-candidate")
    _replace_body(slide, body)
    _set_header(slide, title, subtitle, slide_num)


def _working_capital_slide(source_header: etree._Element, data: dict) -> etree._Element:
    bs = data["balance_sheet"]
    current_ratio = bs["total_current_assets"] / bs["total_current_liabilities"]
    nwc = bs["total_current_assets"] - bs["total_current_liabilities"]
    body = f"""
    <div class="kpi-banner">
      <span>Cash: <strong>{_fmt_k(bs['cash_and_equiv'])}</strong></span>
      <span class="sep">|</span>
      <span>Net Working Capital: <strong>{_fmt_m(nwc)}</strong></span>
      <span class="sep">|</span>
      <span>Current Ratio: <strong>{current_ratio:.2f}x</strong></span>
    </div>
    <div class="master-grid-4">
      <div class="exco-card master-kpi-card"><div class="card-heading">DSO</div><ul class="exco-bullets"><li class="master-confirm">To be confirmed — definition / period needed</li></ul></div>
      <div class="exco-card master-kpi-card"><div class="card-heading">DIO</div><ul class="exco-bullets"><li class="master-confirm">To be confirmed — definition / period needed</li></ul></div>
      <div class="exco-card master-kpi-card"><div class="card-heading">DPO</div><ul class="exco-bullets"><li class="master-confirm">To be confirmed — definition / period needed</li></ul></div>
      <div class="exco-card master-kpi-card"><div class="card-heading">CCC</div><ul class="exco-bullets"><li class="master-confirm">To be confirmed — definition / period needed</li></ul></div>
    </div>
    <div class="master-footnote">Source: balance sheet as of Nov 2026. DSO/DIO/DPO/CCC are intentionally not published until the finance team confirms definition and period.</div>
    """
    return _make_slide(source_header, "Working capital supports liquidity, but CCC remains to be confirmed",
                      "Liquidity & Cash Conversion | Source-backed balance sheet metrics", 5, body)


def _balance_sheet_slide(source_header: etree._Element, data: dict) -> etree._Element:
    bs = data["balance_sheet"]
    cf = data["cash_flow"]
    body = f"""
    <div class="master-grid-2">
      <div class="exco-card">
        <div class="card-heading">Balance Sheet Snapshot (Nov 2026)</div>
        <table class="exco-table compact-table">
          <thead><tr><th>Metric</th><th>Value</th></tr></thead>
          <tbody>
            <tr><td>Total Assets</td><td>{_fmt_m(bs['total_assets'])}</td></tr>
            <tr><td>Total Liabilities</td><td>{_fmt_m(bs['total_liabilities'])}</td></tr>
            <tr><td>Total Equity</td><td>{_fmt_m(bs['total_equity'])}</td></tr>
            <tr><td>Cash &amp; Equiv.</td><td>{_fmt_k(bs['cash_and_equiv'])}</td></tr>
            <tr><td>Inventory</td><td>{_fmt_m(bs['inventory'])}</td></tr>
            <tr><td>Net AR</td><td>{_fmt_m(bs['ar_net'])}</td></tr>
          </tbody>
        </table>
      </div>
      <div class="exco-card">
        <div class="card-heading">Cash Flow Bridge (YTD 2026)</div>
        <table class="exco-table compact-table">
          <thead><tr><th>Cash Flow Line</th><th>Value</th></tr></thead>
          <tbody>
            <tr><td>Net CFO</td><td>{_fmt_k(cf['net_cfo'])}</td></tr>
            <tr><td>Net CFI</td><td>{_fmt_k(cf['net_cfi'])}</td></tr>
            <tr><td>Net CFF</td><td>{_fmt_k(cf['net_cff'])}</td></tr>
            <tr><td>Net Change in Cash</td><td>{_fmt_k(cf['net_change_cash'])}</td></tr>
            <tr><td>Opening Cash</td><td>{_fmt_k(cf['opening_cash'])}</td></tr>
            <tr><td>Closing Cash</td><td>{_fmt_k(cf['closing_cash'])}</td></tr>
          </tbody>
        </table>
        <ul class="exco-bullets">
          <li><strong>Cash bridge:</strong> CFO is negative; borrowing and equity proceeds offset the gap.</li>
          <li><strong>Reconciliation:</strong> Net change in cash ties to opening + closing cash.</li>
        </ul>
      </div>
    </div>
    <div class="master-footnote">Source: balance sheet and cash flow extract; unaudited; figures may not sum due to rounding.</div>
    """
    return _make_slide(source_header, "Cash bridge is positive, but operating cash remains negative",
                      "Balance Sheet & Cash Flow | Nov 2026 / YTD 2026", 14, body)


def _decisions_slide(source_header: etree._Element) -> etree._Element:
    body = """
    <div class="master-grid-2">
      <div class="exco-card">
        <div class="card-heading">Positive Drivers</div>
        <ul class="exco-bullets">
          <li><strong>Revenue rebound:</strong> Nov revenue improved MoM.</li>
          <li><strong>Liquidity:</strong> Current Ratio remains above 1.50x target.</li>
        </ul>
      </div>
      <div class="exco-card">
        <div class="card-heading">Issues to Resolve</div>
        <ul class="exco-bullets">
          <li><strong>Margin:</strong> COGS exceeds revenue; negative-GM SKUs remain.</li>
          <li><strong>Cash conversion:</strong> AR and inventory remain the priority.</li>
        </ul>
      </div>
    </div>
    <div class="exco-card" style="margin-top:18px">
      <div class="card-heading">Decisions & Actions</div>
      <table class="exco-table compact-table master-action-table">
        <thead><tr><th>Action</th><th>Owner</th><th>Deadline</th><th>$ impact</th></tr></thead>
        <tbody>
          <tr><td>Reprice negative-GM SKUs</td><td>To confirm</td><td>To confirm</td><td>To confirm</td></tr>
          <tr><td>Collect AR 1–30d</td><td>To confirm</td><td>To confirm</td><td>To confirm</td></tr>
          <tr><td>Liquidate 120+ day slow movers</td><td>To confirm</td><td>To confirm</td><td>To confirm</td></tr>
          <tr><td>Reconcile AP &gt;90d</td><td>To confirm</td><td>To confirm</td><td>To confirm</td></tr>
        </tbody>
      </table>
    </div>
    """
    return _make_slide(source_header, "Four actions are required to convert recovery into cash",
                      "Key Takeaways & Decisions | Owners and deadlines require finance confirmation", 15, body)


def _appendix_slide(source_header: etree._Element) -> etree._Element:
    body = """
    <div class="master-grid-2">
      <div class="exco-card">
        <div class="card-heading">Reconciliation & Definitions</div>
        <table class="exco-table compact-table">
          <thead><tr><th>Item</th><th>Status</th></tr></thead>
          <tbody>
            <tr><td>P&L bridge</td><td>Other / D&A gap to confirm</td></tr>
            <tr><td>SKU / customer shares</td><td>Denominator to confirm</td></tr>
            <tr><td>AR / sales basis</td><td>Scope / period to confirm</td></tr>
            <tr><td>Inventory reconciliation</td><td>Other / WIP / Reserve added</td></tr>
            <tr><td>DSO / DIO / DPO / CCC</td><td>Definition / period to confirm</td></tr>
          </tbody>
        </table>
      </div>
      <div class="exco-card">
        <div class="card-heading">Notes & Source Basis</div>
        <ul class="exco-bullets">
          <li><strong>Currency:</strong> USD.</li>
          <li><strong>Data as of:</strong> 30 Nov 2026.</li>
          <li><strong>Source:</strong> DOAU Exco extracted_data.json and source deck.</li>
          <li><strong>Status:</strong> Unaudited; figures may not sum due to rounding.</li>
          <li><strong>Confidential:</strong> For internal Exco use only.</li>
        </ul>
      </div>
    </div>
    """
    return _make_slide(source_header, "Appendix: reconciliations, definitions and source basis",
                      "Internal FA review | Unresolved items remain visibly marked", 16, body)


def _toc_slide(source_header: etree._Element) -> etree._Element:
    body = """
    <div class="master-toc">
      <div class="agenda-group"><div class="agenda-main">01 Executive Summary</div><div class="agenda-sub">Slides 3–4 | What happened and why</div></div>
      <div class="agenda-group"><div class="agenda-main">02 Working Capital & CCC</div><div class="agenda-sub">Slide 5 | Liquidity and cash conversion</div></div>
      <div class="agenda-group"><div class="agenda-main">03 Sales</div><div class="agenda-sub">Slides 6–8 | Revenue, SKU and customer mix</div></div>
      <div class="agenda-group"><div class="agenda-main">04 Financial</div><div class="agenda-sub">Slides 9–10 | P&L, SG&A and COGS</div></div>
      <div class="agenda-group"><div class="agenda-main">05 Inventory / AR / AP</div><div class="agenda-sub">Slides 11–13 | Working capital assets and payables</div></div>
      <div class="agenda-group"><div class="agenda-main">06 Balance Sheet & Cash Flow</div><div class="agenda-sub">Slide 14 | Capital structure and cash bridge</div></div>
      <div class="agenda-group"><div class="agenda-main">07 Decisions</div><div class="agenda-sub">Slide 15 | Actions, owners and deadlines</div></div>
      <div class="agenda-group"><div class="agenda-main">08 Appendix</div><div class="agenda-sub">Slide 16 | Reconciliation and definitions</div></div>
    </div>
    """
    return _make_slide(source_header, "Table of Contents", "One agenda for the full Exco story", 2, body)


def build_master_candidate(source_html: Path = SOURCE_HTML, data_json: Path = DATA_JSON, output_html: Path = OUTPUT_HTML) -> Path:
    source_text = source_html.read_text(encoding="utf-8")
    data = json.loads(data_json.read_text(encoding="utf-8"))
    doc = etree.fromstring(source_text.encode("utf-8"), parser=_html_parser())
    body = doc.xpath("//body")[0]
    slides = body.xpath('.//div[contains(concat(" ", normalize-space(@class), " "), " exco-slide-container ")]')
    if len(slides) != 14:
        raise ValueError(f"Expected 14 source slides, found {len(slides)}")

    for slide in slides:
        slide.set("class", f"{slide.get('class', '')} master-candidate".strip())
        for logo in slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-logo-svg ")][1]'):
            logo.set("class", "exco-logo-svg exco-logo")

    source_header = _clone_header(slides[1])
    _patch_cover(slides[0], data)
    toc = _toc_slide(source_header)
    body.replace(slides[1], toc)
    slides[1] = toc
    _patch_slide_3(slides[2])
    _patch_slide_4(slides[3], data)
    _patch_slide_6(slides[5], data)
    _patch_sales_header(slides[6], "top_items")
    _patch_sales_chart(slides[6], data, "top_items")
    _patch_sales_header(slides[7], "top_customers")
    _patch_sales_chart(slides[7], data, "top_customers")
    _patch_slide_10(slides[9], data)
    _patch_slide_11(slides[10], data)
    _patch_inventory(slides[11], data)
    for idx in (12, 13):
        old_hdr = slides[idx].xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-header ")][1]')
        if old_hdr:
            slides[idx].replace(old_hdr[0], copy.deepcopy(source_header))
    _patch_aging(slides[12], data, "ar", 12)
    _patch_aging(slides[13], data, "ap", 13)

    keep = [slides[0], slides[1], slides[2], slides[3], slides[5], slides[6], slides[7], slides[9], slides[10], slides[11], slides[12], slides[13]]
    for slide in list(body.xpath('.//div[contains(concat(" ", normalize-space(@class), " "), " exco-slide-container ")]')):
        if slide not in keep:
            body.remove(slide)

    working = _working_capital_slide(source_header, data)
    body.insert(body.index(keep[3]) + 1, working)
    balance = _balance_sheet_slide(source_header, data)
    decisions = _decisions_slide(source_header)
    appendix = _appendix_slide(source_header)
    body.insert(body.index(keep[-1]) + 1, balance)
    body.insert(body.index(balance) + 1, decisions)
    body.insert(body.index(decisions) + 1, appendix)

    final_slides = body.xpath('.//div[contains(concat(" ", normalize-space(@class), " "), " exco-slide-container ")]')
    if len(final_slides) != 16:
        raise ValueError(f"Expected 16 candidate slides, found {len(final_slides)}")
    for index, slide in enumerate(final_slides, start=1):
        slide.set("class", f"{slide.get('class', '')} master-candidate".strip())
        num = slide.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " exco-slide-num ")][1]')
        if num:
            _set_text(num[0], f"Currency: USD ($) | {index} / 16")

    style = _parse_fragment(MASTER_CSS).xpath(".//style")[0]
    head = doc.xpath("//head")[0]
    head.append(copy.deepcopy(style))
    output_html.write_text(etree.tostring(doc, encoding="unicode", method="html"), encoding="utf-8")
    return output_html


def main() -> None:
    output = build_master_candidate()
    print(output)


if __name__ == "__main__":
    main()
