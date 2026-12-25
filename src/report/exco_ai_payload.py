"""Validated fact packets and measured layout contracts for the Exco AI writer.

Phase 1 (no AI call): facts come only from ``extracted_data.json``; layout
budgets come from the real DOM through Playwright, so slide copy is written to
the space that actually exists.
"""

from __future__ import annotations

import calendar
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

from src.report.exco_format import fmt_k, fmt_m, pct, pct_change
from src.report.exco_insights import aging_buckets, top_customers, top_items

PROMPT_VERSION = "exco_fa_writer_v2"


def _f(
    fid: str,
    label: str,
    value: Any,
    display: str,
    period: str,
    basis: str,
    source: str,
) -> dict[str, Any]:
    return {
        "id": fid,
        "label": label,
        "value": value,
        "display": display,
        "period": period,
        "period_basis": basis,
        "source": source,
    }


def _as_of(latest: str) -> str:
    try:
        dt = datetime.strptime(latest.strip(), "%b %Y")
        return dt.strftime(f"{calendar.monthrange(dt.year, dt.month)[1]} %b %Y")
    except ValueError:
        return latest


def _agenda_label(slide: int) -> str:
    if slide in (3, 4):
        return "01 · Executive Summary"
    if slide in (5, 6, 7):
        return "02 · Sales"
    if slide in (8, 9, 10):
        return "03 · Financial"
    if slide in (11, 12, 13):
        return "04 · Inventory / AR / AP"
    if slide == 14:
        return "05 · Balance Sheet & Cash Flow"
    return ""


def build_fact_packet(data: dict, slide_id: str | int) -> dict[str, Any]:
    """Build a compact, validated fact packet for one slide."""
    slide = int(str(slide_id).replace("s", "").lstrip("0") or "0")
    trend = data.get("monthly_trend") or []
    cur = trend[-1] if trend else {}
    pri = trend[-2] if len(trend) >= 2 else cur
    latest = str(data.get("latest_month") or cur.get("month") or "")
    prior = str(data.get("prior_month") or pri.get("month") or latest)
    ytd = data.get("ytd_summary") or {}
    bs = data.get("balance_sheet") or {}
    cf = data.get("cash_flow") or {}
    as_of = _as_of(latest)
    facts: list[dict[str, Any]] = []
    caveats: list[str] = []
    forbidden: list[str] = []

    def add(*args: Any) -> None:
        facts.append(_f(*args))

    if slide == 3:
        rev, prev_rev = float(cur.get("revenue") or 0), float(pri.get("revenue") or 0)
        mom = pct_change(rev, prev_rev) or 0.0
        ca, cl = float(bs.get("total_current_assets") or 0), float(bs.get("total_current_liabilities") or 0)
        rev_ytd = float(ytd.get("revenue_ytd26") or 0)
        gp_ytd = float(ytd.get("gross_profit_ytd26") or 0)
        add("rev_cur", "Current month revenue", rev, fmt_k(rev), latest, "MONTH", "Monthly_PnL")
        add("rev_mom", "Revenue MoM change", mom, f"{mom * 100:+.1f}% MoM", latest, "MONTH", "Monthly_PnL")
        add("rev_ytd", "YTD revenue", rev_ytd, fmt_m(rev_ytd), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("rev_yoy", "YTD revenue change YoY", ytd.get("revenue_chg_pct"), pct(ytd.get("revenue_chg_pct")), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("gm_cur", "Current month gross margin", cur.get("gm_pct"), pct(cur.get("gm_pct")), latest, "MONTH", "Monthly_PnL")
        add("gm_ytd", "YTD gross margin", gp_ytd / rev_ytd if rev_ytd else 0, pct(gp_ytd / rev_ytd if rev_ytd else 0), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        ebitda_ytd = sum(float(m.get("ebitda") or 0) for m in trend)
        add("ebitda_ytd", "YTD EBITDA", ebitda_ytd, fmt_k(ebitda_ytd), f"YTD Jan–{latest}", "YTD", "Monthly_PnL")
        add("cash_bs", "Balance sheet cash", bs.get("cash_and_equiv"), fmt_k(bs.get("cash_and_equiv")), as_of, "AS_OF", "AR_AP_BS")
        add("nwc", "Net working capital", ca - cl, fmt_m(ca - cl), as_of, "AS_OF", "AR_AP_BS")
        add("current_ratio", "Current ratio", ca / cl if cl else 0, f"{(ca / cl if cl else 0):.2f}x", as_of, "AS_OF", "AR_AP_BS")
        caveats = [
            "Target/budget is not confirmed; do not compare against a target.",
            "BS cash differs from CF closing cash; see slide 14.",
            "Balance-sheet metrics are point-in-time; revenue is a flow.",
        ]
        forbidden = ["above 1.50x target", "1.50x target"]
    elif slide == 4:
        for r in data.get("quarterly_summary") or []:
            label = str(r.get("period") or "")
            add(f"q_rev_{label}", f"Revenue {label}", r.get("revenue"), fmt_m(r.get("revenue")), label, "PERIOD", "Monthly_PnL")
            add(f"q_ebitda_{label}", f"EBITDA {label}", r.get("ebitda"), fmt_k(r.get("ebitda")), label, "PERIOD", "Monthly_PnL")
        ca, cl = float(bs.get("total_current_assets") or 0), float(bs.get("total_current_liabilities") or 0)
        add("cash_bs", "Balance sheet cash", bs.get("cash_and_equiv"), fmt_k(bs.get("cash_and_equiv")), as_of, "AS_OF", "AR_AP_BS")
        add("nwc", "Net working capital", ca - cl, fmt_m(ca - cl), as_of, "AS_OF", "AR_AP_BS")
        add("current_ratio", "Current ratio", ca / cl if cl else 0, f"{(ca / cl if cl else 0):.2f}x", as_of, "AS_OF", "AR_AP_BS")
        caveats = ["Q4 is QTD (Oct–Nov); do not compare a partial quarter with a full quarter as like-for-like."]
    elif slide == 5:
        add("rev_cur", "Current month revenue", cur.get("revenue"), fmt_m(cur.get("revenue")), latest, "MONTH", "Monthly_PnL")
        add("rev_prior", "Prior month revenue", pri.get("revenue"), fmt_m(pri.get("revenue")), prior, "MONTH", "Monthly_PnL")
        mom = pct_change(cur.get("revenue"), pri.get("revenue")) or 0.0
        add("rev_mom", "Revenue MoM", mom, f"{mom * 100:+.1f}% MoM", latest, "MONTH", "Monthly_PnL")
        add("rev_ytd", "YTD revenue", ytd.get("revenue_ytd26"), fmt_m(ytd.get("revenue_ytd26")), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("rev_yoy", "YTD revenue YoY", ytd.get("revenue_chg_pct"), pct(ytd.get("revenue_chg_pct")), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
    elif slide in (6, 7):
        items, total = top_items(data) if slide == 6 else top_customers(data)
        kind = "SKU" if slide == 6 else "customer"
        total_revenue = float(cur.get("revenue") or 0.0)
        for i, item in enumerate(items[:8], 1):
            share = float(item.get("sales") or 0.0) / total_revenue * 100 if total_revenue else 0.0
            add(f"top_{kind}_{i}_sales", f"Top {kind} #{i} sales", item.get("sales"), fmt_k(item.get("sales")), latest, "MONTH", "Sales by cust")
            add(f"top_{kind}_{i}_share", f"Top {kind} #{i} share of Total Revenue", share, f"{share:.1f}%", latest, "MONTH", "Sales by cust")
            add(f"top_{kind}_{i}_gm", f"Top {kind} #{i} GM", item.get("gm_pct"), pct(item.get("gm_pct")), latest, "MONTH", "Sales by cust")
        dq_sales = (data.get("data_quality") or {}).get("sales_by_cust") or {}
        intercompany = float(dq_sales.get("intercompany_sales") or 0.0)
        eligible_total = float(dq_sales.get("eligible_sales") or (total + intercompany))
        other_adj = total_revenue - total - intercompany
        add("third_party_sales", "Third-party eligible sales (chart population)", total, fmt_k(total), latest, "MONTH", "Sales by cust")
        add("intercompany_sales", "Intercompany sales excluded from charts", intercompany, fmt_k(intercompany), latest, "MONTH", "Sales by cust")
        add("eligible_sales", "Eligible sales before intercompany exclusion", eligible_total, fmt_k(eligible_total), latest, "MONTH", "Sales by cust")
        add("other_adjustments", "Other revenue & adjustments (net)", other_adj, fmt_k(other_adj), latest, "MONTH", "Revenue reconciliation")
        add("tracked_total", "Third-party eligible sales", total, fmt_k(total), latest, "MONTH", "Sales by cust")
        add("monthly_revenue", "Total Revenue", cur.get("revenue"), fmt_m(cur.get("revenue")), latest, "MONTH", "Monthly_PnL")
        caveats = [
            "These figures are the latest reporting month only, not YTD.",
            "Charts and narrative cover third-party customers/products only; internal/intercompany customers are excluded.",
            "Eligible sales include rows with Total cost != 0; rows with Total cost = 0 are excluded; negative-cost rows are retained.",
            "Third-party sales + Intercompany sales (excluded) + Other revenue & adjustments = Total Revenue; share % uses Total Revenue as denominator.",
        ]
        forbidden = ["YTD", "year-to-date", "Jan?Nov"]
    elif slide == 8:
        for label, key in [("Revenue", "revenue"), ("COGS", "cogs"), ("Gross Profit", "gross_profit"), ("Admin OPEX", "admin_exp"), ("Sales OPEX", "sales_exp"), ("Total OPEX", "total_opex"), ("EBITDA", "ebitda")]:
            add(f"pri_{key}", f"{label} {prior}", pri.get(key), fmt_k(pri.get(key)), prior, "MONTH", "Monthly_PnL")
            add(f"cur_{key}", f"{label} {latest}", cur.get(key), fmt_k(cur.get(key)), latest, "MONTH", "Monthly_PnL")
        add("cogs_ytd", "YTD COGS", ytd.get("cogs_ytd26"), fmt_m(ytd.get("cogs_ytd26")), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("gp_ytd", "YTD gross profit", ytd.get("gross_profit_ytd26"), fmt_k(ytd.get("gross_profit_ytd26")), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
    elif slide == 9:
        total_opex = float(cur.get("total_opex") or 0.0) or 1.0
        for i, d in enumerate(sorted((data.get("opex_deep_dive") or {}).get("top_drivers") or [], key=lambda x: float(x.get("nov") or 0), reverse=True), 1):
            add(f"driver_{i}_name", f"OPEX driver #{i}", d.get("name"), str(d.get("name") or ""), latest, "MONTH", "OPEX_YoY")
            add(f"driver_{i}_oct", f"OPEX driver #{i} Oct", d.get("oct"), fmt_k(d.get("oct")), prior, "MONTH", "OPEX_YoY")
            add(f"driver_{i}_nov", f"OPEX driver #{i} Nov", d.get("nov"), fmt_k(d.get("nov")), latest, "MONTH", "OPEX_YoY")
            share = float(d.get("nov") or 0) / total_opex * 100
            add(f"driver_{i}_share", f"OPEX driver #{i} share", share, f"{share:.1f}%", latest, "MONTH", "OPEX_YoY")
        ar = aging_buckets(data, "ar")
        overdue = float(ar.get("d61_90") or 0) + float(ar.get("over90") or 0)
        add("ar_61_plus", "AR net 61+ DPD ex-intercompany", overdue, fmt_k(overdue), latest, "AS_OF", "AR_AP_BS")
        add("opex_total", "Total OPEX", cur.get("total_opex"), fmt_k(cur.get("total_opex")), latest, "MONTH", "Monthly_PnL")
        caveats = ["OPEX drivers are monthly Oct vs Nov; AR is point-in-time at period end."]
    elif slide == 10:
        rev = float(ytd.get("revenue_ytd26") or 0)
        cogs = float(ytd.get("cogs_ytd26") or 0)
        dl = float(ytd.get("direct_labor_ytd26") or 0)
        oh = float(ytd.get("factory_oh_ytd26") or 0)
        add("rev_ytd", "YTD revenue", rev, fmt_m(rev), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("cogs_ytd", "YTD COGS", cogs, fmt_m(cogs), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("gp_ytd", "YTD gross profit", ytd.get("gross_profit_ytd26"), fmt_k(ytd.get("gross_profit_ytd26")), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("dl_ytd", "YTD Direct Labor", dl, fmt_m(dl), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("oh_ytd", "YTD Factory OH", oh, fmt_m(oh), f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("dl_share", "Direct Labor % of YTD COGS", dl / cogs if cogs else 0, f"{(dl / cogs * 100 if cogs else 0):.1f}%", f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        add("oh_share", "Factory OH % of YTD COGS", oh / cogs if cogs else 0, f"{(oh / cogs * 100 if cogs else 0):.1f}%", f"YTD Jan–{latest}", "YTD", "KPI_Summary")
        monthly = data.get("cogs_monthly") or []
        if monthly:
            pk_oh = max(monthly, key=lambda r: float(r.get("factory_oh") or 0))
            pk_dl = max(monthly, key=lambda r: float(r.get("direct_labor") or 0))
            add("peak_oh_month", "Peak Factory OH month", pk_oh.get("month"), str(pk_oh.get("month")), str(pk_oh.get("month")), "MONTH", "Monthly_PnL")
            add("peak_oh", "Peak Factory OH", pk_oh.get("factory_oh"), fmt_k(pk_oh.get("factory_oh")), str(pk_oh.get("month")), "MONTH", "Monthly_PnL")
            add("peak_dl_month", "Peak Direct Labor month", pk_dl.get("month"), str(pk_dl.get("month")), str(pk_dl.get("month")), "MONTH", "Monthly_PnL")
            add("peak_dl", "Peak Direct Labor", pk_dl.get("direct_labor"), fmt_k(pk_dl.get("direct_labor")), str(pk_dl.get("month")), "MONTH", "Monthly_PnL")
        caveats = [
            "Table is YTD 2025 vs YTD 2026; chart is 11 months Jan–Nov 2026 Direct Labor & Factory OH.",
            "There is no November Revenue/COGS/Gross Profit chart.",
        ]
        forbidden = ["Total COGS vs Revenue", "November Revenue vs COGS", "Revenue vs COGS vs Gross Profit"]
    elif slide == 11:
        inv = data.get("inventory_breakdown") or {}
        total = float(inv.get("bs_total_inventory") or 0)
        add("inventory_total", "Total inventory", total, fmt_m(total), as_of, "AS_OF", "AR_AP_BS")
        for key, label in [("raw_nuts", "Raw nuts"), ("packaging", "Packaging"), ("finished_goods_bulk", "Finished goods bulk"), ("finished_goods_pack", "Finished goods pack")]:
            v = float(inv.get(key) or 0)
            add(f"inv_{key}", label, v, fmt_k(v), as_of, "AS_OF", "AR_AP_BS")
            add(f"inv_{key}_share", f"{label} share", v / total if total else 0, f"{(v / total * 100 if total else 0):.1f}%", as_of, "AS_OF", "AR_AP_BS")
        caveats = ["Expiry, lot and SKU aging data are not available in the validated fact packet."]
    elif slide in (12, 13):
        kind = "ar" if slide == 12 else "ap"
        b = aging_buckets(data, kind)
        for key, label in [("current", "Current (not due)"), ("d1_30", "1–30 DPD"), ("d31_60", "31–60 DPD"), ("d61_90", "61–90 DPD"), ("over90", ">90 DPD"), ("total", "Total")]:
            add(f"{kind}_{key}", f"{kind.upper()} {label}", b.get(key), fmt_k(b.get(key)), as_of, "AS_OF", "AR_AP_BS")
        if kind == "ar":
            add("ar_61_plus", "AR net 61+ DPD", float(b.get("d61_90") or 0) + float(b.get("over90") or 0), fmt_k(float(b.get("d61_90") or 0) + float(b.get("over90") or 0)), as_of, "AS_OF", "AR_AP_BS")
            caveats = ["Ex-intercompany only. Current = not yet due; 1–30/31–60/61–90/>90 = days past due; confirm DPD definition with aging preparer."]
        else:
            caveats = ["Ex-intercompany only. Negative >90 is supplier credits/advances, not overdue payables; large vendors may carry reputation/supply-continuity risk."]
    elif slide == 14:
        for key in ["cash_and_equiv", "total_assets", "total_liabilities", "total_equity", "total_current_assets", "total_current_liabilities"]:
            add(f"bs_{key}", key, bs.get(key), fmt_k(bs.get(key)), as_of, "AS_OF", "AR_AP_BS")
        for key in ["net_cfo", "net_cfi", "net_cff", "net_change_cash", "opening_cash", "closing_cash"]:
            add(f"cf_{key}", key, cf.get(key), fmt_k(cf.get(key)), f"YTD Jan–{latest}", "YTD", "Cash_Flow")
        caveats = ["BS cash differs from CF closing cash; do not describe the cash bridge as fully reconciled."]

    return {
        "schema_version": "1.0",
        "slide_id": f"{slide:02d}",
        "agenda": _agenda_label(slide),
        "reporting_period": latest,
        "prior_period": prior,
        "as_of": as_of,
        "currency": "USD",
        "facts": facts,
        "caveats": caveats,
        "forbidden_claims": forbidden,
    }


_LAYOUT_JS = r"""
(slide) => {
  if (!slide) return [];
  return [...slide.querySelectorAll('[data-ai-slot]')].map(el => {
    const slotId = el.getAttribute('data-ai-slot');
    const isHeadline = slotId.endsWith('.headline');
    const list = el.querySelector('.exco-bullets');
    const target = list || el;
    const cs = getComputedStyle(target);
    const fs = parseFloat(cs.fontSize) || 14;
    const lh = parseFloat(cs.lineHeight) || fs * 1.2;
    const r = target.getBoundingClientRect();
    const items = list ? [...list.querySelectorAll('li')].length : 1;
    const itemCount = items || parseInt(el.getAttribute('data-ai-items') || '1', 10);
    const maxLines = isHeadline ? 1 : Math.max(1, Math.floor(r.height / lh));
    const charsPerLine = Math.max(10, Math.floor(r.width / (fs * 0.55)));
    const perItemLines = Math.max(1, Math.floor(maxLines / itemCount));
    return {
      slot_id: slotId,
      kind: isHeadline ? 'headline' : 'bullets',
      item_count: itemCount,
      width_px: Math.round(r.width),
      height_px: Math.round(r.height),
      font_px: Math.round(fs * 10) / 10,
      line_height_px: Math.round(lh * 10) / 10,
      max_lines_total: maxLines,
      max_lines_per_item: perItemLines,
      chars_per_line: charsPerLine,
      target_chars: Math.floor(charsPerLine * perItemLines * 0.80),
      max_chars: Math.floor(charsPerLine * perItemLines * 0.90),
      max_chars_per_item: Math.floor(charsPerLine * perItemLines * 0.90),
      text: (el.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 500)
    };
  });
}
"""


def measure_layout_contract(html_path: str | Path, slide_id: str | int) -> dict[str, Any]:
    """Measure actual DOM capacity for AI slots on one slide."""
    from playwright.sync_api import sync_playwright

    source = Path(html_path).resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Exco HTML not found: {source}")
    slide = int(str(slide_id).replace("s", "").lstrip("0") or "0")
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 720})
        page.goto(source.as_uri(), wait_until="networkidle")
        slots = page.locator(".exco-slide-container").nth(slide - 1).evaluate(_LAYOUT_JS)
        browser.close()
    return {
        "slide_id": f"{slide:02d}",
        "measured_from": source.name,
        "safety_factor": 0.85,
        "slots": slots,
    }


def build_user_prompt(payload: dict, layout: dict, prompt_path: str | Path | None = None) -> str:
    path = Path(prompt_path) if prompt_path else Path(__file__).resolve().parent / "prompts" / "exco_fa_writer_v2.md"
    template = path.read_text(encoding="utf-8")
    brief = {"fact_packet": payload, "layout_contract": layout}
    return template.replace("{{BRIEF_JSON}}", json.dumps(brief, ensure_ascii=False, indent=2))


def _strip_visible(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", text)).strip()


def baseline_copy_from_html(html_path: str | Path, layout: dict) -> dict[str, Any]:
    """Extract the baseline rule-based copy that currently fills the AI slots."""
    raw = Path(html_path).read_text(encoding="utf-8")
    copy: dict[str, Any] = {"slide_id": layout["slide_id"], "slots": {}}
    for slot in layout.get("slots") or []:
        sid = slot["slot_id"]
        if slot["kind"] == "headline":
            m = re.search(
                rf'data-ai-slot="{re.escape(sid)}"[^>]*>(.*?)</div>', raw, re.S
            )
            copy["slots"][sid] = {
                "text": _strip_visible(m.group(1)) if m else "",
                "fact_ids": [],
            }
        else:
            m = re.search(
                rf'data-ai-slot="{re.escape(sid)}"[\s\S]*?<ul[^>]*>(.*?)</ul>', raw
            )
            items = re.findall(r"<li>(.*?)</li>", m.group(1), re.S) if m else []
            copy["slots"][sid] = [
                {"text": _strip_visible(item), "fact_ids": []} for item in items
            ]
    return copy


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Inspect Exco AI fact/layout packet")
    ap.add_argument("--data", required=True)
    ap.add_argument("--html", required=True)
    ap.add_argument("--slide", default="3")
    args = ap.parse_args()
    data = json.loads(Path(args.data).read_text(encoding="utf-8"))
    payload = build_fact_packet(data, args.slide)
    layout = measure_layout_contract(args.html, args.slide)
    print(json.dumps({"fact_packet": payload, "layout_contract": layout}, ensure_ascii=False, indent=2))
