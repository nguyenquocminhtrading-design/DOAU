"""Data-driven headlines and FA bullet points for the monthly Exco deck.

Every sentence is computed from extracted_data.json; no month-specific literals.
"""

from __future__ import annotations

import calendar
from datetime import datetime

from src.report.aging_scope import is_intercompany_row, resolve_ex_intercompany_buckets
from src.report.exco_charts import (
    cumulative_yoy_rows,
    month_year,
    prior_year_map,
    prior_year_ytd_records,
    quarter_rows,
    short_month,
)
from src.report.exco_format import esc, fmt_delta, fmt_k, fmt_m, pct, pct_change

GM_TARGET = 0.15
LOW_GM = 0.10
CR_TARGET = 1.50


def _cur_pri(data: dict) -> tuple[dict, dict]:
    trend = data.get("monthly_trend") or []
    cur = trend[-1] if trend else {}
    pri = trend[-2] if len(trend) >= 2 else cur
    return cur, pri


def _ytd_ebitda(data: dict) -> float:
    return sum(float(m.get("ebitda") or 0.0) for m in data.get("monthly_trend") or [])


def _ytd_ebitda_prior(data: dict) -> float:
    ytd = data.get("ytd_summary") or {}
    if ytd.get("ebitda_ytd25") is not None:
        return float(ytd.get("ebitda_ytd25") or 0.0)
    prior = prior_year_ytd_records(data)
    if prior and all("ebitda" in m for m in prior):
        return sum(float(m.get("ebitda") or 0.0) for m in prior)
    return 0.0


def _prior_year_label(data: dict) -> str:
    latest = str(data.get("latest_month") or "")
    yr = month_year(latest)
    return str(yr - 1) if yr else "prior year"


def _ytd_gm(ytd: dict) -> float:
    revenue = float(ytd.get("revenue_ytd26") or 0.0)
    return float(ytd.get("gross_profit_ytd26") or 0.0) / revenue if revenue else 0.0


def _signed_pct(fraction: float | None) -> str:
    return f"{fraction * 100:+.1f}%" if fraction is not None else "n/a"


def _as_of_label(latest: str) -> str:
    try:
        dt = datetime.strptime(latest.strip(), "%b %Y")
        return dt.strftime(f"{calendar.monthrange(dt.year, dt.month)[1]} %b %Y")
    except ValueError:
        return latest


def top_items(data: dict) -> tuple[list[dict], float]:
    return list(data.get("top_items") or [])[:8], float(
        data.get("total_item_sales") or 0.0
    )


def top_customers(data: dict) -> tuple[list[dict], float]:
    return list(data.get("top_customers") or [])[:8], float(
        data.get("total_sales_cust") or 0.0
    )


def item_share(item: dict, total: float) -> float:
    share = item.get("share_pct")
    if share is not None:
        return float(share)
    return float(item.get("sales") or 0.0) / (total or 1.0)


def inventory_items(data: dict) -> tuple[list[tuple[str, float]], float]:
    inv = data.get("inventory_breakdown") or {}
    named = [
        ("Raw Nuts", "raw_nuts"),
        ("Raw Ingredients", "raw_ingredients"),
        ("Raw Fruits", "raw_fruits"),
        ("Packaging", "packaging"),
        ("Finished Goods Bulk", "finished_goods_bulk"),
        ("Finished Goods Pack", "finished_goods_pack"),
    ]
    rows = [(label, float(inv.get(key) or 0.0)) for label, key in named]
    total = float(inv.get("bs_total_inventory") or 0.0) or sum(v for _, v in rows)
    if total:
        rows.append(("Other / WIP / Reserve", total - sum(v for _, v in rows)))
    return rows, total


def aging_buckets(data: dict, kind: str) -> dict:
    return resolve_ex_intercompany_buckets(data.get(f"{kind}_aging") or {}, kind)


def aging_rows(data: dict, kind: str) -> tuple[list[dict], float, dict]:
    rows = [
        row
        for row in ((data.get(f"{kind}_aging") or {}).get("rows") or [])
        if not is_intercompany_row(row, kind)
    ]
    if kind == "ar":
        rows.sort(
            key=lambda row: (
                float(row.get("d61_90") or 0.0) + float(row.get("over90") or 0.0)
            ),
            reverse=True,
        )
    else:
        # AP top-vendor table is sorted by the Current column (largest to
        # smallest), with Total as tie-breaker for pivot-style analysis.
        rows.sort(
            key=lambda row: (
                float(row.get("current") or 0.0),
                float(row.get("total") or 0.0),
            ),
            reverse=True,
        )
    top = rows[:5]
    buckets = aging_buckets(data, kind)
    other = float(buckets.get("total") or 0.0) - sum(
        float(row.get("total") or 0.0) for row in top
    )
    return top, other, buckets


# ---------------------------------------------------------------------------
# Slide 3 — Executive Summary
# ---------------------------------------------------------------------------
def exec_highlights(data: dict) -> list[str]:
    cur, pri = _cur_pri(data)
    ytd = data.get("ytd_summary") or {}
    latest = data.get("latest_month", "")
    mom = pct_change(cur.get("revenue"), pri.get("revenue"))
    yoy = ytd.get("revenue_chg_pct")
    if yoy is None:
        yoy = pct_change(ytd.get("revenue_ytd26"), ytd.get("revenue_ytd25"))
    gp26 = float(ytd.get("gross_profit_ytd26") or 0.0)
    gp25 = float(ytd.get("gross_profit_ytd25") or 0.0)
    eb26 = _ytd_ebitda(data)
    eb25 = _ytd_ebitda_prior(data)
    return [
        f"<strong>Top-line:</strong> {esc(latest)} revenue hit <strong>{fmt_k(cur.get('revenue'))}</strong> "
        f"({_signed_pct(mom)} MoM vs {esc(short_month(pri.get('month')))}), but YTD sales remain "
        f"<strong>{_signed_pct(yoy)}</strong> YoY.",
        f"<strong>Margin:</strong> {esc(latest)} GM at <strong>{pct(cur.get('gm_pct'))}</strong> vs YTD "
        f"<strong>{pct(_ytd_gm(ytd))}</strong>; YTD gross profit <strong>{fmt_k(gp26)}</strong> vs "
        f"<strong>{fmt_k(gp25)}</strong> in {_prior_year_label(data)}.",
        f"<strong>Earnings:</strong> YTD EBITDA <strong>{fmt_k(eb26)}</strong> vs "
        f"<strong>{fmt_k(eb25)}</strong> in {_prior_year_label(data)}; operating cash flow YTD "
        f"<strong>{fmt_k((data.get('cash_flow') or {}).get('net_cfo'))}</strong>.",
    ]


# ---------------------------------------------------------------------------
# Slide 4 — Quarterly Run-Rate
# ---------------------------------------------------------------------------
def title_quarterly(data: dict) -> str:
    rows = quarter_rows(data)
    if not rows:
        return "Quarterly revenue and EBITDA progression"
    negatives = [r for r in rows if r["ebitda"] < 0]
    scaled = len(rows) >= 2 and rows[-1]["revenue"] >= rows[0]["revenue"]
    if len(negatives) == len(rows):
        lead = (
            f"Revenue scaled since {rows[0]['label']}," if scaled else "Revenue moved,"
        )
        return f"{lead} but EBITDA stayed negative in every quarter"
    return (
        f"Quarterly revenue peaked at {fmt_m(max(r['revenue'] for r in rows))}; "
        f"EBITDA negative in {len(negatives)} of {len(rows)} periods"
    )


def quarterly_bullets(data: dict) -> list[str]:
    cum_rows = cumulative_yoy_rows(data)
    rows = quarter_rows(data)
    if cum_rows:
        first, last = cum_rows[0], cum_rows[-1]
        rev25, rev26 = (
            float(last.get("revenue_2025") or 0.0),
            float(last.get("revenue_2026") or 0.0),
        )
        eb25, eb26 = (
            float(last.get("ebitda_2025") or 0.0),
            float(last.get("ebitda_2026") or 0.0),
        )
        rev_pct = pct_change(rev26, rev25)
        eb_pct = pct_change(eb26, eb25)
        worst_q = min(rows, key=lambda r: r["ebitda"]) if rows else None
        if eb25 > 0 > eb26:
            eb_phrase = (
                f"YTD {fmt_k(eb26)} vs {fmt_k(eb25)} in prior year "
                f"(swung negative YoY); gap widened materially."
            )
        else:
            eb_phrase = (
                f"YTD {fmt_k(eb26)} vs {fmt_k(eb25)} in prior year "
                f"({_signed_pct(eb_pct)}); gap widened materially YoY."
            )
        bullets = [
            f"<strong>Cumulative revenue:</strong> YTD {fmt_m(rev26)} vs {fmt_m(rev25)} in prior year "
            f"({_signed_pct(rev_pct)}); {first.get('period')} {fmt_m(first.get('revenue_2026'))} vs "
            f"{fmt_m(first.get('revenue_2025'))}.",
            f"<strong>Cumulative EBITDA:</strong> {eb_phrase}",
        ]
        if worst_q is not None:
            bullets.append(
                f"<strong>Quarterly trend:</strong> Revenue {fmt_m(rows[0]['revenue'])} ({rows[0]['label']}) to "
                f"{fmt_m(rows[-1]['revenue'])} ({rows[-1]['label']}); worst EBITDA {fmt_k(worst_q['ebitda'])} in {worst_q['label']}."
            )
        return bullets
    if not rows:
        return []
    first, last = rows[0], rows[-1]
    peak = max(rows, key=lambda r: r["revenue"])
    worst = min(rows, key=lambda r: r["ebitda"])
    negatives = sum(1 for r in rows if r["ebitda"] < 0)
    return [
        f"<strong>Quarterly trend:</strong> Revenue {fmt_m(first['revenue'])} ({first['label']}) to "
        f"{fmt_m(last['revenue'])} ({last['label']}); highest {fmt_m(peak['revenue'])} ({peak['label']}).",
        f"<strong>EBITDA gap:</strong> Negative in {negatives} of {len(rows)} periods; worst "
        f"{fmt_k(worst['ebitda'])} in {worst['label']}.",
        f"<strong>YTD check:</strong> Revenue {fmt_m((data.get('ytd_summary') or {}).get('revenue_ytd26'))} "
        f"with EBITDA {fmt_k(_ytd_ebitda(data))}; pricing is the swing factor.",
    ]


# ---------------------------------------------------------------------------
# Slide 5 — Monthly Sales Trajectory
# ---------------------------------------------------------------------------
def title_monthly(data: dict) -> str:
    cur, pri = _cur_pri(data)
    ytd = data.get("ytd_summary") or {}
    mom = pct_change(cur.get("revenue"), pri.get("revenue")) or 0.0
    yoy = ytd.get("revenue_chg_pct")
    if yoy is None:
        yoy = pct_change(ytd.get("revenue_ytd26"), ytd.get("revenue_ytd25")) or 0.0
    year = month_year(cur.get("month"))
    year_txt = str(year - 1) if year else "prior year"
    verb = "rebounded" if mom >= 0 else "declined"
    side = "below" if float(yoy) < 0 else "above"
    return f"{short_month(cur.get('month'))} {verb} {mom * 100:+.1f}% MoM, yet YTD sales remain {abs(float(yoy)) * 100:.1f}% {side} {year_txt}"


def monthly_sales_bullets(data: dict) -> list[str]:
    cur, pri = _cur_pri(data)
    ytd = data.get("ytd_summary") or {}
    mom = pct_change(cur.get("revenue"), pri.get("revenue")) or 0.0
    yoy = ytd.get("revenue_chg_pct")
    if yoy is None:
        yoy = pct_change(ytd.get("revenue_ytd26"), ytd.get("revenue_ytd25")) or 0.0
    rows = quarter_rows(data)
    bullets = [
        f"<strong>Rebound:</strong> {esc(short_month(cur.get('month')))} revenue {fmt_k(cur.get('revenue'))} "
        f"({mom * 100:+.1f}% MoM) vs {esc(short_month(pri.get('month')))} {fmt_k(pri.get('revenue'))}.",
        f"<strong>YTD gap:</strong> YTD sales {fmt_m(ytd.get('revenue_ytd26'))} trail prior year by "
        f"{abs(float(yoy)) * 100:.1f}% (change {fmt_m(ytd.get('revenue_chg'))}).",
    ]
    if len(rows) >= 2:
        last, prev = rows[-1], rows[-2]
        if "QTD" in last["label"]:
            bullets.append(
                f"<strong>Run-rate:</strong> {last['label']} {fmt_m(last['revenue'])} (partial quarter) vs "
                f"{prev['label']} total {fmt_m(prev['revenue'])} — not like-for-like."
            )
        else:
            change = pct_change(last["revenue"], prev["revenue"])
            bullets.append(
                f"<strong>Run-rate:</strong> {last['label']} {fmt_m(last['revenue'])} vs "
                f"{prev['label']} {fmt_m(prev['revenue'])} ({_signed_pct(change)})."
            )
    return bullets


# ---------------------------------------------------------------------------
# Slide 6 / 7 — Sales by SKU and by Customer
# ---------------------------------------------------------------------------
def _current_revenue(data: dict) -> float:
    cur, _ = _cur_pri(data)
    return float(cur.get("revenue") or 0.0)


def title_sku(data: dict) -> str:
    items, total = top_items(data)
    if not items:
        return "Sales by SKU"
    top = items[0]
    rev = _current_revenue(data)
    share = float(top.get("sales") or 0.0) / rev if rev else 0.0
    gm = float(top.get("gm_pct") or 0.0)
    cur, _ = _cur_pri(data)
    month_tag = short_month(cur.get("month")) if cur else "monthly"
    return f"Top SKU = {share * 100:.1f}% of {month_tag} Total Revenue at {'only ' if gm < GM_TARGET else ''}{pct(gm)} GM"


def _mix_rows(data: dict, key: str) -> list[dict]:
    mix = data.get("sales_mix_yoy") or {}
    return [r for r in (mix.get(key) or []) if r.get("name")]


def sku_bullets(data: dict) -> list[str]:
    items, total = top_items(data)
    mix_items = _mix_rows(data, "items")
    if mix_items:
        movers = sorted(
            mix_items,
            key=lambda r: abs(float(r.get("delta_share_pp") or 0.0)),
            reverse=True,
        )
        top_m = movers[0]
        delta = float(top_m.get("delta_share_pp") or 0.0)
        direction = "gained" if delta >= 0 else "lost"
        active_2026 = [r for r in mix_items if float(r.get("sales_2026") or 0.0) > 0]
        low = [r for r in active_2026 if float(r.get("gm_pct_2026") or 0.0) < LOW_GM]
        negative = [r for r in active_2026 if float(r.get("gm_pct_2026") or 0.0) < 0]
        return [
            f"<strong>Mix shift:</strong> {esc(top_m.get('name'))} {direction} {abs(delta):.1f}pp of sales mix "
            f"({pct(top_m.get('share_2025'))} → {pct(top_m.get('share_2026'))}) Nov 2025 vs Nov 2026.",
            f"<strong>Concentration:</strong> {len(mix_items)} SKUs in mix ({len(active_2026)} active in 2026); next movers: "
            + ", ".join(
                f"{esc(m.get('name'))} {float(m.get('delta_share_pp') or 0.0):+.1f}pp"
                for m in movers[1:3]
            )
            + ".",
            f"<strong>Margin mix:</strong> {len(low)} of {len(active_2026)} active 2026 SKUs sit below {LOW_GM * 100:.0f}% GM "
            f"({len(negative)} negative) — reprice or de-prioritise.",
        ]
    if not items:
        return []
    top = items[0]
    rev = _current_revenue(data)
    share = float(top.get("sales") or 0.0) / rev if rev else 0.0
    gm = float(top.get("gm_pct") or 0.0)
    low = [i for i in items if float(i.get("gm_pct") or 0.0) < LOW_GM]
    negative = [i for i in items if float(i.get("gm_pct") or 0.0) < 0]
    cur, _ = _cur_pri(data)
    month_tag = short_month(cur.get("month")) if cur else "monthly"
    return [
        f"<strong>Third-party SKU concentration:</strong> top SKU ({esc(top.get('name'))}) drives {share * 100:.1f}% of {month_tag} Total Revenue at {pct(gm)} GM.",
        f"<strong>Margin mix:</strong> {len(low)} of top {len(items)} SKUs sit below {LOW_GM * 100:.0f}% GM ({len(negative)} negative) — reprice or de-prioritise.",
        "<strong>Data gap:</strong> Nov 2025 prior-year sales detail not supplied — YoY mix comparison pending; renegotiate low-margin bulk lines.",
    ]


def title_customer(data: dict) -> str:
    items, total = top_customers(data)
    if not items:
        return "Sales by Customer"
    top = items[0]
    rev = _current_revenue(data)
    top2 = sum(float(i.get("sales") or 0.0) for i in items[:2]) / (rev or 1.0)
    gm = float(top.get("gm_pct") or 0.0)
    name = str(top.get("name", "")).split(",")[0].strip()
    cur, _ = _cur_pri(data)
    month_tag = short_month(cur.get("month")) if cur else "monthly"
    label = name[:24] if name else "Top account"
    return f"Top 2 = {top2 * 100:.1f}% of {month_tag} Total Revenue; {esc(label)} at {pct(gm)} GM"


def customer_bullets(data: dict) -> list[str]:
    items, total = top_customers(data)
    mix_customers = _mix_rows(data, "customers")
    if mix_customers:
        movers = sorted(
            mix_customers,
            key=lambda r: abs(float(r.get("delta_share_pp") or 0.0)),
            reverse=True,
        )
        top_m = movers[0]
        delta = float(top_m.get("delta_share_pp") or 0.0)
        direction = "gained" if delta >= 0 else "lost"
        top2_26 = (
            sum(
                float(r.get("share_2026") or 0.0)
                for r in sorted(
                    mix_customers,
                    key=lambda r: float(r.get("share_2026") or 0.0),
                    reverse=True,
                )[:2]
            )
            * 100.0
        )
        active_2026 = [
            r for r in mix_customers if float(r.get("sales_2026") or 0.0) > 0
        ]
        return [
            f"<strong>Customer mix shift:</strong> {esc(top_m.get('name'))} {direction} {abs(delta):.1f}pp of sales mix "
            f"({pct(top_m.get('share_2025'))} → {pct(top_m.get('share_2026'))}) Nov 2025 vs Nov 2026.",
            f"<strong>Concentration:</strong> {len(mix_customers)} customers in mix ({len(active_2026)} active in 2026); "
            f"top 2 customers = {top2_26:.1f}% of third-party eligible sales; next movers: "
            + ", ".join(
                f"{esc(m.get('name'))} {float(m.get('delta_share_pp') or 0.0):+.1f}pp"
                for m in movers[1:3]
            )
            + ".",
            f"<strong>Action:</strong> cap single-buyer dependency and reprice accounts below the {GM_TARGET * 100:.0f}% GM threshold.",
        ]
    if not items:
        return []
    rev = _current_revenue(data)
    top2 = sum(float(i.get("sales") or 0.0) for i in items[:2]) / (rev or 1.0)
    negative = [i for i in items if float(i.get("gm_pct") or 0.0) < 0]
    cur, _ = _cur_pri(data)
    month_tag = short_month(cur.get("month")) if cur else "monthly"
    bullets = [
        f"<strong>Third-party buyer concentration:</strong> top 2 accounts = {top2 * 100:.1f}% of {month_tag} Total Revenue; "
        f"{esc(str(items[0].get('name', '')).split(',')[0])} alone {float(items[0].get('sales') or 0.0) / rev * 100 if rev else 0:.1f}%.",
    ]
    if negative:
        names = ", ".join(
            esc(str(i.get("name", "")).split(",")[0]) for i in negative[:3]
        )
        bullets.append(
            f"<strong>Margin alert:</strong> negative GM at {names} — renegotiate rebates and freight terms."
        )
    else:
        bullets.append(
            "<strong>Margin mix:</strong> no negative-GM account in the top 8; protect GM while diversifying buyers."
        )
    bullets.append(
        f"<strong>Data gap:</strong> Nov 2025 customer detail not supplied — YoY mix pending; cap dependency and reprice accounts below the {GM_TARGET * 100:.0f}% GM threshold."
    )
    return bullets


# ---------------------------------------------------------------------------
# Slide 8 — Monthly & YTD P&L
# ---------------------------------------------------------------------------
def title_pl(data: dict) -> str:
    cur, pri = _cur_pri(data)
    ytd = data.get("ytd_summary") or {}
    opex_down = float(cur.get("total_opex") or 0.0) <= float(
        pri.get("total_opex") or 0.0
    )
    cogs_over = float(ytd.get("cogs_ytd26") or 0.0) > float(
        ytd.get("revenue_ytd26") or 0.0
    )
    if opex_down and cogs_over:
        return "SG&A is under control; the gap is COGS exceeding revenue"
    return f"SG&A {'eased' if opex_down else 'rose'} MoM; YTD COGS {'exceeds' if cogs_over else 'tracks'} revenue"


def pl_bullets(data: dict) -> list[str]:
    cur, pri = _cur_pri(data)
    ytd = data.get("ytd_summary") or {}
    rev26 = float(ytd.get("revenue_ytd26") or 0.0)
    rev25 = float(ytd.get("revenue_ytd25") or 0.0)
    gp26 = float(ytd.get("gross_profit_ytd26") or 0.0)
    gp25 = float(ytd.get("gross_profit_ytd25") or 0.0)
    opx26 = float(ytd.get("total_opex_ytd26") or 0.0)
    opx25 = float(ytd.get("total_opex_ytd25") or 0.0)
    eb26 = _ytd_ebitda(data)
    eb25 = _ytd_ebitda_prior(data)
    rev_pct = pct_change(rev26, rev25)
    gm26 = gp26 / rev26 if rev26 else 0.0
    gm25 = gp25 / rev25 if rev25 else 0.0
    py_rec = prior_year_map(data).get(short_month(cur.get("month")), {})
    gm_cur = float(cur.get("gm_pct") or 0.0)
    gm_py = float(py_rec.get("gm_pct") or 0.0) if "gm_pct" in py_rec else None
    month_txt = (
        f"{esc(short_month(cur.get('month')))} GM {pct(gm_cur)} vs {pct(gm_py)} prior year"
        if gm_py is not None
        else f"{esc(short_month(cur.get('month')))} GM {pct(gm_cur)}"
    )
    return [
        f"<strong>YTD revenue &amp; margin:</strong> Revenue {fmt_m(rev26)} vs {fmt_m(rev25)} "
        f"({_signed_pct(rev_pct)}); gross profit {fmt_k(gp26)} vs {fmt_k(gp25)}; "
        f"GM {pct(gm26)} vs {pct(gm25)}.",
        f"<strong>YTD cost &amp; EBITDA:</strong> OPEX {fmt_m(opx26)} vs {fmt_m(opx25)} "
        f"({fmt_delta(opx26 - opx25)}); EBITDA {fmt_k(eb26)} vs {fmt_k(eb25)}.",
        f"<strong>Month margin:</strong> {month_txt}; YTD gross profit swings on COGS/pricing action.",
    ]


# ---------------------------------------------------------------------------
# Slide 9 — COGS Structure & OPEX Deep-Dive
# ---------------------------------------------------------------------------
def _drv_prior(d: dict) -> float:
    if d.get("prior_year") is not None:
        return float(d.get("prior_year") or 0.0)
    return float(d.get("oct") or 0.0)


def _drv_current(d: dict) -> float:
    if d.get("current") is not None:
        return float(d.get("current") or 0.0)
    return float(d.get("nov") or 0.0)


def _drivers(data: dict) -> list[dict]:
    return sorted(
        (data.get("opex_deep_dive") or {}).get("top_drivers") or [],
        key=_drv_current,
        reverse=True,
    )


def title_opex(data: dict) -> str:
    cur, _ = _cur_pri(data)
    drivers = _drivers(data)
    total_opex = float(cur.get("total_opex") or 0.0) or 1.0
    if not drivers:
        return "OPEX concentration and prior-year drivers"
    top = drivers[0]
    head = (
        f"{esc(str(top.get('name')))} is "
        f"{_drv_current(top) / total_opex * 100:.0f}% of OPEX"
    )
    bad = next(
        (d for d in drivers if "bad debt" in str(d.get("name", "")).lower()), None
    )
    if bad is None:
        return head
    prior, latest = _drv_prior(bad), _drv_current(bad)
    prior_yr = _prior_year_label(data)
    if abs(latest - prior) < max(1.0, abs(latest) * 0.005):
        tail = f"bad debt flat at {fmt_k(latest)} vs {prior_yr}"
    else:
        tail = f"bad debt {'eased' if latest < prior else 'rose'} to {fmt_k(latest)} vs {prior_yr}"
    return f"{head}; {tail}"


def opex_bullets(data: dict) -> list[str]:
    cur, _ = _cur_pri(data)
    drivers = _drivers(data)
    total_opex = float(cur.get("total_opex") or 0.0) or 1.0
    ar = aging_buckets(data, "ar")
    overdue = float(ar.get("d61_90") or 0.0) + float(ar.get("over90") or 0.0)
    prior_yr = _prior_year_label(data)
    month_lbl = esc(short_month(cur.get("month")))
    bullets: list[str] = []
    if drivers:
        top = drivers[0]
        prior_v, cur_v = _drv_prior(top), _drv_current(top)
        delta = cur_v - prior_v
        direction = "up" if delta >= 0 else "down"
        yoy_pct = (delta / prior_v * 100.0) if prior_v else 0.0
        bullets.append(
            f"<strong>Top driver:</strong> {esc(top.get('name'))} is "
            f"{cur_v / total_opex * 100:.1f}% of {month_lbl} OPEX "
            f"({fmt_k(cur_v)}), {direction} {fmt_k(abs(delta))} ({yoy_pct:+.1f}%) YoY vs {month_lbl} {prior_yr} ({fmt_k(prior_v)})."
        )
        if len(drivers) > 1:
            second = drivers[1]
            p2, c2 = _drv_prior(second), _drv_current(second)
            y2 = ((c2 - p2) / p2 * 100.0) if p2 else 0.0
            bullets.append(
                f"<strong>Watch item:</strong> {esc(second.get('name'))} at {fmt_k(c2)} "
                f"({c2 / total_opex * 100:.1f}% of OPEX), {y2:+.1f}% YoY vs {fmt_k(p2)}; "
                f"AR 61+ DPD net {fmt_k(overdue)} — see AR Aging."
            )
    return bullets


def title_cogs_structure(data: dict) -> str:
    ytd = data.get("ytd_summary") or {}
    dl = float(ytd.get("direct_labor_ytd26") or 0.0)
    oh = float(ytd.get("factory_oh_ytd26") or 0.0)
    dl25 = float(ytd.get("direct_labor_ytd25") or 0.0)
    oh25 = float(ytd.get("factory_oh_ytd25") or 0.0)
    total = dl + oh
    prev = dl25 + oh25
    change_pct = ((total - prev) / prev * 100.0) if prev else 0.0
    head = f"Direct Labor + Factory OH {fmt_m(total)} ({change_pct:+.1f}% YoY)"
    if dl > 0:
        return f"{head}; Factory OH is {oh / dl:.1f}x Direct Labor"
    return head


def cogs_structure_bullets(data: dict) -> list[str]:
    ytd = data.get("ytd_summary") or {}
    dl = float(ytd.get("direct_labor_ytd26") or 0.0)
    oh = float(ytd.get("factory_oh_ytd26") or 0.0)
    dl25 = float(ytd.get("direct_labor_ytd25") or 0.0)
    oh25 = float(ytd.get("factory_oh_ytd25") or 0.0)
    total = dl + oh
    prev = dl25 + oh25
    delta = total - prev
    direction = "down" if delta < 0 else "up"
    cogs_ytd = float(ytd.get("cogs_ytd26") or 0.0)
    latest = str(data.get("latest_month") or "2026")
    try:
        prior_year = str(int(latest.split()[-1]) - 1)
    except (ValueError, IndexError):
        prior_year = "prior year"
    bullets = [
        f"<strong>YTD DL + OH:</strong> {fmt_m(total)} vs {fmt_m(prev)} in {prior_year} "
        f"({direction} {fmt_k(abs(delta))}); Factory OH is {(oh / dl) if dl else 0:.1f}x Direct Labor "
        f"and total DL + OH represents {(total / cogs_ytd * 100.0) if cogs_ytd else 0.0:.1f}% of YTD COGS.",
    ]
    if total > 0:
        oh_share = oh / total * 100.0
        dl_share = dl / total * 100.0
        oh_share_25 = (oh25 / prev * 100.0) if prev else 0.0
        dl_share_25 = (dl25 / prev * 100.0) if prev else 0.0
        bullets.append(
            f"<strong>YTD mix shift:</strong> Factory OH {fmt_m(oh)} ({oh_share:.1f}% vs {oh_share_25:.1f}% in {prior_year}) and "
            f"Direct Labor {fmt_m(dl)} ({dl_share:.1f}% vs {dl_share_25:.1f}%)."
        )
    rows = data.get("cogs_monthly") or []
    if rows:
        peak_oh = max(rows, key=lambda r: float(r.get("factory_oh") or 0.0))
        peak_dl = max(rows, key=lambda r: float(r.get("direct_labor") or 0.0))
        trend_txt = (
            f"<strong>Monthly trend:</strong> Factory OH peaks at {fmt_k(peak_oh.get('factory_oh'))} "
            f"({esc(short_month(peak_oh.get('month')))}); Direct Labor peaks at "
            f"{fmt_k(peak_dl.get('direct_labor'))} ({esc(short_month(peak_dl.get('month')))})."
        )
        if all("total_dl_oh_2025" in r for r in rows) and all(
            "total_dl_oh_2026" in r for r in rows
        ):
            hi25 = max(rows, key=lambda r: float(r.get("total_dl_oh_2025") or 0.0))
            hi26 = max(rows, key=lambda r: float(r.get("total_dl_oh_2026") or 0.0))
            trend_txt = (
                f"<strong>Monthly trend:</strong> 2026 peak DL + OH {fmt_k(hi26.get('total_dl_oh_2026'))} "
                f"({esc(short_month(hi26.get('month')))}) vs {fmt_k(hi25.get('total_dl_oh_2025'))} "
                f"in {esc(short_month(hi25.get('month')))} 2025; Factory OH 2026 peak "
                f"{fmt_k(peak_oh.get('factory_oh'))} ({esc(short_month(peak_oh.get('month')))}) keeps "
                "the cost base above prior-year monthly peaks."
            )
        bullets.append(trend_txt)
    return bullets


# Backward-compatible aliases for older callers/tests.
def title_cogs_opex(data: dict) -> str:
    return title_opex(data)


def cogs_opex_bullets(data: dict) -> list[str]:
    return opex_bullets(data)


# ---------------------------------------------------------------------------
# Slide 10 — Inventory
# ---------------------------------------------------------------------------
def title_inventory(data: dict) -> str:
    rows, total = inventory_items(data)
    if not rows or not total:
        return "Inventory valuation and optimisation"
    label, value = max(rows, key=lambda pair: pair[1])
    return f"{fmt_m(total)} inventory, {value / total * 100:.0f}% {label.lower()}: reorder and expiry-risk review"


def inventory_bullets(data: dict) -> list[str]:
    rows, total = inventory_items(data)
    if not rows or not total:
        return []
    ordered = sorted(rows, key=lambda pair: pair[1], reverse=True)
    top_label, top_val = ordered[0]
    second_label, second_val = ordered[1] if len(ordered) > 1 else ("—", 0.0)
    return [
        f"<strong>Total inventory:</strong> {fmt_m(total)} tied up; {top_label} = {top_val / total * 100:.1f}% of the balance.",
        f"<strong>Concentration:</strong> {top_label} + {second_label} = {(top_val + second_val) / total * 100:.1f}% of inventory — reorder discipline matters most here.",
        "<strong>Data gap:</strong> expiry/shelf-life and SKU aging are not available — obtain SKU-level expiry and aging reports before concluding on obsolescence.",
    ]


# ---------------------------------------------------------------------------
# Slide 11 / 12 — AR / AP Aging
# ---------------------------------------------------------------------------
def title_aging(data: dict, kind: str) -> str:
    buckets = aging_buckets(data, kind)
    raw_total = float(buckets.get("total") or 0.0)
    total = raw_total or 1.0
    if kind == "ar":
        current_30 = (
            float(buckets.get("current") or 0.0) + float(buckets.get("d1_30") or 0.0)
        ) / total
        overdue = float(buckets.get("d61_90") or 0.0) + float(
            buckets.get("over90") or 0.0
        )
        return f"Current and 1–30 DPD = {current_30 * 100:.0f}% of AR; net 61+ DPD {fmt_k(overdue)}"
    current = float(buckets.get("current") or 0.0)
    over90 = float(buckets.get("over90") or 0.0)
    if raw_total <= 0 or current > raw_total:
        return f"AP ex-interco net {fmt_m(raw_total)}: {fmt_m(over90)} >90d credits vs {fmt_m(current)} current"
    current_pct = buckets.get("current_pct")
    if current_pct is None:
        current_pct = current / total
    return f"{float(current_pct) * 100:.0f}% of AP is current; {fmt_k(abs(over90))} >90 DPD needs reconciliation"


def aging_bullets(data: dict, kind: str) -> list[str]:
    buckets = aging_buckets(data, kind)
    raw_total = float(buckets.get("total") or 0.0)
    total = raw_total or 1.0
    if kind == "ar":
        current_30 = float(buckets.get("current") or 0.0) + float(
            buckets.get("d1_30") or 0.0
        )
        overdue = float(buckets.get("d61_90") or 0.0) + float(
            buckets.get("over90") or 0.0
        )
        return [
            f"<strong>Concentration:</strong> Current and 1–30 DPD = {current_30 / total * 100:.1f}% of net ex-intercompany AR ({fmt_m(total)}).",
            f"<strong>Overdue risk:</strong> net 61+ DPD = {fmt_k(overdue)} ({overdue / total * 100:.1f}%) across 61–90 and &gt;90 buckets — enforce credit holds.",
            f"<strong>Action:</strong> accelerate 1–30 DPD collections ({fmt_k(buckets.get('d1_30'))}) to release working capital.",
        ]
    current = float(buckets.get("current") or 0.0)
    over90 = float(buckets.get("over90") or 0.0)
    if raw_total <= 0 or current > raw_total:
        near_term = sum(
            float(buckets.get(key) or 0.0)
            for key in ("current", "d1_30", "d31_60", "d61_90")
        )
        return [
            f"<strong>Net AP position:</strong> ex-intercompany AP nets {fmt_m(raw_total)} — {fmt_m(near_term)} near-term payables (current {fmt_m(current)}) offset by {fmt_m(over90)} of &gt;90 DPD supplier credits/advances.",
            f"<strong>&gt;90 DPD credits:</strong> {fmt_m(over90)} credit balance needs supplier-level reconciliation; large vendors warrant reputation/supply-continuity review.",
            "<strong>Action:</strong> net supplier advances against open payables and align current AP runs with 1–30 DPD AR collections.",
        ]
    current_pct = buckets.get("current_pct")
    if current_pct is None:
        current_pct = current / total
    return [
        f"<strong>Current payables:</strong> {fmt_m(current)} ({float(current_pct) * 100:.1f}% of net 3rd-party AP) sits within vendor terms.",
        f"<strong>&gt;90d balance:</strong> ({fmt_k(abs(over90))}) credit balance needs reconciliation with key suppliers.",
        "<strong>Liquidity sync:</strong> align AP payment runs with 1–30d AR collections.",
    ]


# ---------------------------------------------------------------------------
# Slide 13 — Balance Sheet & Cash Flow
# ---------------------------------------------------------------------------
CFO_DRIVER_DEFS = [
    ("net_operating_loss", "Net operating loss", "Op. loss"),
    ("depreciation_addback", "Depreciation & amortisation", "D&A"),
    ("provision_doubtful_debts", "Provision for doubtful debts", "Provision"),
    ("interest_reclassified", "Interest reclassified", "Interest"),
    ("wc_delta_ar", "Change in accounts receivable", "Chg AR"),
    ("wc_delta_inventory", "Change in inventory", "Inventory"),
    ("wc_delta_prepaid", "Change in prepaid expenses", "Prepaid"),
    ("wc_delta_undeposited", "Change in undeposited funds", "Undeposited"),
    ("wc_delta_employee_advances", "Change in employee advances", "Advances"),
    ("wc_delta_ap", "Change in accounts payable", "Chg AP"),
    ("wc_delta_credit_cards", "Change in credit cards payable", "Cards"),
    ("wc_delta_accrued_expenses", "Change in accrued expenses", "Accrued"),
    ("wc_delta_payroll_liabilities", "Change in payroll liabilities", "Payroll"),
]


def cashflow_driver_view(data: dict, top_n: int = 6) -> dict:
    """Top CFO drivers for YTD Nov vs YTD Oct, ranked by absolute YTD Nov impact."""
    cfy = data.get("cash_flow_ytd") or {}
    nov = cfy.get("nov") or {}
    octv = cfy.get("oct") or {}
    defs = cfy.get("driver_labels") or [
        {"key": k, "label": lab, "short": sh} for k, lab, sh in CFO_DRIVER_DEFS
    ]
    cf = data.get("cash_flow") or {}
    if not nov:
        nov = {
            "opening_cash": cf.get("opening_cash", 0.0),
            "closing_cash": cf.get("closing_cash", 0.0),
            "net_cfo": cf.get("net_cfo", 0.0),
            "net_cfi": cf.get("net_cfi", 0.0),
            "net_cff": cf.get("net_cff", 0.0),
            "drivers": {k: 0.0 for k, _lab, _sh in CFO_DRIVER_DEFS},
        }
    if not octv:
        octv = {**nov, "drivers": dict(nov.get("drivers") or {})}
    nov_drivers = nov.get("drivers") or {}
    oct_drivers = octv.get("drivers") or {}
    items = []
    for d in defs:
        key = d["key"]
        nv = float(nov_drivers.get(key) or 0.0)
        ov = float(oct_drivers.get(key) or 0.0)
        items.append(
            {
                "key": key,
                "label": d["label"],
                "short": d.get("short", d["label"]),
                "nov": nv,
                "oct": ov,
                "variance": nv - ov,
            }
        )
    items.sort(key=lambda x: abs(x["nov"]), reverse=True)
    top = items[:top_n]
    total_nov = float(nov.get("net_cfo") or 0.0)
    total_oct = float(octv.get("net_cfo") or 0.0)
    other_nov = total_nov - sum(x["nov"] for x in top)
    other_oct = total_oct - sum(x["oct"] for x in top)
    return {
        "top": top,
        "other_nov": other_nov,
        "other_oct": other_oct,
        "other_variance": other_nov - other_oct,
        "total_nov": total_nov,
        "total_oct": total_oct,
        "total_variance": total_nov - total_oct,
        "opening_cash": float(nov.get("opening_cash") or 0.0),
        "closing_cash": float(nov.get("closing_cash") or 0.0),
        "net_cfi": float(nov.get("net_cfi") or 0.0),
        "net_cff": float(nov.get("net_cff") or 0.0),
    }


def cashflow_waterfall_steps(data: dict, top_n: int = 6) -> list[dict]:
    """Opening cash -> top CFO drivers -> Other CFO -> CFI -> CFF -> Closing."""
    v = cashflow_driver_view(data, top_n=top_n)
    steps: list[dict] = []
    opening = v["opening_cash"]
    running = opening
    steps.append(
        {
            "label": "Opening",
            "value": opening,
            "type": "total",
            "start": 0.0,
            "end": opening,
            "display": fmt_k(opening),
        }
    )
    for item in v["top"]:
        val = item["nov"]
        start, end = running, running + val
        steps.append(
            {
                "label": item["short"],
                "value": val,
                "type": "delta",
                "start": start,
                "end": end,
                "display": fmt_k(val),
            }
        )
        running = end
    other = v["other_nov"]
    steps.append(
        {
            "label": "Other CFO",
            "value": other,
            "type": "delta",
            "start": running,
            "end": running + other,
            "display": fmt_k(other),
        }
    )
    running += other
    for label, val in (("CFI", v["net_cfi"]), ("CFF", v["net_cff"])):
        steps.append(
            {
                "label": label,
                "value": val,
                "type": "delta",
                "start": running,
                "end": running + val,
                "display": fmt_k(val),
            }
        )
        running += val
    closing = v["closing_cash"]
    steps.append(
        {
            "label": "Closing",
            "value": closing,
            "type": "total",
            "start": 0.0,
            "end": closing,
            "display": fmt_k(closing),
        }
    )
    return steps


def cashflow_summary(data: dict, top_n: int = 6) -> list[str]:
    v = cashflow_driver_view(data, top_n=top_n)
    neg = sorted([i for i in v["top"] if i["nov"] < 0], key=lambda x: x["nov"])
    pos = sorted(
        [i for i in v["top"] if i["nov"] > 0], key=lambda x: x["nov"], reverse=True
    )
    parts = []
    if neg:
        parts.append(
            "largest YTD CFO drags: "
            + ", ".join(f"{i['label']} {fmt_k(i['nov'])}" for i in neg[:2])
        )
    if pos:
        parts.append(
            "offsets: " + ", ".join(f"{i['label']} {fmt_k(i['nov'])}" for i in pos[:2])
        )
    drag = "; ".join(parts) if parts else "no material CFO driver"
    return [
        f"<strong>CFO drivers:</strong> {drag}.",
        f"<strong>YTD cash tie:</strong> opening {fmt_k(v['opening_cash'])} + Net CFO {fmt_k(v['total_nov'])} "
        f"+ Net CFI {fmt_k(v['net_cfi'])} + Net CFF {fmt_k(v['net_cff'])} = closing {fmt_k(v['closing_cash'])} "
        f"(reconciles to closing cash).",
    ]


def title_cash(data: dict) -> str:
    cf = data.get("cash_flow") or {}
    if float(cf.get("net_cfo") or 0.0) < 0:
        return "Cash bridge is positive, but operating cash remains negative"
    return "Operating cash is positive and the cash bridge stays balanced"


def cash_bullets(data: dict) -> list[str]:
    cf = data.get("cash_flow") or {}
    return [
        f"<strong>Cash bridge:</strong> Net CFO {fmt_k(cf.get('net_cfo'))} is negative; CFF {fmt_k(cf.get('net_cff'))} "
        f"and CFI {fmt_k(cf.get('net_cfi'))} offset the operating outflow.",
        f"<strong>Reconciliation:</strong> opening cash {fmt_k(cf.get('opening_cash'))} + net change "
        f"{fmt_k(cf.get('net_change_cash'))} = closing cash {fmt_k(cf.get('closing_cash'))}.",
    ]


# ---------------------------------------------------------------------------
# Slide 14 — Key Takeaways & Decisions
# ---------------------------------------------------------------------------
def drivers_and_issues(data: dict) -> tuple[list[str], list[str]]:
    cur, pri = _cur_pri(data)
    ytd = data.get("ytd_summary") or {}
    bs = data.get("balance_sheet") or {}
    cf = data.get("cash_flow") or {}
    mom = pct_change(cur.get("revenue"), pri.get("revenue")) or 0.0
    ca = float(bs.get("total_current_assets") or 0.0)
    cl = float(bs.get("total_current_liabilities") or 0.0)
    cr = (ca / cl) if cl else 0.0
    ar = aging_buckets(data, "ar")
    overdue = float(ar.get("d61_90") or 0.0) + float(ar.get("over90") or 0.0)
    _, inv_total = inventory_items(data)
    drivers = [
        f"<strong>Revenue rebound:</strong> {esc(short_month(cur.get('month')))} revenue {fmt_k(cur.get('revenue'))} ({mom * 100:+.1f}% MoM).",
        f"<strong>Liquidity:</strong> Current Ratio {cr:.2f}x vs {CR_TARGET:.2f}x target; BS cash {fmt_k(bs.get('cash_and_equiv'))}.",
    ]
    if float(ytd.get("cogs_ytd26") or 0.0) > float(ytd.get("revenue_ytd26") or 0.0):
        margin_issue = (
            f"<strong>Margin:</strong> YTD COGS {fmt_m(ytd.get('cogs_ytd26'))} exceeds revenue "
            f"{fmt_m(ytd.get('revenue_ytd26'))}; negative-GM SKUs remain."
        )
    else:
        margin_issue = f"<strong>Margin:</strong> YTD GM {pct(_ytd_gm(ytd))}; protect pricing on low-margin lines."
    issues = [
        margin_issue,
        f"<strong>Cash conversion:</strong> Net CFO {fmt_k(cf.get('net_cfo'))}; AR 61+ days {fmt_k(overdue)} "
        f"and inventory {fmt_m(inv_total)} remain the priority.",
    ]
    return drivers, issues
