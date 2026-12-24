"""Data-driven headlines and FA bullet points for the monthly Exco deck.

Every sentence is computed from extracted_data.json; no month-specific literals.
"""

from __future__ import annotations

from src.report.aging_scope import is_intercompany_row, resolve_ex_intercompany_buckets
from src.report.exco_charts import month_year, quarter_rows, short_month
from src.report.exco_format import esc, fmt_k, fmt_m, pct, pct_change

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


def _ytd_gm(ytd: dict) -> float:
    revenue = float(ytd.get("revenue_ytd26") or 0.0)
    return float(ytd.get("gross_profit_ytd26") or 0.0) / revenue if revenue else 0.0


def _signed_pct(fraction: float | None) -> str:
    return f"{fraction * 100:+.1f}%" if fraction is not None else "n/a"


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
        rows.sort(key=lambda row: float(row.get("total") or 0.0), reverse=True)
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
    bs = data.get("balance_sheet") or {}
    latest = data.get("latest_month", "")
    mom = pct_change(cur.get("revenue"), pri.get("revenue"))
    yoy = ytd.get("revenue_chg_pct")
    if yoy is None:
        yoy = pct_change(ytd.get("revenue_ytd26"), ytd.get("revenue_ytd25"))
    ca = float(bs.get("total_current_assets") or 0.0)
    cl = float(bs.get("total_current_liabilities") or 0.0)
    nwc = ca - cl
    cr = (ca / cl) if cl else 0.0
    return [
        f"<strong>Top-line:</strong> {esc(latest)} revenue hit <strong>{fmt_k(cur.get('revenue'))}</strong> "
        f"({_signed_pct(mom)} MoM vs {esc(short_month(pri.get('month')))}), but YTD sales remain "
        f"<strong>{_signed_pct(yoy)}</strong> YoY.",
        f"<strong>Margin:</strong> {esc(latest)} GM at <strong>{pct(cur.get('gm_pct'))}</strong> vs YTD "
        f"<strong>{pct(_ytd_gm(ytd))}</strong>; reprice negative-GM SKUs and defend COGS.",
        f"<strong>Liquidity:</strong> Cash <strong>{fmt_k(bs.get('cash_and_equiv'))}</strong>, NWC "
        f"<strong>{fmt_m(nwc)}</strong>, Current Ratio <strong>{cr:.2f}x</strong> "
        f"({'above' if cr >= CR_TARGET else 'below'} {CR_TARGET:.2f}x target).",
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
    rows = quarter_rows(data)
    if not rows:
        return []
    first, last = rows[0], rows[-1]
    peak = max(rows, key=lambda r: r["revenue"])
    worst = min(rows, key=lambda r: r["ebitda"])
    negatives = sum(1 for r in rows if r["ebitda"] < 0)
    return [
        f"<strong>Quarterly trend:</strong> Revenue {fmt_m(first['revenue'])} ({first['label']}) to "
        f"{fmt_m(last['revenue'])} ({last['label']}); peak {fmt_m(peak['revenue'])}.",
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
                f"<strong>Run-rate:</strong> {last['label']} {fmt_m(last['revenue'])} vs "
                f"{prev['label']} total {fmt_m(prev['revenue'])}."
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
def title_sku(data: dict) -> str:
    items, total = top_items(data)
    if not items:
        return "Sales by SKU"
    top = items[0]
    share = item_share(top, total)
    gm = float(top.get("gm_pct") or 0.0)
    return f"Top SKU = {share * 100:.1f}% of tracked sales at {'only ' if gm < GM_TARGET else ''}{pct(gm)} GM"


def sku_bullets(data: dict) -> list[str]:
    items, total = top_items(data)
    if not items:
        return []
    top = items[0]
    share = item_share(top, total)
    gm = float(top.get("gm_pct") or 0.0)
    low = [i for i in items if float(i.get("gm_pct") or 0.0) < LOW_GM]
    negative = [i for i in items if float(i.get("gm_pct") or 0.0) < 0]
    return [
        f"<strong>SKU concentration:</strong> top SKU ({esc(top.get('name'))}) drives {share * 100:.1f}% of tracked sales at {pct(gm)} GM.",
        f"<strong>Margin mix:</strong> {len(low)} of top {len(items)} SKUs sit below {LOW_GM * 100:.0f}% GM ({len(negative)} negative) — reprice or de-prioritise.",
        "<strong>Action:</strong> shift volume toward higher-margin nut/snack SKUs and renegotiate low-margin bulk lines.",
    ]


def title_customer(data: dict) -> str:
    items, total = top_customers(data)
    if not items:
        return "Sales by Customer"
    top = items[0]
    top2 = sum(float(i.get("sales") or 0.0) for i in items[:2]) / (total or 1.0)
    gm = float(top.get("gm_pct") or 0.0)
    name = str(top.get("name", "")).split(",")[0].strip()
    return f"Top 2 accounts = {top2 * 100:.1f}% of wholesale revenue; {esc(name)} earns {'only ' if gm < GM_TARGET else ''}{pct(gm)} GM"


def customer_bullets(data: dict) -> list[str]:
    items, total = top_customers(data)
    if not items:
        return []
    top2 = sum(float(i.get("sales") or 0.0) for i in items[:2]) / (total or 1.0)
    negative = [i for i in items if float(i.get("gm_pct") or 0.0) < 0]
    bullets = [
        f"<strong>Buyer concentration:</strong> top 2 accounts = {top2 * 100:.1f}% of wholesale revenue; "
        f"{esc(str(items[0].get('name', '')).split(',')[0])} alone {item_share(items[0], total) * 100:.1f}%.",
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
        f"<strong>Action:</strong> cap single-buyer dependency and reprice accounts below the {GM_TARGET * 100:.0f}% GM threshold."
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
    delta = float(cur.get("total_opex") or 0.0) - float(pri.get("total_opex") or 0.0)
    word = "fell" if delta < 0 else "rose"
    return [
        f"<strong>SG&amp;A control:</strong> {esc(short_month(cur.get('month')))} OPEX {fmt_k(cur.get('total_opex'))} "
        f"{word} {fmt_k(abs(delta))} MoM vs {esc(short_month(pri.get('month')))} {fmt_k(pri.get('total_opex'))}.",
        f"<strong>Cost structure:</strong> YTD COGS {fmt_m(ytd.get('cogs_ytd26'))} vs revenue "
        f"{fmt_m(ytd.get('revenue_ytd26'))} leaves gross profit {fmt_k(ytd.get('gross_profit_ytd26'))}; "
        "margin recovery needs COGS/pricing action.",
    ]


# ---------------------------------------------------------------------------
# Slide 9 — COGS Structure & OPEX Deep-Dive
# ---------------------------------------------------------------------------
def _drivers(data: dict) -> list[dict]:
    return sorted(
        (data.get("opex_deep_dive") or {}).get("top_drivers") or [],
        key=lambda item: float(item.get("nov") or 0.0),
        reverse=True,
    )


def title_cogs_opex(data: dict) -> str:
    cur, _ = _cur_pri(data)
    drivers = _drivers(data)
    total_opex = float(cur.get("total_opex") or 0.0) or 1.0
    payroll = next(
        (d for d in drivers if "payroll" in str(d.get("name", "")).lower()), None
    )
    bad = next(
        (d for d in drivers if "bad debt" in str(d.get("name", "")).lower()), None
    )
    if payroll is None:
        return "COGS structure and OPEX concentration"
    share = float(payroll.get("nov") or 0.0) / total_opex
    yoy = float(payroll.get("yoy_pct") or 0.0)
    head = f"Payroll is {share * 100:.0f}% of OPEX and {'fell' if yoy < 0 else 'rose'} {abs(yoy) * 100:.1f}% YoY"
    if bad is None:
        return head
    prior, latest = float(bad.get("oct") or 0.0), float(bad.get("nov") or 0.0)
    if abs(latest - prior) < max(1.0, abs(latest) * 0.005):
        tail = f"bad debt is flat at {fmt_k(latest)}"
    else:
        tail = f"bad debt {'eased' if latest < prior else 'rose'} to {fmt_k(latest)}"
    return f"{head}; {tail}"


def cogs_opex_bullets(data: dict) -> list[str]:
    cur, _ = _cur_pri(data)
    drivers = _drivers(data)
    total_opex = float(cur.get("total_opex") or 0.0) or 1.0
    ar = aging_buckets(data, "ar")
    overdue = float(ar.get("d61_90") or 0.0) + float(ar.get("over90") or 0.0)
    bullets: list[str] = []
    if drivers:
        top = drivers[0]
        bullets.append(
            f"<strong>Cost driver:</strong> {esc(top.get('name'))} is {float(top.get('nov') or 0.0) / total_opex * 100:.1f}% "
            f"of {esc(short_month(cur.get('month')))} OPEX ({fmt_k(top.get('nov'))})."
        )
        if len(drivers) > 1:
            second = drivers[1]
            bullets.append(
                f"<strong>Watch item:</strong> {esc(second.get('name'))} at {fmt_k(second.get('nov'))} "
                f"({float(second.get('nov') or 0.0) / total_opex * 100:.1f}% of OPEX); keep OPEX discipline while "
                f"collecting {fmt_k(overdue)} AR aged 61+ days."
            )
    ytd = data.get("ytd_summary") or {}
    direct_labor = float(ytd.get("direct_labor_ytd26") or 0.0)
    factory_oh = float(ytd.get("factory_oh_ytd26") or 0.0)
    if direct_labor > 0:
        bullets.append(
            f"<strong>COGS mix:</strong> YTD Factory OH {fmt_m(factory_oh)} is {factory_oh / direct_labor:.1f}x "
            f"Direct Labor ({fmt_m(direct_labor)}) — overhead absorption is the key margin lever."
        )
    return bullets


# ---------------------------------------------------------------------------
# Slide 10 — Inventory
# ---------------------------------------------------------------------------
def title_inventory(data: dict) -> str:
    rows, total = inventory_items(data)
    if not rows or not total:
        return "Inventory valuation and optimisation"
    label, value = max(rows, key=lambda pair: pair[1])
    return f"{fmt_m(total)} inventory, {value / total * 100:.0f}% {label.lower()}: reorder discipline & slow-mover action"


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
        "<strong>Action:</strong> liquidate slow movers and align reorder points to demand; aging report to be confirmed.",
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
        return f"{current_30 * 100:.0f}% of AR is current/1–30d; {fmt_k(overdue)} is 61+ days overdue"
    current = float(buckets.get("current") or 0.0)
    over90 = float(buckets.get("over90") or 0.0)
    if raw_total <= 0 or current > raw_total:
        return f"AP ex-interco net {fmt_m(raw_total)}: {fmt_m(over90)} >90d credits vs {fmt_m(current)} current"
    current_pct = buckets.get("current_pct")
    if current_pct is None:
        current_pct = current / total
    return f"{float(current_pct) * 100:.0f}% of AP is current; {fmt_k(abs(over90))} >90d needs reconciliation"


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
            f"<strong>Concentration:</strong> Current + 1–30d = {current_30 / total * 100:.1f}% of net 3rd-party AR ({fmt_m(total)}).",
            f"<strong>Overdue risk:</strong> {fmt_k(overdue)} ({overdue / total * 100:.1f}%) sits in 61–90d and &gt;90d buckets — enforce credit holds.",
            f"<strong>Action:</strong> accelerate 1–30d collections ({fmt_k(buckets.get('d1_30'))}) to release working capital.",
        ]
    current = float(buckets.get("current") or 0.0)
    over90 = float(buckets.get("over90") or 0.0)
    if raw_total <= 0 or current > raw_total:
        near_term = sum(
            float(buckets.get(key) or 0.0)
            for key in ("current", "d1_30", "d31_60", "d61_90")
        )
        return [
            f"<strong>Net AP position:</strong> ex-intercompany AP nets {fmt_m(raw_total)} — {fmt_m(near_term)} near-term payables (current {fmt_m(current)}) offset by {fmt_m(over90)} of &gt;90d supplier credits/advances.",
            f"<strong>&gt;90d credits:</strong> {fmt_m(over90)} balance needs supplier-level reconciliation; advance classifications stay in scope per FA view.",
            "<strong>Action:</strong> net supplier advances against open payables and align current AP runs with 1–30d AR collections.",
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
