"""Extract report JSON strictly from DOAU_Viz_YYYY-MM.xlsx (data_only=True).

This ensures 100% single-source-of-truth parity between the traceable Excel
audit workbook and the 10-page CFA HTML/PDF report.
"""

from __future__ import annotations

import json
import os
from typing import Any

import openpyxl

from src.report.aging_scope import (
    add_row_to_buckets,
    empty_buckets,
    is_intercompany_row,
    with_pcts,
)
from src.report.diagnostics import MissingDataError
from src.report.input_resolver import REPO_ROOT
from src.report.paths import AUDIT_CHECK_DIR

DATA_OUTPUT_DIR = str(AUDIT_CHECK_DIR)
OUTPUT_FILE = os.path.join(DATA_OUTPUT_DIR, "extracted_data.json")
EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}


def _num(val: Any, context: str, allow_none: bool = False) -> float:
    if isinstance(val, str) and val.strip() in EXCEL_ERRORS:
        raise MissingDataError(
            what=f"Excel formula error {val!r} in Viz workbook",
            where=context,
            why="External link or formula in DOAU_Viz could not evaluate cleanly.",
            fix_hint="Open DOAU_Viz_YYYY-MM.xlsx in Excel, check the referenced source cell, and fix the formula.",
        )
    if val is None:
        if allow_none:
            return 0.0
        raise MissingDataError(
            what=f"Missing cached formula value (None) at {context}",
            where=context,
            why="Excel COM recalculation has not populated cached values in DOAU_Viz.",
            fix_hint="Run `python run.py --period YYYY-MM` WITHOUT `--skip-recalc` (or open and save DOAU_Viz in Excel).",
        )
    if not isinstance(val, (int, float)):
        raise MissingDataError(
            what=f"Expected numeric value, got {val!r}",
            where=context,
            why="Text or unexpected data type found in a numeric financial cell.",
            fix_hint=f"Inspect {context} in DOAU_Viz and its source sheet; remove text like 'N/A' or '-'.",
        )
    return float(val)


def _require_reconciles(
    label: str, calculated: float, reported: float, tolerance: float = 1.00
) -> float:
    diff = calculated - reported
    if abs(diff) > tolerance:
        raise MissingDataError(
            what=f"Reconciliation mismatch: {label}",
            where="DOAU_Viz_YYYY-MM.xlsx (cross-sheet check)",
            why=f"Calculated={calculated:,.2f} vs Reported={reported:,.2f} (diff={diff:,.2f} > tolerance {tolerance}).",
            fix_hint="Compare the two source sheets in DOAU_Viz_YYYY-MM.xlsx and verify monthly vs YTD / BS totals.",
        )
    return diff


def _find_section_row(ws, title_prefix: str, col: int = 1) -> int:
    target = title_prefix.casefold()
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, col).value
        if v and str(v).strip().casefold().startswith(target):
            return r
    raise ValueError(f"Section '{title_prefix}' not found in sheet '{ws.title}'")


def _read_kv_block(ws, start_row: int, val_col: int = 3) -> dict[str, float]:
    out: dict[str, float] = {}
    r = start_row
    while r <= ws.max_row:
        k = ws.cell(r, 1).value
        if k is None or str(k).strip() == "":
            break
        key = str(k).strip()
        out[key] = _num(
            ws.cell(r, val_col).value,
            f"{ws.title}!R{r}C{val_col} ({key})",
            allow_none=True,
        )
        r += 1
    return out


def extract_from_viz(
    viz_path: str, output_json_path: str = OUTPUT_FILE
) -> dict[str, Any]:
    """Read DOAU_Viz_<YYYY-MM>.xlsx (data_only=True) and emit extracted_data.json."""
    if not os.path.isfile(viz_path):
        raise FileNotFoundError(f"Viz workbook not found: {viz_path}")

    wb = openpyxl.load_workbook(viz_path, data_only=True)
    data: dict[str, Any] = {}

    # ------------------------------------------------------------------
    # 1. Monthly_PnL -> months, monthly_trend, sep_vs_oct, quarterly_summary
    # ------------------------------------------------------------------
    ws_pnl = wb["Monthly_PnL"]
    months: list[str] = []
    c = 3
    while c <= ws_pnl.max_column:
        hdr = ws_pnl.cell(3, c).value
        if hdr is None or str(hdr).strip() == "":
            break
        months.append(str(hdr).strip())
        c += 1

    latest_month = months[-1]
    prior_month = months[-2] if len(months) >= 2 else latest_month
    data["months"] = months
    data["latest_month"] = latest_month
    data["prior_month"] = prior_month

    pnl_rows: dict[str, int] = {}
    r = 4
    while r <= ws_pnl.max_row:
        k = ws_pnl.cell(r, 1).value
        if k is None or str(k).strip() == "":
            break
        pnl_rows[str(k).strip()] = r
        r += 1

    def _pnl_val(key: str, m_idx: int) -> float:
        row_i = pnl_rows[key]
        col_i = 3 + m_idx
        return _num(
            ws_pnl.cell(row_i, col_i).value, f"Monthly_PnL!R{row_i}C{col_i} ({key})"
        )

    monthly_trend = []
    for idx_m, m_lbl in enumerate(months):
        rev = _pnl_val("revenue", idx_m)
        gp = _pnl_val("gross_profit", idx_m)
        monthly_trend.append(
            {
                "month": m_lbl,
                "revenue": rev,
                "cogs": _pnl_val("cogs", idx_m),
                "gross_profit": gp,
                "gm_pct": _pnl_val("gm_pct", idx_m),
                "admin_exp": _pnl_val("admin_exp", idx_m),
                "sales_exp": _pnl_val("sales_exp", idx_m),
                "total_opex": _pnl_val("total_opex", idx_m),
                "net_operating_income": _pnl_val("net_operating_income", idx_m),
                "interest": _pnl_val("interest", idx_m),
                "depreciation": _pnl_val("depreciation", idx_m),
                "ebitda": _pnl_val("ebitda", idx_m),
            }
        )
    data["monthly_trend"] = monthly_trend

    idx_prior = max(0, len(months) - 2)
    idx_latest = len(months) - 1
    data["sep_vs_oct"] = {
        "prior_month": prior_month,
        "latest_month": latest_month,
        **{
            k: {"sep": _pnl_val(k, idx_prior), "oct": _pnl_val(k, idx_latest)}
            for k in (
                "revenue",
                "cogs",
                "gross_profit",
                "admin_exp",
                "sales_exp",
                "total_opex",
                "net_operating_income",
                "other_income",
                "other_expense",
                "ebitda",
            )
        },
    }

    q_sec = _find_section_row(ws_pnl, "Quarterly Summary")
    q_r = q_sec + 2  # skip section title + header
    quarterly_summary = []
    while q_r <= ws_pnl.max_row:
        p_lbl = ws_pnl.cell(q_r, 1).value
        if not p_lbl:
            break
        quarterly_summary.append(
            {
                "period": str(p_lbl).strip(),
                "revenue": _num(ws_pnl.cell(q_r, 2).value, f"Monthly_PnL!B{q_r}"),
                "cogs": _num(ws_pnl.cell(q_r, 3).value, f"Monthly_PnL!C{q_r}"),
                "gross_profit": _num(ws_pnl.cell(q_r, 4).value, f"Monthly_PnL!D{q_r}"),
                "gm_pct": _num(ws_pnl.cell(q_r, 5).value, f"Monthly_PnL!E{q_r}"),
                "total_opex": _num(ws_pnl.cell(q_r, 6).value, f"Monthly_PnL!F{q_r}"),
                "ebitda": _num(ws_pnl.cell(q_r, 7).value, f"Monthly_PnL!G{q_r}"),
            }
        )
        q_r += 1
    data["quarterly_summary"] = quarterly_summary

    monthly_trend_2025 = []
    ws_yoy = wb["YoY_Comparison"] if "YoY_Comparison" in wb.sheetnames else None
    if ws_yoy is not None:
        try:
            sec25 = _find_section_row(ws_yoy, "Monthly P&L 2025")
            row25: dict[str, int] = {}
            rr = sec25 + 2
            while rr <= ws_yoy.max_row:
                k = ws_yoy.cell(rr, 1).value
                if not k:
                    break
                row25[str(k).strip()] = rr
                rr += 1
            metric_keys = [
                "revenue",
                "cogs",
                "gross_profit",
                "gm_pct",
                "admin_exp",
                "sales_exp",
                "total_opex",
                "net_ordinary_income",
                "interest",
                "depreciation",
                "ebitda",
            ]
            if all(k in row25 for k in metric_keys):
                for idx_m, mon in enumerate(
                    [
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
                ):
                    rec: dict[str, Any] = {"month": f"{mon} 2025"}
                    for k in metric_keys:
                        field = (
                            "net_operating_income" if k == "net_ordinary_income" else k
                        )
                        rec[field] = _num(
                            ws_yoy.cell(row25[k], 3 + idx_m).value,
                            f"YoY_Comparison!R{row25[k]}C{3 + idx_m} ({k})",
                        )
                    monthly_trend_2025.append(rec)
        except ValueError:
            monthly_trend_2025 = []
    if not monthly_trend_2025:
        try:
            r25_sec = _find_section_row(ws_pnl, "2025 Monthly Revenue")
            r25 = r25_sec + 2
            while r25 <= ws_pnl.max_row:
                m_lbl = ws_pnl.cell(r25, 1).value
                if not m_lbl:
                    break
                monthly_trend_2025.append(
                    {
                        "month": str(m_lbl).strip(),
                        "revenue": _num(
                            ws_pnl.cell(r25, 2).value, f"Monthly_PnL!B{r25}"
                        ),
                    }
                )
                r25 += 1
        except ValueError:
            pass
    data["monthly_trend_2025"] = monthly_trend_2025

    # Monthly Direct Labor and Factory OH for the COGS 11-month chart.
    cogs_monthly = []
    if "direct_labor" in pnl_rows and "factory_oh" in pnl_rows:
        for idx_m, m_lbl in enumerate(months):
            cogs_monthly.append(
                {
                    "month": m_lbl,
                    "direct_labor": _pnl_val("direct_labor", idx_m),
                    "factory_oh": _pnl_val("factory_oh", idx_m),
                    "total_cogs": _pnl_val("cogs", idx_m),
                }
            )
    data["cogs_monthly"] = cogs_monthly

    quarterly_yoy: list[dict[str, Any]] = []
    cumulative_yoy: list[dict[str, Any]] = []
    if ws_yoy is not None:

        def _parse_yoy_periods(title_prefix: str) -> list[dict[str, Any]]:
            try:
                sec = _find_section_row(ws_yoy, title_prefix)
            except ValueError:
                return []
            out: list[dict[str, Any]] = []
            rr = sec + 2
            while rr <= ws_yoy.max_row:
                period = ws_yoy.cell(rr, 1).value
                if not period:
                    break
                out.append(
                    {
                        "period": str(period).strip(),
                        "revenue_2025": _num(
                            ws_yoy.cell(rr, 2).value, f"YoY_Comparison!B{rr}"
                        ),
                        "revenue_2026": _num(
                            ws_yoy.cell(rr, 3).value, f"YoY_Comparison!C{rr}"
                        ),
                        "revenue_delta": _num(
                            ws_yoy.cell(rr, 4).value, f"YoY_Comparison!D{rr}"
                        ),
                        "revenue_delta_pct": _num(
                            ws_yoy.cell(rr, 5).value, f"YoY_Comparison!E{rr}"
                        ),
                        "gross_profit_2025": _num(
                            ws_yoy.cell(rr, 6).value, f"YoY_Comparison!F{rr}"
                        ),
                        "gross_profit_2026": _num(
                            ws_yoy.cell(rr, 7).value, f"YoY_Comparison!G{rr}"
                        ),
                        "ebitda_2025": _num(
                            ws_yoy.cell(rr, 8).value, f"YoY_Comparison!H{rr}"
                        ),
                        "ebitda_2026": _num(
                            ws_yoy.cell(rr, 9).value, f"YoY_Comparison!I{rr}"
                        ),
                        "ebitda_delta": _num(
                            ws_yoy.cell(rr, 10).value, f"YoY_Comparison!J{rr}"
                        ),
                        "ebitda_delta_pct": _num(
                            ws_yoy.cell(rr, 11).value, f"YoY_Comparison!K{rr}"
                        ),
                    }
                )
                rr += 1
            return out

        quarterly_yoy = _parse_yoy_periods("Quarterly YoY")
        cumulative_yoy = _parse_yoy_periods("Cumulative YTD YoY")

        try:
            cogs_sec = _find_section_row(ws_yoy, "COGS Monthly 2025 vs 2026")
            cr = cogs_sec + 2
            idx_c = 0
            while cr <= ws_yoy.max_row and idx_c < len(cogs_monthly):
                if not ws_yoy.cell(cr, 1).value:
                    break
                cogs_monthly[idx_c].update(
                    {
                        "direct_labor_2025": _num(
                            ws_yoy.cell(cr, 2).value, f"YoY_Comparison!B{cr}"
                        ),
                        "factory_oh_2025": _num(
                            ws_yoy.cell(cr, 3).value, f"YoY_Comparison!C{cr}"
                        ),
                        "direct_labor_2026": _num(
                            ws_yoy.cell(cr, 4).value, f"YoY_Comparison!D{cr}"
                        ),
                        "factory_oh_2026": _num(
                            ws_yoy.cell(cr, 5).value, f"YoY_Comparison!E{cr}"
                        ),
                        "total_dl_oh_2025": _num(
                            ws_yoy.cell(cr, 6).value, f"YoY_Comparison!F{cr}"
                        ),
                        "total_dl_oh_2026": _num(
                            ws_yoy.cell(cr, 7).value, f"YoY_Comparison!G{cr}"
                        ),
                    }
                )
                cr += 1
                idx_c += 1
        except ValueError:
            pass
    data["quarterly_yoy"] = quarterly_yoy
    data["cumulative_yoy"] = cumulative_yoy

    # ------------------------------------------------------------------
    # 2. KPI_Summary -> ytd_summary, pl_oct, ebitda_schedule
    # ------------------------------------------------------------------
    ws_kpi = wb["KPI_Summary"]
    ytd_26 = _read_kv_block(ws_kpi, 5, val_col=3)
    ytd_25 = _read_kv_block(ws_kpi, 5, val_col=4)
    ytd_chg = _read_kv_block(ws_kpi, 5, val_col=5)
    ytd_pct = _read_kv_block(ws_kpi, 5, val_col=6)

    data["ytd_summary"] = {
        "revenue_ytd26": ytd_26["revenue_ytd"],
        "revenue_ytd25": ytd_25["revenue_ytd"],
        "revenue_chg": ytd_chg["revenue_ytd"],
        "revenue_chg_pct": ytd_pct["revenue_ytd"],
        "sales_ytd26": ytd_26["sales_ytd"],
        "sales_ytd25": ytd_25["sales_ytd"],
        "custom_proc_ytd26": ytd_26["custom_proc_ytd"],
        "custom_proc_ytd25": ytd_25["custom_proc_ytd"],
        "discounts_ytd26": ytd_26["discounts_ytd"],
        "discounts_ytd25": ytd_25["discounts_ytd"],
        "other_rev_ytd26": ytd_26["other_rev_ytd"],
        "other_rev_ytd25": ytd_25["other_rev_ytd"],
        "materials_cogs_ytd26": ytd_26["materials_cogs_ytd"],
        "materials_cogs_ytd25": ytd_25["materials_cogs_ytd"],
        "cogs_ytd26": ytd_26["cogs_ytd"],
        "cogs_ytd25": ytd_25["cogs_ytd"],
        "gross_profit_ytd26": ytd_26["gross_profit_ytd"],
        "gross_profit_ytd25": ytd_25["gross_profit_ytd"],
        "direct_labor_ytd26": ytd_26["direct_labor_ytd"],
        "direct_labor_ytd25": ytd_25["direct_labor_ytd"],
        "factory_oh_ytd26": ytd_26["factory_oh_ytd"],
        "factory_oh_ytd25": ytd_25["factory_oh_ytd"],
        "admin_exp_ytd26": ytd_26["admin_exp_ytd"],
        "admin_exp_ytd25": ytd_25["admin_exp_ytd"],
        "sales_exp_ytd26": ytd_26["sales_exp_ytd"],
        "sales_exp_ytd25": ytd_25["sales_exp_ytd"],
        "total_opex_ytd26": ytd_26["total_opex_ytd"],
        "total_opex_ytd25": ytd_25["total_opex_ytd"],
        "net_ordinary_income_ytd26": ytd_26["net_ordinary_income_ytd"],
        "net_ordinary_income_ytd25": ytd_25["net_ordinary_income_ytd"],
        "interest_exp_ytd26": ytd_26["interest_exp_ytd"],
        "interest_exp_ytd25": ytd_25["interest_exp_ytd"],
        "net_income_ytd26": ytd_26["net_income_ytd"],
        "net_income_ytd25": ytd_25["net_income_ytd"],
    }
    latest_short_tokens = {m.split()[0] for m in months}
    py_months_ytd = [
        m
        for m in monthly_trend_2025
        if str(m.get("month", "")).split()[0] in latest_short_tokens
    ]
    if py_months_ytd and all("ebitda" in m for m in py_months_ytd):
        data["ytd_summary"]["ebitda_ytd25"] = sum(
            float(m.get("ebitda") or 0.0) for m in py_months_ytd
        )
    if monthly_trend and all("ebitda" in m for m in monthly_trend):
        data["ytd_summary"]["ebitda_ytd26"] = sum(
            float(m.get("ebitda") or 0.0) for m in monthly_trend
        )
    if py_months_ytd and all("gross_profit" in m for m in py_months_ytd):
        data["ytd_summary"]["gross_margin_ytd25"] = (
            sum(float(m.get("gross_profit") or 0.0) for m in py_months_ytd)
            / data["ytd_summary"]["revenue_ytd25"]
            if data["ytd_summary"]["revenue_ytd25"]
            else 0.0
        )
    data["ytd_summary"]["gross_margin_ytd26"] = (
        data["ytd_summary"]["gross_profit_ytd26"] / data["ytd_summary"]["revenue_ytd26"]
        if data["ytd_summary"]["revenue_ytd26"]
        else 0.0
    )

    pl_sec = _find_section_row(ws_kpi, "Periodic P&L")
    data["pl_oct"] = _read_kv_block(ws_kpi, pl_sec + 2, val_col=3)

    eb_sec = _find_section_row(ws_kpi, "Adjusted EBITDA")
    eb_ytd = _read_kv_block(ws_kpi, eb_sec + 2, val_col=3)
    eb_oct = _read_kv_block(ws_kpi, eb_sec + 2, val_col=4)
    data["ebitda_schedule"] = {
        "title": "Adjusted EBITDA Management Schedule",
        "ytd": eb_ytd,
        "oct": eb_oct,
        "operational_ebitda": {
            "oct": monthly_trend[-1]["ebitda"],
            "ytd": sum(m["ebitda"] for m in monthly_trend),
        },
    }

    # ------------------------------------------------------------------
    # 3. OPEX_YoY -> opex_deep_dive
    # ------------------------------------------------------------------
    ws_opx = wb["OPEX_YoY"]
    series_2025 = []
    series_2026 = []
    r = 4
    while r <= ws_opx.max_row:
        yr = ws_opx.cell(r, 1).value
        if yr is None or str(yr).strip() == "":
            break
        entry = {
            "month": str(ws_opx.cell(r, 2).value).strip(),
            "admin_exp": _num(ws_opx.cell(r, 3).value, f"OPEX_YoY!C{r}"),
            "sales_exp": _num(ws_opx.cell(r, 4).value, f"OPEX_YoY!D{r}"),
            "total_opex": _num(ws_opx.cell(r, 5).value, f"OPEX_YoY!E{r}"),
        }
        if int(yr) == 2025:
            series_2025.append(entry)
        else:
            series_2026.append(entry)
        r += 1

    li_sec = _find_section_row(ws_opx, "Key OPEX Drivers")
    lr = li_sec + 2
    line_items = []
    while lr <= ws_opx.max_row:
        cat = ws_opx.cell(lr, 1).value
        if not cat:
            break
        month_prior = _num(ws_opx.cell(lr, 3).value, f"OPEX_YoY!C{lr}")
        month_current = _num(ws_opx.cell(lr, 4).value, f"OPEX_YoY!D{lr}")
        line_items.append(
            {
                "category": str(cat).strip(),
                "label": str(ws_opx.cell(lr, 2).value).strip(),
                "month_prior_year": month_prior,
                "month_current": month_current,
                "delta": month_current - month_prior,
                "yoy_pct": _num(ws_opx.cell(lr, 5).value, f"OPEX_YoY!E{lr}"),
                "ytd25": _num(ws_opx.cell(lr, 6).value, f"OPEX_YoY!F{lr}"),
                "ytd26": _num(ws_opx.cell(lr, 7).value, f"OPEX_YoY!G{lr}"),
                # Backward-compatible aliases (legacy keys were mislabelled Oct 2026).
                "oct25": month_prior,
                "oct26": month_current,
            }
        )
        lr += 1

    m_idx_latest = len(months) - 1
    oct_25_admin = (
        series_2025[m_idx_latest]["admin_exp"]
        if len(series_2025) > m_idx_latest
        else 0.0
    )
    oct_25_sales = (
        series_2025[m_idx_latest]["sales_exp"]
        if len(series_2025) > m_idx_latest
        else 0.0
    )
    oct_26_admin = series_2026[-1]["admin_exp"] if series_2026 else 0.0
    oct_26_sales = series_2026[-1]["sales_exp"] if series_2026 else 0.0
    tot_25 = oct_25_admin + oct_25_sales
    tot_26 = oct_26_admin + oct_26_sales
    data["opex_deep_dive"] = {
        "series_2025": series_2025,
        "series_2026": series_2026,
        "oct_yoy": {
            "admin_oct25": oct_25_admin,
            "admin_oct26": oct_26_admin,
            "admin_yoy_pct": ((oct_26_admin - oct_25_admin) / oct_25_admin)
            if oct_25_admin
            else 0.0,
            "sales_oct25": oct_25_sales,
            "sales_oct26": oct_26_sales,
            "sales_yoy_pct": ((oct_26_sales - oct_25_sales) / oct_25_sales)
            if oct_25_sales
            else 0.0,
            "total_oct25": tot_25,
            "total_oct26": tot_26,
            "total_yoy_pct": ((tot_26 - tot_25) / tot_25) if tot_25 else 0.0,
        },
        "line_items": line_items,
        "top_drivers": [
            {
                "group": item["category"],
                "name": item["label"],
                "prior_year": item["month_prior_year"],
                "current": item["month_current"],
                "delta": item["delta"],
                "ytd25": item["ytd25"],
                "ytd26": item["ytd26"],
                "yoy_pct": item["yoy_pct"],
                # Backward-compatible aliases.
                "oct": item["month_prior_year"],
                "nov": item["month_current"],
            }
            for item in sorted(
                line_items, key=lambda item: abs(item["ytd26"]), reverse=True
            )[:8]
        ],
    }

    # ------------------------------------------------------------------
    # 4. Cash_Flow -> cash_flow, cf_monthly_2026
    # ------------------------------------------------------------------
    ws_cf = wb["Cash_Flow"]
    cf_pending_note = str(ws_cf.cell(2, 1).value or "")
    cf_available = not cf_pending_note.startswith("PENDING:")
    cf_ytd: dict[str, float] = {}
    cf_monthly: dict[str, list[float]] = {}
    r = 4
    while r <= ws_cf.max_row:
        k = ws_cf.cell(r, 1).value
        if not k:
            break
        key = str(k).strip()
        cf_ytd[key] = _num(ws_cf.cell(r, 3).value, f"Cash_Flow!C{r}")
        cf_monthly[key] = [
            _num(ws_cf.cell(r, 4 + i).value, f"Cash_Flow!R{r}C{4 + i}")
            for i in range(len(months))
        ]
        r += 1

    other_wc_fields = [
        "wc_delta_undeposited",
        "wc_delta_employee_advances",
        "wc_delta_credit_cards",
        "wc_delta_accrued_expenses",
        "wc_delta_payroll_liabilities",
    ]
    cf_ytd["wc_delta_other"] = sum(cf_ytd[f] for f in other_wc_fields)
    cf_monthly["wc_delta_other"] = [
        sum(cf_monthly[f][i] for f in other_wc_fields) for i in range(len(months))
    ]
    # The source Cash_Flow "YTD" column can be one month stale (it held YTD
    # October for the Nov 2026 workbook). Derive the true YTD from the monthly
    # columns so YTD Jan-Nov ties to BS cash at 30 Nov.
    cf_ytd_derived: dict[str, float] = {}
    for key, arr in cf_monthly.items():
        if not arr:
            cf_ytd_derived[key] = 0.0
        elif key == "opening_cash":
            cf_ytd_derived[key] = arr[0]
        elif key in ("closing_cash", "reconciliation_check"):
            cf_ytd_derived[key] = arr[-1]
        else:
            cf_ytd_derived[key] = sum(arr)

    data["cash_flow"] = {
        "title": str(
            ws_cf.cell(1, 1).value or "Statement of Cash Flows (Indirect Method)"
        ),
        "cf_available": cf_available,
        **cf_ytd_derived,
        "months": months,
        "monthly": cf_monthly,
    }

    # Cash-flow driver detail for the CFO waterfall and Nov-vs-Oct table.
    cfo_driver_defs = [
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

    def _sum_upto(key: str, count: int | None) -> float:
        arr = cf_monthly.get(key) or []
        return sum(arr if count is None else arr[:count])

    def _cf_view(count: int | None, closing_idx: int) -> dict[str, Any]:
        drivers = {
            key: _sum_upto(key, count) for key, _label, _short in cfo_driver_defs
        }
        return {
            "opening_cash": float((cf_monthly.get("opening_cash") or [0.0])[0]),
            "closing_cash": float(
                (cf_monthly.get("closing_cash") or [0.0])[closing_idx]
            ),
            "net_cfo": _sum_upto("net_cfo", count),
            "net_cfi": _sum_upto("net_cfi", count),
            "net_cff": _sum_upto("net_cff", count),
            "net_change_cash": _sum_upto("net_change_cash", count),
            "drivers": drivers,
        }

    nov_view = _cf_view(None, -1)
    oct_view = _cf_view(max(0, len(months) - 1), -2)
    data["cash_flow_ytd"] = {
        "nov": nov_view,
        "oct": oct_view,
        "driver_labels": [
            {"key": key, "label": label, "short": short}
            for key, label, short in cfo_driver_defs
        ],
    }

    data["cf_monthly_2026"] = [
        {
            "month": m_lbl,
            "cfo": cf_monthly["net_cfo"][i],
            "cfi": cf_monthly["net_cfi"][i],
            "cff": cf_monthly["net_cff"][i],
        }
        for i, m_lbl in enumerate(months)
    ]

    # ------------------------------------------------------------------
    # 5. AR_AP_BS -> balance_sheet, bs_2025_oct, inv_trend_2025, ar_aging, ap_aging
    # ------------------------------------------------------------------
    ws_bs = wb["AR_AP_BS"]
    bs_raw = _read_kv_block(ws_bs, 4, val_col=3)
    data["balance_sheet"] = {
        "as_of": latest_month,
        **{k: v for k, v in bs_raw.items() if not k.startswith("lt_")},
        "lt_loans": {
            "east_west_1": bs_raw["lt_east_west_1"],
            "east_west_2": bs_raw["lt_east_west_2"],
            "dan_d_foods_ltd": bs_raw["lt_dan_d_foods_ltd"],
            "danway": bs_raw["lt_danway"],
            "ddp_llc": bs_raw["lt_ddp_llc"],
            "horseshoe": bs_raw["lt_horseshoe"],
        },
    }

    bs25_sec = _find_section_row(ws_bs, "2025 Baseline")
    bs25_kv = _read_kv_block(ws_bs, bs25_sec + 2, val_col=3)
    data["bs_2025_oct"] = {
        "cash": bs25_kv.get("bs25_cash", 0.0),
        "ar": bs25_kv.get("bs25_ar", 0.0),
        "inventory": bs25_kv.get("bs25_inventory", 0.0),
        "total_current_assets": bs25_kv.get("bs25_total_ca", 0.0),
    }
    data["inv_trend_2025"] = [
        {"month": f"{mn} 2025", "inventory": bs25_kv.get(f"inv25_{mn}", 0.0)}
        for mn in ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct"]
    ]

    # AR Aging
    ar_sec = _find_section_row(ws_bs, "AR Aging Detail")
    ar_r = ar_sec + 2
    ar_rows = []
    ar_totals = {}
    while ar_r <= ws_bs.max_row:
        name = ws_bs.cell(ar_r, 1).value
        if not name:
            break
        n_str = str(name).strip()
        if n_str == "AR_REPORTED_TOTAL":
            ar_totals.update(
                {
                    "current": _num(ws_bs.cell(ar_r, 2).value, f"AR_AP_BS!B{ar_r}"),
                    "d1_30": _num(ws_bs.cell(ar_r, 3).value, f"AR_AP_BS!C{ar_r}"),
                    "d31_60": _num(ws_bs.cell(ar_r, 4).value, f"AR_AP_BS!D{ar_r}"),
                    "d61_90": _num(ws_bs.cell(ar_r, 5).value, f"AR_AP_BS!E{ar_r}"),
                    "over90": _num(ws_bs.cell(ar_r, 6).value, f"AR_AP_BS!F{ar_r}"),
                    "total": _num(ws_bs.cell(ar_r, 7).value, f"AR_AP_BS!G{ar_r}"),
                }
            )
        elif n_str == "AR_INTERCOMPANY":
            ar_totals["intercompany"] = _num(
                ws_bs.cell(ar_r, 7).value, f"AR_AP_BS!G{ar_r}"
            )
        elif n_str == "AR_THIRD_PARTY":
            ar_totals["third_party"] = _num(
                ws_bs.cell(ar_r, 7).value, f"AR_AP_BS!G{ar_r}"
            )
        else:
            ar_rows.append(
                {
                    "name": n_str,
                    "current": _num(ws_bs.cell(ar_r, 2).value, f"AR_AP_BS!B{ar_r}"),
                    "d1_30": _num(ws_bs.cell(ar_r, 3).value, f"AR_AP_BS!C{ar_r}"),
                    "d31_60": _num(ws_bs.cell(ar_r, 4).value, f"AR_AP_BS!D{ar_r}"),
                    "d61_90": _num(ws_bs.cell(ar_r, 5).value, f"AR_AP_BS!E{ar_r}"),
                    "over90": _num(ws_bs.cell(ar_r, 6).value, f"AR_AP_BS!F{ar_r}"),
                    "total": _num(ws_bs.cell(ar_r, 7).value, f"AR_AP_BS!G{ar_r}"),
                    "nature": str(ws_bs.cell(ar_r, 8).value or "3rd Party"),
                }
            )
        ar_r += 1

    ar_rows.sort(key=lambda x: x["total"], reverse=True)
    ar_3rd = empty_buckets()
    ar_ico = empty_buckets()
    for row in ar_rows:
        row["nature"] = "Interco" if is_intercompany_row(row, "ar") else "3rd Party"
        add_row_to_buckets(ar_ico if row["nature"] == "Interco" else ar_3rd, row)
    ar_3rd = with_pcts(ar_3rd)
    ar_ico = with_pcts(ar_ico)
    ar_3rd_rows = [row for row in ar_rows if row["nature"] != "Interco"]
    ar_3rd_tot = ar_3rd["total"] or 1.0
    data["ar_aging"] = {
        "rows": ar_rows,
        "third_party_buckets": ar_3rd,
        "interco_buckets": ar_ico,
        "ex_intercompany_buckets": dict(ar_3rd),
        "top_third_party": [
            {
                "name": row["name"],
                "total": row["total"],
                "prime": row["current"] + row["d1_30"],
                "over90": row["over90"],
                "share_pct": row["total"] / ar_3rd_tot,
            }
            for row in ar_3rd_rows[:7]
        ],
        "totals": ar_totals,
    }
    _require_reconciles(
        "AR reported total vs third-party + intercompany buckets",
        ar_3rd["total"] + ar_ico["total"],
        ar_totals["total"],
    )

    # AP Aging
    ap_sec = _find_section_row(ws_bs, "AP Aging Detail")
    ap_r = ap_sec + 2
    ap_rows = []
    ap_totals = {}
    while ap_r <= ws_bs.max_row:
        name = ws_bs.cell(ap_r, 1).value
        if not name:
            break
        n_str = str(name).strip()
        if n_str == "AP_REPORTED_TOTAL":
            ap_totals.update(
                {
                    "current": _num(ws_bs.cell(ap_r, 2).value, f"AR_AP_BS!B{ap_r}"),
                    "d1_30": _num(ws_bs.cell(ap_r, 3).value, f"AR_AP_BS!C{ap_r}"),
                    "d31_60": _num(ws_bs.cell(ap_r, 4).value, f"AR_AP_BS!D{ap_r}"),
                    "d61_90": _num(ws_bs.cell(ap_r, 5).value, f"AR_AP_BS!E{ap_r}"),
                    "over90": _num(ws_bs.cell(ap_r, 6).value, f"AR_AP_BS!F{ap_r}"),
                    "total": _num(ws_bs.cell(ap_r, 7).value, f"AR_AP_BS!G{ap_r}"),
                }
            )
        elif n_str == "AP_ADVANCE_SUPPLIER":
            ap_totals["advance_to_supplier"] = _num(
                ws_bs.cell(ap_r, 7).value, f"AR_AP_BS!G{ap_r}"
            )
        elif n_str == "AP_INTERCOMPANY":
            ap_totals["intercompany"] = _num(
                ws_bs.cell(ap_r, 7).value, f"AR_AP_BS!G{ap_r}"
            )
        elif n_str == "AP_PAYABLE_3RD":
            ap_totals["payable_to_3rd"] = _num(
                ws_bs.cell(ap_r, 7).value, f"AR_AP_BS!G{ap_r}"
            )
        else:
            ap_rows.append(
                {
                    "name": n_str,
                    "current": _num(ws_bs.cell(ap_r, 2).value, f"AR_AP_BS!B{ap_r}"),
                    "d1_30": _num(ws_bs.cell(ap_r, 3).value, f"AR_AP_BS!C{ap_r}"),
                    "d31_60": _num(ws_bs.cell(ap_r, 4).value, f"AR_AP_BS!D{ap_r}"),
                    "d61_90": _num(ws_bs.cell(ap_r, 5).value, f"AR_AP_BS!E{ap_r}"),
                    "over90": _num(ws_bs.cell(ap_r, 6).value, f"AR_AP_BS!F{ap_r}"),
                    "total": _num(ws_bs.cell(ap_r, 7).value, f"AR_AP_BS!G{ap_r}"),
                    "kind": str(ws_bs.cell(ap_r, 8).value or "3rd Party"),
                }
            )
        ap_r += 1

    ap_rows.sort(key=lambda x: x["total"], reverse=True)
    ap_3rd = empty_buckets()
    ap_ico = empty_buckets()
    ap_adv = empty_buckets()
    ap_ex_interco = empty_buckets()
    for row in ap_rows:
        raw_kind = row["kind"]
        if is_intercompany_row(row, "ap"):
            row["kind"] = "Interco"
            add_row_to_buckets(ap_ico, row)
            continue
        if "advance" in raw_kind.casefold():
            row["kind"] = "Advance to supplier"
            add_row_to_buckets(ap_adv, row)
        else:
            row["kind"] = "3rd Party"
            add_row_to_buckets(ap_3rd, row)
        add_row_to_buckets(ap_ex_interco, row)
    ap_3rd = with_pcts(ap_3rd)
    ap_ico = with_pcts(ap_ico)
    ap_ex_interco = with_pcts(ap_ex_interco)
    ap_3rd_rows = [
        row for row in ap_rows if row["kind"] == "3rd Party" and row["total"] > 0
    ]
    ap_3rd_tot = ap_3rd["total"] or 1.0
    data["ap_aging"] = {
        "rows": ap_rows,
        "third_party_buckets": ap_3rd,
        "interco_buckets": ap_ico,
        "advances_buckets": ap_adv,
        "ex_intercompany_buckets": ap_ex_interco,
        "top_third_party": [
            {
                "name": row["name"],
                "total": row["total"],
                "current": row["current"],
                "over90": row["over90"],
                "share_pct": row["total"] / ap_3rd_tot,
            }
            for row in ap_3rd_rows[:7]
        ],
        "totals": ap_totals,
    }
    _require_reconciles(
        "AP reported total vs third-party + advances + intercompany buckets",
        ap_3rd["total"] + ap_adv["total"] + ap_ico["total"],
        ap_totals["total"],
    )

    # ------------------------------------------------------------------
    # 6. Top_Customer_SKU -> inventory_breakdown, hr_payroll, top_customers, top_items, inventory_skus, customers_2025_pivot
    # ------------------------------------------------------------------
    ws_top = wb["Top_Customer_SKU"]
    data["inventory_breakdown"] = _read_kv_block(ws_top, 4, val_col=3)

    hr_sec = _find_section_row(ws_top, "HR & Payroll")
    hr_m = _read_kv_block(ws_top, hr_sec + 2, val_col=3)
    hr_y26 = _read_kv_block(ws_top, hr_sec + 2, val_col=4)
    hr_y25 = _read_kv_block(ws_top, hr_sec + 2, val_col=5)
    data["hr_payroll"] = {
        "monthly_oct": {
            "direct_labor": hr_m["direct_labor"],
            "direct_labor_base": hr_m["direct_labor_base"],
            "direct_labor_taxes": hr_m["direct_labor_taxes"],
            "production_payroll": hr_m["production_payroll"],
            "admin_payroll": hr_m["admin_payroll"],
            "payroll_processing_fees": hr_m["payroll_processing_fees"],
            "total_labor_oct": hr_m["direct_labor"]
            + hr_m["production_payroll"]
            + hr_m["admin_payroll"],
        },
        "ytd": {
            "direct_labor": hr_y26["direct_labor"],
            "direct_labor_prior": hr_y25["direct_labor"],
            "production_payroll": hr_y26["production_payroll"],
            "production_payroll_prior": hr_y25["production_payroll"],
            "admin_payroll": hr_y26["admin_payroll"],
            "admin_payroll_prior": hr_y25["admin_payroll"],
            "payroll_processing_fees": hr_y26["payroll_processing_fees"],
            "payroll_processing_fees_prior": hr_y25["payroll_processing_fees"],
            "total_labor_ytd26": hr_y26["direct_labor"]
            + hr_y26["production_payroll"]
            + hr_y26["admin_payroll"],
            "total_labor_ytd25": hr_y25["direct_labor"]
            + hr_y25["production_payroll"]
            + hr_y25["admin_payroll"],
        },
    }

    cust_sec = _find_section_row(ws_top, "Top Customers")
    cr = cust_sec + 2
    top_customers = []
    total_sales_cust = 0.0
    while cr <= ws_top.max_row:
        cname = ws_top.cell(cr, 1).value
        if not cname:
            break
        if str(cname).strip() == "TOTAL_CUSTOMERS":
            total_sales_cust = _num(ws_top.cell(cr, 2).value, f"Top_Customer_SKU!B{cr}")
            break
        top_customers.append(
            {
                "name": str(cname).strip(),
                "sales": _num(ws_top.cell(cr, 2).value, f"Top_Customer_SKU!B{cr}"),
                "cost": _num(ws_top.cell(cr, 3).value, f"Top_Customer_SKU!C{cr}"),
                "gp": _num(ws_top.cell(cr, 4).value, f"Top_Customer_SKU!D{cr}"),
                "gm_pct": _num(ws_top.cell(cr, 5).value, f"Top_Customer_SKU!E{cr}"),
                "share_pct": _num(ws_top.cell(cr, 6).value, f"Top_Customer_SKU!F{cr}"),
            }
        )
        cr += 1
    data["top_customers"] = top_customers
    data["total_sales_cust"] = total_sales_cust

    item_sec = _find_section_row(ws_top, "Top Items")
    ir = item_sec + 2
    top_items = []
    total_item_sales = 0.0
    while ir <= ws_top.max_row:
        iname = ws_top.cell(ir, 1).value
        if not iname:
            break
        if str(iname).strip() == "TOTAL_ITEMS":
            total_item_sales = _num(ws_top.cell(ir, 2).value, f"Top_Customer_SKU!B{ir}")
            break
        top_items.append(
            {
                "name": str(iname).strip(),
                "sales": _num(ws_top.cell(ir, 2).value, f"Top_Customer_SKU!B{ir}"),
                "cogs": _num(ws_top.cell(ir, 3).value, f"Top_Customer_SKU!C{ir}"),
                "gp": _num(ws_top.cell(ir, 4).value, f"Top_Customer_SKU!D{ir}"),
                "gm_pct": _num(ws_top.cell(ir, 5).value, f"Top_Customer_SKU!E{ir}"),
                "share_pct": _num(ws_top.cell(ir, 6).value, f"Top_Customer_SKU!F{ir}"),
            }
        )
        ir += 1
    data["top_items"] = top_items
    data["total_item_sales"] = total_item_sales

    sku_sec = _find_section_row(ws_top, "Inventory SKUs")
    sr = sku_sec + 2
    inventory_skus = []
    inventory_sku_total = 0.0
    while sr <= ws_top.max_row:
        sname = ws_top.cell(sr, 1).value
        if not sname:
            break
        if str(sname).strip() == "TOTAL_INVENTORY_SKUS":
            inventory_sku_total = _num(
                ws_top.cell(sr, 2).value, f"Top_Customer_SKU!B{sr}"
            )
            break
        inventory_skus.append(
            {
                "name": str(sname).strip(),
                "asset_value": _num(
                    ws_top.cell(sr, 2).value, f"Top_Customer_SKU!B{sr}"
                ),
            }
        )
        sr += 1
    data["inventory_skus"] = inventory_skus
    data["inventory_sku_total"] = inventory_sku_total

    customers_2025_pivot = []
    try:
        piv_sec = _find_section_row(ws_top, "2025 Top Customers")
        pr = piv_sec + 2
        while pr <= ws_top.max_row:
            pname = ws_top.cell(pr, 1).value
            if not pname:
                break
            customers_2025_pivot.append(
                {
                    "name": str(pname).strip(),
                    "revenue": _num(
                        ws_top.cell(pr, 2).value, f"Top_Customer_SKU!B{pr}"
                    ),
                    "share": _num(ws_top.cell(pr, 3).value, f"Top_Customer_SKU!C{pr}"),
                }
            )
            pr += 1
    except ValueError:
        pass
    data["customers_2025_pivot"] = customers_2025_pivot

    sales_mix_yoy: dict[str, Any] = {
        "available": False,
        "reason": "prior_year_sales_detail_missing",
        "items": [],
        "customers": [],
        "totals": {},
        "reconciliation": [],
    }
    if "Sales_Mix_YoY" in wb.sheetnames:
        ws_mix = wb["Sales_Mix_YoY"]
        mix_status = str(ws_mix.cell(3, 2).value or "").strip()
        if mix_status and mix_status != "MISSING_PRIOR_YEAR_DETAIL":
            sales_mix_yoy = {
                "available": True,
                "status": mix_status,
                "source": {
                    "file": str(ws_mix.cell(4, 2).value or "").strip(),
                    "sha256": str(ws_mix.cell(5, 2).value or "").strip(),
                    "sheet": str(ws_mix.cell(6, 2).value or "").strip(),
                    "prior_period": str(ws_mix.cell(7, 2).value or "").strip(),
                },
                "basis": str(ws_mix.cell(8, 2).value or "").strip(),
                "totals": {
                    "sales_2025": _num(ws_mix.cell(9, 2).value, "Sales_Mix_YoY!B9"),
                    "sales_2026": _num(ws_mix.cell(10, 2).value, "Sales_Mix_YoY!B10"),
                    "customers_2025": int(
                        _num(ws_mix.cell(11, 2).value, "Sales_Mix_YoY!B11")
                    ),
                    "customers_2026": int(
                        _num(ws_mix.cell(12, 2).value, "Sales_Mix_YoY!B12")
                    ),
                    "skus_2025": int(
                        _num(ws_mix.cell(13, 2).value, "Sales_Mix_YoY!B13")
                    ),
                    "skus_2026": int(
                        _num(ws_mix.cell(14, 2).value, "Sales_Mix_YoY!B14")
                    ),
                },
                "coverage_note": str(ws_mix.cell(15, 2).value or "").strip(),
                "reconciliation": [],
                "items": [],
                "customers": [],
            }
            try:
                recon_sec = _find_section_row(ws_mix, "Reconciliation & Basis")
                rr = recon_sec + 2
                while rr <= ws_mix.max_row:
                    metric = ws_mix.cell(rr, 1).value
                    if not metric:
                        break
                    raw_val = ws_mix.cell(rr, 2).value
                    metric_txt = str(metric).strip()
                    if metric_txt.startswith(
                        "Eligible coverage vs FS Total Revenue"
                    ) and isinstance(raw_val, (int, float)):
                        if "2025" in metric_txt:
                            sales_mix_yoy["coverage_2025"] = float(raw_val)
                        elif "2026" in metric_txt:
                            sales_mix_yoy["coverage_2026"] = float(raw_val)
                    sales_mix_yoy["reconciliation"].append(
                        {
                            "metric": metric_txt,
                            "value": raw_val
                            if isinstance(raw_val, (int, float))
                            else str(raw_val or ""),
                            "rows": ws_mix.cell(rr, 3).value,
                            "note": str(ws_mix.cell(rr, 4).value or "").strip(),
                        }
                    )
                    rr += 1
            except ValueError:
                pass

            def _parse_mix_rows(section_name: str) -> list[dict[str, Any]]:
                out: list[dict[str, Any]] = []
                try:
                    sec = _find_section_row(ws_mix, section_name)
                except ValueError:
                    return out
                row_i = sec + 2
                while row_i <= ws_mix.max_row:
                    nm = ws_mix.cell(row_i, 1).value
                    if not nm or str(nm).strip() == "TOTAL":
                        break
                    out.append(
                        {
                            "name": str(nm).strip(),
                            "sales_2025": _num(
                                ws_mix.cell(row_i, 2).value, f"Sales_Mix_YoY!B{row_i}"
                            ),
                            "share_2025": _num(
                                ws_mix.cell(row_i, 3).value, f"Sales_Mix_YoY!C{row_i}"
                            ),
                            "sales_2026": _num(
                                ws_mix.cell(row_i, 4).value, f"Sales_Mix_YoY!D{row_i}"
                            ),
                            "share_2026": _num(
                                ws_mix.cell(row_i, 5).value, f"Sales_Mix_YoY!E{row_i}"
                            ),
                            "delta_share_pp": _num(
                                ws_mix.cell(row_i, 6).value, f"Sales_Mix_YoY!F{row_i}"
                            ),
                            "gm_pct_2026": _num(
                                ws_mix.cell(row_i, 7).value, f"Sales_Mix_YoY!G{row_i}"
                            ),
                            "gm_pct_2025": _num(
                                ws_mix.cell(row_i, 8).value, f"Sales_Mix_YoY!H{row_i}"
                            ),
                            "delta_sales": _num(
                                ws_mix.cell(row_i, 9).value, f"Sales_Mix_YoY!I{row_i}"
                            ),
                            "status": str(ws_mix.cell(row_i, 10).value or "").strip(),
                            "code": str(ws_mix.cell(row_i, 11).value or "").strip(),
                        }
                    )
                    row_i += 1
                return out

            sales_mix_yoy["items"] = _parse_mix_rows("SKU Mix YoY")
            sales_mix_yoy["customers"] = _parse_mix_rows("Customer Mix YoY")
            if not sales_mix_yoy["items"] and not sales_mix_yoy["customers"]:
                sales_mix_yoy = {
                    "available": False,
                    "reason": "prior_year_sales_detail_missing",
                    "items": [],
                    "customers": [],
                    "totals": {},
                    "reconciliation": [],
                }
    if sales_mix_yoy.get("available"):
        totals = sales_mix_yoy["totals"]
        for kind in ("items", "customers"):
            rows = sales_mix_yoy[kind]
            _require_reconciles(
                f"Sales mix {kind} sales_2025 vs prior-year eligible total",
                sum(float(r.get("sales_2025") or 0.0) for r in rows),
                float(totals.get("sales_2025") or 0.0),
            )
            _require_reconciles(
                f"Sales mix {kind} sales_2026 vs current-year eligible total",
                sum(float(r.get("sales_2026") or 0.0) for r in rows),
                float(totals.get("sales_2026") or 0.0),
            )
        for kind in ("items", "customers"):
            rows = sales_mix_yoy[kind]
            _require_reconciles(
                f"Sales mix {kind} share_2025 sum vs 1",
                sum(float(r.get("share_2025") or 0.0) for r in rows),
                1.0,
                tolerance=0.02,
            )
            _require_reconciles(
                f"Sales mix {kind} share_2026 sum vs 1",
                sum(float(r.get("share_2026") or 0.0) for r in rows),
                1.0,
                tolerance=0.02,
            )
            _require_reconciles(
                f"Sales mix {kind} delta share pp sum vs 0",
                sum(float(r.get("delta_share_pp") or 0.0) for r in rows),
                0.0,
                tolerance=0.1,
            )
    data["sales_mix_yoy"] = sales_mix_yoy

    sales_top5_nov: dict[str, Any] = {
        "available": False,
        "reason": "top5_nov_sheet_missing",
        "skus_2025": [],
        "skus_2026": [],
        "customers_2025": [],
        "customers_2026": [],
    }
    if "Sales_Top5_Nov" in wb.sheetnames:
        ws_top = wb["Sales_Top5_Nov"]
        top_status = str(ws_top.cell(3, 2).value or "").strip()
        if top_status == "READY":
            prior_period_txt = str(ws_top.cell(6, 2).value or "").strip()
            current_period_txt = str(ws_top.cell(7, 2).value or "").strip()
            prior_year_txt = prior_period_txt[:4] or str(
                int(str(latest_month).split()[-1]) - 1
            )
            current_year_txt = (
                current_period_txt.split()[-1]
                if current_period_txt
                else str(int(prior_year_txt) + 1)
            )
            sales_top5_nov = {
                "available": True,
                "status": top_status,
                "source": {
                    "file": str(ws_top.cell(4, 2).value or "").strip(),
                    "sha256": str(ws_top.cell(5, 2).value or "").strip(),
                    "prior_period": prior_period_txt,
                    "current_period": current_period_txt,
                },
                "basis": str(ws_top.cell(8, 2).value or "").strip(),
                "totals": {
                    "sales_2025": _num(ws_top.cell(9, 2).value, "Sales_Top5_Nov!B9"),
                    "sales_2026": _num(ws_top.cell(10, 2).value, "Sales_Top5_Nov!B10"),
                },
                "skus_2025": [],
                "skus_2026": [],
                "customers_2025": [],
                "customers_2026": [],
            }

            def _find_top5_section(prefix: str, year_txt: str) -> int | None:
                for r_i in range(1, ws_top.max_row + 1):
                    v = ws_top.cell(r_i, 1).value
                    if v and str(v).strip().startswith(prefix) and year_txt in str(v):
                        return r_i
                return None

            def _parse_top5(
                prefix: str, year_txt: str, is_sku: bool
            ) -> list[dict[str, Any]]:
                out: list[dict[str, Any]] = []
                sec = _find_top5_section(prefix, year_txt)
                if sec is None:
                    return out
                row_i = sec + 2
                while row_i <= ws_top.max_row:
                    rank_val = ws_top.cell(row_i, 1).value
                    if not isinstance(rank_val, (int, float)):
                        break
                    name = str(ws_top.cell(row_i, 2).value or "").strip()
                    if not name:
                        break
                    if is_sku:
                        out.append(
                            {
                                "rank": int(rank_val),
                                "name": name,
                                "code": str(ws_top.cell(row_i, 3).value or "").strip(),
                                "sales": _num(
                                    ws_top.cell(row_i, 4).value,
                                    f"Sales_Top5_Nov!D{row_i}",
                                ),
                                "share": _num(
                                    ws_top.cell(row_i, 5).value,
                                    f"Sales_Top5_Nov!E{row_i}",
                                ),
                                "gm_pct": _num(
                                    ws_top.cell(row_i, 6).value,
                                    f"Sales_Top5_Nov!F{row_i}",
                                ),
                            }
                        )
                    else:
                        out.append(
                            {
                                "rank": int(rank_val),
                                "name": name,
                                "code": "",
                                "sales": _num(
                                    ws_top.cell(row_i, 3).value,
                                    f"Sales_Top5_Nov!C{row_i}",
                                ),
                                "share": _num(
                                    ws_top.cell(row_i, 4).value,
                                    f"Sales_Top5_Nov!D{row_i}",
                                ),
                                "gm_pct": _num(
                                    ws_top.cell(row_i, 5).value,
                                    f"Sales_Top5_Nov!E{row_i}",
                                ),
                            }
                        )
                    row_i += 1
                return out

            sales_top5_nov["skus_2025"] = _parse_top5(
                "Top 5 SKUs", prior_year_txt, True
            )
            sales_top5_nov["skus_2026"] = _parse_top5(
                "Top 5 SKUs", current_year_txt, True
            )
            sales_top5_nov["customers_2025"] = _parse_top5(
                "Top 5 Customers", prior_year_txt, False
            )
            sales_top5_nov["customers_2026"] = _parse_top5(
                "Top 5 Customers", current_year_txt, False
            )

    if sales_top5_nov.get("available") and sales_mix_yoy.get("available"):
        top_map = [
            ("skus_2025", "items", "sales_2025"),
            ("skus_2026", "items", "sales_2026"),
            ("customers_2025", "customers", "sales_2025"),
            ("customers_2026", "customers", "sales_2026"),
        ]
        for top_key, mix_key, sales_field in top_map:
            top_rows = sales_top5_nov[top_key]
            mix_rows = sales_mix_yoy[mix_key]
            expected = sorted(
                [r for r in mix_rows if float(r.get(sales_field) or 0.0) > 0],
                key=lambda r: (
                    -float(r.get(sales_field) or 0.0),
                    str(r.get("name", "")).casefold(),
                ),
            )[:5]
            _require_reconciles(
                f"Top 5 {top_key} count vs mix top 5",
                len(top_rows),
                len(expected),
                tolerance=0.0,
            )
            _require_reconciles(
                f"Top 5 {top_key} sales sum vs mix top 5",
                sum(float(r.get("sales") or 0.0) for r in top_rows),
                sum(float(r.get(sales_field) or 0.0) for r in expected),
            )
            if expected:
                _require_reconciles(
                    f"Top 5 {top_key} top 1 vs mix top 1",
                    float(top_rows[0].get("sales") or 0.0) if top_rows else 0.0,
                    float(expected[0].get(sales_field) or 0.0),
                )
            year_suffix = "2025" if sales_field == "sales_2025" else "2026"
            share_field = f"share_{year_suffix}"
            gm_field = f"gm_pct_{year_suffix}"
            for rank, top_row in enumerate(top_rows, start=1):
                if rank > len(expected):
                    break
                exp_row = expected[rank - 1]
                if top_row.get("name") != exp_row.get("name"):
                    raise MissingDataError(
                        what=f"Top 5 {top_key} rank {rank} name mismatch",
                        where="DOAU_Viz_YYYY-MM.xlsx (Sales_Top5_Nov)",
                        why=(
                            f"Top 5 row name {top_row.get('name')!r} does not match "
                            f"Sales_Mix_YoY row {exp_row.get('name')!r} at rank {rank}."
                        ),
                        fix_hint="Check the Top 5 block links to Sales_Mix_YoY.",
                    )
                _require_reconciles(
                    f"Top 5 {top_key} rank {rank} share vs mix",
                    float(top_row.get("share") or 0.0),
                    float(exp_row.get(share_field) or 0.0),
                    tolerance=0.001,
                )
                _require_reconciles(
                    f"Top 5 {top_key} rank {rank} GM% vs mix",
                    float(top_row.get("gm_pct") or 0.0),
                    float(exp_row.get(gm_field) or 0.0),
                    tolerance=0.001,
                )
            for prev, curr in zip(top_rows, top_rows[1:]):
                if (
                    float(curr.get("sales") or 0.0)
                    > float(prev.get("sales") or 0.0) + 0.01
                ):
                    raise MissingDataError(
                        what=f"Top 5 {top_key} is not sorted descending by sales",
                        where="DOAU_Viz_YYYY-MM.xlsx (Sales_Top5_Nov)",
                        why=f"Row {curr.get('rank')} sales exceeds previous rank.",
                        fix_hint="Check the Top 5 block formulas in Sales_Top5_Nov.",
                    )

    data["sales_top5_nov"] = sales_top5_nov

    # ------------------------------------------------------------------
    # 7. Accounting Reconciliation Checks & Metadata
    # ------------------------------------------------------------------
    monthly_revenue_total = sum(m["revenue"] for m in monthly_trend)
    _require_reconciles(
        "Monthly revenue total vs YTD P&L revenue",
        monthly_revenue_total,
        data["ytd_summary"]["revenue_ytd26"],
    )
    if py_months_ytd:
        _require_reconciles(
            "2025 monthly revenue total vs YTD 2025 P&L revenue",
            sum(float(m.get("revenue") or 0.0) for m in py_months_ytd),
            data["ytd_summary"]["revenue_ytd25"],
        )
        if all("gross_profit" in m for m in py_months_ytd):
            _require_reconciles(
                "2025 monthly gross profit total vs YTD 2025 gross profit",
                sum(float(m.get("gross_profit") or 0.0) for m in py_months_ytd),
                data["ytd_summary"]["gross_profit_ytd25"],
            )
        if all("total_opex" in m for m in py_months_ytd):
            _require_reconciles(
                "2025 monthly OPEX total vs YTD 2025 OPEX",
                sum(float(m.get("total_opex") or 0.0) for m in py_months_ytd),
                data["ytd_summary"]["total_opex_ytd25"],
            )
        if all("ebitda" in m for m in py_months_ytd):
            _require_reconciles(
                "2025 monthly EBITDA total vs YTD 2025 EBITDA",
                sum(float(m.get("ebitda") or 0.0) for m in py_months_ytd),
                data["ytd_summary"].get("ebitda_ytd25", 0.0),
            )
    if cumulative_yoy:
        ytd_row = cumulative_yoy[-1]
        _require_reconciles(
            "Cumulative YoY YTD revenue 2025 vs YTD 2025 P&L revenue",
            float(ytd_row.get("revenue_2025") or 0.0),
            data["ytd_summary"]["revenue_ytd25"],
        )
        _require_reconciles(
            "Cumulative YoY YTD revenue 2026 vs YTD 2026 P&L revenue",
            float(ytd_row.get("revenue_2026") or 0.0),
            data["ytd_summary"]["revenue_ytd26"],
        )
        if "ebitda_ytd25" in data["ytd_summary"]:
            _require_reconciles(
                "Cumulative YoY YTD EBITDA 2025 vs YTD 2025 EBITDA",
                float(ytd_row.get("ebitda_2025") or 0.0),
                data["ytd_summary"]["ebitda_ytd25"],
            )
            _require_reconciles(
                "Cumulative YoY YTD EBITDA 2026 vs YTD 2026 EBITDA",
                float(ytd_row.get("ebitda_2026") or 0.0),
                data["ytd_summary"]["ebitda_ytd26"],
            )
    _require_reconciles(
        "YTD gross profit vs revenue less COGS",
        data["ytd_summary"]["revenue_ytd26"] - data["ytd_summary"]["cogs_ytd26"],
        data["ytd_summary"]["gross_profit_ytd26"],
    )
    _require_reconciles(
        "Balance Sheet assets vs liabilities and equity",
        data["balance_sheet"]["total_assets"],
        data["balance_sheet"]["total_liabilities_and_equity"],
    )
    _require_reconciles(
        "AR aging total vs Balance Sheet net AR",
        data["ar_aging"]["totals"]["total"],
        data["balance_sheet"]["ar_net"],
    )
    _require_reconciles(
        "AP aging total vs Balance Sheet accounts payable",
        data["ap_aging"]["totals"]["total"],
        data["balance_sheet"]["accounts_payable"],
    )
    _require_reconciles(
        "Inventory SKU total vs INV sheet total",
        inventory_sku_total,
        data["inventory_breakdown"]["total_inventory_asset_value"],
    )
    _cfy_nov = (data.get("cash_flow_ytd") or {}).get("nov") or {}
    if _cfy_nov:
        _require_reconciles(
            "Cash flow drivers total vs Net CFO YTD Nov",
            sum((_cfy_nov.get("drivers") or {}).values()),
            _cfy_nov.get("net_cfo", 0.0),
        )
        _require_reconciles(
            "Cash flow opening + CFO + CFI + CFF vs closing YTD Nov",
            float(_cfy_nov.get("opening_cash") or 0.0)
            + float(_cfy_nov.get("net_cfo") or 0.0)
            + float(_cfy_nov.get("net_cfi") or 0.0)
            + float(_cfy_nov.get("net_cff") or 0.0),
            _cfy_nov.get("closing_cash", 0.0),
        )
        _require_reconciles(
            "Cash flow closing YTD Nov vs Balance Sheet cash",
            _cfy_nov.get("closing_cash", 0.0),
            data["balance_sheet"]["cash_and_equiv"],
        )

    twelve_month_check: dict[str, Any] = {
        "sheet_present": "12M_Check" in wb.sheetnames,
        "months_available": len(months),
        "months_missing": max(0, 12 - len(months)),
        "top_items_basis": "MONTH",
        "top_customers_basis": "MONTH",
        "cogs_monthly_points": len(data.get("cogs_monthly") or []),
    }
    sales_recon: dict[str, Any] = {}
    if "12M_Check" in wb.sheetnames:
        ws_chk = wb["12M_Check"]
        pos_checks = []
        top5_checks: dict[str, str] = {}
        for rr in range(1, ws_chk.max_row + 1):
            metric = str(ws_chk.cell(rr, 1).value or "").strip()
            status = str(ws_chk.cell(rr, 17).value or "").strip()
            if metric and status in {"PASS", "FAIL", "INFO"}:
                pos_checks.append({"metric": metric, "status": status})
            if metric.startswith("Top 5 "):
                top5_status = str(ws_chk.cell(rr, 4).value or "").strip()
                if top5_status in {"PASS", "FAIL"}:
                    top5_checks[metric] = top5_status
            label_map = {
                "Sales by cust raw rows (incl. header)": "raw_rows",
                "Sales by cust raw data rows": "raw_data_rows",
                "Excluded rows (Total cost = 0)": "excluded_rows",
                "Excluded sales amount (Total cost = 0)": "excluded_sales",
                "Eligible rows (Total cost != 0)": "eligible_rows",
                "Eligible sales amount (Total cost != 0)": "eligible_sales",
                "Negative-cost rows retained": "negative_cost_rows",
                "Negative-cost sales retained": "negative_cost_sales",
                "Intercompany rows excluded from third-party charts": "intercompany_rows",
                "Intercompany sales excluded from third-party charts": "intercompany_sales",
                "Third-party rows (chart population)": "third_party_rows",
                "Third-party sales (chart population)": "third_party_sales",
                "TOTAL_CUSTOMERS (third-party)": "total_customers",
                "TOTAL_ITEMS (third-party)": "total_items",
                "TOTAL_CUSTOMERS - TOTAL_ITEMS": "customer_minus_items",
                "Other revenue & adjustments (net) = Total Revenue - Eligible sales": "other_adjustments",
            }
            key = label_map.get(metric)
            if key:
                raw_v = ws_chk.cell(rr, 4).value
                sales_recon[key] = (
                    _num(raw_v, f"12M_Check!D{rr}")
                    if isinstance(raw_v, (int, float))
                    else 0.0
                )
                sales_recon[key + "_status"] = str(ws_chk.cell(rr, 5).value or "")
        twelve_month_check["position_checks"] = pos_checks
        twelve_month_check["sales_by_cust"] = sales_recon
        twelve_month_check["sales_top5_checks"] = top5_checks
        if sales_top5_nov.get("available"):
            if len(top5_checks) < 8:
                raise MissingDataError(
                    what=f"Expected 8 Top 5 checks in 12M_Check, found {len(top5_checks)}",
                    where="DOAU_Viz_YYYY-MM.xlsx (12M_Check)",
                    why="Sales_Top5_Nov is present but its reconciliation checks are missing.",
                    fix_hint="Rebuild DOAU_Viz with build_viz_workbook and recalc via Excel COM.",
                )
            failed_top5 = [k for k, v in top5_checks.items() if v == "FAIL"]
            if failed_top5:
                raise ValueError(
                    "Top 5 Nov reconciliation FAILED: " + ", ".join(sorted(failed_top5))
                )
        failed_sales_checks = [
            k[:-7]
            for k, v in sales_recon.items()
            if k.endswith("_status") and v == "FAIL"
        ]
        if failed_sales_checks:
            raise ValueError(
                "Sales by customer/product reconciliation FAILED: "
                + ", ".join(sorted(failed_sales_checks))
            )
    viz_name = os.path.basename(viz_path)
    data["report_metadata"] = {
        "reporting_period": latest_month,
        "viz_workbook": viz_name,
        "monthly_source": {"workbook": viz_name, "sheet": "Monthly_PnL"},
        "ytd_source": {"workbook": viz_name, "sheet": "KPI_Summary"},
        "balance_sheet_source": {"workbook": viz_name, "sheet": "AR_AP_BS"},
        "cash_flow_source": {"workbook": viz_name, "sheet": "Cash_Flow"},
        "yoy_source": {"workbook": viz_name, "sheet": "YoY_Comparison"},
        "sales_mix_source": {"workbook": viz_name, "sheet": "Sales_Mix_YoY"},
        "sales_top5_source": {"workbook": viz_name, "sheet": "Sales_Top5_Nov"},
    }
    data["data_quality"] = {
        "monthly_revenue_total": monthly_revenue_total,
        "monthly_revenue_ytd_difference": monthly_revenue_total
        - data["ytd_summary"]["revenue_ytd26"],
        "monthly_gross_profit_total": sum(m["gross_profit"] for m in monthly_trend),
        "ytd_gross_profit": data["ytd_summary"]["gross_profit_ytd26"],
        "monthly_ytd_gross_profit_difference": sum(
            m["gross_profit"] for m in monthly_trend
        )
        - data["ytd_summary"]["gross_profit_ytd26"],
        "balance_sheet_difference": data["balance_sheet"]["total_assets"]
        - data["balance_sheet"]["total_liabilities_and_equity"],
        "ar_aging_bs_net_difference": data["ar_aging"]["totals"]["total"]
        - data["balance_sheet"]["ar_net"],
        "ap_aging_bs_difference": data["ap_aging"]["totals"]["total"]
        - data["balance_sheet"]["accounts_payable"],
        "inventory_bs_difference": data["inventory_breakdown"]["bs_total_inventory"]
        - inventory_sku_total,
        "prior_year_monthly_comparison_available": len(series_2025) > 0,
        "prior_year_monthly_pnl_available": bool(
            py_months_ytd and all("ebitda" in m for m in py_months_ytd)
        ),
        "sales_mix_yoy_available": bool(sales_mix_yoy.get("available")),
        "sales_top5_nov_available": bool(sales_top5_nov.get("available")),
        "cf_available": cf_available,
        "headcount_data_available": False,
        "twelve_month_check": twelve_month_check,
        "sales_by_cust": {
            **{k: v for k, v in sales_recon.items() if not k.endswith("_status")},
            "top_customers_total": data.get("total_sales_cust", 0.0),
            "top_items_total": data.get("total_item_sales", 0.0),
            "monthly_revenue": monthly_trend[-1]["revenue"] if monthly_trend else 0.0,
            "customer_minus_items": data.get("total_sales_cust", 0.0)
            - data.get("total_item_sales", 0.0),
            "other_revenue_adjustments": (
                monthly_trend[-1]["revenue"] if monthly_trend else 0.0
            )
            - float(sales_recon.get("eligible_sales", 0.0)),
        },
    }

    if output_json_path == OUTPUT_FILE:
        output_json_path = os.path.join(
            os.path.dirname(viz_path), "extracted_data.json"
        )
    wb.close()
    os.makedirs(os.path.dirname(output_json_path), exist_ok=True)
    with open(output_json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    return data
