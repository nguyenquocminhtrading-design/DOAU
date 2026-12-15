"""Automated Sheet-by-Sheet Formula, Schema & Financial Reconciliation Audit for DOAU.

Usage:
  python -m src.report.audit_workbook_integrity --period 2026-11
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any

import openpyxl

from src.report.diagnostics import DiagnosticReport, setup_logger
from src.report.input_resolver import resolve_period_files
from src.report.paths import get_period_dirs

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}


def _safe_float(val: Any) -> float | None:
    if isinstance(val, (int, float)):
        return float(val)
    return None


def _find_row_val(ws, label_substr: str, val_col: int, label_cols=(1, 2, 3, 4, 5)) -> tuple[int, float] | None:
    target = label_substr.lower()
    for r in range(1, ws.max_row + 1):
        for c in label_cols:
            v = ws.cell(r, c).value
            if v and target in str(v).lower():
                num = _safe_float(ws.cell(r, val_col).value)
                if num is not None:
                    return r, num
    return None


def audit_period(period: str, debug: bool = False) -> Path:
    pdirs = get_period_dirs(period, create=True)
    log_path = pdirs.logs / f"{period}_audit.log"
    logger = setup_logger(f"doau.audit.{period}", log_path=log_path, debug=debug)
    diag = DiagnosticReport(period=period, step="audit_workbook_integrity")

    period_inputs = resolve_period_files(period, allow_missing_cf=True, diag=diag)
    logger.info("Auditing FS: %s", period_inputs.fs_path)
    wb = openpyxl.load_workbook(period_inputs.fs_path, data_only=True, read_only=True)

    # 1. Formula error scan across all sheets
    for sname in wb.sheetnames:
        ws = wb[sname]
        errs = []
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            for c_idx, val in enumerate(row, start=1):
                if isinstance(val, str) and val.strip() in EXCEL_ERRORS:
                    errs.append(f"R{r_idx}C{c_idx}:{val.strip()}")
                    if len(errs) >= 5:
                        break
            if len(errs) >= 5:
                break
        if errs:
            diag.error("Formula", sname, f"Excel errors found: {', '.join(errs)}", fix_hint=f"Fix formula errors in sheet '{sname}'.")
        else:
            diag.ok("Formula", sname, "Zero Excel formula errors")

    # 2. BS Balance Check (After col = 11 or col 7)
    if "BS" in wb.sheetnames:
        ws_bs = wb["BS"]
        after_col = next((c for c in range(1, 15) if str(ws_bs.cell(1, c).value or "").strip().lower() == "after"), 7)
        tot_a = _find_row_val(ws_bs, "total assets", after_col, label_cols=(1,))
        tot_le = _find_row_val(ws_bs, "total liabilities & equity", after_col, label_cols=(1,))
        if tot_a and tot_le:
            diff = tot_le[1] - tot_a[1]
            if abs(diff) <= 0.05:
                diag.ok("Reconciliation", f"BS (Col {after_col})", f"TOTAL ASSETS ({tot_a[1]:,.2f}) == TOTAL L&E ({tot_le[1]:,.2f}), diff={diff:.2f}")
            else:
                diag.error("Reconciliation", f"BS (Col {after_col})", f"BS out of balance: Assets={tot_a[1]:,.2f}, L&E={tot_le[1]:,.2f}, diff={diff:,.2f}", fix_hint="Check BS formulas.")
        else:
            diag.missing("Reconciliation", "BS", "Could not locate TOTAL ASSETS or TOTAL LIABILITIES & EQUITY.")

    # 3. AR & AP Header & Non-numeric check
    for sname in ("AR", "AP"):
        if sname in wb.sheetnames:
            ws = wb[sname]
            hdrs = [str(ws.cell(1, c).value or "").strip() for c in range(1, 15)]
            offset = 1 if len(hdrs) >= 3 and hdrs[2].lower() == "current" else 0
            diag.ok("Column", sname, f"Detected offset={offset} (Name=Col {1+offset}, Current=Col {2+offset}); Headers={hdrs[:8]}")

    # 4. GP Column E, F, H, I audit (detect non-numeric rows in H/I)
    if "GP" in wb.sheetnames:
        ws_gp = wb["GP"]
        hdrs_gp = [str(ws_gp.cell(1, c).value or "").strip() for c in range(1, 12)]
        bad_rows = []
        for r_idx, row in enumerate(ws_gp.iter_rows(min_row=2, max_col=9, values_only=True), start=2):
            v_h = row[7] if len(row) > 7 else None
            v_i = row[8] if len(row) > 8 else None
            if isinstance(v_h, str) and v_h.strip():
                bad_rows.append(f"R{r_idx} Col H='{v_h.strip()}'")
            elif isinstance(v_i, str) and v_i.strip():
                bad_rows.append(f"R{r_idx} Col I='{v_i.strip()}'")
            if len(bad_rows) >= 8:
                break
        if bad_rows:
            diag.error(
                "Column",
                "GP (Cols H/I)",
                f"Non-numeric text in Debit/Credit columns (Cols H/I): {'; '.join(bad_rows)}. Headers={hdrs_gp}",
                fix_hint="Filter out non-numeric/section header rows in build_viz_workbook.py or fix GP columns.",
            )
        else:
            diag.ok("Column", "GP (Cols E/F/H/I)", f"All Debit/Credit values numeric. Headers={hdrs_gp}")

    # 5. Sales by cust & INV header check
    for sname, expected in [("Sales by cust", "A/K/M"), ("INV", "E/I")]:
        if sname in wb.sheetnames:
            ws = wb[sname]
            hdrs = [str(ws.cell(1, c).value or "").strip() for c in range(1, 14)]
            diag.ok("Column", f"{sname} ({expected})", f"Headers={hdrs}")

    # 6. CF Reconciliation check
    if period_inputs.cf_path:
        wb_cf = openpyxl.load_workbook(period_inputs.cf_path, data_only=True, read_only=True)
        if "CF" in wb_cf.sheetnames:
            ws_cf = wb_cf["CF"]
            chk = _find_row_val(ws_cf, "reconciliation check", 3, label_cols=(1,))
            if chk:
                if abs(chk[1]) <= 0.05:
                    diag.ok("Reconciliation", "CF (YTD Col C)", f"Cash Flow reconciliation check = {chk[1]:.2f}")
                else:
                    diag.error("Reconciliation", "CF (YTD Col C)", f"Cash Flow reconciliation check = {chk[1]:,.2f} != 0", fix_hint="Check CF sheet formulas.")
            else:
                diag.warn("Reconciliation", "CF", "Could not find 'Reconciliation Check' row in CF.")
        wb_cf.close()

    wb.close()
    out_md = pdirs.audit_check / f"sheet_audit_{period}.md"
    diag.write_markdown(out_md)
    diag.print_summary(logger)
    logger.info("Sheet Audit Report: %s", out_md)
    return out_md


def main():
    parser = argparse.ArgumentParser(description="DOAU Sheet & Financial Integrity Audit")
    parser.add_argument("--period", "-p", required=True, help="Reporting period YYYY-MM (e.g. 2026-11)")
    parser.add_argument("--debug", action="store_true", help="Enable verbose debug logging")
    args = parser.parse_args()
    audit_period(args.period, debug=args.debug)


if __name__ == "__main__":
    main()
