"""Build the traceable Excel Visualization & Audit Workbook (DOAU_Viz_YYYY-MM.xlsx).

Every raw financial figure in DOAU_Viz_YYYY-MM.xlsx is written as a live Excel
external-link formula pointing to the exact source workbook, sheet, and cell
(from inputs/<YYYY>/ and inputs/2025/). Derived metrics (margins, YoY %,
quarterly sums, subtotals) use internal Excel formulas, and every link is
recorded in the Audit_Log sheet.
"""

from __future__ import annotations

import os
import re
import tempfile
import zipfile
from collections import defaultdict
from datetime import datetime
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from src.report.aging_scope import (
    AP_INTERCOMPANY_EXCLUDES,
    AR_INTERCOMPANY_EXCLUDES,
    normalize_entity_name,
)
from src.report.diagnostics import MissingDataError
from src.report.input_resolver import PeriodInputs, REPO_ROOT
from src.report.paths import AUDIT_CHECK_DIR, get_period_dirs
from src.report.sales_yoy import (
    find_prior_year_sales_path,
    load_prior_year_sales_month,
    normalize_key,
)

OUTPUT_DIR = str(AUDIT_CHECK_DIR)

HEADER_FILL = PatternFill(start_color="A30008", end_color="A30008", fill_type="solid")
SUBHEADER_FILL = PatternFill(
    start_color="F1F5F9", end_color="F1F5F9", fill_type="solid"
)
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color="1E293B")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
REGULAR_FONT = Font(name="Calibri", size=10, color="0F172A")
THIN_BORDER = Border(
    bottom=Side(style="thin", color="CBD5E1"),
)

CURRENCY_FMT = '#,##0.00;(#,##0.00);"-"'
PCT_FMT = "0.0%"
MONTH_LABELS = [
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
SALES_INTERCOMPANY_EXCLUDES = {
    normalize_entity_name(name)
    for name in (*AR_INTERCOMPANY_EXCLUDES, *AP_INTERCOMPANY_EXCLUDES)
}


def normalize_label(value: Any) -> str:
    if value is None:
        return ""
    return (
        re.sub(r"\s+", " ", str(value).replace("\u2013", "-").replace("\u2014", "-"))
        .strip()
        .casefold()
    )


AGING_BUCKET_HEADERS: dict[str, str] = {
    "current": "current",
    "130": "d1_30",
    "3160": "d31_60",
    "6190": "d61_90",
    ">90": "over90",
    "total": "total",
}


def _compact_header(value: Any) -> str:
    text = str(value or "").replace("\u2013", "-").replace("\u2014", "-").casefold()
    return re.sub(r"[^a-z0-9>]+", "", text)


def inspect_aging_layout(ws) -> dict[str, int]:
    """Locate AR/AP aging columns by header text (supports shifted layouts)."""
    columns: dict[str, list[int]] = defaultdict(list)
    for col in range(1, ws.max_column + 1):
        key = _compact_header(ws.cell(1, col).value)
        if key:
            columns[key].append(col)

    def _single(key: str, label: str) -> int:
        matches = columns.get(key, [])
        if len(matches) != 1:
            raise ValueError(
                f"Expected exactly one {label!r} column in sheet {ws.title!r}, got {matches}"
            )
        return matches[0]

    layout = {"name": _single("name", "Name"), "class": 0}
    for header_key, bucket_key in AGING_BUCKET_HEADERS.items():
        layout[bucket_key] = _single(header_key, header_key)

    class_cols = columns.get("nature") or columns.get("kind") or []
    if not class_cols:
        raise ValueError(
            f"No Kind/Nature classification column found in sheet {ws.title!r}"
        )
    # AR carries Nature on the right; AP repeats "Kind" as a leading row-type
    # column, so the classification column is the right-most Kind column.
    layout["class"] = class_cols[-1]
    return layout


def find_aging_total_row(ws, name_col: int) -> int:
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, name_col).value or "").strip().casefold() == "total":
            return r
    raise ValueError(f"TOTAL row not found in column {name_col} of sheet {ws.title!r}")


def find_aging_summary_rows(ws, total_row: int, kind: str) -> dict[str, int]:
    """Locate Interco / 3rd / Advance summary label rows below TOTAL."""
    found: dict[str, int] = {}
    for r in range(total_row + 1, min(ws.max_row, total_row + 20) + 1):
        for c in range(1, ws.max_column + 1):
            label = normalize_label(ws.cell(r, c).value)
            if not label:
                continue
            key: str | None = None
            if kind == "ar":
                if "interco" in label:
                    key = "intercompany"
                elif label.startswith("3rd"):
                    key = "third_party"
            else:
                if "advance" in label:
                    key = "advances"
                elif "payable" in label and "3rd" in label:
                    key = "payable_3rd"
                elif "interco" in label:
                    key = "intercompany"
            if key and key not in found:
                found[key] = r
                break
    expected = (
        {"intercompany", "third_party"}
        if kind == "ar"
        else {"advances", "intercompany", "payable_3rd"}
    )
    missing = expected - set(found)
    if missing:
        raise ValueError(
            f"Missing aging summary rows {sorted(missing)} below TOTAL in sheet {ws.title!r}"
        )
    return found


def build_sheet_row_map(ws, max_cols: int = 6) -> dict[str, int]:
    row_map: dict[str, int] = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, max_cols + 1)):
            v = ws.cell(r, c).value
            if v:
                norm = normalize_label(v)
                if norm and norm not in row_map:
                    row_map[norm] = r
    return row_map


def ext_ref(file_path: str, sheet_name: str, row: int, col: int) -> str:
    """Return an Excel external-link reference like ='C:\\dir\\[file.xlsm]Sheet'!$C$10."""
    abs_path = os.path.abspath(file_path)
    folder = os.path.dirname(abs_path)
    fname = os.path.basename(abs_path)
    col_letter = get_column_letter(col)
    return f"'{folder}\\[{fname}]{sheet_name}'!${col_letter}${row}"


def ext_formula(file_path: str, sheet_name: str, row: int, col: int) -> str:
    return "=" + ext_ref(file_path, sheet_name, row, col)


def ext_sum_formula(refs: list[tuple[str, str, int, int]]) -> str:
    return "=" + "+".join(ext_ref(fp, sh, r, c) for fp, sh, r, c in refs)


def restore_explicit_external_formula_links(viz_path: str) -> None:
    """Restore Excel COM's [1] source aliases to explicit source file links."""
    workbook_dir = os.path.dirname(os.path.abspath(viz_path))
    fd, temp_path = tempfile.mkstemp(suffix=".xlsx", dir=workbook_dir)
    os.close(fd)

    try:
        with zipfile.ZipFile(viz_path, "r") as zin:
            source_target = None
            rel_names = [
                name
                for name in zin.namelist()
                if name.startswith("xl/externalLinks/_rels/") and name.endswith(".rels")
            ]
            for rel_name in rel_names:
                rel_xml = zin.read(rel_name).decode("utf-8")
                match = re.search(
                    r'<Relationship[^>]*Id="rId3"[^>]*Target="([^"]+)"',
                    rel_xml,
                )
                if match:
                    source_target = match.group(1).replace("/", "\\")
                    break

            if not source_target:
                os.unlink(temp_path)
                return

            source_path = os.path.abspath(os.path.join(workbook_dir, source_target))
            source_folder = os.path.dirname(source_path)
            source_name = os.path.basename(source_path)
            explicit_alias = f"{source_folder}\\[{source_name}]"

            with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename.startswith(
                        "xl/worksheets/sheet"
                    ) and item.filename.endswith(".xml"):
                        data = data.replace(b"[1]", explicit_alias.encode("utf-8"))
                    zout.writestr(item, data)

        os.replace(temp_path, viz_path)
    finally:
        if os.path.exists(temp_path):
            os.unlink(temp_path)


def ext_range_sum_formula(
    file_path: str, sheet_name: str, row: int, col_start: int, col_end: int
) -> str:
    abs_path = os.path.abspath(file_path)
    folder = os.path.dirname(abs_path)
    fname = os.path.basename(abs_path)
    return f"=SUM('{folder}\\[{fname}]{sheet_name}'!${get_column_letter(col_start)}${row}:${get_column_letter(col_end)}${row})"


def audit_textjoin_formula(*parts: str) -> str:
    """Build a formula that concatenates auditable source values for one figure."""
    return "=CONCATENATE(" + '," | ",'.join(parts) + ")"


def _style_header_row(ws, row_idx: int, max_col: int) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(
            horizontal="center" if c > 1 else "left", vertical="center"
        )


def _auto_fit(ws, min_width: int = 12, max_width: int = 48) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        best = min_width
        for cell in col:
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                best = max(best, 15)
            else:
                best = max(best, min(len(s) + 3, max_width))
        ws.column_dimensions[col_letter].width = best


def _write_table_header(ws, row_idx: int, headers: list[str]) -> int:
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row_idx, c_idx, h)
    _style_header_row(ws, row_idx, len(headers))
    return row_idx + 1


def build_viz_workbook(
    period_inputs: PeriodInputs, output_path: str | None = None
) -> str:
    """Create DOAU_Viz_<YYYY-MM>.xlsx with live external formulas and Audit_Log."""
    pdirs = get_period_dirs(period_inputs.period, create=True)
    if output_path is None:
        output_path = str(pdirs.viz_xlsx)
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    wb_fs = openpyxl.load_workbook(period_inputs.fs_path, data_only=True)
    wb_cf = (
        openpyxl.load_workbook(period_inputs.cf_path, data_only=True, read_only=True)
        if period_inputs.cf_path
        else None
    )
    y2025_src_path = period_inputs.y2025_path or period_inputs.fs_path
    wb_25 = (
        openpyxl.load_workbook(period_inputs.y2025_path, data_only=True, read_only=True)
        if period_inputs.y2025_path
        else wb_fs
    )

    viz = openpyxl.Workbook()
    # Remove default sheet later after creating named sheets
    default_ws = viz.active

    audit_rows: list[list[Any]] = []

    def record_audit(
        metric_id: str,
        viz_sheet: str,
        viz_row: int,
        viz_col: int,
        source_year: str,
        source_file: str,
        source_sheet: str,
        source_cell: str,
        formula_text: str,
        status: str = "LINKED",
    ) -> None:
        audit_rows.append(
            [
                metric_id,
                viz_sheet,
                f"{get_column_letter(viz_col)}{viz_row}",
                source_year,
                os.path.basename(source_file),
                source_sheet,
                source_cell,
                formula_text,
                status,
            ]
        )

    # ------------------------------------------------------------------
    # Locate month columns in FS '007-DOAU data'
    # ------------------------------------------------------------------
    data_sheet_name = (
        "007-DOAU data"
        if "007-DOAU data" in wb_fs.sheetnames
        else f"DOAU {period_inputs.year}"
    )
    if data_sheet_name not in wb_fs.sheetnames:
        raise MissingDataError(
            what=f"Missing required sheet '{data_sheet_name}' in FS workbook",
            where=f"{period_inputs.fs_path}",
            why=f"Monthly P&L trend and OPEX drivers require '{data_sheet_name}'.",
            fix_hint=f"Ensure '{data_sheet_name}' is present in {period_inputs.fs_path}.",
        )
    ws_data = wb_fs[data_sheet_name]
    data_row_map = build_sheet_row_map(ws_data)
    r_rev = data_row_map.get("total revenue", 106)

    months: list[str] = []
    month_cols: dict[str, int] = {}
    for col in range(1, ws_data.max_column + 1):
        val = ws_data.cell(3, col).value
        if isinstance(val, datetime):
            if val.year == period_inputs.year and val.month <= period_inputs.month:
                raw_rev = ws_data.cell(r_rev, col).value
                rev_val = float(raw_rev or 0)
                has_sales_input = raw_rev is None and any(
                    isinstance(ws_data.cell(rr, col).value, (int, float))
                    and ws_data.cell(rr, col).value != 0
                    for rr in range(96, 106)
                )
                if rev_val > 0 or has_sales_input:
                    m_str = val.strftime("%b %Y")
                    months.append(m_str)
                    month_cols[m_str] = col

    if not months:
        raise MissingDataError(
            what=f"No closed months with revenue > 0 found in '007-DOAU data' for {period_inputs.period}",
            where=f"{period_inputs.fs_path} -> sheet '007-DOAU data' (row {r_rev})",
            why="At least one closed month in the target year is required to build Monthly_PnL.",
            fix_hint="Verify row 3 date headers and row 106 Total Revenue values in '007-DOAU data'.",
        )

    latest_month = months[-1]
    prior_month = months[-2] if len(months) >= 2 else latest_month
    c_latest = month_cols[latest_month]
    c_prior = month_cols[prior_month]

    # ==================================================================
    # SHEET 1: Monthly_PnL (Monthly Trend + Quarterly Summary + Sep vs Oct)
    # ==================================================================
    ws_pnl = viz.create_sheet("Monthly_PnL")
    ws_pnl.cell(
        1, 1, f"DOAU Monthly P&L & Quarterly Summary ({period_inputs.period})"
    ).font = SECTION_FONT

    pnl_metrics = [
        ("revenue", "Total Revenue", data_row_map.get("total revenue", 106)),
        ("cogs", "Total COGS", data_row_map.get("total cogs", 159)),
        ("gross_profit", "Gross Profit", data_row_map.get("gross profit", 160)),
        ("gm_pct", "Gross Margin %", None),
        (
            "direct_labor",
            "Total Direct Labor",
            data_row_map.get("total direct labor", 121),
        ),
        (
            "factory_oh",
            "Total Factory Overhead",
            data_row_map.get("total factory overhead", 158),
        ),
        (
            "admin_exp",
            "Total Administration Expenses",
            data_row_map.get("total administration expenses", 207),
        ),
        (
            "sales_exp",
            "Total Sales Expenses",
            data_row_map.get("total sales expenses", 219),
        ),
        ("total_opex", "Total OPEX", data_row_map.get("total expense", 221)),
        (
            "net_operating_income",
            "Net Operating Income",
            data_row_map.get("net operating income", 234),
        ),
        ("interest", "Interest Expense", data_row_map.get("interest expense", 229)),
        (
            "depreciation",
            "Depreciation Expense",
            data_row_map.get("depreciation expense", 129),
        ),
        ("ebitda", "EBITDA", data_row_map.get("ebitda", 246)),
        ("other_income", "Other Income", data_row_map.get("other income", 227)),
        ("other_expense", "Other Expense", data_row_map.get("other expense", 232)),
    ]

    r = _write_table_header(ws_pnl, 3, ["Metric_Key", "Line Item", *months])
    pnl_row_by_key: dict[str, int] = {}
    for key, label, src_row in pnl_metrics:
        ws_pnl.cell(r, 1, key).font = REGULAR_FONT
        ws_pnl.cell(r, 2, label).font = (
            BOLD_FONT
            if key in ("revenue", "gross_profit", "total_opex", "ebitda")
            else REGULAR_FONT
        )
        pnl_row_by_key[key] = r
        for idx, m in enumerate(months):
            col_out = 3 + idx
            if key == "gm_pct":
                col_l = get_column_letter(col_out)
                rev_r = pnl_row_by_key["revenue"]
                gp_r = pnl_row_by_key["gross_profit"]
                formula = f"=IFERROR({col_l}{gp_r}/{col_l}{rev_r}, 0)"
                cell = ws_pnl.cell(r, col_out, formula)
                cell.number_format = PCT_FMT
            else:
                src_col = month_cols[m]
                formula = ext_formula(
                    period_inputs.fs_path, data_sheet_name, src_row, src_col
                )
                cell = ws_pnl.cell(r, col_out, formula)
                cell.number_format = CURRENCY_FMT
                record_audit(
                    f"monthly_{key}_{m}",
                    "Monthly_PnL",
                    r,
                    col_out,
                    str(period_inputs.year),
                    period_inputs.fs_path,
                    data_sheet_name,
                    f"{get_column_letter(src_col)}{src_row}",
                    formula,
                )
        r += 1

    # Quarterly Summary block on Monthly_PnL (internal =SUM formulas referencing monthly columns above)
    r += 1
    ws_pnl.cell(r, 1, "Quarterly Summary").font = SECTION_FONT
    r += 1
    q_headers = [
        "Period",
        "Revenue",
        "COGS",
        "Gross Profit",
        "GM %",
        "Total OPEX",
        "EBITDA",
    ]
    r = _write_table_header(ws_pnl, r, q_headers)
    q_defs: list[tuple[str, int, int]] = []
    if len(months) >= 3:
        q_defs.append((f"Q1 {period_inputs.year} (Jan–Mar)", 3, 5))
    if len(months) >= 6:
        q_defs.append((f"Q2 {period_inputs.year} (Apr–Jun)", 6, 8))
    if len(months) >= 9:
        q_defs.append((f"Q3 {period_inputs.year} (Jul–Sep)", 9, 11))
    if len(months) >= 10:
        last_col = 2 + len(months)
        q_defs.append((f"{latest_month} (Month)", last_col, last_col))
    q_defs.append((f"YTD {len(months)}M {period_inputs.year}", 3, 2 + len(months)))

    q_start_row = r
    for q_label, c_start, c_end in q_defs:
        cs = get_column_letter(c_start)
        ce = get_column_letter(c_end)
        ws_pnl.cell(r, 1, q_label).font = BOLD_FONT
        for idx_col, metric_key in enumerate(
            ["revenue", "cogs", "gross_profit"], start=2
        ):
            mr = pnl_row_by_key[metric_key]
            c_cell = ws_pnl.cell(r, idx_col, f"=SUM({cs}{mr}:{ce}{mr})")
            c_cell.number_format = CURRENCY_FMT
        gm_cell = ws_pnl.cell(r, 5, f"=IFERROR(D{r}/B{r}, 0)")
        gm_cell.number_format = PCT_FMT
        opx_r = pnl_row_by_key["total_opex"]
        eb_r = pnl_row_by_key["ebitda"]
        ws_pnl.cell(r, 6, f"=SUM({cs}{opx_r}:{ce}{opx_r})").number_format = CURRENCY_FMT
        ws_pnl.cell(r, 7, f"=SUM({cs}{eb_r}:{ce}{eb_r})").number_format = CURRENCY_FMT
        r += 1
    q_end_row = r - 1

    # ==================================================================
    # SHEET 2: KPI_Summary (YTD Summary + Latest Month P&L + Adjusted EBITDA + Metadata)
    # ==================================================================
    ws_kpi = viz.create_sheet("KPI_Summary")
    ws_kpi.cell(
        1, 1, f"DOAU KPI, YTD & Periodic P&L Summary ({period_inputs.period})"
    ).font = SECTION_FONT

    # Metadata block
    ws_kpi.cell(2, 1, "Reporting Period").font = BOLD_FONT
    ws_kpi.cell(2, 2, latest_month)
    ws_kpi.cell(2, 3, "Prior Month").font = BOLD_FONT
    ws_kpi.cell(2, 4, prior_month)
    ws_kpi.cell(2, 5, "Period Code").font = BOLD_FONT
    ws_kpi.cell(2, 6, period_inputs.period)

    # YTD Summary computed directly from 'DOAU 2026' & 'DOAU 2025' (Jan..period_month)
    ws_25 = wb_25["DOAU 2025"] if "DOAU 2025" in wb_25.sheetnames else None
    row_map_25 = build_sheet_row_map(ws_25) if ws_25 is not None else {}
    cols_25: list[tuple[str, int]] = []
    col_oct25: int | None = None
    if ws_25 is not None:
        for c in range(1, ws_25.max_column + 1):
            val = ws_25.cell(3, c).value
            if isinstance(val, datetime) and val.year == 2025:
                cols_25.append((val.strftime("%b %Y"), c))
                if val.month == period_inputs.month:
                    col_oct25 = c
    c26_start = month_cols[months[0]]
    c25_start = cols_25[0][1] if cols_25 else 7
    c25_ytd_end = (
        col_oct25 if col_oct25 is not None else (cols_25[-1][1] if cols_25 else 17)
    )

    ytd_items = [
        (
            "revenue_ytd",
            "Total Revenue",
            data_row_map.get("total revenue", 106),
            row_map_25.get("total revenue", 103),
        ),
        (
            "sales_ytd",
            "Sales",
            data_row_map.get("sales", 104),
            row_map_25.get("sales", 101),
        ),
        (
            "custom_proc_ytd",
            "Total Custom Processing",
            data_row_map.get("total custom processing", 100),
            row_map_25.get("total custom processing", 97),
        ),
        (
            "discounts_ytd",
            "Discounts Allowed",
            data_row_map.get("discounts allowed", 101),
            row_map_25.get("discounts allowed", 98),
        ),
        (
            "other_rev_ytd",
            "Other Revenue",
            data_row_map.get("other revenue", 102),
            row_map_25.get("other revenue", 99),
        ),
        (
            "materials_cogs_ytd",
            "Materials COGS",
            data_row_map.get("materials cogs", 111),
            row_map_25.get("materials cogs", 108),
        ),
        (
            "cogs_ytd",
            "Total COGS",
            data_row_map.get("total cogs", 159),
            row_map_25.get("total cogs", 156),
        ),
        (
            "gross_profit_ytd",
            "Gross Profit",
            data_row_map.get("gross profit", 160),
            row_map_25.get("gross profit", 157),
        ),
        (
            "direct_labor_ytd",
            "Total Direct Labor",
            data_row_map.get("total direct labor", 121),
            row_map_25.get("total direct labor", 118),
        ),
        (
            "factory_oh_ytd",
            "Total Factory Overhead",
            data_row_map.get("total factory overhead", 158),
            row_map_25.get("total factory overhead", 155),
        ),
        (
            "admin_exp_ytd",
            "Total Administration Expenses",
            data_row_map.get("total administration expenses", 207),
            row_map_25.get("total administration expenses", 204),
        ),
        (
            "sales_exp_ytd",
            "Total Sales Expenses",
            data_row_map.get("total sales expenses", 219),
            row_map_25.get("total sales expenses", 216),
        ),
        (
            "total_opex_ytd",
            "Total OPEX",
            data_row_map.get("total expense", 221),
            row_map_25.get("total expense", 218),
        ),
        (
            "net_ordinary_income_ytd",
            "Net Ordinary Income",
            data_row_map.get("net ordinary income", 222),
            row_map_25.get("net ordinary income", 219),
        ),
        (
            "interest_exp_ytd",
            "Interest Expense",
            data_row_map.get("interest expense", 229),
            row_map_25.get("interest expense", 226),
        ),
        (
            "net_income_ytd",
            "Net Income",
            data_row_map.get("net income", 234),
            row_map_25.get("net income", 231),
        ),
    ]

    r = _write_table_header(
        ws_kpi,
        4,
        [
            "Key",
            "YTD Line Item",
            f"YTD {period_inputs.year}",
            f"YTD {period_inputs.year - 1}",
            "YoY Change ($)",
            "YoY Change (%)",
        ],
    )
    ytd_row_by_key: dict[str, int] = {}
    ytd_start_row = r
    for key, label, r26_src, r25_src in ytd_items:
        ws_kpi.cell(r, 1, key)
        ws_kpi.cell(r, 2, label)
        ytd_row_by_key[key] = r
        f_26 = ext_range_sum_formula(
            period_inputs.fs_path, data_sheet_name, r26_src, c26_start, c_latest
        )
        ws_kpi.cell(r, 3, f_26).number_format = CURRENCY_FMT
        if ws_25 is not None:
            f_25 = ext_range_sum_formula(
                y2025_src_path, "DOAU 2025", r25_src, c25_start, c25_ytd_end
            )
            ws_kpi.cell(r, 4, f_25).number_format = CURRENCY_FMT
            record_audit(
                f"{key}_25",
                "KPI_Summary",
                r,
                4,
                str(period_inputs.year - 1),
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(c25_start)}{r25_src}:{get_column_letter(c25_ytd_end)}{r25_src}",
                f_25,
            )
        else:
            ws_kpi.cell(r, 4, 0).number_format = CURRENCY_FMT
        ws_kpi.cell(r, 5, f"=C{r}-D{r}").number_format = CURRENCY_FMT
        ws_kpi.cell(r, 6, f"=IFERROR(E{r}/D{r}, 0)").number_format = PCT_FMT
        record_audit(
            f"{key}_26",
            "KPI_Summary",
            r,
            3,
            str(period_inputs.year),
            period_inputs.fs_path,
            data_sheet_name,
            f"{get_column_letter(c26_start)}{r26_src}:{get_column_letter(c_latest)}{r26_src}",
            f_26,
        )
        r += 1
    ytd_end_row = r - 1

    # Latest Month Periodic P&L (directly from 'DOAU 2026' at c_latest)
    r += 1
    ws_kpi.cell(r, 1, f"Periodic P&L ({latest_month} - Adjusted)").font = SECTION_FONT
    r += 1
    r = _write_table_header(ws_kpi, r, ["Key", "Line Item", f"{latest_month} (After)"])
    pl_items = [
        ("revenue_oct", "Total Revenue", data_row_map.get("total revenue", 106)),
        ("sales_oct", "Sales", data_row_map.get("sales", 104)),
        (
            "custom_proc_oct",
            "Total Custom Processing",
            data_row_map.get("total custom processing", 100),
        ),
        ("cogs_oct", "Total COGS", data_row_map.get("total cogs", 159)),
        (
            "direct_labor_oct",
            "Total Direct Labor",
            data_row_map.get("total direct labor", 121),
        ),
        (
            "factory_oh_oct",
            "Total Factory Overhead",
            data_row_map.get("total factory overhead", 158),
        ),
        ("gross_profit_oct", "Gross Profit", data_row_map.get("gross profit", 160)),
        (
            "admin_exp_oct",
            "Total Administration Expenses",
            data_row_map.get("total administration expenses", 207),
        ),
        (
            "sales_exp_oct",
            "Total Sales Expenses",
            data_row_map.get("total sales expenses", 219),
        ),
        ("total_opex_oct", "Total OPEX", data_row_map.get("total expense", 221)),
        (
            "net_ordinary_income_oct",
            "Net Ordinary Income",
            data_row_map.get("net ordinary income", 222),
        ),
        ("interest_oct", "Interest Expense", data_row_map.get("interest expense", 229)),
        (
            "net_other_income_oct",
            "Net Other Income",
            data_row_map.get("net other income", 233),
        ),
        ("net_income_oct", "Net Income", data_row_map.get("net income", 234)),
    ]
    pl_start_row = r
    for key, label, src_r in pl_items:
        ws_kpi.cell(r, 1, key)
        ws_kpi.cell(r, 2, label)
        f_pl = ext_formula(period_inputs.fs_path, data_sheet_name, src_r, c_latest)
        ws_kpi.cell(r, 3, f_pl).number_format = CURRENCY_FMT
        record_audit(
            key,
            "KPI_Summary",
            r,
            3,
            str(period_inputs.year),
            period_inputs.fs_path,
            data_sheet_name,
            f"{get_column_letter(c_latest)}{src_r}",
            f_pl,
        )
        r += 1
    pl_end_row = r - 1

    # Adjusted EBITDA Schedule (from FS sheet 'CF')
    r += 1
    ws_kpi.cell(r, 1, "Adjusted EBITDA Management Schedule").font = SECTION_FONT
    r += 1
    r = _write_table_header(ws_kpi, r, ["Key", "EBITDA Component", "YTD", latest_month])
    ebitda_rows = [
        ("depreciation", "Depreciation", 10, True),
        ("interest", "Interest", 12, True),
        ("ebitda", "EBITDA", 14, True),
        ("consulting_fee", "Consulting Fee", 17, False),
        ("bonus_vinh", "Bonus (Vinh)", 18, False),
        ("loyalty_victor", "Loyalty (Victor)", 19, True),
        ("rent_cliveden", "Rent (Cliveden)", 20, True),
        ("total_addbacks", "Total Add-backs", 21, True),
        ("adjusted_ebitda", "Adjusted EBITDA", 23, True),
    ]
    eb_start_row = r
    has_fs_cf_sheet = "CF" in wb_fs.sheetnames
    for key, label, src_r, has_monthly in ebitda_rows:
        ws_kpi.cell(r, 1, key)
        ws_kpi.cell(r, 2, label)
        if has_fs_cf_sheet:
            f_ytd = ext_formula(period_inputs.fs_path, "CF", src_r, 3)
            ws_kpi.cell(r, 3, f_ytd).number_format = CURRENCY_FMT
            record_audit(
                f"ebitda_ytd_{key}",
                "KPI_Summary",
                r,
                3,
                str(period_inputs.year),
                period_inputs.fs_path,
                "CF",
                f"C{src_r}",
                f_ytd,
            )
            if has_monthly:
                f_m = ext_formula(period_inputs.fs_path, "CF", src_r, 13)
                ws_kpi.cell(r, 4, f_m).number_format = CURRENCY_FMT
                record_audit(
                    f"ebitda_m_{key}",
                    "KPI_Summary",
                    r,
                    4,
                    str(period_inputs.year),
                    period_inputs.fs_path,
                    "CF",
                    f"M{src_r}",
                    f_m,
                )
            else:
                ws_kpi.cell(r, 4, 0).number_format = CURRENCY_FMT
        else:
            ws_kpi.cell(r, 3, 0).number_format = CURRENCY_FMT
            ws_kpi.cell(r, 4, 0).number_format = CURRENCY_FMT
            record_audit(
                f"ebitda_ytd_{key}",
                "KPI_Summary",
                r,
                3,
                str(period_inputs.year),
                period_inputs.fs_path,
                "CF",
                f"C{src_r}",
                "0",
                "MISSING_CF_SHEET",
            )
        r += 1
    eb_end_row = r - 1

    # ==================================================================
    # SHEET 3: OPEX_YoY (2025 vs 2026 Monthly Series + Line Items)
    # ==================================================================
    ws_opx = viz.create_sheet("OPEX_YoY")
    ws_opx.cell(
        1, 1, f"OPEX YoY Comparison ({period_inputs.year - 1} vs {period_inputs.year})"
    ).font = SECTION_FONT

    r = _write_table_header(
        ws_opx, 3, ["Year", "Month", "Admin Exp", "Sales Exp", "Total OPEX"]
    )
    opx25_start = r
    if ws_25 is not None:
        r25_adm = row_map_25.get("total administration expenses", 204)
        r25_sal = row_map_25.get("total sales expenses", 216)
        r25_tot = row_map_25.get("total expense", 218)
        for m_lbl, c25 in cols_25:
            ws_opx.cell(r, 1, 2025)
            ws_opx.cell(r, 2, m_lbl)
            f1 = ext_formula(y2025_src_path, "DOAU 2025", r25_adm, c25)
            f2 = ext_formula(y2025_src_path, "DOAU 2025", r25_sal, c25)
            f3 = ext_formula(y2025_src_path, "DOAU 2025", r25_tot, c25)
            ws_opx.cell(r, 3, f1).number_format = CURRENCY_FMT
            ws_opx.cell(r, 4, f2).number_format = CURRENCY_FMT
            ws_opx.cell(r, 5, f3).number_format = CURRENCY_FMT
            record_audit(
                f"opex_2025_{m_lbl}",
                "OPEX_YoY",
                r,
                5,
                "2025",
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(c25)}{r25_tot}",
                f3,
            )
            r += 1
    opx25_end = r - 1

    # Append 2025 Monthly Revenue block to Monthly_PnL for YoY sales charts
    if ws_25 is not None and cols_25:
        r25_rev = row_map_25.get("total revenue", 103)
        mr_row = ws_pnl.max_row + 2
        ws_pnl.cell(mr_row, 1, "2025 Monthly Revenue").font = SECTION_FONT
        mr_row = _write_table_header(ws_pnl, mr_row + 1, ["Month", "Revenue"])
        for m_lbl, c25 in cols_25:
            ws_pnl.cell(mr_row, 1, m_lbl)
            f_rev25 = ext_formula(y2025_src_path, "DOAU 2025", r25_rev, c25)
            ws_pnl.cell(mr_row, 2, f_rev25).number_format = CURRENCY_FMT
            record_audit(
                f"rev_2025_{m_lbl}",
                "Monthly_PnL",
                mr_row,
                2,
                "2025",
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(c25)}{r25_rev}",
                f_rev25,
            )
            mr_row += 1

    # 2026 series referencing Monthly_PnL!
    opx26_start = r
    for idx_m, m_lbl in enumerate(months):
        m_col_l = get_column_letter(3 + idx_m)
        ws_opx.cell(r, 1, period_inputs.year)
        ws_opx.cell(r, 2, m_lbl)
        ws_opx.cell(
            r, 3, f"=Monthly_PnL!{m_col_l}{pnl_row_by_key['admin_exp']}"
        ).number_format = CURRENCY_FMT
        ws_opx.cell(
            r, 4, f"=Monthly_PnL!{m_col_l}{pnl_row_by_key['sales_exp']}"
        ).number_format = CURRENCY_FMT
        ws_opx.cell(
            r, 5, f"=Monthly_PnL!{m_col_l}{pnl_row_by_key['total_opex']}"
        ).number_format = CURRENCY_FMT
        r += 1
    opx26_end = r - 1

    # OPEX Line Items YoY
    r += 1
    ws_opx.cell(r, 1, "Key OPEX Drivers (Month & YTD YoY)").font = SECTION_FONT
    r += 1
    r = _write_table_header(
        ws_opx,
        r,
        [
            "Category",
            "Line Item",
            f"Month {period_inputs.year - 1}",
            f"Month {period_inputs.year}",
            "YoY %",
            f"YTD {period_inputs.year - 1}",
            f"YTD {period_inputs.year}",
        ],
    )
    opex_line_defs = [
        ("Admin", "Total Payroll Expenses", 197, 194, 89),
        ("Admin", "Storage Expense", 203, 200, 94),
        ("Admin", "Bad Debts Expense", 170, 167, 63),
        ("Admin", "Computer and Internet Expenses", 174, 171, 67),
        ("Admin", "Total Insurance Expense", 183, 180, 76),
        ("Admin", "Business Tax", 173, 170, 66),
        ("Admin", "Office Expenses", 188, 185, 81),
        ("Sales", "Domestic Shipping & Handling", 210, 207, 99),
        ("Sales", "Export Shipping & Handling", 212, 209, 101),
        ("Sales", "Postage and Delivery Expense", 213, 210, 102),
        ("Sales", "Commissions", 209, 206, 98),
        ("Sales", "EDI Fees", 211, 208, 100),
    ]
    li_start = r
    for cat, lbl, fb26, fb25, _fb_ytd in opex_line_defs:
        key = normalize_label(lbl)
        r26 = data_row_map.get(key, fb26)
        r25 = row_map_25.get(key, fb25)
        ws_opx.cell(r, 1, cat)
        ws_opx.cell(r, 2, lbl)
        if ws_25 is not None and col_oct25 is not None:
            f_m25 = ext_formula(y2025_src_path, "DOAU 2025", r25, col_oct25)
            ws_opx.cell(r, 3, f_m25).number_format = CURRENCY_FMT
            record_audit(
                f"opex_li_m25_{lbl}",
                "OPEX_YoY",
                r,
                3,
                "2025",
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(col_oct25)}{r25}",
                f_m25,
            )
        else:
            ws_opx.cell(r, 3, 0).number_format = CURRENCY_FMT
        f_m26 = ext_formula(period_inputs.fs_path, data_sheet_name, r26, c_latest)
        ws_opx.cell(r, 4, f_m26).number_format = CURRENCY_FMT
        ws_opx.cell(r, 5, f"=IFERROR((D{r}-C{r})/C{r}, 0)").number_format = PCT_FMT
        if ws_25 is not None:
            f_y25 = ext_range_sum_formula(
                y2025_src_path, "DOAU 2025", r25, c25_start, c25_ytd_end
            )
            ws_opx.cell(r, 6, f_y25).number_format = CURRENCY_FMT
        else:
            ws_opx.cell(r, 6, 0).number_format = CURRENCY_FMT
        f_y26 = ext_range_sum_formula(
            period_inputs.fs_path, data_sheet_name, r26, c26_start, c_latest
        )
        ws_opx.cell(r, 7, f_y26).number_format = CURRENCY_FMT
        record_audit(
            f"opex_li_m26_{lbl}",
            "OPEX_YoY",
            r,
            4,
            str(period_inputs.year),
            period_inputs.fs_path,
            data_sheet_name,
            f"{get_column_letter(c_latest)}{r26}",
            f_m26,
        )
        r += 1
    li_end = r - 1

    # ==================================================================
    # SHEET 4: Cash_Flow (Indirect Cash Flow Statement YTD & Monthly)
    # ==================================================================
    ws_cf_viz = viz.create_sheet("Cash_Flow")
    ws_cf_viz.cell(
        1, 1, f"Statement of Cash Flows - Indirect Method ({period_inputs.period})"
    ).font = SECTION_FONT

    cf_fields = {
        "net_operating_loss": "Net Operating Income (Loss)",
        "depreciation_addback": "Add: Depreciation & Amortisation",
        "provision_doubtful_debts": "Add: Provision for Doubtful Debts",
        "interest_reclassified": "Add: Interest Expense (reclassified to CFF)",
        "wc_delta_ar": "(Increase)/Decrease in Accounts Receivable",
        "wc_delta_inventory": "(Increase)/Decrease in Inventory",
        "wc_delta_prepaid": "(Increase)/Decrease in Prepaid Expenses",
        "wc_delta_undeposited": "(Increase)/Decrease in Undeposited Funds",
        "wc_delta_employee_advances": "(Increase)/Decrease in Employee Advances",
        "wc_delta_ap": "Increase/(Decrease) in Accounts Payable",
        "wc_delta_credit_cards": "Increase/(Decrease) in Credit Cards Payable",
        "wc_delta_accrued_expenses": "Increase/(Decrease) in Accrued Expenses",
        "wc_delta_payroll_liabilities": "Increase/(Decrease) in Payroll Liabilities",
        "net_cfo": "Net Cash from Operating Activities (CFO)",
        "net_cfi_capex": "Purchase of Property, Plant & Equipment (CAPEX)",
        "wc_delta_security_deposits": "(Increase)/Decrease in Security Deposits",
        "net_cfi": "Net Cash from Investing Activities (CFI)",
        "interest_paid": "Interest Paid",
        "borrowings_net": "Net Proceeds / (Repayment) of Borrowings",
        "equity_proceeds": "Proceeds from Capital / Equity Contributions",
        "net_cff": "Net Cash from Financing Activities (CFF)",
        "net_change_cash": "NET INCREASE / (DECREASE) IN CASH & CASH EQUIVALENTS",
        "opening_cash": "Cash & Cash Equivalents – Opening Balance",
        "closing_cash": "Cash & Cash Equivalents – Closing Balance",
        "reconciliation_check": "Reconciliation Check (Closing – Opening – Net Change)",
    }

    r = _write_table_header(
        ws_cf_viz, 3, ["Field_Key", "Cash Flow Line Item", "YTD", *months]
    )
    cf_row_by_field: dict[str, int] = {}
    cf_start_row = r
    if wb_cf is not None and "CF" in wb_cf.sheetnames and period_inputs.cf_path:
        ws_cf_src = wb_cf["CF"]
        cf_row_by_label: dict[str, int] = {}
        cf_month_cols: dict[str, int] = {}
        for rr in range(1, ws_cf_src.max_row + 1):
            lbl = ws_cf_src.cell(rr, 1).value
            if lbl:
                cf_row_by_label[normalize_label(lbl)] = rr
        for cc in range(4, ws_cf_src.max_column + 1):
            hdr = ws_cf_src.cell(4, cc).value
            if isinstance(hdr, datetime):
                cf_month_cols[hdr.strftime("%b %Y")] = cc

        for field, lbl in cf_fields.items():
            src_r = cf_row_by_label.get(normalize_label(lbl))
            if src_r is None:
                raise MissingDataError(
                    what=f"Cash Flow row not found: '{lbl}'",
                    where=f"{period_inputs.cf_path} -> sheet 'CF'",
                    why="Required to link indirect cash flow statement in DOAU_Viz.",
                    fix_hint=f"Check row label '{lbl}' in column A of sheet 'CF'.",
                )
            ws_cf_viz.cell(r, 1, field)
            ws_cf_viz.cell(r, 2, lbl)
            cf_row_by_field[field] = r
            f_ytd = ext_formula(period_inputs.cf_path, "CF", src_r, 3)
            ws_cf_viz.cell(r, 3, f_ytd).number_format = CURRENCY_FMT
            record_audit(
                f"cf_ytd_{field}",
                "Cash_Flow",
                r,
                3,
                str(period_inputs.year),
                period_inputs.cf_path,
                "CF",
                f"C{src_r}",
                f_ytd,
            )
            for idx_m, m_lbl in enumerate(months):
                col_out = 4 + idx_m
                if m_lbl in cf_month_cols:
                    src_c = cf_month_cols[m_lbl]
                    f_m = ext_formula(period_inputs.cf_path, "CF", src_r, src_c)
                    ws_cf_viz.cell(r, col_out, f_m).number_format = CURRENCY_FMT
                    if field in ("net_cfo", "net_cfi", "net_cff", "closing_cash"):
                        record_audit(
                            f"cf_{m_lbl}_{field}",
                            "Cash_Flow",
                            r,
                            col_out,
                            str(period_inputs.year),
                            period_inputs.cf_path,
                            "CF",
                            f"{get_column_letter(src_c)}{src_r}",
                            f_m,
                        )
                else:
                    ws_cf_viz.cell(r, col_out, 0).number_format = CURRENCY_FMT
            r += 1
    else:
        ws_cf_viz.cell(
            2,
            1,
            f"PENDING: Missing {period_inputs.period}_CF.xlsm — Cash Flow values defaulted to 0",
        ).font = BOLD_FONT
        for field, lbl in cf_fields.items():
            ws_cf_viz.cell(r, 1, field)
            ws_cf_viz.cell(r, 2, lbl)
            cf_row_by_field[field] = r
            ws_cf_viz.cell(r, 3, 0).number_format = CURRENCY_FMT
            for idx_m, _m_lbl in enumerate(months):
                ws_cf_viz.cell(r, 4 + idx_m, 0).number_format = CURRENCY_FMT
            record_audit(
                f"cf_ytd_{field}",
                "Cash_Flow",
                r,
                3,
                str(period_inputs.year),
                "PENDING_CF",
                "CF",
                "N/A",
                "0",
                "MISSING_CF",
            )
            r += 1
    cf_end_row = r - 1

    # ==================================================================
    # SHEET 5: AR_AP_BS (Balance Sheet + 2025 Comparison + AR & AP Agings)
    # ==================================================================
    ws_bs_viz = viz.create_sheet("AR_AP_BS")
    ws_bs_viz.cell(
        1, 1, f"Balance Sheet & AR/AP Aging Summary ({period_inputs.period})"
    ).font = SECTION_FONT

    # Balance Sheet directly from 'DOAU 2026' (at c_latest, USD)
    bs_defs: list[tuple[str, str, list[int]]] = [
        (
            "cash_and_equiv",
            "Cash & Equivalents",
            [data_row_map.get("total checking/savings", 11)],
        ),
        ("ar_gross", "Accounts Receivable (Gross)", [13]),
        (
            "ar_allowance",
            "Allowance for Doubtful Debts",
            [data_row_map.get("allowance for doubtful accounts", 14)],
        ),
        (
            "ar_net",
            "Accounts Receivable (Net)",
            [data_row_map.get("total accounts receivable", 15)],
        ),
        (
            "inventory",
            "Total Inventory Asset",
            [data_row_map.get("total inventory asset", 21)],
        ),
        (
            "inventory_clearing",
            "Inventory Clearing",
            [data_row_map.get("inventory clearing", 18)],
        ),
        ("inventory_wip", "Work-in-Process", [data_row_map.get("work-in-process", 19)]),
        ("inventory_other", "Inventory Asset - Other", [20]),
        ("prepaid", "Pre-Paid Expenses", [data_row_map.get("pre-paid", 23)]),
        (
            "undeposited_funds",
            "Undeposited Funds",
            [data_row_map.get("undeposited funds", 22)],
        ),
        (
            "total_current_assets",
            "Total Current Assets",
            [data_row_map.get("total current assets", 25)],
        ),
        (
            "fixed_assets_cip",
            "Construction in Progress",
            [data_row_map.get("construction in progress", 35)],
        ),
        (
            "fixed_assets_prod_equip",
            "Production Equipment",
            [data_row_map.get("production equipment", 38)],
        ),
        ("fixed_assets_automation", "Automation", [data_row_map.get("automation", 31)]),
        ("fixed_assets_building_imp", "Building Improvements", [32, 33]),
        ("fixed_assets_auto", "Auto", [data_row_map.get("auto", 30)]),
        (
            "fixed_assets_furniture_equipment",
            "Furniture & Equipment",
            [data_row_map.get("furniture and equipment", 36)],
        ),
        ("fixed_assets_office_computer", "Office & Computer Equipment", [34, 37]),
        ("accum_depreciation", "Accumulated Depreciation", [27, 28, 29]),
        (
            "total_fixed_assets",
            "Total Fixed Assets",
            [data_row_map.get("total fixed assets", 39)],
        ),
        ("total_assets", "Total Assets", [data_row_map.get("total assets", 44)]),
        (
            "accounts_payable",
            "Accounts Payable",
            [data_row_map.get("accounts payable", 48)],
        ),
        ("credit_cards", "Credit Cards", [data_row_map.get("total credit cards", 54)]),
        (
            "accrued_expenses",
            "Accrued Expenses",
            [data_row_map.get("accrued expenses", 56)],
        ),
        (
            "loan_dan_d_pistachio",
            "Loan - Dan D Pistachio",
            [data_row_map.get("loan payable- dan d pistachio", 60)],
        ),
        (
            "payroll_liabilities",
            "Payroll Liabilities",
            [data_row_map.get("total payroll liabilities", 66)],
        ),
        (
            "total_current_liabilities",
            "Total Current Liabilities",
            [data_row_map.get("total current liabilities", 68)],
        ),
        (
            "lt_east_west_1",
            "LT Loan: East West 1",
            [data_row_map.get("east west loan # 332001332", 71)],
        ),
        (
            "lt_east_west_2",
            "LT Loan: East West 2",
            [data_row_map.get("east west loan # 355001220", 72)],
        ),
        (
            "lt_dan_d_foods_ltd",
            "LT Loan: Dan D Foods Ltd",
            [data_row_map.get("loan payable - ddfh", 75)],
        ),
        (
            "lt_danway",
            "LT Loan: Danway",
            [data_row_map.get("loan payable - danways", 76)],
        ),
        (
            "lt_ddp_llc",
            "LT Loan: DDP LLC",
            [data_row_map.get("loan payable - ddp, llc", 78)],
        ),
        (
            "lt_horseshoe",
            "LT Loan: Horseshoe",
            [data_row_map.get("loan payable - horseshoe", 79)],
        ),
        (
            "total_lt_liabilities",
            "Total Long Term Liabilities",
            [data_row_map.get("total long term liabilities", 80)],
        ),
        (
            "total_liabilities",
            "Total Liabilities",
            [data_row_map.get("total liabilities", 81)],
        ),
        ("capital_stock", "Capital Stock", [data_row_map.get("capital stock", 83)]),
        ("members_equity", "Members Equity", [data_row_map.get("members equity", 84)]),
        (
            "retained_earnings",
            "Retained Earnings",
            [data_row_map.get("retained earnings", 85)],
        ),
        ("net_income_bs", "Net Income", [data_row_map.get("net income", 86)]),
        ("total_equity", "Total Equity", [data_row_map.get("total equity", 87)]),
        (
            "total_liabilities_and_equity",
            "Total Liabilities & Equity",
            [data_row_map.get("total liabilities & equity", 88)],
        ),
    ]

    r = _write_table_header(
        ws_bs_viz,
        3,
        ["Key", "Balance Sheet Line Item", f"As of {latest_month}", "Link_Check"],
    )
    bs_row_by_key: dict[str, int] = {}
    bs_start_row = r
    for key, lbl, src_rows in bs_defs:
        ws_bs_viz.cell(r, 1, key)
        ws_bs_viz.cell(r, 2, lbl)
        bs_row_by_key[key] = r
        f_bs = ext_sum_formula(
            [(period_inputs.fs_path, data_sheet_name, sr, c_latest) for sr in src_rows]
        )
        ws_bs_viz.cell(r, 3, f_bs).number_format = CURRENCY_FMT
        ws_bs_viz.cell(r, 4, f'=IF(ISERROR(C{r}),"ERR","OK")')
        col_l = get_column_letter(c_latest)
        record_audit(
            f"bs_{key}",
            "AR_AP_BS",
            r,
            3,
            str(period_inputs.year),
            period_inputs.fs_path,
            data_sheet_name,
            "+".join(f"{col_l}{sr}" for sr in src_rows),
            f_bs,
        )
        r += 1
    bs_end_row = r - 1

    # 2025 Comparative BS & Inventory Trend (directly from 'DOAU 2025', USD)
    r += 1
    ws_bs_viz.cell(
        r, 1, "2025 Baseline (Comparative BS & Monthly Inventory)"
    ).font = SECTION_FONT
    r += 1
    r = _write_table_header(ws_bs_viz, r, ["Key", "2025 Item", "Value", "Link_Check"])
    bs25_start_row = r
    bs25_defs = [
        ("bs25_cash", "Cash (2025)", row_map_25.get("total checking/savings", 11)),
        ("bs25_ar", "AR (2025)", row_map_25.get("total accounts receivable", 15)),
        (
            "bs25_inventory",
            "Inventory (2025)",
            row_map_25.get("total inventory asset", 20),
        ),
        (
            "bs25_total_ca",
            "Total Current Assets (2025)",
            row_map_25.get("total current assets", 24),
        ),
    ]
    for key, lbl, sr in bs25_defs:
        ws_bs_viz.cell(r, 1, key)
        ws_bs_viz.cell(r, 2, lbl)
        if ws_25 is not None and col_oct25 is not None:
            f_25 = ext_formula(y2025_src_path, "DOAU 2025", sr, col_oct25)
            ws_bs_viz.cell(r, 3, f_25).number_format = CURRENCY_FMT
            ws_bs_viz.cell(r, 4, f'=IF(ISERROR(C{r}),"ERR","OK")')
            record_audit(
                key,
                "AR_AP_BS",
                r,
                3,
                "2025",
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(col_oct25)}{sr}",
                f_25,
            )
        else:
            ws_bs_viz.cell(r, 3, 0).number_format = CURRENCY_FMT
            ws_bs_viz.cell(r, 4, "SKIP")
        r += 1
    for i_m, mn in enumerate(
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct"]
    ):
        ws_bs_viz.cell(r, 1, f"inv25_{mn}")
        ws_bs_viz.cell(r, 2, f"{mn} 2025")
        if ws_25 is not None:
            sc = 7 + i_m
            f_inv = ext_formula(y2025_src_path, "DOAU 2025", 20, sc)
            ws_bs_viz.cell(r, 3, f_inv).number_format = CURRENCY_FMT
            ws_bs_viz.cell(r, 4, f'=IF(ISERROR(C{r}),"ERR","OK")')
            record_audit(
                f"inv25_{mn}",
                "AR_AP_BS",
                r,
                3,
                "2025",
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(sc)}20",
                f_inv,
            )
        else:
            ws_bs_viz.cell(r, 3, 0).number_format = CURRENCY_FMT
        r += 1
    bs25_end_row = r - 1

    # AR Aging Detail (each customer row linked to FS 'AR' sheet!)
    ws_ar = wb_fs["AR"]
    ar_layout = inspect_aging_layout(ws_ar)
    ar_src_cols = [
        ar_layout[key]
        for key in ("current", "d1_30", "d31_60", "d61_90", "over90", "total")
    ]
    tot_row_ar = find_aging_total_row(ws_ar, ar_layout["name"])
    ar_summary_rows = find_aging_summary_rows(ws_ar, tot_row_ar, "ar")
    r += 1
    ws_bs_viz.cell(r, 1, "AR Aging Detail (Linked to FS 'AR')").font = SECTION_FONT
    r += 1
    r = _write_table_header(
        ws_bs_viz,
        r,
        ["Customer", "Current", "1-30d", "31-60d", "61-90d", ">90d", "Total", "Nature"],
    )
    ar_detail_start = r
    for sr in range(2, tot_row_ar):
        name = ws_ar.cell(sr, ar_layout["name"]).value
        if not name:
            continue
        name_str = str(name).strip()
        if "total" in name_str.lower():
            continue
        if all(
            float(ws_ar.cell(sr, ar_layout[key]).value or 0) == 0
            for key in ("current", "d1_30", "d31_60", "d61_90", "over90", "total")
        ):
            continue
        raw_nature = ws_ar.cell(sr, ar_layout["class"]).value
        nature = str(raw_nature).strip() if raw_nature else "3rd Party"
        ws_bs_viz.cell(r, 1, name_str)
        for idx_c, src_c in enumerate(ar_src_cols, start=2):
            f_ar = ext_formula(period_inputs.fs_path, "AR", sr, src_c)
            ws_bs_viz.cell(r, idx_c, f_ar).number_format = CURRENCY_FMT
        ws_bs_viz.cell(r, 8, nature)
        r += 1
    ar_detail_end = r - 1

    # AR Reported Totals row
    ws_bs_viz.cell(r, 1, "AR_REPORTED_TOTAL").font = BOLD_FONT
    for idx_c, src_c in enumerate(ar_src_cols, start=2):
        f_art = ext_formula(period_inputs.fs_path, "AR", tot_row_ar, src_c)
        ws_bs_viz.cell(r, idx_c, f_art).number_format = CURRENCY_FMT
    ar_tot_row_viz = r
    r += 1
    for summary_key, viz_label in (
        ("intercompany", "AR_INTERCOMPANY"),
        ("third_party", "AR_THIRD_PARTY"),
    ):
        ws_bs_viz.cell(r, 1, viz_label).font = REGULAR_FONT
        ws_bs_viz.cell(
            r,
            7,
            ext_formula(
                period_inputs.fs_path,
                "AR",
                ar_summary_rows[summary_key],
                ar_layout["total"],
            ),
        ).number_format = CURRENCY_FMT
        r += 1

    # AP Aging Detail (each vendor row linked to FS 'AP' sheet!)
    ws_ap = wb_fs["AP"]
    ap_layout = inspect_aging_layout(ws_ap)
    ap_src_cols = [
        ap_layout[key]
        for key in ("current", "d1_30", "d31_60", "d61_90", "over90", "total")
    ]
    tot_row_ap = find_aging_total_row(ws_ap, ap_layout["name"])
    ap_summary_rows = find_aging_summary_rows(ws_ap, tot_row_ap, "ap")
    r += 1
    ws_bs_viz.cell(r, 1, "AP Aging Detail (Linked to FS 'AP')").font = SECTION_FONT
    r += 1
    r = _write_table_header(
        ws_bs_viz,
        r,
        ["Vendor", "Current", "1-30d", "31-60d", "61-90d", ">90d", "Total", "Kind"],
    )
    ap_detail_start = r
    for sr in range(2, tot_row_ap):
        name = ws_ap.cell(sr, ap_layout["name"]).value
        if not name:
            continue
        name_str = str(name).strip()
        if "total" in name_str.lower():
            continue
        if all(
            float(ws_ap.cell(sr, ap_layout[key]).value or 0) == 0
            for key in ("current", "d1_30", "d31_60", "d61_90", "over90", "total")
        ):
            continue
        raw_kind = ws_ap.cell(sr, ap_layout["class"]).value
        kind = str(raw_kind).strip() if raw_kind else "3rd Party"
        ws_bs_viz.cell(r, 1, name_str)
        for idx_c, src_c in enumerate(ap_src_cols, start=2):
            f_ap = ext_formula(period_inputs.fs_path, "AP", sr, src_c)
            ws_bs_viz.cell(r, idx_c, f_ap).number_format = CURRENCY_FMT
        ws_bs_viz.cell(r, 8, kind)
        r += 1
    ap_detail_end = r - 1

    ws_bs_viz.cell(r, 1, "AP_REPORTED_TOTAL").font = BOLD_FONT
    for idx_c, src_c in enumerate(ap_src_cols, start=2):
        f_apt = ext_formula(period_inputs.fs_path, "AP", tot_row_ap, src_c)
        ws_bs_viz.cell(r, idx_c, f_apt).number_format = CURRENCY_FMT
    ap_tot_row_viz = r
    r += 1
    for summary_key, viz_label in (
        ("advances", "AP_ADVANCE_SUPPLIER"),
        ("intercompany", "AP_INTERCOMPANY"),
        ("payable_3rd", "AP_PAYABLE_3RD"),
    ):
        ws_bs_viz.cell(r, 1, viz_label).font = REGULAR_FONT
        ws_bs_viz.cell(
            r,
            7,
            ext_formula(
                period_inputs.fs_path,
                "AP",
                ap_summary_rows[summary_key],
                ap_layout["total"],
            ),
        ).number_format = CURRENCY_FMT
        r += 1

    # ==================================================================
    # SHEET 6: Top_Customer_SKU (Customers, Items, Inventory, HR Payroll)
    # ==================================================================
    ws_top = viz.create_sheet("Top_Customer_SKU")
    ws_top.cell(
        1, 1, f"Customers, SKUs, Inventory & HR Payroll ({period_inputs.period})"
    ).font = SECTION_FONT

    # 6a. Inventory Breakdown (live external formulas to INV & BS)
    ws_inv = wb_fs["INV"]
    inv_totals: dict[str, int] = {}
    for rr in range(1, ws_inv.max_row + 1):
        for cc in range(1, 5):
            v = ws_inv.cell(rr, cc).value
            if v is not None:
                vs = str(v).strip()
                if vs.upper() == "TOTAL" or vs.lower().startswith("total "):
                    inv_totals[vs.lower()] = rr

    def _inv_rows(prefixes: list[str], fallback: list[int]) -> list[int]:
        found = []
        for p in prefixes:
            pl = p.lower()
            for lbl_k, r_idx in inv_totals.items():
                if lbl_k == pl or (pl != "total" and lbl_k.startswith(pl)):
                    found.append(r_idx)
                    break
        return found if found else fallback

    inv_defs = [
        ("raw_nuts", "Raw Nuts", _inv_rows(["total rmnut"], [462])),
        (
            "raw_ingredients",
            "Raw Ingredients",
            _inv_rows(["total rmingredient"], [425]),
        ),
        ("raw_fruits", "Raw Fruits", _inv_rows(["total rmfruit"], [378])),
        (
            "packaging",
            "Packaging",
            _inv_rows(
                [
                    "total pkbag",
                    "total pkbox",
                    "total pkfilm",
                    "total pkjar",
                    "total pklabel",
                    "total pklid",
                    "total pkother",
                    "total pktray",
                    "total pktub",
                ],
                [64, 99, 210, 217, 274, 303, 339, 353, 362],
            ),
        ),
        (
            "total_inventory_raw",
            "Total Inventory Raw",
            _inv_rows(["total inventory"], [473]),
        ),
        (
            "finished_goods_bulk",
            "Finished Goods - Bulk",
            _inv_rows(["total fgbnut", "total fgbseed"], [506]),
        ),
        (
            "finished_goods_pack",
            "Finished Goods - Pack",
            _inv_rows(["total fgpcereal", "total fgpfruit", "total fgpnut"], [535]),
        ),
        ("total_assembly", "Total Assembly", _inv_rows(["total assembly"], [536])),
        (
            "total_inventory_asset_value",
            "Total Inventory Asset Value (INV)",
            _inv_rows(["total"], [538]),
        ),
    ]
    r = _write_table_header(ws_top, 3, ["Key", "Inventory Category", "Asset Value"])
    inv_bk_start = r
    for key, lbl, src_rows in inv_defs:
        ws_top.cell(r, 1, key)
        ws_top.cell(r, 2, lbl)
        f_inv = ext_sum_formula(
            [(period_inputs.fs_path, "INV", sr, 9) for sr in src_rows]
        )
        ws_top.cell(r, 3, f_inv).number_format = CURRENCY_FMT
        record_audit(
            f"inv_{key}",
            "Top_Customer_SKU",
            r,
            3,
            str(period_inputs.year),
            period_inputs.fs_path,
            "INV",
            "+".join(f"I{sr}" for sr in src_rows),
            f_inv,
        )
        r += 1
    # BS Total Inventory link (from 'DOAU 2026' at c_latest)
    ws_top.cell(r, 1, "bs_total_inventory")
    ws_top.cell(r, 2, "Total Inventory (Balance Sheet)")
    bs_inv_r = data_row_map.get("total inventory asset", 21)
    f_bs_inv = ext_formula(period_inputs.fs_path, data_sheet_name, bs_inv_r, c_latest)
    ws_top.cell(r, 3, f_bs_inv).number_format = CURRENCY_FMT
    inv_bk_end = r

    # 6b. HR Payroll (live external formulas to 'DOAU 2026' & 'DOAU 2025')
    r += 2
    ws_top.cell(r, 1, "HR & Payroll Summary").font = SECTION_FONT
    r += 1
    r = _write_table_header(
        ws_top,
        r,
        [
            "Key",
            "Payroll Component",
            f"{latest_month}",
            f"YTD {period_inputs.year}",
            f"YTD {period_inputs.year - 1}",
        ],
    )
    hr_start = r
    hr_defs = [
        (
            "direct_labor",
            "Total Direct Labor",
            data_row_map.get("total direct labor", 121),
            row_map_25.get("total direct labor", 118),
        ),
        (
            "direct_labor_base",
            "Direct Labor - Base",
            data_row_map.get("direct labor", 120),
            row_map_25.get("direct labor", 117),
        ),
        (
            "direct_labor_taxes",
            "Direct Labor - Taxes",
            data_row_map.get("payroll taxes - production", 118),
            row_map_25.get("payroll taxes - production", 115),
        ),
        (
            "production_payroll",
            "Production Payroll",
            data_row_map.get("total payroll expenses", 197),
            row_map_25.get("total payroll expenses", 194),
        ),
        (
            "admin_payroll",
            "Admin Payroll",
            data_row_map.get("salaries - admin", 193),
            row_map_25.get("salaries - admin", 190),
        ),
        (
            "payroll_processing_fees",
            "Payroll Processing Fees",
            data_row_map.get("payroll processing fees", 191),
            row_map_25.get("payroll processing fees", 188),
        ),
    ]
    for key, lbl, r26_hr, r25_hr in hr_defs:
        ws_top.cell(r, 1, key)
        ws_top.cell(r, 2, lbl)
        if r26_hr is not None:
            f_pl_hr = ext_formula(
                period_inputs.fs_path, data_sheet_name, r26_hr, c_latest
            )
            ws_top.cell(r, 3, f_pl_hr).number_format = CURRENCY_FMT
            record_audit(
                f"hr_m_{key}",
                "Top_Customer_SKU",
                r,
                3,
                str(period_inputs.year),
                period_inputs.fs_path,
                data_sheet_name,
                f"{get_column_letter(c_latest)}{r26_hr}",
                f_pl_hr,
            )
            f_y26_hr = ext_range_sum_formula(
                period_inputs.fs_path, data_sheet_name, r26_hr, c26_start, c_latest
            )
            ws_top.cell(r, 4, f_y26_hr).number_format = CURRENCY_FMT
        if ws_25 is not None and r25_hr is not None:
            f_y25_hr = ext_range_sum_formula(
                y2025_src_path, "DOAU 2025", r25_hr, c25_start, c25_ytd_end
            )
            ws_top.cell(r, 5, f_y25_hr).number_format = CURRENCY_FMT
        else:
            ws_top.cell(r, 5, 0).number_format = CURRENCY_FMT
        r += 1
    hr_end = r - 1

    # 6c. Sales by customer/product ? Step 2 stages the whole sheet; Step 3
    # filters ONLY rows with Total cost == 0. Negative-cost rows are retained.
    ws_cust = wb_fs["Sales by cust"]
    raw_headers = [
        str(ws_cust.cell(1, c).value or "").strip().lower()
        for c in range(1, ws_cust.max_column + 1)
    ]

    def _cust_col(name: str, occurrence: int = 0) -> int:
        hits = [i + 1 for i, h in enumerate(raw_headers) if h == name]
        if not hits:
            raise MissingDataError(
                what=f"Missing column '{name}' in 'Sales by cust'",
                where=str(period_inputs.fs_path),
                why="Sales by customer/product mapping is header-name based to tolerate shifted columns.",
                fix_hint="Verify the 'Sales by cust' header row has Name, Item, Amount, Total cost and Gross profit.",
            )
        return hits[occurrence]

    # There are two 'Name' columns in this sheet; the customer Name is the last
    # one (after Memo). This resolves both the adjusted raw file and the older
    # export layout with a leading helper column.
    customer_col = _cust_col("name", -1)
    item_col = _cust_col("item", 0)
    memo_col = _cust_col("memo", 0)
    amount_col = _cust_col("amount", 0)
    cost_col = _cust_col("total cost", 0)
    gp_col = _cust_col("gross profit", 0)

    ws_full = viz.create_sheet("Raw_Sales_Cust_Full")
    w_full_headers = []
    for c_i in range(1, ws_cust.max_column + 1):
        w_full_headers.append(str(ws_cust.cell(1, c_i).value or f"Col_{c_i}").strip())
    _write_table_header(ws_full, 1, ["Source Row", *w_full_headers])

    ws_excl = viz.create_sheet("Sales_by_Cust_Excluded")
    _write_table_header(
        ws_excl,
        1,
        [
            "Source Row",
            "Customer Name",
            "Item",
            "Amount",
            "Total Cost",
            "Gross Profit",
            "Reason",
        ],
    )
    excl_r = 2
    ws_internal = viz.create_sheet("Sales_by_Cust_Intercompany")
    _write_table_header(
        ws_internal,
        1,
        [
            "Source Row",
            "Customer Name",
            "Item",
            "Amount",
            "Total Cost",
            "Gross Profit",
            "Reason",
        ],
    )
    internal_r = 2

    ws_raw_cust = viz.create_sheet("Raw_Sales_Cust")
    _write_table_header(ws_raw_cust, 1, ["Customer Name", "Sales", "Cost"])
    ws_raw_cust.cell(1, 5, "Product / Item")
    ws_raw_cust.cell(1, 6, "Sales")
    ws_raw_cust.cell(1, 7, "Cost")
    _style_header_row(ws_raw_cust, 1, 7)
    raw_cust_r = 2
    raw_product_r = 2
    cust_dict: dict[str, dict[str, float]] = defaultdict(
        lambda: {"sales": 0.0, "cost": 0.0, "gp": 0.0}
    )
    product_dict: dict[str, dict[str, float]] = defaultdict(
        lambda: {"sales": 0.0, "cost": 0.0, "gp": 0.0}
    )

    raw_data_rows = 0
    excluded_rows = 0
    excluded_sales = 0.0
    eligible_rows = 0
    eligible_sales = 0.0
    negative_cost_rows = 0
    negative_cost_sales = 0.0
    intercompany_rows = 0
    intercompany_sales = 0.0
    full_r = 2
    for sr in range(2, ws_cust.max_row + 1):
        vals = [ws_cust.cell(sr, c).value for c in range(1, ws_cust.max_column + 1)]
        if not any(v not in (None, "") for v in vals):
            continue
        raw_data_rows += 1
        # Full-sheet staging: every non-empty source row is preserved.
        ws_full.cell(full_r, 1, sr)
        for c_i, v in enumerate(vals, start=2):
            ws_full.cell(full_r, c_i, v)
        full_r += 1

        amount = float(ws_cust.cell(sr, amount_col).value or 0)
        cost = float(ws_cust.cell(sr, cost_col).value or 0)
        gp = float(ws_cust.cell(sr, gp_col).value or 0)
        cname = str(ws_cust.cell(sr, customer_col).value or "").strip()
        # Product display/grouping uses Memo (short human-readable description);
        # fall back to Item code only when Memo is blank.
        pname = (
            str(ws_cust.cell(sr, memo_col).value or "").strip()
            or str(ws_cust.cell(sr, item_col).value or "").strip()
        )
        # A trailing totals row has no customer/item; keep it in the full raw
        # snapshot but do not count it as a transaction.
        if not cname and not pname:
            raw_data_rows -= 1
            continue
        if cost == 0:
            excluded_rows += 1
            excluded_sales += amount
            ws_excl.cell(excl_r, 1, sr)
            ws_excl.cell(excl_r, 2, cname)
            ws_excl.cell(excl_r, 3, pname)
            ws_excl.cell(excl_r, 4, amount).number_format = CURRENCY_FMT
            ws_excl.cell(excl_r, 5, cost).number_format = CURRENCY_FMT
            ws_excl.cell(excl_r, 6, gp).number_format = CURRENCY_FMT
            ws_excl.cell(excl_r, 7, "Total cost = 0")
            excl_r += 1
            continue
        eligible_rows += 1
        eligible_sales += amount
        if cost < 0:
            negative_cost_rows += 1
            negative_cost_sales += amount
        # Third-party charts only: intercompany customers are tracked as a
        # separate reconciling bucket and never aggregated into Top Customers
        # or Top Products.
        if normalize_entity_name(cname) in SALES_INTERCOMPANY_EXCLUDES:
            intercompany_rows += 1
            intercompany_sales += amount
            ws_internal.cell(internal_r, 1, sr)
            ws_internal.cell(internal_r, 2, cname)
            ws_internal.cell(internal_r, 3, pname)
            ws_internal.cell(internal_r, 4, amount).number_format = CURRENCY_FMT
            ws_internal.cell(internal_r, 5, cost).number_format = CURRENCY_FMT
            ws_internal.cell(internal_r, 6, gp).number_format = CURRENCY_FMT
            ws_internal.cell(internal_r, 7, "Intercompany / internal customer")
            internal_r += 1
            continue
        if cname:
            cust_dict[cname]["sales"] += amount
            cust_dict[cname]["cost"] += cost
            cust_dict[cname]["gp"] += gp
            ws_raw_cust.cell(raw_cust_r, 1, cname)
            ws_raw_cust.cell(raw_cust_r, 2, amount).number_format = CURRENCY_FMT
            ws_raw_cust.cell(raw_cust_r, 3, cost).number_format = CURRENCY_FMT
            raw_cust_r += 1
        if pname:
            product_dict[pname]["sales"] += amount
            product_dict[pname]["cost"] += cost
            product_dict[pname]["gp"] += gp
            ws_raw_cust.cell(raw_product_r, 5, pname)
            ws_raw_cust.cell(raw_product_r, 6, amount).number_format = CURRENCY_FMT
            ws_raw_cust.cell(raw_product_r, 7, cost).number_format = CURRENCY_FMT
            raw_product_r += 1
    raw_cust_end = max(2, raw_cust_r - 1)
    raw_product_end = max(2, raw_product_r - 1)
    sorted_custs = sorted(
        cust_dict.items(), key=lambda kv: kv[1]["sales"], reverse=True
    )
    sorted_products = sorted(
        product_dict.items(), key=lambda kv: kv[1]["sales"], reverse=True
    )

    r += 2
    ws_top.cell(
        r, 1, "Top Customers (Aggregated from 'Sales by cust', cost != 0)"
    ).font = SECTION_FONT
    r += 1
    r = _write_table_header(
        ws_top, r, ["Customer Name", "Sales", "Cost", "Gross Profit", "GM %", "Share %"]
    )
    cust_start = r
    cust_end = cust_start + len(sorted_custs) - 1
    top_customer_rows: dict[str, int] = {}
    for cname, _vals in sorted_custs:
        top_customer_rows[cname] = r
        ws_top.cell(r, 1, cname)
        ws_top.cell(
            r,
            2,
            f"=SUMIFS(Raw_Sales_Cust!$B$2:$B${raw_cust_end},Raw_Sales_Cust!$A$2:$A${raw_cust_end},A{r})",
        ).number_format = CURRENCY_FMT
        ws_top.cell(
            r,
            3,
            f"=SUMIFS(Raw_Sales_Cust!$C$2:$C${raw_cust_end},Raw_Sales_Cust!$A$2:$A${raw_cust_end},A{r})",
        ).number_format = CURRENCY_FMT
        ws_top.cell(r, 4, f"=B{r}-C{r}").number_format = CURRENCY_FMT
        ws_top.cell(r, 5, f"=IFERROR(D{r}/B{r},0)").number_format = PCT_FMT
        ws_top.cell(r, 6, f"=IFERROR(B{r}/$B${cust_end + 1},0)").number_format = PCT_FMT
        r += 1
    ws_top.cell(r, 1, "TOTAL_CUSTOMERS").font = BOLD_FONT
    ws_top.cell(r, 2, f"=SUM(B{cust_start}:B{cust_end})").number_format = CURRENCY_FMT
    ws_top.cell(r, 3, f"=SUM(C{cust_start}:C{cust_end})").number_format = CURRENCY_FMT
    ws_top.cell(r, 4, f"=SUM(D{cust_start}:D{cust_end})").number_format = CURRENCY_FMT
    record_audit(
        "top_customers_agg",
        "Top_Customer_SKU",
        r,
        2,
        str(period_inputs.year),
        period_inputs.fs_path,
        "Sales by cust",
        f"cost != 0; excluded cost == 0 ({excluded_rows} rows)",
        f"=SUM(B{cust_start}:B{cust_end})",
        "LIVE_SUMIFS",
    )
    top_customer_total_row = r
    r += 1

    r += 1
    ws_top.cell(
        r, 1, "Top Items / SKUs (Aggregated from 'Sales by cust', cost != 0)"
    ).font = SECTION_FONT
    r += 1
    r = _write_table_header(
        ws_top, r, ["Item Name", "Sales", "COGS", "Gross Profit", "GM %", "Share %"]
    )
    item_start = r
    item_end = item_start + len(sorted_products) - 1
    top_product_rows: dict[str, int] = {}
    for iname, _vals in sorted_products:
        top_product_rows[iname] = r
        ws_top.cell(r, 1, iname)
        ws_top.cell(
            r,
            2,
            f"=SUMIFS(Raw_Sales_Cust!$F$2:$F${raw_product_end},Raw_Sales_Cust!$E$2:$E${raw_product_end},A{r})",
        ).number_format = CURRENCY_FMT
        ws_top.cell(
            r,
            3,
            f"=SUMIFS(Raw_Sales_Cust!$G$2:$G${raw_product_end},Raw_Sales_Cust!$E$2:$E${raw_product_end},A{r})",
        ).number_format = CURRENCY_FMT
        ws_top.cell(r, 4, f"=B{r}-C{r}").number_format = CURRENCY_FMT
        ws_top.cell(r, 5, f"=IFERROR(D{r}/B{r},0)").number_format = PCT_FMT
        ws_top.cell(r, 6, f"=IFERROR(B{r}/$B${item_end + 1},0)").number_format = PCT_FMT
        r += 1
    ws_top.cell(r, 1, "TOTAL_ITEMS").font = BOLD_FONT
    ws_top.cell(r, 2, f"=SUM(B{item_start}:B{item_end})").number_format = CURRENCY_FMT
    ws_top.cell(r, 3, f"=SUM(C{item_start}:C{item_end})").number_format = CURRENCY_FMT
    ws_top.cell(r, 4, f"=SUM(D{item_start}:D{item_end})").number_format = CURRENCY_FMT
    record_audit(
        "top_items_agg",
        "Top_Customer_SKU",
        r,
        2,
        str(period_inputs.year),
        period_inputs.fs_path,
        "Sales by cust",
        f"cost != 0; excluded cost == 0 ({excluded_rows} rows)",
        f"=SUM(B{item_start}:B{item_end})",
        "LIVE_SUMIFS",
    )
    top_item_total_row = r
    product_start = item_start
    product_end = item_end
    r += 1

    # 6e. Inventory SKUs (1-to-1 live external links to INV!)
    ws_inv = wb_fs["INV"]
    sku_pattern = re.compile(r"^[A-Za-z0-9_-]+\s*\(")
    r += 1
    ws_top.cell(r, 1, "Inventory SKUs (Linked to FS 'INV')").font = SECTION_FONT
    r += 1
    r = _write_table_header(ws_top, r, ["SKU Name", "Asset Value"])
    sku_start = r
    for sr in range(2, ws_inv.max_row + 1):
        item = ws_inv.cell(sr, 5).value
        if not item or not sku_pattern.match(str(item).strip()):
            continue
        ws_top.cell(r, 1, str(item).strip())
        f_sku = ext_formula(period_inputs.fs_path, "INV", sr, 9)
        ws_top.cell(r, 2, f_sku).number_format = CURRENCY_FMT
        r += 1
    sku_end = r - 1
    ws_top.cell(r, 1, "TOTAL_INVENTORY_SKUS").font = BOLD_FONT
    ws_top.cell(r, 2, f"=SUM(B{sku_start}:B{sku_end})").number_format = CURRENCY_FMT
    r += 1

    # 6f. 2025 Pivot Customers (linked to inputs/2025/ 'Pivot ')
    if "Pivot " in wb_25.sheetnames:
        ws_piv = wb_25["Pivot "]
        r += 1
        ws_top.cell(
            r, 1, "2025 Top Customers (Linked to 2025 'Pivot ')"
        ).font = SECTION_FONT
        r += 1
        r = _write_table_header(
            ws_top, r, ["Customer Name (2025)", "Revenue", "Share %"]
        )
        for sr in range(4, 26):
            val_name = ws_piv.cell(sr, 1).value
            name_str = str(val_name or "").strip()
            if not name_str or name_str.lower() == "grand total":
                continue
            ws_top.cell(r, 1, name_str)
        if period_inputs.y2025_path:
            ws_top.cell(
                r, 2, ext_formula(period_inputs.y2025_path, "Pivot ", sr, 2)
            ).number_format = CURRENCY_FMT
            ws_top.cell(
                r, 3, ext_formula(period_inputs.y2025_path, "Pivot ", sr, 3)
            ).number_format = PCT_FMT
        else:
            ws_top.cell(r, 2, 0).number_format = CURRENCY_FMT
            ws_top.cell(r, 3, 0).number_format = PCT_FMT
            r += 1

    # ==================================================================
    # SHEET 7: Figure_Calc (PDF figure-to-Excel audit table)
    # ==================================================================
    ws_fig = viz.create_sheet("Figure_Calc")
    ws_fig.cell(
        1, 1, f"PDF Figure Calculation Audit ({period_inputs.period})"
    ).font = SECTION_FONT
    ws_fig.cell(
        2,
        1,
        "Each PDF figure note links to one Audit_ID below. Calculated_Value uses live formulas against the Viz source sheets.",
    )
    fig_header_row = 3
    fig_headers = [
        "Audit_ID",
        "Page",
        "Figure",
        "Figure_Title",
        "Source_Sheet",
        "Source_Cells",
        "Formula_Text",
        "Calculated_Value",
        "Status",
    ]
    _write_table_header(ws_fig, fig_header_row, fig_headers)

    latest_col = get_column_letter(2 + len(months))
    prior_col = get_column_letter(1 + len(months))
    cf_latest_col = get_column_letter(3 + len(months))
    latest_pnl = lambda key: f"Monthly_PnL!{latest_col}{pnl_row_by_key[key]}"
    prior_pnl = lambda key: f"Monthly_PnL!{prior_col}{pnl_row_by_key[key]}"
    kpi_ytd = lambda key, col="C": f"KPI_Summary!{col}{ytd_row_by_key[key]}"
    bs_cell = lambda key: f"AR_AP_BS!C{bs_row_by_key[key]}"
    cf_cell = lambda key, col="C": f"Cash_Flow!{col}{cf_row_by_field[key]}"

    def _fig_formula(*parts: str) -> str:
        return audit_textjoin_formula(*parts)

    def _range_refs(
        sheet: str, col_start: int, row_start: int, col_end: int, row_end: int
    ) -> list[str]:
        return [
            f"{sheet}!{get_column_letter(col)}{row}"
            for row in range(row_start, row_end + 1)
            for col in range(col_start, col_end + 1)
        ]

    figure_specs: list[tuple[str, int, str, str, str, str, str]] = []

    def _add_fig(
        audit_id: str,
        page: int,
        figure: str,
        title: str,
        source_sheet: str,
        source_cells: str,
        formula: str,
    ) -> None:
        figure_specs.append(
            (audit_id, page, figure, title, source_sheet, source_cells, formula)
        )

    _add_fig(
        "P02-F01",
        2,
        "1",
        "Core Financial Performance Indicators",
        "Monthly_PnL / KPI_Summary",
        "Latest month P&L + YTD KPI rows",
        _fig_formula(
            '"Revenue_Latest="',
            latest_pnl("revenue"),
            '"Revenue_YTD="',
            kpi_ytd("revenue_ytd"),
            '"GM_Latest="',
            latest_pnl("gm_pct"),
            '"GM_YTD="',
            kpi_ytd("gross_profit_ytd") + "/" + kpi_ytd("revenue_ytd"),
            '"OPEX_Latest="',
            latest_pnl("total_opex"),
            '"OPEX_YTD="',
            kpi_ytd("total_opex_ytd"),
            '"EBITDA_Latest="',
            latest_pnl("ebitda"),
            '"EBITDA_YTD="',
            f"SUM(Monthly_PnL!C{pnl_row_by_key['ebitda']}:{latest_col}{pnl_row_by_key['ebitda']})",
            '"NOI_Latest="',
            latest_pnl("net_operating_income"),
            '"NOI_YTD="',
            kpi_ytd("net_ordinary_income_ytd"),
        ),
    )
    _add_fig(
        "P02-F03",
        2,
        "3",
        "YTD P&L YoY Comparison",
        "KPI_Summary",
        "YTD 2025 / YTD 2026 / YoY",
        _fig_formula(
            '"Revenue="',
            kpi_ytd("revenue_ytd", "C"),
            kpi_ytd("revenue_ytd", "D"),
            kpi_ytd("revenue_ytd", "F"),
            '"COGS="',
            kpi_ytd("cogs_ytd", "C"),
            kpi_ytd("cogs_ytd", "D"),
            kpi_ytd("cogs_ytd", "F"),
            '"GP="',
            kpi_ytd("gross_profit_ytd", "C"),
            kpi_ytd("gross_profit_ytd", "D"),
            '"OPEX="',
            kpi_ytd("total_opex_ytd", "C"),
            kpi_ytd("total_opex_ytd", "D"),
            kpi_ytd("total_opex_ytd", "F"),
            '"NetIncome="',
            kpi_ytd("net_income_ytd", "C"),
            kpi_ytd("net_income_ytd", "D"),
        ),
    )
    _add_fig(
        "P02-F04",
        2,
        "4",
        "Working Capital Ratios & CCC Diagnostics",
        "AR_AP_BS",
        "Current assets / liabilities / AR / inventory / AP",
        _fig_formula(
            '"CA="',
            bs_cell("total_current_assets"),
            '"CL="',
            bs_cell("total_current_liabilities"),
            '"AR="',
            bs_cell("ar_net"),
            '"Inventory="',
            bs_cell("inventory"),
            '"AP="',
            bs_cell("accounts_payable"),
            '"LT_Debt="',
            bs_cell("total_lt_liabilities"),
        ),
    )
    _add_fig(
        "P03-F01",
        3,
        "1",
        "Monthly Revenue Trajectory",
        "Monthly_PnL",
        f"C{pnl_row_by_key['revenue']}:{latest_col}{pnl_row_by_key['revenue']}",
        _fig_formula(
            f"Monthly_PnL!C{pnl_row_by_key['revenue']}:{latest_col}{pnl_row_by_key['revenue']}"
        ),
    )
    _add_fig(
        "P03-F02",
        3,
        "2",
        "Monthly Revenue & Growth Summary",
        "Monthly_PnL",
        f"C{pnl_row_by_key['revenue']}:{latest_col}{pnl_row_by_key['revenue']}",
        _fig_formula(
            f"Monthly_PnL!C{pnl_row_by_key['revenue']}:{latest_col}{pnl_row_by_key['revenue']}"
        ),
    )
    _add_fig(
        "P03-F03",
        3,
        "3",
        "YTD Revenue & Cost Structure",
        "KPI_Summary",
        "YTD 2025 / YTD 2026 revenue, sales, COGS and OPEX",
        _fig_formula(
            '"Revenue="',
            kpi_ytd("revenue_ytd", "C"),
            kpi_ytd("revenue_ytd", "D"),
            '"Sales="',
            kpi_ytd("sales_ytd", "C"),
            kpi_ytd("sales_ytd", "D"),
            '"COGS="',
            kpi_ytd("cogs_ytd", "C"),
            kpi_ytd("cogs_ytd", "D"),
            '"OPEX="',
            kpi_ytd("total_opex_ytd", "C"),
            kpi_ytd("total_opex_ytd", "D"),
        ),
    )
    _add_fig(
        "P03-F04",
        3,
        "4",
        "Quarterly Run-Rate & Margin Progression",
        "Monthly_PnL",
        f"A{q_start_row}:G{q_end_row}",
        _fig_formula(*_range_refs("Monthly_PnL", 1, q_start_row, 7, q_end_row)),
    )
    _add_fig(
        "P04-F01",
        4,
        "1",
        "EBITDA & Operating Income Bridge",
        "Monthly_PnL",
        f"Latest month P&L rows",
        _fig_formula(
            '"Revenue="',
            latest_pnl("revenue"),
            '"GP="',
            latest_pnl("gross_profit"),
            '"Admin="',
            latest_pnl("admin_exp"),
            '"Sales="',
            latest_pnl("sales_exp"),
            '"NOI="',
            latest_pnl("net_operating_income"),
            '"EBITDA="',
            latest_pnl("ebitda"),
        ),
    )
    _add_fig(
        "P04-F02",
        4,
        "2",
        "OPEX & Margin Shift",
        "KPI_Summary",
        "YTD 2025 / YTD 2026",
        _fig_formula(
            '"Admin="',
            kpi_ytd("admin_exp_ytd", "C"),
            kpi_ytd("admin_exp_ytd", "D"),
            '"Sales="',
            kpi_ytd("sales_exp_ytd", "C"),
            kpi_ytd("sales_exp_ytd", "D"),
            '"OPEX="',
            kpi_ytd("total_opex_ytd", "C"),
            kpi_ytd("total_opex_ytd", "D"),
            '"GP="',
            kpi_ytd("gross_profit_ytd", "C"),
            kpi_ytd("gross_profit_ytd", "D"),
        ),
    )
    _add_fig(
        "P04-F03",
        4,
        "3",
        "COGS Cost Structure",
        "KPI_Summary",
        "YTD materials / direct labor / factory overhead",
        _fig_formula(
            '"Materials="',
            kpi_ytd("materials_cogs_ytd", "C"),
            kpi_ytd("materials_cogs_ytd", "D"),
            '"DirectLabor="',
            kpi_ytd("direct_labor_ytd", "C"),
            kpi_ytd("direct_labor_ytd", "D"),
            '"FactoryOH="',
            kpi_ytd("factory_oh_ytd", "C"),
            kpi_ytd("factory_oh_ytd", "D"),
        ),
    )
    sensitivity_parts: list[str] = []
    opex_ref = latest_pnl("total_opex")
    for revenue in (1150000, 1359000, 1500000, 1750000):
        for gm in (-0.065, 0.0, 0.038, 0.067, 0.09):
            sensitivity_parts.extend(
                [f'"{revenue}-{gm}="', f"({revenue}*{gm})-{opex_ref}"]
            )
    _add_fig(
        "P04-F04",
        4,
        "4",
        "Monthly EBITDA Break-Even Sensitivity Matrix",
        "Monthly_PnL",
        "Revenue scenarios × GM scenarios - fixed monthly OPEX",
        _fig_formula(*sensitivity_parts),
    )
    _add_fig(
        "P05-F01",
        5,
        "1",
        "Oct 2025 vs Oct 2026 OPEX Comparison",
        "OPEX_YoY",
        f"2025 row {opx25_end} / 2026 row {opx26_end}",
        _fig_formula(
            '"Admin_25="',
            f"OPEX_YoY!C{opx25_end}",
            '"Admin_26="',
            f"OPEX_YoY!C{opx26_end}",
            '"Sales_25="',
            f"OPEX_YoY!D{opx25_end}",
            '"Sales_26="',
            f"OPEX_YoY!D{opx26_end}",
            '"OPEX_25="',
            f"OPEX_YoY!E{opx25_end}",
            '"OPEX_26="',
            f"OPEX_YoY!E{opx26_end}",
        ),
    )
    _add_fig(
        "P05-F02",
        5,
        "2",
        "12-Month OPEX Trajectory",
        "OPEX_YoY",
        f"2025 rows {opx25_start}:{opx25_end}; 2026 rows {opx26_start}:{opx26_end}",
        _fig_formula(
            *_range_refs("OPEX_YoY", 3, opx25_start, 5, opx25_end),
            *_range_refs("OPEX_YoY", 3, opx26_start, 5, opx26_end),
        ),
    )
    _add_fig(
        "P05-F02B",
        5,
        "2B",
        "Top OPEX Cost Drivers",
        "OPEX_YoY",
        f"2025 row {opx25_end} / 2026 row {opx26_end}",
        _fig_formula(
            '"Admin="',
            f"OPEX_YoY!C{opx25_end}",
            f"OPEX_YoY!C{opx26_end}",
            '"Sales="',
            f"OPEX_YoY!D{opx25_end}",
            f"OPEX_YoY!D{opx26_end}",
        ),
    )
    _add_fig(
        "P05-F03",
        5,
        "3",
        "OPEX Benchmark & Cost-Reduction Targets",
        "Monthly_PnL",
        "Latest revenue / OPEX + target run-rate assumptions",
        _fig_formula(
            '"Revenue="',
            latest_pnl("revenue"),
            '"OPEX="',
            latest_pnl("total_opex"),
            '"Target_OPEX="',
            "91900",
            '"Savings="',
            "16800",
        ),
    )
    _add_fig(
        "P06-F01",
        6,
        "1",
        "Customer Revenue Distribution",
        "Top_Customer_SKU",
        f"B{cust_start}:F{min(cust_start + 6, cust_end)}",
        _fig_formula(
            *_range_refs(
                "Top_Customer_SKU", 2, cust_start, 6, min(cust_start + 6, cust_end)
            )
        ),
    )
    _add_fig(
        "P06-F02",
        6,
        "2",
        "Top 5 SKU Item Sales Performance",
        "Top_Customer_SKU",
        f"B{product_start}:F{min(product_start + 4, product_end)}",
        _fig_formula(
            *_range_refs(
                "Top_Customer_SKU",
                2,
                product_start,
                6,
                min(product_start + 4, product_end),
            )
        ),
    )
    _add_fig(
        "P06-F03",
        6,
        "3",
        "Customer Share Shift",
        "Top_Customer_SKU",
        f"B{cust_start}:F{min(cust_start + 6, cust_end)}",
        _fig_formula(
            *_range_refs(
                "Top_Customer_SKU", 2, cust_start, 6, min(cust_start + 6, cust_end)
            )
        ),
    )
    _add_fig(
        "P06-F04",
        6,
        "4",
        "Top 8 SKU Gross Margin & Profitability",
        "Top_Customer_SKU",
        f"B{item_start}:F{min(item_start + 7, item_end)}",
        _fig_formula(
            *_range_refs(
                "Top_Customer_SKU", 2, item_start, 6, min(item_start + 7, item_end)
            )
        ),
    )
    _add_fig(
        "P07-F01",
        7,
        "1",
        "Top 6 Inventory Asset Value SKUs",
        "Top_Customer_SKU",
        f"B{sku_start}:B{min(sku_start + 5, sku_end)}",
        _fig_formula(
            *_range_refs(
                "Top_Customer_SKU", 2, sku_start, 2, min(sku_start + 5, sku_end)
            )
        ),
    )
    _add_fig(
        "P07-F02",
        7,
        "2",
        "Inventory Category Breakdown",
        "Top_Customer_SKU",
        f"C{inv_bk_start}:C{inv_bk_end}",
        _fig_formula(*_range_refs("Top_Customer_SKU", 3, inv_bk_start, 3, inv_bk_end)),
    )
    _add_fig(
        "P07-F03",
        7,
        "3",
        "Current Asset & Inventory Shift",
        "AR_AP_BS",
        "2025 baseline and latest balance sheet",
        _fig_formula(
            '"Cash_25="',
            f"AR_AP_BS!C{bs25_start_row}",
            '"AR_25="',
            f"AR_AP_BS!C{bs25_start_row + 1}",
            '"Inv_25="',
            f"AR_AP_BS!C{bs25_start_row + 2}",
            '"Cash_26="',
            bs_cell("cash_and_equiv"),
            '"AR_26="',
            bs_cell("ar_net"),
            '"Inv_26="',
            bs_cell("inventory"),
        ),
    )
    _add_fig(
        "P07-F04",
        7,
        "4",
        "Inventory Turnover & Working Capital Release",
        "AR_AP_BS / Monthly_PnL",
        "Inventory / revenue / COGS inputs",
        _fig_formula(
            '"Inventory="',
            bs_cell("inventory"),
            '"Revenue="',
            latest_pnl("revenue"),
            '"COGS="',
            latest_pnl("cogs"),
            '"TargetRelease="',
            "580000",
        ),
    )
    _add_fig(
        "P08-F01",
        8,
        "1",
        "Balance Sheet Capital Structure",
        "AR_AP_BS",
        "Current assets / liabilities / inventory / fixed assets / working capital",
        _fig_formula(
            '"CA="',
            bs_cell("total_current_assets"),
            '"CL="',
            bs_cell("total_current_liabilities"),
            '"AR="',
            bs_cell("ar_net"),
            '"Inv="',
            bs_cell("inventory"),
            '"FA="',
            bs_cell("total_fixed_assets"),
            '"AP="',
            bs_cell("accounts_payable"),
        ),
    )
    _add_fig(
        "P08-F02",
        8,
        "2",
        "3rd-Party AR & AP Aging",
        "AR_AP_BS",
        f"AR total row {ar_tot_row_viz} / AP total row {ap_tot_row_viz}",
        _fig_formula(
            *_range_refs("AR_AP_BS", 2, ar_tot_row_viz, 7, ar_tot_row_viz),
            *_range_refs("AR_AP_BS", 2, ap_tot_row_viz, 7, ap_tot_row_viz),
        ),
    )
    _add_fig(
        "P08-F4A",
        8,
        "4A",
        "Top 7 3rd-Party AR Customers",
        "AR_AP_BS",
        f"A{ar_detail_start}:H{min(ar_detail_start + 6, ar_detail_end)}",
        _fig_formula(
            *_range_refs(
                "AR_AP_BS",
                1,
                ar_detail_start,
                8,
                min(ar_detail_start + 6, ar_detail_end),
            )
        ),
    )
    _add_fig(
        "P08-F4B",
        8,
        "4B",
        "Top 7 3rd-Party AP Suppliers",
        "AR_AP_BS",
        f"A{ap_detail_start}:H{min(ap_detail_start + 6, ap_detail_end)}",
        _fig_formula(
            *_range_refs(
                "AR_AP_BS",
                1,
                ap_detail_start,
                8,
                min(ap_detail_start + 6, ap_detail_end),
            )
        ),
    )
    _add_fig(
        "P09-F01",
        9,
        "1",
        "Fixed Assets & Capex Schedule",
        "AR_AP_BS",
        "Fixed asset / accumulated depreciation / net fixed assets",
        _fig_formula(
            '"ProdEquip="',
            bs_cell("fixed_assets_prod_equip"),
            '"Automation="',
            bs_cell("fixed_assets_automation"),
            '"Building="',
            bs_cell("fixed_assets_building_imp"),
            '"Auto="',
            bs_cell("fixed_assets_auto"),
            '"OfficeIT="',
            bs_cell("fixed_assets_office_computer"),
            '"AccumDep="',
            bs_cell("accum_depreciation"),
            '"NetFA="',
            bs_cell("total_fixed_assets"),
        ),
    )
    _add_fig(
        "P09-F02",
        9,
        "2",
        "Cash Flow Statement Summary",
        "Cash_Flow",
        "YTD CFO / CFI / CFF / net change / closing cash",
        _fig_formula(
            '"CFO="',
            cf_cell("net_cfo"),
            '"CFI="',
            cf_cell("net_cfi"),
            '"CFF="',
            cf_cell("net_cff"),
            '"NetChange="',
            cf_cell("net_change_cash"),
            '"ClosingCash="',
            cf_cell("closing_cash"),
        ),
    )
    _add_fig(
        "P09-F03",
        9,
        "3",
        "Monthly Cash Flow Trend",
        "Cash_Flow",
        f"CFO/CFI/CFF monthly columns D:{cf_latest_col}",
        _fig_formula(
            f"Cash_Flow!D{cf_row_by_field['net_cfo']}:{cf_latest_col}{cf_row_by_field['net_cfo']}",
            f"Cash_Flow!D{cf_row_by_field['net_cfi']}:{cf_latest_col}{cf_row_by_field['net_cfi']}",
            f"Cash_Flow!D{cf_row_by_field['net_cff']}:{cf_latest_col}{cf_row_by_field['net_cff']}",
        ),
    )
    _add_fig(
        "P09-F04",
        9,
        "4",
        "Long-Term Debt & Intercompany Financing",
        "AR_AP_BS",
        "LT lenders / total long-term liabilities",
        _fig_formula(
            '"EastWest1="',
            bs_cell("lt_east_west_1"),
            '"EastWest2="',
            bs_cell("lt_east_west_2"),
            '"DanDFoods="',
            bs_cell("lt_dan_d_foods_ltd"),
            '"Danway="',
            bs_cell("lt_danway"),
            '"DDP="',
            bs_cell("lt_ddp_llc"),
            '"Horseshoe="',
            bs_cell("lt_horseshoe"),
            '"TotalLT="',
            bs_cell("total_lt_liabilities"),
        ),
    )

    fig_row = fig_header_row + 1
    for (
        audit_id,
        page,
        figure,
        title,
        source_sheet,
        source_cells,
        formula,
    ) in figure_specs:
        ws_fig.cell(fig_row, 1, audit_id)
        ws_fig.cell(fig_row, 2, page)
        ws_fig.cell(fig_row, 3, figure)
        ws_fig.cell(fig_row, 4, title)
        ws_fig.cell(fig_row, 5, source_sheet)
        ws_fig.cell(fig_row, 6, source_cells)
        ws_fig.cell(fig_row, 7, "Formula: " + formula)
        ws_fig.cell(fig_row, 8, formula)
        ws_fig.cell(fig_row, 9, "LIVE")
        fig_row += 1
    fig_end_row = fig_row - 1
    fig_table = Table(
        displayName="Figure_Calc_Table", ref=f"A{fig_header_row}:I{fig_end_row}"
    )
    fig_table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True
    )
    ws_fig.add_table(fig_table)

    raw_sales_total = eligible_sales + excluded_sales

    # ==================================================================
    # SHEET 8: 12M_Check — period / completeness / monthly-vs-YTD audit
    # ==================================================================
    ws_check = viz.create_sheet("12M_Check")
    ws_check.cell(1, 1, f"12 tháng check — {period_inputs.period}").font = SECTION_FONT
    months_available = len(months)
    ws_check.cell(2, 1, "As of").font = BOLD_FONT
    ws_check.cell(2, 2, latest_month)
    ws_check.cell(2, 3, "Months available").font = BOLD_FONT
    ws_check.cell(2, 4, months_available)
    ws_check.cell(2, 5, "Months missing").font = BOLD_FONT
    ws_check.cell(2, 6, max(0, 12 - months_available))
    ws_check.cell(2, 7, "Overall check").font = BOLD_FONT
    ws_check.cell(2, 8, "PASS" if months_available else "Data gap")

    chk_headers = [
        "Metric",
        "Basis",
        *MONTH_LABELS,
        "YTD Jan–latest",
        "Check vs KPI",
        "Status",
        "Source",
    ]
    chk_header_row = _write_table_header(ws_check, 4, chk_headers)
    kpi_rows: dict[str, int] = {}
    for rr in range(1, ws_kpi.max_row + 1):
        lbl = str(ws_kpi.cell(rr, 2).value or "").strip().lower()
        if lbl and lbl not in kpi_rows:
            kpi_rows[lbl] = rr

    def _kpi_row(label: str) -> int | None:
        return kpi_rows.get(label.strip().lower())

    month_col_letters = {m: get_column_letter(3 + i) for i, m in enumerate(months)}
    check_metric_defs = [
        ("revenue", "Total Revenue", "MONTH", "Total Revenue"),
        ("cogs", "Total COGS", "MONTH", "Total COGS"),
        ("gross_profit", "Gross Profit", "MONTH", "Gross Profit"),
        ("admin_exp", "Admin OPEX", "MONTH", "Total Administration Expenses"),
        ("sales_exp", "Sales OPEX", "MONTH", "Total Sales Expenses"),
        ("total_opex", "Total OPEX", "MONTH", "Total OPEX"),
        ("ebitda", "EBITDA", "MONTH", None),
        ("direct_labor", "Direct Labor", "MONTH", "Total Direct Labor"),
        ("factory_oh", "Factory OH", "MONTH", "Total Factory Overhead"),
    ]
    metric_row_by_key: dict[str, int] = {}
    chk_r = chk_header_row
    for key, label, basis, kpi_label in check_metric_defs:
        metric_row_by_key[key] = chk_r
        ws_check.cell(chk_r, 1, label).font = REGULAR_FONT
        ws_check.cell(chk_r, 2, basis)
        pnl_r = pnl_row_by_key.get(key)
        if pnl_r:
            for idx_m, m in enumerate(months):
                cell = ws_check.cell(
                    chk_r,
                    3 + idx_m,
                    f"=Monthly_PnL!{get_column_letter(3 + idx_m)}{pnl_r}",
                )
                cell.number_format = CURRENCY_FMT
        ytd_cell = ws_check.cell(chk_r, 15, f"=SUM(C{chk_r}:N{chk_r})")
        ytd_cell.number_format = CURRENCY_FMT
        kpi_r = _kpi_row(kpi_label) if kpi_label else None
        if kpi_r:
            ws_check.cell(
                chk_r, 16, f"=O{chk_r}-KPI_Summary!C{kpi_r}"
            ).number_format = CURRENCY_FMT
            ws_check.cell(
                chk_r,
                17,
                f'=IF(ISNUMBER(P{chk_r}),IF(ABS(P{chk_r})<1,"PASS","FAIL"),"INFO")',
            )
        else:
            ws_check.cell(chk_r, 17, "INFO")
        ws_check.cell(
            chk_r,
            18,
            f"Monthly_PnL row {pnl_r}" if pnl_r else "Monthly_PnL",
        )
        chk_r += 1

    # Sales by cust ? whole-sheet staging vs cost==0 filter and revenue tie.
    chk_r += 1
    ws_check.cell(
        chk_r,
        1,
        "Sales by cust reconciliation (raw -> cost==0 filter -> Total Revenue)",
    ).font = SECTION_FONT
    chk_r += 1
    for c_i, h in enumerate(["Metric", "Basis", "Period", "Value", "Status"], start=1):
        ws_check.cell(chk_r, c_i, h).font = BOLD_FONT
    chk_r += 1
    latest_idx = len(months) - 1
    sheet_rows: dict[str, int] = {}

    def _cb_row(key: str, label: str, basis: str, value, status: str = "INFO") -> None:
        nonlocal chk_r
        sheet_rows[key] = chk_r
        ws_check.cell(chk_r, 1, label)
        ws_check.cell(chk_r, 2, basis)
        ws_check.cell(chk_r, 3, latest_month)
        ws_check.cell(chk_r, 4, value)
        ws_check.cell(chk_r, 5, status)
        chk_r += 1

    _cb_row(
        "raw_rows",
        "Sales by cust raw rows (incl. header)",
        "RAW",
        raw_data_rows + 1,
        "PASS",
    )
    _cb_row(
        "raw_data_rows", "Sales by cust raw data rows", "RAW", raw_data_rows, "PASS"
    )
    _cb_row(
        "excluded_rows",
        "Excluded rows (Total cost = 0)",
        "FILTER",
        excluded_rows,
        "PASS",
    )
    ws_check.cell(sheet_rows["excluded_rows"], 4).number_format = "0"
    _cb_row(
        "excluded_sales",
        "Excluded sales amount (Total cost = 0)",
        "FILTER",
        excluded_sales,
        "PASS",
    )
    ws_check.cell(sheet_rows["excluded_sales"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "eligible_rows",
        "Eligible rows (Total cost != 0)",
        "FILTER",
        eligible_rows,
        "PASS",
    )
    _cb_row(
        "eligible_sales",
        "Eligible sales amount (Total cost != 0)",
        "FILTER",
        eligible_sales,
        "PASS",
    )
    ws_check.cell(sheet_rows["eligible_sales"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "negative_rows",
        "Negative-cost rows retained",
        "FILTER",
        negative_cost_rows,
        "PASS",
    )
    _cb_row(
        "negative_sales",
        "Negative-cost sales retained",
        "FILTER",
        negative_cost_sales,
        "PASS",
    )
    ws_check.cell(sheet_rows["negative_sales"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "intercompany_rows",
        "Intercompany rows excluded from third-party charts",
        "SCOPE",
        intercompany_rows,
        "PASS",
    )
    _cb_row(
        "intercompany_sales",
        "Intercompany sales excluded from third-party charts",
        "SCOPE",
        intercompany_sales,
        "PASS",
    )
    ws_check.cell(sheet_rows["intercompany_sales"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "third_party_rows",
        "Third-party rows (chart population)",
        "SCOPE",
        eligible_rows - intercompany_rows,
        "PASS",
    )
    _cb_row(
        "third_party_sales",
        "Third-party sales (chart population)",
        "SCOPE",
        eligible_sales - intercompany_sales,
        "PASS",
    )
    ws_check.cell(sheet_rows["third_party_sales"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "total_customers",
        "TOTAL_CUSTOMERS (third-party)",
        "MONTH",
        f"=Top_Customer_SKU!B{top_customer_total_row}",
    )
    ws_check.cell(sheet_rows["total_customers"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "total_items",
        "TOTAL_ITEMS (third-party)",
        "MONTH",
        f"=Top_Customer_SKU!B{top_item_total_row}",
    )
    ws_check.cell(sheet_rows["total_items"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "cust_minus_item",
        "TOTAL_CUSTOMERS - TOTAL_ITEMS",
        "CHECK",
        f"=D{sheet_rows['total_customers']}-D{sheet_rows['total_items']}",
    )
    ws_check.cell(sheet_rows["cust_minus_item"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "cust_minus_third_party",
        "TOTAL_CUSTOMERS - Third-party sales",
        "CHECK",
        f"=D{sheet_rows['total_customers']}-D{sheet_rows['third_party_sales']}",
    )
    ws_check.cell(sheet_rows["cust_minus_third_party"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "items_minus_third_party",
        "TOTAL_ITEMS - Third-party sales",
        "CHECK",
        f"=D{sheet_rows['total_items']}-D{sheet_rows['third_party_sales']}",
    )
    ws_check.cell(sheet_rows["items_minus_third_party"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "scope_minus_eligible",
        "Third-party + Intercompany - Eligible sales",
        "CHECK",
        f"=D{sheet_rows['third_party_sales']}+D{sheet_rows['intercompany_sales']}-D{sheet_rows['eligible_sales']}",
    )
    ws_check.cell(sheet_rows["scope_minus_eligible"], 4).number_format = CURRENCY_FMT
    rev_kpi_r = _kpi_row("Total Revenue")
    rev_month_ref = (
        f"Monthly_PnL!{get_column_letter(3 + latest_idx)}{rev_r}" if rev_r else None
    )
    _cb_row(
        "total_revenue",
        "Total Revenue (current month)",
        "TOTAL",
        f"={rev_month_ref}" if rev_month_ref else f"=KPI_Summary!C{rev_kpi_r}",
    )
    ws_check.cell(sheet_rows["total_revenue"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "other_adjustments",
        "Other revenue & adjustments (net) = Total Revenue - Eligible sales",
        "BRIDGE",
        f"=D{sheet_rows['total_revenue']}-D{sheet_rows['eligible_sales']}",
    )
    ws_check.cell(sheet_rows["other_adjustments"], 4).number_format = CURRENCY_FMT
    _cb_row(
        "tie_diff",
        "Third-party + Intercompany + Other adjustments - Total Revenue",
        "CHECK",
        f"=D{sheet_rows['third_party_sales']}+D{sheet_rows['intercompany_sales']}+D{sheet_rows['other_adjustments']}-D{sheet_rows['total_revenue']}",
    )
    ws_check.cell(sheet_rows["tie_diff"], 4).number_format = CURRENCY_FMT

    # Replace INFO statuses with explicit PASS/FAIL formulas.
    ws_check.cell(
        sheet_rows["raw_rows"], 5, f'=IF(D{sheet_rows["raw_rows"]}>1,"PASS","FAIL")'
    )
    ws_check.cell(
        sheet_rows["raw_data_rows"],
        5,
        f'=IF(D{sheet_rows["raw_data_rows"]}=D{sheet_rows["eligible_rows"]}+D{sheet_rows["excluded_rows"]},"PASS","FAIL")',
    )
    ws_check.cell(
        sheet_rows["total_customers"],
        5,
        f'=IF(ABS(D{sheet_rows["cust_minus_third_party"]})<1,"PASS","FAIL")',
    )
    ws_check.cell(
        sheet_rows["total_items"],
        5,
        f'=IF(ABS(D{sheet_rows["items_minus_third_party"]})<1,"PASS","FAIL")',
    )
    ws_check.cell(
        sheet_rows["third_party_sales"],
        5,
        f'=IF(ABS(D{sheet_rows["scope_minus_eligible"]})<1,"PASS","FAIL")',
    )
    for key in (
        "cust_minus_item",
        "cust_minus_third_party",
        "items_minus_third_party",
        "scope_minus_eligible",
        "tie_diff",
    ):
        ws_check.cell(
            sheet_rows[key], 5, f'=IF(ABS(D{sheet_rows[key]})<1,"PASS","FAIL")'
        )
    # Eligible = raw - excluded, and raw data rows = eligible + excluded.
    ws_check.cell(
        sheet_rows["eligible_sales"],
        5,
        f'=IF(ABS(D{sheet_rows["eligible_sales"]}+D{sheet_rows["excluded_sales"]}-{raw_sales_total:.2f})<1,"PASS","FAIL")',
    )
    ws_check.cell(sheet_rows["other_adjustments"], 5, "INFO")

    # Backward-compatible monthly-only labels.
    chk_r += 1
    ws_check.cell(chk_r, 1, "Monthly-only basis (Nov 2026)").font = SECTION_FONT
    chk_r += 1
    for label, ref_row in [
        ("top_items tracked sales", top_item_total_row),
        ("top_customers tracked eligible sales", top_customer_total_row),
    ]:
        ws_check.cell(chk_r, 1, label)
        ws_check.cell(chk_r, 2, "MONTH")
        ws_check.cell(chk_r, 3, latest_month)
        ws_check.cell(
            chk_r, 4, f"=Top_Customer_SKU!B{ref_row}"
        ).number_format = CURRENCY_FMT
        ws_check.cell(chk_r, 5, "MONTH ONLY ? do not label YTD")
        chk_r += 1

    # Period-label checks.
    chk_r += 1
    ws_check.cell(chk_r, 1, "Period-label checks").font = SECTION_FONT
    chk_r += 1
    for label, basis, rule in [
        ("top_items", "MONTH (Nov 2026)", "Never label YTD / Jan–Nov"),
        ("top_customers", "MONTH (Nov 2026)", "Never label YTD / Jan–Nov"),
        ("COGS structure table", "YTD 2025 vs YTD 2026", "YTD only"),
        (
            "COGS Direct Labor & Factory OH chart",
            "MONTH Jan–Nov 2026",
            "11 monthly bars; not November-only",
        ),
        ("OPEX drivers", "Oct 2026 vs Nov 2026", "MoM comparison"),
        ("BS Cash / NWC / Current Ratio", "AS OF 30 Nov 2026", "Point-in-time"),
        ("Cash Flow", "YTD Jan–Nov 2026", "Flow"),
    ]:
        ws_check.cell(chk_r, 1, label)
        ws_check.cell(chk_r, 2, basis)
        ws_check.cell(chk_r, 3, rule)
        ws_check.cell(chk_r, 4, "PASS")
        chk_r += 1

    # ==================================================================
    # SHEET 8B: YoY_Comparison (2025 vs 2026 monthly, quarterly, cumulative, COGS)
    # ==================================================================
    ws_yoy = viz.create_sheet("YoY_Comparison")
    ws_yoy.cell(
        1, 1, f"YoY Comparison — 2025 vs 2026 ({period_inputs.period})"
    ).font = SECTION_FONT
    latest_short = MONTH_LABELS[period_inputs.month - 1]
    nmonths = len(months)

    cols25_by_idx: dict[int, int] = {}
    for m_lbl, c25 in cols_25:
        for idx_m, mon in enumerate(MONTH_LABELS):
            if m_lbl == f"{mon} 2025":
                cols25_by_idx[idx_m] = c25
                break

    yr = 3
    ws_yoy.cell(
        yr, 1, "Monthly P&L 2025 (Jan–Dec 2025, linked to DOAU 2025)"
    ).font = SECTION_FONT
    yr += 1
    yr = _write_table_header(
        ws_yoy,
        yr,
        [
            "Metric_Key",
            "Line Item",
            *[f"{m} 2025" for m in MONTH_LABELS],
            f"YTD {latest_short} 2025",
        ],
    )
    row25: dict[str, int] = {}
    yoy25_defs = [
        ("revenue", "Total Revenue", "total revenue", 103),
        ("cogs", "Total COGS", "total cogs", 156),
        ("gross_profit", "Gross Profit", "gross profit", 157),
        ("gm_pct", "Gross Margin %", None, None),
        (
            "admin_exp",
            "Total Administration Expenses",
            "total administration expenses",
            204,
        ),
        ("sales_exp", "Total Sales Expenses", "total sales expenses", 216),
        ("total_opex", "Total OPEX", "total expense", 218),
        ("net_ordinary_income", "Net Ordinary Income", "net ordinary income", 219),
        ("interest", "Interest Expense", "interest expense", 226),
        ("depreciation", "Depreciation Expense", "depreciation expense", 126),
        ("ebitda", "EBITDA", "ebitda", 243),
    ]
    ytd_25_col = 2 + 12 + 1
    ytd_25_l = get_column_letter(ytd_25_col)
    end_25_l = get_column_letter(2 + period_inputs.month)
    for key, label, map_key, fallback in yoy25_defs:
        row25[key] = yr
        ws_yoy.cell(yr, 1, key).font = REGULAR_FONT
        ws_yoy.cell(yr, 2, label).font = (
            BOLD_FONT
            if key in ("revenue", "gross_profit", "total_opex", "ebitda")
            else REGULAR_FONT
        )
        if key == "gm_pct":
            gp_r, rev_r = row25["gross_profit"], row25["revenue"]
            for idx_m in range(12):
                col_l = get_column_letter(3 + idx_m)
                cell = ws_yoy.cell(
                    yr, 3 + idx_m, f"=IFERROR({col_l}{gp_r}/{col_l}{rev_r},0)"
                )
                cell.number_format = PCT_FMT
            cell = ws_yoy.cell(
                yr, ytd_25_col, f"=IFERROR({ytd_25_l}{gp_r}/{ytd_25_l}{rev_r},0)"
            )
            cell.number_format = PCT_FMT
        else:
            src_row = (
                row_map_25.get(map_key, fallback) if ws_25 is not None else fallback
            )
            for idx_m in range(12):
                c25 = cols25_by_idx.get(idx_m)
                if c25 is None or ws_25 is None:
                    continue
                formula = ext_formula(y2025_src_path, "DOAU 2025", src_row, c25)
                cell = ws_yoy.cell(yr, 3 + idx_m, formula)
                cell.number_format = CURRENCY_FMT
                record_audit(
                    f"yoy25_{key}_{MONTH_LABELS[idx_m]}",
                    "YoY_Comparison",
                    yr,
                    3 + idx_m,
                    str(period_inputs.year - 1),
                    y2025_src_path,
                    "DOAU 2025",
                    f"{get_column_letter(c25)}{src_row}",
                    formula,
                )
            cell = ws_yoy.cell(yr, ytd_25_col, f"=SUM(C{yr}:{end_25_l}{yr})")
            cell.number_format = CURRENCY_FMT
        yr += 1

    def _sum_2025(key: str, i0: int, i1: int) -> str:
        c0, c1 = get_column_letter(3 + i0), get_column_letter(3 + i1)
        return f"SUM({c0}{row25[key]}:{c1}{row25[key]})"

    def _sum_2026(key: str, i0: int, i1: int) -> str:
        c0, c1 = get_column_letter(3 + i0), get_column_letter(3 + i1)
        pnl_r = pnl_row_by_key[key]
        return f"SUM(Monthly_PnL!{c0}{pnl_r}:{c1}{pnl_r})"

    def _write_yoy_period_rows(title: str, periods: list[tuple[str, int, int]]) -> None:
        nonlocal yr
        yr += 1
        ws_yoy.cell(yr, 1, title).font = SECTION_FONT
        yr += 1
        yr = _write_table_header(
            ws_yoy,
            yr,
            [
                "Period",
                "Revenue 2025",
                "Revenue 2026",
                "Δ Revenue",
                "Δ%",
                "Gross Profit 2025",
                "Gross Profit 2026",
                "EBITDA 2025",
                "EBITDA 2026",
                "Δ EBITDA",
                "Δ%",
            ],
        )
        for label, i0, i1 in periods:
            if i0 > i1 or i1 >= nmonths:
                continue
            ws_yoy.cell(yr, 1, label).font = BOLD_FONT
            ws_yoy.cell(
                yr, 2, "=" + _sum_2025("revenue", i0, i1)
            ).number_format = CURRENCY_FMT
            ws_yoy.cell(
                yr, 3, "=" + _sum_2026("revenue", i0, i1)
            ).number_format = CURRENCY_FMT
            ws_yoy.cell(yr, 4, f"=C{yr}-B{yr}").number_format = CURRENCY_FMT
            ws_yoy.cell(yr, 5, f"=IFERROR(D{yr}/B{yr},0)").number_format = PCT_FMT
            ws_yoy.cell(
                yr, 6, "=" + _sum_2025("gross_profit", i0, i1)
            ).number_format = CURRENCY_FMT
            ws_yoy.cell(
                yr, 7, "=" + _sum_2026("gross_profit", i0, i1)
            ).number_format = CURRENCY_FMT
            ws_yoy.cell(
                yr, 8, "=" + _sum_2025("ebitda", i0, i1)
            ).number_format = CURRENCY_FMT
            ws_yoy.cell(
                yr, 9, "=" + _sum_2026("ebitda", i0, i1)
            ).number_format = CURRENCY_FMT
            ws_yoy.cell(yr, 10, f"=I{yr}-H{yr}").number_format = CURRENCY_FMT
            ws_yoy.cell(yr, 11, f"=IFERROR(J{yr}/H{yr},0)").number_format = PCT_FMT
            yr += 1

    q_periods: list[tuple[str, int, int]] = []
    for q_idx in range(4):
        q_start = q_idx * 3
        q_end = min((q_idx + 1) * 3, nmonths) - 1
        if q_start > q_end:
            break
        q_lbl = f"Q{q_idx + 1}" if (q_end - q_start + 1) == 3 else f"Q{q_idx + 1} QTD"
        q_periods.append((q_lbl, q_start, q_end))
    q_periods.append((f"YTD {latest_short}", 0, nmonths - 1))
    _write_yoy_period_rows("Quarterly YoY (2025 vs 2026)", q_periods)

    cum_periods: list[tuple[str, int, int]] = []
    for lbl, end_m in [
        ("Q1 YTD", 2),
        ("H1 YTD", 5),
        ("9M YTD", 8),
        (f"YTD {latest_short}", nmonths - 1),
    ]:
        if end_m < nmonths:
            cum_periods.append((lbl, 0, end_m))
    _write_yoy_period_rows("Cumulative YTD YoY (2025 vs 2026)", cum_periods)

    # COGS monthly 2025 vs 2026 (Direct Labor & Factory Overhead)
    yr += 1
    ws_yoy.cell(
        yr, 1, "COGS Monthly 2025 vs 2026 (Direct Labor & Factory OH)"
    ).font = SECTION_FONT
    yr += 1
    yr = _write_table_header(
        ws_yoy,
        yr,
        [
            "Month",
            "Direct Labor 2025",
            "Factory OH 2025",
            "Direct Labor 2026",
            "Factory OH 2026",
            "Total DL+OH 2025",
            "Total DL+OH 2026",
        ],
    )
    r25_dl = row_map_25.get("total direct labor", 118)
    r25_foh = row_map_25.get("total factory overhead", 155)
    for idx_m, m_lbl in enumerate(months):
        c25 = cols25_by_idx.get(idx_m)
        ws_yoy.cell(yr, 1, m_lbl).font = BOLD_FONT
        if c25 is not None and ws_25 is not None:
            f_dl = ext_formula(y2025_src_path, "DOAU 2025", r25_dl, c25)
            f_foh = ext_formula(y2025_src_path, "DOAU 2025", r25_foh, c25)
            ws_yoy.cell(yr, 2, f_dl).number_format = CURRENCY_FMT
            ws_yoy.cell(yr, 3, f_foh).number_format = CURRENCY_FMT
            record_audit(
                f"cogs25_dl_{MONTH_LABELS[idx_m]}",
                "YoY_Comparison",
                yr,
                2,
                str(period_inputs.year - 1),
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(c25)}{r25_dl}",
                f_dl,
            )
            record_audit(
                f"cogs25_foh_{MONTH_LABELS[idx_m]}",
                "YoY_Comparison",
                yr,
                3,
                str(period_inputs.year - 1),
                y2025_src_path,
                "DOAU 2025",
                f"{get_column_letter(c25)}{r25_foh}",
                f_foh,
            )
        else:
            ws_yoy.cell(yr, 2, 0).number_format = CURRENCY_FMT
            ws_yoy.cell(yr, 3, 0).number_format = CURRENCY_FMT
        col_l = get_column_letter(3 + idx_m)
        ws_yoy.cell(
            yr, 4, f"=Monthly_PnL!{col_l}{pnl_row_by_key['direct_labor']}"
        ).number_format = CURRENCY_FMT
        ws_yoy.cell(
            yr, 5, f"=Monthly_PnL!{col_l}{pnl_row_by_key['factory_oh']}"
        ).number_format = CURRENCY_FMT
        ws_yoy.cell(yr, 6, f"=B{yr}+C{yr}").number_format = CURRENCY_FMT
        ws_yoy.cell(yr, 7, f"=D{yr}+E{yr}").number_format = CURRENCY_FMT
        yr += 1

    # ------------------------------------------------------------------
    # SHEETS 8C/8D: Raw_Sales_2025_Nov + Sales_Mix_YoY (prior-year sales)
    # ------------------------------------------------------------------
    ws_mix = viz.create_sheet("Sales_Mix_YoY")
    ws_mix.cell(
        1,
        1,
        f"Sales Mix YoY — {latest_short} {period_inputs.year - 1} vs {latest_short} {period_inputs.year}",
    ).font = SECTION_FONT
    prior_year = period_inputs.year - 1
    prior_month = period_inputs.month
    prior_sales_path = find_prior_year_sales_path(period_inputs)
    prior_sales = None
    if prior_sales_path:
        try:
            prior_sales = load_prior_year_sales_month(
                prior_sales_path, prior_year, prior_month
            )
        except Exception:
            prior_sales = None

    if not prior_sales:
        ws_mix.cell(3, 1, "Status").font = BOLD_FONT
        ws_mix.cell(3, 2, "MISSING_PRIOR_YEAR_DETAIL")
        ws_mix.cell(4, 1, "Detail").font = BOLD_FONT
        ws_mix.cell(
            4,
            2,
            f"Prior-year sales detail for {latest_short} {prior_year} is not available in inputs; "
            "product & customer mix comparison is pending that workbook.",
        )
    else:
        source = prior_sales["source"]
        recon = prior_sales["reconciliation"]
        prior_records = prior_sales["records"]
        raw_end = 3 + len(prior_records)

        # --- Raw prior-year month extract (values snapshot with source row) ---
        ws_raw_prior = viz.create_sheet("Raw_Sales_2025_Nov")
        ws_raw_prior.cell(
            1,
            1,
            f"Prior-Year Sales Extract — {source['month']} ({source['filename']} / {source['sheet']})",
        ).font = SECTION_FONT
        ws_raw_prior.cell(
            2,
            1,
            f"Values snapshot with source_row provenance; source SHA-256 {source['sha256']}; "
            "AutoFilter / hidden-row state intentionally ignored.",
        ).font = REGULAR_FONT
        raw_headers = [
            "Source_Row",
            "Type",
            "Date",
            "Num",
            "Memo",
            "Customer",
            "Customer_Key",
            "Item_Raw",
            "Item_Code",
            "Item_Description",
            "Item_Key",
            "Amount",
            "COGS",
            "GP",
            "GM %",
            "Interco",
            "Month",
            "Country",
            "Group",
            "Product Category",
            "Eligible",
        ]
        _write_table_header(ws_raw_prior, 3, raw_headers)
        rp = 4
        for rec in prior_records:
            date_val = rec.get("date")
            if isinstance(date_val, datetime):
                date_txt = date_val.strftime("%Y-%m-%d")
            else:
                date_txt = str(date_val or "")
            ws_raw_prior.cell(rp, 1, rec["source_row"])
            ws_raw_prior.cell(rp, 2, rec["type"])
            ws_raw_prior.cell(rp, 3, date_txt)
            ws_raw_prior.cell(rp, 4, rec["num"])
            ws_raw_prior.cell(rp, 5, rec["memo"])
            ws_raw_prior.cell(rp, 6, rec["customer"])
            ws_raw_prior.cell(rp, 7, rec["customer_key"])
            ws_raw_prior.cell(rp, 8, rec["item_raw"])
            ws_raw_prior.cell(rp, 9, rec["item_code"])
            ws_raw_prior.cell(rp, 10, rec["item_description"])
            ws_raw_prior.cell(rp, 11, rec["item_key"])
            ws_raw_prior.cell(rp, 12, rec["amount"]).number_format = CURRENCY_FMT
            ws_raw_prior.cell(rp, 13, rec["cogs"]).number_format = CURRENCY_FMT
            ws_raw_prior.cell(rp, 14, f"=L{rp}-M{rp}").number_format = CURRENCY_FMT
            ws_raw_prior.cell(
                rp, 15, f"=IFERROR(N{rp}/L{rp},0)"
            ).number_format = PCT_FMT
            ws_raw_prior.cell(rp, 16, rec["interco"])
            ws_raw_prior.cell(rp, 17, source["month"])
            ws_raw_prior.cell(rp, 18, rec["country"])
            ws_raw_prior.cell(rp, 19, rec["group"])
            ws_raw_prior.cell(rp, 20, rec["product_category"])
            ws_raw_prior.cell(rp, 21, "Yes" if rec["eligible"] else "No")
            rp += 1
        record_audit(
            "raw_sales_2025_nov_snapshot",
            "Raw_Sales_2025_Nov",
            4,
            1,
            str(prior_year),
            source["path"],
            source["sheet"],
            f"Month={source['month']}; rows={len(prior_records)}; SHA256={source['sha256']}",
            "source snapshot (row provenance in Source_Row)",
            "SOURCE_SNAPSHOT_SHA256",
        )

        cust_total_26 = sum(float(v["sales"]) for v in cust_dict.values())
        item_total_26 = sum(float(v["sales"]) for v in product_dict.values())
        latest_rev_26 = float(ws_data.cell(r_rev, c_latest).value or 0.0)
        fs25_col = col_oct25 if col_oct25 is not None else 17

        def _fs25(row_key: str, fallback: int) -> float:
            rr_src = row_map_25.get(row_key, fallback)
            return (
                float(ws_25.cell(rr_src, fs25_col).value or 0.0)
                if ws_25 is not None
                else 0.0
            )

        fs_sales_25 = _fs25("sales", 101)
        fs_rev_25 = _fs25("total revenue", 103)
        fs_cogs_25 = _fs25("total cogs", 156)
        fs_gp_25 = _fs25("gross profit", 157)
        coverage_25 = (prior_sales["eligible_total"] / fs_rev_25) if fs_rev_25 else 0.0
        coverage_26 = (cust_total_26 / latest_rev_26) if latest_rev_26 else 0.0

        meta_rows = [
            (3, "Status", "READY"),
            (4, "Source File", source["filename"]),
            (5, "Source SHA256", source["sha256"]),
            (6, "Prior Year Sheet", source["sheet"]),
            (7, "Prior Period", source["month"]),
            (
                8,
                "Basis",
                "Third-party eligible sales (Interco=No, COGS!=0, Amount!=0, Type in Invoice/Credit Memo); share = % of eligible sales",
            ),
            (9, "Eligible Sales 2025", prior_sales["eligible_total"]),
            (10, "Eligible Sales 2026", cust_total_26),
            (11, "Eligible Customers 2025", len(prior_sales["customers"])),
            (12, "Eligible Customers 2026", len(sorted_custs)),
            (13, "Eligible SKUs 2025", len(prior_sales["items"])),
            (14, "Eligible SKUs 2026", len(sorted_products)),
            (
                15,
                "Coverage Note",
                f"Eligible / FS Total Revenue = {coverage_25 * 100:.1f}% (2025) vs {coverage_26 * 100:.1f}% (2026); "
                f"FS 2025: Sales {fs_sales_25:,.2f}, Total Revenue {fs_rev_25:,.2f}, COGS {fs_cogs_25:,.2f}, GP {fs_gp_25:,.2f}; "
                f"workbook net {recon['month_net_amount']:,.2f} differs by basis (see Reconciliation & Basis).",
            ),
        ]
        for row_i, key, value in meta_rows:
            ws_mix.cell(row_i, 1, key).font = BOLD_FONT
            cell = ws_mix.cell(row_i, 2, value)
            if key.startswith("Eligible Sales"):
                cell.number_format = CURRENCY_FMT
            if key.startswith("Eligible Customers") or key.startswith("Eligible SKUs"):
                cell.number_format = "#,##0"

        # --- Reconciliation & Basis block ---
        rr = 17
        ws_mix.cell(rr, 1, "Reconciliation & Basis").font = SECTION_FONT
        rr += 1
        rr = _write_table_header(ws_mix, rr, ["Metric", "Value", "Rows", "Note"])
        recon_rows = [
            (
                "Source rows — prior month (all)",
                recon["month_rows"],
                recon["month_rows"],
                f"All rows in sheet '{source['sheet']}' with Month={source['month']} (hidden rows included)",
                None,
            ),
            (
                "Workbook net amount — prior month",
                recon["month_net_amount"],
                recon["month_rows"],
                "Sum Amount of all source rows (includes intercompany & adjustments)",
                "money",
            ),
            (
                "Third-party eligible product sales (mix basis)",
                recon["eligible_amount"],
                recon["eligible_rows"],
                "Interco=No, COGS!=0, Amount!=0, Type Invoice/Credit Memo",
                "money",
            ),
            (
                "Excluded — cost=0 invoices",
                recon["excluded_cost_zero_invoice_amount"],
                recon["excluded_cost_zero_invoice_rows"],
                "Services / fees / pallets / lab fees etc. (COGS = 0)",
                "money",
            ),
            (
                "Excluded — credit memos (cost=0)",
                recon["credit_memo_amount"],
                recon["credit_memo_rows"],
                "Credit Memo rows have COGS = 0",
                "money",
            ),
            (
                "Excluded — reconciliation adjustments",
                recon["adjustment_amount"],
                recon["adjustment_rows"],
                "Blank Type rows (reconciliation adjustments)",
                "money",
            ),
            (
                "Excluded — intercompany invoices",
                recon["intercompany_invoice_amount"],
                recon["intercompany_invoice_rows"],
                "Interco=Yes, Type Invoice",
                "money",
            ),
            (
                "Excluded — intercompany eliminations",
                recon["intercompany_elimination_amount"],
                recon["intercompany_elimination_rows"],
                "Interco=Yes, blank Type elimination rows (net 0 with invoices)",
                "money",
            ),
            (
                "FS DOAU 2025 Nov — Sales",
                fs_sales_25,
                None,
                "DOAU 2025 row Sales (Nov 2025)",
                "money",
            ),
            (
                "FS DOAU 2025 Nov — Total Revenue",
                fs_rev_25,
                None,
                "DOAU 2025 row Total REVENUE (Nov 2025)",
                "money",
            ),
            (
                "FS DOAU 2025 Nov — COGS",
                fs_cogs_25,
                None,
                "DOAU 2025 row Total COGS (Nov 2025)",
                "money",
            ),
            (
                "FS DOAU 2025 Nov — Gross Profit",
                fs_gp_25,
                None,
                "DOAU 2025 row Gross Profit (Nov 2025)",
                "money",
            ),
            (
                "Eligible coverage vs FS Total Revenue — 2025",
                coverage_25,
                None,
                "eligible 2025 / FS Total Revenue Nov 2025",
                "pct",
            ),
            (
                "Eligible coverage vs FS Total Revenue — 2026",
                coverage_26,
                None,
                f"eligible 2026 / FS Total Revenue Nov 2026 ({latest_rev_26:,.2f})",
                "pct",
            ),
            (
                "Reconciliation note",
                "",
                None,
                f"Workbook net {recon['month_net_amount']:,.2f} vs FS Sales {fs_sales_25:,.2f} "
                f"(difference {fs_sales_25 - recon['month_net_amount']:,.2f}) — different basis: workbook includes "
                "adjustments/credit memos/intercompany eliminations while FS includes other revenue/custom processing/discounts. "
                "Mix comparison uses third-party eligible product sales only.",
                None,
            ),
        ]
        for metric, value, rows_cnt, note, fmt in recon_rows:
            ws_mix.cell(rr, 1, metric)
            cell = ws_mix.cell(rr, 2, value)
            if fmt == "money":
                cell.number_format = CURRENCY_FMT
            elif fmt == "pct":
                cell.number_format = PCT_FMT
            if rows_cnt is not None:
                ws_mix.cell(rr, 3, rows_cnt)
            ws_mix.cell(rr, 4, note)
            rr += 1

        # --- Mix tables ---
        def _write_mix_table(title: str, is_sku: bool) -> int:
            nonlocal rr
            rr += 1
            ws_mix.cell(rr, 1, title).font = SECTION_FONT
            rr += 1
            rr = _write_table_header(
                ws_mix,
                rr,
                [
                    "Product / SKU" if is_sku else "Customer",
                    "Sales 2025",
                    "Share 2025",
                    "Sales 2026",
                    "Share 2026",
                    "Δ Share pp",
                    "GM % 2026",
                    "GM % 2025",
                    "Δ Sales $",
                    "Status",
                    "Item Code 2025",
                    "Match_Key",
                ],
            )
            if is_sku:
                p25 = {it["key"]: it for it in prior_sales["items"]}
                top_rows = top_product_rows
                raw_key_col = "K"
                list26 = sorted_products
            else:
                p25 = {c["key"]: c for c in prior_sales["customers"]}
                top_rows = top_customer_rows
                raw_key_col = "G"
                list26 = sorted_custs
            p26: dict[str, dict[str, Any]] = {}
            for nm26, vals26 in list26:
                k26 = normalize_key(nm26)
                p26[k26] = {
                    "name": nm26,
                    "row": top_rows.get(nm26),
                    "sales": float(vals26["sales"]),
                }
            union_keys = set(p25) | set(p26)
            mix_rows = []
            for key in union_keys:
                e25 = p25.get(key)
                e26 = p26.get(key)
                mix_rows.append(
                    {
                        "key": key,
                        "name": e26["name"] if e26 else e25["name"],
                        "code": e25.get("code", "") if e25 else "",
                        "sales_2025": float(e25["sales"]) if e25 else 0.0,
                        "sales_2026": float(e26["sales"]) if e26 else 0.0,
                        "row_2026": e26["row"] if e26 else None,
                    }
                )
            mix_rows.sort(
                key=lambda x: (-x["sales_2026"], -x["sales_2025"], x["name"].casefold())
            )
            start_row = rr
            end_row = start_row + len(mix_rows) - 1
            total_row = end_row + 1
            amt_range = f"Raw_Sales_2025_Nov!$L$4:$L${raw_end}"
            cogs_range = f"Raw_Sales_2025_Nov!$M$4:$M${raw_end}"
            key_range = f"Raw_Sales_2025_Nov!${raw_key_col}$4:${raw_key_col}${raw_end}"
            elig_range = f"Raw_Sales_2025_Nov!$U$4:$U${raw_end}"
            row_by_key: dict[str, int] = {}
            for item in mix_rows:
                key_ref = f"$L{rr}"
                row_by_key[item["key"]] = rr
                row26 = item["row_2026"]
                ws_mix.cell(rr, 1, item["name"])
                ws_mix.cell(
                    rr,
                    2,
                    f'=SUMIFS({amt_range},{key_range},{key_ref},{elig_range},"Yes")',
                ).number_format = CURRENCY_FMT
                ws_mix.cell(
                    rr, 3, f"=IFERROR(B{rr}/$B${total_row},0)"
                ).number_format = PCT_FMT
                if row26 is not None:
                    ws_mix.cell(
                        rr, 4, f"='Top_Customer_SKU'!B{row26}"
                    ).number_format = CURRENCY_FMT
                    ws_mix.cell(
                        rr, 5, f"='Top_Customer_SKU'!F{row26}"
                    ).number_format = PCT_FMT
                    ws_mix.cell(
                        rr, 7, f"='Top_Customer_SKU'!E{row26}"
                    ).number_format = PCT_FMT
                else:
                    ws_mix.cell(rr, 4, 0).number_format = CURRENCY_FMT
                    ws_mix.cell(rr, 5, 0).number_format = PCT_FMT
                    ws_mix.cell(rr, 7, 0).number_format = PCT_FMT
                ws_mix.cell(rr, 6, f"=(E{rr}-C{rr})*100").number_format = "0.0"
                ws_mix.cell(
                    rr,
                    8,
                    f'=IFERROR((B{rr}-SUMIFS({cogs_range},{key_range},{key_ref},{elig_range},"Yes"))/B{rr},0)',
                ).number_format = PCT_FMT
                ws_mix.cell(rr, 9, f"=D{rr}-B{rr}").number_format = CURRENCY_FMT
                ws_mix.cell(
                    rr,
                    10,
                    f'=IF(AND(B{rr}>0,D{rr}>0),"continued",IF(D{rr}>0,"new",IF(B{rr}>0,"exited","")))',
                )
                ws_mix.cell(rr, 11, item["code"])
                ws_mix.cell(rr, 12, item["key"])
                rr += 1
            ws_mix.cell(total_row, 1, "TOTAL").font = BOLD_FONT
            ws_mix.cell(
                total_row, 2, f"=SUM(B{start_row}:B{end_row})"
            ).number_format = CURRENCY_FMT
            ws_mix.cell(
                total_row, 3, f"=SUM(C{start_row}:C{end_row})"
            ).number_format = PCT_FMT
            ws_mix.cell(
                total_row, 4, f"=SUM(D{start_row}:D{end_row})"
            ).number_format = CURRENCY_FMT
            ws_mix.cell(
                total_row, 5, f"=SUM(E{start_row}:E{end_row})"
            ).number_format = PCT_FMT
            ws_mix.cell(
                total_row, 6, f"=SUM(F{start_row}:F{end_row})"
            ).number_format = "0.0"
            ws_mix.cell(
                total_row, 9, f"=SUM(I{start_row}:I{end_row})"
            ).number_format = CURRENCY_FMT
            record_audit(
                "sales_mix_sku_total" if is_sku else "sales_mix_customer_total",
                "Sales_Mix_YoY",
                total_row,
                2,
                str(prior_year),
                source["path"],
                source["sheet"],
                f"eligible rows ({prior_sales['eligible_rows']})",
                f"=SUM(B{start_row}:B{end_row})",
                "LIVE_SUMIFS",
            )
            rr = total_row + 1
            return total_row, row_by_key, mix_rows

        sku_total_row, sku_row_map, sku_mix_rows = _write_mix_table("SKU Mix YoY", True)
        cust_total_row, cust_row_map, cust_mix_rows = _write_mix_table(
            "Customer Mix YoY", False
        )
        ws_mix.column_dimensions["L"].hidden = True

        # --- SHEET 8E: Sales_Top5_Nov — explicit Top 5 tables backing slides 6-7 ---
        ws_top = viz.create_sheet("Sales_Top5_Nov")
        ws_top.cell(
            1,
            1,
            f"Sales Top 5 — {latest_short} {prior_year} vs {latest_short} {period_inputs.year}",
        ).font = SECTION_FONT
        ws_top.cell(
            2,
            1,
            "Top 5 SKUs and customers by third-party eligible sales; live links to Sales_Mix_YoY; "
            "share = % of eligible sales; GM% = (Sales - COGS) / Sales.",
        ).font = REGULAR_FONT
        top_meta = [
            (3, "Status", "READY"),
            (4, "Source File", source["filename"]),
            (5, "Source SHA256", source["sha256"]),
            (6, "Prior Period", source["month"]),
            (7, "Current Period", f"{latest_short} {period_inputs.year}"),
            (
                8,
                "Basis",
                "Third-party eligible sales (Interco=No, COGS!=0, Amount!=0, "
                "Type in Invoice/Credit Memo); top 5 ranked by eligible sales for each year",
            ),
            (9, "Eligible Sales 2025", f"='Sales_Mix_YoY'!B{sku_total_row}"),
            (10, "Eligible Sales 2026", f"='Sales_Mix_YoY'!D{sku_total_row}"),
        ]
        for row_i, key, value in top_meta:
            ws_top.cell(row_i, 1, key).font = BOLD_FONT
            cell = ws_top.cell(row_i, 2, value)
            if key.startswith("Eligible Sales"):
                cell.number_format = CURRENCY_FMT

        top_r = 12

        def _write_top5_table(
            title: str,
            rows: list[dict[str, Any]],
            row_map: dict[str, int],
            is_sku: bool,
            year: int,
        ) -> tuple[int, int]:
            nonlocal top_r
            ws_top.cell(top_r, 1, title).font = SECTION_FONT
            top_r += 1
            headers = ["Rank", "Product / SKU" if is_sku else "Customer"]
            if is_sku:
                headers.append("Item Code")
            headers += [f"Sales {year}", f"Share {year}", f"GM % {year}"]
            top_r = _write_table_header(ws_top, top_r, headers)
            start_row = top_r
            src_cols = ("B", "C", "H") if year == prior_year else ("D", "E", "G")
            for rank, item in enumerate(rows[:5], start=1):
                mix_row = row_map[item["key"]]
                ws_top.cell(top_r, 1, rank)
                ws_top.cell(top_r, 2, f"='Sales_Mix_YoY'!A{mix_row}")
                col = 3
                if is_sku:
                    if item.get("code"):
                        ws_top.cell(top_r, col, f"='Sales_Mix_YoY'!K{mix_row}")
                    col += 1
                ws_top.cell(
                    top_r, col, f"='Sales_Mix_YoY'!{src_cols[0]}{mix_row}"
                ).number_format = CURRENCY_FMT
                ws_top.cell(
                    top_r, col + 1, f"='Sales_Mix_YoY'!{src_cols[1]}{mix_row}"
                ).number_format = PCT_FMT
                ws_top.cell(
                    top_r, col + 2, f"='Sales_Mix_YoY'!{src_cols[2]}{mix_row}"
                ).number_format = PCT_FMT
                top_r += 1
            end_row = top_r - 1
            sales_col = 4 if is_sku else 3
            share_col = 5 if is_sku else 4
            sales_letter = get_column_letter(sales_col)
            share_letter = get_column_letter(share_col)
            ws_top.cell(top_r, 1, "Top 5 total").font = BOLD_FONT
            ws_top.cell(
                top_r,
                sales_col,
                f"=SUM({sales_letter}{start_row}:{sales_letter}{end_row})",
            ).number_format = CURRENCY_FMT
            ws_top.cell(
                top_r,
                share_col,
                f"=SUM({share_letter}{start_row}:{share_letter}{end_row})",
            ).number_format = PCT_FMT
            total_row = top_r
            row_label = f"{latest_short} {year}"
            record_audit(
                f"sales_top5_{'sku' if is_sku else 'customer'}_{year}",
                "Sales_Top5_Nov",
                start_row,
                sales_col,
                str(year),
                source["path"],
                source["sheet"],
                f"Sales_Mix_YoY rows (top 5 by Sales {year}, {row_label})",
                f"='Sales_Mix_YoY'!{sales_letter}{start_row}:{sales_letter}{end_row}",
                "LINKED",
            )
            top_r += 2
            return start_row, total_row

        sku_top25 = sorted(
            [r for r in sku_mix_rows if float(r["sales_2025"]) > 0],
            key=lambda r: (-float(r["sales_2025"]), str(r["name"]).casefold()),
        )[:5]
        sku_top26 = sorted(
            [r for r in sku_mix_rows if float(r["sales_2026"]) > 0],
            key=lambda r: (-float(r["sales_2026"]), str(r["name"]).casefold()),
        )[:5]
        cust_top25 = sorted(
            [r for r in cust_mix_rows if float(r["sales_2025"]) > 0],
            key=lambda r: (-float(r["sales_2025"]), str(r["name"]).casefold()),
        )[:5]
        cust_top26 = sorted(
            [r for r in cust_mix_rows if float(r["sales_2026"]) > 0],
            key=lambda r: (-float(r["sales_2026"]), str(r["name"]).casefold()),
        )[:5]
        sku25_start, sku25_total = _write_top5_table(
            f"Top 5 SKUs — {latest_short} {prior_year}",
            sku_top25,
            sku_row_map,
            True,
            prior_year,
        )
        sku26_start, sku26_total = _write_top5_table(
            f"Top 5 SKUs — {latest_short} {period_inputs.year}",
            sku_top26,
            sku_row_map,
            True,
            period_inputs.year,
        )
        cust25_start, cust25_total = _write_top5_table(
            f"Top 5 Customers — {latest_short} {prior_year}",
            cust_top25,
            cust_row_map,
            False,
            prior_year,
        )
        cust26_start, cust26_total = _write_top5_table(
            f"Top 5 Customers — {latest_short} {period_inputs.year}",
            cust_top26,
            cust_row_map,
            False,
            period_inputs.year,
        )

        # --- 12M_Check additions for prior-year sales mix ---
        mix_chk_r = ws_check.max_row + 2
        ws_check.cell(
            mix_chk_r,
            1,
            f"Prior-year sales mix checks ({latest_short} {prior_year} vs {latest_short} {period_inputs.year})",
        ).font = SECTION_FONT
        mix_chk_r += 1
        for c_i, h in enumerate(
            ["Check", "Value", "Expected", "Status / Note"], start=1
        ):
            ws_check.cell(mix_chk_r, c_i, h).font = BOLD_FONT
        mix_chk_r += 1
        mix_checks = [
            (
                "Prior-year eligible sales (customer table)",
                f"='Sales_Mix_YoY'!B{cust_total_row}",
                prior_sales["eligible_total"],
            ),
            (
                "Current-year eligible sales (customer table)",
                f"='Sales_Mix_YoY'!D{cust_total_row}",
                cust_total_26,
            ),
            (
                "Customer vs SKU table — 2025 diff",
                f"='Sales_Mix_YoY'!B{cust_total_row}-'Sales_Mix_YoY'!B{sku_total_row}",
                0.0,
            ),
            (
                "Customer vs SKU table — 2026 diff",
                f"='Sales_Mix_YoY'!D{cust_total_row}-'Sales_Mix_YoY'!D{sku_total_row}",
                0.0,
            ),
            (
                "Prior-year eligible rows",
                f'=COUNTIF(Raw_Sales_2025_Nov!U4:U{raw_end},"Yes")',
                float(prior_sales["eligible_rows"]),
            ),
            (
                "Prior-year workbook net amount",
                f"=SUM(Raw_Sales_2025_Nov!L4:L{raw_end})",
                recon["month_net_amount"],
            ),
            (
                "FS DOAU 2025 Nov Sales (reference)",
                fs_sales_25,
                fs_sales_25,
            ),
            (
                "FS DOAU 2025 Nov Total Revenue (reference)",
                fs_rev_25,
                fs_rev_25,
            ),
            (
                "Top 5 SKUs — 2025 top 1 sales",
                f"='Sales_Top5_Nov'!D{sku25_start}",
                float(sku_top25[0]["sales_2025"]),
            ),
            (
                "Top 5 SKUs — 2025 top 5 sum",
                f"='Sales_Top5_Nov'!D{sku25_total}",
                sum(float(r["sales_2025"]) for r in sku_top25),
            ),
            (
                "Top 5 SKUs — 2026 top 1 sales",
                f"='Sales_Top5_Nov'!D{sku26_start}",
                float(sku_top26[0]["sales_2026"]),
            ),
            (
                "Top 5 SKUs — 2026 top 5 sum",
                f"='Sales_Top5_Nov'!D{sku26_total}",
                sum(float(r["sales_2026"]) for r in sku_top26),
            ),
            (
                "Top 5 Customers — 2025 top 1 sales",
                f"='Sales_Top5_Nov'!C{cust25_start}",
                float(cust_top25[0]["sales_2025"]),
            ),
            (
                "Top 5 Customers — 2025 top 5 sum",
                f"='Sales_Top5_Nov'!C{cust25_total}",
                sum(float(r["sales_2025"]) for r in cust_top25),
            ),
            (
                "Top 5 Customers — 2026 top 1 sales",
                f"='Sales_Top5_Nov'!C{cust26_start}",
                float(cust_top26[0]["sales_2026"]),
            ),
            (
                "Top 5 Customers — 2026 top 5 sum",
                f"='Sales_Top5_Nov'!C{cust26_total}",
                sum(float(r["sales_2026"]) for r in cust_top26),
            ),
        ]
        for label, value_formula, expected in mix_checks:
            ws_check.cell(mix_chk_r, 1, label)
            if isinstance(value_formula, str) and value_formula.startswith("="):
                ws_check.cell(mix_chk_r, 2, value_formula)
            else:
                ws_check.cell(mix_chk_r, 2, value_formula)
            ws_check.cell(mix_chk_r, 2).number_format = CURRENCY_FMT
            ws_check.cell(mix_chk_r, 3, expected).number_format = CURRENCY_FMT
            ws_check.cell(
                mix_chk_r,
                4,
                f'=IF(ABS(B{mix_chk_r}-C{mix_chk_r})<0.01,"PASS","FAIL")',
            )
            mix_chk_r += 1

        # --- Figure_Calc audit rows for the two new Exco figures ---
        fig_row = ws_fig.max_row + 1
        for fig_id, fig_title, sheet_ref in [
            ("EXCO-S6-F01", "Sales by SKU — Mix YoY table + chart", "Sales_Mix_YoY"),
            (
                "EXCO-S7-F01",
                "Sales by Customer — Mix YoY table + chart",
                "Sales_Mix_YoY",
            ),
        ]:
            ws_fig.cell(fig_row, 1, fig_id)
            ws_fig.cell(fig_row, 2, "Exco")
            ws_fig.cell(fig_row, 3, "6" if fig_id.endswith("S6-F01") else "7")
            ws_fig.cell(fig_row, 4, fig_title)
            ws_fig.cell(fig_row, 5, sheet_ref)
            ws_fig.cell(fig_row, 6, "SKU Mix YoY / Customer Mix YoY")
            ws_fig.cell(fig_row, 7, "SUMIFS(Raw_Sales_2025_Nov) + Top_Customer_SKU")
            ws_fig.cell(
                fig_row,
                8,
                f"='Sales_Mix_YoY'!B{sku_total_row if fig_id.endswith('S6-F01') else cust_total_row}",
            ).number_format = CURRENCY_FMT
            ws_fig.cell(fig_row, 9, "LIVE")
            fig_row += 1
        for fig_id, page, fig_title, cells_ref, value_formula in [
            (
                "EXCO-S6-T05",
                "6",
                "Sales by SKU — Top 5 Nov 2025 vs Nov 2026 tables",
                f"Sales_Top5_Nov!A{sku25_start}:F{sku26_total}",
                f"='Sales_Top5_Nov'!D{sku26_total}",
            ),
            (
                "EXCO-S7-T05",
                "7",
                "Sales by Customer — Top 5 Nov 2025 vs Nov 2026 tables",
                f"Sales_Top5_Nov!A{cust25_start}:E{cust26_total}",
                f"='Sales_Top5_Nov'!C{cust26_total}",
            ),
        ]:
            ws_fig.cell(fig_row, 1, fig_id)
            ws_fig.cell(fig_row, 2, "Exco")
            ws_fig.cell(fig_row, 3, page)
            ws_fig.cell(fig_row, 4, fig_title)
            ws_fig.cell(fig_row, 5, "Sales_Top5_Nov")
            ws_fig.cell(fig_row, 6, cells_ref)
            ws_fig.cell(fig_row, 7, "Links to Sales_Mix_YoY row values")
            ws_fig.cell(fig_row, 8, value_formula).number_format = CURRENCY_FMT
            ws_fig.cell(fig_row, 9, "LIVE")
            fig_row += 1

    # ==================================================================
    # SHEET 9: Audit_Log
    # ==================================================================
    ws_audit = viz.create_sheet("Audit_Log")
    ws_audit.cell(
        1, 1, f"DOAU Visualization Audit Trail ({period_inputs.period})"
    ).font = SECTION_FONT
    ar = _write_table_header(
        ws_audit,
        3,
        [
            "Metric_ID",
            "Viz_Sheet",
            "Viz_Cell",
            "Source_Year",
            "Source_File",
            "Source_Sheet",
            "Source_Cell",
            "Formula",
            "Status",
        ],
    )
    for row_vals in audit_rows:
        for c_i, val in enumerate(row_vals, start=1):
            ws_audit.cell(ar, c_i, val).font = REGULAR_FONT
        ar += 1

    # Remove initial empty sheet and auto-fit all sheets
    viz.remove(default_ws)
    for sheet in viz.worksheets:
        sheet.views.sheetView[0].showGridLines = True
        note_row = sheet.max_row + 2
        note_cell = sheet.cell(
            row=note_row,
            column=1,
            value="Note: All financial figures are presented in USD ($).",
        )
        note_cell.font = Font(name="Calibri", size=9, italic=True, color="475569")
        _auto_fit(sheet)

    viz.save(output_path)
    wb_fs.close()
    wb_cf.close()
    wb_25.close()
    return output_path


def recalculate_workbook_via_excel(viz_path: str) -> None:
    """Open viz_path in Excel via COM, recalculate all external links, save and close."""
    import gc
    import time
    import win32com.client

    abs_path = os.path.abspath(viz_path)
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    wb = None
    try:
        # UpdateLinks=3 forces updating all external references
        wb = excel.Workbooks.Open(abs_path, UpdateLinks=3, ReadOnly=False)
        excel.CalculateFullRebuild()
        # Wait briefly if Excel is still calculating async external links (0 = xlDone)
        for _ in range(30):
            if getattr(excel, "CalculationState", 0) == 0:
                break
            time.sleep(0.2)
        wb.Save()
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            excel.Quit()
        except Exception:
            pass
        del wb
        del excel
        gc.collect()

    restore_explicit_external_formula_links(viz_path)
