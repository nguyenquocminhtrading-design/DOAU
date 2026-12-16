"""
Monthly Input Normalizer, Validator & Master Template Generator for DOAU.

Usage:
  # 1. Normalize & validate a raw monthly workbook into inputs/<YYYY>/<YYYY-MM>_FS.xlsm:
  python -m src.report.prepare_monthly_input --raw "inputs/workbooks/Copy of FS DOAU Nov 26 Adjusted.xlsm" --period 2026-11

  # 2. Dry-run (validate & preview sheet mapping without writing files):
  python -m src.report.prepare_monthly_input --raw "inputs/workbooks/Copy of FS DOAU Nov 26 Adjusted.xlsm" --period 2026-11 --dry-run

  # 3. Generate clean Master Input Template:
  python -m src.report.prepare_monthly_input --create-template
"""

import argparse
import re
import shutil
import sys
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Font, PatternFill

from src.report.diagnostics import DiagnosticReport, MissingDataError, setup_logger
from src.report.paths import INPUTS_DIR, RAW_DROP_DIR, TEMPLATES_DIR, get_period_dirs

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

# Standard sheet name aliases -> canonical pipeline sheet name
SHEET_ALIASES: Dict[str, str] = {
    "AR Aging": "AR",
    "AP Aging": "AP",
}

REQUIRED_FS_SHEETS = [
    "DOAU 2026",
    "DOAU 2025",
    "CF",
    "INV",
    "Sales by cust",
    "GP",
    "AR",
    "AP",
]

# Key columns (1-indexed) to check for non-empty headers/data
KEY_COLUMNS_CHECK: Dict[str, List[Tuple[int, str]]] = {
    "Sales by cust": [(1, "A (Customer)"), (11, "K (Sales)"), (13, "M (Cost)")],
    "GP": [(5, "E (Item)"), (6, "F (Account)"), (8, "H (Debit)"), (9, "I (Credit)")],
    "INV": [(5, "E (SKU)"), (9, "I (Asset Value)")],
}


def validate_period(period: str) -> Tuple[str, str]:
    """Validate YYYY-MM format and return (year, month)."""
    m = re.match(r"^(\d{4})-(0[1-9]|1[0-2])$", period.strip())
    if not m:
        raise ValueError(f"Invalid period '{period}'. Expected YYYY-MM (e.g. 2026-11).")
    return m.group(1), m.group(2)


def scan_formula_errors(wb: openpyxl.Workbook, sheets_to_check: List[str]) -> List[Tuple[str, str, str]]:
    """Scan specified sheets for Excel formula error strings, returning (sheet, cell_coord, err)."""
    errors: List[Tuple[str, str, str]] = []
    for name in sheets_to_check:
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.strip() in EXCEL_ERRORS:
                    errors.append((name, cell.coordinate, val.strip()))
                    if len(errors) >= 20:
                        return errors
    return errors


def _auto_find_raw_fs(period: str) -> Path:
    """Locate raw FS workbook inside 01_raw_drop/<YYYY-MM>/ when --raw is omitted."""
    drop_dir = RAW_DROP_DIR / period
    if not drop_dir.is_dir():
        raise MissingDataError(
            what=f"Raw drop folder not found for {period}",
            where=str(drop_dir),
            why="Monthly raw files should be placed in 01_raw_drop/<YYYY-MM>/ before running prep.",
            fix_hint=f"Create {drop_dir}, drop your raw FS .xlsm/.xlsx file there, or pass --raw <path>.",
        )
    candidates = sorted(
        p
        for ext in ("*.xlsm", "*.xlsx")
        for p in drop_dir.glob(ext)
        if not p.name.startswith("~$") and "_CF" not in p.stem.upper()
    )
    if not candidates:
        raise MissingDataError(
            what=f"No raw FS Excel file found in {drop_dir}",
            where=str(drop_dir),
            why="Expected at least one .xlsm or .xlsx FS file in 01_raw_drop/<YYYY-MM>/.",
            fix_hint=f"Copy your monthly FS workbook into {drop_dir} and re-run.",
        )
    return candidates[0]


def _copy_sheet_from_workbook(src_ws, dst_wb: openpyxl.Workbook, title: str) -> None:
    """Copy cell values and number formats from src_ws into a new sheet in dst_wb."""
    from copy import copy

    dst_ws = dst_wb.create_sheet(title=title, index=0)
    for r_idx, row in enumerate(src_ws.iter_rows(), start=1):
        for c_idx, src_cell in enumerate(row, start=1):
            dst_cell = dst_ws.cell(row=r_idx, column=c_idx, value=src_cell.value)
            if src_cell.has_style:
                dst_cell.font = copy(src_cell.font)
                dst_cell.fill = copy(src_cell.fill)
                dst_cell.number_format = src_cell.number_format
                dst_cell.alignment = copy(src_cell.alignment)
    for col_letter, dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col_letter].width = dim.width


def normalize_and_validate(
    raw_path: Path,
    period: str,
    cf_path: Path | None = None,
    merge_from: str | None = None,
    dry_run: bool = False,
    debug: bool = False,
) -> None:
    """Normalize sheet names, optionally inherit 007-DOAU data, validate, and write to 02_inputs/<YYYY>/."""
    year, month = validate_period(period)
    pdirs = get_period_dirs(period, create=not dry_run)
    log_path = pdirs.logs / f"{period}_prep.log"
    logger = setup_logger(f"doau.prep.{period}", log_path=log_path, debug=debug)
    diag = DiagnosticReport(period=period, step="prepare_monthly_input")

    if not raw_path.exists():
        raise MissingDataError(
            what=f"Raw FS file not found: {raw_path.name}",
            where=str(raw_path),
            why="Cannot normalize a workbook that does not exist.",
            fix_hint=f"Drop the raw FS file into {pdirs.raw_drop} or verify the --raw path.",
        )

    logger.info("=" * 70)
    logger.info("DOAU MONTHLY INPUT NORMALIZER | Period: %s", period)
    logger.info("=" * 70)
    logger.info("Source FS : %s", raw_path)

    keep_vba = False
    wb = openpyxl.load_workbook(raw_path, keep_vba=keep_vba, data_only=False)
    diag.ok("File", str(raw_path), f"Loaded raw FS workbook ({len(wb.sheetnames)} sheets)")

    # 1. Apply sheet aliases
    renamed: List[str] = []
    for old_name, new_name in SHEET_ALIASES.items():
        if old_name in wb.sheetnames and new_name not in wb.sheetnames:
            wb[old_name].title = new_name
            renamed.append(f"'{old_name}' -> '{new_name}'")
            diag.ok("Sheet", new_name, f"Auto-renamed alias '{old_name}' -> '{new_name}'")

    if renamed:
        logger.info("[Sheet Mapping] Renamed: %s", ", ".join(renamed))

    # 1b. Inherit 007-DOAU data from prior finalized month if missing and --merge-from is given
    if "007-DOAU data" not in wb.sheetnames and merge_from:
        m_year, _ = validate_period(merge_from)
        prior_fs = INPUTS_DIR / m_year / f"{merge_from}_FS.xlsm"
        if not prior_fs.exists():
            diag.missing(
                "File",
                str(prior_fs),
                f"Cannot inherit '007-DOAU data' because prior FS {merge_from} was not found.",
                fix_hint=f"Ensure {prior_fs} exists or pass a valid --merge-from YYYY-MM.",
            )
        else:
            logger.info("[Merge] Inheriting '007-DOAU data' from %s...", prior_fs)
            wb_prior = openpyxl.load_workbook(prior_fs, keep_vba=False, data_only=False)
            if "007-DOAU data" in wb_prior.sheetnames:
                _copy_sheet_from_workbook(wb_prior["007-DOAU data"], wb, "007-DOAU data")
                diag.ok(
                    "Sheet",
                    "007-DOAU data",
                    f"Inherited '007-DOAU data' (historical months) from {prior_fs.name}",
                )
                # Check if target month column (6 + int(month)) has values
                ws_data = wb["007-DOAU data"]
                target_col = 6 + int(month)
                has_month_vals = any(
                    ws_data.cell(r, target_col).value is not None
                    for r in range(5, min(ws_data.max_row + 1, 25))
                )
                if not has_month_vals:
                    diag.warn(
                        "Column",
                        f"007-DOAU data!Col {target_col} ({period})",
                        f"Inherited '007-DOAU data' has empty values for month {period} (Col {target_col}).",
                        fix_hint=(
                            f"Open 02_inputs/{year}/{period}_FS.xlsm -> sheet '007-DOAU data' Col {target_col} "
                            "and paste/verify monthly P&L figures from 'PL' before running run.py."
                        ),
                    )
            else:
                diag.missing(
                    "Sheet",
                    f"{prior_fs.name} -> 007-DOAU data",
                    "Prior FS workbook also lacks '007-DOAU data'.",
                    fix_hint="Provide a workbook containing '007-DOAU data'.",
                )

    # 2. Check required sheets
    missing_sheets = [s for s in REQUIRED_FS_SHEETS if s not in wb.sheetnames]
    ytd_pattern = re.compile(rf"^{int(month)}M\s*YTD|PL\s*YTD", re.IGNORECASE)
    has_ytd = any(ytd_pattern.search(s) for s in wb.sheetnames)

    for s in REQUIRED_FS_SHEETS:
        if s in wb.sheetnames:
            diag.ok("Sheet", s, "Required sheet present")
        else:
            hint = (
                f"Re-run with --merge-from <prev_period> (e.g. --merge-from 2026-10) to inherit '{s}'."
                if s == "007-DOAU data"
                else f"Add missing sheet '{s}' to {raw_path.name}."
            )
            diag.missing("Sheet", s, f"Required FS sheet '{s}' is missing.", fix_hint=hint)

    if not has_ytd:
        diag.missing(
            "Sheet",
            f"{int(month)}M YTD / PL YTD ...",
            "No YTD P&L sheet detected.",
            fix_hint=f"Rename or add YTD sheet matching '{int(month)}M YTD' or 'PL YTD ...'.",
        )
    else:
        ytd_name = next(s for s in wb.sheetnames if ytd_pattern.search(s))
        diag.ok("Sheet", ytd_name, "YTD P&L sheet detected")

    # 3. Check key columns
    for sheet_name, cols in KEY_COLUMNS_CHECK.items():
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            empty_cols = []
            for col_idx, label in cols:
                has_val = any(
                    ws.cell(row=r, column=col_idx).value is not None
                    for r in range(1, min(ws.max_row + 1, 25))
                )
                if not has_val:
                    empty_cols.append(label)
            if empty_cols:
                diag.missing(
                    "Column",
                    sheet_name,
                    f"Empty key columns in top 25 rows: {', '.join(empty_cols)}",
                    fix_hint=f"Check column positions in sheet '{sheet_name}' against INPUT_STANDARDS.md.",
                )
            else:
                diag.ok("Column", sheet_name, "All key columns populated")

    # 4. Scan for Excel errors
    formula_errors = scan_formula_errors(wb, REQUIRED_FS_SHEETS)
    if formula_errors:
        for s_name, coord, err_val in formula_errors:
            diag.error(
                "Formula",
                f"{s_name}!{coord}",
                f"Excel formula error '{err_val}' detected.",
                fix_hint=f"Open {raw_path.name}, go to '{s_name}' cell {coord}, and fix {err_val}.",
            )
    else:
        diag.ok("Formula", "REQUIRED_FS_SHEETS", "Zero Excel formula errors detected")

    # 5. Check CF status (save as .xlsx to avoid Excel externalLinks/VBA repair warnings)
    out_dir = pdirs.inputs_year
    out_fs = out_dir / f"{period}_FS.xlsx"
    expected_cf = out_dir / f"{period}_CF.xlsm"

    if cf_path:
        if not cf_path.exists():
            diag.missing(
                "File",
                str(cf_path),
                "Provided --cf file does not exist.",
                fix_hint="Verify the --cf path or drop YYYY-MM_CF.xlsm into 02_inputs/<YYYY>/.",
            )
        else:
            diag.ok("File", str(cf_path), "CF workbook provided")
    elif not expected_cf.exists():
        if "CF" in wb.sheetnames:
            diag.ok("Sheet", "CF", "Embedded 'CF' sheet detected inside FS workbook (no separate _CF.xlsm needed)")
        else:
            diag.warn(
                "File",
                str(expected_cf),
                f"Cash Flow workbook ({period}_CF.xlsm) is not present yet.",
                fix_hint=(
                    f"Place {period}_CF.xlsm in {out_dir}, OR run `python run.py --period {period} --allow-missing-cf` "
                    "to generate the report with Cash Flow marked as Pending."
                ),
            )
    else:
        diag.ok("File", str(expected_cf), "CF workbook already present in 02_inputs")

    # Always write pre-flight diagnostic report
    preflight_path = diag.write_markdown(pdirs.preflight_md)
    diag.print_summary(logger)
    logger.info("Pre-flight Check Report : %s", preflight_path)
    logger.info("Prep Log File           : %s", log_path)

    if dry_run:
        logger.info("[Dry Run] Would write standardized FS to: %s", out_fs)
        if cf_path:
            logger.info("[Dry Run] Would copy CF to: %s", out_dir / f"{period}_CF{cf_path.suffix.lower()}")
        return

    out_dir.mkdir(parents=True, exist_ok=True)
    wb.save(out_fs)
    logger.info("Saved standardized FS   : %s", out_fs)

    if cf_path and cf_path.exists():
        out_cf = out_dir / f"{period}_CF{cf_path.suffix.lower()}"
        shutil.copy2(cf_path, out_cf)
        logger.info("Copied standardized CF  : %s", out_cf)


def create_master_template(output_path: Path | None = None) -> Path:
    """Create a clean Master Input Template workbook with all required sheets and headers."""
    if output_path is None:
        output_path = TEMPLATES_DIR / "DOAU_Master_Input_Template.xlsx"
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    sheets_spec = {
        "README_INSTRUCTIONS": [
            ["DOAU MASTER MONTHLY INPUT TEMPLATE"],
            ["1. Fill or paste monthly data into each sheet below without inserting blank rows inside tables."],
            ["2. Keep key column positions intact (especially Sales by cust: A, K, M; GP: E, F, H, I; INV: E, I)."],
            ["3. Ensure zero Excel formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!)."],
            ["4. Save and run: python -m src.report.prepare_monthly_input --raw <this_file> --period YYYY-MM"],
        ],
        "007-DOAU data": [["Line Item / P&L Category", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]],
        "PL YTD": [["Account / Description", "YTD Actual", "Prior Year YTD", "Variance"]],
        "PL": [["Account / Description", "Current Month", "Prior Month", "MoM Variance"]],
        "BS": [["Balance Sheet Item", "Current Period", "Prior Period"]],
        "INV": [["A", "B", "C", "D", "E: SKU (Format: CODE (Name))", "F", "G", "H", "I: Asset Value"]],
        "Sales by cust": [["A: Customer", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K: Sales", "L", "M: Cost"]],
        "GP": [["A", "B", "C", "D", "E: Item", "F: Account (Sales / Cost of Goods Sold)", "G", "H: Debit", "I: Credit"]],
        "AR": [["Customer", "Current", "1-30", "31-60", "61-90", ">90", "Total"]],
        "AP": [["Vendor", "Current", "1-30", "31-60", "61-90", ">90", "Total"]],
        "CF": [["Cash Flow Line Item", "Amount"]],
    }

    for sheet_name, rows in sheets_spec.items():
        ws = wb.create_sheet(title=sheet_name)
        for r_idx, row_vals in enumerate(rows, start=1):
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if r_idx == 1:
                    cell.font = openpyxl.styles.Font(bold=True)

    wb.save(output_path)
    print(f"✔ Created Master Input Template: {output_path}")
    return output_path


def _previous_period(year: str, month: str) -> str:
    y, m = int(year), int(month)
    if m == 1:
        return f"{y - 1}-12"
    return f"{y}-{m - 1:02d}"


def _clear_and_highlight_cell(cell, fill: PatternFill) -> bool:
    """Clear cell value if it is NOT a formula, and apply soft-yellow paste highlight."""
    val = cell.value
    if isinstance(val, str) and val.startswith("="):
        return False
    cell.value = None
    cell.fill = fill
    return True


def init_month_template(target_period: str, from_period: str | None = None) -> None:
    """Clone previous month's finalized FS & CF workbooks into ready-to-paste templates."""
    t_year, t_month = validate_period(target_period)
    prev_period = from_period or _previous_period(t_year, t_month)
    p_year, _ = validate_period(prev_period)

    src_fs = INPUTS_DIR / p_year / f"{prev_period}_FS.xlsm"
    if not src_fs.exists():
        raise FileNotFoundError(f"Prior finalized FS workbook not found: {src_fs}")

    print("=" * 70)
    print(f"INITIALIZING MASTER TEMPLATE | {prev_period} -> {target_period}")
    print("=" * 70)
    print(f"Base FS : {src_fs}")

    paste_fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
    wb = openpyxl.load_workbook(src_fs, keep_vba=True, data_only=False)

    # 1. Highlight new month column in 007-DOAU data (keep Jan..M-1 100% intact)
    if "007-DOAU data" in wb.sheetnames:
        ws_data = wb["007-DOAU data"]
        target_col = 6 + int(t_month)  # Col G (7) = Jan ... Col Q (17) = Nov
        cleared = 0
        for r in range(4, ws_data.max_row + 1):
            if _clear_and_highlight_cell(ws_data.cell(r, target_col), paste_fill):
                cleared += 1
        print(f"  ✔ '007-DOAU data': preserved Jan..M-1, highlighted Col {target_col} ({cleared} input cells)")

    # 2. PL & BS: keep labels, Level, Name Cleaned, and formulas; clear raw input cols
    for sheet_name, cols in [("PL", [8, 9, 10, 11]), ("BS", [7, 8, 9])]:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            cleared = 0
            for r in range(3, ws.max_row + 1):
                for c in cols:
                    if _clear_and_highlight_cell(ws.cell(r, c), paste_fill):
                        cleared += 1
            print(f"  ✔ '{sheet_name}': preserved hierarchy & formulas, cleared {cleared} raw input cells")

    # 3. Transactional / Aging sheets: keep Row 1 header + metadata cols, clear non-formula rows
    transactional_specs = [
        ("Sales by cust", 2, set()),
        ("GP", 2, set()),
        ("INV", 2, set()),
        ("AR", 2, {14}),  # Col 14 = Nature
        ("AP", 2, {13}),  # Col 13 = Kind
    ]
    for sheet_name, start_row, keep_cols in transactional_specs:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            cleared = 0
            for r in range(start_row, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    if c in keep_cols:
                        continue
                    if _clear_and_highlight_cell(ws.cell(r, c), paste_fill):
                        cleared += 1
            print(f"  ✔ '{sheet_name}': preserved headers/metadata, cleared {cleared} data cells")

    # 4. Add TEMPLATE_GUIDE sheet at index 0
    if "TEMPLATE_GUIDE" in wb.sheetnames:
        del wb["TEMPLATE_GUIDE"]
    ws_guide = wb.create_sheet(title="TEMPLATE_GUIDE", index=0)
    guide_rows = [
        [f"DOAU MASTER MONTHLY TEMPLATE — TARGET PERIOD: {target_period} (Based on {prev_period})"],
        ["HOW TO USE THIS TEMPLATE (COPY-PASTE WORKFLOW):"],
        ["1. Yellow cells (#FFF9C4) are raw paste zones for the new month. NEVER overwrite formula cells (=...)."],
        ["2. Historical months (Jan..M-1 in '007-DOAU data') & 2025 baseline are preserved automatically."],
        ["3. Paste new month exports into: 'PL', 'BS', 'Sales by cust', 'GP', 'INV', 'AR', 'AP', and '007-DOAU data' (if needed)."],
        ["4. Update YTD sheet ('PL YTD ...') with latest cumulative YTD figures."],
        [f"5. Save and run: python -m src.report.prepare_monthly_input --raw <this_file> --period {target_period}"],
        [f"6. Run report pipeline: python run.py --period {target_period}"],
    ]
    for r_idx, row_vals in enumerate(guide_rows, start=1):
        cell = ws_guide.cell(r_idx, 1, row_vals[0])
        if r_idx <= 2:
            cell.font = Font(bold=True, size=12 if r_idx == 1 else 10)

    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    out_fs = TEMPLATES_DIR / f"DOAU_Master_Template_{target_period}_FS.xlsm"
    wb.save(out_fs)
    print(f"\n✔ Saved FS Master Template: {out_fs}")

    # 5. Clone CF template if prior CF exists
    src_cf = INPUTS_DIR / p_year / f"{prev_period}_CF.xlsm"
    if src_cf.exists():
        out_cf = TEMPLATES_DIR / f"DOAU_Master_Template_{target_period}_CF.xlsm"
        shutil.copy2(src_cf, out_cf)
        print(f"✔ Saved CF Master Template: {out_cf}")


def main():
    parser = argparse.ArgumentParser(description="DOAU Monthly Input Normalizer & Master Template Generator")
    parser.add_argument("--raw", type=str, default=None, help="Path to raw monthly FS workbook (auto-detected in 01_raw_drop/<period>/ if omitted)")
    parser.add_argument("--cf", type=str, default=None, help="Optional path to monthly CF workbook (.xlsm or .xlsx)")
    parser.add_argument("--period", "-p", type=str, help="Reporting period in YYYY-MM format (e.g. 2026-11)")
    parser.add_argument("--merge-from", type=str, default=None, help="Inherit missing '007-DOAU data' from a prior period (e.g. 2026-10)")
    parser.add_argument("--dry-run", action="store_true", help="Validate and preview without writing output files")
    parser.add_argument("--debug", action="store_true", help="Enable verbose debug logging")
    parser.add_argument("--create-template", action="store_true", help="Generate empty templates/DOAU_Master_Input_Template.xlsx")
    parser.add_argument("--init-month", type=str, help="Clone prior finalized month into a ready-to-paste Master Template for YYYY-MM")
    parser.add_argument("--from-period", type=str, default=None, help="Prior finalized period YYYY-MM to clone from (defaults to previous month)")
    args = parser.parse_args()

    if args.init_month:
        init_month_template(args.init_month, from_period=args.from_period)
        return

    if args.create_template:
        create_master_template()
        return

    if not args.period:
        parser.error("--period is required unless --create-template or --init-month is specified.")

    raw_path = Path(args.raw) if args.raw else _auto_find_raw_fs(args.period)
    cf_path = Path(args.cf) if args.cf else None
    normalize_and_validate(
        raw_path,
        args.period,
        cf_path=cf_path,
        merge_from=args.merge_from,
        dry_run=args.dry_run,
        debug=args.debug,
    )


if __name__ == "__main__":
    main()
