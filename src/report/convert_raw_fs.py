"""Convert a raw monthly accounting FS export into the standardized 15-sheet DOAU FS input.

This module replaces the manual Excel/VBA preprocessing steps:
  1. Clean ``GP`` to 12 contiguous columns (Key + Occurrence Excel formulas).
  2. Clean ``Sales by cust`` to 16 contiguous columns; ``Total cost`` is an
     exact-key ``SUMIFS`` on GP Debit (``gp.cogs_credit_zero`` gate enforces
     Credit = 0 for COGS), ``Gross profit`` = Amount - Total cost; Key and
     Occurrence are Excel formulas.
  3. Rebuild ``AR`` / ``AP`` from the raw aging sheets.
  4. Rebuild ``Summary`` from raw BS/PL based on the row map in
     ``src/excel-vba/DOAU _v3.vb`` and fill the monthly column in ``DOAU <year>``.
  5. Refresh the ``CF`` YTD/closing formulas for the target month.
  6. Recalculate formulas with Excel COM (DispatchEx) so cached values exist for
     the downstream pipeline, which reads workbooks with ``data_only=True``.

CLI:
  python -m src.report.convert_raw_fs \
      --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" \
      --template "02_inputs/2026/2026-11_FS.xlsx" \
      --period 2026-11 \
      --out "tmp/raw_fs_conversion_2026-11/2026-11_FS.xlsx" \
      [--golden "..."] [--to-inputs] [--archive-dir 99_archive/inputs]
"""

from __future__ import annotations

import argparse
import calendar
import copy
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src.report.diagnostics import MissingDataError
from src.report.input_resolver import REPO_ROOT

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
MONEY_TOL = Decimal("0.01")
REPO_ROOT_PATH = Path(REPO_ROOT)
SUMMARY_MAP_PATH = REPO_ROOT_PATH / "src" / "excel-vba" / "DOAU _v3.vb"

# Summary row alias/name fixes required because the VBA map uses names that do not
# match the raw PL cleaned names exactly (verified against raw PL/BS 2026-11).
SUMMARY_NAME_OVERRIDES = {
    "licenses & permits_": "licenses and permits",
}

CANONICAL_SHEET_ORDER = [
    "004-DOAU-2025",
    "DOAU 2025",
    "004-DOAU",
    "DOAU 2026",
    "BS",
    "CF",
    "PL",
    "Summary",
    "Inventory adjust",
    "INV",
    "AR",
    "AP",
    "GP",
    "Sales by cust",
]
GP_HEADERS = [
    "Name",
    "Type",
    "Date",
    "Num",
    "Memo",
    "Account",
    "Split",
    "Debit",
    "Credit",
    "Balance",
    "Key",
    "Occurrence",
]
SALES_HEADERS = [
    "Name",
    "Type",
    "Date",
    "Num",
    "Memo",
    "Name",
    "Item",
    "Qty",
    "U/M",
    "Sales Price",
    "Amount",
    "Balance",
    "Total cost",
    "Gross profit",
    "key",
    "Occurrence",
]
REQUIRED_SHEETS = set(CANONICAL_SHEET_ORDER) | {"PL YTD"}
PROTECTED_OUTPUT_DIRS = tuple(
    REPO_ROOT_PATH / name
    for name in (
        "01_raw_drop",
        "02_inputs",
        "03_audit_check",
        "04_reports",
        "99_archive",
    )
)


def _is_under(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def _validate_output_path(
    out_path: Path,
    raw_path: Path,
    template_path: Path,
    to_inputs: bool,
    period: str,
    golden_path: Path | None = None,
) -> None:
    """Reject writes to raw/template/golden or DOAU protected directories."""
    year, _month = parse_period(period)
    out_resolved = out_path.resolve()
    expected_input = (
        REPO_ROOT_PATH / "02_inputs" / str(year) / f"{period}_FS.xlsx"
    ).resolve()
    if out_resolved == raw_path.resolve():
        raise MissingDataError(
            what="Output path must differ from the raw workbook",
            where=str(out_path),
            why="Never overwrite the raw source workbook.",
            fix_hint="Choose a separate --out path (or use --to-inputs for 02_inputs promotion).",
        )
    if out_resolved == template_path.resolve() and not to_inputs:
        raise MissingDataError(
            what="Output path must differ from the template",
            where=str(out_path),
            why="Staging output must not overwrite the template workbook.",
            fix_hint="Choose a separate --out path (or use --to-inputs for atomic promotion).",
        )
    if golden_path is not None and out_resolved == golden_path.resolve():
        raise MissingDataError(
            what="Output path must differ from the golden workbook",
            where=str(out_path),
            why="The golden comparison baseline must stay untouched.",
            fix_hint="Choose a separate --out path.",
        )
    if to_inputs:
        if out_resolved != expected_input:
            raise MissingDataError(
                what="--to-inputs target is invalid",
                where=str(out_path),
                why=f"--to-inputs must target exactly {expected_input}.",
                fix_hint="Do not pass --out together with --to-inputs.",
            )
        return
    for protected in PROTECTED_OUTPUT_DIRS:
        if _is_under(out_resolved, protected):
            raise MissingDataError(
                what="Refusing to write output inside a protected DOAU data directory",
                where=str(out_path),
                why=f"Protected directory: {protected}. Use --to-inputs for 02_inputs/<YYYY>/<period>_FS.xlsx promotion.",
                fix_hint="Write staged output to tmp/ (e.g. tmp/raw_fs_conversion_<period>/...).",
            )


# ---------------------------------------------------------------------------
# Generic helpers
# ---------------------------------------------------------------------------


def parse_period(period: str) -> tuple[int, int]:
    """Validate YYYY-MM and return (year, month)."""
    match = re.fullmatch(r"(\d{4})-(0[1-9]|1[0-2])", period.strip())
    if not match:
        raise MissingDataError(
            what=f"Invalid period '{period}'",
            where="--period",
            why="Period must use YYYY-MM format (e.g. 2026-11).",
            fix_hint="Pass --period 2026-11 or the matching month folder name.",
        )
    return int(match.group(1)), int(match.group(2))


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _norm_text(value: Any) -> str:
    """Approximate Excel CLEAN + TRIM + case-insensitive comparison key."""
    if value is None:
        return ""
    text = "".join(ch for ch in str(value) if ord(ch) >= 32)
    text = text.replace("\u2013", "-").replace("\u2014", "-")
    return re.sub(r"\s+", " ", text).strip().casefold()


def _first_label(row: tuple[Any, ...], cols: int = 7) -> str:
    for value in row[:cols]:
        if value not in (None, ""):
            return str(value).strip()
    return ""


def _cell_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _date_text(value: Any) -> str | None:
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    return str(value).strip()


def _to_decimal(value: Any) -> Decimal:
    if value is None or str(value).strip() == "":
        return Decimal("0")
    if isinstance(value, bool):
        raise ValueError(f"Unexpected boolean in numeric column: {value!r}")
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    text = str(value).strip().replace(",", "")
    return Decimal(text)


def _to_float(value: Any) -> float | None:
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None
    if isinstance(value, bool):
        raise ValueError(f"Unexpected boolean in numeric column: {value!r}")
    if isinstance(value, (int, float, Decimal)):
        return float(value)
    return float(str(value).strip().replace(",", ""))


def _month_col(month: int) -> int:
    """DOAU <year> month columns: G (7) = Jan ... R (18) = Dec."""
    return 6 + month


def _cf_month_col(month: int) -> int:
    """CF monthly columns: D (4) = Jan ... O (15) = Dec."""
    return 3 + month


def _find_sheet(
    wb: openpyxl.Workbook, names: list[str], required: bool = True
) -> Worksheet | None:
    lowered = {name.strip().casefold(): name for name in wb.sheetnames}
    for candidate in names:
        found = lowered.get(candidate.strip().casefold())
        if found:
            return wb[found]
    if required:
        raise MissingDataError(
            what="Required sheet not found",
            where=", ".join(repr(n) for n in names),
            why="The workbook does not contain the expected source sheet.",
            fix_hint="Verify the raw/template workbook sheet names.",
        )
    return None


def _find_ytd_sheet(wb: openpyxl.Workbook, required: bool = True) -> Worksheet | None:
    for ws in wb.worksheets:
        if re.search(r"PL\s*YTD|\b\d+M\s*YTD", ws.title, re.IGNORECASE):
            return ws
    if required:
        raise MissingDataError(
            what="YTD P&L sheet not found",
            where="raw workbook",
            why="Expected a sheet matching 'PL YTD ...' or '<M>M YTD'.",
            fix_hint="Keep the monthly YTD sheet exported from accounting.",
        )
    return None


def _copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst.font = copy.copy(src.font)
        dst.fill = copy.copy(src.fill)
        dst.border = copy.copy(src.border)
        dst.alignment = copy.copy(src.alignment)
        dst.protection = copy.copy(src.protection)
        dst.number_format = src.number_format


def _clone_sheet(src_ws: Worksheet, dst_wb: openpyxl.Workbook, title: str) -> Worksheet:
    dst = dst_wb.create_sheet(title=title)
    max_row, max_col = src_ws.max_row, src_ws.max_column
    for row in src_ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            dst_cell = dst.cell(cell.row, cell.column)
            dst_cell.value = cell.value
            _copy_cell_style(cell, dst_cell)
    for rng in src_ws.merged_cells.ranges:
        dst.merge_cells(str(rng))
    for col_key, dim in src_ws.column_dimensions.items():
        if dim.width:
            dst.column_dimensions[col_key].width = dim.width
        if dim.hidden:
            dst.column_dimensions[col_key].hidden = dim.hidden
    for row_idx, dim in src_ws.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[row_idx].height = dim.height
        if dim.hidden:
            dst.row_dimensions[row_idx].hidden = dim.hidden
    dst.sheet_state = src_ws.sheet_state
    return dst


def _ensure_sheet(
    wb: openpyxl.Workbook,
    name: str,
    src_ws: Worksheet | None = None,
    index: int | None = None,
) -> Worksheet:
    """Create/replace a worksheet, optionally cloning ``src_ws``."""
    if name in wb.sheetnames:
        old_idx = wb.sheetnames.index(name)
        if index is None:
            index = old_idx
        del wb[name]
    if index is None:
        index = len(wb.sheetnames)
    if src_ws is not None:
        ws = _clone_sheet(src_ws, wb, name)
        if wb.sheetnames[-1] != name:
            wb._sheets.remove(ws)
            wb._sheets.insert(min(index, len(wb._sheets)), ws)
        return ws
    return wb.create_sheet(title=name, index=min(index, len(wb.sheetnames)))


def _reorder_sheets(wb: openpyxl.Workbook, ytd_name: str) -> None:
    desired = [ytd_name, *CANONICAL_SHEET_ORDER]
    by_name = {ws.title: ws for ws in wb.worksheets}
    ordered = [by_name[name] for name in desired if name in by_name]
    ordered.extend(ws for ws in wb.worksheets if ws.title not in desired)
    wb._sheets = ordered


def _find_after_col(ws: Worksheet) -> int:
    for col in range(1, ws.max_column + 1):
        header = str(ws.cell(1, col).value or "")
        if "after" in header.casefold():
            return col
    raise MissingDataError(
        what="'After' column not found in row 1",
        where=f"sheet '{ws.title}'",
        why="BS/PL exports must contain the finalized 'After' column.",
        fix_hint="Check row 1 headers of BS/PL and restore the 'After' column.",
    )


def _append_bs_pl_helpers(ws: Worksheet) -> None:
    """Add Level (P) and Name Cleaned (Q) helper formulas like VBA AddHelperColumns."""
    ws.cell(1, 16).value = "Level"
    ws.cell(1, 17).value = "Name Cleaned"
    ws.cell(1, 16).font = openpyxl.styles.Font(bold=True)
    ws.cell(1, 17).font = openpyxl.styles.Font(bold=True)
    last_row = 2
    for r in range(2, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, 8)):
            last_row = r
    for r in range(3, last_row + 1):
        ws.cell(r, 16).value = (
            f"=IF(LEN(A{r})>0,1,IF(LEN(B{r})>0,2,IF(LEN(C{r})>0,3,"
            f"IF(LEN(D{r})>0,4,IF(LEN(E{r})>0,5,IF(LEN(F{r})>0,6,"
            f'IF(LEN(G{r})>0,7,"")))))))'
        )
        ws.cell(r, 17).value = (
            f"=TRIM(PROPER(CLEAN(IF(LEN(A{r})>0,A{r},IF(LEN(B{r})>0,B{r},"
            f"IF(LEN(C{r})>0,C{r},IF(LEN(D{r})>0,D{r},IF(LEN(E{r})>0,E{r},"
            f"IF(LEN(F{r})>0,F{r},G{r})))))))))"
        )


# ---------------------------------------------------------------------------
# Raw GP / Sales by cust extraction + cleaning
# ---------------------------------------------------------------------------


def _parse_occurrence(value: Any, where: str) -> int | None:
    """Parse an Occurrence cell into a positive int (or None when blank)."""
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None
    if isinstance(value, bool):
        raise MissingDataError(
            what="Invalid Occurrence value",
            where=where,
            why=f"Expected a positive integer, got {value!r}.",
            fix_hint="Re-run the raw annotation script or fix the Occurrence cell.",
        )
    if isinstance(value, (int, float, Decimal)):
        if isinstance(value, float) and not value.is_integer():
            raise MissingDataError(
                what="Invalid Occurrence value",
                where=where,
                why=f"Expected a positive integer, got {value!r}.",
                fix_hint="Re-run the raw annotation script or fix the Occurrence cell.",
            )
        parsed = int(value)
    else:
        text = str(value).strip()
        if not re.fullmatch(r"\d+", text):
            raise MissingDataError(
                what="Invalid Occurrence value",
                where=where,
                why=f"Expected a positive integer, got {value!r}.",
                fix_hint="Re-run the raw annotation script or fix the Occurrence cell.",
            )
        parsed = int(text)
    if parsed < 1:
        raise MissingDataError(
            what="Invalid Occurrence value",
            where=where,
            why=f"Occurrence must be >= 1, got {parsed}.",
            fix_hint="Re-run the raw annotation script or fix the Occurrence cell.",
        )
    return parsed


def _extract_gp(
    raw_ws: Worksheet,
    *,
    require_occurrence: bool = False,
    ignore_occurrence: bool = False,
) -> dict[str, Any]:
    """Parse raw QuickBooks GP sheet into clean detail rows + COGS lookup."""
    header_cols: dict[str, int] = {}
    for col in range(1, raw_ws.max_column + 1):
        header = str(raw_ws.cell(1, col).value or "").strip()
        if header:
            header_cols[_norm_text(header)] = col
    required = [
        "type",
        "date",
        "num",
        "memo",
        "account",
        "split",
        "debit",
        "credit",
        "balance",
    ]
    missing = [name for name in required if name not in header_cols]
    if missing:
        raise MissingDataError(
            what=f"Missing GP columns: {', '.join(missing)}",
            where=f"sheet '{raw_ws.title}' row 1",
            why="Raw GP export layout is not the expected QuickBooks journal layout.",
            fix_hint="Verify GP header row contains Type, Date, Num, Memo, Account, Split, Debit, Credit, Balance.",
        )
    occ_col = None if ignore_occurrence else header_cols.get("occurrence")
    if require_occurrence and occ_col is None:
        raise MissingDataError(
            what="Missing GP Occurrence column",
            where=f"sheet '{raw_ws.title}' row 1",
            why="The raw workbook must contain the Occurrence verification column for duplicate rows.",
            fix_hint="Run tools/annotate_raw_duplicate_columns.py on the raw workbook first.",
        )
    name_col = header_cols.get("name", 2)
    detail_rows: list[dict[str, Any]] = []
    current_customer = ""
    for r in range(2, raw_ws.max_row + 1):
        raw_name = raw_ws.cell(r, name_col).value
        raw_a = raw_ws.cell(r, 1).value
        name_text = _cell_str(raw_name)
        a_text = _cell_str(raw_a)
        has_detail = any(
            raw_ws.cell(r, header_cols[k]).value not in (None, "") for k in required
        )
        has_identity = any(
            raw_ws.cell(r, header_cols[k]).value not in (None, "")
            for k in ("type", "date", "num", "memo", "account")
        )
        if a_text.casefold() == "total" or (
            not has_identity and name_text.casefold().startswith("total") and has_detail
        ):
            continue
        if not has_detail:
            if name_text:
                current_customer = name_text
            continue
        if name_text:
            current_customer = name_text
        values = {
            key: raw_ws.cell(r, header_cols[key]).value
            for key in [
                "type",
                "date",
                "num",
                "memo",
                "account",
                "clr",
                "split",
                "debit",
                "credit",
                "balance",
            ]
            if key in header_cols
        }
        customer = current_customer
        row = {
            "name": customer,
            "type": _cell_str(values.get("type")),
            "date": _date_text(values.get("date")),
            "num": _cell_str(values.get("num")),
            "memo": _cell_str(values.get("memo")),
            "account": _cell_str(values.get("account")),
            "clr": _cell_str(values.get("clr")) or None,
            "split": _cell_str(values.get("split")) or None,
            "debit": _to_float(values.get("debit")),
            "credit": _to_float(values.get("credit")),
            "balance": _to_float(values.get("balance")),
        }
        base_key = f"{row['type']}|{row['date'] or ''}|{row['num']}|{row['memo']}"
        row["base_key"] = base_key
        row["source_row"] = r
        if occ_col is not None:
            row["raw_occ"] = _parse_occurrence(
                raw_ws.cell(r, occ_col).value,
                f"sheet '{raw_ws.title}'!{get_column_letter(occ_col)}{r}",
            )
        detail_rows.append(row)

    occurrence: dict[tuple[str, str], int] = defaultdict(int)
    cogs_by_key: dict[str, Decimal] = defaultdict(Decimal)
    cogs_by_base_key: dict[str, list[tuple[str, Decimal]]] = defaultdict(list)
    cogs_lines = 0
    for row in detail_rows:
        is_cogs = _norm_text(row["account"]) == "cost of goods sold"
        account_label = (
            "Cost of Goods Sold" if is_cogs else (row["account"] or "No Account")
        )
        signature = (row["base_key"], _norm_text(account_label))
        occurrence[signature] += 1
        row["occ"] = occurrence[signature]
        row["key"] = f"{row['base_key']}|{account_label}|#{row['occ']}"
        raw_occ = row.pop("raw_occ", None) if occ_col is not None else None
        if occ_col is not None:
            if require_occurrence and raw_occ is None:
                raise MissingDataError(
                    what="Blank GP Occurrence value",
                    where=f"sheet '{raw_ws.title}'!{get_column_letter(occ_col)}{row['source_row']}",
                    why=f"Detail row is missing an Occurrence value (computed #{row['occ']}).",
                    fix_hint="Re-run tools/annotate_raw_duplicate_columns.py on the raw workbook.",
                )
            if raw_occ is not None and raw_occ != row["occ"]:
                raise MissingDataError(
                    what="GP Occurrence does not match computed row order",
                    where=f"sheet '{raw_ws.title}'!{get_column_letter(occ_col)}{row['source_row']}",
                    why=f"Raw Occurrence={raw_occ} but computed Occurrence={row['occ']}.",
                    fix_hint="Re-run tools/annotate_raw_duplicate_columns.py on the raw workbook.",
                )
        if is_cogs:
            cogs_lines += 1
            debit = _to_decimal(row["debit"])
            credit = _to_decimal(row["credit"])
            amount = debit - credit
            cogs_by_key[row["key"]] += amount
            cogs_by_base_key[row["base_key"]].append((row["key"], amount))
    return {
        "rows": detail_rows,
        "cogs_by_key": dict(cogs_by_key),
        "cogs_by_base_key": dict(cogs_by_base_key),
        "cogs_lines": cogs_lines,
        "cogs_total": sum(cogs_by_key.values(), Decimal("0")),
    }


def _extract_sales(
    raw_ws: Worksheet,
    *,
    require_occurrence: bool = False,
    ignore_occurrence: bool = False,
) -> dict[str, Any]:
    """Parse raw QuickBooks Sales by cust sheet into clean detail rows."""
    header_cols: dict[str, int] = {}
    for col in range(1, raw_ws.max_column + 1):
        header = str(raw_ws.cell(1, col).value or "").strip()
        if header:
            header_cols[_norm_text(header)] = col
    required = [
        "type",
        "date",
        "num",
        "memo",
        "name",
        "item",
        "qty",
        "u/m",
        "sales price",
        "amount",
        "balance",
    ]
    missing = [name for name in required if name not in header_cols]
    if missing:
        raise MissingDataError(
            what=f"Missing Sales by cust columns: {', '.join(missing)}",
            where=f"sheet '{raw_ws.title}' row 1",
            why="Raw Sales by cust export layout is not the expected QuickBooks sales layout.",
            fix_hint="Verify header row contains Type, Date, Num, Memo, Name, Item, Qty, U/M, Sales Price, Amount, Balance.",
        )
    occ_col = None if ignore_occurrence else header_cols.get("occurrence")
    if require_occurrence and occ_col is None:
        raise MissingDataError(
            what="Missing Sales by cust Occurrence column",
            where=f"sheet '{raw_ws.title}' row 1",
            why="The raw workbook must contain the Occurrence verification column for duplicate rows.",
            fix_hint="Run tools/annotate_raw_duplicate_columns.py on the raw workbook first.",
        )
    customer_col = header_cols["name"]
    detail_rows: list[dict[str, Any]] = []
    for r in range(2, raw_ws.max_row + 1):
        raw_a = _cell_str(raw_ws.cell(r, 1).value)
        raw_b = _cell_str(raw_ws.cell(r, 2).value)
        has_detail = any(
            raw_ws.cell(r, header_cols[k]).value not in (None, "")
            for k in ("type", "date", "amount")
        )
        has_identity = any(
            raw_ws.cell(r, header_cols[k]).value not in (None, "")
            for k in ("type", "date")
        )
        if raw_a.casefold() == "total" or (
            not has_identity and raw_b.casefold().startswith("total") and has_detail
        ):
            continue
        if not has_detail:
            continue
        row = {
            "type": _cell_str(raw_ws.cell(r, header_cols["type"]).value),
            "date": _date_text(raw_ws.cell(r, header_cols["date"]).value),
            "num": _cell_str(raw_ws.cell(r, header_cols["num"]).value),
            "memo": _cell_str(raw_ws.cell(r, header_cols["memo"]).value),
            "customer": _cell_str(raw_ws.cell(r, customer_col).value),
            "item": _cell_str(raw_ws.cell(r, header_cols["item"]).value),
            "qty": _to_float(raw_ws.cell(r, header_cols["qty"]).value),
            "uom": _cell_str(raw_ws.cell(r, header_cols["u/m"]).value) or None,
            "price": _to_float(raw_ws.cell(r, header_cols["sales price"]).value),
            "amount": _to_float(raw_ws.cell(r, header_cols["amount"]).value),
            "balance": _to_float(raw_ws.cell(r, header_cols["balance"]).value),
        }
        base_key = f"{row['type']}|{row['date'] or ''}|{row['num']}|{row['memo']}"
        row["base_key"] = base_key
        row["source_row"] = r
        if occ_col is not None:
            row["raw_occ"] = _parse_occurrence(
                raw_ws.cell(r, occ_col).value,
                f"sheet '{raw_ws.title}'!{get_column_letter(occ_col)}{r}",
            )
        detail_rows.append(row)
    sales_occurrence: dict[str, int] = defaultdict(int)
    for row in detail_rows:
        sales_occurrence[row["base_key"]] += 1
        row["occ"] = sales_occurrence[row["base_key"]]
        row["key"] = f"{row['base_key']}|Cost of Goods Sold|#{row['occ']}"
        raw_occ = row.pop("raw_occ", None) if occ_col is not None else None
        if occ_col is not None:
            if require_occurrence and raw_occ is None:
                raise MissingDataError(
                    what="Blank Sales by cust Occurrence value",
                    where=f"sheet '{raw_ws.title}'!{get_column_letter(occ_col)}{row['source_row']}",
                    why=f"Detail row is missing an Occurrence value (computed #{row['occ']}).",
                    fix_hint="Re-run tools/annotate_raw_duplicate_columns.py on the raw workbook.",
                )
            if raw_occ is not None and raw_occ != row["occ"]:
                raise MissingDataError(
                    what="Sales by cust Occurrence does not match computed row order",
                    where=f"sheet '{raw_ws.title}'!{get_column_letter(occ_col)}{row['source_row']}",
                    why=f"Raw Occurrence={raw_occ} but computed Occurrence={row['occ']}.",
                    fix_hint="Re-run tools/annotate_raw_duplicate_columns.py on the raw workbook.",
                )
    return {"rows": detail_rows}


def _resolve_cogs(
    sales_rows: list[dict[str, Any]],
    gp_cogs_by_base_key: dict[str, list[tuple[str, Decimal]]],
) -> dict[str, Any]:
    """Match Sales rows to GP COGS lines 1:1 by unique key ``base|Account|#occ``.

    Duplicate base keys are disambiguated by occurrence order on both sides.
    No proportional allocation: if the occurrence counts do not match, the row
    mapping is ambiguous and surfaced as MissingDataError.
    """
    sales_by_base: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in sales_rows:
        sales_by_base[row["base_key"]].append(row)

    duplicate_groups: list[dict[str, Any]] = []
    for base_key, rows in sales_by_base.items():
        gp_lines = gp_cogs_by_base_key.get(base_key, [])
        if not gp_lines:
            for row in rows:
                row["total_cost"] = Decimal("0.00")
                row["gross_profit"] = _to_decimal(row["amount"])
            continue
        if len(rows) == len(gp_lines):
            for pair_idx, (row, (gp_key, amount)) in enumerate(
                zip(rows, gp_lines), start=1
            ):
                if row["key"] != gp_key:
                    raise MissingDataError(
                        what="Unique COGS key mismatch between Sales and GP",
                        where="Sales by cust / GP",
                        why=(
                            f"Sales row {row.get('source_row', '?')} key does not match "
                            f"GP COGS occurrence #{pair_idx} key."
                        ),
                        fix_hint="Verify Type/Date/Num/Memo/Account ordering in both exports.",
                    )
                cost = amount.quantize(MONEY_TOL, rounding=ROUND_HALF_UP)
                row["total_cost"] = cost
                row["gross_profit"] = _to_decimal(row["amount"]) - cost
            if len(rows) > 1:
                duplicate_groups.append(
                    {
                        "match_type": "occurrence_1to1",
                        "rows": len(rows),
                        "cogs_lines": len(gp_lines),
                        "cogs_total": str(
                            sum((amt for _, amt in gp_lines), Decimal("0"))
                        ),
                    }
                )
        elif len(rows) == 1 and len(gp_lines) > 1:
            raise MissingDataError(
                what="Ambiguous duplicate key between Sales and GP",
                where="Sales by cust / GP",
                why=(
                    f"Base key has {len(rows)} Sales row(s) but {len(gp_lines)} GP COGS line(s); "
                    "Key occurrence is not unique 1:1, so exact-key SUMIFS cannot map it."
                ),
                fix_hint="Reconcile duplicate lines manually or provide a 1:1 key mapping.",
            )
        else:
            raise MissingDataError(
                what="Ambiguous duplicate key between Sales and GP",
                where="Sales by cust / GP",
                why=(
                    f"Base key has {len(rows)} Sales row(s) but {len(gp_lines)} GP COGS line(s); "
                    "occurrence-based unique key cannot be mapped 1:1."
                ),
                fix_hint="Reconcile duplicate lines manually or export a line-level identifier for both reports.",
            )

    unmatched_cogs = sorted(
        base_key
        for base_key, lines in gp_cogs_by_base_key.items()
        if base_key not in sales_by_base and any(amt != 0 for _, amt in lines)
    )
    return {
        "duplicate_keys": duplicate_groups,
        "sales_amount_total": sum(
            (_to_decimal(r["amount"]) for r in sales_rows), Decimal("0")
        ),
        "sales_cogs_total": sum((r["total_cost"] for r in sales_rows), Decimal("0")),
        "unmatched_cogs_keys": unmatched_cogs,
    }


def _occurrence_formula(
    row: int,
    *,
    type_col: str,
    date_col: str,
    num_col: str,
    memo_col: str,
    account_col: str | None = None,
    start_row: int = 2,
) -> str:
    """Build the Excel SUMPRODUCT formula that replicates row-order occurrence."""
    cols = [type_col, date_col, num_col, memo_col]
    if account_col:
        cols.append(account_col)
    guard_col = account_col or date_col
    terms = ",".join(f"--(${col}${start_row}:${col}{row}=${col}{row})" for col in cols)
    return f'=IF(OR(${type_col}{row}="",${guard_col}{row}=""),"",SUMPRODUCT({terms}))'


def _gp_key_formula(row: int) -> str:
    return (
        f'=B{row}&"|"&C{row}&"|"&D{row}&"|"&E{row}&"|"'
        f'&IF(F{row}="","No Account",F{row})&"|#"&L{row}'
    )


def _sales_key_formula(row: int) -> str:
    return f'=B{row}&"|"&C{row}&"|"&D{row}&"|"&E{row}&"|Cost of Goods Sold|#"&P{row}'


def _sales_total_cost_formula(row: int, gp_last_row: int) -> str:
    return f"=SUMIFS(GP!$H$2:$H${gp_last_row},GP!$K$2:$K${gp_last_row},$O{row})"


def _gp_formula_errors(row: int, row_f: tuple[Any, ...]) -> list[str]:
    errors: list[str] = []
    if row_f[10] != _gp_key_formula(row):
        errors.append("key")
    if row_f[11] != _occurrence_formula(
        row,
        type_col="B",
        date_col="C",
        num_col="D",
        memo_col="E",
        account_col="F",
    ):
        errors.append("occurrence")
    return errors


def _sales_formula_errors(
    row: int, row_f: tuple[Any, ...], gp_last_row: int
) -> list[str]:
    errors: list[str] = []
    if row_f[12] != _sales_total_cost_formula(row, gp_last_row):
        errors.append("total_cost")
    if row_f[13] != f"=K{row}-M{row}":
        errors.append("gross_profit")
    if row_f[14] != _sales_key_formula(row):
        errors.append("key")
    if row_f[15] != _occurrence_formula(
        row, type_col="B", date_col="C", num_col="D", memo_col="E"
    ):
        errors.append("occurrence")
    return errors


def _write_gp_sheet(wb: openpyxl.Workbook, rows: list[dict[str, Any]]) -> Worksheet:
    ws = _ensure_sheet(wb, "GP")
    headers = GP_HEADERS
    for c, header in enumerate(headers, start=1):
        cell = ws.cell(1, c, header)
        cell.font = openpyxl.styles.Font(bold=True)
    for idx, row in enumerate(rows, start=2):
        ws.cell(idx, 1, row["name"])
        ws.cell(idx, 2, row["type"])
        ws.cell(idx, 3, row["date"])
        ws.cell(idx, 4, row["num"])
        ws.cell(idx, 5, row["memo"])
        ws.cell(idx, 6, row["account"])
        ws.cell(idx, 7, row["split"])
        ws.cell(idx, 8, row["debit"])
        ws.cell(idx, 9, row["credit"])
        ws.cell(idx, 10, row["balance"])
        ws.cell(
            idx,
            11,
            _gp_key_formula(idx),
        )
        ws.cell(
            idx,
            12,
            _occurrence_formula(
                idx,
                type_col="B",
                date_col="C",
                num_col="D",
                memo_col="E",
                account_col="F",
            ),
        )
    for col, width in zip(
        "ABCDEFGHIJKL", [30, 16, 12, 12, 42, 26, 24, 12, 12, 14, 60, 12]
    ):
        ws.column_dimensions[col].width = width
    return ws


def _write_sales_sheet(
    wb: openpyxl.Workbook,
    rows: list[dict[str, Any]],
    gp_last_row: int,
) -> Worksheet:
    ws = _ensure_sheet(wb, "Sales by cust")
    headers = SALES_HEADERS
    for c, header in enumerate(headers, start=1):
        cell = ws.cell(1, c, header)
        cell.font = openpyxl.styles.Font(bold=True)
    for idx, row in enumerate(rows, start=2):
        ws.cell(idx, 1, row["customer"])
        ws.cell(idx, 2, row["type"])
        ws.cell(idx, 3, row["date"])
        ws.cell(idx, 4, row["num"])
        ws.cell(idx, 5, row["memo"])
        ws.cell(idx, 6, row["customer"])
        ws.cell(idx, 7, row["item"])
        ws.cell(idx, 8, row["qty"])
        ws.cell(idx, 9, row["uom"])
        ws.cell(idx, 10, row["price"])
        ws.cell(idx, 11, row["amount"])
        ws.cell(idx, 12, row["balance"])
        ws.cell(idx, 13, _sales_total_cost_formula(idx, gp_last_row))
        ws.cell(idx, 14, f"=K{idx}-M{idx}")
        ws.cell(idx, 15, _sales_key_formula(idx))
        ws.cell(
            idx,
            16,
            _occurrence_formula(
                idx,
                type_col="B",
                date_col="C",
                num_col="D",
                memo_col="E",
            ),
        )
    for col, width in zip(
        "ABCDEFGHIJKLMNOP",
        [22, 16, 12, 12, 40, 30, 40, 8, 8, 12, 12, 12, 12, 12, 62, 12],
    ):
        ws.column_dimensions[col].width = width
    return ws


# ---------------------------------------------------------------------------
# AR / AP / Summary / DOAU / CF
# ---------------------------------------------------------------------------


def _translate_formula(formula: str, origin: str, destination: str) -> str:
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    if origin == destination:
        return formula
    return Translator(formula, origin=origin).translate_formula(destination)


def _shift_formula_columns(formula: str, delta: int) -> str:
    """Shift every cell reference (including absolute ``$`` refs) by ``delta`` columns."""
    if not isinstance(formula, str) or not formula.startswith("=") or delta == 0:
        return formula

    def _replace(match: re.Match[str]) -> str:
        col_abs, col_letter, row_abs, row_num = match.groups()
        new_col = openpyxl.utils.column_index_from_string(col_letter) + delta
        if new_col < 1:
            return match.group(0)
        return f"{col_abs}{get_column_letter(new_col)}{row_abs}{row_num}"

    return re.sub(
        r"(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])",
        _replace,
        formula,
    )


def _build_aging_sheet(
    raw_ws: Worksheet, wb_out: openpyxl.Workbook, kind: str
) -> Worksheet:
    """Build AR (shift raw D..O -> C..N, add Kind='AR') or AP (raw B..I -> B..I, add Kind='AP')."""
    raw_rows = list(raw_ws.iter_rows(values_only=True))
    out_ws = _ensure_sheet(wb_out, kind)
    if kind == "AR":
        col_map = {2: 2, **{c: c - 1 for c in range(4, 16)}}
    else:
        col_map = {c: c for c in range(2, 10)}
    total_row = None
    for r_idx, row in enumerate(raw_rows, start=1):
        a_val = _cell_str(row[0] if len(row) > 0 else None)
        b_val = _cell_str(row[1] if len(row) > 1 else None)
        if a_val.casefold() == "total" or b_val.casefold() == "total":
            total_row = r_idx
            break
    for r_idx, row in enumerate(raw_rows, start=1):
        if r_idx == 1:
            out_ws.cell(1, 1, "Kind").font = openpyxl.styles.Font(bold=True)
            out_ws.cell(1, 2, "Name").font = openpyxl.styles.Font(bold=True)
        for raw_col, dst_col in col_map.items():
            value = row[raw_col - 1] if len(row) >= raw_col else None
            if r_idx == 1:
                if value not in (None, ""):
                    out_ws.cell(1, dst_col, value)
                continue
            if isinstance(value, str) and value.startswith("="):
                value = _shift_formula_columns(value, dst_col - raw_col)
            if value is not None:
                out_ws.cell(r_idx, dst_col, value)
        if r_idx == 1:
            continue
        if kind == "AR" and 2 <= r_idx and len(row) > 0:
            raw_b = row[1] if len(row) > 1 else None
            raw_c = row[2] if len(row) > 2 else None
            if _cell_str(raw_b) == "" and _cell_str(raw_c) != "":
                out_ws.cell(r_idx, 2, _cell_str(raw_c))
        # Raw TOTAL row lives in column A -> Copy stores "TOTAL" in column B
        if (row[0] if len(row) > 0 else None) is not None and _cell_str(
            row[0]
        ).casefold() == "total":
            out_ws.cell(r_idx, 2, "TOTAL")
        if total_row is not None and 2 <= r_idx < total_row:
            out_ws.cell(r_idx, 1, kind)
    for col, width in (
        ("A", 8),
        ("B", 36),
        ("C", 14),
        ("D", 14),
        ("E", 14),
        ("F", 14),
        ("G", 14),
        ("H", 14),
    ):
        out_ws.column_dimensions[col].width = width
    return out_ws


def _parse_summary_map(path: Path = SUMMARY_MAP_PATH) -> list[dict[str, Any]]:
    if not path.is_file():
        raise MissingDataError(
            what="Summary VBA row map not found",
            where=str(path),
            why="The converter derives the Summary row map from the repository VBA source.",
            fix_hint="Restore src/excel-vba/DOAU _v3.vb from git history.",
        )
    text = path.read_text(encoding="utf-8", errors="ignore")
    pattern = re.compile(
        r'm\((\d+)\)\s*=\s*Array\(\s*(\d+)\s*,\s*"(.*?)"\s*,\s*"(\w+)"\s*,\s*"(.*?)"\s*\)'
    )
    rows: dict[int, dict[str, Any]] = {}
    for match in pattern.finditer(text):
        row_idx = int(match.group(1))
        rows[row_idx] = {
            "level": int(match.group(2)),
            "name": match.group(3),
            "type": match.group(4),
            "spec": match.group(5),
        }
    missing = [r for r in range(1, 238) if r not in rows]
    if missing:
        raise MissingDataError(
            what="Incomplete Summary row map in VBA file",
            where=str(path),
            why=f"Missing rows: {missing[:10]}",
            fix_hint="Verify the VBA InitRowsMap definition is intact.",
        )
    return [{"row": r, **rows[r]} for r in range(1, 238)]


def _build_account_map(ws: Worksheet, after_col: int) -> dict[str, float]:
    result: dict[str, float] = {}
    for r in range(3, ws.max_row + 1):
        label = _first_label(tuple(ws.cell(r, c).value for c in range(1, 8)))
        value = ws.cell(r, after_col).value
        if not label or not isinstance(value, (int, float)) or isinstance(value, bool):
            continue
        key = _norm_text(label)
        result[key] = result.get(key, 0.0) + float(value)
    return result


def _eval_summary_formula(spec: str, vals: dict[int, float | None]) -> float:
    expr = spec.strip()
    if expr.startswith("="):
        expr = expr[1:]
    rounded = re.fullmatch(r"ROUND\((.*),\s*5\)", expr, flags=re.IGNORECASE)
    if rounded:
        expr = rounded.group(1)

    def _sum_range(match: re.Match[str]) -> str:
        start, end = int(match.group(1)), int(match.group(2))
        total = sum(float(vals.get(k) or 0.0) for k in range(start, end + 1))
        return repr(total)

    expr = re.sub(r"SUM\(D(\d+):D(\d+)\)", _sum_range, expr, flags=re.IGNORECASE)
    expr = re.sub(
        r"D(\d+)",
        lambda m: repr(float(vals.get(int(m.group(1))) or 0.0)),
        expr,
        flags=re.IGNORECASE,
    )
    if not re.fullmatch(r"[0-9eE+\-.() ]+", expr):
        raise ValueError(f"Unsupported Summary formula: {spec!r}")
    value = eval(expr, {"__builtins__": {}}, {})  # noqa: S307 - sanitized numeric expression
    return round(float(value), 5)


def _compute_summary(
    entries: list[dict[str, Any]],
    bs_map: dict[str, float],
    pl_map: dict[str, float],
) -> dict[int, float | None]:
    used_bs: set[str] = set()
    used_pl: set[str] = set()

    def _lookup(name: str, source: dict[str, float], used: set[str]) -> float:
        key = _norm_text(name)
        key = SUMMARY_NAME_OVERRIDES.get(key, key)
        if key in used or key not in source:
            return 0.0
        used.add(key)
        return float(source[key])

    vals: dict[int, float | None] = {}
    for entry in entries:
        row = entry["row"]
        kind = entry["type"]
        if kind == "BS_SUMIFS":
            vals[row] = _lookup(entry["name"], bs_map, used_bs)
        elif kind == "PL_SUMIFS":
            vals[row] = _lookup(entry["name"], pl_map, used_pl)
        elif kind == "BS_SUMIFS_ALIAS":
            vals[row] = sum(
                _lookup(alias.strip(), bs_map, used_bs)
                for alias in entry["spec"].split("|")
                if alias.strip()
            )
        elif kind == "FORMULA":
            vals[row] = _eval_summary_formula(entry["spec"], vals)
        else:
            vals[row] = None
    return vals


def _sheet_total(ws: Worksheet, after_col: int, label: str) -> float:
    target = _norm_text(label)
    for r in range(3, ws.max_row + 1):
        if (
            _norm_text(_first_label(tuple(ws.cell(r, c).value for c in range(1, 8))))
            == target
        ):
            value = ws.cell(r, after_col).value
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                return float(value)
    raise MissingDataError(
        what=f"Required total row '{label}' not found",
        where=f"sheet '{ws.title}'",
        why="Cannot validate Summary against the raw statement totals.",
        fix_hint=f"Verify raw {ws.title} contains row '{label}' in the After column.",
    )


def _write_summary_sheet(
    wb_out: openpyxl.Workbook,
    entries: list[dict[str, Any]],
    vals: dict[int, float | None],
    period: str,
    index: int,
) -> Worksheet:
    year, month = parse_period(period)
    ws = _ensure_sheet(wb_out, "Summary", index=index)
    ws.cell(1, 1, "FX")
    ws.cell(2, 1, "BALANCE SHEET")
    ws.cell(3, 4, datetime(year, month, 1))
    for entry in entries:
        row = entry["row"]
        kind = entry["type"]
        name = entry["name"]
        if kind == "TITLE":
            ws.cell(row, 1, name).font = openpyxl.styles.Font(bold=True)
        elif kind == "HEADER_MONTH":
            ws.cell(row, 4, datetime(year, month, 1))
        elif kind in ("HEADER", "BS_SUMIFS", "BS_SUMIFS_ALIAS", "PL_SUMIFS"):
            cell = ws.cell(row, 2, name)
            if entry["level"] <= 2:
                cell.font = openpyxl.styles.Font(bold=True)
            if kind != "HEADER":
                ws.cell(row, 4, vals.get(row))
        elif kind == "FORMULA":
            cell = ws.cell(row, 2, name)
            if entry["level"] <= 2:
                cell.font = openpyxl.styles.Font(bold=True)
            ws.cell(row, 4, vals.get(row))
        # BLANK rows stay empty to preserve alignment
    for r in range(4, 238):
        cell = ws.cell(r, 4)
        if isinstance(cell.value, (int, float)):
            cell.number_format = "#,##0.00;(#,##0.00)"
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["D"].width = 18
    return ws


def _update_doau_month(
    wb_out: openpyxl.Workbook,
    entries: list[dict[str, Any]],
    vals: dict[int, float | None],
    period: str,
) -> dict[str, Any]:
    year, month = parse_period(period)
    ws = _find_sheet(wb_out, [f"DOAU {year}"], required=True)
    col = _month_col(month)
    col_letter = get_column_letter(col)
    date_value = datetime(year, month, 1)
    formula_rows = 0
    value_rows = 0
    blank_header_rows = 0
    for entry in entries:
        row = entry["row"]
        kind = entry["type"]
        if row == 1:
            # FX assumption row: keep template value if present.
            if ws.cell(row, col).value in (None, ""):
                prev = ws.cell(row, col - 1).value
                if prev is not None:
                    ws.cell(row, col, prev)
            continue
        if row in (3, 92):
            ws.cell(row, col, date_value)
            continue
        cell = ws.cell(row, col)
        is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
        if kind in ("TITLE", "HEADER", "HEADER_MONTH", "BLANK") and not is_formula:
            cell.value = None
            blank_header_rows += 1
            continue
        if is_formula:
            formula_rows += 1
            continue
        value = vals.get(row)
        if isinstance(value, (int, float)):
            cell.value = float(value)
            if row in (
                4,
                5,
                6,
                11,
                25,
                44,
                68,
                80,
                81,
                88,
                89,
                106,
                159,
                160,
                207,
                219,
                221,
                222,
                234,
                237,
            ):
                cell.number_format = "#,##0.00;(#,##0.00)"
            value_rows += 1
        else:
            cell.value = None
    # Keep row 3 / P&L date header consistent
    ws.cell(3, col, date_value)
    return {
        "sheet": ws.title,
        "column": col_letter,
        "formula_rows": formula_rows,
        "value_rows": value_rows,
        "header_rows_cleared": blank_header_rows,
    }


def _refresh_cf(wb_out: openpyxl.Workbook, period: str) -> dict[str, Any]:
    year, month = parse_period(period)
    ws = _find_sheet(wb_out, ["CF"], required=True)
    month_col = _cf_month_col(month)
    month_letter = get_column_letter(month_col)
    prev_letter = get_column_letter(month_col - 1)
    doau_month_letter = get_column_letter(_month_col(month))
    copied_formulas = 0
    if month_col > 4:
        for r in range(1, ws.max_row + 1):
            current = ws.cell(r, month_col).value
            prev = ws.cell(r, month_col - 1).value
            if current in (None, "") and isinstance(prev, str) and prev.startswith("="):
                src_coord = f"{prev_letter}{r}"
                dst_coord = f"{month_letter}{r}"
                ws.cell(r, month_col).value = _translate_formula(
                    prev, src_coord, dst_coord
                )
                copied_formulas += 1
    # Title
    month_abbr = calendar.month_abbr[month]
    ws.cell(
        1, 1, f"STATEMENT OF CASH FLOWS (Indirect Method) – Jan to {month_abbr} {year}"
    )
    # YTD column C: extend =SUM(D{r}:M{r}) -> =SUM(D{r}:<month>{r})
    c_updated = 0
    for r in range(1, ws.max_row + 1):
        value = ws.cell(r, 3).value
        if isinstance(value, str) and value.startswith("=SUM("):
            new_value = re.sub(
                r"^=SUM\(D(\d+):[A-Z]+(\d+)\)$",
                lambda m: f"=SUM(D{m.group(1)}:{month_letter}{m.group(2)})",
                value,
            )
            if new_value != value:
                ws.cell(r, 3).value = new_value
                c_updated += 1
    # Closing cash row in YTD column C -> current month DOAU cash (row 11)
    closing_row = None
    for r in range(1, ws.max_row + 1):
        label = _norm_text(ws.cell(r, 1).value)
        if "closing balance" in label:
            closing_row = r
            break
    if closing_row is None:
        closing_row = 38
    ws.cell(closing_row, 3).value = f"='DOAU {year}'!{doau_month_letter}11"
    return {
        "sheet": ws.title,
        "month_column": month_letter,
        "closing_row": closing_row,
        "copied_formulas": copied_formulas,
        "ytd_sum_formulas_updated": c_updated,
    }


# ---------------------------------------------------------------------------
# Excel COM recalculation
# ---------------------------------------------------------------------------


def _com_recalc_worker(path: str, result: dict[str, Any]) -> None:
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        app = None
        wb = None
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            try:
                import win32process

                result["excel_pid"] = int(
                    win32process.GetWindowThreadProcessId(app.Hwnd)[1]
                )
            except Exception:
                result["excel_pid"] = None
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            app.EnableEvents = False
            wb = app.Workbooks.Open(
                os.path.abspath(path), UpdateLinks=0, ReadOnly=False, Notify=False
            )
            app.CalculateFullRebuild()
            wb.Save()
            wb.Close(False)
            wb = None
        finally:
            if wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        result["ok"] = True
    except Exception as exc:  # noqa: BLE001 - propagate through result box
        result["error"] = f"{type(exc).__name__}: {exc}"


def _kill_process_tree(pid: int | None) -> None:
    if not pid or pid == os.getpid():
        return
    try:
        subprocess.run(
            ["taskkill", "/PID", str(pid), "/T", "/F"],
            check=False,
            capture_output=True,
            timeout=15,
        )
    except Exception:
        pass


def recalculate_with_excel(path: Path, timeout_s: int = 180) -> float:
    """Recalculate formulas with an isolated Excel COM instance and save cached values."""
    started = time.time()
    result: dict[str, Any] = {}
    worker = threading.Thread(
        target=_com_recalc_worker, args=(str(path), result), daemon=True
    )
    worker.start()
    worker.join(timeout_s)
    if worker.is_alive():
        _kill_process_tree(result.get("excel_pid"))
        raise MissingDataError(
            what="Excel COM recalculation timed out",
            where=str(path),
            why=f"Excel did not finish recalculation within {timeout_s}s; worker Excel process was terminated.",
            fix_hint="Close any Excel dialog, then re-run the converter.",
        )
    if not result.get("ok"):
        raise MissingDataError(
            what="Excel COM recalculation failed",
            where=str(path),
            why=result.get("error", "Unknown COM error"),
            fix_hint="Ensure Excel is installed and the output file is not locked, then re-run.",
        )
    return time.time() - started


# ---------------------------------------------------------------------------
# Raw Occurrence annotation (Excel COM preserves formulas + cached values)
# ---------------------------------------------------------------------------


def _raw_sheet_last_used_col(ws: Worksheet) -> int:
    last = 1
    for row in ws.iter_rows():
        for cell in row:
            if cell.value not in (None, ""):
                last = max(last, cell.column)
    return last


def _build_raw_occurrence_plan(raw_path: Path) -> dict[str, Any]:
    """Compute Occurrence values from raw row order and inspect existing columns."""
    wb_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    wb_f = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    try:
        sheets: list[dict[str, Any]] = []
        specs = (
            ("GP", ["GP"], _extract_gp),
            ("Sales by cust", ["Sales by cust"], _extract_sales),
        )
        for label, names, extractor in specs:
            ws = _find_sheet(wb_v, names, required=True)
            ws_f = _find_sheet(wb_f, names, required=True)
            data = extractor(ws, ignore_occurrence=True)
            detail_occ = {
                int(row["source_row"]): int(row["occ"]) for row in data["rows"]
            }
            max_col = max(ws.max_column, ws_f.max_column)
            occ_headers = sorted(
                {
                    c
                    for c in range(1, max_col + 1)
                    if _norm_text(ws.cell(1, c).value) == "occurrence"
                    or _norm_text(ws_f.cell(1, c).value) == "occurrence"
                }
            )
            if len(occ_headers) > 1:
                raise MissingDataError(
                    what=f"Multiple Occurrence columns in raw {label}",
                    where=f"sheet '{ws.title}' row 1",
                    why=f"Found columns: {occ_headers}.",
                    fix_hint="Keep exactly one Occurrence column in the raw sheet.",
                )
            existing_col = occ_headers[0] if occ_headers else None
            raw_header_cols: dict[str, str] = {}
            for c in range(1, ws_f.max_column + 1):
                h = _norm_text(ws_f.cell(1, c).value)
                if h:
                    raw_header_cols[h] = get_column_letter(c)
            need_cols = ["type", "date", "num", "memo"]
            if label == "GP":
                need_cols.append("account")
            missing_cols = [k for k in need_cols if k not in raw_header_cols]
            if missing_cols:
                raise MissingDataError(
                    what=f"Missing raw {label} columns for Occurrence formula",
                    where=f"sheet '{ws_f.title}' row 1",
                    why=f"Missing: {', '.join(missing_cols)}",
                    fix_hint="Verify raw header names before annotating.",
                )
            formula_rows = [
                (
                    r,
                    _occurrence_formula(
                        r,
                        type_col=raw_header_cols["type"],
                        date_col=raw_header_cols["date"],
                        num_col=raw_header_cols["num"],
                        memo_col=raw_header_cols["memo"],
                        account_col=raw_header_cols.get("account")
                        if label == "GP"
                        else None,
                    ),
                )
                for r in sorted(detail_occ)
            ]
            last_used = max(
                _raw_sheet_last_used_col(ws), _raw_sheet_last_used_col(ws_f)
            )
            target_col = existing_col if existing_col else last_used + 1
            max_row = max(ws.max_row, ws_f.max_row)
            if existing_col is None and any(
                ws_f.cell(r, target_col).value not in (None, "")
                or ws.cell(r, target_col).value not in (None, "")
                for r in range(1, max_row + 1)
            ):
                raise MissingDataError(
                    what=f"Target Occurrence column is not empty in raw {label}",
                    where=f"sheet '{ws.title}' column {get_column_letter(target_col)}",
                    why="Refusing to overwrite a non-empty/formula column.",
                    fix_hint="Clear the target column or move existing data before annotating.",
                )
            mismatches: list[tuple[int, Any, Any]] = []
            formula_missing = 0
            if existing_col is not None:
                for r in range(2, max_row + 1):
                    expected = detail_occ.get(r)
                    cell_val = ws.cell(r, existing_col).value
                    try:
                        actual = _parse_occurrence(
                            cell_val,
                            f"sheet '{ws.title}'!{get_column_letter(existing_col)}{r}",
                        )
                    except MissingDataError:
                        actual = "INVALID"
                    if actual != expected:
                        mismatches.append((r, actual, expected))
                for r in detail_occ:
                    fval = ws_f.cell(r, existing_col).value
                    if not (
                        isinstance(fval, str)
                        and fval.startswith("=")
                        and "SUMPRODUCT" in fval
                    ):
                        formula_missing += 1
            sheets.append(
                {
                    "sheet": label,
                    "target_col": target_col,
                    "header_letter": get_column_letter(target_col),
                    "existing_col": existing_col,
                    "max_row": max_row,
                    "detail_rows": len(detail_occ),
                    "max_occurrence": max(detail_occ.values(), default=0),
                    "duplicate_rows": sum(1 for v in detail_occ.values() if v > 1),
                    "occurrence_counts": {
                        str(k): sum(1 for v in detail_occ.values() if v == k)
                        for k in range(1, max(detail_occ.values(), default=0) + 1)
                    },
                    "rows": sorted(detail_occ.items()),
                    "formula_rows": formula_rows,
                    "existing_mismatches": mismatches[:10],
                    "existing_mismatch_count": len(mismatches),
                    "existing_formula_missing": formula_missing,
                    "already_annotated": (
                        existing_col is not None
                        and not mismatches
                        and formula_missing == 0
                    ),
                }
            )
        return {
            "raw_path": str(raw_path),
            "sheets": sheets,
            "all_already_annotated": all(s["already_annotated"] for s in sheets),
        }
    finally:
        wb_v.close()
        wb_f.close()


def _backup_raw(raw_path: Path, backup_dir: Path) -> Path:
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    dest = backup_dir / f"{raw_path.stem}_pre_annotation_{stamp}{raw_path.suffix}"
    counter = 1
    while dest.exists():
        dest = (
            backup_dir
            / f"{raw_path.stem}_pre_annotation_{stamp}_{counter}{raw_path.suffix}"
        )
        counter += 1
    shutil.copy2(raw_path, dest)
    return dest


def _com_annotate_worker(
    path: str, sheets: list[dict[str, Any]], result: dict[str, Any]
) -> None:
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        app = None
        wb = None
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            try:
                import win32process

                result["excel_pid"] = int(
                    win32process.GetWindowThreadProcessId(app.Hwnd)[1]
                )
            except Exception:
                result["excel_pid"] = None
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            app.EnableEvents = False
            wb = app.Workbooks.Open(
                os.path.abspath(path), UpdateLinks=0, ReadOnly=False, Notify=False
            )
            for plan in sheets:
                ws = wb.Worksheets(plan["sheet"])
                col = int(plan["target_col"])
                formula_by_row = {
                    int(r): str(formula) for r, formula in plan["formula_rows"]
                }
                ws.Cells(1, col).Value = "Occurrence"
                ws.Cells(1, col).Font.Bold = True
                for r in range(2, int(plan["max_row"]) + 1):
                    formula = formula_by_row.get(r)
                    if formula is None:
                        if plan.get("existing_col") is not None:
                            ws.Cells(r, col).ClearContents()
                    else:
                        ws.Cells(r, col).Formula = formula
            app.CalculateFullRebuild()
            wb.Save()
            wb.Close(False)
            wb = None
        finally:
            if wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        result["ok"] = True
    except Exception as exc:  # noqa: BLE001 - propagate through result box
        result["error"] = f"{type(exc).__name__}: {exc}"


def _annotate_with_excel(
    path: Path, sheets: list[dict[str, Any]], timeout_s: int = 180
) -> float:
    started = time.time()
    result: dict[str, Any] = {}
    worker = threading.Thread(
        target=_com_annotate_worker, args=(str(path), sheets, result), daemon=True
    )
    worker.start()
    worker.join(timeout_s)
    if worker.is_alive():
        _kill_process_tree(result.get("excel_pid"))
        raise MissingDataError(
            what="Excel COM annotation timed out",
            where=str(path),
            why=f"Excel did not finish within {timeout_s}s; worker Excel process was terminated.",
            fix_hint="Close any Excel dialog, verify the workbook is not locked, then re-run.",
        )
    if not result.get("ok"):
        raise MissingDataError(
            what="Excel COM annotation failed",
            where=str(path),
            why=result.get("error", "Unknown COM error"),
            fix_hint="Ensure Excel is installed and the raw workbook is not open/locked, then re-run.",
        )
    return time.time() - started


def _same_raw_cell(left: Any, right: Any, tol: float = 0.01) -> bool:
    if isinstance(left, bool) or isinstance(right, bool):
        return left == right
    if isinstance(left, (int, float, Decimal)) and isinstance(
        right, (int, float, Decimal)
    ):
        return abs(float(left) - float(right)) <= tol
    return left == right


def _compare_raw_backup(
    backup_path: Path,
    raw_path: Path,
    target_cols: dict[str, int],
) -> list[str]:
    """Compare original raw cells (formula + cached) against backup, skipping new Occurrence columns."""
    wb_b_f = openpyxl.load_workbook(backup_path, data_only=False, read_only=False)
    wb_b_v = openpyxl.load_workbook(backup_path, data_only=True, read_only=False)
    wb_r_f = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    wb_r_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    diffs: list[str] = []
    try:
        if wb_b_f.sheetnames != wb_r_f.sheetnames:
            return [f"sheetnames backup={wb_b_f.sheetnames} raw={wb_r_f.sheetnames}"]
        for sheet in wb_b_f.sheetnames:
            bws_f, bws_v = wb_b_f[sheet], wb_b_v[sheet]
            rws_f, rws_v = wb_r_f[sheet], wb_r_v[sheet]
            skip_col = target_cols.get(sheet)
            max_row, max_col = bws_f.max_row, bws_f.max_column
            for r in range(1, max_row + 1):
                for c in range(1, max_col + 1):
                    if skip_col is not None and c == skip_col:
                        continue
                    bf = bws_f.cell(r, c).value
                    rf = rws_f.cell(r, c).value
                    if not _same_raw_cell(bf, rf, tol=0.005):
                        diffs.append(f"{sheet}!{get_column_letter(c)}{r}:formula")
                        if len(diffs) >= 20:
                            return diffs
                    bv = bws_v.cell(r, c).value
                    rv = rws_v.cell(r, c).value
                    if not _same_raw_cell(bv, rv, tol=0.01):
                        diffs.append(f"{sheet}!{get_column_letter(c)}{r}:cached")
                        if len(diffs) >= 20:
                            return diffs
            for r in range(1, rws_f.max_row + 1):
                for c in range(1, rws_f.max_column + 1):
                    if r <= max_row and c <= max_col:
                        continue
                    if skip_col is not None and c == skip_col:
                        continue
                    value = rws_f.cell(r, c).value
                    if value not in (None, ""):
                        diffs.append(
                            f"{sheet}!{get_column_letter(c)}{r}:unexpected_extra"
                        )
                        if len(diffs) >= 20:
                            return diffs
        return diffs
    finally:
        wb_b_f.close()
        wb_b_v.close()
        wb_r_f.close()
        wb_r_v.close()


def _verify_raw_annotation(
    backup_path: Path, raw_path: Path, sheets: list[dict[str, Any]]
) -> dict[str, Any]:
    target_cols = {str(s["sheet"]): int(s["target_col"]) for s in sheets}
    diffs = _compare_raw_backup(backup_path, raw_path, target_cols)
    if diffs:
        raise MissingDataError(
            what="Raw workbook changed outside the Occurrence column",
            where=f"{raw_path} vs backup {backup_path}",
            why=f"Unexpected differences: {diffs[:8]}",
            fix_hint="Restore the raw backup and investigate the annotation script.",
        )
    wb_f = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    wb_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    try:
        checks: dict[str, Any] = {}
        for plan in sheets:
            sheet = str(plan["sheet"])
            col = int(plan["target_col"])
            ws_f = wb_f[sheet]
            ws_v = wb_v[sheet]
            header = ws_f.cell(1, col).value
            if header != "Occurrence":
                raise MissingDataError(
                    what=f"Occurrence header missing in raw {sheet}",
                    where=f"sheet '{sheet}'!{get_column_letter(col)}1",
                    why=f"Header={header!r}.",
                    fix_hint="Re-run the raw annotation script.",
                )
            occ_by_row = {int(r): int(v) for r, v in plan["rows"]}
            bad: list[tuple[int, Any, Any]] = []
            formula_bad: list[int] = []
            for r in range(2, int(plan["max_row"]) + 1):
                expected = occ_by_row.get(r)
                fval = ws_f.cell(r, col).value
                if expected is None:
                    if fval not in (None, ""):
                        formula_bad.append(r)
                elif not (
                    isinstance(fval, str)
                    and fval.startswith("=")
                    and "SUMPRODUCT" in fval
                ):
                    formula_bad.append(r)
                try:
                    actual = _parse_occurrence(
                        ws_v.cell(r, col).value,
                        f"sheet '{sheet}'!{get_column_letter(col)}{r}",
                    )
                except MissingDataError:
                    actual = f"INVALID:{ws_v.cell(r, col).value!r}"
                if actual != expected:
                    bad.append((r, actual, expected))
            if bad:
                raise MissingDataError(
                    what=f"Occurrence verification failed in raw {sheet}",
                    where=f"sheet '{sheet}' column {get_column_letter(col)}",
                    why=f"Mismatches: {bad[:8]}",
                    fix_hint="Re-run the raw annotation script and verify raw values.",
                )
            if formula_bad:
                raise MissingDataError(
                    what=f"Occurrence formula missing/invalid in raw {sheet}",
                    where=f"sheet '{sheet}' column {get_column_letter(col)}",
                    why=f"Non-formula or unexpected cells at rows: {formula_bad[:8]}",
                    fix_hint="Re-run the raw annotation script to write Occurrence formulas.",
                )
            if sheet == "GP":
                _extract_gp(ws_v, require_occurrence=True)
            else:
                _extract_sales(ws_v, require_occurrence=True)
            checks[sheet] = {
                "column": get_column_letter(col),
                "detail_rows": int(plan["detail_rows"]),
                "max_occurrence": int(plan["max_occurrence"]),
                "duplicate_rows": int(plan["duplicate_rows"]),
            }
        return checks
    finally:
        wb_f.close()
        wb_v.close()


def _validate_legacy_raw_columns(raw_path: Path) -> None:
    """Fail before flatten if legacy GP/Sales contain unknown/non-empty dropped columns."""
    wb = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    try:
        for sheet_name, expected_headers in (
            ("GP", GP_HEADERS),
            ("Sales by cust", SALES_HEADERS),
        ):
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            if (
                ws.max_column == len(expected_headers)
                and [ws.cell(1, c).value for c in range(1, len(expected_headers) + 1)]
                == expected_headers
            ):
                continue
            hdr = {
                _norm_text(ws.cell(1, c).value): c
                for c in range(1, ws.max_column + 1)
                if ws.cell(1, c).value not in (None, "")
            }
            if sheet_name == "GP":
                retained = {2} | {
                    hdr[k]
                    for k in (
                        "type",
                        "date",
                        "num",
                        "memo",
                        "account",
                        "split",
                        "debit",
                        "credit",
                        "balance",
                    )
                    if k in hdr
                }
                clr_col = hdr.get("clr")
                occ_col = hdr.get("occurrence")
            else:
                retained = {2} | {
                    hdr[k]
                    for k in (
                        "type",
                        "date",
                        "num",
                        "memo",
                        "name",
                        "item",
                        "qty",
                        "u/m",
                        "sales price",
                        "amount",
                        "balance",
                    )
                    if k in hdr
                }
                clr_col = hdr.get("cogs")
                occ_col = hdr.get("occurrence")
            allowed = set(retained)
            if clr_col is not None:
                for r in range(2, ws.max_row + 1):
                    val = ws.cell(r, clr_col).value
                    if val in (None, ""):
                        continue
                    if (
                        sheet_name == "Sales by cust"
                        and isinstance(val, str)
                        and val.startswith("=SUMIFS(")
                    ):
                        continue
                    raise MissingDataError(
                        what=f"Non-empty legacy dropped column in raw {sheet_name}",
                        where=f"sheet '{sheet_name}'!{get_column_letter(clr_col)}{r}",
                        why=f"Dropped column contains value {val!r}.",
                        fix_hint="Move or remove user data in dropped columns before flattening raw.",
                    )
                allowed.add(clr_col)
            if occ_col is not None:
                for r in range(2, ws.max_row + 1):
                    val = ws.cell(r, occ_col).value
                    if val in (None, ""):
                        continue
                    if not (
                        isinstance(val, str)
                        and val.startswith("=")
                        and "SUMPRODUCT" in val
                    ):
                        raise MissingDataError(
                            what=f"Unexpected content in raw {sheet_name} Occurrence column",
                            where=f"sheet '{sheet_name}'!{get_column_letter(occ_col)}{r}",
                            why=f"Expected SUMPRODUCT formula or blank, got {val!r}.",
                            fix_hint="Remove unexpected Occurrence values before flattening raw.",
                        )
                allowed.add(occ_col)
            scratch_cols = {27, 28, 29, 30} if sheet_name == "Sales by cust" else set()
            for c in range(1, ws.max_column + 1):
                if c in allowed:
                    continue
                nonempty = [
                    (r, ws.cell(r, c).value)
                    for r in range(1, ws.max_row + 1)
                    if ws.cell(r, c).value not in (None, "")
                ]
                if not nonempty:
                    continue
                header = ws.cell(1, c).value
                vals = [v for r, v in nonempty if r >= 2]
                # Known legacy helper formulas (key helpers) / total cell / scratch columns
                if (
                    c == 1
                    and all(str(v).strip().casefold() == "total" for v in vals)
                    and header in (None, "")
                ):
                    continue
                if all(
                    isinstance(v, str) and v.startswith("=") and "&" in v for v in vals
                ) and header in (None, "", "Key", "key", "Helper", "helper"):
                    continue
                if (
                    sheet_name == "Sales by cust"
                    and c in scratch_cols
                    and header in (None, "")
                ):
                    continue
                raise MissingDataError(
                    what=f"Unknown or non-empty dropped column in raw {sheet_name}",
                    where=f"sheet '{sheet_name}' column {get_column_letter(c)}",
                    why=f"Header={header!r}, nonempty cells={len(vals)}.",
                    fix_hint="Move or remove user data in dropped columns before flattening raw.",
                )
    finally:
        wb.close()


def _build_flattened_raw_workbook(
    raw_path: Path,
    gp_rows: list[dict[str, Any]],
    sales_rows: list[dict[str, Any]],
) -> openpyxl.Workbook:
    wb = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    _write_gp_sheet(wb, gp_rows)
    _write_sales_sheet(wb, sales_rows, gp_last_row=1 + len(gp_rows))
    return wb


def _extract_flatten_plan(raw_path: Path) -> dict[str, Any]:
    _validate_legacy_raw_columns(raw_path)
    wb_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    try:
        gp_ws = _find_sheet(wb_v, ["GP"], required=True)
        sales_ws = _find_sheet(wb_v, ["Sales by cust"], required=True)
        gp_data = _extract_gp(gp_ws, ignore_occurrence=True)
        sales_data = _extract_sales(sales_ws, ignore_occurrence=True)
        gp_rows = gp_data["rows"]
        sales_rows = sales_data["rows"]
        alloc = _resolve_cogs(sales_rows, gp_data["cogs_by_base_key"])
        if alloc["unmatched_cogs_keys"]:
            raise MissingDataError(
                what="GP COGS keys without matching Sales rows before flatten",
                where=str(raw_path),
                why=f"{len(alloc['unmatched_cogs_keys'])} unmatched COGS keys.",
                fix_hint="Reconcile GP / Sales by cust before flattening raw.",
            )
        return {
            "gp_rows": gp_rows,
            "sales_rows": sales_rows,
            "gp_data": gp_data,
            "sales_data": sales_data,
            "alloc": alloc,
        }
    finally:
        wb_v.close()


def _flattened_raw_summary(raw_path: Path, plan_data: dict[str, Any]) -> dict[str, Any]:
    gp_rows = plan_data["gp_rows"]
    sales_rows = plan_data["sales_rows"]
    return {
        "raw_path": str(raw_path),
        "gp_rows": len(gp_rows),
        "sales_rows": len(sales_rows),
        "gp_columns": 12,
        "sales_columns": 16,
        "gp_cogs_lines": plan_data["gp_data"]["cogs_lines"],
        "cogs_total": str(plan_data["gp_data"]["cogs_total"]),
        "sales_amount_total": str(plan_data["alloc"]["sales_amount_total"]),
        "sales_cogs_total": str(plan_data["alloc"]["sales_cogs_total"]),
    }


def _verify_flattened_raw(
    backup_path: Path,
    new_path: Path,
    plan_data: dict[str, Any],
) -> dict[str, Any]:
    old_gp = plan_data["gp_rows"]
    old_sales = plan_data["sales_rows"]
    wb_b_f = openpyxl.load_workbook(backup_path, data_only=False, read_only=False)
    wb_b_v = openpyxl.load_workbook(backup_path, data_only=True, read_only=False)
    wb_n_f = openpyxl.load_workbook(new_path, data_only=False, read_only=False)
    wb_n_v = openpyxl.load_workbook(new_path, data_only=True, read_only=False)
    try:
        if wb_b_f.sheetnames != wb_n_f.sheetnames:
            raise MissingDataError(
                what="Raw sheet list changed during flatten",
                where=str(new_path),
                why=f"backup={wb_b_f.sheetnames} new={wb_n_f.sheetnames}",
                fix_hint="Restore raw backup and inspect flatten script.",
            )
        # Other sheets must remain identical (formulas + cached values)
        diffs: list[str] = []
        for sheet in wb_b_f.sheetnames:
            if sheet in ("GP", "Sales by cust"):
                continue
            bws_f, bws_v = wb_b_f[sheet], wb_b_v[sheet]
            nws_f, nws_v = wb_n_f[sheet], wb_n_v[sheet]
            if (bws_f.max_row, bws_f.max_column) != (
                nws_f.max_row,
                nws_f.max_column,
            ):
                diffs.append(
                    f"{sheet}:dims {bws_f.max_row}x{bws_f.max_column}->{nws_f.max_row}x{nws_f.max_column}"
                )
            for r in range(1, bws_f.max_row + 1):
                for c in range(1, bws_f.max_column + 1):
                    if not _same_raw_cell(
                        bws_f.cell(r, c).value, nws_f.cell(r, c).value, tol=0.005
                    ):
                        diffs.append(f"{sheet}!{get_column_letter(c)}{r}:formula")
                    if not _same_raw_cell(
                        bws_v.cell(r, c).value, nws_v.cell(r, c).value, tol=0.01
                    ):
                        diffs.append(f"{sheet}!{get_column_letter(c)}{r}:cached")
                    if len(diffs) >= 20:
                        break
                if len(diffs) >= 20:
                    break
            if len(diffs) >= 20:
                break
        if diffs:
            raise MissingDataError(
                what="Raw sheets changed outside GP / Sales by cust",
                where=str(new_path),
                why=f"Diffs: {diffs[:10]}",
                fix_hint="Restore raw backup and inspect flatten script.",
            )
        # New GP / Sales layout, formulas, and detail values
        gp_ws_f, gp_ws_v = wb_n_f["GP"], wb_n_v["GP"]
        sales_ws_f, sales_ws_v = wb_n_f["Sales by cust"], wb_n_v["Sales by cust"]
        gp_headers = [gp_ws_f.cell(1, c).value for c in range(1, 13)]
        sales_headers = [sales_ws_f.cell(1, c).value for c in range(1, 17)]
        if (
            gp_headers != GP_HEADERS
            or sales_headers != SALES_HEADERS
            or gp_ws_f.max_column != 12
            or sales_ws_f.max_column != 16
            or gp_ws_f.max_row != 1 + len(old_gp)
            or sales_ws_f.max_row != 1 + len(old_sales)
        ):
            raise MissingDataError(
                what="Flattened raw layout invalid",
                where=str(new_path),
                why=(
                    f"GP {gp_ws_f.max_row}x{gp_ws_f.max_column} headers={gp_headers}; "
                    f"Sales {sales_ws_f.max_row}x{sales_ws_f.max_column} headers={sales_headers}"
                ),
                fix_hint="Restore raw backup and inspect flatten script.",
            )
        if not all(
            any(
                gp_ws_v.cell(r, c).value not in (None, "")
                for r in range(1, gp_ws_v.max_row + 1)
            )
            for c in range(1, 13)
        ) or not all(
            any(gp_ws_v.cell(r, c).value not in (None, "") for c in range(1, 13))
            for r in range(1, gp_ws_v.max_row + 1)
        ):
            raise MissingDataError(
                what="Blank row/column in flattened raw GP",
                where=str(new_path),
                why="Flattened GP must not contain fully blank rows or columns.",
                fix_hint="Inspect flatten script output.",
            )
        if not all(
            any(
                sales_ws_v.cell(r, c).value not in (None, "")
                for r in range(1, sales_ws_v.max_row + 1)
            )
            for c in range(1, 17)
        ) or not all(
            any(sales_ws_v.cell(r, c).value not in (None, "") for c in range(1, 17))
            for r in range(1, sales_ws_v.max_row + 1)
        ):
            raise MissingDataError(
                what="Blank row/column in flattened raw Sales by cust",
                where=str(new_path),
                why="Flattened Sales must not contain fully blank rows or columns.",
                fix_hint="Inspect flatten script output.",
            )
        gp_data_new = _extract_gp(gp_ws_v, require_occurrence=True)
        sales_data_new = _extract_sales(sales_ws_v, require_occurrence=True)
        if len(gp_data_new["rows"]) != len(old_gp) or len(
            sales_data_new["rows"]
        ) != len(old_sales):
            raise MissingDataError(
                what="Flattened detail row count mismatch",
                where=str(new_path),
                why=f"GP {len(gp_data_new['rows'])}/{len(old_gp)}; Sales {len(sales_data_new['rows'])}/{len(old_sales)}",
                fix_hint="Restore raw backup and inspect flatten script.",
            )
        fields_gp = [
            "name",
            "type",
            "date",
            "num",
            "memo",
            "account",
            "split",
            "debit",
            "credit",
            "balance",
            "key",
            "occ",
        ]
        fields_sales = [
            "customer",
            "type",
            "date",
            "num",
            "memo",
            "item",
            "qty",
            "uom",
            "price",
            "amount",
            "balance",
            "key",
            "occ",
        ]
        value_diffs: list[str] = []
        for i, (old, new) in enumerate(zip(old_gp, gp_data_new["rows"]), start=2):
            for f in fields_gp:
                if not _same_raw_cell(old.get(f), new.get(f), tol=0.01):
                    value_diffs.append(f"GP row {i} field {f}")
        for i, (old, new) in enumerate(zip(old_sales, sales_data_new["rows"]), start=2):
            for f in fields_sales:
                if not _same_raw_cell(old.get(f), new.get(f), tol=0.01):
                    value_diffs.append(f"Sales row {i} field {f}")
        if value_diffs:
            raise MissingDataError(
                what="Flattened raw detail values changed",
                where=str(new_path),
                why=f"Diff count={len(value_diffs)} sample={value_diffs[:8]}",
                fix_hint="Restore raw backup and inspect flatten script.",
            )
        # Verify exact formulas + cached values (Key/Occurrence/Total cost/Gross profit)
        gp_last_row = 1 + len(old_gp)
        for idx in range(2, gp_ws_f.max_row + 1):
            old = old_gp[idx - 2]
            exp_key_f = _gp_key_formula(idx)
            exp_occ_f = _occurrence_formula(
                idx,
                type_col="B",
                date_col="C",
                num_col="D",
                memo_col="E",
                account_col="F",
            )
            key_f = gp_ws_f.cell(idx, 11).value
            occ_f = gp_ws_f.cell(idx, 12).value
            cached_key = _cell_str(gp_ws_v.cell(idx, 11).value)
            cached_occ = _parse_occurrence(
                gp_ws_v.cell(idx, 12).value,
                f"sheet 'GP'!L{idx}",
            )
            if (
                key_f != exp_key_f
                or occ_f != exp_occ_f
                or cached_key != old["key"]
                or cached_occ != int(old["occ"])
            ):
                raise MissingDataError(
                    what="GP flatten formula/cached mismatch",
                    where=f"sheet 'GP' row {idx}",
                    why=(
                        f"formula K={key_f!r}/{exp_key_f!r} L={occ_f!r}/{exp_occ_f!r}; "
                        f"cached key={cached_key!r}/{old['key']!r} occ={cached_occ}/{old['occ']}"
                    ),
                    fix_hint="Re-run flatten tool.",
                )
        for idx in range(2, sales_ws_f.max_row + 1):
            old = old_sales[idx - 2]
            exp_cost_f = _sales_total_cost_formula(idx, gp_last_row)
            exp_gp_f = f"=K{idx}-M{idx}"
            exp_key_f = _sales_key_formula(idx)
            exp_occ_f = _occurrence_formula(
                idx,
                type_col="B",
                date_col="C",
                num_col="D",
                memo_col="E",
            )
            cost_f = sales_ws_f.cell(idx, 13).value
            gp_f = sales_ws_f.cell(idx, 14).value
            key_f = sales_ws_f.cell(idx, 15).value
            occ_f = sales_ws_f.cell(idx, 16).value
            cached_key = _cell_str(sales_ws_v.cell(idx, 15).value)
            cached_occ = _parse_occurrence(
                sales_ws_v.cell(idx, 16).value,
                f"sheet 'Sales by cust'!P{idx}",
            )
            cached_cost = _parse_decimal_or_none(sales_ws_v.cell(idx, 13).value)
            cached_gp = _parse_decimal_or_none(sales_ws_v.cell(idx, 14).value)
            exp_cost = _to_decimal(old["total_cost"])
            exp_gp = _to_decimal(old["gross_profit"])
            if (
                cost_f != exp_cost_f
                or gp_f != exp_gp_f
                or key_f != exp_key_f
                or occ_f != exp_occ_f
                or cached_key != old["key"]
                or cached_occ != int(old["occ"])
                or cached_cost is None
                or abs(cached_cost - exp_cost) > MONEY_TOL
                or cached_gp is None
                or abs(cached_gp - exp_gp) > MONEY_TOL
            ):
                raise MissingDataError(
                    what="Sales flatten formula/cached mismatch",
                    where=f"sheet 'Sales by cust' row {idx}",
                    why=(
                        f"formula M={cost_f!r}/{exp_cost_f!r} N={gp_f!r}/{exp_gp_f!r} "
                        f"O={key_f!r}/{exp_key_f!r} P={occ_f!r}/{exp_occ_f!r}; "
                        f"cached key={cached_key!r}/{old['key']!r} occ={cached_occ}/{old['occ']} "
                        f"cost={cached_cost}/{exp_cost} gp={cached_gp}/{exp_gp}"
                    ),
                    fix_hint="Re-run flatten tool.",
                )
        # No Excel formula error strings
        errors = _scan_formula_errors(wb_n_v)
        if errors:
            raise MissingDataError(
                what="Formula errors after raw flatten",
                where=str(new_path),
                why=f"errors={errors[:8]}",
                fix_hint="Restore raw backup and inspect flatten tool.",
            )
        return {
            "gp_rows": len(gp_data_new["rows"]),
            "sales_rows": len(sales_data_new["rows"]),
            "other_sheets_unchanged": True,
            "formulas_and_cached_values": True,
        }
    finally:
        wb_b_f.close()
        wb_b_v.close()
        wb_n_f.close()
        wb_n_v.close()


def _verify_flat_raw_integrity(raw_path: Path) -> dict[str, Any]:
    """Verify an already-flattened raw workbook: layout, formulas, cached values, detail data."""
    wb_f = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    wb_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    try:
        gp_ws_f, gp_ws_v = wb_f["GP"], wb_v["GP"]
        sales_ws_f, sales_ws_v = wb_f["Sales by cust"], wb_v["Sales by cust"]
        if (
            [gp_ws_f.cell(1, c).value for c in range(1, 13)] != GP_HEADERS
            or [sales_ws_f.cell(1, c).value for c in range(1, 17)] != SALES_HEADERS
            or gp_ws_f.max_column != 12
            or sales_ws_f.max_column != 16
        ):
            raise MissingDataError(
                what="Flattened raw headers invalid",
                where=str(raw_path),
                why="GP must be 12 cols and Sales by cust 16 cols with clean headers.",
                fix_hint="Restore raw backup and re-run flatten tool.",
            )
        gp_data = _extract_gp(gp_ws_v, require_occurrence=True)
        sales_data = _extract_sales(sales_ws_v, require_occurrence=True)
        alloc = _resolve_cogs(sales_data["rows"], gp_data["cogs_by_base_key"])
        if alloc["unmatched_cogs_keys"]:
            raise MissingDataError(
                what="Flattened raw has unmatched GP COGS keys",
                where=str(raw_path),
                why=f"{len(alloc['unmatched_cogs_keys'])} unmatched keys.",
                fix_hint="Restore raw backup and re-run flatten tool.",
            )
        if gp_ws_f.max_row != 1 + len(gp_data["rows"]) or sales_ws_f.max_row != 1 + len(
            sales_data["rows"]
        ):
            raise MissingDataError(
                what="Flattened raw has extra/blank rows",
                where=str(raw_path),
                why=f"GP rows={gp_ws_f.max_row} details={len(gp_data['rows'])}; Sales rows={sales_ws_f.max_row} details={len(sales_data['rows'])}",
                fix_hint="Restore raw backup and re-run flatten tool.",
            )
        gp_last_row = 1 + len(gp_data["rows"])
        for i, row in enumerate(gp_data["rows"], start=2):
            exp_key_f = _gp_key_formula(i)
            exp_occ_f = _occurrence_formula(
                i,
                type_col="B",
                date_col="C",
                num_col="D",
                memo_col="E",
                account_col="F",
            )
            if (
                gp_ws_f.cell(i, 11).value != exp_key_f
                or gp_ws_f.cell(i, 12).value != exp_occ_f
                or _cell_str(gp_ws_v.cell(i, 11).value) != row["key"]
                or _parse_occurrence(gp_ws_v.cell(i, 12).value, f"GP!L{i}")
                != int(row["occ"])
            ):
                raise MissingDataError(
                    what="Flattened raw GP formula/cached mismatch",
                    where=f"sheet 'GP' row {i}",
                    why=f"key={gp_ws_v.cell(i, 11).value!r} expected={row['key']!r}",
                    fix_hint="Restore raw backup and re-run flatten tool.",
                )
        for i, row in enumerate(sales_data["rows"], start=2):
            exp_cost_f = _sales_total_cost_formula(i, gp_last_row)
            exp_gp_f = f"=K{i}-M{i}"
            exp_key_f = _sales_key_formula(i)
            exp_occ_f = _occurrence_formula(
                i,
                type_col="B",
                date_col="C",
                num_col="D",
                memo_col="E",
            )
            cached_cost = _parse_decimal_or_none(sales_ws_v.cell(i, 13).value)
            cached_gp = _parse_decimal_or_none(sales_ws_v.cell(i, 14).value)
            exp_cost = _to_decimal(row["total_cost"])
            exp_gp = _to_decimal(row["gross_profit"])
            if (
                sales_ws_f.cell(i, 13).value != exp_cost_f
                or sales_ws_f.cell(i, 14).value != exp_gp_f
                or sales_ws_f.cell(i, 15).value != exp_key_f
                or sales_ws_f.cell(i, 16).value != exp_occ_f
                or _cell_str(sales_ws_v.cell(i, 15).value) != row["key"]
                or _parse_occurrence(sales_ws_v.cell(i, 16).value, f"Sales!P{i}")
                != int(row["occ"])
                or cached_cost is None
                or abs(cached_cost - exp_cost) > MONEY_TOL
                or cached_gp is None
                or abs(cached_gp - exp_gp) > MONEY_TOL
            ):
                raise MissingDataError(
                    what="Flattened raw Sales formula/cached mismatch",
                    where=f"sheet 'Sales by cust' row {i}",
                    why=f"M={sales_ws_v.cell(i, 13).value!r} N={sales_ws_v.cell(i, 14).value!r} O={sales_ws_v.cell(i, 15).value!r} P={sales_ws_v.cell(i, 16).value!r}",
                    fix_hint="Restore raw backup and re-run flatten tool.",
                )
        errors = _scan_formula_errors(wb_v)
        if errors:
            raise MissingDataError(
                what="Formula errors in flattened raw",
                where=str(raw_path),
                why=f"errors={errors[:8]}",
                fix_hint="Restore raw backup and re-run flatten tool.",
            )
        return {
            "gp_rows": len(gp_data["rows"]),
            "sales_rows": len(sales_data["rows"]),
            "formulas_and_cached_values": True,
        }
    finally:
        wb_f.close()
        wb_v.close()


def _parse_decimal_or_none(value: Any) -> Decimal | None:
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    try:
        return Decimal(str(value).strip().replace(",", ""))
    except Exception:  # noqa: BLE001 - invalid numeric text
        return None


def flatten_raw_gp_sales(
    raw_path: Path,
    backup_dir: Path,
    *,
    dry_run: bool = False,
    timeout_s: int = 180,
) -> dict[str, Any]:
    """Flatten raw GP / Sales by cust to clean 12/16-col schema with Excel formulas."""
    raw_path = Path(raw_path).resolve()
    backup_dir = Path(backup_dir).resolve()
    if not raw_path.is_file():
        raise MissingDataError(
            what=f"Raw workbook not found: {raw_path}",
            where=str(raw_path),
            why="Cannot flatten a missing raw workbook.",
            fix_hint="Verify --raw path.",
        )
    lock_paths = _raw_lock_candidates(raw_path)
    if lock_paths:
        raise MissingDataError(
            what="Raw workbook appears to be open in Excel",
            where=str(lock_paths[0]),
            why="Excel lock file exists next to the raw workbook.",
            fix_hint="Close the raw workbook in Excel, then re-run.",
        )
    wb_check = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    try:
        already = (
            [wb_check["GP"].cell(1, c).value for c in range(1, 13)] == GP_HEADERS
            and [wb_check["Sales by cust"].cell(1, c).value for c in range(1, 17)]
            == SALES_HEADERS
            and wb_check["GP"].max_column == 12
            and wb_check["Sales by cust"].max_column == 16
        )
    finally:
        wb_check.close()
    if already:
        verification = _verify_flat_raw_integrity(raw_path)
        plan_data = _extract_flatten_plan(raw_path)
        summary = _flattened_raw_summary(raw_path, plan_data)
        summary["status"] = "ALREADY_FLATTENED"
        summary["raw_sha256"] = _sha256(raw_path)
        summary["verification"] = verification
        return summary
    plan_data = _extract_flatten_plan(raw_path)
    summary = _flattened_raw_summary(raw_path, plan_data)
    summary["status"] = "PLANNED"
    summary["raw_sha256_before"] = _sha256(raw_path)
    summary["backup_path"] = None
    summary["recalc_seconds"] = None
    if dry_run:
        summary["status"] = "DRY_RUN"
        return summary
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    backup_path = backup_dir / f"{raw_path.stem}_pre_flatten_{stamp}{raw_path.suffix}"
    counter = 1
    while backup_path.exists():
        backup_path = (
            backup_dir
            / f"{raw_path.stem}_pre_flatten_{stamp}_{counter}{raw_path.suffix}"
        )
        counter += 1
    shutil.copy2(raw_path, backup_path)
    staging_dir = REPO_ROOT_PATH / "tmp"
    staging_dir.mkdir(parents=True, exist_ok=True)
    tmp_path = staging_dir / f"raw_flatten_{raw_path.stem}_{stamp}.xlsx"
    wb_new = None
    try:
        wb_new = _build_flattened_raw_workbook(
            raw_path, plan_data["gp_rows"], plan_data["sales_rows"]
        )
        wb_new.save(tmp_path)
        wb_new.close()
        wb_new = None
        elapsed = recalculate_with_excel(tmp_path, timeout_s=timeout_s)
        verification = _verify_flattened_raw(backup_path, tmp_path, plan_data)
        os.replace(tmp_path, raw_path)
        tmp_path = None
        summary["status"] = "FLATTENED"
        summary["backup_path"] = str(backup_path)
        summary["recalc_seconds"] = round(elapsed, 2)
        summary["raw_sha256_after"] = _sha256(raw_path)
        summary["verification"] = verification
        return summary
    except Exception:
        if wb_new is not None:
            try:
                wb_new.close()
            except Exception:
                pass
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        # Raw is only replaced after successful verification; backup stays.
        raise


def _raw_lock_candidates(raw_path: Path) -> list[Path]:
    """Return Excel owner/lock files that may exist for this raw workbook name."""
    name = raw_path.name
    candidates: list[str] = ["~$" + name]
    if len(name) > 8:
        candidates.append("~$" + name[2:])
    found: list[Path] = []
    parent = raw_path.parent
    try:
        entries = list(parent.iterdir())
    except OSError:
        entries = []
    for entry in entries:
        if not entry.name.startswith("~$"):
            continue
        low = entry.name.casefold()
        if any(low == cand.casefold() for cand in candidates):
            found.append(entry)
    for cand in candidates:
        path = parent / cand
        if path.exists() and path not in found:
            found.append(path)
    return found


def annotate_raw_occurrence_columns(
    raw_path: Path,
    backup_dir: Path,
    *,
    dry_run: bool = False,
    force: bool = False,
    timeout_s: int = 180,
) -> dict[str, Any]:
    """Add/verify the Occurrence verification columns (GP + Sales by cust) in the raw workbook."""
    raw_path = Path(raw_path).resolve()
    backup_dir = Path(backup_dir).resolve()
    if not raw_path.is_file():
        raise MissingDataError(
            what=f"Raw workbook not found: {raw_path}",
            where=str(raw_path),
            why="Cannot annotate a missing raw workbook.",
            fix_hint="Verify --raw path.",
        )
    lock_paths = _raw_lock_candidates(raw_path)
    if lock_paths:
        raise MissingDataError(
            what="Raw workbook appears to be open in Excel",
            where=str(lock_paths[0]),
            why="Excel lock file exists next to the raw workbook.",
            fix_hint="Close the raw workbook in Excel, then re-run.",
        )
    plan = _build_raw_occurrence_plan(raw_path)
    for sheet_plan in plan["sheets"]:
        if (
            sheet_plan["existing_col"] is not None
            and not sheet_plan["already_annotated"]
            and not force
        ):
            raise MissingDataError(
                what=f"Raw {sheet_plan['sheet']} Occurrence column does not match computed values",
                where=(
                    f"sheet '{sheet_plan['sheet']}' column "
                    f"{sheet_plan['header_letter']}"
                ),
                why=(
                    f"Existing mismatches: {sheet_plan['existing_mismatches'][:5]}; "
                    f"non-formula cells: {sheet_plan['existing_formula_missing']}"
                ),
                fix_hint="Inspect the raw column manually or re-run with --force to overwrite it.",
            )
    summary = {
        "status": "PLANNED",
        "raw_path": str(raw_path),
        "raw_sha256_before": _sha256(raw_path),
        "backup_path": None,
        "recalc_seconds": None,
        "sheets": [
            {
                "sheet": s["sheet"],
                "column": s["header_letter"],
                "target_col": s["target_col"],
                "existing_col": s["existing_col"],
                "detail_rows": s["detail_rows"],
                "max_occurrence": s["max_occurrence"],
                "duplicate_rows": s["duplicate_rows"],
                "occurrence_counts": s["occurrence_counts"],
                "already_annotated": s["already_annotated"],
                "existing_mismatch_count": s["existing_mismatch_count"],
                "existing_formula_missing": s["existing_formula_missing"],
            }
            for s in plan["sheets"]
        ],
    }
    if dry_run:
        summary["status"] = "DRY_RUN"
        return summary
    if plan["all_already_annotated"]:
        summary["status"] = "ALREADY_ANNOTATED"
        summary["raw_sha256_after"] = summary["raw_sha256_before"]
        return summary
    backup_path = _backup_raw(raw_path, backup_dir)
    elapsed = _annotate_with_excel(raw_path, plan["sheets"], timeout_s=timeout_s)
    checks = _verify_raw_annotation(backup_path, raw_path, plan["sheets"])
    summary["status"] = "ANNOTATED"
    summary["backup_path"] = str(backup_path)
    summary["recalc_seconds"] = round(elapsed, 2)
    summary["raw_sha256_after"] = _sha256(raw_path)
    summary["verification"] = checks
    return summary


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------


def _rows_of(ws: Worksheet, max_col: int | None = None) -> list[tuple[Any, ...]]:
    cols = max_col or ws.max_column
    return [tuple(row[:cols]) for row in ws.iter_rows(values_only=True)]


def _scan_formula_errors(wb: openpyxl.Workbook) -> list[str]:
    errors: list[str] = []
    for ws in wb.worksheets:
        for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            for col_idx, value in enumerate(row, start=1):
                if isinstance(value, str) and value.strip() in EXCEL_ERRORS:
                    errors.append(
                        f"{ws.title}!{get_column_letter(col_idx)}{row_idx}={value.strip()}"
                    )
                    if len(errors) >= 20:
                        return errors
    return errors


def _find_row_label(ws: Worksheet, target: str, max_cols: int = 7) -> int | None:
    key = _norm_text(target)
    for r in range(1, ws.max_row + 1):
        label = _first_label(
            tuple(ws.cell(r, c).value for c in range(1, max_cols + 1)), max_cols
        )
        if _norm_text(label) == key:
            return r
    return None


def _same_value(left: Any, right: Any, tol: float = 0.01) -> bool:
    if isinstance(left, bool) or isinstance(right, bool):
        return left == right
    if isinstance(left, (int, float)) and isinstance(right, (int, float)):
        return abs(float(left) - float(right)) <= tol
    return left == right


def _compare_raw_sheet_to_output(
    wb_raw_f: openpyxl.Workbook,
    wb_raw_v: openpyxl.Workbook,
    wb_out_f: openpyxl.Workbook,
    wb_out_v: openpyxl.Workbook,
    raw_name: str,
    out_name: str,
) -> list[str]:
    """Compare every raw cell (formula + cached value) with the output sheet."""
    diffs: list[str] = []
    if raw_name not in wb_raw_f.sheetnames or out_name not in wb_out_f.sheetnames:
        return [f"missing sheet raw={raw_name!r} out={out_name!r}"]
    rf = list(wb_raw_f[raw_name].iter_rows(values_only=True))
    rv = list(wb_raw_v[raw_name].iter_rows(values_only=True))
    of = list(wb_out_f[out_name].iter_rows(values_only=True))
    ov = list(wb_out_v[out_name].iter_rows(values_only=True))
    raw_max_cols = wb_raw_f[raw_name].max_column
    max_rows = max(len(rf), len(of))
    for r in range(max_rows):
        row_rf = rf[r] if r < len(rf) else ()
        row_rv = rv[r] if r < len(rv) else ()
        row_of = of[r] if r < len(of) else ()
        row_ov = ov[r] if r < len(ov) else ()
        max_cols = min(max(len(row_rf), len(row_of)), raw_max_cols)
        for c in range(max_cols):
            rv_f = row_rf[c] if c < len(row_rf) else None
            rv_v = row_rv[c] if c < len(row_rv) else None
            ov_f = row_of[c] if c < len(row_of) else None
            ov_v = row_ov[c] if c < len(row_ov) else None
            if isinstance(rv_f, str) and rv_f.startswith("="):
                if ov_f != rv_f:
                    diffs.append(
                        f"{out_name}!{get_column_letter(c + 1)}{r + 1}:formula"
                    )
                elif not _same_value(ov_v, rv_v):
                    diffs.append(f"{out_name}!{get_column_letter(c + 1)}{r + 1}:cached")
            elif not _same_value(ov_v, rv_v):
                diffs.append(f"{out_name}!{get_column_letter(c + 1)}{r + 1}:value")
            if len(diffs) >= 10:
                return diffs
    return diffs


def _compare_template_sheet_to_output(
    wb_tpl_f: openpyxl.Workbook,
    wb_tpl_v: openpyxl.Workbook,
    wb_out_f: openpyxl.Workbook,
    wb_out_v: openpyxl.Workbook,
    sheet: str,
    value_max_cols: int | None = None,
    compare_formulas: bool = True,
) -> list[str]:
    """Compare output sheet against template formulas and (optionally limited cols) values."""
    diffs: list[str] = []
    if sheet not in wb_tpl_f.sheetnames or sheet not in wb_out_f.sheetnames:
        return [f"missing sheet {sheet!r}"]
    tf = list(wb_tpl_f[sheet].iter_rows(values_only=True))
    tv_rows = list(wb_tpl_v[sheet].iter_rows(values_only=True))
    of = list(wb_out_f[sheet].iter_rows(values_only=True))
    ov_rows = list(wb_out_v[sheet].iter_rows(values_only=True))
    max_rows = max(len(tf), len(of))
    for r in range(max_rows):
        row_tf = tf[r] if r < len(tf) else ()
        row_tv = tv_rows[r] if r < len(tv_rows) else ()
        row_of = of[r] if r < len(of) else ()
        row_ov = ov_rows[r] if r < len(ov_rows) else ()
        max_cols = max(len(row_tf), len(row_of))
        for c in range(max_cols):
            tf_v = row_tf[c] if c < len(row_tf) else None
            tv_v = row_tv[c] if c < len(row_tv) else None
            of_v = row_of[c] if c < len(row_of) else None
            ov_v = row_ov[c] if c < len(row_ov) else None
            if compare_formulas and isinstance(tf_v, str) and tf_v.startswith("="):
                if of_v != tf_v:
                    diffs.append(f"{sheet}!{get_column_letter(c + 1)}{r + 1}:formula")
                    if len(diffs) >= 10:
                        return diffs
            if value_max_cols is None or c < value_max_cols:
                if tv_v is None and ov_v is None:
                    continue
                if not _same_value(ov_v, tv_v):
                    diffs.append(f"{sheet}!{get_column_letter(c + 1)}{r + 1}:value")
                    if len(diffs) >= 10:
                        return diffs
    return diffs


def _validate_aging_against_raw(
    kind: str,
    wb_raw_f: openpyxl.Workbook,
    wb_raw_v: openpyxl.Workbook,
    wb_out_f: openpyxl.Workbook,
    wb_out_v: openpyxl.Workbook,
    total_row: int,
) -> list[str]:
    raw_name = f"{kind} Aging" if f"{kind} Aging" in wb_raw_f.sheetnames else kind
    if raw_name not in wb_raw_f.sheetnames or kind not in wb_out_f.sheetnames:
        return [f"missing sheet raw={raw_name!r} out={kind!r}"]
    raw_f = list(wb_raw_f[raw_name].iter_rows(values_only=True))
    raw_v = list(wb_raw_v[raw_name].iter_rows(values_only=True))
    out_f = list(wb_out_f[kind].iter_rows(values_only=True))
    out_v = list(wb_out_v[kind].iter_rows(values_only=True))
    diffs: list[str] = []
    if len(raw_f) != len(out_f):
        diffs.append(f"rows raw={len(raw_f)} out={len(out_f)}")
    col_map = (
        {c: c - 1 for c in range(4, 16)}
        if kind == "AR"
        else {c: c for c in range(3, 10)}
    )
    for r in range(1, min(len(raw_f), len(out_f)) + 1):
        rf, rv = raw_f[r - 1], raw_v[r - 1]
        of, ov = out_f[r - 1], out_v[r - 1]
        if r == 1:
            if ov[0] != "Kind" or ov[1] != "Name":
                diffs.append(f"{kind}!A1:B1")
        elif r < total_row:
            if ov[0] != kind:
                diffs.append(f"{kind}!A{r}:kind")
            expected_name = _cell_str(rv[1]) if len(rv) > 1 else ""
            if kind == "AR" and not expected_name and len(rv) > 2:
                expected_name = _cell_str(rv[2])
            if _cell_str(ov[1]) != expected_name:
                diffs.append(f"{kind}!B{r}:name")
        elif r == total_row:
            if _cell_str(ov[1]) != "TOTAL":
                diffs.append(f"{kind}!B{r}:total")
        for raw_col, dst_col in col_map.items():
            rv_f = rf[raw_col - 1] if len(rf) >= raw_col else None
            rv_v = rv[raw_col - 1] if len(rv) >= raw_col else None
            ov_f = of[dst_col - 1] if len(of) >= dst_col else None
            ov_v = ov[dst_col - 1] if len(ov) >= dst_col else None
            if isinstance(rv_f, str) and rv_f.startswith("="):
                expected_formula = _shift_formula_columns(rv_f, dst_col - raw_col)
                if ov_f != expected_formula:
                    diffs.append(f"{kind}!{get_column_letter(dst_col)}{r}:formula")
                elif not _same_value(ov_v, rv_v):
                    diffs.append(f"{kind}!{get_column_letter(dst_col)}{r}:cached")
            elif not _same_value(ov_v, rv_v):
                diffs.append(f"{kind}!{get_column_letter(dst_col)}{r}:value")
            if len(diffs) >= 10:
                return diffs
    return diffs


def _occurrence_int(value: Any) -> int | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value if value >= 1 else None
    if isinstance(value, float) and value.is_integer():
        return int(value) if value >= 1 else None
    return None


def _occurrence_column_errors(
    rows: list[tuple[Any, ...]],
    expected_rows: list[dict[str, Any]],
    *,
    occ_index: int,
    key_index: int,
    header: Any,
) -> list[tuple[int, Any, Any]]:
    errors: list[tuple[int, Any, Any]] = []
    if header != "Occurrence":
        errors.append((1, header, "Occurrence"))
    if len(rows) != len(expected_rows):
        errors.append((0, len(rows), len(expected_rows)))
    for i, r in enumerate(rows):
        occ_val = _occurrence_int(r[occ_index]) if len(r) > occ_index else None
        exp = expected_rows[i] if i < len(expected_rows) else {}
        if (
            occ_val is None
            or occ_val != exp.get("occ")
            or _cell_str(r[key_index]) != _cell_str(exp.get("key"))
        ):
            errors.append((i + 2, occ_val, exp.get("occ")))
    return errors


def _gp_total_row_errors(gp_rows: list[tuple[Any, ...]]) -> list[int]:
    """Flag true total rows only, preserving legitimate customers named 'Total ...'."""
    bad: list[int] = []
    for i, r in enumerate(gp_rows):
        name = _cell_str(r[0] if len(r) > 0 else "").strip()
        low = name.casefold()
        has_identity = any(
            _cell_str(r[c]) if len(r) > c else "" for c in (1, 2, 3, 4, 5)
        )
        if low == "total" or (low.startswith("total") and not has_identity):
            bad.append(i + 2)
    return bad


def _gp_occurrence_sequence_errors(
    gp_rows: list[tuple[Any, ...]],
) -> tuple[int, int, int]:
    groups: dict[tuple[str, str], list[int]] = defaultdict(list)
    key_bad = 0
    for r in gp_rows:
        occ_val = _occurrence_int(r[11]) if len(r) > 11 else None
        base = "|".join(_cell_str(r[c]) for c in (1, 2, 3, 4))
        account = _cell_str(r[5])
        label = (
            "Cost of Goods Sold"
            if _norm_text(account) == "cost of goods sold"
            else (account or "No Account")
        )
        groups[(base, _norm_text(label))].append(occ_val or 0)
        if _cell_str(r[10]) != f"{base}|{label}|#{occ_val}":
            key_bad += 1
    seq_bad = sum(
        1 for values in groups.values() if values != list(range(1, len(values) + 1))
    )
    return len(groups), seq_bad, key_bad


def _sales_occurrence_sequence_errors(
    sales_rows: list[tuple[Any, ...]],
) -> tuple[int, int, int]:
    groups: dict[str, list[int]] = defaultdict(list)
    key_bad = 0
    for r in sales_rows:
        occ_val = _occurrence_int(r[15]) if len(r) > 15 else None
        base = "|".join(_cell_str(r[c]) for c in (1, 2, 3, 4))
        groups[base].append(occ_val or 0)
        if _cell_str(r[14]) != f"{base}|Cost of Goods Sold|#{occ_val}":
            key_bad += 1
    seq_bad = sum(
        1 for values in groups.values() if values != list(range(1, len(values) + 1))
    )
    return len(groups), seq_bad, key_bad


def _sales_cogs_mismatches(
    gp_rows: list[tuple[Any, ...]], sales_rows: list[tuple[Any, ...]]
) -> list[str]:
    """Compare Sales costs to GP COGS using the same occurrence rules as _resolve_cogs."""
    gp_groups: dict[str, list[tuple[str, Decimal]]] = defaultdict(list)
    for r in gp_rows:
        if _norm_text(r[5]) != "cost of goods sold":
            continue
        base = "|".join(_cell_str(r[c]) for c in (1, 2, 3, 4))
        debit = _to_decimal(r[7]) if r[7] not in (None, "") else Decimal("0")
        credit = _to_decimal(r[8]) if r[8] not in (None, "") else Decimal("0")
        gp_groups[base].append((_cell_str(r[10]), debit - credit))
    sales_groups: dict[str, list[tuple[str, Decimal]]] = defaultdict(list)
    for r in sales_rows:
        base = "|".join(_cell_str(r[c]) for c in (1, 2, 3, 4))
        sales_groups[base].append((_cell_str(r[14]), _to_decimal(r[12])))
    mismatches: list[str] = []
    for base in sorted(set(gp_groups) | set(sales_groups)):
        sales = sales_groups.get(base, [])
        gp = gp_groups.get(base, [])
        if not gp:
            ok = all(abs(cost) <= MONEY_TOL for _, cost in sales)
        elif not sales:
            ok = all(abs(amount) <= MONEY_TOL for _, amount in gp)
        elif len(sales) == len(gp):
            ok = all(
                skey == gkey and abs(scost - gamount) <= MONEY_TOL
                for (skey, scost), (gkey, gamount) in zip(sales, gp)
            )
        else:
            ok = False
        if not ok:
            mismatches.append(base)
    return mismatches


def validate_output(
    out_path: Path,
    period: str,
    raw_stats: dict[str, Any],
    template_path: Path,
    require_cached: bool = True,
) -> list[dict[str, Any]]:
    """Run structural + raw/template-anchored numeric validation gates."""
    year, month = parse_period(period)
    checks: list[dict[str, Any]] = []

    def _add(name: str, ok: bool, detail: str) -> None:
        checks.append(
            {"name": name, "status": "PASS" if ok else "FAIL", "detail": detail}
        )
        if not ok:
            raise MissingDataError(
                what=f"Conversion gate failed: {name}",
                where=str(out_path),
                why=detail,
                fix_hint="Inspect the staged workbook and converter logs; do not promote.",
            )

    wb_v = openpyxl.load_workbook(out_path, data_only=True, read_only=False)
    wb_f = openpyxl.load_workbook(out_path, data_only=False, read_only=False)
    raw_path = Path(raw_stats["raw_path"])
    wb_raw_f = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    wb_raw_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    wb_tpl_f = openpyxl.load_workbook(template_path, data_only=False, read_only=False)
    wb_tpl_v = openpyxl.load_workbook(template_path, data_only=True, read_only=False)
    try:
        # Exact sheet set
        ytd_sheet = raw_stats["ytd_sheet"]
        required = set(CANONICAL_SHEET_ORDER) | {ytd_sheet}
        actual_sheets = set(wb_v.sheetnames)
        missing = sorted(required - actual_sheets)
        extra = sorted(actual_sheets - required)
        _add(
            "sheets.exact",
            not missing and not extra and len(wb_v.sheetnames) == len(required),
            f"sheets={len(wb_v.sheetnames)} missing={missing} extra={extra}",
        )

        # Zero formula errors
        formula_errors = _scan_formula_errors(wb_v)
        _add("formulas.zero_errors", not formula_errors, f"errors={formula_errors[:5]}")

        # Raw-derived sheets must match raw exactly (values + formulas; PL/BS helpers ignored)
        raw_sheet_checks = [
            ("PL", "PL"),
            ("BS", "BS"),
            ("INV", "INV"),
            ("Inventory adjust", "Inventory adjust"),
            (ytd_sheet, ytd_sheet),
        ]
        raw_diffs_total: list[str] = []
        for raw_name, out_name in raw_sheet_checks:
            if raw_name not in wb_raw_f.sheetnames:
                if out_name == "Inventory adjust" and out_name not in wb_v.sheetnames:
                    continue
                raw_diffs_total.extend([f"missing raw sheet {raw_name}"])
                continue
            diffs = _compare_raw_sheet_to_output(
                wb_raw_f, wb_raw_v, wb_f, wb_v, raw_name, out_name
            )
            raw_diffs_total.extend(diffs[:3])
        _add(
            "sheets.raw_derived_unchanged",
            not raw_diffs_total,
            f"diffs={raw_diffs_total[:8]}",
        )

        # Template historical sheets unchanged
        tpl_diffs: list[str] = []
        for sheet in ("DOAU 2025", "004-DOAU-2025"):
            tpl_diffs.extend(
                _compare_template_sheet_to_output(
                    wb_tpl_f, wb_tpl_v, wb_f, wb_v, sheet
                )[:3]
            )
        tpl_diffs.extend(
            _compare_template_sheet_to_output(
                wb_tpl_f,
                wb_tpl_v,
                wb_f,
                wb_v,
                "004-DOAU",
                value_max_cols=14,
                compare_formulas=True,
            )[:5]
        )
        _add(
            "sheets.template_history_unchanged",
            not tpl_diffs,
            f"diffs={tpl_diffs[:8]}",
        )

        # GP clean layout (12 cols)
        gp_ws = wb_v["GP"]
        gp_ws_f = wb_f["GP"]
        gp_headers = [gp_ws_f.cell(1, c).value for c in range(1, 13)]
        gp_rows = [r for r in _rows_of(gp_ws, 12)[1:] if r[0] not in (None, "")]
        expected_gp = len(raw_stats["gp"]["rows"])
        gp_cols_nonempty = all(
            any(
                gp_ws.cell(r, c).value not in (None, "")
                for r in range(1, gp_ws.max_row + 1)
            )
            for c in range(1, 13)
        )
        gp_no_blank_rows = all(
            any(gp_ws.cell(r, c).value not in (None, "") for c in range(1, 13))
            for r in range(1, gp_ws.max_row + 1)
        )
        _add(
            "gp.layout_clean",
            gp_headers == GP_HEADERS
            and gp_ws.max_column == 12
            and gp_ws.max_row == expected_gp + 1
            and gp_cols_nonempty
            and gp_no_blank_rows,
            f"headers_ok={gp_headers == GP_HEADERS} cols={gp_ws.max_column} rows={gp_ws.max_row} no_blank_cols={gp_cols_nonempty} no_blank_rows={gp_no_blank_rows}",
        )
        _add(
            "gp.row_count",
            len(gp_rows) == expected_gp,
            f"gp detail rows={len(gp_rows)} expected={expected_gp}",
        )
        total_bad = _gp_total_row_errors(gp_rows)
        _add("gp.no_total_rows", not total_bad, f"bad rows={total_bad[:5]}")
        gp_keys = [r[10] for r in gp_rows]
        _add(
            "gp.keys_unique",
            all(gp_keys) and len(set(gp_keys)) == len(gp_keys),
            f"rows={len(gp_keys)} unique={len(set(gp_keys))}",
        )
        gp_cogs = Decimal("0")
        gp_cogs_count = 0
        cogs_credit_bad: list[int] = []
        for i, r in enumerate(gp_rows):
            debit = _to_decimal(r[7]) if r[7] not in (None, "") else Decimal("0")
            credit = _to_decimal(r[8]) if r[8] not in (None, "") else Decimal("0")
            if _norm_text(r[5]) == "cost of goods sold":
                gp_cogs += debit - credit
                gp_cogs_count += 1
                if abs(credit) > MONEY_TOL:
                    cogs_credit_bad.append(i + 2)
        _add(
            "gp.cogs_credit_zero",
            not cogs_credit_bad,
            f"nonzero_credit_rows={cogs_credit_bad[:5]}",
        )
        _add(
            "gp.cogs_line_count",
            gp_cogs_count == raw_stats["gp"]["cogs_lines"],
            f"cogs_lines={gp_cogs_count} expected={raw_stats['gp']['cogs_lines']}",
        )
        _add(
            "gp.cogs_total",
            abs(gp_cogs - raw_stats["gp"]["cogs_total"]) <= MONEY_TOL,
            f"gp cogs={gp_cogs} expected={raw_stats['gp']['cogs_total']}",
        )

        # Sales by cust clean layout (16 cols)
        sales_ws = wb_v["Sales by cust"]
        sales_ws_f = wb_f["Sales by cust"]
        sales_headers = [sales_ws_f.cell(1, c).value for c in range(1, 17)]
        sales_rows = [r for r in _rows_of(sales_ws, 16)[1:] if r[5] not in (None, "")]
        expected_sales = raw_stats["sales"]["rows"]
        sales_cols_nonempty = all(
            any(
                sales_ws.cell(r, c).value not in (None, "")
                for r in range(1, sales_ws.max_row + 1)
            )
            for c in range(1, 17)
        )
        sales_no_blank_rows = all(
            any(sales_ws.cell(r, c).value not in (None, "") for c in range(1, 17))
            for r in range(1, sales_ws.max_row + 1)
        )
        _add(
            "sales.layout_clean",
            sales_headers == SALES_HEADERS
            and sales_ws.max_column == 16
            and sales_ws.max_row == expected_sales + 1
            and sales_cols_nonempty
            and sales_no_blank_rows,
            f"headers_ok={sales_headers == SALES_HEADERS} cols={sales_ws.max_column} rows={sales_ws.max_row} no_blank_cols={sales_cols_nonempty} no_blank_rows={sales_no_blank_rows}",
        )
        _add(
            "sales.row_count",
            len(sales_rows) == expected_sales,
            f"sales rows={len(sales_rows)} expected={expected_sales}",
        )
        sales_amount = sum((_to_decimal(r[10]) for r in sales_rows), Decimal("0"))
        sales_cost = sum((_to_decimal(r[12]) for r in sales_rows), Decimal("0"))
        sales_gp = sum((_to_decimal(r[13]) for r in sales_rows), Decimal("0"))
        exp_amount = raw_stats["sales"]["amount_total"]
        exp_cogs = raw_stats["gp"]["cogs_total"]
        exp_gp = exp_amount - exp_cogs
        _add(
            "sales.amount_total",
            abs(sales_amount - exp_amount) <= MONEY_TOL,
            f"sum Amount={sales_amount} expected={exp_amount}",
        )
        _add(
            "sales.cogs_total",
            abs(sales_cost - exp_cogs) <= MONEY_TOL,
            f"sum Total cost={sales_cost} expected={exp_cogs}",
        )
        _add(
            "sales.gross_profit_total",
            abs(sales_gp - exp_gp) <= MONEY_TOL,
            f"sum Gross profit={sales_gp} expected={exp_gp}",
        )
        missing_keys = [i + 2 for i, r in enumerate(sales_rows) if not r[14]]
        _add(
            "sales.keys_present",
            not missing_keys,
            f"missing keys rows={missing_keys[:5]}",
        )
        sales_keys = [r[14] for r in sales_rows]
        _add(
            "sales.keys_unique",
            all(sales_keys) and len(set(sales_keys)) == len(sales_keys),
            f"rows={len(sales_keys)} unique={len(set(sales_keys))}",
        )
        cogs_mismatch = _sales_cogs_mismatches(gp_rows, sales_rows)
        _add(
            "sales.cogs_by_key",
            not cogs_mismatch,
            f"mismatched bases={len(cogs_mismatch)}",
        )

        # Occurrence verification column: GP L (index 11) + Sales P (index 15)
        gp_expected = raw_stats["gp"]["rows"]
        gp_occ_bad = _occurrence_column_errors(
            gp_rows,
            gp_expected,
            occ_index=11,
            key_index=10,
            header=gp_ws_f.cell(1, 12).value,
        )
        _add(
            "gp.occurrence_column",
            not gp_occ_bad,
            f"mismatches={gp_occ_bad[:5]}",
        )
        gp_rows_f = [r for r in _rows_of(gp_ws_f, 12)[1:] if r[0] not in (None, "")]
        gp_formula_errs = {
            i + 2: _gp_formula_errors(i + 2, r) for i, r in enumerate(gp_rows_f)
        }
        gp_formula_bad = [
            row for row, errs in gp_formula_errs.items() if "occurrence" in errs
        ]
        gp_key_formula_bad = [
            row for row, errs in gp_formula_errs.items() if "key" in errs
        ]
        _add(
            "gp.occurrence_formula",
            len(gp_rows_f) == len(gp_rows) and not gp_formula_bad,
            f"non_formula_rows={gp_formula_bad[:5]}",
        )
        _add(
            "gp.key_formula",
            len(gp_rows_f) == len(gp_rows) and not gp_key_formula_bad,
            f"non_formula_rows={gp_key_formula_bad[:5]}",
        )
        gp_groups_n, gp_seq_bad, gp_occ_key_bad = _gp_occurrence_sequence_errors(
            gp_rows
        )
        _add(
            "gp.occurrence_sequence",
            gp_seq_bad == 0 and gp_occ_key_bad == 0,
            f"groups={gp_groups_n} bad_groups={gp_seq_bad} key_mismatch={gp_occ_key_bad}",
        )

        sales_expected = raw_stats["sales"]["rows_data"]
        sales_occ_bad = _occurrence_column_errors(
            sales_rows,
            sales_expected,
            occ_index=15,
            key_index=14,
            header=sales_ws_f.cell(1, 16).value,
        )
        _add(
            "sales.occurrence_column",
            not sales_occ_bad,
            f"mismatches={sales_occ_bad[:5]}",
        )
        sales_rows_f = [
            r for r in _rows_of(sales_ws_f, 16)[1:] if r[5] not in (None, "")
        ]
        sales_formula_errs = {
            i + 2: _sales_formula_errors(i + 2, r, len(gp_rows) + 1)
            for i, r in enumerate(sales_rows_f)
        }
        sales_formula_bad = [
            row for row, errs in sales_formula_errs.items() if "occurrence" in errs
        ]
        sales_key_formula_bad = [
            row for row, errs in sales_formula_errs.items() if "key" in errs
        ]
        sales_cost_formula_bad = [
            row for row, errs in sales_formula_errs.items() if "total_cost" in errs
        ]
        sales_gp_formula_bad = [
            row for row, errs in sales_formula_errs.items() if "gross_profit" in errs
        ]
        _add(
            "sales.occurrence_formula",
            len(sales_rows_f) == len(sales_rows) and not sales_formula_bad,
            f"non_formula_rows={sales_formula_bad[:5]}",
        )
        _add(
            "sales.key_formula",
            len(sales_rows_f) == len(sales_rows) and not sales_key_formula_bad,
            f"non_formula_rows={sales_key_formula_bad[:5]}",
        )
        _add(
            "sales.total_cost_formula",
            len(sales_rows_f) == len(sales_rows) and not sales_cost_formula_bad,
            f"non_formula_rows={sales_cost_formula_bad[:5]}",
        )
        _add(
            "sales.gross_profit_formula",
            len(sales_rows_f) == len(sales_rows) and not sales_gp_formula_bad,
            f"non_formula_rows={sales_gp_formula_bad[:5]}",
        )
        sales_groups_n, sales_seq_bad, sales_occ_key_bad = (
            _sales_occurrence_sequence_errors(sales_rows)
        )
        _add(
            "sales.occurrence_sequence",
            sales_seq_bad == 0 and sales_occ_key_bad == 0,
            f"groups={sales_groups_n} bad_groups={sales_seq_bad} key_mismatch={sales_occ_key_bad}",
        )

        # Summary + DOAU month column
        summary_ws = wb_v["Summary"]
        summary_vals: dict[int, float | None] = raw_stats["summary"]["values"]
        summary_diffs = []
        for row in range(4, 238):
            expected = summary_vals.get(row)
            actual = summary_ws.cell(row, 4).value
            if expected is None:
                continue
            if (
                not isinstance(actual, (int, float))
                or abs(float(actual) - float(expected)) > 0.01
            ):
                summary_diffs.append((row, expected, actual))
        _add("summary.values", not summary_diffs, f"diffs={summary_diffs[:5]}")

        doau_ws = wb_v[f"DOAU {year}"]
        target_col = _month_col(month)
        doau_diffs = []
        for row in range(4, 238):
            expected = summary_vals.get(row)
            if expected is None:
                continue
            actual = doau_ws.cell(row, target_col).value
            if (
                not isinstance(actual, (int, float))
                or abs(float(actual) - float(expected)) > 0.01
            ):
                doau_diffs.append((row, expected, actual))
        _add(
            "doau.month_column",
            not doau_diffs,
            f"col={get_column_letter(target_col)} diffs={doau_diffs[:5]}",
        )

        raw_totals = raw_stats["totals"]
        raw_expected_rows = {
            106: raw_totals["revenue"],
            159: raw_totals["cogs"],
            160: raw_totals["gross_profit"],
            234: raw_totals["net_income"],
            44: raw_totals["total_assets"],
            88: raw_totals["total_le"],
        }
        doau_total_diffs = []
        for row, expected in raw_expected_rows.items():
            actual = doau_ws.cell(row, target_col).value
            if (
                not isinstance(actual, (int, float))
                or abs(float(actual) - float(expected)) > 0.01
            ):
                doau_total_diffs.append((row, expected, actual))
        _add("doau.raw_totals", not doau_total_diffs, f"diffs={doau_total_diffs}")
        check_val = doau_ws.cell(89, target_col).value
        _add(
            "doau.balance_check",
            isinstance(check_val, (int, float)) and abs(float(check_val)) <= 0.01,
            f"check={check_val}",
        )

        # 004-DOAU current month total assets = DOAU total assets * FX rate (N3)
        ws_004 = wb_v["004-DOAU"]
        row_280 = next(
            (r for r in range(1, ws_004.max_row + 1) if ws_004.cell(r, 3).value == 280),
            None,
        )
        fx_rate = ws_004.cell(3, 14).value
        doau_assets = doau_ws.cell(44, target_col).value
        vat_assets = ws_004.cell(row_280, 15).value if row_280 else None
        expected_vat = (
            float(doau_assets) * float(fx_rate)
            if isinstance(doau_assets, (int, float))
            and isinstance(fx_rate, (int, float))
            else None
        )
        _add(
            "doau004.total_assets",
            isinstance(vat_assets, (int, float))
            and expected_vat is not None
            and abs(float(vat_assets) - expected_vat) <= 1.0,
            f"row_280={row_280} O={vat_assets} expected={expected_vat}",
        )

        # AR / AP raw-anchored value + formula checks
        for kind in ("AR", "AP"):
            ag_diffs = _validate_aging_against_raw(
                kind,
                wb_raw_f,
                wb_raw_v,
                wb_f,
                wb_v,
                raw_stats["aging"][kind]["total_row"],
            )
            _add(
                f"{kind.lower()}.matches_raw",
                not ag_diffs,
                f"diffs={ag_diffs[:6]}",
            )
            exp_rows = raw_stats["aging"][kind]["rows"]
            _add(
                f"{kind.lower()}.row_count",
                len(_rows_of(wb_v[kind], 9)) == exp_rows,
                f"rows={len(_rows_of(wb_v[kind], 9))} expected={exp_rows}",
            )
            exp_total = raw_stats["aging"][kind]["total_value"]
            out_total = wb_v[kind].cell(raw_stats["aging"][kind]["total_row"], 8).value
            _add(
                f"{kind.lower()}.total_value",
                exp_total is not None
                and isinstance(out_total, (int, float))
                and abs(float(out_total) - float(exp_total)) <= 0.01,
                f"total={out_total} expected={exp_total}",
            )

        # CF refresh checks
        cf_ws = wb_v["CF"]
        title = str(cf_ws.cell(1, 1).value or "")
        month_abbr = calendar.month_abbr[month]
        _add(
            "cf.title",
            f"Jan to {month_abbr} {year}" in title,
            f"title={title!r}",
        )
        cf_rec_row = (
            _find_row_label(
                cf_ws,
                "Reconciliation Check (Closing – Opening – Net Change)",
                1,
            )
            or 39
        )
        cf_rec = cf_ws.cell(cf_rec_row, 3).value
        _add(
            "cf.reconciliation",
            isinstance(cf_rec, (int, float)) and abs(float(cf_rec)) <= 0.01,
            f"reconciliation={cf_rec}",
        )
        cf_closing = cf_ws.cell(38, 3).value
        doau_cash = doau_ws.cell(11, target_col).value
        _add(
            "cf.closing_cash",
            isinstance(cf_closing, (int, float))
            and isinstance(doau_cash, (int, float))
            and abs(float(cf_closing) - float(doau_cash)) <= 0.01,
            f"closing={cf_closing} doau_cash={doau_cash}",
        )

        # Cached formula values spot-check (only meaningful after COM recalc)
        if require_cached:
            missing_cache = []
            ar_total_row = raw_stats["aging"]["AR"]["total_row"]
            ap_total_row = raw_stats["aging"]["AP"]["total_row"]
            spot_cells: dict[str, list[tuple[int, int]]] = {
                f"DOAU {year}": [
                    (11, target_col),
                    (44, target_col),
                    (89, target_col),
                    (237, target_col),
                ],
                "Sales by cust": [(2, 13), (2, 14), (2, 15), (2, 16)],
                "GP": [(2, 11), (2, 12)],
                "AR": [(ar_total_row, 8)],
                "AP": [(ap_total_row, 8)],
                "CF": [(38, 3), (39, 3)],
                "004-DOAU": [(row_280 or 82, 15)],
            }
            for sheet_name, cells in spot_cells.items():
                ws_v = wb_v[sheet_name]
                ws_f = wb_f[sheet_name]
                for r, c in cells:
                    if (
                        isinstance(ws_f.cell(r, c).value, str)
                        and ws_f.cell(r, c).value.startswith("=")
                        and ws_v.cell(r, c).value is None
                    ):
                        missing_cache.append(f"{sheet_name}!{get_column_letter(c)}{r}")
            _add(
                "formulas.cached_values",
                not missing_cache,
                f"missing cache={missing_cache[:5]}",
            )
    finally:
        wb_v.close()
        wb_f.close()
        wb_raw_f.close()
        wb_raw_v.close()
        wb_tpl_f.close()
        wb_tpl_v.close()
    return checks


# ---------------------------------------------------------------------------
# Golden comparison (optional reporting only)
# ---------------------------------------------------------------------------


def compare_with_golden(
    out_path: Path, golden_path: Path, period: str
) -> dict[str, Any]:
    _year, _month = parse_period(period)
    wb_out = openpyxl.load_workbook(out_path, data_only=True, read_only=True)
    wb_gold = openpyxl.load_workbook(golden_path, data_only=True, read_only=True)
    report: dict[str, Any] = {}
    for sheet in wb_out.sheetnames:
        if sheet not in wb_gold.sheetnames:
            report[sheet] = {"status": "missing_in_golden"}
            continue
        rows_a = list(wb_out[sheet].iter_rows(values_only=True))
        rows_b = list(wb_gold[sheet].iter_rows(values_only=True))
        diff_cells: list[str] = []
        for i in range(max(len(rows_a), len(rows_b))):
            ra = rows_a[i] if i < len(rows_a) else ()
            rb = rows_b[i] if i < len(rows_b) else ()
            for j in range(max(len(ra), len(rb))):
                va = ra[j] if j < len(ra) else None
                vb = rb[j] if j < len(rb) else None
                if isinstance(va, (int, float)) and isinstance(vb, (int, float)):
                    if abs(float(va) - float(vb)) <= 0.01:
                        continue
                if va != vb:
                    diff_cells.append(f"{get_column_letter(j + 1)}{i + 1}")
        # Redacted: only counts/cell references; never persist raw-derived values.
        report[sheet] = {
            "diff_count": len(diff_cells),
            "sample_cells": diff_cells[:8],
        }
    wb_out.close()
    wb_gold.close()
    return report


# ---------------------------------------------------------------------------
# Raw analysis / main conversion
# ---------------------------------------------------------------------------


def analyze_raw(raw_path: Path, period: str) -> dict[str, Any]:
    """Extract raw sheets, clean GP/Sales, compute Summary + reconciliation stats."""
    year, month = parse_period(period)
    if not raw_path.is_file():
        raise MissingDataError(
            what=f"Raw FS workbook not found: {raw_path}",
            where=str(raw_path),
            why="Cannot convert a missing raw workbook.",
            fix_hint="Verify --raw path.",
        )
    wb_v = openpyxl.load_workbook(raw_path, data_only=True, read_only=False)
    try:
        pl_ws = _find_sheet(wb_v, ["PL"], required=True)
        bs_ws = _find_sheet(wb_v, ["BS"], required=True)
        ar_ws = _find_sheet(wb_v, ["AR Aging", "AR"], required=True)
        ap_ws = _find_sheet(wb_v, ["AP Aging", "AP"], required=True)
        gp_ws = _find_sheet(wb_v, ["GP"], required=True)
        sales_ws = _find_sheet(wb_v, ["Sales by cust"], required=True)
        _find_sheet(wb_v, ["INV"], required=True)
        inv_adj_ws = _find_sheet(wb_v, ["Inventory adjust"], required=False)
        ytd_ws = _find_ytd_sheet(wb_v, required=True)

        pl_after = _find_after_col(pl_ws)
        bs_after = _find_after_col(bs_ws)
        pl_map = _build_account_map(pl_ws, pl_after)
        bs_map = _build_account_map(bs_ws, bs_after)

        entries = _parse_summary_map()
        summary_values = _compute_summary(entries, bs_map, pl_map)

        totals = {
            "revenue": _sheet_total(pl_ws, pl_after, "Total REVENUE"),
            "cogs": _sheet_total(pl_ws, pl_after, "Total COGS"),
            "gross_profit": _sheet_total(pl_ws, pl_after, "Gross Profit"),
            "net_income": _sheet_total(pl_ws, pl_after, "Net Income"),
            "total_assets": _sheet_total(bs_ws, bs_after, "TOTAL ASSETS"),
            "total_le": _sheet_total(bs_ws, bs_after, "TOTAL LIABILITIES & EQUITY"),
        }
        summary_checks = {
            "total_revenue": summary_values.get(106),
            "total_cogs": summary_values.get(159),
            "gross_profit": summary_values.get(160),
            "net_income": summary_values.get(234),
            "total_assets": summary_values.get(44),
            "total_le": summary_values.get(88),
            "balance_check": summary_values.get(89),
        }
        mismatches = []
        for key, expected in [
            ("total_revenue", totals["revenue"]),
            ("total_cogs", totals["cogs"]),
            ("gross_profit", totals["gross_profit"]),
            ("net_income", totals["net_income"]),
            ("total_assets", totals["total_assets"]),
            ("total_le", totals["total_le"]),
        ]:
            actual = summary_checks.get(key)
            if actual is None or abs(float(actual) - float(expected)) > 0.01:
                mismatches.append(f"{key}: summary={actual} raw={expected}")
        check = summary_checks.get("balance_check")
        if check is None or abs(float(check)) > 0.01:
            mismatches.append(f"balance_check={check}")
        if mismatches:
            raise MissingDataError(
                what="Summary does not reconcile to raw PL/BS before conversion",
                where=f"{raw_path} :: sheets PL/BS/Summary map",
                why="; ".join(mismatches),
                fix_hint="Review the Summary VBA row map / overrides against the raw BS/PL names.",
            )

        gp_data = _extract_gp(gp_ws, require_occurrence=True)
        sales_data = _extract_sales(sales_ws, require_occurrence=True)
        alloc = _resolve_cogs(sales_data["rows"], gp_data["cogs_by_base_key"])
        if alloc["unmatched_cogs_keys"]:
            raise MissingDataError(
                what="GP COGS keys without matching Sales by cust rows",
                where=f"{raw_path} :: GP / Sales by cust",
                why=f"{len(alloc['unmatched_cogs_keys'])} GP COGS keys have no matching Sales row.",
                fix_hint="Verify GP and Sales exports cover the same invoices/memos/dates.",
            )
        aging = {}
        for kind, ws in (("AR", ar_ws), ("AP", ap_ws)):
            rows = list(ws.iter_rows(values_only=True))
            total_row = next(
                (
                    i + 1
                    for i, r in enumerate(rows)
                    if _cell_str(r[0] if r else None).casefold() == "total"
                    or _cell_str(r[1] if len(r) > 1 else None).casefold() == "total"
                ),
                0,
            )
            total_value = None
            if total_row:
                # Raw AR TOTAL grand total is col I (9); raw AP TOTAL grand total is col H (8).
                total_col = 9 if kind == "AR" else 8
                total_value = (
                    rows[total_row - 1][total_col - 1]
                    if len(rows[total_row - 1]) >= total_col
                    else None
                )
            aging[kind] = {
                "rows": len(rows),
                "total_row": total_row,
                "total_value": float(total_value)
                if isinstance(total_value, (int, float))
                else None,
            }
        return {
            "period": period,
            "year": year,
            "month": month,
            "raw_path": str(raw_path),
            "ytd_sheet": ytd_ws.title,
            "inv_adjust_sheet": inv_adj_ws.title if inv_adj_ws is not None else None,
            "raw_sheet_names": list(wb_v.sheetnames),
            "gp": gp_data,
            "sales": {
                "rows": len(sales_data["rows"]),
                "rows_data": sales_data["rows"],
                "amount_total": alloc["sales_amount_total"],
            },
            "alloc": alloc,
            "summary": {"entries": entries, "values": summary_values},
            "totals": totals,
            "aging": aging,
            "pl_after_col": pl_after,
            "bs_after_col": bs_after,
        }
    finally:
        wb_v.close()


def _clear_workbook_defined_names(wb: openpyxl.Workbook) -> None:
    """Remove global + worksheet-scoped QuickBooks defined names from a workbook."""
    wb.defined_names.clear()
    for ws in wb.worksheets:
        ws.defined_names.clear()


def build_workbook(
    raw_path: Path,
    template_path: Path,
    period: str,
    stats: dict[str, Any],
) -> openpyxl.Workbook:
    """Build the standardized workbook in memory (formulas not yet recalculated)."""
    _year, _month = parse_period(period)
    wb_raw_f = openpyxl.load_workbook(raw_path, data_only=False, read_only=False)
    # keep_links=False + clearing worksheet-scoped names avoids writing corrupt
    # QuickBooks external-link/defined-name baggage that Excel refuses to open.
    wb_out = openpyxl.load_workbook(
        template_path, data_only=False, read_only=False, keep_links=False
    )
    try:
        _clear_workbook_defined_names(wb_out)

        # Replace raw-derived sheets
        for raw_names, out_name in (
            (["PL"], "PL"),
            (["BS"], "BS"),
            (["INV"], "INV"),
            (["Inventory adjust"], "Inventory adjust"),
        ):
            raw_ws = _find_sheet(
                wb_raw_f, raw_names, required=(out_name != "Inventory adjust")
            )
            if raw_ws is None:
                if out_name in wb_out.sheetnames:
                    del wb_out[out_name]
                continue
            _ensure_sheet(wb_out, out_name, src_ws=raw_ws)
        # Re-find cloned PL/BS and add helper formulas
        _append_bs_pl_helpers(wb_out["PL"])
        _append_bs_pl_helpers(wb_out["BS"])

        # YTD sheet: replace any previous YTD sheet with the raw current one
        raw_ytd = _find_ytd_sheet(wb_raw_f, required=True)
        for ws in list(wb_out.worksheets):
            if (
                re.search(r"PL\s*YTD|\b\d+M\s*YTD", ws.title, re.IGNORECASE)
                and ws.title != raw_ytd.title
            ):
                del wb_out[ws.title]
        ytd_clone = _ensure_sheet(wb_out, raw_ytd.title, src_ws=raw_ytd)
        ytd_clone.sheet_state = "hidden"

        # AR / AP rebuilt from raw aging sheets
        raw_ar = _find_sheet(wb_raw_f, ["AR Aging", "AR"], required=True)
        raw_ap = _find_sheet(wb_raw_f, ["AP Aging", "AP"], required=True)
        _build_aging_sheet(raw_ar, wb_out, "AR")
        _build_aging_sheet(raw_ap, wb_out, "AP")

        # GP 12 cols / Sales 16 cols clean layout (no trailing total row)
        _write_gp_sheet(wb_out, stats["gp"]["rows"])
        _write_sales_sheet(
            wb_out,
            stats["sales"]["rows_data"],
            gp_last_row=1 + len(stats["gp"]["rows"]),
        )

        # Summary + DOAU month column
        summary_index = (
            wb_out.sheetnames.index("Summary")
            if "Summary" in wb_out.sheetnames
            else len(wb_out.sheetnames)
        )
        _write_summary_sheet(
            wb_out,
            stats["summary"]["entries"],
            stats["summary"]["values"],
            period,
            summary_index,
        )
        _update_doau_month(
            wb_out, stats["summary"]["entries"], stats["summary"]["values"], period
        )
        _refresh_cf(wb_out, period)
        _reorder_sheets(wb_out, raw_ytd.title)
        return wb_out
    finally:
        wb_raw_f.close()


def _backup_existing(target: Path, archive_dir: Path, period: str) -> Path | None:
    if not target.exists():
        return None
    archive_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    archive_path = (
        archive_dir / f"{target.stem}_pre_raw_conversion_{stamp}{target.suffix}"
    )
    shutil.copy2(target, archive_path)
    return archive_path


def _write_report(
    report: dict[str, Any], out_path: Path, report_dir: Path | None = None
) -> tuple[Path, Path]:
    target_dir = report_dir or out_path.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    json_path = target_dir / f"{out_path.stem}.conversion_report.json"
    md_path = target_dir / f"{out_path.stem}.conversion_report.md"
    json_path.write_text(
        json.dumps(report, indent=2, ensure_ascii=False, default=str) + "\n",
        encoding="utf-8",
    )
    lines = [
        f"# Raw FS Conversion Report — {report['period']}",
        "",
        f"- **Status:** {report['status']}",
        f"- **Raw:** `{report['raw_path']}`",
        f"- **Template:** `{report['template_path']}`",
        f"- **Output:** `{report['output_path']}`",
        f"- **Generated:** {report['generated_at']}",
        "",
        "## Summary metrics",
        "",
        f"- GP detail rows: **{report['metrics']['gp_rows']}** (COGS lines={report['metrics']['gp_cogs_lines']})",
        f"- GP COGS total (Debit - Credit): **{report['metrics']['cogs_total']}**",
        f"- Sales detail rows: **{report['metrics']['sales_rows']}**",
        f"- Sales Amount total: **{report['metrics']['sales_amount_total']}**",
        f"- Sales COGS total: **{report['metrics']['sales_cogs_total']}**",
        f"- Sales Gross profit total: **{report['metrics']['sales_gross_profit_total']}**",
        f"- Duplicate Sales keys: {report['metrics']['duplicate_keys']}",
        f"- Summary totals: {json.dumps(report['metrics']['summary_totals'], ensure_ascii=False)}",
        "",
        "## Validation checks",
        "",
        "| # | Check | Status | Detail |",
        "| :-: | :--- | :---: | :--- |",
    ]
    for idx, check in enumerate(report.get("checks", []), start=1):
        detail = str(check["detail"]).replace("|", "\\|")
        lines.append(
            f"| {idx} | `{check['name']}` | **{check['status']}** | {detail} |"
        )
    if report.get("golden_compare"):
        lines.extend(["", "## Diff vs golden (redacted)", ""])
        for sheet, info in report["golden_compare"].items():
            if "status" in info:
                lines.append(f"- `{sheet}`: {info['status']}")
            else:
                lines.append(
                    f"- `{sheet}`: diff_count={info.get('diff_count', 0)} "
                    f"sample_cells={info.get('sample_cells', [])}"
                )
    if report.get("warnings"):
        lines.extend(["", "## Warnings", ""])
        lines.extend(f"- {w}" for w in report["warnings"])
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return json_path, md_path


def convert_raw_fs(
    raw_path: Path,
    template_path: Path,
    period: str,
    out_path: Path,
    *,
    golden_path: Path | None = None,
    to_inputs: bool = False,
    archive_dir: Path = REPO_ROOT_PATH / "99_archive" / "inputs",
    recalc: bool = True,
    debug: bool = False,
) -> dict[str, Any]:
    """Run the full raw -> standardized FS conversion with gates and optional promotion."""
    del debug  # reserved for future verbose logging
    raw_path = raw_path.resolve()
    template_path = template_path.resolve()
    out_path = out_path.resolve()
    _validate_output_path(
        out_path,
        raw_path,
        template_path,
        to_inputs,
        period,
        golden_path=golden_path,
    )
    if not recalc:
        raise MissingDataError(
            what="--skip-recalc is not supported",
            where="--skip-recalc",
            why="Excel COM recalculation is required to populate cached formula values before validation gates.",
            fix_hint="Use --dry-run to validate raw extraction without writing; otherwise allow Excel COM recalc.",
        )
    if not template_path.is_file():
        raise MissingDataError(
            what=f"Template FS workbook not found: {template_path}",
            where=str(template_path),
            why="The template supplies historical sheets (DOAU 2025, 004-DOAU, DOAU <year> history, CF).",
            fix_hint="Pass --template pointing to the previous finalized YYYY-MM_FS.xlsx.",
        )

    stats = analyze_raw(raw_path, period)
    source_sha256 = {"raw": _sha256(raw_path), "template": _sha256(template_path)}
    wb_out = build_workbook(raw_path, template_path, period, stats)

    if to_inputs:
        staging_dir = REPO_ROOT_PATH / "tmp" / f"raw_fs_conversion_{period}"
        staging_dir.mkdir(parents=True, exist_ok=True)
        out_path.parent.mkdir(parents=True, exist_ok=True)
    else:
        staging_dir = out_path.parent
        staging_dir.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{out_path.stem}.tmp_", suffix=".xlsx", dir=staging_dir
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    warnings: list[str] = []
    checks: list[dict[str, Any]] = []
    golden_compare = None
    recalc_seconds = None
    backup_path = None
    try:
        wb_out.save(tmp_path)
        wb_out.close()
        recalc_seconds = recalculate_with_excel(tmp_path)
        stats_for_validation = {**stats, "template_path": str(template_path)}
        checks = validate_output(
            tmp_path, period, stats_for_validation, template_path, require_cached=True
        )
        if golden_path is not None:
            golden_compare = compare_with_golden(
                tmp_path, golden_path.resolve(), period
            )

        # Promotion vs staging move (final workbook only; temp/report stay outside protected dirs)
        if to_inputs:
            backup_path = _backup_existing(out_path, archive_dir, period)
        os.replace(tmp_path, out_path)
        tmp_path = None
    except Exception:
        if tmp_path is not None and tmp_path.exists():
            failed_path = staging_dir / f"{out_path.stem}.failed.xlsx"
            try:
                os.replace(tmp_path, failed_path)
            except OSError:
                pass
        try:
            wb_out.close()
        except Exception:
            pass
        raise

    report = {
        "status": "PASS",
        "period": period,
        "raw_path": str(raw_path),
        "template_path": str(template_path),
        "output_path": str(out_path),
        "to_inputs": to_inputs,
        "backup_path": str(backup_path) if backup_path else None,
        "recalc_seconds": round(recalc_seconds, 2)
        if recalc_seconds is not None
        else None,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "metrics": {
            "gp_rows": len(stats["gp"]["rows"]),
            "gp_cogs_lines": stats["gp"]["cogs_lines"],
            "cogs_total": str(stats["gp"]["cogs_total"]),
            "sales_rows": len(stats["sales"]["rows_data"]),
            "sales_amount_total": str(stats["alloc"]["sales_amount_total"]),
            "sales_cogs_total": str(stats["alloc"]["sales_cogs_total"]),
            "sales_gross_profit_total": str(
                stats["alloc"]["sales_amount_total"]
                - stats["alloc"]["sales_cogs_total"]
            ),
            "duplicate_keys": _duplicate_summary(stats["alloc"]["duplicate_keys"]),
            "summary_totals": {
                "revenue": stats["summary"]["values"].get(106),
                "cogs": stats["summary"]["values"].get(159),
                "gross_profit": stats["summary"]["values"].get(160),
                "net_income": stats["summary"]["values"].get(234),
                "total_assets": stats["summary"]["values"].get(44),
                "total_le": stats["summary"]["values"].get(88),
                "balance_check": stats["summary"]["values"].get(89),
            },
        },
        "checks": checks,
        "golden_compare": golden_compare,
        "warnings": warnings,
        "source_sha256": source_sha256,
        "output_sha256": _sha256(out_path),
    }
    report_dir = None if not to_inputs else (REPO_ROOT_PATH / "logs")
    json_path, md_path = _write_report(report, out_path, report_dir=report_dir)
    report["report_json"] = str(json_path)
    report["report_md"] = str(md_path)
    return report


def _duplicate_summary(items: list[dict[str, Any]]) -> dict[str, Any]:
    """Aggregate duplicate-key facts without persisting raw invoice/memo text."""
    return {
        "count": len(items),
        "total_rows": sum(int(item.get("rows", 0)) for item in items),
        "total_cogs_lines": sum(int(item.get("cogs_lines", 0)) for item in items),
        "cogs_total": str(
            sum(
                (Decimal(str(item.get("cogs_total", "0"))) for item in items),
                Decimal("0"),
            )
        ),
        "match_types": sorted(
            {
                str(item.get("match_type", ""))
                for item in items
                if item.get("match_type")
            }
        ),
    }


def run_dry(raw_path: Path, period: str) -> dict[str, Any]:
    stats = analyze_raw(raw_path, period)
    return {
        "status": "DRY_RUN_PASS",
        "period": period,
        "gp_rows": len(stats["gp"]["rows"]),
        "gp_cogs_lines": stats["gp"]["cogs_lines"],
        "cogs_total": str(stats["gp"]["cogs_total"]),
        "sales_rows": len(stats["sales"].get("rows_data", [])),
        "sales_amount_total": str(stats["alloc"]["sales_amount_total"]),
        "sales_cogs_total": str(stats["alloc"]["sales_cogs_total"]),
        "duplicate_keys": _duplicate_summary(stats["alloc"]["duplicate_keys"]),
        "summary_totals": {
            "revenue": stats["summary"]["values"].get(106),
            "cogs": stats["summary"]["values"].get(159),
            "gross_profit": stats["summary"]["values"].get(160),
            "net_income": stats["summary"]["values"].get(234),
            "total_assets": stats["summary"]["values"].get(44),
            "balance_check": stats["summary"]["values"].get(89),
        },
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert raw monthly FS workbook into standardized DOAU FS input (replaces VBA preprocessing)."
    )
    parser.add_argument(
        "--raw",
        required=True,
        help="Raw monthly FS workbook (e.g. 01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx)",
    )
    parser.add_argument(
        "--template",
        default=None,
        help="Standardized template workbook (e.g. 02_inputs/2026/2026-11_FS.xlsx)",
    )
    parser.add_argument(
        "--period", "-p", required=True, help="Reporting period YYYY-MM"
    )
    parser.add_argument(
        "--out",
        default=None,
        help="Output workbook path (default: tmp/raw_fs_conversion_<period>/<period>_FS.xlsx)",
    )
    parser.add_argument(
        "--golden",
        default=None,
        help="Optional golden workbook to diff against (report only)",
    )
    parser.add_argument(
        "--to-inputs",
        action="store_true",
        help="Atomically promote output to 02_inputs/<YYYY>/<period>_FS.xlsx (with backup)",
    )
    parser.add_argument(
        "--archive-dir",
        default=str(REPO_ROOT_PATH / "99_archive" / "inputs"),
        help="Archive folder for backup when --to-inputs",
    )
    parser.add_argument(
        "--skip-recalc",
        action="store_true",
        help="Not supported: converter requires Excel COM recalculation for cached values/gates (use --dry-run to validate raw only)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate raw extraction and print metrics without writing files",
    )
    parser.add_argument("--debug", action="store_true", help="Enable debug tracebacks")
    args = parser.parse_args(argv)

    raw_path = Path(args.raw)
    try:
        year, _month = parse_period(args.period)
        if args.dry_run:
            result = run_dry(raw_path, args.period)
            print(json.dumps(result, indent=2, ensure_ascii=False, default=str))
            return 0
        if not args.template:
            parser.error("--template is required unless --dry-run is used.")
        if args.to_inputs:
            out_path = (
                REPO_ROOT_PATH / "02_inputs" / str(year) / f"{args.period}_FS.xlsx"
            )
        elif args.out:
            out_path = Path(args.out)
        else:
            out_path = (
                REPO_ROOT_PATH
                / "tmp"
                / f"raw_fs_conversion_{args.period}"
                / f"{args.period}_FS.xlsx"
            )
        report = convert_raw_fs(
            raw_path=raw_path,
            template_path=Path(args.template),
            period=args.period,
            out_path=out_path,
            golden_path=Path(args.golden) if args.golden else None,
            to_inputs=args.to_inputs,
            archive_dir=Path(args.archive_dir),
            recalc=not args.skip_recalc,
            debug=args.debug,
        )
    except Exception as exc:
        if args.debug:
            raise
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    print(
        json.dumps(
            {
                "status": report["status"],
                "output": report["output_path"],
                "report_md": report["report_md"],
                "metrics": report["metrics"],
                "checks": len(report["checks"]),
                "recalc_seconds": report["recalc_seconds"],
            },
            indent=2,
            ensure_ascii=False,
            default=str,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
