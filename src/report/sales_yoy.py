"""Prior-year sales history loader for Exco mix comparisons.

Reads ``SALES/DOAU (6).xlsx`` (historical sales sheets by year) for the same
calendar month one year earlier (e.g. 2025-11 vs 2026-11) and normalises rows
to the same third-party eligible basis used by the current-year ``Sales by
cust`` aggregation: ``Interco == No``, ``COGS != 0``, ``Amount != 0`` and
transaction ``Type`` in Invoice / Credit Memo.

Key facts about the source workbook (verified 2026-11):
- sheet per year: 2025, 2024, 2023; 2022-2020 are empty
- two ``Name`` columns; the first one (index 4 zero-based, column E) is the
  full customer name matching ``Sales by cust``; the second is an internal
  short code (WALMART USA / OTHER / CAN ...) and is ignored
- ``GM`` column is unreliable; gross profit is computed from Amount - COGS
- ``Item 1`` is formatted as ``CODE (Description)``; the description inside
  the final parentheses is the SKU key (matches current-year Memo parsing)
- hidden rows / AutoFilter state is intentionally ignored: openpyxl reads
  all rows of the sheet regardless of row visibility.
"""

from __future__ import annotations

import hashlib
import os
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl

from src.report.input_resolver import REPO_ROOT, PeriodInputs

PRIOR_SALES_ENV = "DOAU_PRIOR_SALES_PATH"
DEFAULT_PRIOR_SALES_REL = os.path.join("SALES", "DOAU (6).xlsx")
VALID_TYPES = {"invoice", "credit memo"}

# Header aliases -> internal field name. First occurrence wins, so the first
# "Name" column (full customer name) is used and the second one is ignored.
_HEADER_ALIASES = {
    "type": "type",
    "date": "date",
    "num": "num",
    "memo": "memo",
    "name": "customer",
    "item 1": "item_raw",
    "item 2": "item_group",
    "amount": "amount",
    "cogs": "cogs",
    "month": "month",
    "interco": "interco",
    "country": "country",
    "entity": "entity",
    "group": "group",
    "product category": "product_category",
}


def normalize_key(value: Any) -> str:
    """Whitespace/case-normalised key used to match 2025 names to 2026 names."""
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


def parse_item_raw(item_raw: Any, memo: Any = None) -> tuple[str, str]:
    """Return ``(item_code, description)`` from a source ``Item 1`` value.

    Examples::

        "DB610639 (Peanuts, Butter Stock ...)" -> ("DB610639", "Peanuts, Butter Stock ...")
        "DP710427 (Cashew, ... (Bettergood))"  -> ("DP710427", "Cashew, ... (Bettergood)")
        ""                                     -> ("", memo or "")
    """
    raw = str(item_raw or "").strip()
    code = ""
    desc = raw
    match = re.match(r"^([^()\s]+)\s*\((.*)\)\s*$", raw)
    if match:
        code = match.group(1).strip()
        desc = match.group(2).strip()
    desc = re.sub(r"\s+", " ", desc).strip()
    if not desc:
        desc = re.sub(r"\s+", " ", str(memo or "")).strip()
    return code, desc


def _num(value: Any) -> float:
    try:
        if value is None or value == "":
            return 0.0
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _month_key(value: Any, date_value: Any = None) -> str:
    """Normalise a source Month/Date value to ``YYYY-MM``."""
    if isinstance(value, datetime):
        return f"{value.year:04d}-{value.month:02d}"
    text = str(value or "").strip()
    match = re.search(r"(\d{4})-(\d{2})", text)
    if match:
        return f"{match.group(1)}-{match.group(2)}"
    match = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text)
    if match:
        return f"{match.group(3)}-{int(match.group(1)):02d}"
    if isinstance(date_value, datetime):
        return f"{date_value.year:04d}-{date_value.month:02d}"
    if date_value:
        return _month_key(date_value)
    return ""


def find_prior_year_sales_path(period_inputs: PeriodInputs) -> str | None:
    """Locate the historical sales workbook.

    Priority:
    1. ``DOAU_PRIOR_SALES_PATH`` env var if set and existing
    2. ``<repo>/SALES/DOAU (6).xlsx``
    3. first ``*.xlsx`` under ``<repo>/SALES`` containing the prior-year sheet
    """
    year_sheet = str(period_inputs.year - 1)
    candidates: list[Path] = []
    env_path = os.environ.get(PRIOR_SALES_ENV)
    if env_path:
        candidates.append(Path(env_path))
    candidates.append(Path(REPO_ROOT) / DEFAULT_PRIOR_SALES_REL)
    for candidate in candidates:
        if candidate.is_file() and _has_sheet(candidate, year_sheet):
            return str(candidate.resolve())
    sales_dir = Path(REPO_ROOT) / "SALES"
    if sales_dir.is_dir():
        for candidate in sorted(sales_dir.glob("*.xlsx")):
            if candidate.name.startswith("~$"):
                continue
            if _has_sheet(candidate, year_sheet):
                return str(candidate.resolve())
    return None


def _has_sheet(path: Path, sheet_name: str) -> bool:
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            return sheet_name in wb.sheetnames
        finally:
            wb.close()
    except Exception:
        return False


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_prior_year_sales_month(
    path: str | Path, year: int, month: int
) -> dict[str, Any] | None:
    """Load & aggregate prior-year sales for ``year-month``.

    Returns ``None`` if the workbook/sheet is missing or has no rows for the
    requested month. Hidden rows and AutoFilter state are ignored.
    """
    source_path = Path(path).resolve()
    sheet_name = str(year)
    target_month = f"{year:04d}-{month:02d}"
    wb = openpyxl.load_workbook(source_path, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            return None
        ws = wb[sheet_name]
        row_iter = ws.iter_rows(values_only=True)
        header = list(next(row_iter, []) or [])
        if not header:
            return None
        col_map: dict[str, int] = {}
        for idx, value in enumerate(header):
            key = str(value or "").strip().casefold()
            field = _HEADER_ALIASES.get(key)
            if field and field not in col_map:
                col_map[field] = idx
        required = {
            "type",
            "customer",
            "item_raw",
            "amount",
            "cogs",
            "month",
            "interco",
        }
        missing = required - set(col_map)
        if missing:
            raise ValueError(
                f"Sales source sheet {sheet_name!r} missing columns: {sorted(missing)}"
            )

        def cell(row: list[Any], field: str) -> Any:
            idx = col_map.get(field)
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        records: list[dict[str, Any]] = []
        month_all_rows = 0
        for source_row, raw_row in enumerate(row_iter, start=2):
            row = list(raw_row or [])
            if not any(value not in (None, "") for value in row):
                continue
            month_key = _month_key(cell(row, "month"), cell(row, "date"))
            if month_key != target_month:
                continue
            month_all_rows += 1
            trans_type = str(cell(row, "type") or "").strip()
            interco = str(cell(row, "interco") or "").strip()
            customer = str(cell(row, "customer") or "").strip()
            item_raw = str(cell(row, "item_raw") or "").strip()
            memo = str(cell(row, "memo") or "").strip()
            amount = _num(cell(row, "amount"))
            cogs = _num(cell(row, "cogs"))
            item_code, item_desc = parse_item_raw(item_raw, memo)
            type_key = trans_type.casefold()
            interco_yes = interco.casefold() == "yes"

            if interco_yes:
                bucket = (
                    "intercompany_invoice"
                    if type_key == "invoice"
                    else "intercompany_elimination"
                )
            elif type_key not in VALID_TYPES:
                bucket = "adjustment"
            elif cogs == 0:
                bucket = "excluded_cost_zero"
            elif amount == 0 or not customer or not item_desc:
                bucket = "excluded_other"
            else:
                bucket = "eligible"

            records.append(
                {
                    "source_row": source_row,
                    "type": trans_type,
                    "date": cell(row, "date"),
                    "num": str(cell(row, "num") or "").strip(),
                    "memo": memo,
                    "customer": customer,
                    "customer_key": normalize_key(customer),
                    "item_raw": item_raw,
                    "item_code": item_code,
                    "item_description": item_desc,
                    "item_key": normalize_key(item_desc),
                    "item_group": str(cell(row, "item_group") or "").strip(),
                    "amount": amount,
                    "cogs": cogs,
                    "gp": amount - cogs,
                    "gm_pct": (amount - cogs) / amount if amount else 0.0,
                    "interco": interco,
                    "country": str(cell(row, "country") or "").strip(),
                    "group": str(cell(row, "group") or "").strip(),
                    "product_category": str(
                        cell(row, "product_category") or ""
                    ).strip(),
                    "eligible": bucket == "eligible",
                    "bucket": bucket,
                }
            )
    finally:
        wb.close()

    if month_all_rows == 0:
        return None

    eligible = [r for r in records if r["eligible"]]
    total_sales = sum(r["amount"] for r in eligible)
    total_cogs = sum(r["cogs"] for r in eligible)

    def _aggregate(key_field: str, name_field: str) -> list[dict[str, Any]]:
        agg: dict[str, dict[str, Any]] = defaultdict(
            lambda: {
                "sales": 0.0,
                "cogs": 0.0,
                "rows": 0,
                "names": set(),
                "codes": set(),
            }
        )
        for rec in eligible:
            key = rec[key_field]
            entry = agg[key]
            entry["sales"] += rec["amount"]
            entry["cogs"] += rec["cogs"]
            entry["rows"] += 1
            entry["names"].add(rec[name_field])
            if rec["item_code"]:
                entry["codes"].add(rec["item_code"])
        out = []
        for key, entry in agg.items():
            sales = entry["sales"]
            gp = sales - entry["cogs"]
            names = sorted(entry["names"])
            out.append(
                {
                    "key": key,
                    "name": names[0],
                    "code": sorted(entry["codes"])[0] if entry["codes"] else "",
                    "sales": sales,
                    "cogs": entry["cogs"],
                    "gp": gp,
                    "gm_pct": gp / sales if sales else 0.0,
                    "share": sales / total_sales if total_sales else 0.0,
                    "rows": entry["rows"],
                }
            )
        out.sort(key=lambda item: (-item["sales"], item["name"].casefold()))
        return out

    customers = _aggregate("customer_key", "customer")
    items = _aggregate("item_key", "item_description")

    buckets: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"rows": 0, "amount": 0.0, "cogs": 0.0}
    )
    for rec in records:
        b = buckets[rec["bucket"]]
        b["rows"] += 1
        b["amount"] += rec["amount"]
        b["cogs"] += rec["cogs"]

    return {
        "available": True,
        "source": {
            "path": str(source_path),
            "filename": source_path.name,
            "sha256": _sha256(source_path),
            "sheet": sheet_name,
            "month": target_month,
            "rows_total": len(records),
        },
        "eligible_total": total_sales,
        "eligible_cogs": total_cogs,
        "eligible_gp": total_sales - total_cogs,
        "eligible_rows": len(eligible),
        "customers": customers,
        "items": items,
        "records": records,
        "reconciliation": {
            "month_rows": len(records),
            "month_net_amount": sum(r["amount"] for r in records),
            "month_net_cogs": sum(r["cogs"] for r in records),
            "eligible_rows": buckets["eligible"]["rows"],
            "eligible_amount": buckets["eligible"]["amount"],
            "eligible_cogs": buckets["eligible"]["cogs"],
            "excluded_cost_zero_rows": buckets["excluded_cost_zero"]["rows"],
            "excluded_cost_zero_amount": buckets["excluded_cost_zero"]["amount"],
            "credit_memo_rows": sum(
                1
                for r in records
                if r["bucket"] == "excluded_cost_zero"
                and r["type"].casefold() == "credit memo"
            ),
            "credit_memo_amount": sum(
                r["amount"]
                for r in records
                if r["bucket"] == "excluded_cost_zero"
                and r["type"].casefold() == "credit memo"
            ),
            "excluded_cost_zero_invoice_rows": buckets["excluded_cost_zero"]["rows"]
            - sum(
                1
                for r in records
                if r["bucket"] == "excluded_cost_zero"
                and r["type"].casefold() == "credit memo"
            ),
            "excluded_cost_zero_invoice_amount": buckets["excluded_cost_zero"]["amount"]
            - sum(
                r["amount"]
                for r in records
                if r["bucket"] == "excluded_cost_zero"
                and r["type"].casefold() == "credit memo"
            ),
            "adjustment_rows": buckets["adjustment"]["rows"],
            "adjustment_amount": buckets["adjustment"]["amount"],
            "intercompany_invoice_rows": buckets["intercompany_invoice"]["rows"],
            "intercompany_invoice_amount": buckets["intercompany_invoice"]["amount"],
            "intercompany_invoice_cogs": buckets["intercompany_invoice"]["cogs"],
            "intercompany_elimination_rows": buckets["intercompany_elimination"][
                "rows"
            ],
            "intercompany_elimination_amount": buckets["intercompany_elimination"][
                "amount"
            ],
            "excluded_other_rows": buckets["excluded_other"]["rows"],
            "excluded_other_amount": buckets["excluded_other"]["amount"],
        },
    }
