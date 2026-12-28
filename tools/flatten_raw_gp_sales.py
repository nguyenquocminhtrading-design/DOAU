"""Flatten raw GP and Sales by cust to the clean 12/16-column schema with Excel formulas.

The raw GP / Sales by cust sheets are rebuilt as contiguous tables:
  GP (12 cols): Name, Type, Date, Num, Memo, Account, Split, Debit, Credit,
                Balance, Key (formula), Occurrence (SUMPRODUCT formula)
  Sales by cust (16 cols): Name, Type, Date, Num, Memo, Name, Item, Qty,
                U/M, Sales Price, Amount, Balance, Total cost (SUMIFS formula),
                Gross profit (=K-M), key (formula), Occurrence (SUMPRODUCT formula)

Group header rows, Total/TOTAL rows, blank spacer columns and legacy helper
columns are removed. A timestamped backup is created first; other raw sheets are
verified cell-by-cell (formula + cached value) and detail values are verified
against the pre-flatten rows before the raw file is atomically replaced.

CLI:
  python tools/flatten_raw_gp_sales.py \
      --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" \
      --backup-dir "99_archive/inputs" [--dry-run]
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from src.report.convert_raw_fs import flatten_raw_gp_sales  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Flatten raw GP / Sales by cust to the clean layout with "
            "Occurrence / Key / Total cost / Gross profit formulas."
        )
    )
    parser.add_argument("--raw", required=True, help="Raw monthly FS workbook path")
    parser.add_argument(
        "--backup-dir",
        default=str(REPO_ROOT / "99_archive" / "inputs"),
        help="Directory for the pre-flatten raw backup",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate/plan flatten without writing the raw workbook",
    )
    parser.add_argument(
        "--timeout", type=int, default=180, help="Excel COM timeout in seconds"
    )
    args = parser.parse_args(argv)
    try:
        summary = flatten_raw_gp_sales(
            raw_path=Path(args.raw),
            backup_dir=Path(args.backup_dir),
            dry_run=args.dry_run,
            timeout_s=args.timeout,
        )
    except Exception as exc:  # noqa: BLE001 - CLI boundary
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    print(json.dumps(summary, indent=2, ensure_ascii=False, default=str))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
