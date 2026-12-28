"""Add the Occurrence verification columns to a raw monthly FS workbook.

The script writes one static ``Occurrence`` column into the raw ``GP`` sheet
(column Z for the 2026-11 layout) and one into the raw ``Sales by cust`` sheet
(column AE for the 2026-11 layout), preserving all existing formulas, cached
values and styles by using an isolated Excel COM instance. A timestamped
backup is created first, and the workbook is verified cell-by-cell against
that backup afterwards.

CLI:
  python tools/annotate_raw_duplicate_columns.py \
      --raw "01_raw_drop/2026-11/FS DOAU Nov 26 Adjusted.xlsx" \
      --backup-dir "99_archive/inputs" [--dry-run] [--force]
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from src.report.convert_raw_fs import (  # noqa: E402
    annotate_raw_occurrence_columns,
    parse_period,
)
from src.report.diagnostics import MissingDataError  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Annotate raw FS GP / Sales by cust with the Occurrence column "
            "used to verify duplicate keys."
        )
    )
    parser.add_argument("--raw", required=True, help="Raw monthly FS workbook path")
    parser.add_argument(
        "--backup-dir",
        default=str(REPO_ROOT / "99_archive" / "inputs"),
        help="Directory for the pre-annotation raw backup",
    )
    parser.add_argument("--period", default=None, help="Optional period YYYY-MM")
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Compute/validate the annotation plan without writing the raw workbook",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Overwrite an existing Occurrence column when its values do not match",
    )
    parser.add_argument(
        "--timeout", type=int, default=180, help="Excel COM timeout in seconds"
    )
    args = parser.parse_args(argv)
    if args.period:
        try:
            parse_period(args.period)
        except MissingDataError as exc:
            print(f"[ERROR] {exc}", file=sys.stderr)
            return 1
    try:
        summary = annotate_raw_occurrence_columns(
            raw_path=Path(args.raw),
            backup_dir=Path(args.backup_dir),
            dry_run=args.dry_run,
            force=args.force,
            timeout_s=args.timeout,
        )
    except Exception as exc:  # noqa: BLE001 - CLI boundary
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    print(json.dumps(summary, indent=2, ensure_ascii=False, default=str))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
