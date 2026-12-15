"""Deterministic period-based input file resolver for DOAU financial workbooks.

Expected directory layout under ``02_inputs/``:
- ``02_inputs/2025/``: 2025 historical baseline workbook (e.g. ``2025_FS.xlsm``).
- ``02_inputs/<YYYY>/``: Monthly 2026+ workbooks named ``YYYY-MM_FS.xlsm`` (or ``.xlsx``)
  and ``YYYY-MM_CF.xlsm`` (or ``.xlsx``).
"""

from __future__ import annotations

import glob
import os
import re
from dataclasses import dataclass

from src.report.diagnostics import DiagnosticReport, MissingDataError
from src.report.paths import INPUTS_DIR

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
DEFAULT_INPUTS_ROOT = str(INPUTS_DIR)
PERIOD_PATTERN = re.compile(r"^(\d{4})-(0[1-9]|1[0-2])$")


@dataclass(frozen=True)
class PeriodInputs:
    """Resolved absolute workbook paths for a given reporting period (YYYY-MM)."""

    period: str
    year: int
    month: int
    fs_path: str
    cf_path: str | None
    y2025_path: str


def find_available_periods(inputs_root: str = DEFAULT_INPUTS_ROOT) -> list[str]:
    """Return sorted list of available YYYY-MM periods found under inputs/<YYYY>/."""
    periods: set[str] = set()
    if not os.path.isdir(inputs_root):
        return []
    for entry in os.listdir(inputs_root):
        if not re.fullmatch(r"\d{4}", entry) or entry == "2025":
            continue
        year_dir = os.path.join(inputs_root, entry)
        if not os.path.isdir(year_dir):
            continue
        for fname in os.listdir(year_dir):
            if fname.startswith("~$"):
                continue
            m = re.match(r"^(\d{4}-(?:0[1-9]|1[0-2]))_FS\.(xlsm|xlsx)$", fname, re.IGNORECASE)
            if m:
                periods.add(m.group(1))
    return sorted(periods)


def validate_period(period: str) -> tuple[int, int]:
    """Validate YYYY-MM format and return (year, month)."""
    m = PERIOD_PATTERN.fullmatch(period.strip())
    if not m:
        raise ValueError(
            f"Invalid period '{period}'. Expected format YYYY-MM (e.g. 2026-10)."
        )
    return int(m.group(1)), int(m.group(2))


def prompt_or_resolve_period(
    cli_period: str | None = None,
    inputs_root: str = DEFAULT_INPUTS_ROOT,
) -> str:
    """Resolve reporting period from CLI argument or interactive input() prompt."""
    if cli_period:
        validate_period(cli_period)
        return cli_period.strip()

    available = find_available_periods(inputs_root)
    default_period = available[-1] if available else "2026-10"
    if available:
        print(f"Available periods in {inputs_root}: {', '.join(available)}")
    raw = input(f"Nhap ky bao cao YYYY-MM [{default_period}]: ").strip()
    chosen = raw or default_period
    validate_period(chosen)
    return chosen


def _find_workbook_by_stem(directory: str, stem: str) -> str | None:
    """Find <stem>.xlsx or <stem>.xlsm in directory (preferring .xlsx)."""
    for ext in (".xlsx", ".xlsm"):
        candidate = os.path.join(directory, f"{stem}{ext}")
        if os.path.isfile(candidate):
            return os.path.abspath(candidate)
    return None


def _find_2025_workbook(inputs_root: str) -> str | None:
    """Locate the optional 2025 baseline workbook inside 02_inputs/2025/."""
    dir_2025 = os.path.join(inputs_root, "2025")
    if not os.path.isdir(dir_2025):
        return None
    for preferred in ("2025_FS", "2025_DOAU_Master"):
        found = _find_workbook_by_stem(dir_2025, preferred)
        if found:
            return found

    candidates = [
        f
        for ext in ("*.xlsx", "*.xlsm")
        for f in glob.glob(os.path.join(dir_2025, ext))
        if not os.path.basename(f).startswith("~$")
    ]
    if not candidates:
        return None
    candidates.sort()
    return os.path.abspath(candidates[0])


def resolve_period_files(
    period: str,
    inputs_root: str = DEFAULT_INPUTS_ROOT,
    allow_missing_cf: bool = False,
    diag: DiagnosticReport | None = None,
) -> PeriodInputs:
    """Resolve FS, CF (optional if allow_missing_cf), and 2025 baseline workbooks for YYYY-MM."""
    year, month = validate_period(period)
    year_dir = os.path.join(inputs_root, str(year))
    if not os.path.isdir(year_dir):
        raise MissingDataError(
            what=f"Year folder for {period} not found",
            where=year_dir,
            why="Normalized monthly FS and CF workbooks must live under 02_inputs/<YYYY>/.",
            fix_hint=(
                f"Drop raw file into 01_raw_drop/{period}/ and run: "
                f"python -m src.report.prepare_monthly_input --period {period}"
            ),
        )

    fs_path = _find_workbook_by_stem(year_dir, f"{period}_FS")
    if not fs_path:
        raise MissingDataError(
            what=f"Missing normalized FS workbook: {period}_FS.xlsm",
            where=year_dir,
            why="Main Financial Statement workbook is required for P&L, BS, AR/AP, INV, GP, and Sales.",
            fix_hint=(
                f"Drop raw FS file into 01_raw_drop/{period}/ and run: "
                f"python -m src.report.prepare_monthly_input --period {period}"
            ),
        )
    if diag:
        diag.ok("File", fs_path, f"Found normalized FS workbook for {period}")

    cf_path = _find_workbook_by_stem(year_dir, f"{period}_CF")
    if not cf_path:
        # Fallback: check if 'CF' sheet is embedded inside fs_path
        import openpyxl
        wb_fs_check = openpyxl.load_workbook(fs_path, read_only=True)
        has_embedded_cf = "CF" in wb_fs_check.sheetnames
        wb_fs_check.close()
        if has_embedded_cf:
            cf_path = fs_path
            if diag:
                diag.ok("Sheet", f"{os.path.basename(fs_path)} -> CF", "Using embedded 'CF' sheet from FS workbook")
        elif not allow_missing_cf:
            raise MissingDataError(
                what=f"Missing Cash Flow workbook: {period}_CF.xlsm",
                where=year_dir,
                why="Cash Flow Statement & EBITDA schedule require YYYY-MM_CF.xlsm (or an embedded 'CF' sheet in FS).",
                fix_hint=(
                    f"Place {period}_CF.xlsm in {year_dir}, OR re-run with --allow-missing-cf "
                    "to generate the report with Cash Flow marked as Pending."
                ),
            )
        elif diag:
            diag.warn(
                "File",
                os.path.join(year_dir, f"{period}_CF.xlsm"),
                f"Cash Flow workbook for {period} is missing; continuing with --allow-missing-cf (Cash Flow will show Pending).",
                fix_hint=f"When ready, place {period}_CF.xlsm in {year_dir} and re-run without --allow-missing-cf.",
            )
    elif diag:
        diag.ok("File", cf_path, f"Found normalized CF workbook for {period}")

    y2025_path = _find_2025_workbook(inputs_root)
    if diag:
        if y2025_path:
            diag.ok("File", y2025_path, "Found 2025 baseline workbook")
        else:
            diag.ok("Sheet", f"{os.path.basename(fs_path)} -> 004-DOAU-2025", "Using embedded 2025 baseline from FS workbook")

    return PeriodInputs(
        period=period,
        year=year,
        month=month,
        fs_path=fs_path,
        cf_path=cf_path,
        y2025_path=y2025_path,
    )
