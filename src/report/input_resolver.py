"""Deterministic period-based input file resolver for DOAU financial workbooks.

Expected directory layout under ``inputs/``:
- ``inputs/2025/``: 2025 historical baseline workbook (e.g. ``2025_FS.xlsm``).
- ``inputs/<YYYY>/``: Monthly 2026+ workbooks named ``YYYY-MM_FS.xlsm`` (or ``.xlsx``)
  and ``YYYY-MM_CF.xlsm`` (or ``.xlsx``).
"""

from __future__ import annotations

import glob
import os
import re
from dataclasses import dataclass

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
DEFAULT_INPUTS_ROOT = os.path.join(REPO_ROOT, "inputs")
PERIOD_PATTERN = re.compile(r"^(\d{4})-(0[1-9]|1[0-2])$")


@dataclass(frozen=True)
class PeriodInputs:
    """Resolved absolute workbook paths for a given reporting period (YYYY-MM)."""

    period: str
    year: int
    month: int
    fs_path: str
    cf_path: str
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
    """Find <stem>.xlsm or <stem>.xlsx in directory (preferring .xlsm)."""
    for ext in (".xlsm", ".xlsx"):
        candidate = os.path.join(directory, f"{stem}{ext}")
        if os.path.isfile(candidate):
            return os.path.abspath(candidate)
    return None


def _find_2025_workbook(inputs_root: str) -> str:
    """Locate the 2025 baseline workbook inside inputs/2025/."""
    dir_2025 = os.path.join(inputs_root, "2025")
    if not os.path.isdir(dir_2025):
        raise FileNotFoundError(
            f"2025 comparison folder not found: {dir_2025}. "
            "Create inputs/2025/ and place the 2025 baseline workbook there."
        )
    for preferred in ("2025_FS", "2025_DOAU_Master"):
        found = _find_workbook_by_stem(dir_2025, preferred)
        if found:
            return found

    candidates = [
        f
        for ext in ("*.xlsm", "*.xlsx")
        for f in glob.glob(os.path.join(dir_2025, ext))
        if not os.path.basename(f).startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError(f"No Excel workbook (.xlsm/.xlsx) found in {dir_2025}")
    candidates.sort()
    return os.path.abspath(candidates[0])


def resolve_period_files(
    period: str,
    inputs_root: str = DEFAULT_INPUTS_ROOT,
) -> PeriodInputs:
    """Resolve FS, CF, and 2025 baseline workbooks for a given YYYY-MM period."""
    year, month = validate_period(period)
    year_dir = os.path.join(inputs_root, str(year))
    if not os.path.isdir(year_dir):
        raise FileNotFoundError(
            f"Year folder not found: {year_dir}. Expected inputs/{year}/{period}_FS.xlsm"
        )

    fs_path = _find_workbook_by_stem(year_dir, f"{period}_FS")
    if not fs_path:
        raise FileNotFoundError(
            f"Missing FS workbook for {period} in {year_dir}. "
            f"Expected {period}_FS.xlsm or {period}_FS.xlsx."
        )

    cf_path = _find_workbook_by_stem(year_dir, f"{period}_CF")
    if not cf_path:
        raise FileNotFoundError(
            f"Missing CF workbook for {period} in {year_dir}. "
            f"Expected {period}_CF.xlsm or {period}_CF.xlsx."
        )

    y2025_path = _find_2025_workbook(inputs_root)
    return PeriodInputs(
        period=period,
        year=year,
        month=month,
        fs_path=fs_path,
        cf_path=cf_path,
        y2025_path=y2025_path,
    )
