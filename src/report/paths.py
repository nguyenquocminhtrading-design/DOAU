"""Centralized directory and file path definitions for the DOAU 4-stage pipeline.

Lifecycle stages:
  01_raw_drop/<YYYY-MM>/      -> Raw accounting Excel files dropped monthly
  02_inputs/<YYYY>/           -> Validated, normalized YYYY-MM_FS.xlsm & YYYY-MM_CF.xlsm
  03_audit_check/<YYYY-MM>/   -> Pre-flight check MD, DOAU_Viz_YYYY-MM.xlsx, extracted_data.json
  04_reports/<YYYY-MM>/       -> Final HTML, vector PDF, and rendered_pages/ PNGs
  logs/                       -> Step-by-step execution & debug logs
  99_archive/                 -> Historical drafts and archived files
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]

RAW_DROP_DIR = REPO_ROOT / "01_raw_drop"
INPUTS_DIR = REPO_ROOT / "02_inputs"
AUDIT_CHECK_DIR = REPO_ROOT / "03_audit_check"
REPORTS_DIR = REPO_ROOT / "04_reports"
LOGS_DIR = REPO_ROOT / "logs"
TEMPLATES_DIR = REPO_ROOT / "templates"
ARCHIVE_DIR = REPO_ROOT / "99_archive"


@dataclass(frozen=True)
class PeriodDirs:
    """Resolved directory and artifact paths for a specific YYYY-MM period."""

    period: str
    year: str
    raw_drop: Path
    inputs_year: Path
    audit_check: Path
    reports: Path
    logs: Path

    @property
    def viz_xlsx(self) -> Path:
        return self.audit_check / f"DOAU_Viz_{self.period}.xlsx"

    @property
    def extracted_json(self) -> Path:
        return self.audit_check / "extracted_data.json"

    @property
    def preflight_md(self) -> Path:
        return self.audit_check / f"preflight_check_{self.period}.md"

    @property
    def report_html(self) -> Path:
        return self.reports / f"DOAU_Management_Report_{self.period}.html"

    @property
    def report_pdf(self) -> Path:
        return self.reports / f"DOAU_Management_Report_{self.period}.pdf"

    @property
    def report_vi_html(self) -> Path:
        return self.reports / f"DOAU_Management_Report_{self.period}_VI.html"

    @property
    def report_vi_pdf(self) -> Path:
        return self.reports / f"DOAU_Management_Report_{self.period}_VI.pdf"

    @property
    def exco_html(self) -> Path:
        return self.reports / f"DOAU_Exco_Report_{self.period}.html"

    @property
    def exco_pdf(self) -> Path:
        return self.reports / f"DOAU_Exco_Report_{self.period}.pdf"

    @property
    def exco_pptx(self) -> Path:
        return self.reports / f"DOAU_Exco_Report_{self.period}.pptx"

    @property
    def exco_review_md(self) -> Path:
        return self.reports / "exco_visual_review.md"

    @property
    def exco_review_json(self) -> Path:
        return self.reports / "exco_visual_review.json"

    @property
    def rendered_pages(self) -> Path:
        return self.reports / "rendered_pages"

    @property
    def chart_assets(self) -> Path:
        return self.reports / "chart_assets"


def get_period_dirs(period: str, create: bool = False) -> PeriodDirs:
    """Return PeriodDirs for a YYYY-MM period, optionally creating directories."""
    year = period.split("-")[0]
    dirs = PeriodDirs(
        period=period,
        year=year,
        raw_drop=RAW_DROP_DIR / period,
        inputs_year=INPUTS_DIR / year,
        audit_check=AUDIT_CHECK_DIR / period,
        reports=REPORTS_DIR / period,
        logs=LOGS_DIR,
    )
    if create:
        for d in (
            dirs.raw_drop,
            dirs.inputs_year,
            dirs.audit_check,
            dirs.reports,
            dirs.logs,
        ):
            d.mkdir(parents=True, exist_ok=True)
    return dirs
