"""Shared debugging, structured logging, and pre-flight diagnostic reporting for DOAU."""

from __future__ import annotations

import logging
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import List


class MissingDataError(Exception):
    """Structured error explaining exactly what is missing, where, why, and how to fix it."""

    def __init__(self, what: str, where: str, why: str, fix_hint: str):
        self.what = what
        self.where = where
        self.why = why
        self.fix_hint = fix_hint
        super().__init__(self.format_message())

    def format_message(self) -> str:
        border = "=" * 72
        return (
            f"\n{border}\n"
            f"[MISSING / ERROR] {self.what}\n"
            f"  * Where    : {self.where}\n"
            f"  * Why      : {self.why}\n"
            f"  * Fix Hint : {self.fix_hint}\n"
            f"{border}"
        )


@dataclass
class DiagnosticItem:
    level: str  # OK | WARN | MISSING | ERROR
    component: str  # File | Sheet | Column | Formula | Reconciliation | Pipeline
    target: str
    message: str
    fix_hint: str = ""


@dataclass
class DiagnosticReport:
    """Collects validation/debugging checks and renders preflight_check_<YYYY-MM>.md."""

    period: str
    step: str
    items: List[DiagnosticItem] = field(default_factory=list)
    created_at: str = field(default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

    def add(self, level: str, component: str, target: str, message: str, fix_hint: str = "") -> None:
        self.items.append(
            DiagnosticItem(
                level=level.upper(),
                component=component,
                target=target,
                message=message,
                fix_hint=fix_hint,
            )
        )

    def ok(self, component: str, target: str, message: str) -> None:
        self.add("OK", component, target, message)

    def warn(self, component: str, target: str, message: str, fix_hint: str = "") -> None:
        self.add("WARN", component, target, message, fix_hint)

    def missing(self, component: str, target: str, message: str, fix_hint: str = "") -> None:
        self.add("MISSING", component, target, message, fix_hint)

    def error(self, component: str, target: str, message: str, fix_hint: str = "") -> None:
        self.add("ERROR", component, target, message, fix_hint)

    @property
    def has_blocking_issues(self) -> bool:
        return any(i.level in ("MISSING", "ERROR") for i in self.items)

    @property
    def has_warnings(self) -> bool:
        return any(i.level == "WARN" for i in self.items)

    def counts(self) -> dict[str, int]:
        counts = {"OK": 0, "WARN": 0, "MISSING": 0, "ERROR": 0}
        for item in self.items:
            counts[item.level] = counts.get(item.level, 0) + 1
        return counts

    def print_summary(self, logger: logging.Logger) -> None:
        c = self.counts()
        logger.info("-" * 70)
        logger.info(
            "PRE-FLIGHT SUMMARY (%s | %s): OK=%d | WARN=%d | MISSING=%d | ERROR=%d",
            self.period,
            self.step,
            c["OK"],
            c["WARN"],
            c["MISSING"],
            c["ERROR"],
        )
        for item in self.items:
            if item.level == "OK":
                logger.debug("[OK] [%s] %s: %s", item.component, item.target, item.message)
            else:
                log_fn = logger.warning if item.level == "WARN" else logger.error
                log_fn("[%s] [%s] %s -> %s", item.level, item.component, item.target, item.message)
                if item.fix_hint:
                    log_fn("    [FIX HINT] %s", item.fix_hint)
        logger.info("-" * 70)

    def write_markdown(self, output_path: Path) -> Path:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        c = self.counts()
        status_badge = "PASS" if not self.has_blocking_issues else "ACTION REQUIRED"
        if not self.has_blocking_issues and self.has_warnings:
            status_badge = "PASS WITH WARNINGS"

        lines = [
            f"# DOAU Pre-Flight Health Check — `{self.period}` ({self.step})",
            "",
            f"- **Generated:** {self.created_at}",
            f"- **Overall Status:** **{status_badge}**",
            f"- **Counts:** `OK: {c['OK']}` | `WARN: {c['WARN']}` | `MISSING: {c['MISSING']}` | `ERROR: {c['ERROR']}`",
            "",
            "---",
            "",
            "## 1. Action Items (Missing / Warnings / Errors)",
            "",
        ]

        action_items = [i for i in self.items if i.level != "OK"]
        if not action_items:
            lines.append("All checks passed with no warnings or missing items.")
        else:
            lines.append("| Level | Component | Target | Issue | How to Fix |")
            lines.append("| :--- | :--- | :--- | :--- | :--- |")
            for item in action_items:
                fix = item.fix_hint.replace("|", "\\|") if item.fix_hint else "-"
                msg = item.message.replace("|", "\\|")
                tgt = item.target.replace("|", "\\|")
                lines.append(f"| **{item.level}** | {item.component} | `{tgt}` | {msg} | {fix} |")

        lines.extend([
            "",
            "---",
            "",
            "## 2. Passed Checks (`OK`)",
            "",
            "| Component | Target | Details |",
            "| :--- | :--- | :--- |",
        ])
        for item in self.items:
            if item.level == "OK":
                lines.append(f"| {item.component} | `{item.target}` | {item.message} |")

        output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return output_path


def setup_logger(name: str, log_path: Path | None = None, debug: bool = False) -> logging.Logger:
    """Create a logger that writes clean messages to stdout and detailed logs to file."""
    logger = logging.getLogger(name)
    logger.setLevel(logging.DEBUG if debug else logging.INFO)
    logger.handlers.clear()
    logger.propagate = False

    # Ensure Windows console handles UTF-8 cleanly
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    console_fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s" if debug else "%(message)s",
        datefmt="%H:%M:%S",
    )
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.DEBUG if debug else logging.INFO)
    ch.setFormatter(console_fmt)
    logger.addHandler(ch)

    if log_path is not None:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        file_fmt = logging.Formatter(
            "%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        fh = logging.FileHandler(log_path, mode="a", encoding="utf-8")
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(file_fmt)
        logger.addHandler(fh)

    return logger
