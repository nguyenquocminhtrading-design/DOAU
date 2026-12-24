"""Formatting helpers shared by the Exco report generator, charts and insights."""

from __future__ import annotations

import html


def esc(value: object) -> str:
    return html.escape(str(value if value is not None else ""), quote=True)


def fmt_k(val: float | int | None) -> str:
    """Format a USD amount in thousands (parentheses for negatives)."""
    if val is None:
        return "—"
    num = float(val)
    if abs(num) >= 1_000_000:
        m = num / 1_000_000.0
        return f"(${abs(m):,.2f}M)" if num < 0 else f"${m:,.2f}M"
    v = num / 1000.0
    if num < 0:
        return f"(${abs(v):,.0f}K)"
    return f"${v:,.0f}K"


def fmt_m(val: float | int | None) -> str:
    """Format a USD amount in millions (parentheses for negatives)."""
    if val is None:
        return "—"
    m = float(val) / 1_000_000.0
    if m < 0:
        return f"(${abs(m):,.2f}M)"
    return f"${m:,.2f}M"


def fmt_delta(val: float | int | None) -> str:
    if val is None:
        return "—"
    num = float(val)
    if abs(num) >= 1_000_000:
        return fmt_m(num)
    return fmt_k(num)


def pct(frac: float | int | None, decimals: int = 1) -> str:
    """Format a fraction (0.123 -> 12.3%)."""
    if frac is None:
        return "—"
    return f"{float(frac) * 100:.{decimals}f}%"


def pct_change(cur: float | int | None, pri: float | int | None) -> float | None:
    if cur is None or pri in (None, 0):
        return None
    return (float(cur) - float(pri)) / float(pri)
