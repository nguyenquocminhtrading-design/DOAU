"""Shared intercompany scope and aging bucket helpers.

The source workbooks use a mix of layouts across months, and AR/AP entity names
differ slightly between sheets. This module centralizes the explicit
intercompany scope supplied for the DOAU Exco aging slides.
"""

from __future__ import annotations

import re
from collections.abc import Iterable, Mapping
from typing import Any

BUCKET_KEYS = ("current", "d1_30", "d31_60", "d61_90", "over90", "total")
BUCKET_PCT_KEYS = {
    "current": "current_pct",
    "d1_30": "d1_30_pct",
    "d31_60": "d31_60_pct",
    "d61_90": "d61_90_pct",
    "over90": "over90_pct",
}

AR_INTERCOMPANY_EXCLUDES: tuple[str, ...] = (
    "AN DIEN FOODS JSC",
    "Dan-D-Foods, Ltd-Canada",
    "Dan D Pak Co., Ltd (Taiwan)",
    "Dan On Charitable Foundations",
    "DOF - Vietnam",
    "DOF My Phuoc 3",
    "East Pacific Foods Ltd Company",
)

AP_INTERCOMPANY_EXCLUDES: tuple[str, ...] = (
    "An Dien Foods Co., Ltd",
    "Dan-D-Foods Ltd-Canada",
    "Dan-D-Pak, LLC",
    "DOF - MP3 branch",
    "DOF Vietnam",
)


def normalize_entity_name(value: object) -> str:
    """Normalize entity names across punctuation and whitespace variants."""
    text = str(value or "").casefold().replace("&", " and ")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return " ".join(text.split())


_EXCLUDES_BY_KIND: dict[str, frozenset[str]] = {
    "ar": frozenset(normalize_entity_name(name) for name in AR_INTERCOMPANY_EXCLUDES),
    "ap": frozenset(normalize_entity_name(name) for name in AP_INTERCOMPANY_EXCLUDES),
}


def excluded_intercompany_names(kind: str) -> tuple[str, ...]:
    kind_key = str(kind).lower()
    if kind_key == "ar":
        return AR_INTERCOMPANY_EXCLUDES
    if kind_key == "ap":
        return AP_INTERCOMPANY_EXCLUDES
    raise ValueError(f"Unsupported aging kind: {kind!r}")


def is_explicit_intercompany(name: object, kind: str) -> bool:
    kind_key = str(kind).lower()
    if kind_key not in _EXCLUDES_BY_KIND:
        raise ValueError(f"Unsupported aging kind: {kind!r}")
    return normalize_entity_name(name) in _EXCLUDES_BY_KIND[kind_key]


def is_intercompany_row(row: Mapping[str, Any], kind: str) -> bool:
    """Return True when source classification or explicit scope marks a row intercompany."""
    kind_key = str(kind).lower()
    if kind_key not in _EXCLUDES_BY_KIND:
        raise ValueError(f"Unsupported aging kind: {kind!r}")
    flag_key = "nature" if kind_key == "ar" else "kind"
    flag = str(row.get(flag_key) or "").strip().casefold()
    return "interco" in flag or is_explicit_intercompany(row.get("name"), kind_key)


def empty_buckets() -> dict[str, float]:
    return {key: 0.0 for key in BUCKET_KEYS}


def add_row_to_buckets(target: dict[str, float], row: Mapping[str, Any]) -> None:
    for key in BUCKET_KEYS:
        target[key] += float(row.get(key) or 0.0)


def sum_buckets(items: Iterable[Mapping[str, Any]]) -> dict[str, float]:
    total = empty_buckets()
    for item in items:
        for key in BUCKET_KEYS:
            total[key] += float(item.get(key) or 0.0)
    return total


def with_pcts(buckets: Mapping[str, Any]) -> dict[str, float]:
    result = {key: float(buckets.get(key) or 0.0) for key in BUCKET_KEYS}
    total = result["total"]
    if total > 0:
        for key, pct_key in BUCKET_PCT_KEYS.items():
            result[pct_key] = result[key] / total
    return result


def resolve_ex_intercompany_buckets(
    aging: Mapping[str, Any], kind: str
) -> dict[str, Any]:
    """Return the Exco aging buckets (all non-intercompany balances).

    AR has no supplier advances, so this equals third-party AR. AP keeps
    supplier advances in scope per the FA view, so it combines third-party AP
    and advances buckets while excluding intercompany only.
    """
    existing = aging.get("ex_intercompany_buckets")
    if isinstance(existing, Mapping) and existing:
        return dict(existing)
    third = aging.get("third_party_buckets") or {}
    if str(kind).lower() == "ap" and aging.get("advances_buckets"):
        return with_pcts(sum_buckets([third, aging.get("advances_buckets") or {}]))
    return dict(third)
