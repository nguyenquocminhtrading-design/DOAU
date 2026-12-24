from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl
import pytest

from src.report.aging_scope import (
    AP_INTERCOMPANY_EXCLUDES,
    AR_INTERCOMPANY_EXCLUDES,
    is_explicit_intercompany,
    is_intercompany_row,
    normalize_entity_name,
    resolve_ex_intercompany_buckets,
)
from src.report.build_viz_workbook import (
    find_aging_summary_rows,
    find_aging_total_row,
    inspect_aging_layout,
)
from src.report.exco_charts import aging_svg
from src.report.exco_insights import (
    aging_buckets,
    aging_bullets,
    aging_rows,
    title_aging,
)


def test_explicit_intercompany_scope_is_side_specific_and_normalized():
    assert normalize_entity_name("DOF - Vietnam") == normalize_entity_name(
        "DOF Vietnam"
    )
    for name in AR_INTERCOMPANY_EXCLUDES:
        assert is_explicit_intercompany(name, "ar")
        assert is_intercompany_row({"name": name, "nature": "3rd Party"}, "ar")
    for name in AP_INTERCOMPANY_EXCLUDES:
        assert is_explicit_intercompany(name, "ap")
        assert is_intercompany_row({"name": name, "kind": "AP"}, "ap")

    assert not is_explicit_intercompany("An Dien Foods Co., Ltd", "ar")
    assert not is_explicit_intercompany("An Dien Foods JSC", "ap")
    assert is_intercompany_row({"name": "Other Entity", "nature": "Interco"}, "ar")
    assert is_intercompany_row({"name": "Other Entity", "kind": "Interco"}, "ap")
    assert not is_intercompany_row(
        {"name": "Valley Pride", "kind": "Advance to supplier"}, "ap"
    )


def test_resolve_ex_intercompany_buckets_combines_ap_advances_when_explicit_key_missing():
    aging = {
        "third_party_buckets": {
            "current": 500.0,
            "d1_30": 0.0,
            "d31_60": 0.0,
            "d61_90": 0.0,
            "over90": 0.0,
            "total": 500.0,
        },
        "advances_buckets": {
            "current": 0.0,
            "d1_30": 0.0,
            "d31_60": 0.0,
            "d61_90": 0.0,
            "over90": -100.0,
            "total": -100.0,
        },
    }
    combined = resolve_ex_intercompany_buckets(aging, "ap")
    assert combined["current"] == 500.0
    assert combined["over90"] == -100.0
    assert combined["total"] == 400.0
    assert resolve_ex_intercompany_buckets(aging, "ar")["total"] == 500.0

    explicit = {"ex_intercompany_buckets": {"current": 7.0, "total": 7.0}}
    assert resolve_ex_intercompany_buckets(explicit, "ap")["total"] == 7.0


def test_inspect_aging_layout_handles_shifted_and_legacy_headers():
    wb = openpyxl.Workbook()
    ws_new = wb.active
    ws_new.title = "AP_NEW"
    ws_new.append(
        [
            "Kind",
            "Name",
            "Current",
            "1 - 30",
            "31 - 60",
            "61 - 90",
            "> 90",
            "TOTAL",
            "Kind",
        ]
    )
    ws_new.append(["AP", "TOTAL", 0, 0, 0, 0, 0, 0, None])
    ws_new.append([None] * 5 + ["Advance to supplier", None, -100, None])
    ws_new.append([None] * 5 + ["Interco", None, 50, None])
    ws_new.append([None] * 5 + ["payable to 3rd", None, 50, None])

    layout_new = inspect_aging_layout(ws_new)
    assert layout_new["name"] == 2
    assert layout_new["class"] == 9
    assert (layout_new["current"], layout_new["over90"], layout_new["total"]) == (
        3,
        7,
        8,
    )
    total_row = find_aging_total_row(ws_new, layout_new["name"])
    assert total_row == 2
    assert find_aging_summary_rows(ws_new, total_row, "ap") == {
        "advances": 3,
        "intercompany": 4,
        "payable_3rd": 5,
    }

    ws_ar_new = wb.create_sheet("AR_NEW")
    ws_ar_new.append(
        [
            "Kind",
            "Name",
            "Current",
            "1 - 30",
            "31 - 60",
            "61 - 90",
            "> 90",
            "TOTAL",
            None,
            None,
            None,
            None,
            None,
            "Nature",
        ]
    )
    assert inspect_aging_layout(ws_ar_new)["class"] == 14

    ws_old = wb.create_sheet("AP_OLD")
    ws_old.append(
        [
            "Name",
            "Current",
            None,
            "1 - 30",
            None,
            "31 - 60",
            None,
            "61 - 90",
            None,
            "> 90",
            None,
            "TOTAL",
            "Kind",
        ]
    )
    ws_old.append(["TOTAL", 0, None, 0, None, 0, None, 0, None, 0, None, 0, None])
    ws_old.append(
        ["not a summary", 0, None, 0, None, 0, None, 0, None, 0, None, 0, None]
    )
    layout_old = inspect_aging_layout(ws_old)
    assert layout_old["name"] == 1
    assert layout_old["class"] == 13
    assert (layout_old["current"], layout_old["over90"], layout_old["total"]) == (
        2,
        10,
        12,
    )


def _negative_ap_data() -> dict:
    return {
        "ar_aging": {
            "ex_intercompany_buckets": {
                "current": 732_992.81,
                "d1_30": 1_250_722.70,
                "d31_60": 88_628.74,
                "d61_90": -37_657.60,
                "over90": 237_088.12,
                "total": 2_271_774.77,
            },
            "rows": [
                {
                    "name": "East Pacific Foods Ltd Company",
                    "current": 0.0,
                    "d1_30": 0.0,
                    "d31_60": 0.0,
                    "d61_90": 77_869.50,
                    "over90": 0.0,
                    "total": 77_869.50,
                    "nature": "3rd Party",
                },
                {
                    "name": "99 Cents Stores",
                    "current": -11_106.40,
                    "d1_30": -11_106.40,
                    "d31_60": 0.0,
                    "d61_90": -11_106.40,
                    "over90": 122_170.40,
                    "total": 88_851.20,
                    "nature": "3rd Party",
                },
            ],
        },
        "ap_aging": {
            "ex_intercompany_buckets": {
                "current": 1_223_540.67,
                "d1_30": 678_787.46,
                "d31_60": 160_000.30,
                "d61_90": 14_634.40,
                "over90": -4_585_443.14,
                "total": -2_508_480.31,
            },
            "rows": [
                {
                    "name": "An Dien Foods Co., Ltd",
                    "kind": "Interco",
                    "current": 0.0,
                    "d1_30": 0.0,
                    "d31_60": 0.0,
                    "d61_90": 0.0,
                    "over90": -1_570.40,
                    "total": -1_570.40,
                },
                {
                    "name": "AC Horn",
                    "kind": "Advance to supplier",
                    "current": 0.0,
                    "d1_30": 0.0,
                    "d31_60": 0.0,
                    "d61_90": 0.0,
                    "over90": -2_000_340.14,
                    "total": -2_000_340.14,
                },
                {
                    "name": "Patterson Nut",
                    "kind": "3rd Party",
                    "current": 209_437.00,
                    "d1_30": 0.0,
                    "d31_60": 0.0,
                    "d61_90": 0.0,
                    "over90": 0.0,
                    "total": 209_437.00,
                },
            ],
        },
    }


def test_aging_rows_excludes_scope_names_but_keeps_ap_advances_for_exco():
    data = _negative_ap_data()

    ar_top, _ar_other, _ar_buckets = aging_rows(data, "ar")
    assert [row["name"] for row in ar_top] == ["99 Cents Stores"]

    ap_top, ap_other, ap_buckets = aging_rows(data, "ap")
    names = [row["name"] for row in ap_top]
    assert "An Dien Foods Co., Ltd" not in names
    assert "AC Horn" in names
    assert ap_buckets["total"] == pytest.approx(-2_508_480.31)
    assert ap_other == pytest.approx(-2_508_480.31 - 209_437.00 + 2_000_340.14)


def test_negative_ap_aging_title_bullets_and_chart_labels_avoid_meaningless_pct():
    data = _negative_ap_data()
    buckets = aging_buckets(data, "ap")
    assert buckets["total"] == pytest.approx(-2_508_480.31)

    title = title_aging(data, "ap")
    assert "AP ex-interco net ($2.51M)" in title
    assert "($4.59M) >90d credits" in title

    bullets = aging_bullets(data, "ap")
    assert any("Net AP position" in bullet for bullet in bullets)
    assert not any("of net 3rd-party AP" in bullet for bullet in bullets)

    from html import unescape

    svg = aging_svg(data, "ap")
    match = re.search(r'data-chart-spec="([^"]+)"', svg)
    assert match
    spec = json.loads(unescape(match.group(1)))
    labels = (
        spec["series"][0]["point_labels"]
        if "series" in spec
        else spec["series"][0]["point_labels"]
    )
    assert labels[-1] == "($4.59M)"
    assert all("%" not in label for label in labels)
    assert spec["title"] == "AP Aging excl. Intercompany ($K)"
