import html
import json
from pathlib import Path

import openpyxl
import pytest

from src.report.exco_visual_review import METRICS_JS, _evaluate_slide
from src.report.extract_from_viz import extract_from_viz
from src.report.generate_exco_report import generate_exco_report

from exco_fixture import make_exco_data

REPO_ROOT = Path(__file__).resolve().parents[3]
NOV_DATA = REPO_ROOT / "03_audit_check" / "2026-11" / "extracted_data.json"
NOV_VIZ = REPO_ROOT / "03_audit_check" / "2026-11" / "DOAU_Viz_2026-11.xlsx"


def test_cover_has_no_kpi_chips(tmp_path: Path):
    data_path = tmp_path / "data.json"
    data_path.write_text(json.dumps(make_exco_data()), encoding="utf-8")
    report_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    slide1 = report.split('<div class="exco-slide-container')[1]
    assert "cover-chips" not in slide1
    assert "cover-chip" not in slide1
    for forbidden in ("MoM", "YTD EBITDA", "GM -"):
        assert forbidden not in slide1
    assert "DAN-D FOODS / DOAU" in slide1
    assert "Monthly Exco Report" in slide1


def test_visual_review_cover_fails_on_chips_or_kpi_text():
    base = {
        "is_cover": True,
        "cover_svg_count": 0,
        "cover_chip_count": 0,
        "cover_kpi_text_count": 0,
    }
    assert _evaluate_slide(1, base, set(), set(), {15})["status"] == "PASS"
    chip = _evaluate_slide(1, {**base, "cover_chip_count": 1}, set(), set(), {15})
    assert chip["status"] == "FAIL"
    assert any("KPI chip" in item for item in chip["fails"])
    kpi = _evaluate_slide(1, {**base, "cover_kpi_text_count": 1}, set(), set(), {15})
    assert kpi["status"] == "FAIL"
    assert any("KPI chip text" in item for item in kpi["fails"])


def test_cover_kpi_js_regex_uses_single_backslash_escapes():
    assert r"/\bMoM\b|EBITDA|\bGM\s*[-+$]/" in METRICS_JS
    assert r"\\bMoM" not in METRICS_JS


@pytest.mark.skipif(
    not NOV_DATA.is_file(), reason="2026-11 extracted_data.json not present"
)
def test_nov_2026_slide6_slide7_show_top5_tables_and_keep_mix_charts(
    tmp_path: Path,
):
    data = json.loads(NOV_DATA.read_text(encoding="utf-8"))
    data_path = tmp_path / "nov.json"
    data_path.write_text(json.dumps(data), encoding="utf-8")
    report_path = tmp_path / "nov.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    slides = report.split('<div class="exco-slide-container')
    slide6 = html.unescape(slides[6])
    slide7 = html.unescape(slides[7])

    assert slide6.count("<table") == 2
    assert slide7.count("<table") == 2
    assert "Top 8 SKUs — Sales Mix" not in slide6
    assert "Top 8 Customers — Sales Mix" not in slide7

    assert "Top 5 SKUs — Nov 2025 (Third-Party Eligible)" in slide6
    assert "Top 5 SKUs — Nov 2026 (Third-Party Eligible)" in slide6
    for expected in (
        "Almond, Hickory Smoke 30 x 75g",
        "Peanuts, Butter Stock DR Honey Roasted Splits 30 lbs",
        "Cashew, Everything Bagel 12x7oz/200g GV",
        "Pistachio, Meat DR No Salt 25 lbs",
        "Raisin, Japan 28x400g",
        "Almond, NP EXTRA #1 27/30 Unpasteurized",
        "Almond, Raw Carmel Unpasteurised 25lb",
        "Cashew, Dry Roasted Salted 25 lbs",
        "Almond, Natural Raw 25oz/4 (Great Value)",
        "Peanuts, Butter Stock DR NS Hunter Dark Splits 30 lbs",
        "$118K",
        "$895K",
        "SKU Mix Shift — Δ share (pp)",
    ):
        assert expected in slide6, expected

    assert "Top 5 Customers — Nov 2025 (Third-Party Eligible)" in slide7
    assert "Top 5 Customers — Nov 2026 (Third-Party Eligible)" in slide7
    for expected in (
        "Falcon Trading Co., Inc. & SunRidge Farms",
        "Dollarama",
        "Walmart Canada Corp.",
        "Pockets Chocolates",
        "Kobe Bussan",
        "Long An Food Processing Export Joint Stoc",
        "Natural Grocers",
        "Yanching",
        "$153K",
        "$168K",
        "Customer Mix Shift — Δ share (pp)",
    ):
        assert expected in slide7, expected
    assert "$0K" not in slide6 and "$0K" not in slide7


@pytest.mark.skipif(not NOV_VIZ.is_file(), reason="2026-11 Viz workbook not present")
def test_extract_sales_top5_nov_from_viz(tmp_path: Path):
    data = extract_from_viz(str(NOV_VIZ), str(tmp_path / "extracted.json"))
    top5 = data["sales_top5_nov"]
    assert top5["available"] is True
    assert data["data_quality"]["sales_top5_nov_available"] is True
    top5_checks = data["data_quality"]["twelve_month_check"]["sales_top5_checks"]
    assert len(top5_checks) == 8
    assert all(status == "PASS" for status in top5_checks.values())

    assert [round(r["sales"], 2) for r in top5["skus_2025"]] == [
        117556.80,
        113886.00,
        89126.40,
        81200.00,
        44814.00,
    ]
    assert [round(r["sales"], 2) for r in top5["skus_2026"]] == [
        895400.00,
        134750.00,
        117705.00,
        75443.72,
        74001.90,
    ]
    assert [round(r["sales"], 2) for r in top5["customers_2025"]] == [
        153450.60,
        146587.20,
        89126.40,
        81200.00,
        44814.00,
    ]
    assert [round(r["sales"], 2) for r in top5["customers_2026"]] == [
        895400.00,
        168105.00,
        142841.10,
        135046.50,
        134750.00,
    ]
    assert top5["skus_2026"][0]["name"] == "Almond, NP EXTRA #1 27/30 Unpasteurized"
    assert top5["skus_2026"][0]["share"] == pytest.approx(0.4428, abs=0.001)
    assert top5["skus_2026"][0]["gm_pct"] == pytest.approx(0.0172, abs=0.001)
    assert (
        top5["customers_2026"][0]["name"] == "Long An Food Processing Export Joint Stoc"
    )
    assert sum(r["sales"] for r in top5["skus_2025"]) == pytest.approx(
        446583.20, abs=0.01
    )
    assert sum(r["sales"] for r in top5["skus_2026"]) == pytest.approx(
        1297300.62, abs=0.01
    )
    assert sum(r["sales"] for r in top5["customers_2026"]) == pytest.approx(
        1476142.60, abs=0.01
    )


@pytest.mark.skipif(not NOV_VIZ.is_file(), reason="2026-11 Viz workbook not present")
def test_viz_has_sales_top5_sheet_checks_figure_rows_and_audit():
    wb = openpyxl.load_workbook(NOV_VIZ, data_only=True, read_only=True)
    try:
        assert "Sales_Top5_Nov" in wb.sheetnames
        ws_top = wb["Sales_Top5_Nov"]
        assert ws_top.cell(3, 2).value == "READY"
        assert ws_top.cell(5, 2).value == (
            "1a926d69f9e97ac6b7649a9600ded5aba6335577bda8bed9172da2e920e453c7"
        )
        ws_check = wb["12M_Check"]
        top5_rows = [
            (str(r[0]), r[3])
            for r in ws_check.iter_rows(min_col=1, max_col=4, values_only=True)
            if r[0] and str(r[0]).startswith("Top 5 ")
        ]
        assert len(top5_rows) == 8
        assert all(status == "PASS" for _, status in top5_rows)
        ws_fig = wb["Figure_Calc"]
        fig_rows = {
            str(r[0]): r
            for r in ws_fig.iter_rows(min_col=1, max_col=9, values_only=True)
            if r[0]
        }
        assert fig_rows["EXCO-S6-T05"][7] == pytest.approx(1297300.62, abs=0.01)
        assert fig_rows["EXCO-S7-T05"][7] == pytest.approx(1476142.60, abs=0.01)
        ws_audit = wb["Audit_Log"]
        audit_ids = [
            str(r[0])
            for r in ws_audit.iter_rows(min_col=1, max_col=9, values_only=True)
            if r[0]
        ]
        assert sum(1 for a in audit_ids if a.startswith("sales_top5_")) == 4
    finally:
        wb.close()
