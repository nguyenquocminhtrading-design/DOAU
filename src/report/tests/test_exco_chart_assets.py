import html
import json
import re
from pathlib import Path

from src.report.chart_assets import export_inline_chart_svgs
from src.report.generate_exco_report import generate_exco_report

from exco_fixture import make_exco_data


def _write_fixture(tmp_path: Path) -> Path:
    data_path = tmp_path / "extracted_data.json"
    data_path.write_text(json.dumps(make_exco_data()), encoding="utf-8")
    return data_path


def test_exco_report_generates_15_slides_and_structured_chart_assets(tmp_path: Path):
    data_path = _write_fixture(tmp_path)
    report_path = tmp_path / "report.html"

    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")

    assert report.count('<div class="exco-slide-container') == 15
    assert "15 / 15" in report
    assert "Table of Contents" in report
    assert "Working Capital &amp; CCC" not in report
    assert "DSO" not in report
    assert "40.0% of Feb Total Revenue at 4.0% GM" in report
    assert "Current and 1–30 DPD" in report
    assert "net 61+" in report
    assert "credit balance needs reconciliation" in report
    assert "Appendix: reconciliations, definitions and source basis" not in report
    assert "Decisions &amp; Actions" not in report
    assert "Feb 2027" in report
    assert "Nov 2026" not in report
    assert "&amp;amp;" not in report
    assert report.count("data-chart-spec=") == 12

    chart_assets = export_inline_chart_svgs(report_path, tmp_path / "charts")
    assert len(chart_assets) == 12
    first_chart = chart_assets[0].read_text(encoding="utf-8")
    assert 'viewBox="0 0 620 386"' in first_chart
    assert 'width="620"' in first_chart
    assert 'height="386"' in first_chart
    assert "data-chart-spec=" in first_chart


def test_exco_chart_specs_are_valid_json(tmp_path: Path):
    data_path = _write_fixture(tmp_path)
    report_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    specs = re.findall(r'data-chart-spec="([^"]+)"', report)
    assert len(specs) == 12
    kinds = []
    for raw in specs:
        spec = json.loads(html.unescape(raw))
        assert spec["title"]
        assert spec["kind"] in ("column", "bar", "waterfall")
        kinds.append(spec["kind"])
        if spec["kind"] == "waterfall":
            assert len(spec["steps"]) >= 5
        else:
            assert spec["categories"]
            assert spec["series"]
    assert kinds.count("waterfall") == 1
    assert kinds.count("bar") == 3
    assert kinds.count("column") == 8


def test_logo_asset_is_transparent_and_report_uses_it():
    from PIL import Image

    from src.report.generate_exco_report import generate_exco_report

    logo_path = (
        Path(__file__).resolve().parents[3] / "templates" / "dan-d-pak-no-bg.png"
    )
    assert logo_path.is_file()
    with Image.open(logo_path) as im:
        rgba = im.convert("RGBA")
        assert rgba.getpixel((0, 0))[3] == 0
        assert rgba.getpixel((rgba.width - 1, rgba.height - 1))[3] == 0
        assert rgba.getchannel("A").histogram()[0] > 1000


def test_cashflow_snapshot_has_no_balance_sheet_text_and_slide3_has_single_table(
    tmp_path: Path,
):
    data_path = _write_fixture(tmp_path)
    report_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    slides = report.split('<div class="exco-slide-container')
    slide3 = slides[3]
    slide14 = slides[14]
    assert slide3.count("<table") == 1
    assert "Gross Profit — 2026 vs 2027" in slide3
    assert "Cash Flow Snapshot" in slide14
    for forbidden in (
        "Balance Sheet",
        "BS Cash",
        "Total Assets",
        "Total Liabilities",
        "Total Equity",
    ):
        assert forbidden not in slide14, forbidden
    assert "Closing Cash" in slide14 and "Net CFO" in slide14


def test_requested_chart_table_and_thankyou_tweaks(tmp_path: Path):
    data_path = _write_fixture(tmp_path)
    report_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    raw_slides = report.split('<div class="exco-slide-container')
    slide4 = html.unescape(raw_slides[4])
    slide8 = html.unescape(raw_slides[8])
    slide10 = html.unescape(raw_slides[10])
    slide15 = html.unescape(raw_slides[15])

    assert "Cumulative YTD EBITDA — 2026 vs 2027" in slide4
    assert "Cumulative YTD Revenue & EBITDA" not in slide4
    spec4 = json.loads(
        html.unescape(re.findall(r'data-chart-spec="([^"]+)"', raw_slides[4])[0])
    )
    assert len(spec4["series"]) == 2
    assert all("EBITDA" in s["name"] for s in spec4["series"])
    assert not any("Revenue" in s["name"] for s in spec4["series"])

    spec8 = json.loads(
        html.unescape(re.findall(r'data-chart-spec="([^"]+)"', raw_slides[8])[0])
    )
    assert spec8["categories"] == ["Rev Feb", "Rev YTD", "GP Feb", "GP YTD"]
    assert not any("EBITDA" in c for c in spec8["categories"])

    assert "Mix 25" not in slide10
    assert "YTD mix shown in the table above" not in report

    assert "thankyou-bg" in slide15
    assert "thankyou-overlay" in slide15
    assert "data:image/" in slide15
    assert "Thank You" in slide15


def test_mix_yoy_paths_render_tables_and_diverging_charts(tmp_path: Path):
    data = make_exco_data()
    data["sales_mix_yoy"] = {
        "available": True,
        "items": [
            {
                "name": "Almond, Raw",
                "sales_2025": 200_000.0,
                "share_2025": 0.20,
                "sales_2026": 420_000.0,
                "share_2026": 0.42,
                "delta_share_pp": 22.0,
                "gm_pct_2026": 0.05,
            },
            {
                "name": "Cashew, Roasted",
                "sales_2025": 250_000.0,
                "share_2025": 0.25,
                "sales_2026": 180_000.0,
                "share_2026": 0.18,
                "delta_share_pp": -7.0,
                "gm_pct_2026": 0.22,
            },
        ],
        "customers": [
            {
                "name": "Wal-Mart Stores, Inc.",
                "sales_2025": 300_000.0,
                "share_2025": 0.30,
                "sales_2026": 500_000.0,
                "share_2026": 0.50,
                "delta_share_pp": 20.0,
                "gm_pct_2026": 0.05,
            },
            {
                "name": "Imlak'esh Organics",
                "sales_2025": 200_000.0,
                "share_2025": 0.20,
                "sales_2026": 120_000.0,
                "share_2026": 0.12,
                "delta_share_pp": -8.0,
                "gm_pct_2026": 0.12,
            },
        ],
    }
    data_path = tmp_path / "mix.json"
    data_path.write_text(json.dumps(data), encoding="utf-8")
    report_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    assert "SKU Mix Shift" in report
    assert "Customer Mix Shift" in report
    assert "Top 5 SKUs — Feb 2026" in report
    assert "Top 5 SKUs — Feb 2027" in report
    assert "Top 5 Customers — Feb 2026" in report
    assert "Top 5 Customers — Feb 2027" in report
    assert "Top 8 SKUs — Sales Mix" not in report
    assert "Top 8 Customers — Sales Mix" not in report
    assert report.count("data-chart-spec=") == 12
