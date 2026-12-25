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
    assert "Top SKU = 40.0% of tracked Feb sales at only 4.0% GM" in report
    assert "Current and 1–30 DPD = 75% of AR; net 61+ DPD $300K" in report
    assert "83% of AP is current; $100K &gt;90 DPD needs reconciliation" in report
    assert "Appendix: reconciliations, definitions and source basis" not in report
    assert "Decisions &amp; Actions" not in report
    assert "Feb 2027" in report
    assert "Nov 2026" not in report
    assert "&amp;amp;" not in report
    assert report.count("data-chart-spec=") == 12

    chart_assets = export_inline_chart_svgs(report_path, tmp_path / "charts")
    assert len(chart_assets) == 12
    first_chart = chart_assets[0].read_text(encoding="utf-8")
    assert 'viewBox="0 0 620 270"' in first_chart
    assert 'width="620"' in first_chart
    assert 'height="270"' in first_chart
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
    assert kinds.count("waterfall") == 2
    assert kinds.count("bar") == 3
    assert kinds.count("column") == 7
