from pathlib import Path

import pytest

from src.report.chart_assets import export_inline_chart_svgs


def test_exports_each_inline_svg_as_standalone_editable_asset(tmp_path: Path):
    report = tmp_path / "2026-11" / "report.html"
    report.parent.mkdir()
    report.write_text(
        '<html><svg class="report-chart" viewBox="0 0 360 120" width="100%" height="120px">'
        '<text x="1" y="12">Revenue</text></svg>'
        '<svg viewBox="0, 0, 540, 270"><circle cx="10" cy="10" r="5"/></svg></html>',
        encoding="utf-8",
    )

    assets = export_inline_chart_svgs(report)

    assert [asset.name for asset in assets] == [
        "report_chart_01.svg",
        "report_chart_02.svg",
    ]
    first = assets[0].read_text(encoding="utf-8")
    assert 'xmlns="http://www.w3.org/2000/svg"' in first
    assert 'viewBox="0 0 360 120"' in first
    assert 'width="360" height="120"' in first
    assert "<text x=\"1\" y=\"12\">Revenue</text>" in first


def test_reports_invalid_svg_metadata_instead_of_writing_broken_files(tmp_path: Path):
    report = tmp_path / "report.html"
    report.write_text("<svg><path d='M0 0'/></svg>", encoding="utf-8")

    with pytest.raises(ValueError, match="no viewBox"):
        export_inline_chart_svgs(report)


def test_returns_no_assets_when_report_has_no_inline_svgs(tmp_path: Path):
    report = tmp_path / "report.html"
    report.write_text("<html><body>No charts</body></html>", encoding="utf-8")

    assert export_inline_chart_svgs(report) == []
