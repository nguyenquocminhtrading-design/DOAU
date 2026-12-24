import importlib
import sys
from pathlib import Path

import pytest
from fastapi import HTTPException


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))


def test_lists_and_serves_period_scoped_page_and_chart_assets(tmp_path, monkeypatch):
    monkeypatch.setenv("STUDIO_STORAGE", str(tmp_path / "studio-storage"))
    sys.modules.pop("main", None)
    main = importlib.import_module("main")
    reports = tmp_path / "reports"
    monkeypatch.setattr(main, "REPORTS_ROOT", reports)
    rendered = reports / "2026-12" / "rendered_pages"
    charts = reports / "2026-12" / "chart_assets"
    rendered.mkdir(parents=True)
    charts.mkdir(parents=True)
    (rendered / "page_01.png").write_bytes(b"png")
    (charts / "report_chart_01.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10">'
        '<metadata id="doau-chart-data">{"type":"column","categories":["Jan"],'
        '"series":[{"name":"Revenue","values":[12.5]}],"legend":true,'
        '"title":"Revenue"}</metadata></svg>',
        encoding="utf-8",
    )

    assets = main.list_assets("2026-12")

    assert [asset["kind"] for asset in assets["files"]] == ["chart", "page"]
    assert assets["files"][0]["url"] == "/api/chart-assets/2026-12/report_chart_01.svg"
    assert assets["files"][0]["downloadUrl"].endswith("?download=true")
    assert assets["files"][0]["chartData"] == {
        "type": "column",
        "categories": ["Jan"],
        "series": [{"name": "Revenue", "values": [12.5]}],
        "legend": True,
        "title": "Revenue",
    }
    assert assets["files"][1]["url"] == "/api/assets/2026-12/page_01.png"
    response = main.get_chart_asset("2026-12", "report_chart_01.svg")
    assert response.media_type == "image/svg+xml"
    assert response.headers.get("content-disposition") is None
    download = main.get_chart_asset("2026-12", "report_chart_01.svg", download=True)
    assert "attachment" in download.headers["content-disposition"]
    assert Path(response.path).read_text(encoding="utf-8").startswith("<svg")
    sys.modules.pop("main", None)


def test_chart_asset_without_structured_data_is_not_editable(tmp_path, monkeypatch):
    monkeypatch.setenv("STUDIO_STORAGE", str(tmp_path / "studio-storage"))
    sys.modules.pop("main", None)
    main = importlib.import_module("main")
    reports = tmp_path / "reports"
    monkeypatch.setattr(main, "REPORTS_ROOT", reports)
    charts = reports / "2026-12" / "chart_assets"
    charts.mkdir(parents=True)
    (charts / "static_chart.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"></svg>',
        encoding="utf-8",
    )

    asset = main.list_assets("2026-12")["files"][0]

    assert asset["kind"] == "chart"
    assert "chartData" not in asset
    sys.modules.pop("main", None)


def test_rejects_invalid_embedded_chart_data(tmp_path, monkeypatch):
    monkeypatch.setenv("STUDIO_STORAGE", str(tmp_path / "studio-storage"))
    sys.modules.pop("main", None)
    main = importlib.import_module("main")
    reports = tmp_path / "reports"
    monkeypatch.setattr(main, "REPORTS_ROOT", reports)
    charts = reports / "2026-12" / "chart_assets"
    charts.mkdir(parents=True)
    invalid = charts / "broken_chart.svg"
    invalid.write_text(
        '<svg><metadata id="doau-chart-data">{invalid}</metadata></svg>',
        encoding="utf-8",
    )

    with pytest.raises(HTTPException) as error:
        main.list_assets("2026-12")

    assert error.value.status_code == 422
    assert "invalid embedded chart data" in error.value.detail
    sys.modules.pop("main", None)


def test_rejects_invalid_report_period(tmp_path, monkeypatch):
    monkeypatch.setenv("STUDIO_STORAGE", str(tmp_path / "studio-storage"))
    sys.modules.pop("main", None)
    main = importlib.import_module("main")

    with pytest.raises(HTTPException) as error:
        main.list_assets("../2026-12")

    assert error.value.status_code == 400
    sys.modules.pop("main", None)


def test_extracts_period_from_imported_template_name(tmp_path, monkeypatch):
    monkeypatch.setenv("STUDIO_STORAGE", str(tmp_path / "studio-storage"))
    sys.modules.pop("main", None)
    main = importlib.import_module("main")

    assert main._period_from_name("DOAU_Exco_Report_2026-11_hybrid") == "2026-11"
    assert main._period_from_name("Untitled presentation") is None
    sys.modules.pop("main", None)
