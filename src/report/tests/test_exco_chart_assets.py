import html
import json
import re
from pathlib import Path

from src.report.chart_assets import export_inline_chart_svgs
from src.report.generate_exco_report import generate_exco_report


def test_exco_report_exports_14_slides_and_structured_chart_assets(tmp_path: Path):
    data = {
        "latest_month": "Nov 2026",
        "prior_month": "Oct 2026",
        "monthly_trend": [
            {
                "month": "Oct 2026",
                "revenue": 120,
                "revenue_2025": 100,
                "admin_exp": 5,
                "sales_exp": 3,
                "total_opex": 8,
                "cogs": 40,
                "gross_profit": 80,
                "gm_pct": 0.2,
                "ebitda": -2,
                "net_operating_income": -2,
            },
            {
                "month": "Nov 2026",
                "revenue": 140,
                "revenue_2025": 110,
                "admin_exp": 6,
                "sales_exp": 4,
                "total_opex": 10,
                "cogs": 45,
                "gross_profit": 95,
                "gm_pct": 0.25,
                "ebitda": -1,
                "net_operating_income": -1,
            },
        ],
        "quarterly_summary": [
            {"period": "Q1 2026 (Jan-Mar)", "revenue": 300, "ebitda": -5},
            {"period": "Q2 2026 (Apr-Jun)", "revenue": 400, "ebitda": -4},
        ],
        "ytd_summary": {
            "revenue_ytd25": 1_000_000,
            "revenue_ytd26": 1_200_000,
            "gross_profit_ytd26": -20_000,
            "sales_ytd25": 1_000_000,
            "sales_ytd26": 1_200_000,
            "cogs_ytd25": 400_000,
            "cogs_ytd26": 1_220_000,
            "total_opex_ytd25": 100_000,
            "total_opex_ytd26": 120_000,
            "direct_labor_ytd25": 50_000,
            "direct_labor_ytd26": 60_000,
            "factory_oh_ytd25": 30_000,
            "factory_oh_ytd26": 40_000,
        },
        "balance_sheet": {
            "cash_and_equiv": 10,
            "inventory": 20,
            "ar_net": 30,
            "accounts_payable": 15,
        },
        "cash_flow": {"closing_cash": 10},
        "top_items": [
            {"name": "SKU A", "sales": 50, "gm_pct": 0.1},
            {
                "name": "<Long product name with a clearly readable suffix beyond thirty-two characters>",
                "sales": 25,
                "gm_pct": 0.2,
            },
        ],
        "total_item_sales": 50,
        "top_customers": [{"name": "Customer A", "sales": 50, "gm_pct": 0.1}],
        "total_sales_cust": 50,
        "opex_deep_dive": {
            "top_drivers": [{"group": "Sales", "name": "Travel", "oct": 2, "nov": 3}],
            "sales_oct25": 2,
            "sales_oct26": 3,
            "admin_oct25": 4,
            "admin_oct26": 5,
        },
        "ar_aging": {"rows": [], "third_party_buckets": {"current": 3}},
        "ap_aging": {"rows": [], "third_party_buckets": {"current": 2}},
    }
    data_path = tmp_path / "extracted_data.json"
    report_path = tmp_path / "report.html"
    data_path.write_text(json.dumps(data), encoding="utf-8")

    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")

    assert report.count('<div class="exco-slide-container') == 14
    assert "14 / 14" in report
    assert "3rd-Party AR Aging &amp; Top 5 Customers" in report
    assert "3rd-Party AP Aging &amp; Top 5 Vendors" in report
    assert "Balance Sheet &amp; 3rd-Party AR/AP" not in report
    assert "Capex, Debt &amp; Monthly Cash Flows" not in report
    assert "13.3% of net AP" in report
    assert (
        "YTD GM is <strong>-1.7%</strong>; year-to-date gross profit is "
        "<strong>($20k)</strong>."
    ) in report
    assert html.escape(
        "<Long product name with a clearly readable suffix beyond thirty-two characters>"
    ) in report
    assert "T11 2025" not in report
    assert "<th>Oct 2026</th>" in report
    assert "<th>Nov 2026</th>" in report
    assert "<title>Q1 2026 (Jan-Mar)</title>Q1 2026</text>" in report

    chart_assets = export_inline_chart_svgs(report_path, tmp_path / "charts")
    assert len(chart_assets) == 10
    first_chart = chart_assets[0].read_text(encoding="utf-8")
    metadata = re.search(
        r'<metadata\b[^>]*id="doau-chart-data"[^>]*>([\s\S]*?)</metadata>',
        first_chart,
    )
    assert metadata is not None
    chart_data = json.loads(html.unescape(metadata.group(1)))
    assert chart_data["type"] == "combo"
    assert chart_data["categories"] == ["Q1 2026 (Jan-Mar)", "Q2 2026 (Apr-Jun)"]
    assert chart_data["series"][0]["values"] == [300, 400]
