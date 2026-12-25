import json
from pathlib import Path

from src.report import exco_insights as insights
from src.report.generate_exco_report import (
    _render_bullet_items,
    generate_exco_report,
)

from exco_fixture import make_exco_data


def test_bullet_rendering_skips_empty_and_markup_only_entries():
    bullets = _render_bullet_items(
        [
            "",
            "  ",
            "<strong></strong>",
            "&nbsp;",
            "<strong>Gross Margin:</strong> margin remains negative.",
        ]
    )
    assert bullets == "<li><strong>Gross Margin:</strong> margin remains negative.</li>"


def test_agenda_toc_lists_15_slide_sections_without_removed_working_capital():
    from src.report.generate_exco_report import _slide_toc

    data = make_exco_data()
    html = _slide_toc(
        {
            "latest_month": data["latest_month"],
            "meta": data["report_metadata"],
            "logo_uri": "",
        }
    )
    assert html.count('class="agenda-group') == 6  # 5 sections + report basis card
    assert "Working Capital" not in html
    assert "Slides 3–4" in html
    assert "Slides 5–7" in html
    assert "Slide 14 | Capital structure and cash bridge" in html
    assert "x / 15" not in html
    assert "/ 15" in html


def test_insights_are_data_driven_and_non_empty():
    data = make_exco_data()
    for fn in (
        insights.exec_highlights,
        insights.quarterly_bullets,
        insights.monthly_sales_bullets,
        insights.sku_bullets,
        insights.customer_bullets,
        insights.pl_bullets,
        insights.opex_bullets,
        insights.cogs_structure_bullets,
        insights.inventory_bullets,
        insights.cash_bullets,
    ):
        bullets = fn(data)
        assert 2 <= len(bullets) <= 3, fn.__name__
        digit_bullets = sum(1 for b in bullets if any(ch.isdigit() for ch in b))
        assert digit_bullets >= 2, (fn.__name__, bullets)
    assert len(insights.aging_bullets(data, "ar")) == 3
    assert len(insights.aging_bullets(data, "ap")) == 3

    for fn in (
        insights.title_quarterly,
        insights.title_monthly,
        insights.title_sku,
        insights.title_customer,
        insights.title_pl,
        insights.title_opex,
        insights.title_cogs_structure,
        insights.title_inventory,
        insights.title_cash,
    ):
        title = fn(data)
        assert title and "{" not in title, fn.__name__
    assert "Feb" in insights.title_monthly(data)
    assert "2026" in insights.title_monthly(data)


def test_insight_numbers_follow_the_data():
    data = make_exco_data()
    before = " ".join(insights.exec_highlights(data))
    data["monthly_trend"][-1]["revenue"] = 2_000_000.0
    after = " ".join(insights.exec_highlights(data))
    assert before != after
    assert "$2.00M" in after


def test_generated_report_is_generic_to_the_period(tmp_path: Path):
    data = make_exco_data()
    data["latest_month"] = "Mar 2027"
    data["prior_month"] = "Feb 2027"
    data["monthly_trend"].append(
        {
            "month": "Mar 2027",
            "revenue": 1_800_000.0,
            "cogs": 1_600_000.0,
            "gross_profit": 200_000.0,
            "gm_pct": 0.1111,
            "admin_exp": 66_000.0,
            "sales_exp": 9_000.0,
            "total_opex": 75_000.0,
            "net_operating_income": 125_000.0,
            "interest": 5_000.0,
            "depreciation": 10_000.0,
            "ebitda": 140_000.0,
        }
    )
    data_path = tmp_path / "data.json"
    data_path.write_text(json.dumps(data), encoding="utf-8")
    report_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(report_path))
    report = report_path.read_text(encoding="utf-8")
    assert "Executive Summary" in report
    assert "Mar 2027" in report
    assert "15 / 15" in report
    assert "Nov 2026" not in report
    assert "91.4" not in report
