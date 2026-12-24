from src.report.generate_exco_report import _render_agenda_slide, _render_bullet_items


def test_agenda_omits_removed_product_and_customer_detail_rows():
    agenda = _render_agenda_slide("sales", "", 2)

    assert "Sales Performance by Product / SKU" not in agenda
    assert "Sales Performance by Customer" not in agenda
    assert "Overall Sales Trajectory" in agenda


def test_bullet_rendering_skips_empty_and_markup_only_entries():
    bullets = _render_bullet_items([
        "",
        "  ",
        "<strong></strong>",
        "&nbsp;",
        "<strong>Gross Margin:</strong> margin remains negative.",
    ])

    assert bullets == "<li><strong>Gross Margin:</strong> margin remains negative.</li>"
