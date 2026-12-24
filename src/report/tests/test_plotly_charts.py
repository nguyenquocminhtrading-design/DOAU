from pathlib import Path

from src.report.exco_charts import nice_axis, quarter_rows, waterfall_bounds
from src.report.plotly_charts import render_plotly_chart


def test_nice_axis_and_quarter_rows_are_data_driven():
    lo, hi, step = nice_axis(-0.62, 4.56, 4)
    assert lo <= -0.62 and hi >= 4.56
    assert 4 <= round((hi - lo) / step) <= 6

    data = {
        "quarterly_summary": [
            {"period": "Q1 2026 (Jan–Mar)", "revenue": 100.0, "ebitda": -10.0},
            {"period": "Q2 2026 (Apr–Jun)", "revenue": 200.0, "ebitda": -20.0},
        ],
        "monthly_trend": [
            {"month": "Oct 2026", "revenue": 80.0, "ebitda": -5.0},
            {"month": "Nov 2026", "revenue": 90.0, "ebitda": -6.0},
        ],
    }
    rows = quarter_rows(data)
    assert [row["label"] for row in rows] == ["Q1", "Q2", "Q4 QTD"]
    assert rows[-1]["revenue"] == 170.0


def test_waterfall_bounds_adapt_to_magnitude():
    small = waterfall_bounds([0.0, 120.0, 260.0, -40.0])
    large = waterfall_bounds([0.0, -199_000.0, 2_600_000.0, -127_000.0])
    assert small[1] < 1000.0
    assert large[1] > 2_600_000.0
    assert large[2] != small[2]


def test_render_plotly_chart_writes_png_for_all_kinds(tmp_path: Path):
    column = {
        "kind": "column",
        "title": "Quarterly",
        "categories": ["Q1", "Q2"],
        "series": [
            {
                "name": "Revenue",
                "values": [2.4, 2.66],
                "color": "2B5B84",
                "point_labels": ["$2.40M", "$2.66M"],
            },
            {
                "name": "EBITDA",
                "values": [-0.33, -0.49],
                "color": "B91C1C",
                "point_labels": ["($330K)", "($489K)"],
            },
        ],
        "show_data_labels": True,
        "value_format": '$#,##0.00"M"',
    }
    bar = {
        "kind": "bar",
        "title": "Top SKU",
        "categories": [
            "Almond, NP EXTRA #1 27/30 Unpasteurized",
            "Walnut, Chandler Inshell J/L 25kg",
        ],
        "series": [
            {
                "name": "Sales ($K)",
                "values": [895.4, 472.0],
                "color": "2B5B84",
                "point_labels": ["$895K (34.5%)", "$472K (18.2%)"],
            }
        ],
        "show_data_labels": True,
        "value_format": '$#,##0"K"',
        "reverse_categories": True,
    }
    steps = [
        {
            "label": "Revenue",
            "value": 2_600_000.0,
            "type": "total",
            "start": 0.0,
            "end": 2_600_000.0,
            "display": "$2.60M",
        },
        {
            "label": "COGS",
            "value": -2_672_000.0,
            "type": "delta",
            "start": 2_600_000.0,
            "end": -72_000.0,
            "display": "($2.67M)",
        },
        {
            "label": "GP",
            "value": -72_000.0,
            "type": "total",
            "start": 0.0,
            "end": -72_000.0,
            "display": "($72K)",
        },
    ]
    waterfall = {
        "kind": "waterfall",
        "title": "P&L Waterfall",
        "steps": steps,
        "footnote": "Bridge note.",
    }

    for name, spec in (("column", column), ("bar", bar), ("waterfall", waterfall)):
        out = render_plotly_chart(
            spec, tmp_path / f"{name}.png", width_px=640, height_px=360, scale=1
        )
        assert out.is_file() and out.stat().st_size > 1000
