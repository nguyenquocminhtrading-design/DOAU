"""Render Exco chart specs to high-DPI Plotly PNGs for the PowerPoint export."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import plotly.graph_objects as go

from src.report.exco_charts import nice_axis, waterfall_bounds

NAVY = "#1E3A5F"
BLUE = "#2B5B84"
GREEN = "#15803D"
RED = "#B91C1C"
GRID = "#E2E8F0"
AXIS = "#CBD5E1"
SLATE = "#94A3B8"
FONT_FAMILY = "Aptos, Segoe UI, Arial, sans-serif"


def _hex(color: str | None, default: str = "2B5B84") -> str:
    c = (color or default).strip().lstrip("#")
    return f"#{c}"


def _font_scale(width_px: int) -> float:
    return max(1.0, min(1.45, width_px / 720.0))


def _tick_prefix_suffix(value_format: str | None) -> tuple[str, str]:
    fmt = value_format or ""
    prefix = "$" if "$" in fmt else ""
    if '"M"' in fmt:
        return prefix, "M"
    if '"K"' in fmt:
        return prefix, "K"
    return prefix, ""


def _wrap_category(label: object, width: int = 30) -> str:
    words = str(label).split()
    if not words:
        return ""
    first = words[0]
    idx = 1
    while idx < len(words) and len(first) + 1 + len(words[idx]) <= width:
        first += " " + words[idx]
        idx += 1
    if idx >= len(words):
        return first
    rest = " ".join(words[idx:])
    if len(rest) > width:
        rest = rest[: width - 1].rstrip() + "…"
    return first + "<br>" + rest


def render_plotly_chart(
    spec: dict[str, Any],
    output_path: str | Path,
    width_px: int = 700,
    height_px: int = 340,
    scale: int = 3,
) -> Path:
    """Render a chart spec to a high-DPI PNG with explicit X and Y axes."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    width_px = max(320, int(width_px))
    height_px = max(180, int(height_px))
    k = _font_scale(width_px)
    kind = spec.get("kind", "column")
    fig = go.Figure()
    prefix, suffix = _tick_prefix_suffix(spec.get("value_format"))

    if kind == "waterfall":
        steps = spec.get("steps", [])
        if not steps:
            raise ValueError("Waterfall chart spec has no steps.")
        x_labels = [str(s.get("label", "")) for s in steps]
        measures = [
            "absolute"
            if i == 0
            else ("total" if s.get("type") == "total" else "relative")
            for i, s in enumerate(steps)
        ]
        y_vals = [float(s.get("value", 0.0)) / 1000.0 for s in steps]
        texts = [str(s.get("display", "")) for s in steps]
        points = (
            [0.0]
            + [float(s.get("start", 0.0)) / 1000.0 for s in steps]
            + [float(s.get("end", 0.0)) / 1000.0 for s in steps]
        )
        lo, hi, step = waterfall_bounds(points)
        fig.add_trace(
            go.Waterfall(
                x=x_labels,
                y=y_vals,
                measure=measures,
                text=texts,
                textposition="outside",
                textfont=dict(size=10 * k, color=NAVY, family=FONT_FAMILY),
                connector=dict(line=dict(color=SLATE, width=1, dash="dot")),
                increasing=dict(marker=dict(color=GREEN)),
                decreasing=dict(marker=dict(color=RED)),
                totals=dict(marker=dict(color=NAVY)),
                cliponaxis=False,
            )
        )
        fig.update_yaxes(
            range=[lo, hi],
            dtick=step,
            tickprefix="$",
            ticksuffix="K",
            showline=True,
            linecolor=AXIS,
            linewidth=1.2,
            showgrid=True,
            gridcolor=GRID,
            zeroline=True,
            zerolinecolor=SLATE,
            zerolinewidth=1.1,
            tickfont=dict(size=9.5 * k, color="#64748B"),
        )
        fig.update_xaxes(
            showline=True,
            linecolor=AXIS,
            linewidth=1.2,
            showgrid=False,
            tickangle=0,
            tickfont=dict(size=9.5 * k, color="#334155"),
        )
        footnote = spec.get("footnote")
        if footnote:
            fig.add_annotation(
                text=str(footnote),
                xref="paper",
                yref="paper",
                x=0,
                y=-0.165,
                xanchor="left",
                showarrow=False,
                font=dict(size=8.5 * k, color="#64748B", family=FONT_FAMILY),
            )
        fig.update_layout(
            margin=dict(l=int(56 * k), r=16, t=28, b=int(84 if footnote else 44))
        )

    elif kind == "bar":
        categories = [_wrap_category(c) for c in spec.get("categories", [])]
        series_list = spec.get("series", [])
        show_labels = bool(spec.get("show_data_labels", True))
        label_fs = float(spec.get("data_label_size", 10)) * k
        top_labels = spec.get("point_labels")
        all_vals: list[float] = []
        for s_idx, s in enumerate(series_list):
            vals = [float(v) for v in s.get("values", [])]
            all_vals.extend(vals)
            labels = s.get("point_labels") or (
                top_labels
                if (len(series_list) == 1 or s_idx == len(series_list) - 1)
                else None
            )
            texts = (
                [str(label) for label in labels] if (show_labels and labels) else None
            )
            fig.add_trace(
                go.Bar(
                    x=vals,
                    y=categories,
                    orientation="h",
                    name=str(s.get("name", "Series")),
                    marker_color=_hex(s.get("color", "2B5B84")),
                    text=texts,
                    textposition="outside" if texts else "none",
                    textfont=dict(size=label_fs, color=NAVY, family=FONT_FAMILY),
                    cliponaxis=False,
                )
            )
        max_v = max(all_vals + [0.0]) or 1.0
        min_v = min(all_vals + [0.0])
        if min_v < 0:
            lo, hi, step = nice_axis(min_v * 1.25, max_v * 1.3, 4)
        else:
            lo, hi, step = nice_axis(0.0, max_v * 1.30, 4)
        fig.update_xaxes(
            range=[lo, hi],
            dtick=step,
            tickprefix=prefix,
            ticksuffix=suffix,
            showline=True,
            linecolor=AXIS,
            linewidth=1.2,
            showgrid=True,
            gridcolor=GRID,
            tickfont=dict(size=10 * k, color="#64748B"),
        )
        fig.update_yaxes(
            autorange="reversed" if spec.get("reverse_categories", True) else True,
            showline=True,
            linecolor=AXIS,
            linewidth=1.2,
            showgrid=False,
            automargin=True,
            tickfont=dict(size=10.5 * k, color="#334155"),
        )
        fig.update_layout(margin=dict(l=8, r=16, t=14, b=int(38)), bargap=0.30)

    else:
        categories = [str(c) for c in spec.get("categories", [])]
        series_list = spec.get("series", [])
        show_labels = bool(spec.get("show_data_labels", True))
        label_fs = float(spec.get("data_label_size", 10)) * k
        cat_colors = spec.get("category_colors")
        top_labels = spec.get("point_labels")
        all_vals = []
        for s_idx, s in enumerate(series_list):
            vals = [float(v) for v in s.get("values", [])]
            all_vals.extend(vals)
            if cat_colors and len(series_list) == 1:
                colors: Any = [_hex(c, "2B5B84") for c in cat_colors]
            else:
                colors = _hex(s.get("color", "2B5B84"))
            labels = s.get("point_labels") or (
                top_labels
                if (len(series_list) == 1 or s_idx == len(series_list) - 1)
                else None
            )
            texts = (
                [str(label) for label in labels] if (show_labels and labels) else None
            )
            fig.add_trace(
                go.Bar(
                    x=categories,
                    y=vals,
                    name=str(s.get("name", "Series")),
                    marker_color=colors,
                    text=texts,
                    textposition="outside" if texts else "none",
                    textfont=dict(size=label_fs, color=NAVY, family=FONT_FAMILY),
                    cliponaxis=False,
                )
            )
        y_max = max(all_vals + [0.0])
        y_min = min(all_vals + [0.0])
        span = (y_max - y_min) or 1.0
        raw_hi = y_max + span * 0.14 if y_max > 0 else span * 0.1
        raw_lo = y_min - span * 0.10 if y_min < 0 else 0.0
        lo, hi, step = nice_axis(raw_lo, raw_hi, 4)
        if y_min >= 0:
            lo = min(lo, 0.0)
        fig.update_yaxes(
            range=[lo, hi],
            dtick=step,
            tickprefix=prefix,
            ticksuffix=suffix,
            showline=True,
            linecolor=AXIS,
            linewidth=1.2,
            showgrid=True,
            gridcolor=GRID,
            zeroline=True,
            zerolinecolor=SLATE,
            zerolinewidth=1.1,
            tickfont=dict(size=10 * k, color="#64748B"),
        )
        fig.update_xaxes(
            showline=True,
            linecolor=AXIS,
            linewidth=1.2,
            showgrid=False,
            tickmode="array",
            tickvals=categories,
            ticktext=categories,
            tickangle=0,
            automargin=False,
            tickfont=dict(size=10.5 * k, color="#334155"),
        )
        multi = bool(spec.get("legend", len(series_list) > 1))
        fig.update_layout(
            barmode="group",
            bargap=0.30,
            bargroupgap=0.12,
            showlegend=multi,
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1.0,
                font=dict(size=10 * k, color="#334155"),
            ),
            margin=dict(l=int(56 * k), r=16, t=int(42 if multi else 28), b=int(40)),
        )

    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT_FAMILY),
    )
    # Kaleido can intermittently leave a tiny/corrupt file on the first write
    # (especially on Windows). Write atomically to a temp PNG, validate magic
    # bytes, and retry once before replacing the target file.
    import time

    last_error: Exception | None = None
    for attempt in range(3):
        tmp = out.with_name(f"{out.stem}.tmp{attempt}{out.suffix}")
        try:
            fig.write_image(str(tmp), width=width_px, height=height_px, scale=scale)
            data = tmp.read_bytes() if tmp.exists() else b""
            if len(data) > 1000 and data[:8] == b"\x89PNG\r\n\x1a\n":
                tmp.replace(out)
                return out
            last_error = RuntimeError(
                f"Kaleido returned invalid PNG ({len(data)} bytes) for {out.name}"
            )
        except Exception as exc:  # retry transient Kaleido/Chrome failures
            last_error = exc
        finally:
            try:
                if tmp.exists():
                    tmp.unlink()
            except OSError:
                pass
        time.sleep(0.5 * (attempt + 1))
    raise RuntimeError(f"Could not render chart PNG {out.name}: {last_error}")
