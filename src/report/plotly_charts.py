from __future__ import annotations

from pathlib import Path
from typing import Any

import plotly.graph_objects as go


def _hex(color: str, default: str = "2B5B84") -> str:
    c = (color or default).strip().lstrip("#")
    return f"#{c}"


def _tick_prefix_suffix(value_format: str | None) -> tuple[str, str]:
    fmt = value_format or ""
    prefix = "$" if "$" in fmt else ""
    if '"M"' in fmt or "M" in fmt:
        return prefix, "M"
    if '"K"' in fmt or "K" in fmt:
        return prefix, "K"
    return prefix, ""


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
    kind = spec.get("kind", "column")
    fig = go.Figure()

    prefix, suffix = _tick_prefix_suffix(spec.get("value_format"))

    if kind == "waterfall":
        steps = spec.get("steps", [])
        x_labels = [str(s.get("label", "")) for s in steps]
        measures = ["absolute" if i == 0 else ("total" if s.get("type") == "total" else "relative") for i, s in enumerate(steps)]
        y_vals = [float(s.get("value", 0.0)) / 1000.0 for s in steps]
        texts = [str(s.get("display", "")) for s in steps]
        fig.add_trace(
            go.Waterfall(
                x=x_labels,
                y=y_vals,
                measure=measures,
                text=texts,
                textposition="outside",
                textfont=dict(size=11, color="#1E3A5F", family="Aptos, Segoe UI, sans-serif"),
                connector=dict(line=dict(color="#94A3B8", width=1, dash="dot")),
                increasing=dict(marker=dict(color="#15803D")),
                decreasing=dict(marker=dict(color="#B91C1C")),
                totals=dict(marker=dict(color="#1E3A5F")),
                cliponaxis=False,
            )
        )
        fig.update_yaxes(
            range=[-650, 2950],
            tickprefix="$",
            ticksuffix="K",
            showline=True,
            linecolor="#CBD5E1",
            linewidth=1.5,
            showgrid=True,
            gridcolor="#E2E8F0",
            zeroline=True,
            zerolinecolor="#94A3B8",
            zerolinewidth=1.2,
            tickfont=dict(size=10, color="#64748B"),
        )
        fig.update_xaxes(
            showline=True,
            linecolor="#CBD5E1",
            linewidth=1.5,
            showgrid=False,
            tickfont=dict(size=10.5, color="#334155"),
        )
        margin_b = 46 if spec.get("footnote") else 34
        if spec.get("footnote"):
            fig.add_annotation(
                text=str(spec["footnote"]),
                xref="paper",
                yref="paper",
                x=0,
                y=-0.20,
                showarrow=False,
                font=dict(size=9.5, color="#64748B"),
            )
        fig.update_layout(margin=dict(l=52, r=18, t=28, b=margin_b))

    elif kind == "bar":
        categories = [str(c) for c in spec.get("categories", [])]
        short_cats = [c if len(c) <= 28 else c[:27] + "…" for c in categories]
        series_list = spec.get("series", [])
        point_labels = spec.get("point_labels")
        for s in series_list:
            vals = [float(v) for v in s.get("values", [])]
            texts = point_labels if point_labels else [f"{prefix}{v:,.0f}{suffix}" for v in vals]
            fig.add_trace(
                go.Bar(
                    x=vals,
                    y=short_cats,
                    orientation="h",
                    name=str(s.get("name", "Series")),
                    marker_color=_hex(s.get("color", "2B5B84")),
                    text=texts,
                    textposition="outside",
                    textfont=dict(size=10.5, color="#1E3A5F", family="Aptos, Segoe UI, sans-serif"),
                    cliponaxis=False,
                )
            )
        max_x = max((float(v) for s in series_list for v in s.get("values", [0])), default=1.0)
        fig.update_xaxes(
            range=[0, max_x * 1.28],
            tickprefix=prefix,
            ticksuffix=suffix,
            showline=True,
            linecolor="#CBD5E1",
            linewidth=1.5,
            showgrid=True,
            gridcolor="#E2E8F0",
            tickfont=dict(size=10, color="#64748B"),
        )
        fig.update_yaxes(
            autorange="reversed" if spec.get("reverse_categories", True) else True,
            showline=True,
            linecolor="#CBD5E1",
            linewidth=1.5,
            showgrid=False,
            automargin=True,
            tickfont=dict(size=10.5, color="#334155"),
        )
        fig.update_layout(margin=dict(l=16, r=70, t=16, b=34), bargap=0.28)

    else:
        categories = [str(c).replace("\n", "<br>") for c in spec.get("categories", [])]
        series_list = spec.get("series", [])
        cat_colors = spec.get("category_colors")
        point_labels = spec.get("point_labels")
        show_labels = bool(spec.get("show_data_labels", True))
        for s_idx, s in enumerate(series_list):
            vals = [float(v) for v in s.get("values", [])]
            if cat_colors and len(series_list) == 1:
                colors = [_hex(c) for c in cat_colors]
            else:
                colors = _hex(s.get("color", "2B5B84"))
            texts = None
            if show_labels and (len(series_list) == 1 or s_idx == len(series_list) - 1):
                texts = point_labels if point_labels else [f"{prefix}{v:,.2f}{suffix}" if suffix == "M" else f"{prefix}{v:,.0f}{suffix}" for v in vals]
            fig.add_trace(
                go.Bar(
                    x=categories,
                    y=vals,
                    name=str(s.get("name", "Series")),
                    marker_color=colors,
                    text=texts,
                    textposition="outside" if texts else "none",
                    textfont=dict(size=10, color="#1E3A5F", family="Aptos, Segoe UI, sans-serif"),
                    cliponaxis=False,
                )
            )
        all_vals = [float(v) for s in series_list for v in s.get("values", [])]
        y_max = max(all_vals + [0.0])
        y_min = min(all_vals + [0.0])
        fig.update_yaxes(
            range=[y_min * 1.25 if y_min < 0 else 0, y_max * 1.20 if y_max > 0 else 1],
            tickprefix=prefix,
            ticksuffix=suffix,
            showline=True,
            linecolor="#CBD5E1",
            linewidth=1.5,
            showgrid=True,
            gridcolor="#E2E8F0",
            zeroline=True,
            zerolinecolor="#94A3B8",
            zerolinewidth=1.2,
            tickfont=dict(size=10, color="#64748B"),
        )
        fig.update_xaxes(
            showline=True,
            linecolor="#CBD5E1",
            linewidth=1.5,
            showgrid=False,
            tickfont=dict(size=10.5, color="#334155"),
        )
        fig.update_layout(
            barmode="group",
            bargap=0.28,
            bargroupgap=0.12,
            showlegend=len(series_list) > 1,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0, font=dict(size=10.5, color="#334155")),
            margin=dict(l=48, r=18, t=34 if len(series_list) > 1 else 24, b=38),
        )

    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Aptos, Segoe UI, Arial, sans-serif"),
    )
    fig.write_image(str(out), width=max(320, int(width_px)), height=max(180, int(height_px)), scale=scale)
    return out
