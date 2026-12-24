from __future__ import annotations

import re
from pathlib import Path


_SVG_PATTERN = re.compile(r"<svg\b[\s\S]*?</svg\s*>", re.IGNORECASE)
_ROOT_PATTERN = re.compile(r"<svg\b[^>]*>", re.IGNORECASE)
_VIEWBOX_PATTERN = re.compile(r"\bviewBox\s*=\s*([\"'])(.*?)\1", re.IGNORECASE)


def _standalone_svg(svg: str, source: Path, index: int) -> str:
    root = _ROOT_PATTERN.search(svg)
    if root is None:
        raise ValueError(f"Chart {index} in {source.name} has no SVG root element.")

    attributes = root.group()
    viewbox = _VIEWBOX_PATTERN.search(attributes)
    if viewbox is None:
        raise ValueError(f"Chart {index} in {source.name} has no viewBox.")

    dimensions = viewbox.group(2).replace(",", " ").split()
    if len(dimensions) != 4:
        raise ValueError(f"Chart {index} in {source.name} has an invalid viewBox.")
    try:
        width, height = float(dimensions[2]), float(dimensions[3])
    except ValueError as exc:
        raise ValueError(f"Chart {index} in {source.name} has an invalid viewBox.") from exc
    if width <= 0 or height <= 0:
        raise ValueError(f"Chart {index} in {source.name} has an invalid viewBox.")

    if not re.search(r"\bxmlns\s*=", attributes, re.IGNORECASE):
        attributes = attributes[:-1] + ' xmlns="http://www.w3.org/2000/svg">'
    for name, value in (("width", width), ("height", height)):
        numeric_attribute = f'{name}="{value:g}"'
        if re.search(rf"\b{name}\s*=", attributes, re.IGNORECASE):
            attributes = re.sub(
                rf"\b{name}\s*=\s*([\"']).*?\1",
                numeric_attribute,
                attributes,
                count=1,
                flags=re.IGNORECASE,
            )
        else:
            attributes = attributes[:-1] + f" {numeric_attribute}>"
    return svg[: root.start()] + attributes + svg[root.end() :]


def export_inline_chart_svgs(
    html_path: str | Path,
    output_dir: str | Path | None = None,
) -> list[Path]:
    """Save each inline report SVG as a standalone, editable vector file."""
    source = Path(html_path)
    if not source.is_file():
        raise FileNotFoundError(f"Report HTML not found: {source}")

    charts = _SVG_PATTERN.findall(source.read_text(encoding="utf-8"))
    if not charts:
        return []

    destination = Path(output_dir) if output_dir is not None else source.parent / "chart_assets"
    destination.mkdir(parents=True, exist_ok=True)
    outputs = []
    for index, chart in enumerate(charts, start=1):
        output = destination / f"{source.stem}_chart_{index:02d}.svg"
        output.write_text(_standalone_svg(chart, source, index), encoding="utf-8")
        outputs.append(output)
    return outputs
