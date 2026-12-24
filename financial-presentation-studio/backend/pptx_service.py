from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


EMU_PER_PX = 9525
SLIDE_WIDTH_IN = 1280 * EMU_PER_PX / 914400
SLIDE_HEIGHT_IN = 720 * EMU_PER_PX / 914400


def _rgb(value: Any) -> RGBColor:
    text = str(value or "#FFFFFF").lstrip("#")
    if len(text) != 6:
        text = "FFFFFF"
    return RGBColor.from_string(text)


def _set_shape_style(shape: Any, style: dict[str, Any]) -> None:
    fill = style.get("fill")
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(fill)
    stroke = style.get("stroke")
    if stroke:
        shape.line.color.rgb = _rgb(stroke)
    if style.get("strokeWidth") is not None:
        shape.line.width = Pt(float(style["strokeWidth"]))
    if style.get("opacity") is not None:
        shape.fill.transparency = max(0, min(100, 100 - float(style["opacity"]) * 100))


def _add_text(slide: Any, element: dict[str, Any]) -> Any:
    box = slide.shapes.add_textbox(
        Inches(element["x"] / 96),
        Inches(element["y"] / 96),
        Inches(element["width"] / 96),
        Inches(element["height"] / 96),
    )
    style = element.get("style", {})
    box.text_frame.text = str(element.get("text", ""))
    box.text_frame.word_wrap = True
    box.text_frame.margin_left = Inches(float(style.get("marginLeft", 0)) / 96)
    box.text_frame.margin_right = Inches(float(style.get("marginRight", 0)) / 96)
    box.text_frame.margin_top = Inches(float(style.get("marginTop", 0)) / 96)
    box.text_frame.margin_bottom = Inches(float(style.get("marginBottom", 0)) / 96)
    box.text_frame.vertical_anchor = {
        "top": MSO_ANCHOR.TOP,
        "middle": MSO_ANCHOR.MIDDLE,
        "bottom": MSO_ANCHOR.BOTTOM,
    }.get(str(style.get("verticalAlign", "top")), MSO_ANCHOR.TOP)
    alignment = {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
        "justify": PP_ALIGN.JUSTIFY,
    }.get(str(style.get("textAlign", "left")), PP_ALIGN.LEFT)
    for paragraph in box.text_frame.paragraphs:
        paragraph.alignment = alignment
        for run in paragraph.runs:
            run.font.size = Pt(float(style.get("fontSize", 18)))
            run.font.name = style.get("fontFamily", "Arial")
            run.font.bold = bool(style.get("bold", False))
            run.font.italic = bool(style.get("italic", False))
            run.font.underline = bool(style.get("underline", False))
            if style.get("fill"):
                run.font.color.rgb = _rgb(style["fill"])
    box.rotation = float(element.get("rotation", 0))
    return box


def _add_table(slide: Any, element: dict[str, Any]) -> Any:
    rows = element.get("rows", [])
    if not rows:
        rows = [[""]]
    column_count = max(1, max(len(row) for row in rows))
    table_shape = slide.shapes.add_table(
        len(rows),
        column_count,
        Inches(element["x"] / 96),
        Inches(element["y"] / 96),
        Inches(element["width"] / 96),
        Inches(element["height"] / 96),
    )
    table = table_shape.table
    for row_index, row in enumerate(rows):
        for column_index in range(column_count):
            value = row[column_index] if column_index < len(row) else ""
            table.cell(row_index, column_index).text = str(value)
    table_shape.rotation = float(element.get("rotation", 0))
    _set_shape_style(table_shape, element.get("style", {}))
    return table_shape


def _add_shape(slide: Any, element: dict[str, Any]) -> Any:
    shape_type = MSO_SHAPE.OVAL if element.get("shape") == "oval" else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type,
        Inches(element["x"] / 96),
        Inches(element["y"] / 96),
        Inches(element["width"] / 96),
        Inches(element["height"] / 96),
    )
    shape.rotation = float(element.get("rotation", 0))
    _set_shape_style(shape, element.get("style", {}))
    return shape


def _add_kpi(slide: Any, element: dict[str, Any]) -> Any:
    group = slide.shapes.add_group_shape()
    x = Inches(element["x"] / 96)
    y = Inches(element["y"] / 96)
    width = Inches(element["width"] / 96)
    height = Inches(element["height"] / 96)
    style = element.get("style", {})
    shape = group.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, width, height)
    _set_shape_style(shape, style)

    kpi = element.get("kpi") or {}
    value = str(kpi.get("value", ""))
    unit = str(kpi.get("unit", ""))
    comparison = str(kpi.get("comparison", ""))
    text = "\n".join(part for part in (value, unit, comparison) if part)
    textbox = group.shapes.add_textbox(
        Inches((element["x"] + 12) / 96),
        Inches((element["y"] + 10) / 96),
        Inches(max(1, element["width"] - 24) / 96),
        Inches(max(1, element["height"] - 20) / 96),
    )
    textbox.text_frame.text = text
    for paragraph in textbox.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(float(style.get("fontSize", 18)))
            run.font.name = style.get("fontFamily", "Arial")
            if style.get("fill"):
                run.font.color.rgb = _rgb(style["fill"])

    group.name = str(element.get("name") or "KPI Card")
    return group


def _chart_type(chart_type: str) -> Any:
    chart_types = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
        "waterfall": XL_CHART_TYPE.COLUMN_STACKED,
    }
    try:
        return chart_types[chart_type]
    except KeyError as exc:
        raise ValueError(f"Unsupported chart type: {chart_type}") from exc


def _add_chart(slide: Any, element: dict[str, Any]) -> list[Any]:
    chart = element.get("chart") or {}
    chart_type = str(chart.get("type", "column"))
    categories = [str(value) for value in chart.get("categories", [])]
    series = chart.get("series", [])
    if not categories or not series:
        raise ValueError("Chart requires categories and at least one series")

    def add_chart_shape(chart_kind: Any, chart_series: list[dict[str, Any]]) -> Any:
        chart_data = ChartData()
        chart_data.categories = categories
        for item in chart_series:
            chart_data.add_series(
                str(item.get("name", "")),
                [float(value) for value in item.get("values", [])],
            )
        chart_shape = slide.shapes.add_chart(
            chart_kind,
            Inches(element["x"] / 96),
            Inches(element["y"] / 96),
            Inches(element["width"] / 96),
            Inches(element["height"] / 96),
            chart_data,
        )
        chart_shape.chart.has_legend = bool(chart.get("legend", True))
        chart_shape.chart.has_title = bool(chart.get("title"))
        if chart.get("title"):
            chart_shape.chart.chart_title.text_frame.text = str(chart["title"])
        return chart_shape

    if chart_type == "combo":
        if len(series) < 2:
            raise ValueError("Combo charts require at least two series")
        column_shape = add_chart_shape(XL_CHART_TYPE.COLUMN_CLUSTERED, [series[0]])
        line_shape = add_chart_shape(XL_CHART_TYPE.LINE_MARKERS, series[1:])
        line_shape.chart.has_legend = False
        return [column_shape, line_shape]

    return [add_chart_shape(_chart_type(chart_type), series)]


def _find_shape(shapes: Any, shape_id: int) -> Any | None:
    for shape in shapes:
        if shape.shape_id == shape_id:
            return shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            found = _find_shape(shape.shapes, shape_id)
            if found is not None:
                return found
    return None


def _replace_text_preserving_run_style(shape: Any, text: str) -> None:
    text_frame = shape.text_frame
    paragraphs = text.splitlines() or [text]
    for paragraph_index, paragraph in enumerate(text_frame.paragraphs):
        paragraph_text = paragraphs[paragraph_index] if paragraph_index < len(paragraphs) else ""
        runs = list(paragraph.runs)
        if not runs:
            runs = [paragraph.add_run()]
        original_lengths = [len(run.text) for run in runs]
        total_length = sum(original_lengths)
        remaining = paragraph_text
        assigned: list[str] = []
        for run_index, original_length in enumerate(original_lengths):
            if run_index == len(original_lengths) - 1:
                assigned.append(remaining)
                break
            target = round(len(paragraph_text) * original_length / total_length) if total_length else 0
            boundary = min(max(target, 0), len(remaining))
            if boundary < len(remaining):
                whitespace = re.search(r"\s+", remaining[boundary:])
                if whitespace:
                    boundary += whitespace.end()
            assigned.append(remaining[:boundary])
            remaining = remaining[boundary:]
        for run, value in zip(runs, assigned):
            run.text = value
    for extra_paragraph in paragraphs[len(text_frame.paragraphs):]:
        run = text_frame.add_paragraph().add_run()
        run.text = extra_paragraph


def _inverse_point(matrix: list[float], x: float, y: float) -> tuple[float, float]:
    a, b, c, d, e, f = matrix
    determinant = a * d - b * c
    if abs(determinant) < 1e-12:
        raise ValueError("Source group transform is not invertible")
    translated_x = x - e
    translated_y = y - f
    return (
        (d * translated_x - c * translated_y) / determinant,
        (-b * translated_x + a * translated_y) / determinant,
    )


def _set_source_geometry(
    shape: Any,
    element: dict[str, Any],
    source_ref: dict[str, Any],
    project: dict[str, Any],
    presentation: Presentation,
) -> None:
    slide_width = float(project.get("slideWidth", 1280))
    slide_height = float(project.get("slideHeight", 720))
    desired = [
        float(element["x"]) * presentation.slide_width / slide_width,
        float(element["y"]) * presentation.slide_height / slide_height,
        float(element["width"]) * presentation.slide_width / slide_width,
        float(element["height"]) * presentation.slide_height / slide_height,
    ]
    x, y, width, height = desired
    matrix = source_ref.get("transformMatrix", [1, 0, 0, 1, 0, 0])
    corners = [
        _inverse_point(matrix, x, y),
        _inverse_point(matrix, x + width, y),
        _inverse_point(matrix, x, y + height),
        _inverse_point(matrix, x + width, y + height),
    ]
    local_x = min(point[0] for point in corners)
    local_y = min(point[1] for point in corners)
    local_right = max(point[0] for point in corners)
    local_bottom = max(point[1] for point in corners)
    shape.left = round(local_x)
    shape.top = round(local_y)
    shape.width = max(1, round(local_right - local_x))
    shape.height = max(1, round(local_bottom - local_y))


def _changed(value: Any, original: Any) -> bool:
    if isinstance(value, (int, float)) and isinstance(original, (int, float)):
        return not math.isclose(float(value), float(original), abs_tol=0.05)
    return value != original


def _apply_source_style(shape: Any, element: dict[str, Any], source_ref: dict[str, Any]) -> None:
    style = element.get("style", {})
    original = source_ref.get("originalStyle", {})
    if element.get("type") == "text":
        runs = [
            run
            for paragraph in shape.text_frame.paragraphs
            for run in paragraph.runs
        ]
        if not runs:
            runs = [shape.text_frame.paragraphs[0].add_run()]
        font = runs[0].font
        if _changed(style.get("fontFamily"), original.get("fontFamily")):
            font.name = style.get("fontFamily")
        if _changed(style.get("fontSize"), original.get("fontSize")):
            font.size = Pt(float(style["fontSize"]))
        if _changed(style.get("bold"), original.get("bold")):
            font.bold = bool(style["bold"])
        if _changed(style.get("italic"), original.get("italic")):
            font.italic = bool(style["italic"])
        if _changed(style.get("fill"), original.get("fill")):
            font.color.rgb = _rgb(style.get("fill"))
    elif element.get("type") in {"rect", "shape"} and _changed(
        style.get("fill"), original.get("fill")
    ):
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(style.get("fill"))


def _apply_source_element(
    presentation: Presentation,
    slide: Any,
    element: dict[str, Any],
    project: dict[str, Any],
) -> bool:
    source_ref = element.get("sourceRef")
    if not isinstance(source_ref, dict):
        return False
    shape = _find_shape(slide.shapes, int(source_ref["shapeId"]))
    if shape is None:
        raise ValueError(
            f"Native shape {source_ref['shapeId']} is missing from source slide "
            f"{source_ref.get('slideIndex')}"
        )

    original_bounds = source_ref.get("originalBounds", [])
    current_bounds = [
        element.get("x", 0),
        element.get("y", 0),
        element.get("width", 0),
        element.get("height", 0),
        element.get("rotation", 0),
    ]
    if len(original_bounds) == len(current_bounds) and any(
        _changed(current, original)
        for current, original in zip(current_bounds, original_bounds)
    ):
        _set_source_geometry(shape, element, source_ref, project, presentation)

    if element.get("type") == "text":
        text = str(element.get("text", ""))
        if text != source_ref.get("originalText", text):
            _replace_text_preserving_run_style(shape, text)
    elif element.get("type") == "table":
        rows = element.get("rows", [])
        if len(rows) != len(shape.table.rows):
            raise ValueError("Imported table row count cannot be changed")
        for row_index, row in enumerate(rows):
            if len(row) != len(shape.table.columns):
                raise ValueError("Imported table column count cannot be changed")
            for column_index, value in enumerate(row):
                cell = shape.table.cell(row_index, column_index)
                if str(value) != source_ref.get("originalRows", rows)[row_index][column_index]:
                    _replace_text_preserving_run_style(cell, str(value))
    _apply_source_style(shape, element, source_ref)
    return True


def _export_source_project(
    project: dict[str, Any],
    output: Path,
    source: Path,
) -> dict[str, Any]:
    presentation = Presentation(source)
    source_slides = list(presentation.slides)
    updated: set[tuple[int, int]] = set()
    fallback_ids: list[str] = []
    for slide_data in project["slides"]:
        source_index = int(slide_data.get("index", 1)) - 1
        if source_index < 0 or source_index >= len(source_slides):
            raise ValueError(f"Source slide {source_index + 1} is missing")
        source_slide = source_slides[source_index]
        for element in sorted(slide_data["elements"], key=lambda item: item.get("zIndex", 0)):
            if _apply_source_element(presentation, source_slide, element, project):
                updated.add((source_index, int(element["sourceRef"]["shapeId"])))
            elif element.get("type") == "text":
                _add_text(source_slide, element)
            elif element.get("type") == "table":
                _add_table(source_slide, element)
            elif element.get("type") in {"rect", "shape"}:
                _add_shape(source_slide, element)
            elif element.get("type") == "kpi":
                _add_kpi(source_slide, element)
            elif element.get("type") == "chart":
                for chart_shape in _add_chart(source_slide, element):
                    chart_shape.name = str(element.get("name") or "Chart")
            else:
                fallback_ids.append(element["id"])

    if len(project["slides"]) == 1 and len(source_slides) > 1:
        selected_source_index = int(project["slides"][0].get("index", 1)) - 1
        slide_ids = presentation.slides._sldIdLst
        for index in reversed(range(len(slide_ids))):
            if index != selected_source_index:
                del slide_ids[index]

    output.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(output)
    return {
        "projectId": project["id"],
        "updatedSourceElements": len(updated),
        "fallbackElements": fallback_ids,
    }


def export_project_pptx(
    project: dict[str, Any],
    output: Path,
    source: Path | None = None,
) -> dict[str, Any]:
    if source is not None:
        return _export_source_project(project, output, source)

    presentation = Presentation()
    presentation.slide_width = Inches(SLIDE_WIDTH_IN)
    presentation.slide_height = Inches(SLIDE_HEIGHT_IN)
    blank_layout = presentation.slide_layouts[6]
    fallback_ids: list[str] = []

    for slide_data in project["slides"]:
        slide = presentation.slides.add_slide(blank_layout)
        for element in sorted(slide_data["elements"], key=lambda item: item.get("zIndex", 0)):
            element_type = element.get("type")
            if element_type == "text":
                _add_text(slide, element)
            elif element_type == "table":
                _add_table(slide, element)
            elif element_type in {"rect", "shape"}:
                _add_shape(slide, element)
            elif element_type == "kpi":
                _add_kpi(slide, element)
            elif element_type == "chart":
                for chart_shape in _add_chart(slide, element):
                    chart_shape.name = str(element.get("name") or "Chart")
            else:
                _add_shape(slide, element)
                fallback_ids.append(element["id"])

    output.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(output)
    return {
        "projectId": project["id"],
        "fallbackElements": fallback_ids,
    }
