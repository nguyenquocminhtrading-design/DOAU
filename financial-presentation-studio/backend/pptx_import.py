from __future__ import annotations

import math
import uuid
from typing import Any, Iterator
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE


CANONICAL_WIDTH = 1280
CANONICAL_HEIGHT = 720
IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _multiply(left: tuple[float, ...], right: tuple[float, ...]) -> tuple[float, ...]:
    a1, b1, c1, d1, e1, f1 = left
    a2, b2, c2, d2, e2, f2 = right
    return (
        a1 * a2 + c1 * b2,
        b1 * a2 + d1 * b2,
        a1 * c2 + c1 * d2,
        b1 * c2 + d1 * d2,
        a1 * e2 + c1 * f2 + e1,
        b1 * e2 + d1 * f2 + f1,
    )


def _translation(x: float, y: float) -> tuple[float, ...]:
    return (1.0, 0.0, 0.0, 1.0, x, y)


def _rotation(degrees: float) -> tuple[float, ...]:
    radians = math.radians(degrees)
    cosine = math.cos(radians)
    sine = math.sin(radians)
    return (cosine, sine, -sine, cosine, 0.0, 0.0)


def _group_transform(shape: Any) -> tuple[float, ...]:
    transform = shape._element.grpSpPr.xfrm
    offset = transform.off
    extent = transform.ext
    child_offset = transform.chOff
    child_extent = transform.chExt
    if not child_extent.cx or not child_extent.cy:
        return IDENTITY

    scale_x = extent.cx / child_extent.cx
    scale_y = extent.cy / child_extent.cy
    flip_x = str(transform.flipH).lower() in {"1", "true"}
    flip_y = str(transform.flipV).lower() in {"1", "true"}
    flip = (
        -1.0 if flip_x else 1.0,
        0.0,
        0.0,
        -1.0 if flip_y else 1.0,
        extent.cx if flip_x else 0.0,
        extent.cy if flip_y else 0.0,
    )
    center_x = extent.cx / 2
    center_y = extent.cy / 2
    group_rotation = int(transform.rot or 0) / 60000

    matrix = _translation(-child_offset.x, -child_offset.y)
    matrix = _multiply((scale_x, 0.0, 0.0, scale_y, 0.0, 0.0), matrix)
    matrix = _multiply(flip, matrix)
    matrix = _multiply(_translation(-center_x, -center_y), matrix)
    matrix = _multiply(_rotation(group_rotation), matrix)
    matrix = _multiply(_translation(center_x, center_y), matrix)
    return _multiply(_translation(offset.x, offset.y), matrix)


def _iter_shapes(
    shapes: Any,
    parent_matrix: tuple[float, ...] = IDENTITY,
    group_path: tuple[int, ...] = (),
) -> Iterator[tuple[Any, tuple[float, ...], tuple[int, ...]]]:
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(
                shape.shapes,
                _multiply(parent_matrix, _group_transform(shape)),
                group_path + (shape.shape_id,),
            )
        else:
            yield shape, parent_matrix, group_path


def _point(matrix: tuple[float, ...], x: float, y: float) -> tuple[float, float]:
    a, b, c, d, e, f = matrix
    return (a * x + c * y + e, b * x + d * y + f)


def _shape_bounds(shape: Any, matrix: tuple[float, ...]) -> tuple[float, float, float, float]:
    center_x = shape.left + shape.width / 2
    center_y = shape.top + shape.height / 2
    local_rotation = _multiply(
        _translation(center_x, center_y),
        _multiply(
            _rotation(float(getattr(shape, "rotation", 0))),
            _translation(-center_x, -center_y),
        ),
    )
    combined = _multiply(matrix, local_rotation)
    points = [
        _point(combined, shape.left, shape.top),
        _point(combined, shape.left + shape.width, shape.top),
        _point(combined, shape.left, shape.top + shape.height),
        _point(combined, shape.left + shape.width, shape.top + shape.height),
    ]
    xs = [point[0] for point in points]
    ys = [point[1] for point in points]
    return min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)


def _rgb_hex(color: Any, default: str = "#111827") -> str:
    try:
        if color.type is not None and color.rgb:
            return f"#{str(color.rgb)}"
    except (AttributeError, TypeError, ValueError):
        pass
    return default


def _run_style(run: Any) -> dict[str, Any]:
    font = run.font
    style: dict[str, Any] = {}
    if font.name:
        style["fontFamily"] = font.name
    if font.size:
        style["fontSize"] = round(font.size.pt, 3)
    if font.bold is not None:
        style["bold"] = bool(font.bold)
    if font.italic is not None:
        style["italic"] = bool(font.italic)
    if font.underline is not None:
        style["underline"] = bool(font.underline)
    color = _rgb_hex(font.color)
    if color != "#111827":
        style["fill"] = color
    return style


def _text_metadata(shape: Any) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    paragraphs = []
    primary_style: dict[str, Any] = {}
    for paragraph in shape.text_frame.paragraphs:
        runs = []
        for run in paragraph.runs:
            run_style = _run_style(run)
            if not primary_style and run_style:
                primary_style = run_style.copy()
            runs.append({"text": run.text, "style": run_style})
        paragraphs.append(
            {
                "text": paragraph.text,
                "alignment": (
                    str(paragraph.alignment).split(".")[-1].lower()
                    if paragraph.alignment is not None
                    else "left"
                ),
                "level": paragraph.level,
                "runs": runs,
            }
        )
    if not primary_style:
        primary_style = {"fontSize": 18.0, "fontFamily": "Arial"}

    frame = shape.text_frame
    insets = {
        "marginLeft": round(frame.margin_left / 9525, 2),
        "marginRight": round(frame.margin_right / 9525, 2),
        "marginTop": round(frame.margin_top / 9525, 2),
        "marginBottom": round(frame.margin_bottom / 9525, 2),
    }
    primary_style.update(insets)
    if paragraphs:
        primary_style["textAlign"] = paragraphs[0]["alignment"]
    primary_style["verticalAlign"] = (
        str(frame.vertical_anchor).split(".")[-1].lower()
        if frame.vertical_anchor is not None
        else "middle"
    )
    return primary_style, paragraphs


def _table_metadata(shape: Any, scale_x: float, scale_y: float) -> dict[str, Any]:
    table = shape.table
    cells = []
    for row in table.rows:
        cell_styles = []
        for cell in row.cells:
            paragraph_styles = []
            for paragraph in cell.text_frame.paragraphs:
                run_styles = [_run_style(run) for run in paragraph.runs]
                paragraph_styles.append(
                    {
                        "alignment": (
                            str(paragraph.alignment).split(".")[-1].lower()
                            if paragraph.alignment is not None
                            else "left"
                        ),
                        "runs": run_styles,
                    }
                )
            first_run_style = next(
                (
                    style
                    for paragraph in paragraph_styles
                    for style in paragraph["runs"]
                ),
                {},
            )
            cell_styles.append(
                {
                    **first_run_style,
                    "verticalAlign": (
                        str(cell.vertical_anchor).split(".")[-1].lower()
                        if cell.vertical_anchor is not None
                        else "middle"
                    ),
                    "alignment": (
                        paragraph_styles[0]["alignment"]
                        if paragraph_styles
                        else "left"
                    ),
                }
            )
        cells.append(cell_styles)
    return {
        "columnWidths": [round(column.width * scale_x, 2) for column in table.columns],
        "rowHeights": [round(row.height * scale_y, 2) for row in table.rows],
        "cells": cells,
    }


def _picture_fill(shape: Any) -> Any | None:
    try:
        if "PICTURE" in str(shape.fill.type):
            return shape.fill._xPr.blipFill
    except (AttributeError, TypeError, ValueError):
        pass
    return None


def shape_to_element(
    shape: Any,
    slide_width: int,
    slide_height: int,
    slide_index: int,
    index: int,
    matrix: tuple[float, ...],
    group_path: tuple[int, ...],
    source_deck_id: str,
) -> dict[str, Any]:
    scale_x = CANONICAL_WIDTH / slide_width
    scale_y = CANONICAL_HEIGHT / slide_height
    left, top, width, height = _shape_bounds(shape, matrix)
    x = left * scale_x
    y = top * scale_y
    element_width = width * scale_x
    element_height = height * scale_y
    matrix_angle = math.degrees(math.atan2(matrix[1], matrix[0]))
    rotation = (float(getattr(shape, "rotation", 0)) + matrix_angle) % 360
    source_ref: dict[str, Any] = {
        "slideIndex": slide_index,
        "shapeId": shape.shape_id,
        "groupPath": list(group_path),
        "transformMatrix": list(matrix),
        "nativeBounds": [
            int(shape.left),
            int(shape.top),
            int(shape.width),
            int(shape.height),
        ],
        "originalBounds": [
            round(x, 4),
            round(y, 4),
            round(element_width, 4),
            round(element_height, 4),
            round(rotation, 4),
        ],
    }
    source_ref["clippedBySlide"] = (
        x < 0
        or y < 0
        or x + element_width > CANONICAL_WIDTH
        or y + element_height > CANONICAL_HEIGHT
    )
    element = {
        "id": f"pptx-{slide_index}-{shape.shape_id}",
        "type": "shape",
        "name": getattr(shape, "name", f"shape-{index}"),
        "x": round(x, 2),
        "y": round(y, 2),
        "width": round(element_width, 2),
        "height": round(element_height, 2),
        "rotation": round(rotation, 2),
        "zIndex": index,
        "groupId": None,
        "locked": False,
        "style": {},
        "dataBinding": None,
        "nativeEditable": True,
        "sourceRef": source_ref,
    }

    image_fill = _picture_fill(shape)
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE or image_fill is not None:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            crop = {
                "left": float(shape.crop_left),
                "top": float(shape.crop_top),
                "right": float(shape.crop_right),
                "bottom": float(shape.crop_bottom),
            }
        else:
            crop_rect = image_fill.srcRect
            crop = {
                "left": int(crop_rect.l or 0) / 100000 if crop_rect is not None else 0,
                "top": int(crop_rect.t or 0) / 100000 if crop_rect is not None else 0,
                "right": int(crop_rect.r or 0) / 100000 if crop_rect is not None else 0,
                "bottom": int(crop_rect.b or 0) / 100000 if crop_rect is not None else 0,
            }
        source_ref["imageCrop"] = crop
        source_ref["assetUrl"] = (
            f"/api/source-decks/{source_deck_id}/images/{slide_index}/{shape.shape_id}"
        )
        if image_fill is not None:
            source_ref["imageInBackground"] = True
        element.update(
            {
                "type": "image",
                "nativeEditable": False,
                "fallback": {"kind": "image"},
                "style": {"fill": "#1F2937"},
            }
        )
        source_ref["originalStyle"] = element["style"].copy()
        return element

    if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
        element["type"] = "table"
        element["rows"] = [[cell.text for cell in row.cells] for row in shape.table.rows]
        element["tableLayout"] = _table_metadata(shape, scale_x, scale_y)
        source_ref["originalRows"] = [row.copy() for row in element["rows"]]
        return element

    if getattr(shape, "has_text_frame", False) and getattr(shape, "text", "").strip():
        style, rich_text = _text_metadata(shape)
        element.update(
            {
                "type": "text",
                "text": shape.text,
                "style": style,
                "richText": rich_text,
            }
        )
        try:
            if shape.fill.type is not None:
                element["style"]["backgroundFill"] = _rgb_hex(shape.fill.fore_color, "#FFFFFF")
        except (AttributeError, TypeError, ValueError):
            pass
        source_ref["originalText"] = shape.text
        source_ref["originalStyle"] = style.copy()
        source_ref["originalStyle"]["backgroundFill"] = element["style"].get("backgroundFill")
        return element

    if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
        shape_type = getattr(shape, "auto_shape_type", None)
        element["shape"] = (
            "oval"
            if shape_type
            == MSO_AUTO_SHAPE_TYPE.OVAL
            else "rect"
        )
        try:
            element["style"] = {
                "fill": _rgb_hex(shape.fill.fore_color, "#E5E7EB"),
                "stroke": _rgb_hex(shape.line.color, "#94A3B8"),
            }
        except (AttributeError, TypeError, ValueError):
            element["style"] = {"fill": "#E5E7EB"}
        source_ref["originalStyle"] = element["style"].copy()
        return element

    element.update(
        {
            "type": "shape",
            "nativeEditable": False,
            "fallback": {"kind": "shape"},
        }
    )
    return element


def presentation_to_project(
    presentation: Presentation,
    name: str,
    source_deck_id: str,
) -> dict[str, Any]:
    slides = []
    for slide_index, slide in enumerate(presentation.slides, start=1):
        elements = [
            shape_to_element(
                shape,
                presentation.slide_width,
                presentation.slide_height,
                slide_index,
                index,
                matrix,
                group_path,
                source_deck_id,
            )
            for index, (shape, matrix, group_path) in enumerate(_iter_shapes(slide.shapes))
        ]
        slides.append({"id": f"s-{slide_index}", "index": slide_index, "elements": elements})
    return {
        "id": f"p-{uuid.uuid4()}",
        "name": name,
        "slideWidth": CANONICAL_WIDTH,
        "slideHeight": CANONICAL_HEIGHT,
        "sourceDeckId": source_deck_id,
        "slides": slides,
    }


def build_editor_preview(source: Path, output: Path) -> None:
    presentation = Presentation(source)

    def clear_shapes(shapes: Any) -> None:
        for shape in list(shapes):
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                clear_shapes(shape.shapes)
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                shape._element.getparent().remove(shape._element)
            elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                if _picture_fill(shape) is None:
                    shape._element.getparent().remove(shape._element)
            elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for paragraph in cell.text_frame.paragraphs:
                            for run in paragraph.runs:
                                run.text = ""
            elif getattr(shape, "has_text_frame", False):
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.text = ""

    for slide in presentation.slides:
        clear_shapes(slide.shapes)
    output.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(output)
