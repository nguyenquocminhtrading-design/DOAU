import sys
from pathlib import Path
from types import SimpleNamespace

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


BACKEND = Path(__file__).resolve().parents[1]
REPO_ROOT = BACKEND.parents[1]
TEMPLATE = (
    REPO_ROOT
    / "04_reports"
    / "2026-11"
    / "DOAU_Exco_Report_2026-11_hybrid_editable_text.pptx.pptx"
)
sys.path.insert(0, str(BACKEND))

from project_service import preflight_project
from pptx_import import (
    _group_transform,
    _multiply,
    _point,
    build_editor_preview,
    presentation_to_project,
)


def _group(off, ext, child_offset, child_extent, rotation=0):
    transform = SimpleNamespace(
        off=SimpleNamespace(x=off[0], y=off[1]),
        ext=SimpleNamespace(cx=ext[0], cy=ext[1]),
        chOff=SimpleNamespace(x=child_offset[0], y=child_offset[1]),
        chExt=SimpleNamespace(cx=child_extent[0], cy=child_extent[1]),
        flipH="false",
        flipV="false",
        rot=rotation * 60000,
    )
    return SimpleNamespace(
        _element=SimpleNamespace(
            grpSpPr=SimpleNamespace(xfrm=transform),
        )
    )


def _count_source_images(shapes):
    count = 0
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            count += _count_source_images(shape.shapes)
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            count += 1
            continue
        try:
            if "PICTURE" in str(shape.fill.type):
                count += 1
        except (AttributeError, TypeError, ValueError):
            pass
    return count


def test_group_transform_scales_offsets_rotates_and_composes():
    outer = _group((100, 200), (300, 200), (5, 7), (100, 50))
    inner = _group((10, 20), (120, 60), (2, 3), (40, 20), rotation=90)

    outer_matrix = _group_transform(outer)
    inner_matrix = _group_transform(inner)
    nested_matrix = _multiply(outer_matrix, inner_matrix)

    assert _point(outer_matrix, 5, 7) == (100, 200)
    assert _point(outer_matrix, 105, 57) == (400, 400)
    assert _point(inner_matrix, 22, 13) == (70, 50)
    assert _point(nested_matrix, 22, 13) == (295, 372)


def test_template_import_preserves_ids_assets_tables_and_bounds():
    presentation = Presentation(TEMPLATE)
    project = presentation_to_project(presentation, "DOAU", "t-00000000-0000-0000-0000-000000000000")
    counts = {}
    for slide in project["slides"]:
        for element in slide["elements"]:
            counts[element["type"]] = counts.get(element["type"], 0) + 1

    assert len(project["slides"]) == 14
    assert counts == {"image": 14, "text": 112, "shape": 6, "table": 2}
    assert all(
        element["id"] == f"pptx-{slide['index']}-{element['sourceRef']['shapeId']}"
        for slide in project["slides"]
        for element in slide["elements"]
    )
    assert all(
        image["sourceRef"]["assetUrl"]
        for slide in project["slides"]
        for image in slide["elements"]
        if image["type"] == "image"
    )
    assert all(
        len(table["rows"]) == 6 and len(table["rows"][0]) == 7
        for slide in project["slides"]
        for table in slide["elements"]
        if table["type"] == "table"
    )
    issues = preflight_project(project)
    assert not [issue for issue in issues if issue["severity"] == "error"]
    assert len([issue for issue in issues if issue["code"] == "source_slide_clip"]) == 3


def test_editor_preview_keeps_background_and_blanks_editable_content(tmp_path):
    preview_path = tmp_path / "preview.pptx"
    build_editor_preview(TEMPLATE, preview_path)
    preview = Presentation(preview_path)

    assert len(preview.slides) == 14
    assert _count_source_images(preview.slides[0].shapes) == 1
    assert all(
        not shape.text.strip()
        for slide in preview.slides
        for shape in slide.shapes
        if shape.has_text_frame
    )
    assert all(
        not cell.text.strip()
        for slide in preview.slides
        for shape in slide.shapes
        if shape.shape_type == MSO_SHAPE_TYPE.TABLE
        for row in shape.table.rows
        for cell in row.cells
    )
    assert all(
        shape.shape_type != MSO_SHAPE_TYPE.PICTURE
        for slide in preview.slides
        for shape in slide.shapes
    )
