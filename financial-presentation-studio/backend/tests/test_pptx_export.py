import hashlib
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from pptx_service import EMU_PER_PX, export_project_pptx
from pptx_import import presentation_to_project


TEMPLATE = BACKEND.parents[1] / "04_reports" / "2026-11" / "DOAU_Exco_Report_2026-11_hybrid_editable_text.pptx.pptx"


def _find_shape(shapes, shape_id):
    for shape in shapes:
        if shape.shape_id == shape_id:
            return shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            found = _find_shape(shape.shapes, shape_id)
            if found is not None:
                return found
    return None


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


def _count_shapes(shapes):
    return sum(
        1 + (_count_shapes(shape.shapes) if shape.shape_type == MSO_SHAPE_TYPE.GROUP else 0)
        for shape in shapes
    )


def _image_digests(shapes):
    digests = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            digests.extend(_image_digests(shape.shapes))
        elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            digests.append(hashlib.sha256(shape.image.blob).hexdigest())
        else:
            try:
                if "PICTURE" in str(shape.fill.type):
                    blip = shape.fill._xPr.blipFill.blip
                    image = shape.part.related_part(blip.rEmbed)
                    digests.append(hashlib.sha256(image.blob).hexdigest())
            except (AttributeError, KeyError, TypeError, ValueError):
                pass
    return sorted(digests)


def _picture_geometry(shapes):
    return sorted(
        (
            shape.shape_id,
            shape.left,
            shape.top,
            shape.width,
            shape.height,
            shape.crop_left,
            shape.crop_top,
            shape.crop_right,
            shape.crop_bottom,
        )
        for shape in shapes
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE
    )


def test_exports_native_text_and_shape_positions(tmp_path):
    project = {
        "id": "p-export",
        "name": "Export",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "id": "s-1",
                "index": 1,
                "elements": [
                    {
                        "id": "e-text",
                        "type": "text",
                        "x": 100,
                        "y": 50,
                        "width": 300,
                        "height": 60,
                        "rotation": 0,
                        "zIndex": 1,
                        "groupId": None,
                        "locked": False,
                        "style": {"fill": "#112233", "fontSize": 18},
                        "dataBinding": None,
                        "text": "Revenue",
                    },
                    {
                        "id": "e-shape",
                        "type": "rect",
                        "x": 500,
                        "y": 200,
                        "width": 250,
                        "height": 120,
                        "rotation": 15,
                        "zIndex": 0,
                        "groupId": None,
                        "locked": False,
                        "style": {"fill": "#AABBCC"},
                        "dataBinding": None,
                    },
                ],
            }
        ],
    }
    output = tmp_path / "project.pptx"

    manifest = export_project_pptx(project, output)
    reopened = Presentation(output)
    shapes = reopened.slides[0].shapes

    assert manifest["fallbackElements"] == []
    assert len(shapes) == 2
    assert abs(shapes[0].left - 500 * EMU_PER_PX) <= EMU_PER_PX
    assert abs(shapes[0].top - 200 * EMU_PER_PX) <= EMU_PER_PX
    assert abs(shapes[1].left - 100 * EMU_PER_PX) <= EMU_PER_PX
    assert abs(shapes[1].top - 50 * EMU_PER_PX) <= EMU_PER_PX
    assert shapes[1].text == "Revenue"


def test_exports_new_text_box_as_native_editable_text_with_typography(tmp_path):
    project = {
        "id": "p-text-box",
        "name": "Text box",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [{
            "id": "s-1",
            "index": 1,
            "elements": [{
                "id": "e-new-text",
                "type": "text",
                "x": 80,
                "y": 120,
                "width": 320,
                "height": 96,
                "rotation": 0,
                "zIndex": 0,
                "groupId": None,
                "locked": False,
                "style": {
                    "fill": "#123456",
                    "fontFamily": "Arial",
                    "fontSize": 20,
                    "bold": True,
                    "italic": True,
                    "textAlign": "center",
                    "verticalAlign": "middle",
                },
                "dataBinding": None,
                "text": "Studio-created text",
                "nativeEditable": True,
            }],
        }],
    }
    output = tmp_path / "text-box.pptx"

    export_project_pptx(project, output)

    shape = Presentation(output).slides[0].shapes[0]
    paragraph = shape.text_frame.paragraphs[0]
    run = paragraph.runs[0]
    assert shape.has_text_frame
    assert shape.text == "Studio-created text"
    assert run.font.bold is True
    assert run.font.italic is True
    assert paragraph.alignment == PP_ALIGN.CENTER
    assert shape.text_frame.vertical_anchor == MSO_ANCHOR.MIDDLE


def test_exports_native_kpi_group_and_chart(tmp_path):
    project = {
        "id": "p-native",
        "name": "Native KPI and Chart",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "id": "s-1",
                "index": 1,
                "elements": [
                    {
                        "id": "e-kpi",
                        "type": "kpi",
                        "x": 100,
                        "y": 100,
                        "width": 300,
                        "height": 120,
                        "rotation": 0,
                        "zIndex": 0,
                        "groupId": None,
                        "locked": False,
                        "style": {"fill": "#A30008", "fontSize": 24},
                        "dataBinding": None,
                        "kpi": {
                            "value": "10.08M",
                            "unit": "USD",
                            "comparison": "+12% YoY",
                        },
                    },
                    {
                        "id": "e-chart",
                        "type": "chart",
                        "x": 500,
                        "y": 100,
                        "width": 600,
                        "height": 320,
                        "rotation": 0,
                        "zIndex": 1,
                        "groupId": None,
                        "locked": False,
                        "style": {},
                        "dataBinding": None,
                        "chart": {
                            "type": "column",
                            "categories": ["Jan", "Feb"],
                            "series": [{"name": "Revenue", "values": [10, 12]}],
                            "legend": True,
                            "title": "Revenue",
                        },
                    },
                ],
            }
        ],
    }
    output = tmp_path / "native.pptx"

    manifest = export_project_pptx(project, output)
    reopened = Presentation(output)
    shapes = reopened.slides[0].shapes

    assert manifest["fallbackElements"] == []
    assert shapes[0].shape_type == MSO_SHAPE_TYPE.GROUP
    assert len(shapes[0].shapes) == 2
    assert "10.08M" in shapes[0].shapes[1].text
    assert shapes[1].has_chart
    assert shapes[1].chart.series[0].name == "Revenue"


def test_exports_combo_chart_as_native_column_and_line(tmp_path):
    project = {
        "id": "p-combo",
        "name": "Combo",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "id": "s-1",
                "index": 1,
                "elements": [
                    {
                        "id": "e-combo",
                        "type": "chart",
                        "x": 100,
                        "y": 100,
                        "width": 600,
                        "height": 320,
                        "rotation": 0,
                        "zIndex": 0,
                        "groupId": None,
                        "locked": False,
                        "style": {},
                        "dataBinding": None,
                        "chart": {
                            "type": "combo",
                            "categories": ["Jan", "Feb"],
                            "series": [
                                {"name": "Revenue", "values": [10, 12]},
                                {"name": "Margin", "values": [20, 22]},
                            ],
                        },
                    }
                ],
            }
        ],
    }
    output = tmp_path / "combo.pptx"

    manifest = export_project_pptx(project, output)
    reopened = Presentation(output)
    shapes = reopened.slides[0].shapes

    assert manifest["fallbackElements"] == []
    assert len(shapes) == 2
    assert shapes[0].has_chart
    assert shapes[1].has_chart


def test_source_export_preserves_template_and_applies_text_table_and_group_edits(tmp_path):
    source_hash = hashlib.sha256(TEMPLATE.read_bytes()).hexdigest()
    original = Presentation(TEMPLATE)
    project = presentation_to_project(
        original,
        "DOAU",
        "t-00000000-0000-0000-0000-000000000000",
    )
    title = next(element for element in project["slides"][0]["elements"] if element["type"] == "text")
    original_title = _find_shape(original.slides[0].shapes, title["sourceRef"]["shapeId"])
    original_title_run = original_title.text_frame.paragraphs[0].runs[0]
    original_title_style = (
        original_title_run.font.name,
        original_title_run.font.size,
        original_title_run.font.bold,
        original_title_run.font.italic,
        original_title_run.font.color.rgb,
    )
    title["text"] = "Edited cover title"
    table_element = next(
        element for element in project["slides"][12]["elements"] if element["type"] == "table"
    )
    table_element["rows"][0][0] = "Edited cell"
    original_table = _find_shape(original.slides[12].shapes, table_element["sourceRef"]["shapeId"])
    original_cell = original_table.table.cell(0, 0)
    original_run = original_cell.text_frame.paragraphs[0].runs[0]
    original_cell_style = (
        original_cell.text_frame.paragraphs[0].alignment,
        original_run.font.name,
        original_run.font.size,
        original_run.font.bold,
        original_run.font.italic,
    )
    grouped_shape = next(
        element
        for element in project["slides"][12]["elements"]
        if element["type"] == "shape" and element["sourceRef"]["groupPath"]
    )
    grouped_shape["x"] += 5

    output = tmp_path / "source-preserved.pptx"
    manifest = export_project_pptx(project, output, TEMPLATE)
    reopened = Presentation(output)
    output_table = _find_shape(
        reopened.slides[12].shapes,
        table_element["sourceRef"]["shapeId"],
    )
    output_cell = output_table.table.cell(0, 0)
    output_run = output_cell.text_frame.paragraphs[0].runs[0]
    output_cell_style = (
        output_cell.text_frame.paragraphs[0].alignment,
        output_run.font.name,
        output_run.font.size,
        output_run.font.bold,
        output_run.font.italic,
    )
    output_title_run = _find_shape(
        reopened.slides[0].shapes,
        title["sourceRef"]["shapeId"],
    ).text_frame.paragraphs[0].runs[0]
    output_title_style = (
        output_title_run.font.name,
        output_title_run.font.size,
        output_title_run.font.bold,
        output_title_run.font.italic,
        output_title_run.font.color.rgb,
    )

    assert len(reopened.slides) == 14
    assert len(reopened.slide_masters) == len(original.slide_masters)
    assert sum(_count_source_images(slide.shapes) for slide in reopened.slides) == 14
    assert sorted(
        digest for slide in reopened.slides for digest in _image_digests(slide.shapes)
    ) == sorted(
        digest for slide in original.slides for digest in _image_digests(slide.shapes)
    )
    assert [
        _picture_geometry(slide.shapes) for slide in reopened.slides
    ] == [
        _picture_geometry(slide.shapes) for slide in original.slides
    ]
    assert [
        _count_shapes(slide.shapes) for slide in reopened.slides
    ] == [_count_shapes(slide.shapes) for slide in original.slides]
    assert [slide.slide_layout.name for slide in reopened.slides] == [
        slide.slide_layout.name for slide in original.slides
    ]
    assert _find_shape(reopened.slides[0].shapes, title["sourceRef"]["shapeId"]).text == "Edited cover title"
    assert output_title_style == original_title_style
    assert output_cell.text == "Edited cell"
    assert output_table.table._tbl.tblPr.xml == original_table.table._tbl.tblPr.xml
    assert [column.width for column in output_table.table.columns] == [
        column.width for column in original_table.table.columns
    ]
    assert [row.height for row in output_table.table.rows] == [
        row.height for row in original_table.table.rows
    ]
    assert output_cell_style == original_cell_style
    assert manifest["updatedSourceElements"] >= 3
    assert hashlib.sha256(TEMPLATE.read_bytes()).hexdigest() == source_hash

    roundtrip = presentation_to_project(reopened, "roundtrip", project["sourceDeckId"])
    roundtrip_shape = next(
        element
        for element in roundtrip["slides"][12]["elements"]
        if element["sourceRef"]["shapeId"] == grouped_shape["sourceRef"]["shapeId"]
    )
    assert abs(roundtrip_shape["x"] - grouped_shape["x"]) < 0.1
