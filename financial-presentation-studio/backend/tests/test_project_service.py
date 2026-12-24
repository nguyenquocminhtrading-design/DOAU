import sys
from pathlib import Path


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from project_service import clone_project, preflight_project


def test_clone_is_independent_and_keeps_original():
    project = {
        "id": "p-1",
        "name": "Original",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [{"id": "s-1", "elements": [{"id": "e-1", "type": "text", "text": "Old"}]}],
    }

    cloned = clone_project(project, "Clone", "2026-12")
    cloned["slides"][0]["elements"][0]["text"] = "Changed"

    assert project["slides"][0]["elements"][0]["text"] == "Old"
    assert cloned["id"] != project["id"]
    assert cloned["period"] == "2026-12"


def test_preflight_reports_duplicate_and_out_of_bounds():
    project = {
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "elements": [
                    {"id": "e-1", "type": "rect", "x": 100, "y": 100, "width": 50, "height": 50},
                    {"id": "e-1", "type": "rect", "x": 1200, "y": 700, "width": 200, "height": 100},
                ]
            }
        ],
    }

    issues = preflight_project(project)

    assert "duplicate_id" in [issue["code"] for issue in issues]
    assert "out_of_bounds" in [issue["code"] for issue in issues]


def test_preflight_reports_missing_kpi_and_chart_data():
    project = {
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "elements": [
                    {"id": "e-kpi", "type": "kpi", "x": 0, "y": 0, "width": 100, "height": 100},
                    {"id": "e-chart", "type": "chart", "x": 0, "y": 0, "width": 100, "height": 100},
                ]
            }
        ],
    }

    issues = preflight_project(project)

    assert "missing_kpi_value" in [issue["code"] for issue in issues]
    assert "invalid_chart_data" in [issue["code"] for issue in issues]


def test_preflight_uses_browser_text_layout_measurements():
    project = {
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "elements": [
                    {
                        "id": "e-long-text",
                        "type": "text",
                        "x": 0,
                        "y": 0,
                        "width": 20,
                        "height": 20,
                        "text": "A long string that wraps",
                    }
                ]
            }
        ],
    }

    assert not preflight_project(project)
    issues = preflight_project(
        project,
        {"e-long-text": {"overflow": True, "lines": 2, "contentHeight": 45}},
    )
    assert [(issue["severity"], issue["code"]) for issue in issues] == [
        ("warning", "text_overflow")
    ]
    assert issues[0]["slideIndex"] == 1
    assert issues[0]["elementName"] == "text"
    assert issues[0]["details"] == {"lines": 2, "contentHeight": 45}


def test_preflight_distinguishes_preserved_images_from_missing_source_images():
    project = {
        "sourceDeckId": "t-source",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "elements": [
                    {
                        "id": "e-preserved",
                        "name": "Source background",
                        "type": "image",
                        "x": 0,
                        "y": 0,
                        "width": 1280,
                        "height": 720,
                        "nativeEditable": False,
                        "sourceRef": {
                            "imageInBackground": True,
                            "assetUrl": "/source-image.png",
                        },
                    },
                    {
                        "id": "e-missing",
                        "name": "Unlinked image",
                        "type": "image",
                        "x": 0,
                        "y": 0,
                        "width": 100,
                        "height": 100,
                        "nativeEditable": False,
                    },
                ]
            }
        ],
    }

    issues = preflight_project(project)

    assert [(issue["severity"], issue["code"]) for issue in issues] == [
        ("warning", "image_fallback"),
        ("error", "missing_image_source"),
    ]
    assert issues[0]["slideIndex"] == 1
    assert issues[0]["elementName"] == "Source background"
    assert issues[1]["elementName"] == "Unlinked image"


def test_preflight_only_accepts_unchanged_source_slide_clipping():
    source_bounds = [1270, 10, 20, 20, 0]
    project = {
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "elements": [
                    {
                        "id": "e-source-bleed",
                        "type": "text",
                        "x": 1270,
                        "y": 10,
                        "width": 20,
                        "height": 20,
                        "rotation": 0,
                        "sourceRef": {
                            "clippedBySlide": True,
                            "originalBounds": source_bounds,
                        },
                    }
                ]
            }
        ],
    }

    issues = preflight_project(project)
    assert [(issue["severity"], issue["code"]) for issue in issues] == [
        ("warning", "source_slide_clip")
    ]

    project["slides"][0]["elements"][0]["x"] = 1271
    issues = preflight_project(project)
    assert [(issue["severity"], issue["code"]) for issue in issues] == [
        ("error", "out_of_bounds")
    ]
