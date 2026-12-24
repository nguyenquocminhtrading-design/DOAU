import sys
from pathlib import Path

import pytest


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from models import normalize_project


def test_normalizes_legacy_project_to_canonical_canvas():
    project = {
        "id": "p-1",
        "name": "Legacy",
        "slideWidth": 1000,
        "slideHeight": 562.5,
        "slides": [
            {
                "id": "s-1",
                "index": 1,
                "elements": [
                    {
                        "id": "e-1",
                        "kind": "text",
                        "x": 50,
                        "y": 25,
                        "w": 200,
                        "h": 40,
                        "text": "Revenue",
                        "fill": "#112233",
                        "fontSize": 18,
                        "native": True,
                    }
                ],
            }
        ],
    }

    normalized = normalize_project(project)
    element = normalized["slides"][0]["elements"][0]

    assert normalized["slideWidth"] == 1280
    assert normalized["slideHeight"] == 720
    assert element["x"] == 64
    assert element["y"] == 32
    assert element["width"] == 256
    assert element["height"] == 51.2
    assert element["type"] == "text"
    assert element["style"]["fill"] == "#112233"
    assert element["style"]["fontSize"] == 18
    assert element["nativeEditable"] is True
    assert "kind" not in element
    assert "w" not in element


def test_preserves_canonical_project_coordinates():
    project = {
        "id": "p-2",
        "name": "Canonical",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "id": "s-1",
                "elements": [
                    {
                        "id": "e-1",
                        "type": "rect",
                        "x": 100,
                        "y": 80,
                        "width": 300,
                        "height": 200,
                    }
                ],
            }
        ],
    }

    normalized = normalize_project(project)
    element = normalized["slides"][0]["elements"][0]

    assert element["x"] == 100
    assert element["y"] == 80
    assert element["width"] == 300
    assert element["height"] == 200


def test_rejects_duplicate_element_ids():
    project = {
        "id": "p-3",
        "name": "Duplicate",
        "slideWidth": 1280,
        "slideHeight": 720,
        "slides": [
            {
                "id": "s-1",
                "elements": [
                    {"id": "e-same", "type": "text", "x": 0, "y": 0, "width": 10, "height": 10},
                    {"id": "e-same", "type": "rect", "x": 0, "y": 0, "width": 10, "height": 10},
                ],
            }
        ],
    }

    with pytest.raises(ValueError, match="Duplicate element ID"):
        normalize_project(project)


def test_normalization_is_idempotent():
    project = {
        "id": "p-4",
        "name": "Round trip",
        "slideWidth": 1000,
        "slideHeight": 562.5,
        "slides": [
            {
                "id": "s-1",
                "elements": [
                    {
                        "id": "e-1",
                        "kind": "rect",
                        "x": 10,
                        "y": 20,
                        "w": 30,
                        "h": 40,
                    }
                ],
            }
        ],
    }

    normalized = normalize_project(project)
    normalized_again = normalize_project(normalized)

    assert normalized_again == normalized
