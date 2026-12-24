import sys
from pathlib import Path


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from components_service import insert_component


def test_component_reuse_creates_new_element_ids():
    project = {
        "slides": [
            {"elements": []},
            {"elements": []},
        ]
    }
    component = {
        "elements": [
            {"id": "e-original", "type": "text", "text": "Shared"},
        ]
    }

    updated = insert_component(project, component, 1)

    assert updated["slides"][0]["elements"] == []
    assert updated["slides"][1]["elements"][0]["id"] != "e-original"
    assert project["slides"][1]["elements"] == []
