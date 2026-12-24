from __future__ import annotations

from copy import deepcopy
from typing import Any
from uuid import uuid4


def insert_component(
    project: dict[str, Any],
    component: dict[str, Any],
    slide_index: int,
) -> dict[str, Any]:
    updated = deepcopy(project)
    if slide_index < 0 or slide_index >= len(updated.get("slides", [])):
        raise ValueError("Slide index out of range")
    elements = component.get("elements", [])
    for element in elements:
        inserted = deepcopy(element)
        inserted["id"] = f"e-{uuid4()}"
        updated["slides"][slide_index]["elements"].append(inserted)
    return updated
