from __future__ import annotations

from copy import deepcopy
from typing import Any
from uuid import uuid4


CANONICAL_WIDTH = 1280
CANONICAL_HEIGHT = 720
LEGACY_WIDTH = 1000
LEGACY_HEIGHT = 562.5


def _canonical_type(element: dict[str, Any]) -> str:
    element_type = element.get("type") or element.get("kind") or "shape"
    if element_type in {"text", "rect", "shape", "image", "table", "kpi", "chart", "component"}:
        return element_type
    raise ValueError(f"Unsupported element type: {element_type}")


def _number(value: Any, default: float = 0) -> float:
    if isinstance(value, bool):
        return default
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def normalize_element(element: dict[str, Any], index: int, scale_x: float, scale_y: float) -> dict[str, Any]:
    normalized = deepcopy(element)
    normalized["id"] = str(normalized.get("id") or f"e-{uuid4()}")
    normalized["type"] = _canonical_type(normalized)
    normalized["x"] = round(_number(normalized.get("x")) * scale_x, 4)
    normalized["y"] = round(_number(normalized.get("y")) * scale_y, 4)
    normalized["width"] = round(
        _number(normalized.get("width", normalized.get("w"))) * scale_x,
        4,
    )
    normalized["height"] = round(
        _number(normalized.get("height", normalized.get("h"))) * scale_y,
        4,
    )
    normalized["rotation"] = _number(normalized.get("rotation"))
    normalized["zIndex"] = int(normalized.get("zIndex", index))
    normalized["groupId"] = normalized.get("groupId")
    normalized["locked"] = bool(normalized.get("locked", False))

    style = deepcopy(normalized.get("style") or {})
    if normalized.get("fill") is not None:
        style.setdefault("fill", normalized["fill"])
    if normalized.get("fontSize") is not None:
        style.setdefault("fontSize", normalized["fontSize"])
    normalized["style"] = style

    data_binding = normalized.get("dataBinding")
    normalized["dataBinding"] = deepcopy(data_binding) if isinstance(data_binding, dict) else None

    if "nativeEditable" in normalized:
        normalized["nativeEditable"] = bool(normalized["nativeEditable"])
    else:
        normalized["nativeEditable"] = bool(normalized.get("native", True))

    normalized.pop("kind", None)
    normalized.pop("w", None)
    normalized.pop("h", None)
    normalized.pop("fill", None)
    normalized.pop("fontSize", None)
    normalized.pop("native", None)
    return normalized


def validate_element_ids(project: dict[str, Any]) -> None:
    ids: set[str] = set()
    for slide in project.get("slides", []):
        for element in slide.get("elements", []):
            element_id = element.get("id")
            if not element_id:
                raise ValueError("Element ID is required")
            if element_id in ids:
                raise ValueError(f"Duplicate element ID: {element_id}")
            ids.add(element_id)


def normalize_project(project: dict[str, Any]) -> dict[str, Any]:
    normalized = deepcopy(project)
    old_width = _number(normalized.get("slideWidth"), LEGACY_WIDTH)
    old_height = _number(normalized.get("slideHeight"), LEGACY_HEIGHT)
    is_legacy_canvas = old_width == LEGACY_WIDTH and old_height == LEGACY_HEIGHT
    scale_x = CANONICAL_WIDTH / old_width if old_width else 1
    scale_y = CANONICAL_HEIGHT / old_height if old_height else 1

    normalized["id"] = str(normalized.get("id") or f"p-{uuid4()}")
    normalized["name"] = str(normalized.get("name") or "Untitled")
    normalized["slideWidth"] = CANONICAL_WIDTH
    normalized["slideHeight"] = CANONICAL_HEIGHT

    normalized_slides = []
    for slide_index, slide in enumerate(normalized.get("slides", []), start=1):
        normalized_slide = deepcopy(slide)
        normalized_slide["id"] = str(normalized_slide.get("id") or f"s-{slide_index}")
        normalized_slide["index"] = int(normalized_slide.get("index", slide_index))
        normalized_slide["hidden"] = bool(normalized_slide.get("hidden", False))
        normalized_slide["layout"] = normalized_slide.get("layout")
        normalized_slide["elements"] = [
            normalize_element(element, index, scale_x if is_legacy_canvas else 1, scale_y if is_legacy_canvas else 1)
            for index, element in enumerate(normalized_slide.get("elements", []))
        ]
        normalized_slides.append(normalized_slide)

    normalized["slides"] = normalized_slides
    validate_element_ids(normalized)
    return normalized
