from __future__ import annotations

from copy import deepcopy
from typing import Any
from uuid import uuid4


def clone_project(project: dict[str, Any], name: str, period: str | None = None) -> dict[str, Any]:
    cloned = deepcopy(project)
    cloned["id"] = f"p-{uuid4()}"
    cloned["name"] = name
    if period is not None:
        cloned["period"] = period
    return cloned


def preflight_project(
    project: dict[str, Any],
    text_measurements: dict[str, dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    issues: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    slide_width = project.get("slideWidth", 1280)
    slide_height = project.get("slideHeight", 720)

    def add_issue(
        severity: str,
        code: str,
        slide_number: int,
        element: dict[str, Any],
        message: str,
        details: dict[str, Any] | None = None,
    ) -> None:
        issue = {
            "severity": severity,
            "code": code,
            "elementId": str(element.get("id", "")),
            "slideIndex": slide_number,
            "elementName": str(element.get("name") or element.get("type") or "Object"),
            "message": message,
            "bounds": {
                "x": float(element.get("x", 0)),
                "y": float(element.get("y", 0)),
                "width": float(element.get("width", 0)),
                "height": float(element.get("height", 0)),
            },
        }
        if details:
            issue["details"] = details
        issues.append(issue)

    for fallback_slide_number, slide in enumerate(project.get("slides", []), start=1):
        slide_number = int(slide.get("index", fallback_slide_number))
        for element in slide.get("elements", []):
            element_id = element.get("id", "")
            if element_id in seen_ids:
                add_issue(
                    "error",
                    "duplicate_id",
                    slide_number,
                    element,
                    "ID element bị trùng.",
                )
            seen_ids.add(element_id)

            x = float(element.get("x", 0))
            y = float(element.get("y", 0))
            width = float(element.get("width", 0))
            height = float(element.get("height", 0))
            if x < 0 or y < 0 or x + width > slide_width or y + height > slide_height:
                source_ref = element.get("sourceRef")
                if not isinstance(source_ref, dict):
                    source_ref = {}
                original_bounds = source_ref.get("originalBounds", [])
                current_bounds = [
                    x,
                    y,
                    width,
                    height,
                    float(element.get("rotation", 0)),
                ]
                unchanged_source_clip = (
                    source_ref.get("clippedBySlide")
                    and len(original_bounds) == len(current_bounds)
                    and all(
                        abs(float(current) - float(original)) <= 0.05
                        for current, original in zip(current_bounds, original_bounds)
                    )
                )
                if unchanged_source_clip:
                    add_issue(
                        "warning",
                        "source_slide_clip",
                        slide_number,
                        element,
                        "Object gốc tràn khỏi khung slide và bị viewport cắt.",
                    )
                else:
                    add_issue(
                        "error",
                        "out_of_bounds",
                        slide_number,
                        element,
                        "Object nằm ngoài slide.",
                    )

            binding = element.get("dataBinding")
            if isinstance(binding, dict) and not binding.get("field"):
                add_issue(
                    "error",
                    "broken_binding",
                    slide_number,
                    element,
                    "Binding không có field.",
                )

            if element.get("type") == "image" and element.get("nativeEditable") is False:
                source_ref = element.get("sourceRef")
                if not isinstance(source_ref, dict):
                    source_ref = {}
                has_source = bool(project.get("sourceDeckId")) and bool(
                    source_ref.get("imageInBackground") or source_ref.get("assetUrl")
                )
                if has_source:
                    add_issue(
                        "warning",
                        "image_fallback",
                        slide_number,
                        element,
                        "Ảnh được giữ từ template nguồn nhưng không sửa nội dung ảnh.",
                    )
                else:
                    add_issue(
                        "error",
                        "missing_image_source",
                        slide_number,
                        element,
                        "Ảnh không còn liên kết tới PPTX nguồn. Hãy import lại file gốc trước khi export.",
                    )

            if element.get("type") == "text":
                measurement = (text_measurements or {}).get(element_id, {})
                if measurement.get("overflow") is True:
                    add_issue(
                        "warning",
                        "text_overflow",
                        slide_number,
                        element,
                        "Chữ có thể tràn khung theo phép đo layout của trình duyệt.",
                        {
                            key: measurement[key]
                            for key in ("lines", "contentHeight")
                            if key in measurement
                        },
                    )

            if element.get("type") == "kpi":
                kpi = element.get("kpi")
                if not isinstance(kpi, dict) or not str(kpi.get("value", "")).strip():
                    add_issue(
                        "error",
                        "missing_kpi_value",
                        slide_number,
                        element,
                        "KPI thiếu giá trị.",
                    )

            if element.get("type") == "chart":
                chart = element.get("chart")
                if (
                    not isinstance(chart, dict)
                    or not chart.get("categories")
                    or not chart.get("series")
                ):
                    add_issue(
                        "error",
                        "invalid_chart_data",
                        slide_number,
                        element,
                        "Biểu đồ thiếu danh mục hoặc dải dữ liệu.",
                    )
    return issues
