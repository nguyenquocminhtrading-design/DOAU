import json
import re
from pathlib import Path

import pytest

from src.report.exco_visual_review import review_exco_visuals
from src.report.generate_exco_report import generate_exco_report

from exco_fixture import make_exco_data


def _generate_fixture_report(tmp_path: Path) -> Path:
    data_path = tmp_path / "extracted_data.json"
    data_path.write_text(json.dumps(make_exco_data()), encoding="utf-8")
    html_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(html_path))
    return html_path


def test_visual_review_passes_and_writes_bullet_review(tmp_path: Path):
    html_path = _generate_fixture_report(tmp_path)
    md_path = tmp_path / "exco_visual_review.md"
    json_path = tmp_path / "exco_visual_review.json"

    reviews = review_exco_visuals(html_path, md_path, json_path, expected_slides=15, closing_slides={15})
    assert len(reviews) == 15
    assert all(review["status"] in ("PASS", "WARN") for review in reviews)

    payload = json.loads(json_path.read_text(encoding="utf-8"))
    assert payload["gate"] == "PASS"
    assert len(payload["slides"]) == 15
    data_slides = [s for s in payload["slides"] if s["kind"] == "data"]
    assert data_slides
    for slide in data_slides:
        metrics = slide["metrics"]
        assert metrics["content_fill_pct"] >= 65.0
        assert metrics["text_clip_count"] == 0
        assert metrics["overlap_count"] == 0
        assert metrics["overflow_count"] == 0

    md = md_path.read_text(encoding="utf-8")
    assert "Gate: **PASS**" in md
    assert "### Slide 01 — Cover" in md
    assert "### Slide 15 — " in md
    assert "**FA takeaway:**" in md
    assert md.count("### Slide ") == 15


def test_visual_review_fails_when_slides_are_empty(tmp_path: Path):
    empty_slide = (
        '<div class="exco-slide-container">'
        '<div class="exco-header"><div class="exco-header-title">Empty slide</div></div>'
        '<div class="exco-body"></div></div>'
    )
    bad_path = tmp_path / "bad.html"
    bad_path.write_text(
        '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>'
        + empty_slide * 15
        + "</body></html>",
        encoding="utf-8",
    )
    md_path = tmp_path / "review.md"
    json_path = tmp_path / "review.json"

    with pytest.raises(RuntimeError, match="Exco visual review failed"):
        review_exco_visuals(bad_path, md_path, json_path, expected_slides=15, closing_slides=set())
    payload = json.loads(json_path.read_text(encoding="utf-8"))
    assert payload["gate"] == "FAIL"
    assert all(slide["status"] == "FAIL" for slide in payload["slides"])
    assert "Gate: **FAIL**" in md_path.read_text(encoding="utf-8")
