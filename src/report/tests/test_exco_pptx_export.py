import json
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from src.report.exco_visual_review import check_pptx_structure, record_pptx_check
from src.report.generate_exco_report import (
    _EXTRACT_JS,
    export_exco_pptx,
    generate_exco_report,
)

from exco_fixture import make_exco_data


def test_export_pptx_has_clean_cover_and_native_objects(tmp_path: Path):
    data_path = tmp_path / "extracted_data.json"
    data_path.write_text(json.dumps(make_exco_data()), encoding="utf-8")
    html_path = tmp_path / "DOAU_Exco_Report_2027-02.html"
    generate_exco_report(str(data_path), str(html_path))
    pages_dir = tmp_path / "rendered_pages"
    pages_dir.mkdir()
    pptx_path = tmp_path / "DOAU_Exco_Report_2027-02.pptx"

    export_exco_pptx(
        str(pages_dir),
        str(pptx_path),
        str(html_path),
        slide_width_inches=20,
        slide_height_inches=11.25,
        use_css_typography=True,
    )
    assert pptx_path.is_file() and pptx_path.stat().st_size > 100_000

    check = check_pptx_structure(pptx_path, expected_slides=15)
    assert check["ok"], check["issues"]
    assert check["slide_count"] == 15
    assert check["cover_pictures"] == 2
    assert check["cover_text_shapes"] == 4
    # 1 background picture + 1 logo picture + 4 text shapes (no KPI chips)
    assert check["cover_shapes"] == 6
    # Aptos regular + bold are embedded (deck renders identically without local install).
    assert len(check["embedded_fonts"]) == 2
    assert all(name.endswith(".fntdata") for name in check["embedded_fonts"])

    import zipfile

    with zipfile.ZipFile(pptx_path) as zf:
        presentation = zf.read("ppt/presentation.xml").decode("utf-8")
        rels = zf.read("ppt/_rels/presentation.xml.rels").decode("utf-8")
        content_types = zf.read("[Content_Types].xml").decode("utf-8")
    assert 'embedTrueTypeFonts="true"' in presentation
    assert "embeddedFontLst" in presentation
    assert (
        'typeface="Aptos Bold"' in presentation and 'typeface="Aptos"' in presentation
    )
    assert "fonts/font1.fntdata" in rels and "fonts/font2.fntdata" in rels
    assert 'Extension="fntdata"' in content_types

    prs = Presentation(str(pptx_path))
    slide_one = prs.slides[0]
    pictures = [s for s in slide_one.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pictures) == 2
    assert any(
        p.width == prs.slide_width and p.height == prs.slide_height for p in pictures
    )
    logo_pic = next(p for p in pictures if p.width < prs.slide_width)
    from PIL import Image
    import io

    with Image.open(io.BytesIO(logo_pic.image.blob)) as logo_im:
        rgba = logo_im.convert("RGBA")
        assert rgba.getpixel((0, 0))[3] == 0
    cover_texts = [
        s.text_frame.text
        for s in slide_one.shapes
        if s.has_text_frame and s.text_frame.text.strip()
    ]
    assert sum(1 for t in cover_texts if "DAN-D FOODS / DOAU" in t) == 1
    assert sum(1 for t in cover_texts if "Monthly Exco Report" in t) == 1
    assert len(cover_texts) == 4
    assert not any("MoM" in t or "EBITDA" in t for t in cover_texts)

    # Charts are embedded as high-DPI PNG screenshots of the HTML SVG; tables
    # are native PPTX tables. Every chart shape must preserve the PNG aspect.
    import io

    from PIL import Image

    chart_slides = (3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14)
    for idx, slide in enumerate(prs.slides, start=1):
        pics = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        tables = [s for s in slide.shapes if getattr(s, "has_table", False)]
        if 4 <= idx <= 14:
            assert len(pics) == 2, f"slide {idx}: expected logo + chart picture"
        if idx == 15:
            assert len(pics) == 2, "slide 15: expected logo + background picture"
        if idx in chart_slides:
            chart_pic = pics[-1]
            with Image.open(io.BytesIO(chart_pic.image.blob)) as im:
                img_w, img_h = im.size
            assert img_w >= 2000, f"slide {idx}: chart PNG too low-res ({img_w}px)"
            img_aspect = img_w / img_h
            shape_aspect = chart_pic.width / chart_pic.height
            assert abs(shape_aspect - img_aspect) / img_aspect < 0.01, (
                f"slide {idx}: chart stretched ({shape_aspect:.3f} vs {img_aspect:.3f})"
            )
        if idx in (3, 6, 7, 8, 9, 10, 11, 12, 13, 14):
            assert tables, f"slide {idx}: expected a native table"

    # The exporter JS must not collect the cover background as a generic svg screenshot.
    assert "cover-content" in _EXTRACT_JS
    assert "'.exco-card'" in _EXTRACT_JS


def test_record_pptx_check_appends_to_review_artifacts(tmp_path: Path):
    md_path = tmp_path / "review.md"
    json_path = tmp_path / "review.json"
    md_path.write_text("# Review\n", encoding="utf-8")
    json_path.write_text(json.dumps({"gate": "PASS"}), encoding="utf-8")
    result = {
        "ok": True,
        "issues": [],
        "slide_count": 15,
        "cover_pictures": 2,
        "cover_text_shapes": 4,
        "cover_shapes": 6,
    }
    record_pptx_check(md_path, json_path, result)
    md = md_path.read_text(encoding="utf-8")
    assert "## PPTX structural check — PASS" in md
    assert json.loads(json_path.read_text(encoding="utf-8"))["pptx_check"]["ok"] is True
