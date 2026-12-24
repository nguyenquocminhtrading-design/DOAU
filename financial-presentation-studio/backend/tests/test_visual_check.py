import sys
from pathlib import Path

import fitz


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from visual_check import render_pdf_pages


def test_renders_pdf_pages_to_png(tmp_path):
    pdf_path = tmp_path / "report.pdf"
    document = fitz.open()
    for text in ("Page 1", "Page 2"):
        page = document.new_page(width=320, height=180)
        page.insert_text((20, 30), text)
    document.save(pdf_path)
    document.close()

    rendered = render_pdf_pages(pdf_path, tmp_path / "pages", dpi=72)

    assert len(rendered) == 2
    assert all(path.is_file() and path.stat().st_size > 0 for path in rendered)
