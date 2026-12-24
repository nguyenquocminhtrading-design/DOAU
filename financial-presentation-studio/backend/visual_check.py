from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import fitz


BACKEND_DIR = Path(__file__).resolve().parent
REPO_ROOT = BACKEND_DIR.parent.parent
DEFAULT_TEMPLATE = (
    REPO_ROOT
    / "04_reports"
    / "2026-11"
    / "DOAU_Exco_Report_2026-11_hybrid_editable_text.pptx.pptx"
)


def find_soffice() -> str:
    executable = shutil.which("soffice")
    if executable:
        return executable

    for candidate in (
        Path("C:/Program Files/LibreOffice/program/soffice.exe"),
        Path("C:/Program Files (x86)/LibreOffice/program/soffice.exe"),
    ):
        if candidate.is_file():
            return str(candidate)

    raise FileNotFoundError(
        "LibreOffice is not installed or soffice is not on PATH. "
        "Install LibreOffice, then rerun this command."
    )


def convert_pptx_to_pdf(pptx_path: Path, output_dir: Path) -> Path:
    pptx_path = pptx_path.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if not pptx_path.is_file():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")

    with tempfile.TemporaryDirectory(prefix="doau-lo-") as profile_dir:
        command = [
            find_soffice(),
            "--headless",
            "--norestore",
            "--nofirststartwizard",
            f"-env:UserInstallation={Path(profile_dir).as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(pptx_path),
        ]
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            check=False,
        )

    if result.returncode != 0:
        details = (result.stderr or result.stdout).strip()
        raise RuntimeError(f"LibreOffice conversion failed: {details}")

    pdf_path = output_dir / f"{pptx_path.stem}.pdf"
    if not pdf_path.is_file():
        raise RuntimeError(
            f"LibreOffice did not create the expected PDF: {pdf_path}"
        )
    return pdf_path


def render_pdf_pages(pdf_path: Path, output_dir: Path, dpi: int = 144) -> list[Path]:
    pdf_path = pdf_path.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if not pdf_path.is_file():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")
    if dpi <= 0:
        raise ValueError("dpi must be greater than zero")

    for old_png in output_dir.glob("slide_*.png"):
        old_png.unlink()

    document = fitz.open(pdf_path)
    scale = dpi / 72
    matrix = fitz.Matrix(scale, scale)
    rendered: list[Path] = []
    try:
        for page_index in range(document.page_count):
            output_path = output_dir / f"slide_{page_index + 1:02d}.png"
            pixmap = document.load_page(page_index).get_pixmap(
                matrix=matrix,
                alpha=False,
            )
            pixmap.save(output_path)
            rendered.append(output_path)
    finally:
        document.close()

    return rendered


def run_visual_check(pptx_path: Path, output_dir: Path, dpi: int = 144) -> dict:
    output_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = convert_pptx_to_pdf(pptx_path, output_dir)
    png_paths = render_pdf_pages(pdf_path, output_dir, dpi=dpi)
    report = {
        "status": "ok",
        "generatedAt": datetime.now(timezone.utc).isoformat(),
        "pptx": str(pptx_path.resolve()),
        "pdf": str(pdf_path),
        "dpi": dpi,
        "pageCount": len(png_paths),
        "pngCount": len(png_paths),
        "pngs": [str(path) for path in png_paths],
    }
    (output_dir / "visual_check.json").write_text(
        json.dumps(report, indent=2),
        encoding="utf-8",
    )
    return report


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert a PPTX to PDF with LibreOffice and render PNG pages."
    )
    parser.add_argument("--pptx", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=REPO_ROOT / "04_reports" / "2026-11" / "visual_check",
    )
    parser.add_argument("--dpi", type=int, default=144)
    args = parser.parse_args()

    report = run_visual_check(args.pptx, args.output_dir, dpi=args.dpi)
    print(json.dumps(report, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
