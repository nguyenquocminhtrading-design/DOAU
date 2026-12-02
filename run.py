"""
Master Orchestration Script for DOAU Management & CFA Report Suite.
Runs full end-to-end pipeline with one command:
  1. Auto-detects latest input Excel workbook in inputs/workbooks/
  2. Extracts and reconciles financial data (data/generated/extracted_data.json)
  3. Generates high-standard institutional HTML report (reports/generated/DOAU_Comprehensive_Management_Report_v2.html)
  4. Renders pixel-accurate vector PDF and page PNG screenshots via Playwright
"""

import os
import sys
import time

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
if CURRENT_DIR not in sys.path:
    sys.path.insert(0, CURRENT_DIR)

from src.report.extract_data import extract_all
from src.report.generate_cfa_agenda_report import generate_report
from src.report.render_playwright import render_multi_page_report


def run_pipeline():
    start_time = time.time()
    print("=" * 70)
    print("🚀 STARTING DOAU AUTOMATED FINANCIAL REPORT PIPELINE")
    print("=" * 70)

    # 1. Extract Data
    print("\n[Step 1/3] Extracting & Reconciling Financial Data...")
    data = extract_all()
    latest_month = data.get("latest_month", "N/A")
    print(f"✔ Data extracted successfully for period: {latest_month}")
    print(f"✔ Total Active Months: {len(data.get('months', []))}")

    # 2. Generate HTML Report
    print("\n[Step 2/3] Generating CFA Institutional Management HTML Report...")
    html_path = generate_report()
    print(f"✔ HTML Report generated at: {html_path}")

    # 3. Render PDF and PNGs
    print("\n[Step 3/3] Rendering Vector PDF & High-Res Page Screenshots...")
    output_dir = os.path.dirname(html_path)
    pdf_name = "DOAU_Comprehensive_Management_Report_v2.pdf"
    render_multi_page_report(html_path, output_dir, pdf_name=pdf_name)
    pdf_full_path = os.path.join(output_dir, pdf_name)
    print(f"✔ Vector PDF exported at: {pdf_full_path}")

    elapsed = time.time() - start_time
    print("\n" + "=" * 70)
    print(f"🎉 PIPELINE COMPLETED SUCCESSFULLY IN {elapsed:.2f}s")
    print(f"📄 Output PDF: {pdf_full_path}")
    print(f"🌐 Output HTML: {html_path}")
    print(f"🖼  Screenshots: {os.path.join(output_dir, 'rendered_pages')}")
    print("=" * 70)


if __name__ == "__main__":
    try:
        run_pipeline()
    except Exception as e:
        print(f"\n❌ Pipeline failed with error: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)
