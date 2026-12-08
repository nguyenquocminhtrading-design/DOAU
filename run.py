"""
Master Orchestration Script for DOAU Management & CFA Report Suite.
Runs full end-to-end pipeline with one command:
  1. Resolves period (YYYY-MM via --period or interactive input()) and locates inputs/<YYYY>/ & inputs/2025/
  2. Builds traceable Excel Viz & Audit workbook (outputs/DOAU_Viz_YYYY-MM.xlsx) and recalculates via Excel COM
  3. Extracts financial data strictly from DOAU_Viz_YYYY-MM.xlsx (data/generated/extracted_data.json)
  4. Generates institutional HTML report and renders vector PDF + PNGs via Playwright
"""

import argparse
import os
import sys
import time

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
if CURRENT_DIR not in sys.path:
    sys.path.insert(0, CURRENT_DIR)

from src.report.build_viz_workbook import build_viz_workbook, recalculate_workbook_via_excel
from src.report.extract_from_viz import extract_from_viz
from src.report.generate_cfa_agenda_report import generate_report
from src.report.input_resolver import prompt_or_resolve_period, resolve_period_files
from src.report.render_playwright import render_multi_page_report


def run_pipeline(period: str | None = None, skip_recalc: bool = False):
    start_time = time.time()
    print("=" * 70)
    print("🚀 STARTING DOAU TRACEABLE FINANCIAL REPORT PIPELINE")
    print("=" * 70)

    # 1. Resolve Period & Input Files
    chosen_period = prompt_or_resolve_period(period)
    period_inputs = resolve_period_files(chosen_period)
    print(f"\n[Step 1/4] Resolved Period: {chosen_period}")
    print(f"  • FS Input   : {period_inputs.fs_path}")
    print(f"  • CF Input   : {period_inputs.cf_path}")
    print(f"  • 2025 Ref   : {period_inputs.y2025_path}")

    # 2. Build Traceable Viz Workbook & Recalculate
    print("\n[Step 2/4] Building Traceable Excel Viz & Audit Workbook...")
    viz_path = build_viz_workbook(period_inputs)
    print(f"✔ Built Viz workbook: {viz_path}")
    if not skip_recalc:
        print("  ⏳ Recalculating external formulas via Excel COM...")
        recalculate_workbook_via_excel(viz_path)
        print("✔ Excel COM recalculation & cache save complete")
    else:
        print("  ⚠ Skipped Excel COM recalculation (--skip-recalc)")

    # 3. Extract Data Strictly from Viz Workbook
    print("\n[Step 3/4] Extracting & Reconciling Data from Viz Workbook...")
    data = extract_from_viz(viz_path)
    latest_month = data.get("latest_month", "N/A")
    print(f"✔ Data extracted & reconciled for period: {latest_month}")
    print(f"✔ Total Active Months: {len(data.get('months', []))}")

    # 4. Generate HTML Report & Render PDF/PNGs
    print("\n[Step 4/4] Generating CFA Institutional HTML, Vector PDF & PNGs...")
    html_path = generate_report()
    print(f"✔ HTML Report generated at: {html_path}")

    output_dir = os.path.dirname(html_path)
    pdf_name = "DOAU_Comprehensive_Management_Report_v2.pdf"
    render_multi_page_report(html_path, output_dir, pdf_name=pdf_name)
    pdf_full_path = os.path.join(output_dir, pdf_name)
    print(f"✔ Vector PDF exported at: {pdf_full_path}")

    elapsed = time.time() - start_time
    print("\n" + "=" * 70)
    print(f"🎉 PIPELINE COMPLETED SUCCESSFULLY IN {elapsed:.2f}s")
    print(f"📊 Audit/Viz Excel : {viz_path}")
    print(f"📄 Output PDF      : {pdf_full_path}")
    print(f"🌐 Output HTML     : {html_path}")
    print(f"🖼  Screenshots     : {os.path.join(output_dir, 'rendered_pages')}")
    print("=" * 70)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Run DOAU Traceable Financial Report Pipeline")
    parser.add_argument("--period", "-p", type=str, default=None, help="Reporting period in YYYY-MM format (e.g. 2026-10)")
    parser.add_argument("--skip-recalc", action="store_true", help="Skip Excel COM recalculation step")
    args = parser.parse_args()

    try:
        run_pipeline(period=args.period, skip_recalc=args.skip_recalc)
    except Exception as e:
        print(f"\n❌ Pipeline failed with error: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)
