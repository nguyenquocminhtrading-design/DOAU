"""
Master Orchestration Script for DOAU Management & CFA Report Suite.
Runs full end-to-end 4-stage pipeline with one command:
  1. Resolves period (YYYY-MM) and locates 02_inputs/<YYYY>/ & 02_inputs/2025/
  2. Builds traceable Excel Viz & Audit workbook (03_audit_check/<YYYY-MM>/DOAU_Viz_YYYY-MM.xlsx)
  3. Extracts financial data strictly from DOAU_Viz (03_audit_check/<YYYY-MM>/extracted_data.json)
  4. Generates institutional HTML report, vector PDF & PNGs in 04_reports/<YYYY-MM>/

All steps write structured diagnostics to logs/<YYYY-MM>_pipeline.log and update
03_audit_check/<YYYY-MM>/preflight_check_<YYYY-MM>.md on any warning or error.
"""

import argparse
import os
import sys
import time
import traceback

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
if CURRENT_DIR not in sys.path:
    sys.path.insert(0, CURRENT_DIR)

from src.report.build_viz_workbook import (
    build_viz_workbook,
    recalculate_workbook_via_excel,
)
from src.report.chart_assets import export_inline_chart_svgs
from src.report.diagnostics import DiagnosticReport, MissingDataError, setup_logger
from src.report.exco_visual_review import (
    check_pptx_structure,
    record_pptx_check,
    review_exco_visuals,
)
from src.report.extract_from_viz import extract_from_viz
from src.report.generate_cfa_agenda_report import generate_report
from src.report.generate_exco_report import export_exco_pptx, generate_exco_report
from src.report.input_resolver import prompt_or_resolve_period, resolve_period_files
from src.report.paths import get_period_dirs
from src.report.render_playwright import render_multi_page_report


def run_pipeline(
    period: str | None = None,
    skip_recalc: bool = False,
    allow_missing_cf: bool = False,
    debug: bool = False,
    report_format: str = "cfa",
):
    start_time = time.time()
    chosen_period = prompt_or_resolve_period(period)
    pdirs = get_period_dirs(chosen_period, create=True)
    log_path = pdirs.logs / f"{chosen_period}_pipeline.log"
    logger = setup_logger(
        f"doau.pipeline.{chosen_period}", log_path=log_path, debug=debug
    )
    diag = DiagnosticReport(period=chosen_period, step="run_pipeline")

    logger.info("=" * 70)
    logger.info("STARTING DOAU TRACEABLE FINANCIAL REPORT PIPELINE (%s)", chosen_period)
    logger.info("=" * 70)

    try:
        # 1. Resolve Period & Input Files
        period_inputs = resolve_period_files(
            chosen_period,
            allow_missing_cf=allow_missing_cf,
            diag=diag,
        )
        logger.info("[Step 1/4] Resolved Period: %s", chosen_period)
        logger.info("  * FS Input   : %s", period_inputs.fs_path)
        logger.info(
            "  * CF Input   : %s",
            period_inputs.cf_path or "MISSING (Allowed via --allow-missing-cf)",
        )
        logger.info("  * 2025 Ref   : %s", period_inputs.y2025_path)

        # 2. Build Traceable Viz Workbook & Recalculate
        logger.info("[Step 2/4] Building Traceable Excel Viz & Audit Workbook...")
        viz_path = build_viz_workbook(period_inputs, output_path=str(pdirs.viz_xlsx))
        diag.ok("Pipeline", viz_path, "Built DOAU_Viz audit workbook")
        logger.info("  [OK] Built Viz workbook: %s", viz_path)
        if not skip_recalc:
            logger.info("  [...] Recalculating external formulas via Excel COM...")
            recalculate_workbook_via_excel(viz_path)
            diag.ok(
                "Pipeline", viz_path, "Excel COM recalculation & cache save complete"
            )
            logger.info("  [OK] Excel COM recalculation complete")
        else:
            diag.warn(
                "Pipeline",
                viz_path,
                "Skipped Excel COM recalculation (--skip-recalc).",
                fix_hint=f"Run `python run.py --period {chosen_period}` without --skip-recalc for final numbers.",
            )
            logger.warning("  [WARN] Skipped Excel COM recalculation (--skip-recalc)")

        # 3. Extract Data Strictly from Viz Workbook
        logger.info("[Step 3/4] Extracting & Reconciling Data from Viz Workbook...")
        data = extract_from_viz(viz_path, output_json_path=str(pdirs.extracted_json))
        latest_month = data.get("latest_month", "N/A")
        diag.ok(
            "Pipeline",
            str(pdirs.extracted_json),
            f"Extracted & reconciled JSON for {latest_month}",
        )
        logger.info(
            "  [OK] Data extracted & reconciled for period: %s (%d active months)",
            latest_month,
            len(data.get("months", [])),
        )

        # 4. Generate HTML Reports & Render PDFs/PNGs
        output_dir = str(pdirs.reports)
        if report_format in ("cfa", "all"):
            logger.info("[Step 4/4] Generating English & Vietnamese CFA reports...")
            html_path = generate_report(
                data_file=str(pdirs.extracted_json),
                output_html=str(pdirs.report_html),
            )
            logger.info("  [OK] HTML Report generated: %s", html_path)
            chart_assets = export_inline_chart_svgs(html_path, pdirs.chart_assets)
            diag.ok(
                "Pipeline",
                str(pdirs.chart_assets),
                f"Saved {len(chart_assets)} editable chart SVGs",
            )
            logger.info(
                "  [OK] Editable chart SVGs saved: %s (%d files)",
                pdirs.chart_assets,
                len(chart_assets),
            )

            vi_html_path = generate_report(
                data_file=str(pdirs.extracted_json),
                output_html=str(pdirs.report_vi_html),
                language="vi",
            )
            logger.info("  [OK] Vietnamese HTML Report generated: %s", vi_html_path)
            chart_assets = export_inline_chart_svgs(vi_html_path, pdirs.chart_assets)
            diag.ok(
                "Pipeline",
                str(pdirs.chart_assets),
                f"Saved {len(chart_assets)} editable Vietnamese chart SVGs",
            )
            logger.info(
                "  [OK] Editable Vietnamese chart SVGs saved: %s (%d files)",
                pdirs.chart_assets,
                len(chart_assets),
            )

            render_multi_page_report(
                html_path, output_dir, pdf_name=pdirs.report_pdf.name
            )
            render_multi_page_report(
                vi_html_path,
                output_dir,
                pdf_name=pdirs.report_vi_pdf.name,
                audit_vietnamese=True,
            )
            diag.ok(
                "Pipeline",
                str(pdirs.report_pdf),
                "Rendered English vector PDF and page PNGs",
            )
            diag.ok(
                "Pipeline", str(pdirs.report_vi_pdf), "Rendered Vietnamese vector PDF"
            )

        if report_format in ("exco", "all"):
            logger.info("[Step 4/4] Generating 16:9 Exco Report...")
            exco_html_path = generate_exco_report(
                data_file=str(pdirs.extracted_json),
                output_html=str(pdirs.exco_html),
            )
            logger.info("  [OK] Exco HTML Report generated: %s", exco_html_path)
            chart_assets = export_inline_chart_svgs(exco_html_path, pdirs.chart_assets)
            diag.ok(
                "Pipeline",
                str(pdirs.chart_assets),
                f"Saved {len(chart_assets)} editable Exco chart SVGs",
            )
            logger.info(
                "  [OK] Editable Exco chart SVGs saved: %s (%d files)",
                pdirs.chart_assets,
                len(chart_assets),
            )
            render_multi_page_report(
                exco_html_path,
                output_dir,
                pdf_name=pdirs.exco_pdf.name,
                exco_mode=True,
                export_pdf=False,
            )
            diag.ok(
                "Pipeline",
                str(pdirs.rendered_pages),
                "Rendered 13 Exco slide PNGs",
            )
            reviews = review_exco_visuals(
                exco_html_path,
                str(pdirs.exco_review_md),
                str(pdirs.exco_review_json),
                expected_slides=13,
            )
            diag.ok(
                "Pipeline",
                str(pdirs.exco_review_md),
                f"Exco visual review PASS ({len(reviews)} slides)",
            )
            logger.info("  [OK] Exco visual review PASS: %s", pdirs.exco_review_md)
            exco_pptx_path = export_exco_pptx(
                str(pdirs.rendered_pages),
                str(pdirs.exco_pptx),
                str(exco_html_path),
                slide_width_inches=20,
                slide_height_inches=11.25,
                use_css_typography=True,
            )
            pptx_check = check_pptx_structure(exco_pptx_path, expected_slides=13)
            record_pptx_check(pdirs.exco_review_md, pdirs.exco_review_json, pptx_check)
            if not pptx_check["ok"]:
                raise RuntimeError(
                    "PPTX structural check failed: " + "; ".join(pptx_check["issues"])
                )
            diag.ok(
                "Pipeline",
                exco_pptx_path,
                "Exported 13-slide 16:9 Exco PowerPoint (.pptx)",
            )

        elapsed = time.time() - start_time
        logger.info("=" * 70)
        logger.info("PIPELINE COMPLETED SUCCESSFULLY IN %.2fs", elapsed)
        logger.info("  [Check] Audit Excel : %s", viz_path)
        logger.info("  [Check] JSON Data   : %s", pdirs.extracted_json)
        logger.info("  [Check] Health MD   : %s", pdirs.preflight_md)
        if report_format in ("cfa", "all"):
            logger.info("  [Final] Output PDF  : %s", pdirs.report_pdf)
            logger.info("  [Final] Output HTML : %s", html_path)
            logger.info("  [Final] Vietnamese PDF  : %s", pdirs.report_vi_pdf)
            logger.info("  [Final] Vietnamese HTML : %s", vi_html_path)
        if report_format in ("exco", "all"):
            logger.info("  [Final] Exco PPTX   : %s", pdirs.exco_pptx)
            logger.info("  [Final] Exco HTML   : %s", exco_html_path)
            logger.info("  [Final] Visual review : %s", pdirs.exco_review_md)
        logger.info("  [Final] Screenshots : %s", pdirs.rendered_pages)
        logger.info("  [Final] Chart SVGs  : %s", pdirs.chart_assets)
        logger.info("  [Debug] Log File    : %s", log_path)
        logger.info("=" * 70)
    except MissingDataError as mde:
        diag.missing("Pipeline", mde.where, mde.what, fix_hint=mde.fix_hint)
        logger.error(mde.format_message())
        if debug:
            logger.debug(traceback.format_exc())
        raise
    except Exception as exc:
        diag.error(
            "Pipeline",
            chosen_period,
            str(exc),
            fix_hint=f"Inspect {log_path} or re-run with --debug.",
        )
        logger.error("Pipeline failed with error: %s", exc)
        if debug:
            logger.debug(traceback.format_exc())
        raise
    finally:
        diag.write_markdown(pdirs.preflight_md)
        diag.print_summary(logger)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Run DOAU Traceable Financial Report Pipeline"
    )
    parser.add_argument(
        "--period",
        "-p",
        type=str,
        default=None,
        help="Reporting period in YYYY-MM format (e.g. 2026-11)",
    )
    parser.add_argument(
        "--skip-recalc", action="store_true", help="Skip Excel COM recalculation step"
    )
    parser.add_argument(
        "--allow-missing-cf",
        action="store_true",
        help="Continue even if YYYY-MM_CF.xlsm is not yet available",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Enable verbose debug logging and full tracebacks",
    )
    parser.add_argument(
        "--format",
        choices=["cfa", "exco", "all"],
        default="cfa",
        help="Report format to generate: cfa (default), exco (16:9 slides), or all",
    )
    args = parser.parse_args()

    try:
        run_pipeline(
            period=args.period,
            skip_recalc=args.skip_recalc,
            allow_missing_cf=args.allow_missing_cf,
            debug=args.debug,
            report_format=args.format,
        )
    except MissingDataError:
        sys.exit(1)
    except Exception as e:
        print(f"\n[ERROR] Pipeline failed: {e}", file=sys.stderr)
        if args.debug:
            traceback.print_exc()
        sys.exit(1)
