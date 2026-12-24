"""
Playwright-based Multi-Page Renderer & Visual Inspector for CFA Reports.
Takes generated HTML and renders pixel-accurate PNG screenshots for each page and print-ready PDFs.
"""

import os
import re
import sys
from playwright.sync_api import sync_playwright


FORBIDDEN_ENGLISH_WORDS = re.compile(
    r"\b(?:"
    r"the|and|of|to|from|with|for|while|despite|operates|supplier|distributor|"
    r"registered|cumulative|profitability|depends|physical|stands|holds|excluding|"
    r"reconciliation|reflects|collecting|unlocks|lifting|meanwhile|management|"
    r"revenue|sales|cash|flow|source|month|gross|margin|current|assets|liabilities|"
    r"working|capital|reporting|period|ending|business|encountered|due|results|"
    r"exhibited|monthly|reaching|strength|anchored|distribution|partners|headwinds|"
    r"order|volumes|demonstrated|structural|durability|confirming|value|regional|"
    r"fulfillment|network|discipline|providing|runway|turnaround|enacted|tight|"
    r"administrative|expense|controls|throughout|consolidating|overhead|curbed|"
    r"operational|leakage|pricing|realignments|take|effect|core|collect|receivables|"
    r"within|days|rationalization|across|catalog|lines|contract|freight|surcharges|"
    r"targeting|threshold|deploy|credit|collection|taskforce|convert|into|compressing|"
    r"cycle|toward|liquidate|slow-moving|secondary|volume|carrying|release|trapped|"
    r"reduce|cold-storage|healthy|coverage|unlock|stock|tied|up|target|aligned|terms|"
    r"reducing|releases|run-rates|show|distinct|phases|baseline|opened|holiday|"
    r"restocking|stabilizing|summer|trough|softened|delays|harvest|timing|"
    r"recovery|climbed|pre-holiday|retail|demand|shifted|buyers|built|safety|reached|"
    r"reflecting|fixed|warehouse|labor|absorption|moved|selling|cost|stays|below|"
    r"industry|median|declined|fell|lagging|compressing|profit|rose|elevating|"
    r"requiring|above|scaled|spread|raw|commodity|procurement|costs|wholesale|"
    r"pricing|adjusted|stood|direct|labor|showing|partial|workforce|flexing|factory|"
    r"overhead|driving|compression|sensitivity|models|flips|positive|normalized|"
    r"scale|returning|yields|assumes|restores|sharp|savings|commercial|offset|"
    r"elevated|warehousing|provisions|expenses|rose|drivers|remains|largest|component|"
    r"down|accounted|upward|pressure|peaked|before|moderating|contracted|sharply|"
    r"normalized|remained|tightly|controlled|unlike|volatile|spikes|held|disciplined|"
    r"band|all|year|controllable|lowers|cuts|break-even|consolidate|outside|pallets|"
    r"liquidation|enforce|holds|delinquent|accounts|freeze|non-essential|hiring|until|"
    r"generation|exhibits|pronounced|concentration|top|institutional|purchasers|"
    r"flagship|agricultural|commodity|represent|demand|share|dropped|historical|"
    r"baseline|reducing|single-buyer|dependency|risk|surged|broadening|channels|"
    r"remained|anchor|steady|replenishment|out|active|catalog|lines|sharp|divergence|"
    r"yields|drive|expanding|coverage|mid-tier|regional|grocery|chains|further|"
    r"diversify|account|concentration|cushion|against|cadence|shifts|any|single|"
    r"tier-1|buyer|identifies|margin-dilutive|versus|accretive|physical|inventory|"
    r"stands|calculated|averaging|benchmark|total|rose|despite|lower|sales|tying|"
    r"working|capital|fell|liquidity|shifted|raw|almond/cashew|stock|edged|down|"
    r"tighter|credit|limits|holdings|concentrated|cold-storage|almonds|"
    r"raw|cashews|dried|drums|driving|recurring|refrigeration|utility|costs|"
    r"retiring|slow-moving|zero|movement|over|days|shifting|non-core|packaging|onto|"
    r"vendor|consignment|terms|executing|release|lowers|cuts|storage|holds|assets|"
    r"versus|liabilities|excluding|represent|top|customers|account|drives|overdue|"
    r"risk|advances|suppliers|account|reconciliation|cumulative|reflects|mid-year|"
    r"absorption|followed|stabilization|stayed|near|flat|deferring|non-essential|"
    r"capex|peaking|offset|mid-year|operating|outflows|closing|cash|stands|"
    r"collecting|unlocks|lifting|liquidity|meanwhile|intercompany-funded|limiting|"
    r"external|bank|debt|audited|schedule"
    r")\b",
    re.IGNORECASE,
)


def audit_vietnamese_report(page, expected_pages=9):
    """Audit rendered Vietnamese report text using Playwright."""
    containers = page.locator(".cfa-page-container")
    count = containers.count()
    if count != expected_pages:
        raise RuntimeError(
            f"Vietnamese report audit failed: expected {expected_pages} pages, found {count}"
        )

    violations = []
    for page_num in range(count):
        text = containers.nth(page_num).inner_text()
        matches = sorted(set(FORBIDDEN_ENGLISH_WORDS.findall(text)))
        if matches:
            violations.append(f"page {page_num + 1}: {', '.join(matches[:20])}")

    if violations:
        raise RuntimeError(
            "Vietnamese report audit failed; English text remains:\n"
            + "\n".join(violations)
        )

    print(f"Vietnamese report audit passed: {count} pages, no English text detected.")


def render_multi_page_report(
    html_path,
    output_dir,
    pdf_name="DOAU_Comprehensive_Management_Report.pdf",
    audit_vietnamese=False,
    exco_mode=False,
    export_pdf=True,
):
    if not os.path.isabs(html_path):
        html_path = os.path.abspath(html_path)

    if not os.path.exists(html_path):
        raise FileNotFoundError(f"HTML file not found: {html_path}")

    file_url = f"file:///{html_path.replace(os.sep, '/')}"
    os.makedirs(output_dir, exist_ok=True)
    pages_dir = os.path.join(output_dir, "rendered_pages")
    os.makedirs(pages_dir, exist_ok=True)

    pdf_path = os.path.join(output_dir, pdf_name)

    with sync_playwright() as p:
        browser = p.chromium.launch()
        viewport = (
            {"width": 1280, "height": 720}
            if exco_mode
            else {"width": 1200, "height": 1700}
        )
        page = browser.new_page(viewport=viewport, device_scale_factor=2)

        print(f"Loading URL: {file_url}")
        page.goto(file_url, wait_until="networkidle")

        if audit_vietnamese:
            audit_vietnamese_report(page)

        # 1. Capture each page individually
        selector = ".exco-slide-container" if exco_mode else ".cfa-page-container"
        page_containers = page.locator(selector)
        count = page_containers.count()
        print(f"Detected {count} {'Exco slides' if exco_mode else 'CFA report pages'}.")

        for i in range(count):
            container = page_containers.nth(i)
            overflow = container.evaluate(
                """
                el => {
                    const box = el.getBoundingClientRect();
                    const decorative = child => child.matches(".cover-bg,.cover-overlay");
                    const overflowing = [...el.querySelectorAll("*")].filter(child => {
                        if (["metadata", "title"].includes(child.tagName.toLowerCase()) || decorative(child)) return false;
                        const rect = child.getBoundingClientRect();
                        return rect.bottom > box.bottom + 2 || rect.top < box.top - 2 ||
                            rect.right > box.right + 2 || rect.left < box.left - 2;
                    });
                    const textOverflow = [...el.querySelectorAll(
                        ".exco-header-title,.exco-header-sub,.exco-slide-num,.card-heading,.exco-bullets li,th,td,.cover-brand,.cover-tagline,.cover-title,.cover-period,.cover-chip,.stat-value,.stat-label,.takeaway-label"
                    )].filter(child =>
                        child.scrollWidth > child.clientWidth + 2 ||
                        (!child.matches(".cover-title") && child.scrollHeight > child.clientHeight + 2)
                    );
                    const overlapParents = [
                        el, ...el.querySelectorAll(".exco-header,.exco-body,.col-stack,.exco-card,.agenda-group")
                    ];
                    const overlaps = [];
                    for (const parent of overlapParents) {
                        const children = [...parent.children].filter(child => {
                            const style = getComputedStyle(child);
                            return style.display !== "none" && style.visibility !== "hidden" &&
                                style.position !== "absolute" && !decorative(child);
                        });
                        for (let i = 0; i < children.length; i++) {
                            const a = children[i].getBoundingClientRect();
                            for (let j = i + 1; j < children.length; j++) {
                                const b = children[j].getBoundingClientRect();
                                const width = Math.min(a.right, b.right) - Math.max(a.left, b.left);
                                const height = Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top);
                                if (width > 3 && height > 3) {
                                    overlaps.push({
                                        parent: parent.className || parent.tagName,
                                        first: children[i].className || children[i].tagName,
                                        second: children[j].className || children[j].tagName,
                                        width,
                                        height
                                    });
                                }
                            }
                        }
                    }
                    return {
                        scrollH: el.scrollHeight,
                        clientH: el.clientHeight,
                        overflowingElements: overflowing.length,
                        overflowDetails: overflowing.slice(0, 5).map(child => child.className || child.tagName),
                        textOverflow: textOverflow.map(child => ({
                            text: child.innerText || child.textContent,
                            className: child.className || child.tagName
                        })),
                        overlaps
                    };
                }
                """
            )
            if exco_mode and (
                overflow["overflowingElements"] > 0
                or overflow["textOverflow"]
                or overflow["overlaps"]
            ):
                raise RuntimeError(
                    f"Exco slide {i + 1} failed layout checks: "
                    f"out_of_bounds={overflow['overflowDetails']}, "
                    f"text_overflow={overflow['textOverflow']}, "
                    f"overlaps={overflow['overlaps']}"
                )
            if overflow["overflowingElements"] > 0:
                print(
                    f"⚠ WARNING: Page {i + 1} content overflow detected "
                    f"({overflow['overflowingElements']} elements outside page bounds)"
                )
            page_num_str = f"{i + 1:02d}"
            png_name = (
                f"exco_slide_{page_num_str}.png"
                if exco_mode
                else f"page_{page_num_str}.png"
            )
            png_path = os.path.join(pages_dir, png_name)
            container.screenshot(path=png_path)
            print(
                f"Rendered {'Slide' if exco_mode else 'Page'} {i + 1}: {png_path} ({os.path.getsize(png_path):,} bytes)"
            )

        # 2. Export vector PDF (all pages)
        if export_pdf:
            if exco_mode:
                page.pdf(
                    path=pdf_path,
                    width="20in",
                    height="11.25in",
                    print_background=True,
                    margin={
                        "top": "0mm",
                        "bottom": "0mm",
                        "left": "0mm",
                        "right": "0mm",
                    },
                )
            else:
                page.pdf(
                    path=pdf_path,
                    format="A4",
                    print_background=True,
                    margin={
                        "top": "0mm",
                        "bottom": "0mm",
                        "left": "0mm",
                        "right": "0mm",
                    },
                )
            print(
                f"Exported Vector PDF: {pdf_path} ({os.path.getsize(pdf_path):,} bytes)"
            )

        browser.close()


if __name__ == "__main__":
    current_dir = os.path.dirname(os.path.abspath(__file__))
    repo_root = os.path.abspath(os.path.join(current_dir, "..", ".."))
    gen_dir = os.path.join(repo_root, "04_reports")
    html_target = os.path.join(gen_dir, "DOAU_Comprehensive_Management_Report.html")

    render_multi_page_report(html_target, gen_dir)
