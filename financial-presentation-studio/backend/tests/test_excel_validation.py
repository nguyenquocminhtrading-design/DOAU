import sys
from pathlib import Path

from openpyxl import Workbook


BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

from excel_service import build_refresh_changes, validate_excel_source
from schemas import ExcelMapRequest, ExcelReconciliationRule


def test_validates_formula_blank_zero_and_dash_cells(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet["A1"] = "=1+1"
    sheet["B1"] = 0
    sheet["C1"] = "-"
    sheet["D1"] = None
    path = tmp_path / "acceptance.xlsx"
    workbook.save(path)

    mappings = [
        ExcelMapRequest(sheet="Data", field="formula", row=1, column=1),
        ExcelMapRequest(sheet="Data", field="zero", row=1, column=2),
        ExcelMapRequest(sheet="Data", field="dash", row=1, column=3),
        ExcelMapRequest(sheet="Data", field="blank", row=1, column=4),
    ]

    values, issues = validate_excel_source("x-1", "hash", path, mappings)

    assert values == {"zero": "0"}
    assert [issue.code for issue in issues] == [
        "formula_missing_cache",
        "dash_cell",
        "blank_cell",
    ]
    assert [issue.cell for issue in issues] == ["A1", "C1", "D1"]
    assert issues[0].severity == "error"
    assert issues[1].severity == "warning"


def test_refresh_diff_preserves_hand_edited_text():
    project = {
        "slides": [
            {
                "elements": [
                    {
                        "id": "e-1",
                        "type": "text",
                        "text": "My title",
                        "manualText": True,
                        "dataBinding": {"field": "revenue"},
                    },
                    {
                        "id": "e-2",
                        "type": "text",
                        "text": "Old",
                        "dataBinding": {"field": "revenue"},
                    },
                ]
            }
        ]
    }

    updated, changes = build_refresh_changes(project, {"revenue": "1200"}, True)

    assert updated["slides"][0]["elements"][0]["text"] == "My title"
    assert updated["slides"][0]["elements"][1]["text"] == "1200"
    assert changes[0].preserved is True
    assert changes[1].preserved is False


def test_reconciliation_reports_duplicate_unit_balance_and_detail_errors(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    rows = [
        ["Revenue", "2026-11", 100, "USD"],
        ["Revenue", "2026-11", 200, "VND"],
        ["Assets", "2026-11", 100, "USD"],
        ["Liabilities", "2026-11", 60, "USD"],
        ["Equity", "2026-11", 30, "USD"],
        ["Total", "2026-11", 100, "USD"],
        ["Detail A", "2026-11", 60, "USD"],
        ["Detail B", "2026-11", 30, "USD"],
    ]
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            sheet.cell(row=row_index, column=column_index, value=value)
    path = tmp_path / "reconciliation.xlsx"
    workbook.save(path)

    mappings = [
        ExcelMapRequest(sheet="Data", field="indicator", record="r1", row=1, column=1),
        ExcelMapRequest(sheet="Data", field="period", record="r1", row=1, column=2),
        ExcelMapRequest(sheet="Data", field="unit", record="r1", row=1, column=4),
        ExcelMapRequest(sheet="Data", field="indicator", record="r2", row=2, column=1),
        ExcelMapRequest(sheet="Data", field="period", record="r2", row=2, column=2),
        ExcelMapRequest(sheet="Data", field="unit", record="r2", row=2, column=4),
        ExcelMapRequest(sheet="Data", field="assets", record="balance", row=3, column=3),
        ExcelMapRequest(sheet="Data", field="liabilities", record="balance", row=4, column=3),
        ExcelMapRequest(sheet="Data", field="equity", record="balance", row=5, column=3),
        ExcelMapRequest(sheet="Data", field="total", record="detail", row=6, column=3),
        ExcelMapRequest(sheet="Data", field="detail1", record="detail", row=7, column=3),
        ExcelMapRequest(sheet="Data", field="detail2", record="detail", row=8, column=3),
    ]
    reconciliation = [
        ExcelReconciliationRule(
            kind="duplicate_indicator_period",
            fields=["indicator", "period"],
        ),
        ExcelReconciliationRule(
            kind="unit_consistency",
            fields=["r1.unit", "r2.unit"],
            expectedUnit="USD",
        ),
        ExcelReconciliationRule(
            kind="balance_sheet",
            fields=["balance.assets", "balance.liabilities", "balance.equity"],
        ),
        ExcelReconciliationRule(
            kind="detail_total",
            fields=["detail.total", "detail.detail1", "detail.detail2"],
        ),
    ]

    values, issues = validate_excel_source(
        "x-reconcile",
        "hash",
        path,
        mappings,
        reconciliation,
    )

    assert values["r1.unit"] == "USD"
    assert values["r2.unit"] == "VND"
    assert [issue.code for issue in issues] == [
        "duplicate_indicator_period",
        "unit_mismatch",
        "balance_sheet_mismatch",
        "detail_total_mismatch",
    ]
