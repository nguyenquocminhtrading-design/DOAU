"""Unit tests for the raw FS -> standardized FS converter (no Excel COM required)."""

from __future__ import annotations

from datetime import datetime
from decimal import Decimal
import hashlib

import openpyxl
import pytest

from src.report import convert_raw_fs as converter
from src.report.convert_raw_fs import (
    _allocate_cogs,
    _build_aging_sheet,
    _compare_raw_sheet_to_output,
    _compute_summary,
    _extract_gp,
    _extract_sales,
    _parse_summary_map,
    _refresh_cf,
    _shift_formula_columns,
    _update_doau_month,
    _validate_aging_against_raw,
    _validate_output_path,
    _write_gp_sheet,
    _write_sales_sheet,
    parse_period,
    validate_output,
)
from src.report.diagnostics import MissingDataError


def test_parse_period_valid_and_invalid() -> None:
    assert parse_period("2026-11") == (2026, 11)
    with pytest.raises(MissingDataError):
        parse_period("2026-13")
    with pytest.raises(MissingDataError):
        parse_period("Nov-26")


def test_shift_formula_columns_handles_absolute_and_relative_refs() -> None:
    shifted = _shift_formula_columns("=SUMIFS($I$1:$I$60,$O$1:$O$60,H65)", -1)
    assert shifted == "=SUMIFS($H$1:$H$60,$N$1:$N$60,G65)"
    assert (
        _shift_formula_columns("=ROUND(SUM(D2:D12)+SUM(D24:D50),5)", -1)
        == "=ROUND(SUM(C2:C12)+SUM(C24:C50),5)"
    )
    assert _shift_formula_columns("=A1+1", 0) == "=A1+1"


def test_extract_gp_keeps_payment_rows_and_computes_cogs() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GP"
    headers = {
        "E": "Type",
        "G": "Date",
        "I": "Num",
        "K": "Memo",
        "M": "Account",
        "O": "Clr",
        "Q": "Split",
        "S": "Debit",
        "U": "Credit",
        "W": "Balance",
    }
    for col, value in headers.items():
        ws[f"{col}1"] = value
    ws["B2"] = "Cust A"
    ws["E3"], ws["G3"], ws["I3"], ws["K3"], ws["M3"], ws["Q3"], ws["U3"], ws["W3"] = (
        "Invoice",
        datetime(2026, 11, 30),
        "80371",
        "Packing X",
        "Packing Fees",
        "AR",
        790.56,
        790.56,
    )
    ws["E4"], ws["G4"], ws["I4"], ws["K4"], ws["M4"], ws["Q4"], ws["S4"], ws["W4"] = (
        "Invoice",
        datetime(2026, 11, 30),
        "80371",
        "Packing X",
        "Cost of Goods Sold",
        "AR",
        104.18,
        686.38,
    )
    ws["B5"] = "Total Cust A"
    ws["B6"] = "Cust B"
    ws["E7"], ws["G7"], ws["M7"], ws["Q7"], ws["S7"], ws["W7"] = (
        "Payment",
        datetime(2026, 11, 5),
        "Discounts Allowed",
        "Bank",
        12.5,
        100.0,
    )
    ws["A8"] = "TOTAL"

    result = _extract_gp(ws)
    assert len(result["rows"]) == 3
    assert [r["name"] for r in result["rows"]] == ["Cust A", "Cust A", "Cust B"]
    assert result["rows"][0]["key"] == "Invoice|30/11/2026|80371|Packing X"
    assert result["rows"][2]["key"] == "Payment|05/11/2026||"
    assert result["cogs_lines"] == 1
    assert result["cogs_total"] == Decimal("104.18")
    assert result["cogs_by_key"]["Invoice|30/11/2026|80371|Packing X"] == Decimal(
        "104.18"
    )


def test_extract_sales_and_allocate_duplicate_key() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales by cust"
    headers = {
        "E": "Type",
        "G": "Date",
        "I": "Num",
        "K": "Memo",
        "M": "Name",
        "O": "Item",
        "Q": "Qty",
        "S": "U/M",
        "U": "Sales Price",
        "W": "Amount",
        "Y": "Balance",
    }
    for col, value in headers.items():
        ws[f"{col}1"] = value
    ws["B2"] = "Cust A"
    (
        ws["E3"],
        ws["G3"],
        ws["I3"],
        ws["K3"],
        ws["M3"],
        ws["O3"],
        ws["Q3"],
        ws["S3"],
        ws["U3"],
        ws["W3"],
        ws["Y3"],
    ) = (
        "Invoice",
        datetime(2026, 11, 30),
        "80371",
        "Packing X",
        "Cust A",
        "Item X",
        2,
        "CS",
        100.0,
        200.0,
        200.0,
    )
    (
        ws["E4"],
        ws["G4"],
        ws["I4"],
        ws["K4"],
        ws["M4"],
        ws["O4"],
        ws["Q4"],
        ws["S4"],
        ws["U4"],
        ws["W4"],
        ws["Y4"],
    ) = (
        "Invoice",
        datetime(2026, 11, 30),
        "80371",
        "Packing X",
        "Cust A",
        "Item X",
        1,
        "CS",
        50.0,
        50.0,
        250.0,
    )
    (
        ws["E5"],
        ws["G5"],
        ws["I5"],
        ws["K5"],
        ws["M5"],
        ws["O5"],
        ws["Q5"],
        ws["S5"],
        ws["U5"],
        ws["W5"],
        ws["Y5"],
    ) = (
        "Invoice",
        datetime(2026, 11, 30),
        "80372",
        "Storage fee",
        "Cust B",
        "Misc",
        1,
        "ea",
        840.0,
        840.0,
        840.0,
    )
    ws["B6"] = "Total Cust B"
    ws["A7"] = "TOTAL"

    sales = _extract_sales(ws)
    assert len(sales["rows"]) == 3
    cogs = {"Invoice|30/11/2026|80371|Packing X": Decimal("104.18")}
    alloc = _allocate_cogs(sales["rows"], cogs)
    rows = sales["rows"]
    assert [r["total_cost"] for r in rows] == [
        Decimal("83.34"),
        Decimal("20.84"),
        Decimal("0.00"),
    ]
    assert sum(r["total_cost"] for r in rows) == Decimal("104.18")
    assert alloc["sales_amount_total"] == Decimal("1090")
    assert alloc["sales_cogs_total"] == Decimal("104.18")
    assert rows[2]["gross_profit"] == Decimal("840.00")
    assert len(alloc["duplicate_keys"]) == 1
    assert alloc["duplicate_keys"][0]["rows"] == 2
    assert alloc["unmatched_cogs_keys"] == []


def test_compute_summary_alias_consume_once_and_override() -> None:
    entries = [
        {"row": 1, "level": 1, "name": "FX", "type": "TITLE", "spec": ""},
        {"row": 2, "level": 1, "name": "BALANCE SHEET", "type": "TITLE", "spec": ""},
        {"row": 3, "level": 0, "name": "Month", "type": "HEADER_MONTH", "spec": ""},
        {"row": 4, "level": 4, "name": "Cash", "type": "BS_SUMIFS", "spec": ""},
        {
            "row": 5,
            "level": 4,
            "name": "Bank",
            "type": "BS_SUMIFS_ALIAS",
            "spec": "Bank A|Bank A - Other",
        },
        {"row": 6, "level": 3, "name": "Bonus", "type": "PL_SUMIFS", "spec": ""},
        {
            "row": 7,
            "level": 3,
            "name": "Licenses & Permits_",
            "type": "PL_SUMIFS",
            "spec": "",
        },
        {"row": 8, "level": 3, "name": "Bonus", "type": "PL_SUMIFS", "spec": ""},
        {
            "row": 9,
            "level": 3,
            "name": "Subtotal",
            "type": "FORMULA",
            "spec": "=ROUND(SUM(D4:D5),5)",
        },
        {"row": 10, "level": 3, "name": "Calc", "type": "FORMULA", "spec": "=D6+D7-D9"},
        {"row": 11, "level": 3, "name": "Bonus", "type": "PL_SUMIFS", "spec": ""},
        {
            "row": 12,
            "level": 3,
            "name": "Total",
            "type": "FORMULA",
            "spec": "=ROUND(SUM(D4:D11),5)",
        },
    ]
    bs_map = {"cash": 100.0, "bank a - other": 50.0}
    pl_map = {"bonus": 300.0, "licenses and permits": 65.0}
    values = _compute_summary(entries, bs_map, pl_map)
    assert values[4] == 100.0
    assert values[5] == 50.0
    assert values[6] == 300.0
    assert values[7] == 65.0
    assert values[8] == 0.0
    assert values[9] == 150.0
    assert values[10] == 215.0
    assert values[11] == 0.0
    assert values[12] == 880.0


def test_build_aging_sheet_ar_shift_fallback_and_formulas() -> None:
    wb_raw = openpyxl.Workbook()
    ws = wb_raw.active
    ws.title = "AR Aging"
    ws["D1"], ws["E1"], ws["I1"], ws["O1"] = "Current", "1 - 30", "TOTAL", "Nature"
    ws["B2"] = "Parent"
    ws["D2"], ws["E2"], ws["I2"], ws["J2"], ws["O2"] = (
        10,
        20,
        "=ROUND(SUM(D2:H2),5)",
        "=I2/1000",
        "Interco",
    )
    ws["C3"] = "Child"
    ws["D3"], ws["E3"], ws["I3"] = 0, 5, "=ROUND(SUM(D3:H3),5)"
    ws["A4"], ws["D4"], ws["I4"] = (
        "TOTAL",
        "=ROUND(SUM(D2:D3),5)",
        "=ROUND(SUM(D4:H4),5)",
    )
    ws["H5"], ws["I5"] = "Interco", "=SUMIFS($I$1:$I$3,$O$1:$O$3,H5)"
    ws["H6"], ws["I6"] = "3rd", "=I4-I5"

    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    _build_aging_sheet(ws, wb_out, "AR")
    ar = wb_out["AR"]
    assert (
        ar["A1"].value == "Kind"
        and ar["B1"].value == "Name"
        and ar["N1"].value == "Nature"
    )
    assert ar["A2"].value == "AR" and ar["B2"].value == "Parent"
    assert ar["A3"].value == "AR" and ar["B3"].value == "Child"
    assert ar["H2"].value == "=ROUND(SUM(C2:G2),5)"
    assert ar["I2"].value == "=H2/1000"
    assert ar["B4"].value == "TOTAL"
    assert ar["C4"].value == "=ROUND(SUM(C2:C3),5)"
    assert ar["H4"].value == "=ROUND(SUM(C4:G4),5)"
    assert ar["G5"].value == "Interco"
    assert ar["H5"].value == "=SUMIFS($H$1:$H$3,$N$1:$N$3,G5)"
    assert ar["H6"].value == "=H4-H5"


def test_build_aging_sheet_ap_keeps_kind_and_columns() -> None:
    wb_raw = openpyxl.Workbook()
    ws = wb_raw.active
    ws.title = "AP Aging"
    ws["C1"], ws["H1"], ws["I1"] = "Current", "TOTAL", "Kind"
    ws["B2"], ws["C2"], ws["H2"], ws["I2"] = (
        "Vendor",
        0,
        "=ROUND(SUM(C2:G2),5)",
        "Advance to supplier",
    )
    ws["A3"], ws["C3"], ws["H3"] = (
        "TOTAL",
        "=ROUND(SUM(C2:C2),5)",
        "=ROUND(SUM(C3:G3),5)",
    )
    ws["F4"], ws["H4"] = "Advance to supplier", "=SUMIFS($H$1:$H$3,$I$1:$I$3,F4)"

    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    _build_aging_sheet(ws, wb_out, "AP")
    ap = wb_out["AP"]
    assert (
        ap["A1"].value == "Kind"
        and ap["B1"].value == "Name"
        and ap["I1"].value == "Kind"
    )
    assert (
        ap["A2"].value == "AP"
        and ap["B2"].value == "Vendor"
        and ap["I2"].value == "Advance to supplier"
    )
    assert ap["B3"].value == "TOTAL"
    assert ap["H4"].value == "=SUMIFS($H$1:$H$3,$I$1:$I$3,F4)"


def test_write_gp_and_sales_sheets_structure() -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gp_rows = [
        {
            "name": "Cust A",
            "type": "Invoice",
            "date": "30/11/2026",
            "num": "80371",
            "memo": "Packing X",
            "account": "Cost of Goods Sold",
            "clr": None,
            "split": "AR",
            "debit": 104.18,
            "credit": None,
            "balance": 686.38,
            "key": "Invoice|30/11/2026|80371|Packing X",
        }
    ]
    gp = _write_gp_sheet(wb, gp_rows)
    assert [gp.cell(1, c).value for c in range(1, 13)] == [
        "Name",
        "Type",
        "Date",
        "Num",
        "Memo",
        "Account",
        "Clr",
        "Split",
        "Debit",
        "Credit",
        "Balance",
        "Key",
    ]
    assert gp["A2"].value == "Cust A"
    assert gp["L2"].value == '=B2&"|"&C2&"|"&D2&"|"&E2'

    sales_rows = [
        {
            "customer": "Cust A",
            "type": "Invoice",
            "date": "30/11/2026",
            "num": "80371",
            "memo": "Packing X",
            "item": "Item X",
            "qty": 2,
            "uom": "CS",
            "price": 100.0,
            "amount": 200.0,
            "balance": 200.0,
            "total_cost": Decimal("83.34"),
            "key": "Invoice|30/11/2026|80371|Packing X",
        }
    ]
    sales = _write_sales_sheet(wb, sales_rows)
    assert sales["A2"].value == "Cust A" and sales["F2"].value == "Cust A"
    assert sales["M2"].value == 83.34
    assert sales["N2"].value == "=K2-M2"
    assert sales["Q2"].value == '=B2&"|"&C2&"|"&D2&"|"&E2'


def test_refresh_cf_updates_title_ytd_and_closing_to_doau_column() -> None:
    wb = openpyxl.Workbook()
    cf = wb.active
    cf.title = "CF"
    cf["A1"] = "STATEMENT OF CASH FLOWS (Indirect Method) – Jan to Oct 2026"
    cf["C7"] = "=SUM(D7:M7)"
    cf["C37"] = "='DOAU 2026'!G11"
    cf["C38"] = "='DOAU 2026'!P11"
    cf["C39"] = "=C38-C37-C35"
    cf["A37"] = "Cash & Cash Equivalents – Opening Balance"
    cf["A38"] = "Cash & Cash Equivalents – Closing Balance"
    cf["A39"] = "Reconciliation Check (Closing – Opening – Net Change)"
    cf["M7"] = "=D7"
    cf["M38"] = "='DOAU 2026'!P11"
    doau = wb.create_sheet("DOAU 2026")
    doau["G11"] = 10
    doau["Q11"] = 99

    result = _refresh_cf(wb, "2026-11")
    assert result["month_column"] == "N"
    assert (
        cf["A1"].value == "STATEMENT OF CASH FLOWS (Indirect Method) – Jan to Nov 2026"
    )
    assert cf["C7"].value == "=SUM(D7:N7)"
    assert cf["C38"].value == "='DOAU 2026'!Q11"
    # Missing N column formula copied from M and translated one column right
    assert cf["N7"].value == "=E7"


def test_parse_summary_map_contains_updated_layout() -> None:
    entries = _parse_summary_map()
    assert len(entries) == 237
    by_row = {e["row"]: e for e in entries}
    assert by_row[60]["name"] == "Loan Payable- Dan D Pistachio"
    assert by_row[75]["type"] == "BS_SUMIFS_ALIAS"
    assert "Dan-D-Foods" in by_row[75]["spec"]
    assert by_row[76]["type"] == "BS_SUMIFS_ALIAS"
    assert by_row[79]["type"] == "PL_SUMIFS" or by_row[79]["type"] == "BS_SUMIFS"


def test_allocate_cogs_zero_amount_sum_and_negative_cogs() -> None:
    rows = [
        {"key": "K1", "amount": 0.0},
        {"key": "K1", "amount": 0.0},
        {"key": "K2", "amount": 100.0},
    ]
    alloc = _allocate_cogs(rows, {"K1": Decimal("-10.50"), "K2": Decimal("0")})
    assert rows[0]["total_cost"] == Decimal("-10.50")
    assert rows[1]["total_cost"] == Decimal("0.00")
    assert alloc["sales_cogs_total"] == Decimal("-10.50")


def test_validate_output_path_protection_and_to_inputs_target() -> None:
    raw = converter.REPO_ROOT_PATH / "01_raw_drop" / "2026-11" / "raw.xlsx"
    template = converter.REPO_ROOT_PATH / "02_inputs" / "2026" / "2026-11_FS.xlsx"
    canonical_input = (
        converter.REPO_ROOT_PATH / "02_inputs" / "2026" / "2026-11_FS.xlsx"
    )
    # to_inputs allows template == target canonical input path
    _validate_output_path(canonical_input, raw, template, True, "2026-11")
    with pytest.raises(MissingDataError):
        _validate_output_path(
            converter.REPO_ROOT_PATH / "tmp" / "x.xlsx",
            raw,
            template,
            True,
            "2026-11",
        )
    for protected in (
        "01_raw_drop/x.xlsx",
        "02_inputs/2026/x.xlsx",
        "03_audit_check/x.xlsx",
        "04_reports/x.xlsx",
        "99_archive/x.xlsx",
    ):
        with pytest.raises(MissingDataError):
            _validate_output_path(
                converter.REPO_ROOT_PATH / protected, raw, template, False, "2026-11"
            )
    with pytest.raises(MissingDataError):
        _validate_output_path(raw, raw, template, False, "2026-11")
    with pytest.raises(MissingDataError):
        _validate_output_path(template, raw, template, False, "2026-11")
    with pytest.raises(MissingDataError):
        _validate_output_path(
            converter.REPO_ROOT_PATH / "tmp" / "x.xlsx",
            raw,
            template,
            False,
            "2026-11",
            golden_path=converter.REPO_ROOT_PATH / "tmp" / "x.xlsx",
        )


def test_convert_to_inputs_atomic_promote_with_backup(tmp_path, monkeypatch) -> None:
    monkeypatch.setattr(converter, "REPO_ROOT_PATH", tmp_path)
    raw = tmp_path / "raw.xlsx"
    raw.write_bytes(b"raw")
    input_path = tmp_path / "02_inputs" / "2026" / "2026-11_FS.xlsx"
    input_path.parent.mkdir(parents=True)
    input_path.write_bytes(b"old-input")
    archive_dir = tmp_path / "archive"

    def _fake_analyze(raw_path, period):
        return {
            "raw_path": str(raw_path),
            "ytd_sheet": "PL YTD Nov 26",
            "gp": {"rows": [], "cogs_lines": 0, "cogs_total": Decimal("0")},
            "sales": {"rows": 0, "rows_data": [], "amount_total": Decimal("0")},
            "alloc": {
                "sales_amount_total": Decimal("0"),
                "sales_cogs_total": Decimal("0"),
                "duplicate_keys": [],
            },
            "summary": {"values": {}},
            "aging": {},
        }

    def _fake_build(raw_path, template_path, period, stats):
        wb = openpyxl.Workbook()
        wb.active["A1"] = "new-converted"
        return wb

    monkeypatch.setattr(converter, "analyze_raw", _fake_analyze)
    monkeypatch.setattr(converter, "build_workbook", _fake_build)
    monkeypatch.setattr(converter, "recalculate_with_excel", lambda path: 0.01)
    monkeypatch.setattr(
        converter,
        "validate_output",
        lambda *a, **k: [{"name": "stub", "status": "PASS", "detail": "ok"}],
    )

    report = converter.convert_raw_fs(
        raw_path=raw,
        template_path=input_path,  # same as promotion target
        period="2026-11",
        out_path=input_path,
        to_inputs=True,
        archive_dir=archive_dir,
    )
    assert report["status"] == "PASS"
    assert report["backup_path"] is not None
    assert report["source_sha256"]["raw"] == hashlib.sha256(b"raw").hexdigest()
    assert (
        report["source_sha256"]["template"] == hashlib.sha256(b"old-input").hexdigest()
    )
    backups = list(archive_dir.glob("2026-11_FS_pre_raw_conversion_*.xlsx"))
    assert len(backups) == 1
    assert backups[0].read_bytes() == b"old-input"
    assert input_path.read_bytes() != b"old-input"
    assert (tmp_path / "logs" / "2026-11_FS.conversion_report.md").is_file()
    # No staging/report artifacts left inside 02_inputs
    assert sorted(p.name for p in input_path.parent.iterdir()) == ["2026-11_FS.xlsx"]


def test_convert_rejects_skip_recalc(tmp_path, monkeypatch) -> None:
    monkeypatch.setattr(converter, "REPO_ROOT_PATH", tmp_path)
    raw = tmp_path / "raw.xlsx"
    template = tmp_path / "template.xlsx"
    raw.write_bytes(b"raw")
    template.write_bytes(b"template")
    with pytest.raises(MissingDataError):
        converter.convert_raw_fs(
            raw_path=raw,
            template_path=template,
            period="2026-11",
            out_path=tmp_path / "out.xlsx",
            recalc=False,
        )
    assert not (tmp_path / "out.xlsx").exists()


def test_update_doau_month_preserves_formulas_and_dates() -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("DOAU 2026")
    ws["Q1"] = 26000  # FX
    ws["Q3"] = datetime(2026, 10, 1)
    ws["Q4"] = 1.0  # detail overwritten
    ws["Q5"] = "=ROUND(SUM(Q4:Q4),5)"  # subtotal formula preserved
    ws["Q92"] = datetime(2026, 10, 1)
    entries = [
        {"row": 1, "level": 1, "name": "FX", "type": "TITLE", "spec": ""},
        {"row": 3, "level": 0, "name": "Month", "type": "HEADER_MONTH", "spec": ""},
        {"row": 4, "level": 4, "name": "Cash", "type": "BS_SUMIFS", "spec": ""},
        {
            "row": 5,
            "level": 3,
            "name": "Subtotal",
            "type": "FORMULA",
            "spec": "=ROUND(SUM(D4:D4),5)",
        },
        {"row": 6, "level": 3, "name": "Header", "type": "HEADER", "spec": ""},
        {"row": 92, "level": 1, "name": "PROFIT AND LOSS", "type": "TITLE", "spec": ""},
    ]
    vals = {4: 123.45, 5: 123.45, 6: None}
    result = _update_doau_month(wb, entries, vals, "2026-11")
    assert ws["Q1"].value == 26000
    assert ws["Q3"].value == datetime(2026, 11, 1)
    assert ws["Q4"].value == 123.45
    assert ws["Q5"].value == "=ROUND(SUM(Q4:Q4),5)"
    assert ws["Q6"].value is None
    assert ws["Q92"].value == datetime(2026, 11, 1)
    assert result["formula_rows"] == 1
    assert result["value_rows"] == 1


def test_compare_raw_sheet_detects_value_and_formula_diff() -> None:
    raw_wb = openpyxl.Workbook()
    raw_ws = raw_wb.active
    raw_ws.title = "PL"
    raw_ws["A1"] = "x"
    raw_ws["B2"] = 10
    raw_ws["C2"] = "=B2*2"
    raw_v = openpyxl.Workbook()
    rv = raw_v.active
    rv.title = "PL"
    rv["A1"] = "x"
    rv["B2"] = 10
    rv["C2"] = 20
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "PL"
    out_ws["A1"] = "x"
    out_ws["B2"] = 10
    out_ws["C2"] = "=B2*2"
    out_v = openpyxl.Workbook()
    ov = out_v.active
    ov.title = "PL"
    ov["A1"] = "x"
    ov["B2"] = 10
    ov["C2"] = 20
    assert _compare_raw_sheet_to_output(raw_wb, raw_v, out_wb, out_v, "PL", "PL") == []
    ov["C2"] = 21
    diffs = _compare_raw_sheet_to_output(raw_wb, raw_v, out_wb, out_v, "PL", "PL")
    assert diffs == ["PL!C2:cached"]


def test_validate_aging_against_raw_detects_mismatch() -> None:
    raw_wb = openpyxl.Workbook()
    raw_ws = raw_wb.active
    raw_ws.title = "AR Aging"
    raw_ws["B2"] = "Parent"
    raw_ws["C2"] = "Child"
    raw_ws["D2"] = 5
    raw_ws["I2"] = "=ROUND(SUM(D2:H2),5)"
    raw_ws["A3"] = "TOTAL"
    raw_ws["D3"] = "=ROUND(SUM(D2:D2),5)"
    raw_ws["I3"] = "=ROUND(SUM(D3:H3),5)"
    raw_v = openpyxl.Workbook()
    rv = raw_v.active
    rv.title = "AR Aging"
    rv["B2"], rv["C2"], rv["D2"], rv["I2"] = "Parent", "Child", 5, 5
    rv["A3"], rv["D3"], rv["I3"] = "TOTAL", 5, 5
    raw_out = openpyxl.Workbook()
    raw_out.remove(raw_out.active)
    _build_aging_sheet(raw_ws, raw_out, "AR")
    out_v = openpyxl.Workbook()
    out_v.remove(out_v.active)
    ov = out_v.create_sheet("AR")
    ov["A1"], ov["B1"] = "Kind", "Name"
    ov["A2"], ov["B2"], ov["C2"], ov["H2"] = "AR", "Parent", 5, 5
    ov["B3"], ov["C3"], ov["H3"] = "TOTAL", 5, 5
    assert _validate_aging_against_raw("AR", raw_wb, raw_v, raw_out, out_v, 3) == []
    ov["D2"] = 99
    diffs = _validate_aging_against_raw("AR", raw_wb, raw_v, raw_out, out_v, 3)
    assert diffs and diffs[0].startswith("AR!")


def test_validate_output_fails_when_sheet_set_is_wrong(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    tpl = tmp_path / "tpl.xlsx"
    out = tmp_path / "out.xlsx"
    for path in (raw, tpl, out):
        wb = openpyxl.Workbook()
        wb.active.title = "Sheet"
        wb.save(path)
        wb.close()
    stats = {
        "raw_path": str(raw),
        "ytd_sheet": "PL YTD Nov 26",
        "gp": {"rows": [], "cogs_lines": 0, "cogs_total": Decimal("0")},
        "sales": {"rows": 0, "amount_total": Decimal("0")},
        "summary": {"values": {}},
        "aging": {
            "AR": {"rows": 1, "total_row": 0, "total_value": None},
            "AP": {"rows": 1, "total_row": 0, "total_value": None},
        },
    }
    with pytest.raises(MissingDataError) as excinfo:
        validate_output(out, "2026-11", stats, tpl, require_cached=True)
    assert "sheets.exact" in str(excinfo.value)


def test_gp_and_sales_keep_detail_rows_with_total_prefixed_name() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GP"
    headers = {
        "E": "Type",
        "G": "Date",
        "I": "Num",
        "K": "Memo",
        "M": "Account",
        "Q": "Split",
        "S": "Debit",
        "U": "Credit",
        "W": "Balance",
    }
    for col, value in headers.items():
        ws[f"{col}1"] = value
    ws["B2"] = "Total Foods"
    ws["E2"], ws["G2"], ws["I2"], ws["K2"], ws["M2"], ws["Q2"], ws["S2"], ws["W2"] = (
        "Invoice",
        datetime(2026, 11, 30),
        "90001",
        "Some item",
        "Cost of Goods Sold",
        "AR",
        10.0,
        10.0,
    )
    gp = _extract_gp(ws)
    assert len(gp["rows"]) == 1
    assert gp["rows"][0]["name"] == "Total Foods"
    assert gp["cogs_total"] == Decimal("10.0")

    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Sales by cust"
    headers2 = {
        "E": "Type",
        "G": "Date",
        "I": "Num",
        "K": "Memo",
        "M": "Name",
        "O": "Item",
        "Q": "Qty",
        "S": "U/M",
        "U": "Sales Price",
        "W": "Amount",
        "Y": "Balance",
    }
    for col, value in headers2.items():
        ws2[f"{col}1"] = value
    ws2["E2"], ws2["G2"], ws2["I2"], ws2["K2"], ws2["M2"], ws2["O2"], ws2["W2"] = (
        "Invoice",
        datetime(2026, 11, 30),
        "90001",
        "Some item",
        "Total Foods",
        "Item",
        50.0,
    )
    sales = _extract_sales(ws2)
    assert len(sales["rows"]) == 1
    assert sales["rows"][0]["customer"] == "Total Foods"
