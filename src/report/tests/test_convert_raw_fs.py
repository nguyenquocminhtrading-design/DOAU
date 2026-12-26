"""Unit tests for the raw FS -> standardized FS converter (no Excel COM required)."""

from __future__ import annotations

from datetime import datetime
from decimal import Decimal
import hashlib
import json
import shutil
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
import pytest

from src.report import convert_raw_fs as converter
from src.report.convert_raw_fs import (
    _build_aging_sheet,
    _compare_raw_sheet_to_output,
    _compute_summary,
    _extract_gp,
    _extract_sales,
    _parse_summary_map,
    _refresh_cf,
    _resolve_cogs,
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
    assert (
        result["rows"][0]["key"] == "Invoice|30/11/2026|80371|Packing X|Packing Fees|#1"
    )
    assert (
        result["rows"][1]["key"]
        == "Invoice|30/11/2026|80371|Packing X|Cost of Goods Sold|#1"
    )
    assert result["rows"][2]["key"] == "Payment|05/11/2026|||Discounts Allowed|#1"
    assert len({r["key"] for r in result["rows"]}) == 3
    assert result["cogs_lines"] == 1
    assert result["cogs_total"] == Decimal("104.18")
    assert result["cogs_by_key"][
        "Invoice|30/11/2026|80371|Packing X|Cost of Goods Sold|#1"
    ] == Decimal("104.18")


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
    rows = sales["rows"]
    base = "Invoice|30/11/2026|80371|Packing X"
    assert [r["key"] for r in rows] == [
        f"{base}|Cost of Goods Sold|#1",
        f"{base}|Cost of Goods Sold|#2",
        "Invoice|30/11/2026|80372|Storage fee|Cost of Goods Sold|#1",
    ]
    assert len({r["key"] for r in rows}) == 3
    gp_cogs = {
        base: [
            (f"{base}|Cost of Goods Sold|#1", Decimal("83.34")),
            (f"{base}|Cost of Goods Sold|#2", Decimal("20.84")),
        ]
    }
    alloc = _resolve_cogs(rows, gp_cogs)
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
    assert alloc["duplicate_keys"][0]["match_type"] == "occurrence_1to1"
    assert alloc["duplicate_keys"][0]["rows"] == 2
    assert alloc["unmatched_cogs_keys"] == []


def test_resolve_cogs_raises_when_duplicate_counts_mismatch() -> None:
    rows = [
        {"base_key": "K1", "key": "K1|Cost of Goods Sold|#1", "amount": 10.0},
        {"base_key": "K1", "key": "K1|Cost of Goods Sold|#2", "amount": 20.0},
    ]
    gp_cogs = {"K1": [("K1|Cost of Goods Sold|#1", Decimal("5"))]}
    with pytest.raises(MissingDataError):
        _resolve_cogs(rows, gp_cogs)


def test_resolve_cogs_rejects_one_sales_multiple_cogs_strict_5a() -> None:
    rows = [
        {
            "base_key": "K1",
            "key": "K1|Cost of Goods Sold|#1",
            "amount": 100.0,
        }
    ]
    gp_cogs = {
        "K1": [
            ("K1|Cost of Goods Sold|#1", Decimal("30.00")),
            ("K1|Cost of Goods Sold|#2", Decimal("20.00")),
        ]
    }
    with pytest.raises(MissingDataError):
        _resolve_cogs(rows, gp_cogs)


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
            "key": "Invoice|30/11/2026|80371|Packing X|Cost of Goods Sold|#1",
            "occ": 1,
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
        "Split",
        "Debit",
        "Credit",
        "Balance",
        "Key",
        "Occurrence",
    ]
    assert gp["A2"].value == "Cust A"
    assert gp["K2"].value == converter._gp_key_formula(2)
    assert gp["L2"].value == converter._occurrence_formula(
        2, type_col="B", date_col="C", num_col="D", memo_col="E", account_col="F"
    )
    assert gp["L2"].value.startswith("=IF(OR(") and "SUMPRODUCT" in gp["L2"].value
    assert gp.max_column == 12 and gp.max_row == 2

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
            "key": "Invoice|30/11/2026|80371|Packing X|Cost of Goods Sold|#1",
            "occ": 1,
        }
    ]
    sales = _write_sales_sheet(wb, sales_rows, gp_last_row=407)
    assert [sales.cell(1, c).value for c in range(1, 17)] == [
        "Name",
        "Type",
        "Date",
        "Num",
        "Memo",
        "Name",
        "Item",
        "Qty",
        "U/M",
        "Sales Price",
        "Amount",
        "Balance",
        "Total cost",
        "Gross profit",
        "key",
        "Occurrence",
    ]
    assert sales.max_column == 16 and sales.max_row == 2
    assert sales["A2"].value == "Cust A" and sales["F2"].value == "Cust A"
    assert sales["M2"].value == "=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)"
    assert sales["N2"].value == "=K2-M2"
    assert sales["O2"].value == converter._sales_key_formula(2)
    assert sales["P2"].value == converter._occurrence_formula(
        2, type_col="B", date_col="C", num_col="D", memo_col="E"
    )
    assert sales["P2"].value.startswith("=IF(OR(") and "SUMPRODUCT" in sales["P2"].value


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


def test_resolve_cogs_negative_cogs_occurrence_and_unmatched() -> None:
    rows = [
        {
            "base_key": "K1",
            "key": "K1|Cost of Goods Sold|#1",
            "amount": 0.0,
        },
        {
            "base_key": "K2",
            "key": "K2|Cost of Goods Sold|#1",
            "amount": 100.0,
        },
    ]
    gp_cogs = {
        "K1": [("K1|Cost of Goods Sold|#1", Decimal("-10.50"))],
        "K2": [],
        "K3": [("K3|Cost of Goods Sold|#1", Decimal("5.00"))],
    }
    alloc = _resolve_cogs(rows, gp_cogs)
    assert rows[0]["total_cost"] == Decimal("-10.50")
    assert rows[1]["total_cost"] == Decimal("0.00")
    assert alloc["sales_cogs_total"] == Decimal("-10.50")
    assert alloc["unmatched_cogs_keys"] == ["K3"]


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


def _make_minimal_raw_workbook(path) -> None:
    """Create a small raw workbook with GP + Sales by cust detail rows (no Occurrence yet)."""
    wb = openpyxl.Workbook()
    gp = wb.active
    gp.title = "GP"
    for col, value in {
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
    }.items():
        gp[f"{col}1"] = value
    gp["B2"] = "Cust A"
    for r in (3, 4):
        gp.cell(r, 5, "Invoice")
        gp.cell(r, 7, datetime(2026, 11, 6))
        gp.cell(r, 9, "80305")
        gp.cell(r, 11, "Cashew")
        gp.cell(r, 13, "Cost of Goods Sold")
        gp.cell(r, 17, "AR")
        gp.cell(r, 19, 10.0 * (r - 2))
    gp["B5"] = "Total Cust A"
    gp["A6"] = "TOTAL"

    sales = wb.create_sheet("Sales by cust")
    for col, value in {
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
    }.items():
        sales[f"{col}1"] = value
    sales["B2"] = "Cust A"
    for r in (3, 4):
        sales.cell(r, 5, "Invoice")
        sales.cell(r, 7, datetime(2026, 11, 6))
        sales.cell(r, 9, "80305")
        sales.cell(r, 11, "Cashew")
        sales.cell(r, 13, "Cust A")
        sales.cell(r, 15, "Item X")
        sales.cell(r, 17, r - 2)
        sales.cell(r, 21, 100.0)
        sales.cell(r, 23, 100.0 * (r - 2))
        sales.cell(r, 25, 100.0 * (r - 2))
    sales["B5"] = "Total Cust A"
    sales["A6"] = "TOTAL"
    wb.save(path)
    wb.close()


def test_extract_gp_and_sales_require_matching_occurrence_column(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)

    wb = openpyxl.load_workbook(raw)
    # No Occurrence column yet -> required extraction fails clearly.
    with pytest.raises(MissingDataError):
        _extract_gp(wb["GP"], require_occurrence=True)
    with pytest.raises(MissingDataError):
        _extract_sales(wb["Sales by cust"], require_occurrence=True)

    gp = wb["GP"]
    gp["Z1"] = "Occurrence"
    gp["Z3"], gp["Z4"] = 1, 2
    gp_data = _extract_gp(gp, require_occurrence=True)
    assert [r["occ"] for r in gp_data["rows"]] == [1, 2]
    assert len({r["key"] for r in gp_data["rows"]}) == 2
    gp["Z4"] = 3
    with pytest.raises(MissingDataError):
        _extract_gp(gp, require_occurrence=True)

    sales = wb["Sales by cust"]
    sales["AE1"] = "Occurrence"
    sales["AE3"], sales["AE4"] = 1, 2
    sales_data = _extract_sales(sales, require_occurrence=True)
    assert [r["occ"] for r in sales_data["rows"]] == [1, 2]
    assert len({r["key"] for r in sales_data["rows"]}) == 2
    sales["AE4"] = 1
    with pytest.raises(MissingDataError):
        _extract_sales(sales, require_occurrence=True)
    wb.close()


def test_clear_workbook_defined_names_removes_global_and_sheet_names() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S1"
    wb.defined_names["GLOBAL_NAME"] = openpyxl.workbook.defined_name.DefinedName(
        "GLOBAL_NAME", attr_text="'S1'!$A$1"
    )
    ws.defined_names["LOCAL_NAME"] = openpyxl.workbook.defined_name.DefinedName(
        "LOCAL_NAME", attr_text="'S1'!$A$1", localSheetId=0
    )
    assert len(wb.defined_names) == 1 and len(ws.defined_names) == 1
    converter._clear_workbook_defined_names(wb)
    assert len(wb.defined_names) == 0 and len(ws.defined_names) == 0
    wb.close()


def _apply_plan_with_cached_formulas(path, sheets, timeout_s=180) -> float:
    """Test fake for _annotate_with_excel: write Occurrence formulas and patch cached values."""
    import re
    import zipfile

    wb = openpyxl.load_workbook(path)
    sheet_order = list(wb.sheetnames)
    for plan in sheets:
        ws = wb[plan["sheet"]]
        ws.cell(1, plan["target_col"], "Occurrence")
        formulas = {int(r): str(f) for r, f in plan["formula_rows"]}
        for r in range(2, plan["max_row"] + 1):
            ws.cell(r, plan["target_col"]).value = formulas.get(r)
    wb.save(path)
    wb.close()
    tmp = path.with_suffix(".tmp.xlsx")
    with (
        zipfile.ZipFile(path) as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith(
                "xl/worksheets/sheet"
            ) and item.filename.endswith(".xml"):
                idx = int(re.search(r"sheet(\d+)\.xml$", item.filename).group(1)) - 1
                sheet_name = sheet_order[idx] if idx < len(sheet_order) else None
                plan = next((p for p in sheets if p["sheet"] == sheet_name), None)
                if plan is not None:
                    text = data.decode("utf-8")
                    col = get_column_letter(plan["target_col"])
                    for r, occ in plan["rows"]:
                        pat = re.compile(
                            r'(<c r="'
                            + col
                            + str(r)
                            + r'"[^>]*>)(<f>.*?</f>)(?:<v></v>|<v>[^<]*</v>)?(</c>)'
                        )
                        text, count = pat.subn(
                            lambda m, v=int(occ): (
                                f"{m.group(1)}{m.group(2)}<v>{v}</v>{m.group(3)}"
                            ),
                            text,
                            count=1,
                        )
                        assert count == 1, (sheet_name, r, text[:300])
                    data = text.encode("utf-8")
            zout.writestr(item, data)
    tmp.replace(path)
    return 0.01


def test_annotate_raw_occurrence_columns_dry_run_apply_and_idempotent(
    tmp_path, monkeypatch
) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    backup_dir = tmp_path / "archive"
    before = raw.read_bytes()

    dry = converter.annotate_raw_occurrence_columns(raw, backup_dir, dry_run=True)
    assert dry["status"] == "DRY_RUN"
    assert raw.read_bytes() == before
    assert not backup_dir.exists()
    assert {s["sheet"]: s["detail_rows"] for s in dry["sheets"]} == {
        "GP": 2,
        "Sales by cust": 2,
    }
    assert {s["sheet"]: s["occurrence_counts"] for s in dry["sheets"]} == {
        "GP": {"1": 1, "2": 1},
        "Sales by cust": {"1": 1, "2": 1},
    }

    monkeypatch.setattr(
        converter, "_annotate_with_excel", _apply_plan_with_cached_formulas
    )
    result = converter.annotate_raw_occurrence_columns(raw, backup_dir)
    assert result["status"] == "ANNOTATED"
    assert result["backup_path"] is not None
    backups = list(backup_dir.glob("raw_pre_annotation_*.xlsx"))
    assert len(backups) == 1
    assert backups[0].read_bytes() == before
    wb = openpyxl.load_workbook(raw)
    assert wb["GP"].cell(1, result["sheets"][0]["target_col"]).value == "Occurrence"
    for r in (3, 4):
        val = wb["GP"].cell(r, result["sheets"][0]["target_col"]).value
        assert isinstance(val, str) and val.startswith("=") and "SUMPRODUCT" in val
    assert wb["GP"].cell(5, result["sheets"][0]["target_col"]).value is None
    wb.close()
    again = converter.annotate_raw_occurrence_columns(raw, backup_dir)
    assert again["status"] == "ALREADY_ANNOTATED"
    assert len(list(backup_dir.glob("raw_pre_annotation_*.xlsx"))) == 1


def _gp_gate_row(
    *,
    base: tuple[str, str, str, str] = ("Invoice", "06/11/2026", "80305", "Memo"),
    account: str = "Cost of Goods Sold",
    debit: float = 0.0,
    credit: float = 0.0,
    key: str = "",
    occ: int = 1,
) -> tuple:
    return (
        "Cust",
        *base,
        account,
        "AR",
        debit,
        credit,
        0.0,
        key,
        occ,
    )


def _sales_gate_row(
    *,
    base: tuple[str, str, str, str] = ("Invoice", "06/11/2026", "80305", "Memo"),
    amount: float = 100.0,
    cost: float = 0.0,
    key: str = "",
    occ: int = 1,
) -> tuple:
    return (
        "Cust",
        *base,
        "Cust",
        "Item",
        1,
        "ea",
        100.0,
        amount,
        amount,
        cost,
        amount - cost,
        key,
        occ,
    )


def test_sales_cogs_gate_matches_occurrence_rules_strict_5a() -> None:
    base = ("Invoice", "06/11/2026", "80305", "Memo")
    prefix = "|".join(base) + "|Cost of Goods Sold|"
    gp = [
        _gp_gate_row(base=base, debit=30.0, key=prefix + "#1", occ=1),
        _gp_gate_row(base=base, debit=20.0, key=prefix + "#2", occ=2),
    ]
    one_sales_multi = [_sales_gate_row(base=base, cost=50.0, key=prefix + "#1", occ=1)]
    assert converter._sales_cogs_mismatches(gp, one_sales_multi) == ["|".join(base)]

    wrong_sum = [_sales_gate_row(base=base, cost=40.0, key=prefix + "#1", occ=1)]
    assert converter._sales_cogs_mismatches(gp, wrong_sum) == ["|".join(base)]

    matched_two = [
        _sales_gate_row(base=base, cost=30.0, key=prefix + "#1", occ=1),
        _sales_gate_row(base=base, cost=20.0, key=prefix + "#2", occ=2),
    ]
    assert converter._sales_cogs_mismatches(gp, matched_two) == []

    no_gp_sales = [_sales_gate_row(base=base, cost=0.0, key=prefix + "#1", occ=1)]
    assert converter._sales_cogs_mismatches([], no_gp_sales) == []


def test_gp_total_row_gate_keeps_legitimate_total_foods_customer() -> None:
    detail = (
        "Total Foods",
        "Invoice",
        "06/11/2026",
        "90001",
        "Some item",
        "Cost of Goods Sold",
        "AR",
        10.0,
        None,
        10.0,
        "key",
        1,
    )
    assert converter._gp_total_row_errors([detail]) == []
    total_customer = (
        "Total Total Foods",
        None,
        None,
        None,
        None,
        None,
        None,
        10.0,
        None,
        10.0,
        None,
        None,
    )
    assert converter._gp_total_row_errors([total_customer]) == [2]
    exact_total = (
        "TOTAL",
        None,
        None,
        None,
        None,
        None,
        None,
        None,
        None,
        10.0,
        None,
        None,
    )
    assert converter._gp_total_row_errors([exact_total]) == [2]


def test_occurrence_gate_helpers_detect_mismatch_sequence_and_header() -> None:
    base = ("Invoice", "06/11/2026", "80305", "Memo")
    prefix = "|".join(base) + "|Cost of Goods Sold|"
    gp_rows = [
        _gp_gate_row(base=base, key=prefix + "#1", occ=1),
        _gp_gate_row(base=base, key=prefix + "#2", occ=2),
    ]
    expected = [{"key": prefix + "#1", "occ": 1}, {"key": prefix + "#2", "occ": 2}]
    assert (
        converter._occurrence_column_errors(
            gp_rows, expected, occ_index=11, key_index=10, header="Occurrence"
        )
        == []
    )
    assert converter._occurrence_column_errors(
        gp_rows, expected, occ_index=11, key_index=10, header="Wrong"
    )
    bad_occ = [gp_rows[0], _gp_gate_row(base=base, key=prefix + "#1", occ=1)]
    assert converter._occurrence_column_errors(
        bad_occ, expected, occ_index=11, key_index=10, header="Occurrence"
    )
    assert converter._gp_occurrence_sequence_errors(gp_rows) == (1, 0, 0)
    assert converter._gp_occurrence_sequence_errors(bad_occ)[1] > 0

    sales_rows = [
        _sales_gate_row(base=base, key=prefix + "#1", occ=1),
        _sales_gate_row(base=base, key=prefix + "#2", occ=2),
    ]
    assert converter._sales_occurrence_sequence_errors(sales_rows) == (1, 0, 0)
    sales_bad_key = [_sales_gate_row(base=base, key="wrong", occ=1)]
    assert converter._sales_occurrence_sequence_errors(sales_bad_key)[2] == 1


def test_gp_occurrence_sequence_errors_detect_wrong_key() -> None:
    base = ("Invoice", "06/11/2026", "80305", "Memo")
    prefix = "|".join(base) + "|Cost of Goods Sold|"
    rows = [
        _gp_gate_row(base=base, key=prefix + "#1", occ=1),
        _gp_gate_row(base=base, key="wrong", occ=2),
    ]
    assert converter._gp_occurrence_sequence_errors(rows)[2] == 1


def test_compare_with_golden_and_report_redact_raw_values(tmp_path) -> None:
    out = tmp_path / "out.xlsx"
    golden = tmp_path / "golden.xlsx"
    wb_a = openpyxl.Workbook()
    wb_a.active["A1"] = "SECRET_RAW_MEMO_123"
    wb_a.save(out)
    wb_a.close()
    wb_b = openpyxl.Workbook()
    wb_b.active["A1"] = "OTHER"
    wb_b.save(golden)
    wb_b.close()
    result = converter.compare_with_golden(out, golden, "2026-11")
    assert result["Sheet"]["diff_count"] == 1
    assert result["Sheet"]["sample_cells"] == ["A1"]
    assert "SECRET_RAW_MEMO_123" not in json.dumps(result, default=str)
    report = {
        "period": "2026-11",
        "status": "PASS",
        "raw_path": "raw.xlsx",
        "template_path": "tpl.xlsx",
        "output_path": "out.xlsx",
        "generated_at": "2026-12-26 00:00:00",
        "metrics": {
            "gp_rows": 0,
            "gp_cogs_lines": 0,
            "cogs_total": "0",
            "sales_rows": 0,
            "sales_amount_total": "0",
            "sales_cogs_total": "0",
            "sales_gross_profit_total": "0",
            "duplicate_keys": {},
            "summary_totals": {},
        },
        "checks": [],
        "golden_compare": result,
        "warnings": [],
    }
    json_path, md_path = converter._write_report(report, out, report_dir=tmp_path)
    for path in (json_path, md_path):
        text = path.read_text(encoding="utf-8")
        assert "SECRET_RAW_MEMO_123" not in text
        assert "sample_cells" in text or "A1" in text


def test_annotate_force_overwrites_mismatch_and_backup_diff_is_detected(
    tmp_path, monkeypatch
) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    wb = openpyxl.load_workbook(raw)
    wb.create_sheet("PL")["A1"] = "=1+1"
    gp = wb["GP"]
    gp["Z1"] = "Occurrence"
    gp["Z3"], gp["Z4"] = 1, 1  # wrong: second detail row should be 2
    wb.save(raw)
    wb.close()
    backup_dir = tmp_path / "archive"

    with pytest.raises(MissingDataError):
        converter.annotate_raw_occurrence_columns(raw, backup_dir, dry_run=True)

    monkeypatch.setattr(
        converter, "_annotate_with_excel", _apply_plan_with_cached_formulas
    )
    result = converter.annotate_raw_occurrence_columns(raw, backup_dir, force=True)
    assert result["status"] == "ANNOTATED"
    assert result["sheets"][0]["existing_mismatch_count"] == 1
    wb = openpyxl.load_workbook(raw)
    for cell in ("Z3", "Z4"):
        val = wb["GP"][cell].value
        assert isinstance(val, str) and val.startswith("=") and "SUMPRODUCT" in val
    wb.close()
    target_cols = {s["sheet"]: s["target_col"] for s in result["sheets"]}
    backup = Path(result["backup_path"])
    assert converter._compare_raw_backup(backup, raw, target_cols) == []
    # Drift outside the Occurrence column must be detected.
    wb = openpyxl.load_workbook(raw)
    wb["PL"]["A1"] = "=2+2"
    wb.save(raw)
    wb.close()
    diffs = converter._compare_raw_backup(backup, raw, target_cols)
    assert any("PL!A1" in d for d in diffs)


def test_resolve_cogs_mismatch_error_does_not_leak_key_text() -> None:
    rows = [
        {
            "base_key": "Invoice|06/11/2026|80305|SECRET_MEMO",
            "key": "Invoice|06/11/2026|80305|SECRET_MEMO|Cost of Goods Sold|#1",
            "amount": 10.0,
            "source_row": 5,
        }
    ]
    gp_cogs = {
        "Invoice|06/11/2026|80305|SECRET_MEMO": [
            (
                "Invoice|06/11/2026|80305|SECRET_MEMO|Cost of Goods Sold|#2",
                Decimal("5"),
            )
        ]
    }
    with pytest.raises(MissingDataError) as excinfo:
        _resolve_cogs(rows, gp_cogs)
    assert "SECRET_MEMO" not in str(excinfo.value)
    assert "Sales row 5" in str(excinfo.value)


def test_build_raw_occurrence_plan_does_not_overwrite_formula_column(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    wb = openpyxl.load_workbook(raw)
    gp = wb["GP"]
    gp["Z3"] = "=1+1"  # formula without cached value in the would-be next column
    wb.save(raw)
    wb.close()
    plan = converter._build_raw_occurrence_plan(raw)
    gp_plan = next(s for s in plan["sheets"] if s["sheet"] == "GP")
    assert gp_plan["existing_col"] is None
    assert gp_plan["target_col"] > 26


def _patch_cached_formula(path, cached: int) -> None:
    import re
    import zipfile

    tmp = path.with_suffix(".patched.xlsx")
    with (
        zipfile.ZipFile(path) as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith(
                "xl/worksheets/sheet"
            ) and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                pattern = re.compile(
                    r'(<c r="A2"[^>]*>)(<f>A1\+1</f>)(?:<v></v>)?(</c>)'
                )
                text, count = pattern.subn(
                    lambda m: f"{m.group(1)}{m.group(2)}<v>{cached}</v>{m.group(3)}",
                    text,
                    count=1,
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
    tmp.replace(path)


def test_compare_raw_backup_detects_cached_formula_difference(tmp_path) -> None:
    backup = tmp_path / "backup.xlsx"
    raw = tmp_path / "raw.xlsx"
    for target, cached in ((backup, 11), (raw, 12)):
        wb = openpyxl.Workbook()
        wb.active.title = "PL"
        wb.active["A1"] = 10
        wb.active["A2"] = "=A1+1"
        wb.save(target)
        wb.close()
        _patch_cached_formula(target, cached)
    assert openpyxl.load_workbook(backup, data_only=True)["PL"]["A2"].value == 11
    diffs = converter._compare_raw_backup(backup, raw, {})
    assert any("PL!A2:cached" in d for d in diffs)


def test_raw_lock_candidates_detect_shortened_excel_lock_name(tmp_path) -> None:
    raw = tmp_path / "FS DOAU Nov 26 Adjusted.xlsx"
    raw.write_bytes(b"raw")
    other = tmp_path / "Copy of FS DOAU Nov 26 Adjusted.xlsx"
    other.write_bytes(b"other")
    sibling_lock = tmp_path / "~$Copy of FS DOAU Nov 26 Adjusted.xlsx"
    sibling_lock.write_bytes(b"lock")
    lock = tmp_path / ("~$" + raw.name[2:])
    lock.write_bytes(b"lock")
    candidates = converter._raw_lock_candidates(raw)
    assert lock in candidates
    assert sibling_lock not in candidates
    lock.unlink()
    assert converter._raw_lock_candidates(raw) == []
    sibling_lock.unlink()
    other.unlink()


def test_flatten_raw_gp_sales_dry_run_and_flat_layout(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    before = raw.read_bytes()
    archive = tmp_path / "archive"
    dry = converter.flatten_raw_gp_sales(raw, archive, dry_run=True)
    assert dry["status"] == "DRY_RUN"
    assert dry["gp_rows"] == 2 and dry["sales_rows"] == 2
    assert dry["cogs_total"] == "30.0"
    assert raw.read_bytes() == before
    assert not archive.exists()

    plan_data = converter._extract_flatten_plan(raw)
    wb = converter._build_flattened_raw_workbook(
        raw, plan_data["gp_rows"], plan_data["sales_rows"]
    )
    gp = wb["GP"]
    sales = wb["Sales by cust"]
    assert [gp.cell(1, c).value for c in range(1, 13)] == converter.GP_HEADERS
    assert [sales.cell(1, c).value for c in range(1, 17)] == converter.SALES_HEADERS
    assert gp.max_row == 3 and gp.max_column == 12
    assert sales.max_row == 3 and sales.max_column == 16
    assert gp["K3"].value == converter._gp_key_formula(3)
    assert gp["L3"].value == converter._occurrence_formula(
        3, type_col="B", date_col="C", num_col="D", memo_col="E", account_col="F"
    )
    assert sales["M3"].value == converter._sales_total_cost_formula(3, 3)
    assert sales["N3"].value == "=K3-M3"
    assert sales["O3"].value == converter._sales_key_formula(3)
    assert sales["P3"].value == converter._occurrence_formula(
        3, type_col="B", date_col="C", num_col="D", memo_col="E"
    )
    # Original detail values preserved (blank fields remain blank)
    assert gp["A2"].value == "Cust A" and gp["B2"].value == "Invoice"
    assert gp["C2"].value == "06/11/2026" and gp["H2"].value == 10.0
    assert gp["H3"].value == 20.0
    assert sales["A2"].value == "Cust A" and sales["K2"].value == 100.0
    assert sales["I2"].value is None and sales["K3"].value == 200.0
    wb.close()


def _patch_cached_cells(path, updates) -> None:
    import re
    import zipfile
    from xml.sax.saxutils import escape

    wb = openpyxl.load_workbook(path, read_only=True)
    sheet_order = list(wb.sheetnames)
    wb.close()
    tmp = path.with_suffix(".patched.xlsx")
    by_sheet = {}
    for (sheet_name, cell_ref), value in updates.items():
        by_sheet.setdefault(sheet_order.index(sheet_name) + 1, {})[cell_ref] = value
    with (
        zipfile.ZipFile(path) as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            data = zin.read(item.filename)
            m = re.search(r"xl/worksheets/sheet(\d+)\.xml$", item.filename)
            if m and int(m.group(1)) in by_sheet:
                sheet_updates = by_sheet[int(m.group(1))]
                text = data.decode("utf-8")
                for ref, value in sheet_updates.items():
                    pat = re.compile(
                        r'(<c r="'
                        + ref
                        + r'"[^>]*>)(<f>.*?</f>)(?:<v></v>|<v>[^<]*</v>)?(</c>)'
                    )
                    esc = escape(str(value))
                    is_str = isinstance(value, str)

                    def _repl(mm, e=esc, text_value=is_str):
                        open_tag = mm.group(1)
                        if text_value and ' t="' not in open_tag:
                            open_tag = open_tag[:-1] + ' t="str">'
                        return f"{open_tag}{mm.group(2)}<v>{e}</v>{mm.group(3)}"

                    text, count = pat.subn(_repl, text, count=1)
                    assert count == 1, (ref, text[:300])
                data = text.encode("utf-8")
            zout.writestr(item, data)
    tmp.replace(path)


def test_formula_gate_helpers_reject_credit_or_wrong_columns() -> None:
    gp_row = [None] * 12
    gp_row[10] = converter._gp_key_formula(2)
    gp_row[11] = converter._occurrence_formula(
        2, type_col="B", date_col="C", num_col="D", memo_col="E", account_col="F"
    )
    assert converter._gp_formula_errors(2, tuple(gp_row)) == []
    bad_gp = list(gp_row)
    bad_gp[11] = bad_gp[11].replace("SUMPRODUCT", "COUNTIFS")
    assert "occurrence" in converter._gp_formula_errors(2, tuple(bad_gp))
    bad_gp2 = list(gp_row)
    bad_gp2[10] = "=B2"
    assert "key" in converter._gp_formula_errors(2, tuple(bad_gp2))

    sales_row = [None] * 16
    sales_row[12] = converter._sales_total_cost_formula(2, 407)
    sales_row[13] = "=K2-M2"
    sales_row[14] = converter._sales_key_formula(2)
    sales_row[15] = converter._occurrence_formula(
        2, type_col="B", date_col="C", num_col="D", memo_col="E"
    )
    assert converter._sales_formula_errors(2, tuple(sales_row), 407) == []
    credit_formula = "=SUMIFS(GP!$I$2:$I$407,GP!$K$2:$K$407,$O2)"
    bad_credit = list(sales_row)
    bad_credit[12] = credit_formula
    assert "total_cost" in converter._sales_formula_errors(2, tuple(bad_credit), 407)
    net_formula = (
        "=SUMIFS(GP!$H$2:$H$407,GP!$K$2:$K$407,$O2)"
        "-SUMIFS(GP!$I$2:$I$407,GP!$K$2:$K$407,$O2)"
    )
    bad_net = list(sales_row)
    bad_net[12] = net_formula
    assert "total_cost" in converter._sales_formula_errors(2, tuple(bad_net), 407)
    bad_ref = list(sales_row)
    bad_ref[12] = "=SUMIFS(GP!$I$2:$I$407,GP!$K$2:$K$407,$O2)"
    assert "total_cost" in converter._sales_formula_errors(2, tuple(bad_ref), 407)
    bad_key = list(sales_row)
    bad_key[14] = "=B2"
    assert "key" in converter._sales_formula_errors(2, tuple(bad_key), 407)


def test_verify_flattened_raw_cached_key_and_sheet_drift(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    wb = openpyxl.load_workbook(raw)
    wb.create_sheet("PL")["A1"] = 1
    wb.save(raw)
    wb.close()
    backup = tmp_path / "backup.xlsx"
    shutil.copy2(raw, backup)
    plan_data = converter._extract_flatten_plan(raw)
    wb = converter._build_flattened_raw_workbook(
        raw, plan_data["gp_rows"], plan_data["sales_rows"]
    )
    flat = tmp_path / "flat.xlsx"
    wb.save(flat)
    wb.close()
    updates = {}
    for i, row in enumerate(plan_data["gp_rows"], start=2):
        updates[("GP", f"K{i}")] = row["key"]
        updates[("GP", f"L{i}")] = row["occ"]
    for i, row in enumerate(plan_data["sales_rows"], start=2):
        updates[("Sales by cust", f"M{i}")] = row["total_cost"]
        updates[("Sales by cust", f"N{i}")] = row["gross_profit"]
        updates[("Sales by cust", f"O{i}")] = row["key"]
        updates[("Sales by cust", f"P{i}")] = row["occ"]
    _patch_cached_cells(flat, updates)
    ver = converter._verify_flattened_raw(backup, flat, plan_data)
    assert ver["other_sheets_unchanged"] and ver["formulas_and_cached_values"]
    flat_ver = converter._verify_flat_raw_integrity(flat)
    assert flat_ver["gp_rows"] == 2 and flat_ver["sales_rows"] == 2

    drift = tmp_path / "flat_sheet_drift.xlsx"
    shutil.copy2(flat, drift)
    wb = openpyxl.load_workbook(drift)
    wb["PL"]["A1"] = 99
    wb.save(drift)
    wb.close()
    with pytest.raises(MissingDataError):
        converter._verify_flattened_raw(backup, drift, plan_data)

    wrong_key = tmp_path / "flat_wrong_key.xlsx"
    shutil.copy2(flat, wrong_key)
    _patch_cached_cells(wrong_key, {("Sales by cust", "O2"): "WRONG_KEY"})
    with pytest.raises(MissingDataError):
        converter._verify_flattened_raw(backup, wrong_key, plan_data)
    with pytest.raises(MissingDataError):
        converter._verify_flat_raw_integrity(wrong_key)


def test_flatten_rejects_unknown_nonempty_dropped_column(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    wb = openpyxl.load_workbook(raw)
    wb["GP"]["X5"] = "user data"
    wb.save(raw)
    wb.close()
    with pytest.raises(MissingDataError):
        converter.flatten_raw_gp_sales(raw, tmp_path / "archive", dry_run=True)


def test_gp_group_header_starting_with_total_keeps_customer() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GP"
    for col, value in {
        "E": "Type",
        "G": "Date",
        "I": "Num",
        "K": "Memo",
        "M": "Account",
        "Q": "Split",
        "S": "Debit",
        "U": "Credit",
        "W": "Balance",
    }.items():
        ws[f"{col}1"] = value
    ws["B2"] = "Total Foods"  # legitimate customer name starting with "Total"
    ws["E3"], ws["G3"], ws["I3"], ws["K3"], ws["M3"], ws["Q3"], ws["S3"], ws["W3"] = (
        "Invoice",
        datetime(2026, 11, 6),
        "90001",
        "Some item",
        "Cost of Goods Sold",
        "AR",
        10.0,
        10.0,
    )
    ws["B4"] = "Total Total Foods"
    ws["S4"], ws["W4"] = 10.0, 10.0
    gp = converter._extract_gp(ws)
    assert len(gp["rows"]) == 1
    assert gp["rows"][0]["name"] == "Total Foods"
    assert gp["cogs_total"] == Decimal("10.0")
    wb.close()


def test_flat_raw_extraction_reads_new_layout(tmp_path) -> None:
    raw = tmp_path / "raw.xlsx"
    _make_minimal_raw_workbook(raw)
    plan_data = converter._extract_flatten_plan(raw)
    wb = converter._build_flattened_raw_workbook(
        raw, plan_data["gp_rows"], plan_data["sales_rows"]
    )
    out = tmp_path / "flat.xlsx"
    wb.save(out)
    wb.close()
    wb = openpyxl.load_workbook(out, data_only=True)
    gp = converter._extract_gp(wb["GP"], ignore_occurrence=True)
    sales = converter._extract_sales(wb["Sales by cust"], ignore_occurrence=True)
    assert len(gp["rows"]) == 2 and len(sales["rows"]) == 2
    assert gp["cogs_total"] == Decimal("30.0")
    assert [r["key"] for r in sales["rows"]] == [
        "Invoice|06/11/2026|80305|Cashew|Cost of Goods Sold|#1",
        "Invoice|06/11/2026|80305|Cashew|Cost of Goods Sold|#2",
    ]
    wb.close()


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
