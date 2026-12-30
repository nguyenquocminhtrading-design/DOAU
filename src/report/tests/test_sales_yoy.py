import datetime
from pathlib import Path

import openpyxl
import pytest

from src.report.sales_yoy import (
    load_prior_year_sales_month,
    normalize_key,
    parse_item_raw,
)

REPO_ROOT = Path(__file__).resolve().parents[3]


def _build_synthetic_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2025"
    headers = [
        "Type",
        "Date",
        "Num",
        "Memo",
        "Name",
        "Item 1",
        "Item 2",
        "Qty",
        "U/M",
        "Sales Price",
        "Amount",
        "Balance",
        "COGS",
        "GM",
        "U/M (Pound)",
        "Total Weight (Kg)",
        "Combine",
        "Group",
        "Product Category",
        "Month",
        "Interco",
        "Name",
        "Entity",
        "Exchange Rate",
        "Country",
        "Sales/Interco Commisison?",
        "OEM/Own Brand",
        "OEM Brand Name",
    ]
    ws.append(headers)
    dt = datetime.datetime(2025, 11, 15)
    # 1) eligible invoice (GM column intentionally wrong to prove it is ignored)
    ws.append(
        [
            "Invoice",
            dt,
            "1",
            "Memo X",
            "Customer A",
            "DB1 (Product X 10lb)",
            "FG",
            1,
            "CS",
            100,
            100,
            100,
            60,
            999999,
            "",
            "",
            "",
            "Almonds",
            "Nuts",
            "2025-11",
            "No",
            "CUST_A",
            "DOAU",
            26333,
            "USA",
            "",
            "",
            "",
        ]
    )
    # 2) hidden eligible invoice (must still be read)
    ws.append(
        [
            "Invoice",
            dt,
            "2",
            "Memo Y",
            "Customer A",
            "DB2 (Product Y 20lb)",
            "FG",
            1,
            "CS",
            50,
            50,
            50,
            20,
            -999,
            "",
            "",
            "",
            "Cashews",
            "Nuts",
            "2025-11",
            "No",
            "CUST_A",
            "DOAU",
            26333,
            "USA",
            "",
            "",
            "",
        ]
    )
    ws.row_dimensions[3].hidden = True
    # 3) intercompany invoice + 4) elimination
    ws.append(
        [
            "Invoice",
            dt,
            "3",
            "IC",
            "CAN",
            "DB1 (Product X 10lb)",
            "FG",
            1,
            "CS",
            30,
            30,
            30,
            10,
            0,
            "",
            "",
            "",
            "Others",
            "Others",
            "2025-11",
            "Yes",
            "CAN",
            "DOAU",
            26333,
            "Canada",
            "",
            "",
            "",
        ]
    )
    ws.append(
        [
            "",
            dt,
            "3",
            "Elim",
            "CAN",
            "DB1 (Product X 10lb)",
            "FG",
            "",
            "",
            "",
            -30,
            "",
            0,
            0,
            "",
            "",
            "",
            "Others",
            "Others",
            "2025-11",
            "Yes",
            "CAN",
            "DOAU",
            26333,
            "Canada",
            "",
            "",
            "",
        ]
    )
    # 5) cost=0 invoice
    ws.append(
        [
            "Invoice",
            dt,
            "4",
            "Freight",
            "Customer B",
            "DB9 (Freight)",
            "Misc",
            1,
            "ea",
            20,
            20,
            20,
            0,
            20,
            "",
            "",
            "",
            "Others",
            "Others",
            "2025-11",
            "No",
            "OTHER",
            "DOAU",
            26333,
            "USA",
            "",
            "",
            "",
        ]
    )
    # 6) credit memo (cost=0)
    ws.append(
        [
            "Credit Memo",
            dt,
            "5",
            "Return",
            "Customer A",
            "DB2 (Product Y 20lb)",
            "FG",
            1,
            "CS",
            -5,
            -5,
            -5,
            0,
            -5,
            "",
            "",
            "",
            "Cashews",
            "Nuts",
            "2025-11",
            "No",
            "CUST_A",
            "DOAU",
            26333,
            "USA",
            "",
            "",
            "",
        ]
    )
    # 7) adjustment (blank type)
    ws.append(
        [
            "",
            dt,
            "6",
            "Adj",
            "Reconciliation-2025-11",
            "Adjustment",
            "",
            "",
            "",
            "",
            -10,
            "",
            "",
            -10,
            "",
            "",
            "",
            "Others",
            "Others",
            "2025-11",
            "No",
            "OTHER",
            "DOAU",
            26333,
            "USA",
            "",
            "",
            "",
        ]
    )
    # 8) another month (must be ignored)
    ws.append(
        [
            "Invoice",
            datetime.datetime(2025, 12, 1),
            "7",
            "Dec",
            "Customer A",
            "DB1 (Product X 10lb)",
            "FG",
            1,
            "CS",
            999,
            999,
            999,
            500,
            499,
            "",
            "",
            "",
            "Almonds",
            "Nuts",
            "2025-12",
            "No",
            "CUST_A",
            "DOAU",
            26333,
            "USA",
            "",
            "",
            "",
        ]
    )
    ws.auto_filter.ref = "A1:AB9"
    wb.save(path)


def test_parse_item_raw_extracts_description_inside_parentheses():
    assert parse_item_raw("DB610639 (Peanuts, Butter Stock DR Honey Roasted)") == (
        "DB610639",
        "Peanuts, Butter Stock DR Honey Roasted",
    )
    assert parse_item_raw(
        "DP710427 (Cashew, Everything Bagel 10oz/6 (Bettergood))"
    ) == (
        "DP710427",
        "Cashew, Everything Bagel 10oz/6 (Bettergood)",
    )
    assert parse_item_raw("", "Memo fallback") == ("", "Memo fallback")


def test_loader_filters_eligibility_ignores_hidden_rows_and_source_gm(tmp_path: Path):
    path = tmp_path / "sales_synth.xlsx"
    _build_synthetic_workbook(path)
    result = load_prior_year_sales_month(path, 2025, 11)
    assert result is not None
    assert result["source"]["rows_total"] == 7  # hidden row included, Dec row excluded
    assert result["eligible_rows"] == 2
    assert result["eligible_total"] == pytest.approx(150.0)
    assert result["eligible_cogs"] == pytest.approx(80.0)
    assert result["eligible_gp"] == pytest.approx(70.0)
    assert len(result["customers"]) == 1
    assert result["customers"][0]["name"] == "Customer A"
    assert result["customers"][0]["sales"] == pytest.approx(150.0)
    items = {item["name"]: item for item in result["items"]}
    assert set(items) == {"Product X 10lb", "Product Y 20lb"}
    assert items["Product X 10lb"]["sales"] == pytest.approx(100.0)
    assert items["Product X 10lb"]["gm_pct"] == pytest.approx(
        0.4
    )  # 40/100, not source GM=999999
    assert items["Product X 10lb"]["code"] == "DB1"
    recon = result["reconciliation"]
    assert recon["month_net_amount"] == pytest.approx(155.0)
    assert recon["excluded_cost_zero_invoice_rows"] == 1
    assert recon["excluded_cost_zero_invoice_amount"] == pytest.approx(20.0)
    assert recon["credit_memo_rows"] == 1
    assert recon["credit_memo_amount"] == pytest.approx(-5.0)
    assert recon["adjustment_rows"] == 1
    assert recon["adjustment_amount"] == pytest.approx(-10.0)
    assert recon["intercompany_invoice_rows"] == 1
    assert recon["intercompany_elimination_rows"] == 1
    assert recon["month_net_amount"] == pytest.approx(
        recon["eligible_amount"]
        + recon["excluded_cost_zero_invoice_amount"]
        + recon["credit_memo_amount"]
        + recon["adjustment_amount"]
        + recon["intercompany_invoice_amount"]
        + recon["intercompany_elimination_amount"]
    )
    # duplicate "Name" header: first column (full name) must win
    assert all(c["name"] == "Customer A" for c in result["customers"])
    assert normalize_key("  Customer   A ") == "customer a"


@pytest.mark.skipif(
    not (REPO_ROOT / "SALES" / "DOAU (6).xlsx").is_file(),
    reason="SALES/DOAU (6).xlsx not present in workspace",
)
def test_loader_nov_2025_real_source_matches_reconciled_totals():
    path = REPO_ROOT / "SALES" / "DOAU (6).xlsx"
    result = load_prior_year_sales_month(path, 2025, 11)
    assert result is not None
    assert result["source"]["rows_total"] == 459
    assert result["source"]["sha256"] == (
        "1a926d69f9e97ac6b7649a9600ded5aba6335577bda8bed9172da2e920e453c7"
    )
    assert result["eligible_rows"] == 348
    assert result["eligible_total"] == pytest.approx(649024.35, abs=0.01)
    assert result["eligible_cogs"] == pytest.approx(446902.82, abs=0.01)
    assert len(result["customers"]) == 19
    assert len(result["items"]) == 29
    recon = result["reconciliation"]
    assert recon["month_rows"] == 459
    assert recon["month_net_amount"] == pytest.approx(587603.53, abs=0.01)
    assert recon["excluded_cost_zero_invoice_rows"] == 89
    assert recon["excluded_cost_zero_invoice_amount"] == pytest.approx(
        23763.90, abs=0.01
    )
    assert recon["credit_memo_rows"] == 2
    assert recon["credit_memo_amount"] == pytest.approx(-2689.60, abs=0.01)
    assert recon["adjustment_rows"] == 2
    assert recon["adjustment_amount"] == pytest.approx(-82495.12, abs=0.01)
    assert recon["intercompany_invoice_rows"] == 14
    assert recon["intercompany_invoice_amount"] == pytest.approx(138905.33, abs=0.01)
    assert recon["intercompany_elimination_rows"] == 4
    assert recon["intercompany_elimination_amount"] == pytest.approx(
        -138905.33, abs=0.01
    )
    top_customer = result["customers"][0]
    assert top_customer["name"] == "Falcon Trading Co., Inc. & SunRidge Farms"
    assert top_customer["sales"] == pytest.approx(153450.60, abs=1.0)
    top_item = result["items"][0]
    assert top_item["name"] == "Almond, Hickory Smoke 30 x 75g"
    assert top_item["sales"] == pytest.approx(117557.0, abs=1.0)
