import openpyxl
import json
import os
import re
import glob
from collections import defaultdict
from datetime import datetime

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
WORKBOOK_DIR = os.path.join(REPO_ROOT, "inputs", "workbooks")
DATA_OUTPUT_DIR = os.path.join(REPO_ROOT, "data", "generated")
OUTPUT_FILE = os.path.join(DATA_OUTPUT_DIR, "extracted_data.json")


def normalize_label(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\u2013", "-").replace("\u2014", "-")).strip().casefold()


def find_latest_workbook(dir_path):
    """
    Tự động tìm file Excel chính mới nhất trong thư mục dir_path.
    Ưu tiên file có chứa sheet '007-DOAU data' hoặc file .xlsm có chứa 'FS DOAU'.
    """
    candidates = []
    patterns = [os.path.join(dir_path, "*.xlsm"), os.path.join(dir_path, "*.xlsx")]
    for p in patterns:
        for f in glob.glob(p):
            base = os.path.basename(f)
            if base.startswith("~$") or "CF_" in base or "consol" in base.lower():
                continue
            # Ưu tiên các file có tên 'adjust' hoặc 'DOAU'
            score = os.path.getmtime(f)
            if "_adjust" in base.lower():
                score += 1000000  # ưu tiên file đã hiệu chỉnh nếu cùng tháng
            candidates.append((score, f))
    if not candidates:
        raise FileNotFoundError(f"No valid financial workbook found in {dir_path}")
    candidates.sort(reverse=True)
    return candidates[0][1]


def find_latest_cf_workbook(dir_path):
    """
    Tự động tìm file Cash Flow chuyên biệt mới nhất nếu có.
    """
    candidates = []
    patterns = [os.path.join(dir_path, "*CF*.xlsm"), os.path.join(dir_path, "*CF*.xlsx")]
    for p in patterns:
        for f in glob.glob(p):
            base = os.path.basename(f)
            if base.startswith("~$") or "consol" in base.lower():
                continue
            candidates.append((os.path.getmtime(f), f))
    if not candidates:
        return None
    candidates.sort(reverse=True)
    return candidates[0][1]


def build_sheet_row_map(ws, max_cols=6):
    """
    Quét và tạo map từ label -> row index cho một worksheet.
    """
    row_map = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, max_cols + 1)):
            v = ws.cell(r, c).value
            if v:
                norm = normalize_label(v)
                if norm and norm not in row_map:
                    row_map[norm] = r
    return row_map


def require_reconciles(label, calculated, reported, tolerance=0.05):
    difference = calculated - reported
    if abs(difference) > tolerance:
        raise ValueError(
            f"{label} does not reconcile: calculated {calculated:.2f}, "
            f"reported {reported:.2f}, difference {difference:.2f}"
        )
    return difference


def parse_cash_flow_statement(path, expected_months):
    wb_cf = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if "CF" not in wb_cf.sheetnames:
        raise ValueError(f"Cash-flow sheet 'CF' not found in {path}")

    ws_cf = wb_cf["CF"]
    row_by_label = {}
    for row in range(1, ws_cf.max_row + 1):
        label = ws_cf.cell(row, 1).value
        if label:
            row_by_label[normalize_label(label)] = row

    fields = {
        "net_operating_loss": "Net Operating Income (Loss)",
        "depreciation_addback": "Add: Depreciation & Amortisation",
        "provision_doubtful_debts": "Add: Provision for Doubtful Debts",
        "interest_reclassified": "Add: Interest Expense (reclassified to CFF)",
        "wc_delta_ar": "(Increase)/Decrease in Accounts Receivable",
        "wc_delta_inventory": "(Increase)/Decrease in Inventory",
        "wc_delta_prepaid": "(Increase)/Decrease in Prepaid Expenses",
        "wc_delta_undeposited": "(Increase)/Decrease in Undeposited Funds",
        "wc_delta_employee_advances": "(Increase)/Decrease in Employee Advances",
        "wc_delta_ap": "Increase/(Decrease) in Accounts Payable",
        "wc_delta_credit_cards": "Increase/(Decrease) in Credit Cards Payable",
        "wc_delta_accrued_expenses": "Increase/(Decrease) in Accrued Expenses",
        "wc_delta_payroll_liabilities": "Increase/(Decrease) in Payroll Liabilities",
        "net_cfo": "Net Cash from Operating Activities (CFO)",
        "net_cfi_capex": "Purchase of Property, Plant & Equipment (CAPEX)",
        "wc_delta_security_deposits": "(Increase)/Decrease in Security Deposits",
        "net_cfi": "Net Cash from Investing Activities (CFI)",
        "interest_paid": "Interest Paid",
        "borrowings_net": "Net Proceeds / (Repayment) of Borrowings",
        "equity_proceeds": "Proceeds from Capital / Equity Contributions",
        "net_cff": "Net Cash from Financing Activities (CFF)",
        "net_change_cash": "NET INCREASE / (DECREASE) IN CASH & CASH EQUIVALENTS",
        "opening_cash": "Cash & Cash Equivalents – Opening Balance",
        "closing_cash": "Cash & Cash Equivalents – Closing Balance",
        "reconciliation_check": "Reconciliation Check (Closing – Opening – Net Change)",
    }

    row_by_field = {}
    for field, label in fields.items():
        row = row_by_label.get(normalize_label(label))
        if row is None:
            raise ValueError(f"Required cash-flow statement row not found: {label}")
        row_by_field[field] = row

    def numeric_value(row, column, description):
        value = ws_cf.cell(row, column).value
        if not isinstance(value, (int, float)):
            raise ValueError(
                f"Expected a numeric cash-flow value for {description} "
                f"at row {row}, column {column}: {value!r}"
            )
        return float(value)

    ytd = {
        field: numeric_value(row, 3, fields[field])
        for field, row in row_by_field.items()
    }

    available_month_columns = {}
    for column in range(4, ws_cf.max_column + 1):
        header = ws_cf.cell(4, column).value
        if isinstance(header, datetime):
            available_month_columns[header.strftime("%b %Y")] = column
    missing_months = [month for month in expected_months if month not in available_month_columns]
    if missing_months:
        raise ValueError(f"Cash-flow statement is missing monthly columns: {', '.join(missing_months)}")
    months = list(expected_months)
    month_columns = [available_month_columns[month] for month in months]

    monthly = {
        field: [
            numeric_value(row, column, f"{fields[field]} ({months[index]})")
            for index, column in enumerate(month_columns)
        ]
        for field, row in row_by_field.items()
    }

    operating_fields = [
        "net_operating_loss", "depreciation_addback", "provision_doubtful_debts",
        "interest_reclassified", "wc_delta_ar", "wc_delta_inventory",
        "wc_delta_prepaid", "wc_delta_undeposited", "wc_delta_employee_advances",
        "wc_delta_ap", "wc_delta_credit_cards", "wc_delta_accrued_expenses",
        "wc_delta_payroll_liabilities",
    ]
    investing_fields = ["net_cfi_capex", "wc_delta_security_deposits"]
    financing_fields = ["interest_paid", "borrowings_net", "equity_proceeds"]

    def validate_period(values, period):
        checks = [
            ("CFO", sum(values[field] for field in operating_fields), values["net_cfo"]),
            ("CFI", sum(values[field] for field in investing_fields), values["net_cfi"]),
            ("CFF", sum(values[field] for field in financing_fields), values["net_cff"]),
            ("Net cash change", values["net_cfo"] + values["net_cfi"] + values["net_cff"], values["net_change_cash"]),
            ("Cash reconciliation", values["opening_cash"] + values["net_change_cash"], values["closing_cash"]),
        ]
        for label, calculated, reported in checks:
            if abs(calculated - reported) > 0.05:
                raise ValueError(
                    f"Cash-flow {label} does not reconcile for {period}: "
                    f"calculated {calculated:.2f}, statement {reported:.2f}"
                )
        if abs(values["reconciliation_check"]) > 0.05:
            raise ValueError(
                f"Cash-flow statement reconciliation row is nonzero for {period}: "
                f"{values['reconciliation_check']:.2f}"
            )

    validate_period(ytd, "YTD")
    for index, month in enumerate(months):
        validate_period({field: values[index] for field, values in monthly.items()}, month)

    title = ws_cf.cell(1, 1).value
    wb_cf.close()
    result = {
        "title": str(title or "Statement of Cash Flows (Indirect Method)"),
        **ytd,
        "months": months,
        "monthly": monthly,
    }
    other_working_capital_fields = [
        "wc_delta_undeposited", "wc_delta_employee_advances",
        "wc_delta_credit_cards", "wc_delta_accrued_expenses",
        "wc_delta_payroll_liabilities",
    ]
    result["wc_delta_other"] = sum(ytd[field] for field in other_working_capital_fields)
    result["monthly"]["wc_delta_other"] = [
        sum(monthly[field][index] for field in other_working_capital_fields)
        for index in range(len(months))
    ]
    return result


def extract_all(excel_path=None, cf_excel_path=None):
    if excel_path is None:
        excel_path = find_latest_workbook(WORKBOOK_DIR)
    if cf_excel_path is None:
        cf_excel_path = find_latest_cf_workbook(WORKBOOK_DIR) or excel_path

    print(f"--> Using primary workbook: {excel_path}")
    print(f"--> Using cash flow workbook: {cf_excel_path}")
    
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    data = {}

    # 1. 007-DOAU data (Monthly & General financial progression)
    ws_data = wb["007-DOAU data"]
    data_row_map = build_sheet_row_map(ws_data)

    # Dynamic month columns detection from row 3
    months = []
    month_cols = {}
    r_rev = data_row_map.get("total revenue", 106)

    for col in range(1, ws_data.max_column + 1):
        val = ws_data.cell(3, col).value
        if isinstance(val, datetime):
            # Kiểm tra xem tháng này có doanh thu > 0 hay không để xác định tháng đã đóng sổ
            rev_val = float(ws_data.cell(r_rev, col).value or 0)
            if rev_val > 0:
                m_str = val.strftime("%b %Y")
                months.append(m_str)
                month_cols[m_str] = col
    
    data["months"] = months
    latest_month = months[-1] if months else "Current"
    prior_month = months[-2] if len(months) >= 2 else latest_month
    data["latest_month"] = latest_month
    data["prior_month"] = prior_month

    # Dynamic row lookup
    r_cogs = data_row_map.get("total cogs", 159)
    r_gp = data_row_map.get("gross profit", 160)
    r_admin = data_row_map.get("total administration expenses", 207)
    r_sales = data_row_map.get("total sales expenses", 219)
    r_opex = data_row_map.get("total expense", 221)
    r_net_op = data_row_map.get("net operating income", 234)
    r_interest = data_row_map.get("interest expense", 229)
    r_dep = data_row_map.get("depreciation expense", 129)
    r_ebitda = data_row_map.get("ebitda", 246)

    monthly_trend = []
    for idx, m in enumerate(months):
        c = month_cols[m]
        rev = float(ws_data.cell(r_rev, c).value or 0)
        cogs = float(ws_data.cell(r_cogs, c).value or 0)
        gp = float(ws_data.cell(r_gp, c).value or 0)
        admin = float(ws_data.cell(r_admin, c).value or 0)
        sales = float(ws_data.cell(r_sales, c).value or 0)
        opex = float(ws_data.cell(r_opex, c).value or 0)
        net_op = float(ws_data.cell(r_net_op, c).value or 0)
        interest = float(ws_data.cell(r_interest, c).value or 0)
        dep = float(ws_data.cell(r_dep, c).value or 0)
        ebitda = float(ws_data.cell(r_ebitda, c).value or 0)
        
        monthly_trend.append({
            "month": m,
            "revenue": rev,
            "cogs": cogs,
            "gross_profit": gp,
            "gm_pct": (gp / rev) if rev != 0 else 0,
            "admin_exp": admin,
            "sales_exp": sales,
            "total_opex": opex,
            "net_operating_income": net_op,
            "interest": interest,
            "depreciation": dep,
            "ebitda": ebitda
        })
    data["monthly_trend"] = monthly_trend

    # 2. Sequential Comparison (Tháng N-1 vs Tháng N)
    c_prior = month_cols[prior_month]
    c_latest = month_cols[latest_month]
    data["sep_vs_oct"] = {
        "prior_month": prior_month,
        "latest_month": latest_month,
        "revenue": {"sep": float(ws_data.cell(r_rev, c_prior).value or 0), "oct": float(ws_data.cell(r_rev, c_latest).value or 0)},
        "cogs": {"sep": float(ws_data.cell(r_cogs, c_prior).value or 0), "oct": float(ws_data.cell(r_cogs, c_latest).value or 0)},
        "gross_profit": {"sep": float(ws_data.cell(r_gp, c_prior).value or 0), "oct": float(ws_data.cell(r_gp, c_latest).value or 0)},
        "admin_exp": {"sep": float(ws_data.cell(r_admin, c_prior).value or 0), "oct": float(ws_data.cell(r_admin, c_latest).value or 0)},
        "sales_exp": {"sep": float(ws_data.cell(r_sales, c_prior).value or 0), "oct": float(ws_data.cell(r_sales, c_latest).value or 0)},
        "total_opex": {"sep": float(ws_data.cell(r_opex, c_prior).value or 0), "oct": float(ws_data.cell(r_opex, c_latest).value or 0)},
        "net_operating_income": {"sep": float(ws_data.cell(r_net_op, c_prior).value or 0), "oct": float(ws_data.cell(r_net_op, c_latest).value or 0)},
        "other_income": {"sep": float(ws_data.cell(data_row_map.get("other income", 227), c_prior).value or 0), "oct": float(ws_data.cell(data_row_map.get("other income", 227), c_latest).value or 0)},
        "other_expense": {"sep": float(ws_data.cell(data_row_map.get("other expense", 232), c_prior).value or 0), "oct": float(ws_data.cell(data_row_map.get("other expense", 232), c_latest).value or 0)},
        "ebitda": {"sep": float(ws_data.cell(r_ebitda, c_prior).value or 0), "oct": float(ws_data.cell(r_ebitda, c_latest).value or 0)},
    }

    # 3. PL YTD sheet
    ytd_sheet_name = [s for s in wb.sheetnames if "PL YTD" in s]
    ws_ytd = wb[ytd_sheet_name[0]] if ytd_sheet_name else wb["PL YTD Aug 26"]
    ytd_row_map = build_sheet_row_map(ws_ytd)

    ry_rev = ytd_row_map.get("total revenue", 14)
    ry_cogs = ytd_row_map.get("total cogs", 52)
    ry_gp = ytd_row_map.get("gross profit", 53)
    ry_admin = ytd_row_map.get("total administration expenses", 96)
    ry_sales = ytd_row_map.get("total sales expenses", 106)
    ry_opex = ytd_row_map.get("total expense", 107)
    ry_noi = ytd_row_map.get("net ordinary income", 108)

    data["ytd_summary"] = {
        "revenue_ytd26": float(ws_ytd.cell(ry_rev, 2).value or 0),
        "revenue_ytd25": float(ws_ytd.cell(ry_rev, 3).value or 0),
        "revenue_chg": float(ws_ytd.cell(ry_rev, 4).value or 0),
        "revenue_chg_pct": float(ws_ytd.cell(ry_rev, 5).value or 0),
        "sales_ytd26": float(ws_ytd.cell(ytd_row_map.get("sales", 12), 2).value or 0),
        "sales_ytd25": float(ws_ytd.cell(ytd_row_map.get("sales", 12), 3).value or 0),
        "custom_proc_ytd26": float(ws_ytd.cell(ytd_row_map.get("total custom processing", 9), 2).value or 0),
        "custom_proc_ytd25": float(ws_ytd.cell(ytd_row_map.get("total custom processing", 9), 3).value or 0),
        "discounts_ytd26": float(ws_ytd.cell(ytd_row_map.get("discounts allowed", 10), 2).value or 0),
        "discounts_ytd25": float(ws_ytd.cell(ytd_row_map.get("discounts allowed", 10), 3).value or 0),
        "other_rev_ytd26": float(ws_ytd.cell(ytd_row_map.get("other revenue", 11), 2).value or 0),
        "other_rev_ytd25": float(ws_ytd.cell(ytd_row_map.get("other revenue", 11), 3).value or 0),
        "materials_cogs_ytd26": float(ws_ytd.cell(17, 2).value or 0),
        "materials_cogs_ytd25": float(ws_ytd.cell(17, 3).value or 0),
        "cogs_ytd26": float(ws_ytd.cell(ry_cogs, 2).value or 0),
        "cogs_ytd25": float(ws_ytd.cell(ry_cogs, 3).value or 0),
        "gross_profit_ytd26": float(ws_ytd.cell(ry_gp, 2).value or 0),
        "gross_profit_ytd25": float(ws_ytd.cell(ry_gp, 3).value or 0),
        "direct_labor_ytd26": float(ws_ytd.cell(ytd_row_map.get("total direct labor", 23), 2).value or 0),
        "direct_labor_ytd25": float(ws_ytd.cell(ytd_row_map.get("total direct labor", 23), 3).value or 0),
        "factory_oh_ytd26": float(ws_ytd.cell(ytd_row_map.get("total factory overhead", 51), 2).value or 0),
        "factory_oh_ytd25": float(ws_ytd.cell(ytd_row_map.get("total factory overhead", 51), 3).value or 0),
        "admin_exp_ytd26": float(ws_ytd.cell(ry_admin, 2).value or 0),
        "admin_exp_ytd25": float(ws_ytd.cell(ry_admin, 3).value or 0),
        "sales_exp_ytd26": float(ws_ytd.cell(ry_sales, 2).value or 0),
        "sales_exp_ytd25": float(ws_ytd.cell(ry_sales, 3).value or 0),
        "total_opex_ytd26": float(ws_ytd.cell(ry_opex, 2).value or 0),
        "total_opex_ytd25": float(ws_ytd.cell(ry_opex, 3).value or 0),
        "net_ordinary_income_ytd26": float(ws_ytd.cell(ry_noi, 2).value or 0),
        "net_ordinary_income_ytd25": float(ws_ytd.cell(ry_noi, 3).value or 0),
        "interest_exp_ytd26": float(ws_ytd.cell(115, 2).value or 0),
        "interest_exp_ytd25": float(ws_ytd.cell(115, 3).value or 0),
        "net_income_ytd26": float(ws_ytd.cell(ytd_row_map.get("net income", 118), 2).value or 0),
        "net_income_ytd25": float(ws_ytd.cell(ytd_row_map.get("net income", 118), 3).value or 0),
    }

    # 4. PL Sheet (Detailed periodic P&L - Col 12 'After')
    ws_pl = wb["PL"]
    pl_row_map = build_sheet_row_map(ws_pl)
    data["pl_oct"] = {
        "revenue_oct": float(ws_pl.cell(pl_row_map.get("total revenue", 14), 12).value or 0),
        "sales_oct": float(ws_pl.cell(pl_row_map.get("sales", 12), 12).value or 0),
        "custom_proc_oct": float(ws_pl.cell(pl_row_map.get("total custom processing", 9), 12).value or 0),
        "cogs_oct": float(ws_pl.cell(pl_row_map.get("total cogs", 44), 12).value or 0),
        "direct_labor_oct": float(ws_pl.cell(pl_row_map.get("total direct labor", 22), 12).value or 0),
        "factory_oh_oct": float(ws_pl.cell(pl_row_map.get("total factory overhead", 43), 12).value or 0),
        "gross_profit_oct": float(ws_pl.cell(pl_row_map.get("gross profit", 45), 12).value or 0),
        "admin_exp_oct": float(ws_pl.cell(pl_row_map.get("total administration expenses", 78), 12).value or 0),
        "sales_exp_oct": float(ws_pl.cell(pl_row_map.get("total sales expenses", 87), 12).value or 0),
        "total_opex_oct": float(ws_pl.cell(pl_row_map.get("total expense", 88), 12).value or 0),
        "net_ordinary_income_oct": float(ws_pl.cell(pl_row_map.get("net ordinary income", 89), 12).value or 0),
        "interest_oct": float(ws_pl.cell(pl_row_map.get("interest expense", 95), 12).value or 0),
        "net_other_income_oct": float(ws_pl.cell(pl_row_map.get("net other income", 97), 12).value or 0),
        "net_income_oct": float(ws_pl.cell(pl_row_map.get("net income", 98), 12).value or 0),
    }

    # 5. Adjusted EBITDA Schedule (from sheet CF)
    ws_cf = wb["CF"]
    data["ebitda_schedule"] = {
        "title": "Adjusted EBITDA Management Schedule",
        "ytd": {
            "depreciation": float(ws_cf.cell(10, 3).value or 0),
            "interest": float(ws_cf.cell(12, 3).value or 0),
            "ebitda": float(ws_cf.cell(14, 3).value or 0),
            "consulting_fee": float(ws_cf.cell(17, 3).value or 0),
            "bonus_vinh": float(ws_cf.cell(18, 3).value or 0),
            "loyalty_victor": float(ws_cf.cell(19, 3).value or 0),
            "rent_cliveden": float(ws_cf.cell(20, 3).value or 0),
            "total_addbacks": float(ws_cf.cell(21, 3).value or 0),
            "adjusted_ebitda": float(ws_cf.cell(23, 3).value or 0)
        },
        "oct": {
            "depreciation": float(ws_cf.cell(10, 13).value or 0),
            "interest": float(ws_cf.cell(12, 13).value or 0),
            "ebitda": float(ws_cf.cell(14, 13).value or 0),
            "consulting_fee": 0,
            "bonus_vinh": 0,
            "loyalty_victor": float(ws_cf.cell(19, 13).value or 0),
            "rent_cliveden": float(ws_cf.cell(20, 13).value or 0),
            "total_addbacks": float(ws_cf.cell(21, 13).value or 0),
            "adjusted_ebitda": float(ws_cf.cell(23, 13).value or 0)
        },
        "operational_ebitda": {
            "oct": float(ws_data.cell(r_ebitda, c_latest).value or 0),
            "ytd": sum(float(ws_data.cell(r_ebitda, month_cols[m]).value or 0) for m in months)
        }
    }

    # 6. BS Sheet (As of latest period - Col 11 'After')
    ws_bs = wb["BS"]
    bs_row_map = build_sheet_row_map(ws_bs)
    data["balance_sheet"] = {
        "as_of": f"{latest_month}",
        "cash_and_equiv": float(ws_bs.cell(bs_row_map.get("total checking/savings", 10), 11).value or 0),
        "ar_gross": float(ws_bs.cell(14, 11).value or 0),
        "ar_allowance": float(ws_bs.cell(bs_row_map.get("allowance for doubtful debts", 13), 11).value or 0),
        "ar_net": float(ws_bs.cell(bs_row_map.get("total accounts receivable", 15), 11).value or 0),
        "inventory": float(ws_bs.cell(bs_row_map.get("total inventory asset", 22), 11).value or 0),
        "inventory_clearing": float(ws_bs.cell(bs_row_map.get("inventory clearing", 19), 11).value or 0),
        "inventory_wip": float(ws_bs.cell(bs_row_map.get("work-in-process", 20), 11).value or 0),
        "inventory_other": float(ws_bs.cell(bs_row_map.get("inventory asset - other", 21), 11).value or 0),
        "prepaid": float(ws_bs.cell(bs_row_map.get("pre-paid", 23), 11).value or 0),
        "undeposited_funds": float(ws_bs.cell(bs_row_map.get("undeposited funds", 24), 11).value or 0),
        "total_current_assets": float(ws_bs.cell(bs_row_map.get("total current assets", 26), 11).value or 0),
        
        "fixed_assets_cip": float(ws_bs.cell(bs_row_map.get("construction in progress", 36), 11).value or 0),
        "fixed_assets_prod_equip": float(ws_bs.cell(bs_row_map.get("production equipment", 39), 11).value or 0),
        "fixed_assets_automation": float(ws_bs.cell(bs_row_map.get("automation", 32), 11).value or 0),
        "fixed_assets_building_imp": float(ws_bs.cell(34, 11).value or 0) + float(ws_bs.cell(33, 11).value or 0),
        "fixed_assets_auto": float(ws_bs.cell(bs_row_map.get("auto", 31), 11).value or 0),
        "fixed_assets_furniture_equipment": float(ws_bs.cell(bs_row_map.get("furniture and equipment", 37), 11).value or 0),
        "fixed_assets_office_computer": float(ws_bs.cell(35, 11).value or 0) + float(ws_bs.cell(38, 11).value or 0),
        "accum_depreciation": float(ws_bs.cell(30, 11).value or 0) + float(ws_bs.cell(28, 11).value or 0) + float(ws_bs.cell(29, 11).value or 0),
        "total_fixed_assets": float(ws_bs.cell(bs_row_map.get("total fixed assets", 40), 11).value or 0),
        "total_assets": float(ws_bs.cell(bs_row_map.get("total assets", 45), 11).value or 0),
        
        "accounts_payable": float(ws_bs.cell(bs_row_map.get("total accounts payable", 51), 11).value or 0),
        "credit_cards": float(ws_bs.cell(bs_row_map.get("total credit cards", 57), 11).value or 0),
        "accrued_expenses": float(ws_bs.cell(bs_row_map.get("accrued expenses", 59), 11).value or 0),
        "loan_dan_d_pistachio": float(ws_bs.cell(64, 11).value or 0),
        "payroll_liabilities": float(ws_bs.cell(bs_row_map.get("total payroll liabilities", 67), 11).value or 0),
        "total_current_liabilities": float(ws_bs.cell(bs_row_map.get("total current liabilities", 69), 11).value or 0),
        
        "lt_loans": {
            "east_west_1": float(ws_bs.cell(71, 11).value or 0),
            "east_west_2": float(ws_bs.cell(72, 11).value or 0),
            "dan_d_foods_ltd": float(ws_bs.cell(73, 11).value or 0),
            "danway": float(ws_bs.cell(74, 11).value or 0),
            "ddp_llc": float(ws_bs.cell(75, 11).value or 0),
            "horseshoe": float(ws_bs.cell(76, 11).value or 0),
        },
        "total_lt_liabilities": float(ws_bs.cell(bs_row_map.get("total long term liabilities", 77), 11).value or 0),
        "total_liabilities": float(ws_bs.cell(bs_row_map.get("total liabilities", 78), 11).value or 0),
        
        "capital_stock": float(ws_bs.cell(bs_row_map.get("capital stock", 80), 11).value or 0),
        "members_equity": float(ws_bs.cell(bs_row_map.get("members equity", 81), 11).value or 0),
        "retained_earnings": float(ws_bs.cell(bs_row_map.get("retained earnings", 82), 11).value or 0),
        "net_income_bs": float(ws_bs.cell(bs_row_map.get("net income", 83), 11).value or 0),
        "total_equity": float(ws_bs.cell(bs_row_map.get("total equity", 84), 11).value or 0),
        "total_liabilities_and_equity": float(ws_bs.cell(bs_row_map.get("total liabilities & equity", 85), 11).value or 0)
    }

    # 7. AR Aging Sheet
    ws_ar = wb["AR"]
    ar_rows = []
    tot_row_ar = 60
    for r in range(2, ws_ar.max_row + 1):
        name = ws_ar.cell(r, 1).value
        if not name: continue
        name_str = str(name).strip()
        if name_str.upper() == "TOTAL":
            tot_row_ar = r
            break
        if "total" in name_str.lower():
            continue
        curr = float(ws_ar.cell(r, 2).value or 0)
        d1_30 = float(ws_ar.cell(r, 3).value or 0)
        d31_60 = float(ws_ar.cell(r, 4).value or 0)
        d61_90 = float(ws_ar.cell(r, 5).value or 0)
        d_over90 = float(ws_ar.cell(r, 7).value or 0)
        tot = float(ws_ar.cell(r, 8).value or 0)
        nature = ws_ar.cell(r, 14).value or ("Interco" if "DOF" in name_str or "Dan" in name_str else "3rd Party")
        
        if tot != 0 or curr != 0 or d_over90 != 0:
            ar_rows.append({
                "name": name_str,
                "current": curr,
                "d1_30": d1_30,
                "d31_60": d31_60,
                "d61_90": d61_90,
                "over90": d_over90,
                "total": tot,
                "nature": nature
            })
    ar_rows.sort(key=lambda x: x["total"], reverse=True)
    ar_3rd = {"current": 0.0, "d1_30": 0.0, "d31_60": 0.0, "d61_90": 0.0, "over90": 0.0, "total": 0.0}
    ar_ico = {"current": 0.0, "d1_30": 0.0, "d31_60": 0.0, "d61_90": 0.0, "over90": 0.0, "total": 0.0}
    for row in ar_rows:
        target = ar_ico if "interco" in str(row.get("nature", "")).lower() else ar_3rd
        for k in ("current", "d1_30", "d31_60", "d61_90", "over90", "total"):
            target[k] += row[k]
    for bucket_dict in (ar_3rd, ar_ico):
        tot_b = bucket_dict["total"] or 1.0
        for k in ("current", "d1_30", "d31_60", "d61_90", "over90"):
            bucket_dict[f"{k}_pct"] = bucket_dict[k] / tot_b

    ar_3rd_rows = [r for r in ar_rows if "interco" not in str(r.get("nature", "")).lower()]
    ar_3rd_tot = ar_3rd["total"] or 1.0
    top_ar_3rd = [
        {
            "name": r["name"],
            "total": r["total"],
            "prime": r["current"] + r["d1_30"],
            "over90": r["over90"],
            "share_pct": r["total"] / ar_3rd_tot,
        }
        for r in ar_3rd_rows[:7]
    ]

    data["ar_aging"] = {
        "rows": ar_rows,
        "third_party_buckets": ar_3rd,
        "interco_buckets": ar_ico,
        "top_third_party": top_ar_3rd,
        "totals": {
            "current": float(ws_ar.cell(tot_row_ar, 2).value or 0),
            "d1_30": float(ws_ar.cell(tot_row_ar, 3).value or 0),
            "d31_60": float(ws_ar.cell(tot_row_ar, 4).value or 0),
            "d61_90": float(ws_ar.cell(tot_row_ar, 5).value or 0),
            "over90": float(ws_ar.cell(tot_row_ar, 7).value or 0),
            "total": float(ws_ar.cell(tot_row_ar, 8).value or 0),
            "intercompany": float(ws_ar.cell(tot_row_ar + 2, 8).value or 0),
            "third_party": float(ws_ar.cell(tot_row_ar + 3, 8).value or 0),
        }
    }

    # 8. AP Aging Sheet
    ws_ap = wb["AP"]
    ap_rows = []
    tot_row_ap = 89
    for r in range(2, ws_ap.max_row + 1):
        name = ws_ap.cell(r, 1).value
        if not name: continue
        name_str = str(name).strip()
        if name_str.upper() == "TOTAL":
            tot_row_ap = r
            break
        if "total" in name_str.lower():
            continue
        curr = float(ws_ap.cell(r, 2).value or 0)
        d1_30 = float(ws_ap.cell(r, 4).value or 0)
        d31_60 = float(ws_ap.cell(r, 6).value or 0)
        d61_90 = float(ws_ap.cell(r, 8).value or 0)
        d_over90 = float(ws_ap.cell(r, 10).value or 0)
        tot = float(ws_ap.cell(r, 12).value or 0)
        kind = ws_ap.cell(r, 13).value or ("Advance to supplier" if tot < 0 else "3rd Party")
        
        if tot != 0 or curr != 0:
            ap_rows.append({
                "name": name_str,
                "current": curr,
                "d1_30": d1_30,
                "d31_60": d31_60,
                "d61_90": d61_90,
                "over90": d_over90,
                "total": tot,
                "kind": kind
            })
    ap_rows.sort(key=lambda x: x["total"], reverse=True)
    ap_3rd = {"current": 0.0, "d1_30": 0.0, "d31_60": 0.0, "d61_90": 0.0, "over90": 0.0, "total": 0.0}
    ap_ico = {"current": 0.0, "d1_30": 0.0, "d31_60": 0.0, "d61_90": 0.0, "over90": 0.0, "total": 0.0}
    ap_adv = {"current": 0.0, "d1_30": 0.0, "d31_60": 0.0, "d61_90": 0.0, "over90": 0.0, "total": 0.0}
    for row in ap_rows:
        kind_l = str(row.get("kind", "")).lower()
        if "interco" in kind_l:
            target = ap_ico
        elif "advance" in kind_l:
            target = ap_adv
        else:
            target = ap_3rd
        for k in ("current", "d1_30", "d31_60", "d61_90", "over90", "total"):
            target[k] += row[k]
    for bucket_dict in (ap_3rd, ap_ico):
        tot_b = bucket_dict["total"] or 1.0
        for k in ("current", "d1_30", "d31_60", "d61_90", "over90"):
            bucket_dict[f"{k}_pct"] = bucket_dict[k] / tot_b

    ap_3rd_rows = [
        r for r in ap_rows
        if "interco" not in str(r.get("kind", "")).lower()
        and "advance" not in str(r.get("kind", "")).lower()
        and r["total"] > 0
    ]
    ap_3rd_tot = ap_3rd["total"] or 1.0
    top_ap_3rd = [
        {
            "name": r["name"],
            "total": r["total"],
            "current": r["current"],
            "over90": r["over90"],
            "share_pct": r["total"] / ap_3rd_tot,
        }
        for r in ap_3rd_rows[:7]
    ]

    data["ap_aging"] = {
        "rows": ap_rows,
        "third_party_buckets": ap_3rd,
        "interco_buckets": ap_ico,
        "advances_buckets": ap_adv,
        "top_third_party": top_ap_3rd,
        "totals": {
            "current": float(ws_ap.cell(tot_row_ap, 2).value or 0),
            "d1_30": float(ws_ap.cell(tot_row_ap, 4).value or 0),
            "d31_60": float(ws_ap.cell(tot_row_ap, 6).value or 0),
            "d61_90": float(ws_ap.cell(tot_row_ap, 8).value or 0),
            "over90": float(ws_ap.cell(tot_row_ap, 10).value or 0),
            "total": float(ws_ap.cell(tot_row_ap, 12).value or 0),
            "advance_to_supplier": float(ws_ap.cell(tot_row_ap + 4, 12).value or 0),
            "intercompany": float(ws_ap.cell(tot_row_ap + 5, 12).value or 0),
            "payable_to_3rd": float(ws_ap.cell(tot_row_ap + 6, 12).value or 0),
        }
    }

    # 9. Top Customers (from 'Sales by cust' sheet)
    ws_cust = wb["Sales by cust"]
    cust_dict = defaultdict(lambda: {"sales": 0.0, "cost": 0.0, "gp": 0.0})
    for r in range(2, ws_cust.max_row + 1):
        c_name = ws_cust.cell(r, 1).value
        if not c_name: continue
        amt = float(ws_cust.cell(r, 11).value or 0)
        cost = float(ws_cust.cell(r, 13).value or 0)
        gp = float(ws_cust.cell(r, 14).value or 0)
        cust_dict[str(c_name).strip()]["sales"] += amt
        cust_dict[str(c_name).strip()]["cost"] += cost
        cust_dict[str(c_name).strip()]["gp"] += gp

    top_customers = []
    total_sales_all_cust = sum(v["sales"] for v in cust_dict.values())
    for name, v in cust_dict.items():
        gm = (v["gp"] / v["sales"]) if v["sales"] != 0 else 0
        share = (v["sales"] / total_sales_all_cust) if total_sales_all_cust != 0 else 0
        top_customers.append({
            "name": name,
            "sales": v["sales"],
            "cost": v["cost"],
            "gp": v["gp"],
            "gm_pct": gm,
            "share_pct": share
        })
    top_customers.sort(key=lambda x: x["sales"], reverse=True)
    data["top_customers"] = top_customers
    data["total_sales_cust"] = total_sales_all_cust

    # 10. Top Items (from 'GP' and 'Sales by cust' sheet)
    ws_gp = wb["GP"]
    item_sales = defaultdict(lambda: {"sales": 0.0, "cogs": 0.0})
    for r in range(2, ws_gp.max_row + 1):
        item = ws_gp.cell(r, 5).value
        acct = ws_gp.cell(r, 6).value
        debit = float(ws_gp.cell(r, 8).value or 0)
        credit = float(ws_gp.cell(r, 9).value or 0)
        if not item: continue
        item_str = str(item).strip()
        if acct == "Sales":
            item_sales[item_str]["sales"] += (credit - debit)
        elif acct == "Cost of Goods Sold":
            item_sales[item_str]["cogs"] += (debit - credit)

    top_items = []
    total_item_sales = sum(v["sales"] for v in item_sales.values())
    for name, v in item_sales.items():
        gp = v["sales"] - v["cogs"]
        gm = (gp / v["sales"]) if v["sales"] != 0 else 0
        share = (v["sales"] / total_item_sales) if total_item_sales != 0 else 0
        top_items.append({
            "name": name,
            "sales": v["sales"],
            "cogs": v["cogs"],
            "gp": gp,
            "gm_pct": gm,
            "share_pct": share
        })
    top_items.sort(key=lambda x: x["sales"], reverse=True)
    data["top_items"] = top_items
    data["total_item_sales"] = total_item_sales

    # 11. Inventory Analysis (from 'INV' sheet)
    ws_inv = wb["INV"]
    inventory_skus = []
    sku_pattern = re.compile(r"^[A-Za-z0-9_-]+\s*\(")
    for r in range(2, ws_inv.max_row + 1):
        item = ws_inv.cell(r, 5).value
        asset_value = ws_inv.cell(r, 9).value
        if not item or not sku_pattern.match(str(item).strip()):
            continue
        if not isinstance(asset_value, (int, float)):
            raise ValueError(f"Inventory SKU at row {r} has a non-numeric asset value: {asset_value!r}")
        inventory_skus.append({
            "name": str(item).strip(),
            "asset_value": float(asset_value),
        })

    inventory_sku_total = sum(item["asset_value"] for item in inventory_skus)
    inventory_sheet_total = float(ws_inv.cell(538, 9).value or 0)
    if abs(inventory_sku_total - inventory_sheet_total) > 0.05:
        raise ValueError(
            f"Inventory SKU details do not reconcile to INV sheet total: "
            f"{inventory_sku_total:.2f} vs {inventory_sheet_total:.2f}"
        )

    data["inventory_skus"] = inventory_skus
    data["inventory_sku_total"] = inventory_sku_total

    # Section totals
    data["inventory_breakdown"] = {
        "raw_nuts": float(ws_inv.cell(462, 9).value or 0),
        "raw_ingredients": float(ws_inv.cell(425, 9).value or 0),
        "raw_fruits": float(ws_inv.cell(378, 9).value or 0),
        "packaging": sum(float(ws_inv.cell(r, 9).value or 0) for r in [64, 99, 210, 217, 274, 303, 339, 353, 362]),
        "total_inventory_raw": float(ws_inv.cell(473, 9).value or 0),
        "finished_goods_bulk": float(ws_inv.cell(506, 9).value or 0),
        "finished_goods_pack": float(ws_inv.cell(535, 9).value or 0),
        "total_assembly": float(ws_inv.cell(536, 9).value or 0),
        "total_inventory_asset_value": float(ws_inv.cell(538, 9).value or 0),
        "bs_total_inventory": float(ws_bs.cell(bs_row_map.get("total inventory asset", 22), 11).value or 0)
    }

    # 12. Cash-flow Statement
    data["cash_flow"] = parse_cash_flow_statement(cf_excel_path, months)

    # 12b. 2025 BS/Inventory, 2025 Pivot Customers, and 2026 Monthly CF (CFO/CFI/CFF)
    wb_cf_extra = openpyxl.load_workbook(cf_excel_path, data_only=True, read_only=True)
    cf_monthly_2026 = []
    if "CF" in wb_cf_extra.sheetnames:
        ws_cf_m = wb_cf_extra["CF"]
        cfo_row = cfi_row = cff_row = None
        for r in ws_cf_m.iter_rows(min_row=1, max_row=60, values_only=True):
            lbl = str(r[0] or "").lower()
            if "net cash from operating" in lbl:
                cfo_row = r
            elif "net cash from investing" in lbl:
                cfi_row = r
            elif "net cash from financing" in lbl:
                cff_row = r
        for idx_m, m_lbl in enumerate(months):
            col_i = 3 + idx_m
            cf_monthly_2026.append({
                "month": m_lbl,
                "cfo": float(cfo_row[col_i] or 0) if cfo_row and col_i < len(cfo_row) else 0.0,
                "cfi": float(cfi_row[col_i] or 0) if cfi_row and col_i < len(cfi_row) else 0.0,
                "cff": float(cff_row[col_i] or 0) if cff_row and col_i < len(cff_row) else 0.0,
            })
    data["cf_monthly_2026"] = cf_monthly_2026

    bs_2025_oct = {}
    inv_trend_2025 = []
    if "DOAU 2025" in wb_cf_extra.sheetnames:
        ws_25 = wb_cf_extra["DOAU 2025"]
        rows_25 = {r_idx: r for r_idx, r in enumerate(ws_25.iter_rows(min_row=1, max_row=30, values_only=True), 1)}
        r_cash = rows_25.get(11, ())
        r_ar = rows_25.get(15, ())
        r_inv = rows_25.get(20, ())
        r_ca = rows_25.get(24, ())
        bs_2025_oct = {
            "cash": float(r_cash[15] or 0) if len(r_cash) > 15 else 0.0,
            "ar": float(r_ar[15] or 0) if len(r_ar) > 15 else 0.0,
            "inventory": float(r_inv[15] or 0) if len(r_inv) > 15 else 0.0,
            "total_current_assets": float(r_ca[15] or 0) if len(r_ca) > 15 else 0.0,
        }
        m25_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct"]
        for i_m, mn in enumerate(m25_names):
            c_i = 6 + i_m
            inv_trend_2025.append({
                "month": f"{mn} 2025",
                "inventory": float(r_inv[c_i] or 0) if len(r_inv) > c_i else 0.0,
            })
    data["bs_2025_oct"] = bs_2025_oct
    data["inv_trend_2025"] = inv_trend_2025

    customers_2025_pivot = []
    if "Pivot " in wb_cf_extra.sheetnames:
        ws_piv = wb_cf_extra["Pivot "]
        for r in ws_piv.iter_rows(min_row=4, max_row=25, values_only=True):
            name = str(r[0] or "").strip()
            if not name or name.lower() == "grand total":
                continue
            customers_2025_pivot.append({
                "name": name,
                "revenue": float(r[1] or 0),
                "share": float(r[2] or 0),
            })
    data["customers_2025_pivot"] = customers_2025_pivot
    wb_cf_extra.close()

    # 13. HR Report & Payroll Data
    data["hr_payroll"] = {
        "monthly_oct": {
            "direct_labor": float(ws_pl.cell(pl_row_map.get("total direct labor", 22), 12).value or 0),
            "direct_labor_base": float(ws_pl.cell(21, 12).value or 0),
            "direct_labor_taxes": float(ws_pl.cell(19, 12).value or 0),
            "production_payroll": float(ws_pl.cell(35, 12).value or 0),
            "admin_payroll": float(ws_pl.cell(72, 12).value or 0),
            "payroll_processing_fees": float(ws_pl.cell(69, 12).value or 0),
            "total_labor_oct": float(ws_pl.cell(22, 12).value or 0) + float(ws_pl.cell(35, 12).value or 0) + float(ws_pl.cell(72, 12).value or 0)
        },
        "ytd": {
            "direct_labor": float(ws_ytd.cell(ytd_row_map.get("total direct labor", 23), 2).value or 0),
            "direct_labor_prior": float(ws_ytd.cell(ytd_row_map.get("total direct labor", 23), 3).value or 0),
            "production_payroll": float(ws_ytd.cell(41, 2).value or 0),
            "production_payroll_prior": float(ws_ytd.cell(41, 3).value or 0),
            "admin_payroll": float(ws_ytd.cell(87, 2).value or 0),
            "admin_payroll_prior": float(ws_ytd.cell(87, 3).value or 0),
            "payroll_processing_fees": float(ws_ytd.cell(83, 2).value or 0),
            "payroll_processing_fees_prior": float(ws_ytd.cell(83, 3).value or 0),
            "total_labor_ytd26": float(ws_ytd.cell(ytd_row_map.get("total direct labor", 23), 2).value or 0) + float(ws_ytd.cell(41, 2).value or 0) + float(ws_ytd.cell(87, 2).value or 0),
            "total_labor_ytd25": float(ws_ytd.cell(ytd_row_map.get("total direct labor", 23), 3).value or 0) + float(ws_ytd.cell(41, 3).value or 0) + float(ws_ytd.cell(87, 3).value or 0),
        }
    }

    monthly_revenue_total = sum(item["revenue"] for item in monthly_trend)
    require_reconciles(
        "Monthly revenue total vs YTD P&L revenue",
        monthly_revenue_total,
        data["ytd_summary"]["revenue_ytd26"],
    )
    require_reconciles(
        "YTD gross profit vs revenue less COGS",
        data["ytd_summary"]["revenue_ytd26"] - data["ytd_summary"]["cogs_ytd26"],
        data["ytd_summary"]["gross_profit_ytd26"],
    )
    require_reconciles(
        "Balance Sheet assets vs liabilities and equity",
        data["balance_sheet"]["total_assets"],
        data["balance_sheet"]["total_liabilities_and_equity"],
    )
    require_reconciles(
        "AR aging total vs Balance Sheet net AR",
        data["ar_aging"]["totals"]["total"],
        data["balance_sheet"]["ar_net"],
    )
    require_reconciles(
        "AP aging total vs Balance Sheet accounts payable",
        data["ap_aging"]["totals"]["total"],
        data["balance_sheet"]["accounts_payable"],
    )

    data["report_metadata"] = {
        "reporting_period": months[-1],
        "monthly_source": {
            "workbook": os.path.basename(excel_path),
            "sheet": "007-DOAU data",
        },
        "ytd_source": {
            "workbook": os.path.basename(excel_path),
            "sheet": ytd_sheet_name[0] if ytd_sheet_name else "PL YTD Aug 26",
        },
        "balance_sheet_source": {
            "workbook": os.path.basename(excel_path),
            "sheet": "BS",
        },
        "cash_flow_source": {
            "workbook": os.path.basename(cf_excel_path),
            "sheet": "CF",
        },
    }
    data["data_quality"] = {
        "monthly_revenue_total": monthly_revenue_total,
        "monthly_revenue_ytd_difference": (
            monthly_revenue_total - data["ytd_summary"]["revenue_ytd26"]
        ),
        "monthly_gross_profit_total": sum(
            item["gross_profit"] for item in monthly_trend
        ),
        "ytd_gross_profit": data["ytd_summary"]["gross_profit_ytd26"],
        "monthly_ytd_gross_profit_difference": (
            sum(item["gross_profit"] for item in monthly_trend)
            - data["ytd_summary"]["gross_profit_ytd26"]
        ),
        "balance_sheet_difference": (
            data["balance_sheet"]["total_assets"]
            - data["balance_sheet"]["total_liabilities_and_equity"]
        ),
        "ar_aging_bs_net_difference": (
            data["ar_aging"]["totals"]["total"]
            - data["balance_sheet"]["ar_net"]
        ),
        "ap_aging_bs_difference": (
            data["ap_aging"]["totals"]["total"]
            - data["balance_sheet"]["accounts_payable"]
        ),
        "inventory_bs_difference": (
            data["inventory_breakdown"]["bs_total_inventory"]
            - data["inventory_sku_total"]
        ),
        "prior_year_monthly_comparison_available": False,
        "headcount_data_available": False,
    }

    def extract_opex_deep_dive(ws_data, data_row_map, ws_ytd, ytd_row_map, cf_excel_path, monthly_trend, c_latest):
        """Extract 12-month 2025 vs 2026 Admin & Sales Expense series, Oct YoY, and top cost drivers."""
        series_2026 = [
            {
                "month": item["month"],
                "admin_exp": item["admin_exp"],
                "sales_exp": item["sales_exp"],
                "total_opex": item["total_opex"],
            }
            for item in monthly_trend
        ]

        series_2025 = []
        wb_25 = openpyxl.load_workbook(cf_excel_path, data_only=True, read_only=True)
        ws_25 = wb_25["DOAU 2025"] if "DOAU 2025" in wb_25.sheetnames else None
        row_map_25 = {}
        col_oct25 = None
        if ws_25 is not None:
            row_map_25 = build_sheet_row_map(ws_25)
            r25_admin = row_map_25.get("total administration expenses", 204)
            r25_sales = row_map_25.get("total sales expenses", 216)
            r25_opex = row_map_25.get("total expense", 218)
            for c in range(1, ws_25.max_column + 1):
                val = ws_25.cell(3, c).value
                if isinstance(val, datetime) and val.year == 2025:
                    adm = float(ws_25.cell(r25_admin, c).value or 0)
                    sal = float(ws_25.cell(r25_sales, c).value or 0)
                    opx = float(ws_25.cell(r25_opex, c).value or 0)
                    series_2025.append({
                        "month": val.strftime("%b %Y"),
                        "admin_exp": adm,
                        "sales_exp": sal,
                        "total_opex": opx,
                    })
                    if val.month == 10:
                        col_oct25 = c

        oct_25_admin = series_2025[9]["admin_exp"] if len(series_2025) >= 10 else 0.0
        oct_25_sales = series_2025[9]["sales_exp"] if len(series_2025) >= 10 else 0.0
        oct_26_admin = series_2026[-1]["admin_exp"] if series_2026 else 0.0
        oct_26_sales = series_2026[-1]["sales_exp"] if series_2026 else 0.0

        def _item_row(category, label, fallback_26, fallback_25, fallback_ytd):
            key = normalize_label(label)
            r26 = data_row_map.get(key, fallback_26)
            v26 = float(ws_data.cell(r26, c_latest).value or 0)
            v25 = 0.0
            if ws_25 is not None and col_oct25 is not None:
                r25 = row_map_25.get(key, fallback_25)
                v25 = float(ws_25.cell(r25, col_oct25).value or 0)
            ry = ytd_row_map.get(key, fallback_ytd)
            ytd26 = float(ws_ytd.cell(ry, 2).value or 0)
            ytd25 = float(ws_ytd.cell(ry, 3).value or 0)
            return {
                "category": category,
                "label": label,
                "oct25": v25,
                "oct26": v26,
                "yoy_pct": ((v26 - v25) / v25) if v25 else 0.0,
                "ytd25": ytd25,
                "ytd26": ytd26,
            }

        line_items = [
            _item_row("Admin", "Total Payroll Expenses", 197, 194, 89),
            _item_row("Admin", "Storage Expense", 203, 200, 94),
            _item_row("Admin", "Bad Debts Expense", 170, 167, 63),
            _item_row("Admin", "Computer and Internet Expenses", 174, 171, 67),
            _item_row("Admin", "Total Insurance Expense", 183, 180, 76),
            _item_row("Admin", "Business Tax", 173, 170, 66),
            _item_row("Admin", "Office Expenses", 188, 185, 81),
            _item_row("Sales", "Domestic Shipping & Handling", 210, 207, 99),
            _item_row("Sales", "Export Shipping & Handling", 212, 209, 101),
            _item_row("Sales", "Postage and Delivery Expense", 213, 210, 102),
            _item_row("Sales", "Commissions", 209, 206, 98),
            _item_row("Sales", "EDI Fees", 211, 208, 100),
        ]
        wb_25.close()

        return {
            "series_2025": series_2025,
            "series_2026": series_2026,
            "oct_yoy": {
                "admin_oct25": oct_25_admin,
                "admin_oct26": oct_26_admin,
                "admin_yoy_pct": ((oct_26_admin - oct_25_admin) / oct_25_admin) if oct_25_admin else 0.0,
                "sales_oct25": oct_25_sales,
                "sales_oct26": oct_26_sales,
                "sales_yoy_pct": ((oct_26_sales - oct_25_sales) / oct_25_sales) if oct_25_sales else 0.0,
                "total_oct25": oct_25_admin + oct_25_sales,
                "total_oct26": oct_26_admin + oct_26_sales,
                "total_yoy_pct": (((oct_26_admin + oct_26_sales) - (oct_25_admin + oct_25_sales)) / (oct_25_admin + oct_25_sales)) if (oct_25_admin + oct_25_sales) else 0.0,
            },
            "line_items": line_items,
        }


    data["opex_deep_dive"] = extract_opex_deep_dive(
        ws_data, data_row_map, ws_ytd, ytd_row_map, cf_excel_path, monthly_trend, c_latest
    )

    # Quarterly Summary (Q1, Q2, Q3, Oct 2026)
    def _agg_quarter(label, items):
        rev = sum(x["revenue"] for x in items)
        cogs = sum(x["cogs"] for x in items)
        gp = sum(x["gross_profit"] for x in items)
        opex = sum(x["total_opex"] for x in items)
        ebitda = sum(x["ebitda"] for x in items)
        return {
            "period": label,
            "revenue": rev,
            "cogs": cogs,
            "gross_profit": gp,
            "gm_pct": (gp / rev) if rev else 0.0,
            "total_opex": opex,
            "ebitda": ebitda,
        }

    q_list = []
    if len(monthly_trend) >= 3:
        q_list.append(_agg_quarter("Q1 2026 (Jan–Mar)", monthly_trend[0:3]))
    if len(monthly_trend) >= 6:
        q_list.append(_agg_quarter("Q2 2026 (Apr–Jun)", monthly_trend[3:6]))
    if len(monthly_trend) >= 9:
        q_list.append(_agg_quarter("Q3 2026 (Jul–Sep)", monthly_trend[6:9]))
    if len(monthly_trend) >= 10:
        q_list.append(_agg_quarter(f"{months[-1]} (Month)", [monthly_trend[-1]]))
    q_list.append(_agg_quarter(f"YTD {len(monthly_trend)}M 2026", monthly_trend))
    data["quarterly_summary"] = q_list

    wb.close()
    os.makedirs(DATA_OUTPUT_DIR, exist_ok=True)
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    
    print(f"Successfully extracted all data to: {OUTPUT_FILE}")
    print(f"Reporting Period: {months[-1]}")
    print(f"Months extracted: {months}")
    return data

if __name__ == "__main__":
    extract_all()
