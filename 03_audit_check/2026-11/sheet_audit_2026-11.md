# DOAU Pre-Flight Health Check — `2026-11` (audit_workbook_integrity)

- **Generated:** 2026-12-15 21:01:51
- **Overall Status:** **ACTION REQUIRED**
- **Counts:** `OK: 23` | `WARN: 1` | `MISSING: 1` | `ERROR: 1`

---

## 1. Action Items (Missing / Warnings / Errors)

| Level | Component | Target | Issue | How to Fix |
| :--- | :--- | :--- | :--- | :--- |
| **MISSING** | Reconciliation | `BS` | Could not locate TOTAL ASSETS or TOTAL LIABILITIES & EQUITY. | - |
| **ERROR** | Column | `GP (Cols H/I)` | Non-numeric text in Debit/Credit columns (Cols H/I): R2 Col H='Allowance for doubtful debts'; R3 Col H='Accounts Receivable'; R4 Col H='Accounts Receivable'; R5 Col H='Accounts Receivable'; R6 Col H='Accounts Receivable'; R7 Col H='Accounts Receivable'; R8 Col H='Accounts Receivable'; R9 Col H='Accounts Receivable'. Headers=['Name', 'Type', 'Date', 'Num', 'Memo', 'Account', 'Clr', 'Split', 'Debit', 'Credit', 'Balance'] | Filter out non-numeric/section header rows in build_viz_workbook.py or fix GP columns. |
| **WARN** | Reconciliation | `CF` | Could not find 'Reconciliation Check' row in CF. | - |

---

## 2. Passed Checks (`OK`)

| Component | Target | Details |
| :--- | :--- | :--- |
| File | `C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2026\2026-11_FS.xlsm` | Found normalized FS workbook for 2026-11 |
| Sheet | `2026-11_FS.xlsm -> CF` | Using embedded 'CF' sheet from FS workbook |
| File | `C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2025\2025_FS.xlsm` | Found 2025 baseline workbook |
| Formula | `007-DOAU data` | Zero Excel formula errors |
| Formula | `PL YTD Nov 26` | Zero Excel formula errors |
| Formula | `004-DOAU-2025` | Zero Excel formula errors |
| Formula | `DOAU 2025` | Zero Excel formula errors |
| Formula | `004-DOAU` | Zero Excel formula errors |
| Formula | `DOAU 2026` | Zero Excel formula errors |
| Formula | `BS` | Zero Excel formula errors |
| Formula | `CF` | Zero Excel formula errors |
| Formula | `PL` | Zero Excel formula errors |
| Formula | `Summary` | Zero Excel formula errors |
| Formula | `Inventory adjust` | Zero Excel formula errors |
| Formula | `INV` | Zero Excel formula errors |
| Formula | `AR` | Zero Excel formula errors |
| Formula | `AP` | Zero Excel formula errors |
| Formula | `GP` | Zero Excel formula errors |
| Formula | `Sales by cust` | Zero Excel formula errors |
| Column | `AR` | Detected offset=1 (Name=Col 2, Current=Col 3); Headers=['Kind', 'Name', 'Current', '1 - 30', '31 - 60', '61 - 90', '> 90', 'TOTAL'] |
| Column | `AP` | Detected offset=1 (Name=Col 2, Current=Col 3); Headers=['Kind', 'Name', 'Current', '1 - 30', '31 - 60', '61 - 90', '> 90', 'TOTAL'] |
| Column | `Sales by cust (A/K/M)` | Headers=['Name', 'Type', 'Date', 'Num', 'Memo', 'Name', 'Item', 'Qty', 'U/M', 'Sales Price', 'Amount', 'Balance', 'Total cost'] |
| Column | `INV (E/I)` | Headers=['', '', '', '', '', 'On Hand', 'U/M', 'Avg Cost', 'Asset Value', '', 'Avg Cost adjustment', 'Asset Value Adjustment', 'Adjusted amount'] |
