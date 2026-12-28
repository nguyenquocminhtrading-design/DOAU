# DOAU Pre-Flight Health Check — `2026-11` (audit_workbook_integrity)

- **Generated:** 2026-12-26 10:14:27
- **Overall Status:** **PASS**
- **Counts:** `OK: 25` | `WARN: 0` | `MISSING: 0` | `ERROR: 0`

---

## 1. Action Items (Missing / Warnings / Errors)

All checks passed with no warnings or missing items.

---

## 2. Passed Checks (`OK`)

| Component | Target | Details |
| :--- | :--- | :--- |
| File | `C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2026\2026-11_FS.xlsx` | Found normalized FS workbook for 2026-11 |
| Sheet | `2026-11_FS.xlsx -> CF` | Using embedded 'CF' sheet from FS workbook |
| Sheet | `2026-11_FS.xlsx -> 004-DOAU-2025` | Using embedded 2025 baseline from FS workbook |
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
| Reconciliation | `BS (Col 11)` | TOTAL ASSETS (10,125,846.71) == TOTAL L&E (10,125,846.71), diff=0.00 |
| Column | `AR` | Detected offset=1 (Name=Col 2, Current=Col 3); Headers=['Kind', 'Name', 'Current', '1 - 30', '31 - 60', '61 - 90', '> 90', 'TOTAL'] |
| Column | `AP` | Detected offset=1 (Name=Col 2, Current=Col 3); Headers=['Kind', 'Name', 'Current', '1 - 30', '31 - 60', '61 - 90', '> 90', 'TOTAL'] |
| Column | `GP (Debit/Credit)` | All Debit/Credit values numeric (cols I/J). Headers=['Name', 'Type', 'Date', 'Num', 'Memo', 'Account', 'Clr', 'Split', 'Debit', 'Credit', 'Balance', 'Key', 'Occurrence'] |
| Column | `Sales by cust (A/K/M)` | Headers=['Name', 'Type', 'Date', 'Num', 'Memo', 'Name', 'Item', 'Qty', 'U/M', 'Sales Price', 'Amount', 'Balance', 'Total cost'] |
| Column | `INV (E/I)` | Headers=['', '', '', '', '', 'On Hand', 'U/M', 'Avg Cost', 'Asset Value', '', 'Avg Cost adjustment', 'Asset Value Adjustment', 'Adjusted amount'] |
| Reconciliation | `CF (YTD Col C)` | Cash Flow reconciliation check = 0.00 |
