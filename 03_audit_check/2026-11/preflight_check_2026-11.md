# DOAU Pre-Flight Health Check — `2026-11` (prepare_monthly_input)

- **Generated:** 2026-12-14 22:08:42
- **Overall Status:** **PASS WITH WARNINGS**
- **Counts:** `OK: 15` | `WARN: 1` | `MISSING: 0` | `ERROR: 0`

---

## 1. Action Items (Missing / Warnings / Errors)

| Level | Component | Target | Issue | How to Fix |
| :--- | :--- | :--- | :--- | :--- |
| **WARN** | File | `C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2026\2026-11_CF.xlsm` | Cash Flow workbook (2026-11_CF.xlsm) is not present yet. | Place 2026-11_CF.xlsm in C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2026, OR run `python run.py --period 2026-11 --allow-missing-cf` to generate the report with Cash Flow marked as Pending. |

---

## 2. Passed Checks (`OK`)

| Component | Target | Details |
| :--- | :--- | :--- |
| File | `C:\Users\Acer\Desktop\Dan on food\DOAU\01_raw_drop\2026-11\Copy of FS DOAU Nov 26 Adjusted.xlsm` | Loaded raw FS workbook (10 sheets) |
| Sheet | `007-DOAU data` | Inherited '007-DOAU data' (historical months) from 2026-10_FS.xlsm |
| Sheet | `007-DOAU data` | Required sheet present |
| Sheet | `PL` | Required sheet present |
| Sheet | `BS` | Required sheet present |
| Sheet | `INV` | Required sheet present |
| Sheet | `Sales by cust` | Required sheet present |
| Sheet | `GP` | Required sheet present |
| Sheet | `AR` | Required sheet present |
| Sheet | `AP` | Required sheet present |
| Sheet | `PL YTD Nov 26` | YTD P&L sheet detected |
| Column | `Sales by cust` | All key columns populated |
| Column | `GP` | All key columns populated |
| Column | `INV` | All key columns populated |
| Formula | `REQUIRED_FS_SHEETS` | Zero Excel formula errors detected |
