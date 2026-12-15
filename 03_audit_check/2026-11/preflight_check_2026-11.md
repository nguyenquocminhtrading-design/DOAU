# DOAU Pre-Flight Health Check — `2026-11` (run_pipeline)

- **Generated:** 2026-12-15 22:01:23
- **Overall Status:** **ACTION REQUIRED**
- **Counts:** `OK: 5` | `WARN: 0` | `MISSING: 1` | `ERROR: 0`

---

## 1. Action Items (Missing / Warnings / Errors)

| Level | Component | Target | Issue | How to Fix |
| :--- | :--- | :--- | :--- | :--- |
| **MISSING** | Pipeline | `DOAU_Viz_YYYY-MM.xlsx (cross-sheet check)` | Reconciliation mismatch: Monthly revenue total vs YTD P&L revenue | Compare the two source sheets in DOAU_Viz_YYYY-MM.xlsx and verify monthly vs YTD / BS totals. |

---

## 2. Passed Checks (`OK`)

| Component | Target | Details |
| :--- | :--- | :--- |
| File | `C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2026\2026-11_FS.xlsx` | Found normalized FS workbook for 2026-11 |
| Sheet | `2026-11_FS.xlsx -> CF` | Using embedded 'CF' sheet from FS workbook |
| File | `C:\Users\Acer\Desktop\Dan on food\DOAU\02_inputs\2025\2025_FS.xlsx` | Found 2025 baseline workbook |
| Pipeline | `C:\Users\Acer\Desktop\Dan on food\DOAU\03_audit_check\2026-11\DOAU_Viz_2026-11.xlsx` | Built DOAU_Viz audit workbook |
| Pipeline | `C:\Users\Acer\Desktop\Dan on food\DOAU\03_audit_check\2026-11\DOAU_Viz_2026-11.xlsx` | Excel COM recalculation & cache save complete |
