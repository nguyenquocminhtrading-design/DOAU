# DOAU Pre-Flight Health Check — `2026-11` (run_pipeline)

- **Generated:** 2026-12-25 15:38:00
- **Overall Status:** **ACTION REQUIRED**
- **Counts:** `OK: 3` | `WARN: 0` | `MISSING: 0` | `ERROR: 1`

---

## 1. Action Items (Missing / Warnings / Errors)

| Level | Component | Target | Issue | How to Fix |
| :--- | :--- | :--- | :--- | :--- |
| **ERROR** | Pipeline | `2026-11` | [Errno 13] Permission denied: 'C:\\Users\\minhnq\\Documents\\GitHub\\DOAU\\03_audit_check\\2026-11\\DOAU_Viz_2026-11.xlsx' | Inspect C:\Users\minhnq\Documents\GitHub\DOAU\logs\2026-11_pipeline.log or re-run with --debug. |

---

## 2. Passed Checks (`OK`)

| Component | Target | Details |
| :--- | :--- | :--- |
| File | `C:\Users\minhnq\Documents\GitHub\DOAU\02_inputs\2026\2026-11_FS.xlsx` | Found normalized FS workbook for 2026-11 |
| Sheet | `2026-11_FS.xlsx -> CF` | Using embedded 'CF' sheet from FS workbook |
| Sheet | `2026-11_FS.xlsx -> 004-DOAU-2025` | Using embedded 2025 baseline from FS workbook |
