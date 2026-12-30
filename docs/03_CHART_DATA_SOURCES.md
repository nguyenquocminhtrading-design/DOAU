# Master Mapping: Vùng Dữ Liệu Của Từng Biểu Đồ & Bảng Báo Cáo (`CHART_DATA_SOURCES.md`)

Tài liệu này truy vết **3 tầng** cho toàn bộ các biểu đồ (SVG Figures) và bảng số liệu chính trên cả **9 trang** của báo cáo `DOAU_Management_Report_2026-11.pdf`:

> **Biểu đồ / Bảng trên PDF** → **Key trong `extracted_data.json`** → **Vùng ô trong `DOAU_Viz_2026-11.xlsx`** → **Sheet & Vùng ô gốc trong `2026-11_FS.xlsx`**

---

## Bảng Tổng Hợp Truy Vết Theo Từng Trang

### Trang 1: Company Introduction & Corporate Profile
| Thành phần trên PDF | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Company Highlights** (Total Assets, SKU count, Accounts) | `balance_sheet.total_assets`, `inventory_skus`, `top_customers` | `AR_AP_BS!C24`, `Top_Customer_SKU` | `DOAU 2026` (dòng 44 `TOTAL ASSETS`), `INV`, `Sales by cust` |

### Trang 2: Report Agenda & Navigation Index
| Thành phần trên PDF | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Agenda & Data Integrity Note** | `report_metadata.reporting_period`, `months` | `KPI_Summary!B2:F2` | `DOAU 2026` (dòng 3 ngày tháng) |

### Trang 3: Executive Summary & Action Plans
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Fig 1. Core Financial Performance Indicators** (KPI Cards + Bảng) | `ytd_summary`, `balance_sheet.cash_and_equiv`, `cash_flow.closing_cash` | `KPI_Summary!C5:D20`, `AR_AP_BS!C4`, `Cash_Flow!C16` | `DOAU 2026` (`SUM` Jan–Nov), `DOAU 2025` (`SUM` Jan–Nov), `CF` |
| **Fig 2. Strategic Action Priorities** | Tổng hợp từ `balance_sheet`, `inventory_breakdown`, `ar_aging` | `AR_AP_BS`, `Top_Customer_SKU` | `DOAU 2026`, `INV`, `AR` |
| **Fig 3. YTD P&L YoY Comparison (2025 vs 2026)** | `ytd_summary.revenue_ytd26/25`, `cogs_ytd26/25`, `total_opex_ytd26/25`, `net_income_ytd26/25` | `KPI_Summary!C5:D20` | `DOAU 2026` (`G:Q` dòng 106, 159, 221, 234) & `DOAU 2025` (`G:Q`) |
| **Fig 4. Working Capital Ratios & CCC** | `balance_sheet` (`ar_net`, `inventory`, `accounts_payable`), `ytd_summary` | `AR_AP_BS!C4:C44`, `KPI_Summary` | `DOAU 2026` (cột tháng gần nhất) |

### Trang 4: Sales Report — YTD Performance Update
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Fig 1. Monthly Revenue Trajectory (Jan – Nov 2026)** | `monthly_trend[i].revenue`, `ytd_summary.revenue_ytd26` | `Monthly_PnL!C4:M4` (dòng `Total Revenue`) | `DOAU 2026` dòng **106** (`Total REVENUE`), cột **G → Q** (Jan–Nov 2026) |
| **Fig 2. Prior vs Latest Comparative P&L** | `monthly_trend[-2]`, `monthly_trend[-1]` | `Monthly_PnL!L4:M12` | `DOAU 2026` cột **P** (Oct) & cột **Q** (Nov) |
| **Fig 3. YTD Revenue & Cost Structure (2025 vs 2026)** | `ytd_summary` (`revenue`, `cogs`, `opex`) | `KPI_Summary!C5:D15` | `DOAU 2026` & `DOAU 2025` (`SUM` Jan–Nov) |
| **Fig 4. Quarterly Run-Rate & Margin Progression** | `quarterly_summary` (Q1, Q2, Q3, Latest, YTD) | `Monthly_PnL!A15:G20` (`Quarterly Summary`) | Tổng `SUM` nội bộ từ `Monthly_PnL` (nguồn `DOAU 2026`) |

### Trang 5: Margin Analysis, P&L & Adjusted EBITDA
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Fig 1. EBITDA & Operating Income Bridge** | `periodic_oct` (`gross_profit`, `admin_exp`, `sales_exp`, `net_ordinary_income`), `adjusted_ebitda.oct_adjusted_ebitda` | `KPI_Summary!C24:C37` & `C40:D46` | `DOAU 2026` (cột Q: dòng 160, 207, 219, 222) & `CF` (Adjusted EBITDA) |
| **Fig 2. OPEX & Margin Shift (YTD 2025 vs 2026)** | `ytd_summary` (`admin_exp`, `sales_exp`, `total_opex`, `gross_profit`) | `KPI_Summary!C11:D17` | `DOAU 2026` & `DOAU 2025` (`SUM` Jan–Nov) |
| **Fig 3. COGS Cost Structure (YTD 2025 vs 2026)** | `ytd_summary` (`materials_cogs`, `direct_labor`, `factory_oh`) | `KPI_Summary!C10:D14` | `DOAU 2026` & `DOAU 2025` (dòng 111, 121, 158) |
| **Fig 4. Break-Even Sensitivity** | Tính từ `periodic_oct` & `ytd_summary` | `KPI_Summary` | `DOAU 2026` |

### Trang 6: OPEX Deep Dive & YoY Comparison
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Fig 1. Latest Month YoY OPEX Comparison** | `opex_deep_dive.oct_2025_vs_2026` | `OPEX_YoY!C4:E27` | `DOAU 2025` (cột cùng kỳ) & `DOAU 2026` (cột Q) |
| **Fig 2. 12-Month OPEX Trajectory (2025 vs 2026)** | `opex_deep_dive.monthly_2025`, `opex_deep_dive.monthly_2026` | `OPEX_YoY!A4:E27` | `DOAU 2025` (Jan–Dec) & `DOAU 2026` (Jan–Nov) |
| **Fig 3. OPEX % Benchmark & Cost-Reduction Targets** | `opex_deep_dive.line_items` (12 khoản mục OPEX) | `OPEX_YoY!A30:G42` | `DOAU 2026` & `DOAU 2025` (dòng Payroll, Storage, Bad Debts, Shipping...) |

### Trang 7: Top Customer & Top Items (SKU) Analysis
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Customer Revenue Donut Chart** | `top_customers[0..N]` | `Top_Customer_SKU` (bảng Top Customers) | `Sales by cust` → `Raw_Sales_Cust` (`=SUMIFS`) |
| **Top 5 SKU Contribution Table** | `top_items[0..N]` | `Top_Customer_SKU` (bảng Top Items) | `GP` → `Raw_GP` (`=SUMIFS`) |
| **Inventory Breakdown & Top SKUs** | `inventory_breakdown`, `inventory_skus` | `Top_Customer_SKU!A4:C13` | `INV` (các dòng `Total ...` & `TOTAL` cột I) + `DOAU 2026` (dòng 21) |

### Trang 8: Balance Sheet, AR & AP Agings
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Fig 1. Balance Sheet Capital Structure Summary** | `balance_sheet` (`total_assets`, `total_liabilities`, `total_equity`...) | `AR_AP_BS!A4:D44` (có `Link_Check`) | `DOAU 2026` (dòng 6–88, cột Q) |
| **Fig 2. Trade AR Aging & 3rd-Party AR vs AP Aging** | `ar_aging`, `ap_aging` | `AR_AP_BS` (bảng `AR Aging Detail` & `AP Aging Detail`) | `AR` (cột C–H, dòng `TOTAL` 63) & `AP` (cột C–H) |
| **Fig 4A / 4B. Top 7 3rd-Party AR Customers / AP Suppliers** | `ar_aging.customers`, `ap_aging.vendors` (lọc `3rd Party`) | `AR_AP_BS` (các dòng chi tiết `AR`/`AP`) | `AR` & `AP` |

### Trang 9: Capex, Fixed Assets & Cash Flows
| Biểu đồ / Bảng | Key trong `extracted_data.json` | Vùng trên `DOAU_Viz` | Nguồn gốc `2026-11_FS.xlsx` |
| :--- | :--- | :--- | :--- |
| **Fig 1. Fixed Assets & Capex Schedule** | `balance_sheet` (`fixed_assets_*`, `accum_depreciation`, `total_fixed_assets`) | `AR_AP_BS!C15:C23` | `DOAU 2026` (dòng 27–39, cột Q) |
| **Fig 2. Cash Flow Statement Summary** | `cash_flow` (`net_income`, `da`, `wc_changes`, `net_cfo`, `net_cfi`, `net_cff`, `closing_cash`) | `Cash_Flow!C4:M16` | `CF` (cột C YTD & cột D–N Jan–Nov) |
| **Fig 3. Monthly Cash Flow Trend (CFO / CFI / CFF)** | `cash_flow.monthly` | `Cash_Flow!D4:M16` | `CF` (cột D–N) |
| **Fig 4. Long-Term Debt & Intercompany Financing** | `balance_sheet` (`lt_east_west_1/2`, `lt_dan_d_foods_ltd`, `lt_danway`, `lt_ddp_llc`, `lt_horseshoe`) | `AR_AP_BS!C31:C37` | `DOAU 2026` (dòng 71–80, cột Q) |

---

## Exco 2026-11 — Sales Mix YoY (Nov 2025 vs Nov 2026)

| Slide | Table / Chart | JSON key | DOAU_Viz | Source |
| :-: | :--- | :--- | :--- | :--- |
| 6 | 2 tables: Top 5 SKUs — Nov 2025 vs Nov 2026 + Δ share chart (SKU mix shift) | `sales_top5_nov.skus_2025` / `skus_2026`; `sales_mix_yoy.items` | `Sales_Top5_Nov` (Top 5 SKU tables), `Sales_Mix_YoY` (SKU Mix YoY + chart), `Raw_Sales_2025_Nov` | `SALES/DOAU (6).xlsx` sheet `2025` (Month=2025-11) + `Top_Customer_SKU` (Nov 2026) |
| 7 | 2 tables: Top 5 Customers — Nov 2025 vs Nov 2026 + Δ share chart (customer mix shift) | `sales_top5_nov.customers_2025` / `customers_2026`; `sales_mix_yoy.customers` | `Sales_Top5_Nov` (Top 5 Customer tables), `Sales_Mix_YoY` (Customer Mix YoY + chart), `Raw_Sales_2025_Nov` | `SALES/DOAU (6).xlsx` sheet `2025` (Month=2025-11) + `Top_Customer_SKU` (Nov 2026) |

Basis: third-party eligible sales (`Interco=No`, `COGS!=0`, `Amount!=0`, Type Invoice/Credit Memo); share = % of eligible sales; GM% = (Sales − COGS) / Sales; 2025 eligible $649,024.35 (348 rows, 19 customers, 29 SKUs) vs 2026 eligible $2,022,233.97 (116 rows, 28 customers, 66 SKUs); source SHA-256 and reconciliation (FS coverage 89.3% vs 77.8%) are in `Sales_Mix_YoY`; Top 5 tables (rank, sales, share, GM%) live in `Sales_Top5_Nov` with live links to `Sales_Mix_YoY` and `12M_Check` PASS rows. Slide 1 (Cover) has no KPI chips.
