"""Local Vietnamese translation for generated management-report HTML."""

from __future__ import annotations

from html import escape
from html.parser import HTMLParser
import re


VI_TRANSLATIONS = {
    "DOAU / Dan On Foods Institutional Management Report": "Báo cáo quản trị tổ chức DOAU / Dan On Foods",
    "DOAU / DAN ON FOODS GROUP": "DOAU / TẬP ĐOÀN DAN ON FOODS",
    "Corporate Profile & Report Agenda": "Hồ sơ doanh nghiệp & Chương trình báo cáo",
    "CFA REPORT SUITE": "BỘ BÁO CÁO CFA",
    "Fiscal Period": "Kỳ tài chính",
    "CORPORATE MISSION & STRATEGIC POSITIONING": "SỨ MỆNH DOANH NGHIỆP & ĐỊNH VỊ CHIẾN LƯỢC",
    "MY PHUOC 3 (MP3) FACILITY": "CƠ SỞ MỸ PHƯỚC 3 (MP3)",
    "Facility": "Cơ sở",
    "Total Current Assets": "Tổng tài sản ngắn hạn",
    "Revenue": "Doanh thu",
    "Certifications": "Chứng nhận",
    "REPORT AGENDA & TABLE OF CONTENTS": "CHƯƠNG TRÌNH BÁO CÁO & MỤC LỤC",
    "SECTION I: EXECUTIVE, SALES & OPEX": "PHẦN I: ĐIỀU HÀNH, BÁO CÁO BÁN HÀNG & OPEX",
    "SECTION II: CUSTOMERS, WORKING CAPITAL & CASH": "PHẦN II: KHÁCH HÀNG, VỐN LƯU ĐỘNG & TIỀN MẶT",
    "Corporate Profile & Agenda": "Hồ sơ doanh nghiệp & Chương trình",
    "Company overview, MP3 facility, CFO snapshot": "Tổng quan công ty, cơ sở MP3, tóm lược CFO",
    "Executive Summary & Ratios": "Tóm tắt điều hành & Tỷ số",
    "Key findings, CCC (DSO/DIO/DPO), action plans": "Phát hiện chính, CCC (DSO/DIO/DPO), kế hoạch hành động",
    "Sales Performance": "Hiệu suất bán hàng",
    "Monthly revenue, MoM variance & quarterly run-rate": "Doanh thu tháng, chênh lệch MoM & tốc độ theo quý",
    "Margin Analysis, P&L & Break-Even": "Phân tích biên lợi nhuận, P&L & Hòa vốn",
    "Gross margins, COGS, EBITDA bridge & sensitivity": "Biên lợi nhuận gộp, giá vốn, cầu nối EBITDA & độ nhạy",
    "OPEX Deep-Dive": "Phân tích chuyên sâu OPEX",
    "Oct YoY comparison, 12M trajectory & cost targets": "So sánh YoY tháng 10, xu hướng 12 tháng & mục tiêu chi phí",
    "Top Customer & SKU Profitability": "Khách hàng & Lợi nhuận SKU hàng đầu",
    "Customer concentration, SKU gross margin & mix": "Tập trung khách hàng, biên lợi nhuận gộp SKU & cơ cấu",
    "Inventory Valuation & Optimization": "Định giá & Tối ưu hóa tồn kho",
    "SKU asset concentration, DSI & liquidation plan": "Tập trung tài sản SKU, DSI & kế hoạch thanh lý",
    "Balance Sheet & 3rd-Party AR/AP": "Bảng cân đối kế toán & AR/AP bên thứ ba",
    "Excl. Interco aging, Top 7 Customers & Suppliers": "Phân tuổi không gồm liên công ty, 7 khách hàng & nhà cung cấp hàng đầu",
    "Capex, Debt & Monthly Cash Flows": "Capex, Nợ & Dòng tiền theo tháng",
    "Fixed assets, LT debt schedule, CFO/CFI/CFF": "Tài sản cố định, lịch nợ dài hạn, CFO/CFI/CFF",
    "CFO EXECUTIVE SNAPSHOT": "TÓM LƯỢC ĐIỀU HÀNH CFO",
    "AT-A-GLANCE": "TỔNG QUAN",
    "YTD Gross Margin": "Biên lợi nhuận gộp lũy kế năm",
    "Net Working Capital": "Vốn lưu động ròng",
    "Current Ratio": "Hệ số thanh toán hiện hành",
    "3rd-Party AR / AP": "AR / AP bên thứ ba",
    "Excl. Interco": "Không gồm liên công ty",
    "Closing Cash": "Tiền mặt cuối kỳ",
    "INSTITUTIONAL CFA STANDARDS COMPLIANCE": "TUÂN THỦ TIÊU CHUẨN CFA TỔ CHỨC",
    "All financial schedules have been verified": "Toàn bộ lịch tài chính đã được xác minh",
    "general ledger extracts": "trích xuất sổ cái",
    "reporting period ending": "kỳ báo cáo kết thúc",
    "Layout and typography": "Bố cục và kiểu chữ",
    "institutional equity research standards": "tiêu chuẩn nghiên cứu cổ phiếu tổ chức",
    "CFO-audited architecture": "kiến trúc đã kiểm tra bởi CFO",
    "YTD Revenue": "Doanh thu lũy kế năm",
    "Actual": "Thực tế",
    "Cash & Equiv": "Tiền mặt & tương đương",
    "Liquidity Reserve": "Dự trữ thanh khoản",
    "Core Financial Performance Indicators": "Chỉ báo hiệu suất tài chính cốt lõi",
    "Indicator": "Chỉ báo",
    "YTD 2026": "Lũy kế năm 2026",
    "Revenue ($k)": "Doanh thu ($k)",
    "Gross Margin": "Biên lợi nhuận gộp",
    "Operating OPEX": "Chi phí hoạt động",
    "Net Operating Inc": "Thu nhập hoạt động ròng",
    "Source": "Nguồn",
    "Excel audit": "Kiểm toán Excel",
    "OPEX Benchmark & Cost-Reduction Targets": "Mốc OPEX & Mục tiêu giảm chi phí",
    "Inventory Liquidation & Working Capital Release Tracker": "Thanh lý tồn kho & Theo dõi giải phóng vốn lưu động",
    "Audited Balance Sheet Schedule": "Lịch bảng cân đối kế toán đã kiểm toán",
    "3rd-Party AR Customer Ledger": "Sổ cái khách hàng AR bên thứ ba",
    "3rd-Party AP Supplier Ledger": "Sổ cái nhà cung cấp AP bên thứ ba",
    "Fixed Asset Register & Depreciation Ledger": "Sổ đăng ký tài sản cố định & lịch khấu hao",
    "Indirect Cash Flow Statement Extract": "Trích xuất báo cáo dòng tiền gián tiếp",
    "Management Ledger Extracts": "Trích xuất sổ cái quản trị",
    "Strategic Action Priorities": "Ưu tiên hành động chiến lược",
    "Immediate": "Ngay lập tức",
    "Medium-term": "Trung hạn",
    "Strategic": "Chiến lược",
    "SKU rationalization": "Hợp lý hóa SKU",
    "catalog lines": "dòng danh mục",
    "Contract pricing": "Định giá hợp đồng",
    "regional freight surcharges": "phụ thu vận tải khu vực",
    "Executive Committee Action Framework": "Khung hành động Ban điều hành",
    "YTD P&L YoY Comparison": "So sánh YoY P&L lũy kế năm",
    "P&L Line Item": "Khoản mục P&L",
    "YTD 2025": "Lũy kế năm 2025",
    "YoY %": "YoY %",
    "Total Revenue": "Tổng doanh thu",
    "Total COGS": "Tổng giá vốn",
    "Gross Profit": "Lợi nhuận gộp",
    "Total OPEX": "Tổng chi phí hoạt động",
    "Net Income": "Thu nhập ròng",
    "EXECUTIVE SUMMARY & INSTITUTIONAL THESIS": "TÓM TẮT ĐIỀU HÀNH & LUẬN ĐIỂM TỔ CHỨC",
    "DOAU Corporation (Dan On Foods Group)": "Tập đoàn DOAU (Tập đoàn Dan On Foods)",
    "MANAGEMENT STRATEGIC ACTION PLANS": "KẾ HOẠCH HÀNH ĐỘNG CHIẾN LƯỢC CỦA BAN QUẢN LÝ",
    "Action Plan": "Kế hoạch hành động",
    "Margin Rehabilitation & Surcharges": "Khôi phục biên lợi nhuận & Phụ thu",
    "Working Capital & Cash Acceleration": "Tăng tốc vốn lưu động & tiền mặt",
    "Inventory SKU Rationalization": "Hợp lý hóa SKU hàng tồn kho",
    "Working Capital Ratios & Cash Conversion Cycle": "Tỷ số vốn lưu động & Chu kỳ chuyển đổi tiền mặt",
    "Liquidity / Efficiency Metric": "Chỉ tiêu thanh khoản / hiệu quả",
    "Benchmark / Target": "Mốc chuẩn / Mục tiêu",
    "CFO Diagnostic & Action": "Chẩn đoán & Hành động của CFO",
    "Current Ratio (CA / CL)": "Hệ số thanh toán hiện hành (CA / CL)",
    "Days Sales Outstanding (DSO)": "Số ngày phải thu (DSO)",
    "Days Inventory Outstanding (DIO)": "Số ngày tồn kho (DIO)",
    "Days Payable Outstanding (DPO)": "Số ngày phải trả (DPO)",
    "Cash Conversion Cycle (CCC)": "Chu kỳ chuyển đổi tiền mặt (CCC)",
    "Monthly Revenue Trajectory": "Xu hướng doanh thu theo tháng",
    "Monthly Sales ($k / $M)": "Doanh thu theo tháng ($k / $M)",
    "October vs November Comparative P&L": "So sánh P&L tháng 10 và tháng 11",
    "October": "Tháng 10",
    "November": "Tháng 11",
    "Variance": "Chênh lệch",
    "COGS": "Giá vốn",
    "Admin Exp": "Chi phí hành chính",
    "Sales Exp": "Chi phí bán hàng",
    "Operating Inc": "Thu nhập hoạt động",
    "YTD Revenue & Cost Structure": "Doanh thu lũy kế năm & Cơ cấu chi phí",
    "Core Sales": "Doanh thu cốt lõi",
    "SALES PERFORMANCE: YTD TREND & MOM AUDIT": "HIỆU SUẤT BÁN HÀNG: XU HƯỚNG LŨY KẾ NĂM & KIỂM TRA MOM",
    "OCTOBER VS NOVEMBER SEQUENTIAL VARIANCE": "CHÊNH LỆCH LIÊN TIẾP THÁNG 10 VÀ THÁNG 11",
    "Top-Line": "Doanh thu",
    "COGS & Margin": "Giá vốn & Biên lợi nhuận",
    "Admin & Selling Discipline": "Kỷ luật chi phí hành chính & bán hàng",
    "YTD 2025 VS 2026 REVENUE & COST STRUCTURE": "CƠ CẤU DOANH THU & CHI PHÍ LŨY KẾ NĂM 2025 VÀ 2026",
    "Core Sales Contraction": "Suy giảm doanh thu cốt lõi",
    "COGS Sticky Absorption": "Giá vốn hấp thụ chậm",
    "OPEX Mix Shift": "Dịch chuyển cơ cấu OPEX",
    "Quarterly Progression": "Tiến trình theo quý",
    "2026 Quarterly Run-Rate & Margin Progression": "Tốc độ theo quý & Tiến trình biên lợi nhuận 2026",
    "Period": "Kỳ",
    "GM %": "GM %",
    "YTD 11M 2026": "Lũy kế 11 tháng 2026",
    "EBITDA & Operating Income Bridge": "Cầu nối EBITDA & Thu nhập hoạt động",
    "Amount ($k)": "Số tiền ($k)",
    "OPEX & Margin Shift": "Dịch chuyển OPEX & Biên lợi nhuận",
    "Metric": "Chỉ tiêu",
    "YoY Chg": "Thay đổi YoY",
    "Gross Margin %": "Biên lợi nhuận gộp %",
    "OPEX % of Rev": "OPEX % doanh thu",
    "COGS Cost Structure": "Cơ cấu chi phí giá vốn",
    "Materials": "Nguyên vật liệu",
    "Direct Labor": "Nhân công trực tiếp",
    "Factory OH": "Chi phí chung nhà máy",
    "MARGIN ANALYSIS, P&L AND ADJUSTED EBITDA": "PHÂN TÍCH BIÊN LỢI NHUẬN, P&L & EBITDA ĐIỀU CHỈNH",
    "COGS STRUCTURE & YOY ABSORPTION ANALYSIS": "CƠ CẤU GIÁ VỐN & PHÂN TÍCH HẤP THỤ YOY",
    "Factory Overhead Deleverage": "Hiệu ứng đòn bẩy giảm của chi phí chung nhà máy",
    "PATHWAY TO EBITDA BREAK-EVEN": "LỘ TRÌNH ĐẾN HÒA VỐN EBITDA",
    "MARGIN RECOVERY TIMELINE & TARGETS": "DÒNG THỜI GIAN & MỤC TIÊU PHỤC HỒI BIÊN LỢI NHUẬN",
    "Short-Term": "Ngắn hạn",
    "OPEX Containment": "Kiểm soát OPEX",
    "Monthly EBITDA Break-Even Sensitivity Matrix": "Ma trận độ nhạy hòa vốn EBITDA theo tháng",
    "Monthly Revenue / Gross Margin %": "Doanh thu theo tháng / Biên lợi nhuận gộp %",
    "Zero-GP": "GP bằng 0",
    "Break-Even": "Hòa vốn",
    "2025 Baseline": "Mốc chuẩn 2025",
    "Target": "Mục tiêu",
    "Min Threshold": "Ngưỡng tối thiểu",
    "Q4 Recovery": "Phục hồi Q4",
    "Normalized Scale": "Quy mô chuẩn hóa",
    "Note": "Ghi chú",
    "Oct 2026 vs Oct 2025 OPEX Comparison": "So sánh OPEX Th10 2026 và Th10 2025",
    "12-Month OPEX Trajectory": "Xu hướng OPEX 12 tháng",
    "Administration Expense": "Chi phí hành chính",
    "Sales Expense": "Chi phí bán hàng",
    "Top OPEX Cost Drivers": "Nhóm chi phí OPEX hàng đầu",
    "Expense Line": "Khoản chi phí",
    "Total Payroll Expenses": "Tổng chi phí tiền lương",
    "Storage Expense": "Chi phí lưu kho",
    "Bad Debts Expense": "Chi phí nợ khó đòi",
    "Computer and Internet Expenses": "Chi phí máy tính & internet",
    "Total Insurance Expense": "Tổng chi phí bảo hiểm",
    "Business Tax": "Thuế kinh doanh",
    "Office Expenses": "Chi phí văn phòng",
    "Domestic Shipping & Handling": "Vận chuyển & xử lý nội địa",
    "Export Shipping & Handling": "Vận chuyển & xử lý xuất khẩu",
    "Postage and Delivery Expense": "Chi phí bưu phí & giao hàng",
    "Commissions": "Hoa hồng",
    "EDI Fees": "Phí EDI",
    "OPEX DEEP-DIVE: SALES & ADMINISTRATION EXPENSES": "PHÂN TÍCH CHUYÊN SÂU OPEX: CHI PHÍ BÁN HÀNG & HÀNH CHÍNH",
    "Total operating expenses": "Tổng chi phí hoạt động",
    "Administration Expense": "Chi phí hành chính",
    "Core Drivers": "Nhóm tác động cốt lõi",
    "Admin Payroll": "Tiền lương hành chính",
    "12-Month Trajectory": "Xu hướng 12 tháng",
    "Sales expenses contracted sharply": "Chi phí bán hàng giảm mạnh",
    "Cost-Reduction Target": "Mục tiêu giảm chi phí",
    "OPEX % of Revenue Benchmark & Controllable Cost-Reduction Targets": "Mốc OPEX % doanh thu & Mục tiêu giảm chi phí có thể kiểm soát",
    "OPEX Lever": "Đòn bẩy OPEX",
    "Oct 2026 Run-Rate": "Tốc độ Th10 2026",
    "Target Run-Rate": "Tốc độ mục tiêu",
    "Est. Monthly Savings": "Tiết kiệm tháng ước tính",
    "CFO Action Plan": "Kế hoạch hành động CFO",
    "Cold Storage Expense": "Chi phí kho lạnh",
    "Bad Debts Provision": "Dự phòng nợ khó đòi",
    "Admin Payroll & IT": "Tiền lương hành chính & IT",
    "Total Controllable OPEX": "Tổng OPEX có thể kiểm soát",
    "Customer Revenue Distribution Share": "Tỷ trọng phân phối doanh thu khách hàng",
    "Wal-Mart Stores": "Cửa hàng Wal-Mart",
    "Other Clients": "Khách hàng khác",
    "Top 5 SKU Item Sales Performance": "Hiệu suất bán hàng 5 SKU hàng đầu",
    "SKU Description": "Mô tả SKU",
    "Nov Sales": "Doanh thu Th11",
    "Share": "Tỷ trọng",
    "Customer Share Shift": "Dịch chuyển tỷ trọng khách hàng",
    "TOP CUSTOMER & TOP ITEMS (SKU) ANALYSIS": "PHÂN TÍCH KHÁCH HÀNG & MẶT HÀNG HÀNG ĐẦU (SKU)",
    "CUSTOMER SHARE SHIFT": "DỊCH CHUYỂN TỶ TRỌNG KHÁCH HÀNG",
    "Falcon De-Concentration": "Giảm tập trung Falcon",
    "Retail & Intercompany Expansion": "Mở rộng bán lẻ & liên công ty",
    "Wal-Mart Stability": "Sự ổn định của Wal-Mart",
    "Top SKU Product Dynamics & Margin Mix": "Động thái sản phẩm SKU hàng đầu & Cơ cấu biên lợi nhuận",
    "COMMERCIAL RISK MITIGATION": "GIẢM THIỂU RỦI RO THƯƠNG MẠI",
    "Top 8 SKU Gross Margin & Profitability Audit": "Kiểm tra biên lợi nhuận gộp & lợi nhuận 8 SKU hàng đầu",
    "Oct Sales": "Doanh thu Th10",
    "Rev Share": "Tỷ trọng doanh thu",
    "Top 6 Inventory Asset Value SKUs": "6 SKU giá trị tài sản tồn kho hàng đầu",
    "Asset Val": "Giá trị tài sản",
    "Inventory Category Breakdown": "Phân tích nhóm hàng tồn kho",
    "Category": "Nhóm",
    "Amount ($)": "Số tiền ($)",
    "Raw Commodity Stock": "Hàng hóa thô",
    "Work-in-Process (WIP)": "Sản phẩm dang dở (WIP)",
    "Inventory Clearing": "Xóa tồn kho",
    "Total Physical Inventory": "Tổng tồn kho thực tế",
    "Current Asset & Inventory Shift": "Dịch chuyển tài sản ngắn hạn & tồn kho",
    "Cash": "Tiền mặt",
    "Receivables": "Khoản phải thu",
    "Inventory": "Hàng tồn kho",
    "INVENTORY ANALYSIS & WAREHOUSE OPTIMIZATION": "PHÂN TÍCH TỒN KHO & TỐI ƯU HÓA KHO",
    "YOY ASSET & INVENTORY STRUCTURE": "CƠ CẤU TÀI SẢN & TỒN KHO YOY",
    "Inventory Build": "Tăng tồn kho",
    "Cash Drawdown": "Giảm tiền mặt",
    "AR Normalization": "Chuẩn hóa phải thu",
    "Asset Concentration & Storage Dynamics": "Tập trung tài sản & Động thái lưu kho",
    "INVENTORY ACTION & LIQUIDATION STRATEGY": "HÀNH ĐỘNG TỒN KHO & CHIẾN LƯỢC THANH LÝ",
    "SKU De-proliferation": "Giảm số lượng SKU",
    "Just-In-Time Procurement": "Mua hàng đúng lúc",
    "Targeted Capital Release": "Giải phóng vốn mục tiêu",
    "Inventory Turnover": "Vòng quay tồn kho",
    "Optimization Lever": "Đòn bẩy tối ưu hóa",
    "Target Scope": "Phạm vi mục tiêu",
    "Est. Cash Release": "Giải phóng tiền mặt ước tính",
    "OPEX / Margin Impact": "Tác động OPEX / Biên lợi nhuận",
    "Timeline": "Dòng thời gian",
    "Slow-Moving SKU De-proliferation": "Giảm số lượng SKU bán chậm",
    "Excess Almond & Cashew Liquidation": "Thanh lý hạnh nhân & hạt điều dư thừa",
    "Vendor Consignment Packaging": "Bao bì ký gửi của nhà cung cấp",
    "Total Inventory Working Capital Target": "Mục tiêu vốn lưu động tồn kho tổng",
    "Balance Sheet Capital Structure Summary": "Tóm tắt cơ cấu vốn bảng cân đối kế toán",
    "Balance Sheet Metric": "Chỉ tiêu bảng cân đối kế toán",
    "Cash & Equivalents": "Tiền mặt & tương đương",
    "Trade Receivables (AR)": "Khoản phải thu thương mại (AR)",
    "Inventory Assets": "Tài sản tồn kho",
    "Net Fixed Assets": "Tài sản cố định ròng",
    "Total Current Liabilities": "Tổng nợ ngắn hạn",
    "Trade Accounts Payable": "Khoản phải trả thương mại",
    "Oct 2026 3rd-Party AR & AP Aging": "Phân tuổi AR & AP bên thứ ba Th10 2026",
    "Aging Bucket": "Nhóm phân tuổi",
    "3rd-Party AR": "AR bên thứ ba",
    "AR %": "AR %",
    "3rd-Party AP": "AP bên thứ ba",
    "AP %": "AP %",
    "Current": "Hiện hành",
    "Reconciliation": "Đối chiếu",
    "3RD-PARTY AR & AP CONCENTRATION": "TẬP TRUNG AR & AP BÊN THỨ BA",
    "Top 7 3rd-Party AR Customers": "7 khách hàng AR bên thứ ba hàng đầu",
    "Customer (3rd-Party)": "Khách hàng (bên thứ ba)",
    "Total AR": "Tổng AR",
    "Cur+1–30d": "Hiện hành+1–30 ngày",
    "Top 7 3rd-Party AP Suppliers": "7 nhà cung cấp AP bên thứ ba hàng đầu",
    "Supplier / NCC (3rd-Party)": "Nhà cung cấp / NCC (bên thứ ba)",
    "Total AP": "Tổng AP",
    "Fixed Assets & Capex Schedule": "Tài sản cố định & Lịch Capex",
    "Fixed Asset Line": "Khoản mục tài sản cố định",
    "Book Value": "Giá trị sổ sách",
    "Production Equipment": "Thiết bị sản xuất",
    "Automation & Sorting": "Tự động hóa & phân loại",
    "Building Improvements": "Cải tạo công trình",
    "Automotive Vehicles": "Phương tiện vận tải",
    "Office & Computer IT": "Văn phòng & IT máy tính",
    "Less: Accum Depreciation": "Trừ: Khấu hao lũy kế",
    "Cash Flow Statement Summary": "Tóm tắt báo cáo dòng tiền",
    "Cash Flow Activity": "Hoạt động dòng tiền",
    "Net Operating Cash Flow (CFO)": "Dòng tiền hoạt động ròng (CFO)",
    "Net Investing Cash Flow (CFI/Capex)": "Dòng tiền đầu tư ròng (CFI/Capex)",
    "Net Financing Cash Flow (CFF)": "Dòng tiền tài trợ ròng (CFF)",
    "Net Change in Cash": "Thay đổi ròng tiền mặt",
    "Closing Cash Balance": "Số dư tiền mặt cuối kỳ",
    "2026 Monthly Cash Flow Trend": "Xu hướng dòng tiền theo tháng 2026",
    "CFF ($k)": "CFF ($k)",
    "2026 CASH FLOW DYNAMICS & LIQUIDITY OUTLOOK": "ĐỘNG THÁI DÒNG TIỀN 2026 & TRIỂN VỌNG THANH KHOẢN",
    "Operating Cash Flow (CFO)": "Dòng tiền hoạt động (CFO)",
    "Investing Discipline (CFI)": "Kỷ luật đầu tư (CFI)",
    "Financing Bridge (CFF)": "Cầu nối tài trợ (CFF)",
    "NEAR-TERM LIQUIDITY & DEBT STRUCTURE": "CƠ CẤU THANH KHOẢN & NỢ NGẮN HẠN",
    "Long-Term Debt & Intercompany Financing Schedule": "Lịch nợ dài hạn & tài trợ liên công ty",
    "Lender / Facility": "Bên cho vay / Cơ sở",
    "Facility Type": "Loại cơ sở",
    "Principal Balance": "Số dư gốc",
    "% of LT Debt": "% nợ dài hạn",
    "East West Bank": "East West Bank",
    "3rd-Party Bank": "Ngân hàng bên thứ ba",
    "Dan-D-Foods Ltd (Canada)": "Dan-D-Foods Ltd (Canada)",
    "Intercompany": "Liên công ty",
    "Danway": "Danway",
    "DDP LLC": "DDP LLC",
    "Horseshoe": "Horseshoe",
    "3rd-Party / Note": "Bên thứ ba / Kỳ phiếu",
    "Total Long-Term Liabilities": "Tổng nợ dài hạn",
    "Intercompany Funded": "Tài trợ liên công ty",
    "DOAU / Dan On Foods Group": "DOAU / Tập đoàn Dan On Foods",
    "Dan On Foods Group": "Tập đoàn Dan On Foods",
    "Fig": "Hình",
    "vs": "so với",
    "Month": "Tháng",
    "Sales": "Bán hàng",
    "Admin": "Hành chính",
    "Cash Flow": "Dòng tiền",
    "Ledger": "Sổ cái",
    "Group": "Tập đoàn",
    "Total": "Tổng",
    "Net": "Ròng",
    "Gross": "Gộp",
    "Current": "Hiện hành",
    "Daily": "Hàng ngày",
    "Actual": "Thực tế",
    "DOAU (Dan On Foods / Dan-D-Pak) is a globally integrated producer and wholesale distributor of branded, nut-based healthy snacks, premium almonds, cashews, and food processing equipment (est. 1989, Canada; hubs in California, Vietnam, and Asia).":
        "DOAU (Dan On Foods / Dan-D-Pak) là nhà sản xuất và nhà phân phối bán sỉ toàn cầu của các loại snack hữu ích từ hạt có thương hiệu, hạnh nhân cao cấp, hạt điều và thiết bị chế biến thực phẩm (thành lập năm 1989 tại Canada; có trung tâm tại California, Việt Nam và châu Á).",
    "Over 11 operating months in 2026, DOAU achieved cumulative turnover of $12.68M across 487 active inventory SKUs and 40 contracted wholesale accounts including Wal-Mart, Dollarama, and Falcon Trading.":
        "Trong 11 tháng hoạt động năm 2026, DOAU đạt tổng doanh thu tích lũy $12.68M trên 487 SKU tồn kho đang hoạt động và 40 tài khoản bán sỉ theo hợp đồng, gồm Wal-Mart, Dollarama và Falcon Trading.",
    "All financial schedules have been verified against general ledger extracts for the reporting period ending Nov 2026. Layout and typography follow institutional equity research standards across a 9-page CFO-audited architecture.":
        "Toàn bộ lịch tài chính đã được xác minh dựa trên trích xuất sổ cái cho kỳ báo cáo kết thúc tháng 11/2026. Bố cục và kiểu chữ tuân thủ tiêu chuẩn nghiên cứu cổ phiếu tổ chức trong kiến trúc 9 trang đã được CFO kiểm tra.",
    "DOAU Corporation (Dan On Foods Group) operates as a key regional supplier and wholesale distributor of processed nuts, agricultural commodities, and processing machinery.":
        "Tập đoàn DOAU (Tập đoàn Dan On Foods) hoạt động như nhà cung cấp khu vực chủ chốt và nhà phân phối bán sỉ các loại hạt chế biến, hàng nông sản và máy móc chế biến.",
    "Over the 11-month period ending Nov 2026, DOAU achieved cumulative net revenues of $12.68M. While the business encountered gross margin compression earlier in Q2 due to commodity shifts, Nov 2026 results exhibited a decisive top-line rebound with monthly revenues reaching $2,601k.":
        "Trong kỳ 11 tháng kết thúc tháng 11/2026, DOAU đạt doanh thu ròng tích lũy $12.68M. Dù hoạt động kinh doanh gặp áp lực sụt giảm biên lợi nhuận gộp ở đầu Q2 do biến động hàng hóa, kết quả tháng 11/2026 cho thấy doanh thu phục hồi mạnh với doanh thu tháng đạt $2,601k.",
    "Resilient core demand across contracted wholesale relationships":
        "Nhu cầu cốt lõi bền vững từ các quan hệ bán sỉ theo hợp đồng",
    "The top-line strength in November was anchored by institutional distribution partners (Falcon Trading, Wal-Mart, Dollarama). Despite inflationary headwinds, order volumes demonstrated structural durability, confirming the value of DOAU's 48-hour regional fulfillment network.":
        "Sức tăng trưởng doanh thu trong tháng 11 được củng cố bởi các đối tác phân phối tổ chức (Falcon Trading, Wal-Mart, Dollarama). Bất chấp áp lực lạm phát, khối lượng đơn hàng vẫn cho thấy tính bền vững cấu trúc, xác nhận giá trị mạng lưới giao hàng khu vực 48 giờ của DOAU.",
    "... disciplined OPEX containment providing runway for turnaround":
        "... kiểm soát OPEX chặt chẽ tạo dư địa cho quá trình phục hồi",
    "Management enacted tight administrative expense controls throughout Q3, consolidating monthly overhead at $90k. This discipline curbed operational cash leakage while contract pricing realignments take effect across core SKUs.":
        "Ban quản lý đã siết chặt kiểm soát chi phí hành chính trong toàn bộ Q3, đưa chi phí chung tháng về $90k. Kỷ luật này hạn chế rò rỉ tiền mặt hoạt động trong khi việc điều chỉnh giá hợp đồng bắt đầu có hiệu lực trên các SKU cốt lõi.",
    "Collect $1,585k 1–30d receivables within 25 days.":
        "Thu hồi $1,585k khoản phải thu 1–30 ngày trong vòng 25 ngày.",
    "SKU rationalization across 487 catalog lines.":
        "Hợp lý hóa SKU trên 487 dòng danh mục.",
    "Contract pricing & regional freight surcharges.":
        "Định giá hợp đồng & phụ thu vận tải khu vực.",
    "Eliminate off-invoice volume discounts and enforce freight surcharges outside the primary California transit radius, targeting a 4.5% gross margin threshold for 2027.":
        "Loại bỏ chiết khấu số lượng ngoài hóa đơn và áp dụng phụ thu vận tải ngoài vùng vận chuyển chính tại California, hướng tới ngưỡng biên lợi nhuận gộp 4.5% cho năm 2027.",
    "Deploy a credit collection taskforce to convert 80% of the $1,585k 3rd-party 1–30 day receivables into cash within 25 days (+$446k cash), compressing the 118-day Cash Conversion Cycle toward <75 days.":
        "Triển khai lực lượng thu hồi tín dụng để chuyển 80% khoản phải thu bên thứ ba 1–30 ngày trị giá $1,585k thành tiền mặt trong 25 ngày (+$446k tiền mặt), rút Chu kỳ chuyển đổi tiền mặt 118 ngày xuống dưới 75 ngày.",
    "Liquidate slow-moving secondary SKUs (<5% of volume, >$400k carrying value) to release trapped cash and reduce cold-storage overhead.":
        "Thanh lý các SKU phụ bán chậm (<5% khối lượng, giá trị tồn kho >$400k) để giải phóng tiền mặt bị khóa và giảm chi phí chung kho lạnh.",
    "Healthy short-term coverage ($6.33M CA vs $2.81M CL)":
        "Khả năng bao phủ ngắn hạn lành mạnh ($6.33M CA so với $2.81M CL)",
    "Collect $558k 1–30d 3rd-party AR to unlock $446k cash":
        "Thu hồi $558k AR bên thứ ba 1–30 ngày để giải phóng $446k tiền mặt",
    "$3.61M stock tied up in almonds/cashews; target $500k liquidation":
        "$3.61M hàng tồn kho bị khóa trong hạnh nhân/hạt điều; mục tiêu thanh lý $500k",
    "Aligned with supplier terms; 63.9% of 3rd-party AP is Current":
        "Phù hợp điều khoản nhà cung cấp; 63.9% AP bên thứ ba đang hiện hành",
    "Reducing DIO by 25d + DSO by 18d releases ~$1.1M working capital":
        "Giảm DIO 25 ngày + DSO 18 ngày giải phóng khoảng $1.1M vốn lưu động",
    "DOAU registered cumulative sales of $12.68M across 11 months of 2026. Monthly run-rates show three distinct phases:":
        "DOAU ghi nhận doanh thu tích lũy $12.68M trong 11 tháng năm 2026. Tốc độ doanh thu theo tháng cho thấy ba giai đoạn riêng biệt:",
    "Q1 Baseline: Opened at $1,015k (Jan) on holiday restocking, stabilizing at $702k (Feb) and $685k (Mar).":
        "Mốc Q1: Bắt đầu ở $1,015k (Th1) do bổ sung hàng kỳ nghỉ, sau đó ổn định ở $702k (Th2) và $685k (Th3).",
    "Summer Trough (May–Jul): Softened to $713k in May due to container delays and California almond harvest timing.":
        "Đáy mùa hè (Th5–Th7): Giảm xuống $713k trong tháng 5 do chậm container và thời điểm thu hoạch hạnh nhân California.",
    "Q3/Q4 Recovery (Aug–November): Climbed from $977k (Aug) to $2,601k (November) on pre-holiday retail demand.":
        "Phục hồi Q3/Q4 (Th8–Th11): Tăng từ $977k (Th8) lên $2,601k (Th11) nhờ nhu cầu bán lẻ trước kỳ nghỉ.",
    "Shifted from $1,359k (October) to $2,601k (November) as wholesale buyers built safety stock.":
        "Tăng từ $1,359k (Tháng 10) lên $2,601k (Tháng 11) khi khách mua bán sỉ xây dựng hàng dự phòng.",
    "November COGS reached $2,672k (GM (2.8%)), reflecting fixed warehouse labor absorption.":
        "Giá vốn tháng 11 đạt $2,672k (GM (2.8%)), phản ánh chi phí nhân công kho cố định được hấp thụ.",
    "Admin moved to $77k ((13.8%) MoM); selling cost at $13k (0.5% of rev) stays below the 2.1% industry median.":
        "Chi phí hành chính giảm về $77k ((13.8%) MoM); chi phí bán hàng ở $13k (0.5% doanh thu) vẫn thấp hơn mức trung vị ngành 2.1%.",
    "Core wholesale sales declined (17.9%) from $15.10M (2025) to $12.46M (2026) amid commodity deflation and pruning of uncollateralized accounts.":
        "Doanh thu bán sỉ cốt lõi giảm 17.9% từ $15.10M (2025) xuống $12.46M (2026) trong bối cảnh giảm giá hàng hóa và cắt giảm tài khoản không có tài sản đảm bảo.",
    "Total COGS fell only 21.9% ($14.40M → $13.28M), lagging the 31.6% revenue drop and compressing gross profit.":
        "Tổng giá vốn chỉ giảm 21.9% ($14.40M → $13.28M), chậm hơn mức giảm doanh thu 31.6% và làm suy giảm lợi nhuận gộp.",
    "Total OPEX rose +8.5% ($1.18M → $1.35M), elevating OPEX-to-revenue from 7.9% to 12.5% and requiring volume recovery above $1.15M/month.":
        "Tổng OPEX tăng 8.5% ($1.18M → $1.35M), đưa tỷ lệ OPEX/doanh thu từ 7.9% lên 12.5% và đòi hỏi doanh thu phục hồi trên $1.15M/tháng.",
    "Revenue scaled from Q1 ($2,402k, -3.0% GM) and Q2 ($2,665k, -7.5% GM) to Q3 ($3,654k, -4.7% GM) before Oct ($1,359k, -6.5% GM).":
        "Doanh thu tăng từ Q1 ($2,402k, GM -3.0%) và Q2 ($2,665k, GM -7.5%) lên Q3 ($3,654k, GM -4.7%), trước khi tháng 10 đạt $1,359k (GM -6.5%).",
    "Profitability in wholesale agricultural distribution depends on the spread between raw commodity procurement costs and wholesale pricing.":
        "Lợi nhuận trong phân phối nông sản bán sỉ phụ thuộc vào chênh lệch giữa chi phí mua hàng hóa thô và giá bán sỉ.",
    "Nov 2026 registered gross profit of ($72k) on revenue of $2,601k ((2.8%) GM), while Adjusted EBITDA stood at ($128k).":
        "Tháng 11/2026 ghi nhận lợi nhuận gộp ($72k) trên doanh thu $2,601k (GM (2.8%)), trong khi EBITDA điều chỉnh đạt ($128k).",
    "Direct labor fell from $1,064k to $922k, showing partial workforce flexing.":
        "Nhân công trực tiếp giảm từ $1,064k xuống $922k, cho thấy khả năng điều chỉnh lực lượng lao động một phần.",
    "Fixed factory overhead rose from $1,665k to $1,803k, driving gross margin compression from +6.7% to -6.5%.":
        "Chi phí chung nhà máy cố định tăng từ $1,665k lên $1,803k, đẩy biên lợi nhuận gộp suy giảm từ +6.7% xuống -6.5%.",
    "Sensitivity models (Fig 4) show that at Oct's $1,359k revenue, reaching +9.0% GM flips EBITDA positive (+$13k/mo); at $1,750k normalized scale, returning to 2025's +6.7% GM yields +$8k/mo EBITDA.":
        "Các mô hình độ nhạy (Hình 4) cho thấy với doanh thu tháng 10 là $1,359k, đạt GM +9.0% sẽ đưa EBITDA sang dương (+$13k/tháng); ở quy mô chuẩn hóa $1,750k, quay lại GM +6.7% của 2025 sẽ tạo EBITDA +$8k/tháng.",
    "Freight surcharges and removal of off-invoice discounts recover 2.5–3.0pp of gross margin (~$30–36k/month).":
        "Phụ thu vận tải và loại bỏ chiết khấu ngoài hóa đơn giúp phục hồi 2.5–3.0 điểm phần trăm biên lợi nhuận gộp (khoảng $30–36k/tháng).",
    "Rationalizing 120 slow-moving SKUs cuts direct COGS absorption by $180–220k annually.":
        "Hợp lý hóa 120 SKU bán chậm giúp giảm hấp thụ giá vốn trực tiếp $180–220k mỗi năm.",
    "Selling expenses fell 38.4% YoY ($406k → $256k), partially offsetting Admin cost increases (+32.7% YoY).":
        "Chi phí bán hàng giảm 38.4% YoY ($406k → $256k), bù một phần cho tăng chi phí hành chính (+32.7% YoY).",
    "Assumes fixed monthly OPEX at Oct 2026 run-rate ($109k/mo). Returning to 2025 GM (+6.7%) at $1.75M/mo restores positive EBITDA.":
        "Giả định OPEX tháng cố định theo tốc độ tháng 10/2026 ($109k/tháng). Quay lại GM 2025 (+6.7%) ở mức $1.75M/tháng sẽ khôi phục EBITDA dương.",
    "Total operating expenses in October 2026 declined 2.5% YoY to $90k (vs $88k in Oct 2025), reflecting sharp structural savings in commercial freight offset by elevated warehousing and credit provisions.":
        "Tổng chi phí hoạt động tháng 10/2026 giảm 2.5% YoY xuống $90k (so với $88k tháng 10/2025), phản ánh tiết kiệm cấu trúc mạnh trong vận tải thương mại nhưng bị bù đắp bởi chi phí kho bãi và dự phòng tín dụng cao hơn.",
    "Oct 2026 vs Oct 2025: Admin expenses rose from $72k to $77k (+6.8% YoY).":
        "Tháng 10/2026 so với tháng 10/2025: Chi phí hành chính tăng từ $72k lên $77k (+6.8% YoY).",
    "Admin Payroll remains the largest component at $29.2k (down from $37.2k in Oct 2025), while Storage Expense ($19.6k) and Bad Debts Expense ($11.1k) accounted for the YoY upward pressure.":
        "Tiền lương hành chính vẫn là thành phần lớn nhất ở $29.2k (giảm từ $37.2k tháng 10/2025), trong khi Chi phí lưu kho ($19.6k) và Chi phí nợ khó đòi ($11.1k) tạo áp lực tăng YoY.",
    "Admin OPEX peaked in Apr 2026 ($129.2k) and Jul 2026 ($117.8k) before moderating to $89.6k in Oct 2026.":
        "OPEX hành chính đạt đỉnh tháng 4/2026 ($129.2k) và tháng 7/2026 ($117.8k), trước khi giảm xuống $89.6k tháng 10/2026.",
    "Oct 2026 vs Oct 2025: Sales expenses contracted sharply from $16k to $13k (-17.3% YoY).":
        "Tháng 10/2026 so với tháng 10/2025: Chi phí bán hàng giảm mạnh từ $16k xuống $13k (-17.3% YoY).",
    "Domestic Shipping & Handling ($13.0k) and Export Shipping ($3.6k) normalized from Oct 2025's elevated logistics spend, while Commissions ($1.1k) and Postage ($1.2k) remained tightly controlled.":
        "Vận chuyển & xử lý nội địa ($13.0k) và Vận chuyển xuất khẩu ($3.6k) trở lại mức bình thường sau chi phí logistics cao tháng 10/2025, trong khi Hoa hồng ($1.1k) và Bưu phí ($1.2k) vẫn được kiểm soát chặt.",
    "Unlike 2025's volatile spikes (May $67.1k, Oct $58.2k), 2026 Sales OPEX held within a disciplined $19k–$32k band all year.":
        "Khác với các đỉnh biến động năm 2025 (Th5 $67.1k, Th10 $58.2k), OPEX bán hàng năm 2026 duy trì trong khoảng kỷ luật $19k–$32k suốt năm.",
    "Targeting $16.8k/mo in controllable savings (Cold Storage -$6.6k, Bad Debts -$8.1k, Admin/IT -$2.1k) lowers OPEX from 8.0% to 6.8% of revenue and cuts break-even volume by ~$200k/mo.":
        "Nhắm tới tiết kiệm có thể kiểm soát $16.8k/tháng (Kho lạnh -$6.6k, Nợ khó đòi -$8.1k, Hành chính/IT -$2.1k), đưa OPEX từ 8.0% xuống 6.8% doanh thu và giảm quy mô hòa vốn khoảng $200k/tháng.",
    "Consolidate outside cold-storage pallets via $500k stock liquidation":
        "Hợp nhất pallet ngoài kho lạnh thông qua thanh lý tồn kho $500k",
    "Enforce credit holds on >90d delinquent 3rd-party accounts":
        "Áp dụng khóa tín dụng với tài khoản bên thứ ba quá hạn >90 ngày",
    "Freeze non-essential G&A hiring until GM% > +3.8%":
        "Đóng băng tuyển dụng G&A không thiết yếu đến khi GM% > +3.8%",
    "Lowers monthly EBITDA break-even revenue by ~$200k/mo":
        "Giảm doanh thu hòa vốn EBITDA hàng tháng khoảng $200k",
    "Revenue generation exhibits pronounced concentration across top institutional purchasers and flagship agricultural commodity SKUs.":
        "Doanh thu có mức tập trung rõ rệt giữa các nhà mua tổ chức hàng đầu và các SKU hàng nông sản chủ lực.",
    "The top 4 accounts represent over 51% of November demand (Falcon 15.8%, DOF-VN 14.0%, Wal-Mart 11.4%, Dollarama 10.4%).":
        "4 tài khoản hàng đầu chiếm hơn 51% nhu cầu tháng 11 (Falcon 15.8%, DOF-VN 14.0%, Wal-Mart 11.4%, Dollarama 10.4%).",
    "Falcon Trading's share dropped from 40.8% (historical baseline) to 15.8%, reducing single-buyer dependency risk.":
        "Tỷ trọng Falcon Trading giảm từ 40.8% (mốc lịch sử) xuống 15.8%, giảm rủi ro phụ thuộc vào một khách hàng.",
    "Dollarama surged from 1.6% to 10.4% and DOF-Vietnam rose from 5.3% to 14.0%, broadening revenue channels.":
        "Dollarama tăng từ 1.6% lên 10.4% và DOF-Vietnam tăng từ 5.3% lên 14.0%, mở rộng kênh doanh thu.",
    "Wal-Mart remained a core anchor at 11.4% ($1,073k) with steady 30-day replenishment.":
        "Wal-Mart vẫn là trụ cột cốt lõi với 11.4% ($1,073k) và chu kỳ bổ sung 30 ngày ổn định.",
    "Out of 487 active catalog SKUs, the top 8 lines show sharp margin divergence:":
        "Trong 487 SKU danh mục đang hoạt động, 8 dòng hàng đầu cho thấy chênh lệch biên lợi nhuận lớn:",
    "Tart Cherry Bulk ($125k, 9.5% share) yields just 1.0% GM ($1k GP), whereas Almond Natural Raw ($115k, 8.7%, 16.3% GM) and Almond Dry Roasted 27/30 ($65k, 4.9%, 20.2% GM) drive core profitability.":
        "Tart Cherry Bulk ($125k, tỷ trọng 9.5%) chỉ tạo GM 1.0% ($1k GP), trong khi Almond Natural Raw ($115k, 8.7%, GM 16.3%) và Almond Dry Roasted 27/30 ($65k, 4.9%, GM 20.2%) thúc đẩy lợi nhuận cốt lõi.",
    "Management is expanding sales coverage into mid-tier regional grocery chains to further diversify account concentration and cushion against order cadence shifts from any single tier-1 buyer.":
        "Ban quản lý đang mở rộng phạm vi bán hàng tới các chuỗi bán lẻ khu vực tầm trung để đa dạng hóa tập trung tài khoản và giảm tác động khi nhịp đặt hàng của bất kỳ khách hàng cấp 1 nào thay đổi.",
    "Identifies margin-dilutive vs accretive lines":
        "Xác định dòng làm suy giảm biên lợi nhuận và dòng làm tăng biên lợi nhuận",
    "Physical inventory stands at $2.80M (39.7% of current assets), with calculated DSI averaging ~95 days versus the 60–70 day benchmark.":
        "Tồn kho thực tế đạt $2.80M (39.7% tài sản ngắn hạn), với DSI tính toán trung bình khoảng 95 ngày so với mốc chuẩn 60–70 ngày.",
    "Total inventory rose from $3.41M (Oct 2025) to $2.80M (Oct 2026) despite lower sales, tying up working capital.":
        "Tổng tồn kho tăng từ $3.41M (Th10/2025) lên $2.80M (Th10/2026) dù doanh thu giảm, làm khóa vốn lưu động.",
    "Cash fell from $1.24M to $663k as liquidity shifted into raw almond/cashew stock.":
        "Tiền mặt giảm từ $1.24M xuống $663k khi thanh khoản chuyển sang tồn kho hạnh nhân/hạt điều thô.",
    "Trade receivables edged down from $2.36M to $3.55M on tighter credit limits.":
        "Khoản phải thu thương mại giảm nhẹ từ $2.36M xuống $3.55M do hạn mức tín dụng chặt hơn.",
    "Holdings are concentrated in cold-storage California almonds, raw cashews, and dried cherry drums, driving recurring refrigeration and utility costs.":
        "Tài sản tập trung trong hạnh nhân California kho lạnh, hạt điều thô và thùng cherry khô, tạo chi phí làm lạnh và tiện ích định kỳ.",
    "Retiring 120 slow-moving SKUs with zero movement over 90 days.":
        "Loại bỏ 120 SKU bán chậm không phát sinh giao dịch trong hơn 90 ngày.",
    "Shifting non-core packaging onto vendor consignment terms.":
        "Chuyển bao bì không cốt lõi sang điều khoản ký gửi của nhà cung cấp.",
    "Executing the $580k working capital release ($200k slow-moving SKUs, $300k excess almonds/cashews, $80k consignment packaging) lowers DSI from 95d toward 75d and cuts cold-storage OPEX by $72k/yr.":
        "Thực hiện giải phóng vốn lưu động $580k ($200k SKU bán chậm, $300k hạnh nhân/hạt điều dư thừa, $80k bao bì ký gửi) giúp giảm DSI từ 95 ngày xuống khoảng 75 ngày và cắt OPEX kho lạnh $72k/năm.",
    "DOAU holds $7.03M in current assets versus $3.70M in current liabilities (NWC: $3.34M; Current Ratio: 1.90x).":
        "DOAU giữ $7.03M tài sản ngắn hạn so với $3.70M nợ ngắn hạn (NWC: $3.34M; Hệ số thanh toán hiện hành: 1.90x).",
    "Excluding $0k Interco, 1–30d (44.6%) and Current (26.8%) represent 82.0%. Top 3 customers (Falcon $215k / 17.6%, Wal-Mart $158k / 12.9%, Dollarama $141k / 11.6%) account for 42.1% (Fig 4A), while 99 Cents Stores ($100k net, $133k >90d) drives overdue risk.":
        "Không gồm $0k liên công ty, nhóm 1–30 ngày (44.6%) và hiện hành (26.8%) chiếm 82.0%. 3 khách hàng hàng đầu (Falcon $215k / 17.6%, Wal-Mart $158k / 12.9%, Dollarama $141k / 11.6%) chiếm 42.1% (Hình 4A), trong khi 99 Cents Stores ($100k ròng, $133k >90 ngày) tạo rủi ro quá hạn.",
    "Excluding $0k Interco and $0k Advances, Current (88.8%) and >90d ((33.2%)) represent 90.5%. Top 3 suppliers (Sun Valley $116k / 23.9%, Tifton Quality Peanut $55k / 11.3%, American Peanut Growers $49k / 10.2%) account for 45.4% (Fig 4B).":
        "Không gồm $0k liên công ty và $0k tạm ứng, nhóm hiện hành (88.8%) và >90 ngày ((33.2%)) chiếm 90.5%. 3 nhà cung cấp hàng đầu (Sun Valley $116k / 23.9%, Tifton Quality Peanut $55k / 11.3%, American Peanut Growers $49k / 10.2%) chiếm 45.4% (Hình 4B).",
    "BS AR $3,553k = 3rd $3,553k + Interco $0k | BS AP $2,259k = 3rd $2,259k + Interco $0k + Adv $0k":
        "BS AR $3,553k = bên thứ ba $3,553k + liên công ty $0k | BS AP $2,259k = bên thứ ba $2,259k + liên công ty $0k + tạm ứng $0k",
    "Cumulative CFO of ($872k) reflects mid-year inventory absorption (Jun trough of -$1,324k), followed by Q3 stabilization (+$356k in Sep).":
        "CFO tích lũy ($872k) phản ánh hấp thụ tồn kho giữa năm (đáy tháng 6 là -$1,324k), sau đó ổn định trong Q3 (+$356k tháng 9).",
    "Net CFI of $41k stayed near flat, deferring non-essential capex.":
        "CFI ròng $41k gần như bằng phẳng, hoãn capex không thiết yếu.",
    "Net CFF of $894k (peaking +$971k in Jun) offset mid-year operating outflows.":
        "CFF ròng $894k (đạt đỉnh +$971k tháng 6) bù đắp dòng tiền hoạt động ra giữa năm.",
    "Closing cash stands at $663k; collecting 80% of 3rd-party 1–30d AR ($1,585k) unlocks $1,268k (lifting liquidity to $1,931k).":
        "Tiền mặt cuối kỳ là $663k; thu hồi 80% AR bên thứ ba 1–30 ngày ($1,585k) sẽ giải phóng $1,268k (nâng thanh khoản lên $1,931k).",
    "Meanwhile, 74.1% ($4.31M) of the $5.81M LT debt (Fig 4) is intercompany-funded (Danway $2.82M, Dan-D-Foods Ltd $1.28M, DDP LLC $212k), limiting external bank debt to East West Bank ($1.00M) and Horseshoe ($500k).":
        "Trong khi đó, 74.1% ($4.31M) trong tổng nợ dài hạn $5.81M (Hình 4) được tài trợ liên công ty (Danway $2.82M, Dan-D-Foods Ltd $1.28M, DDP LLC $212k), giới hạn nợ ngân hàng bên ngoài ở East West Bank ($1.00M) và Horseshoe ($500k).",
    "Audited Balance Sheet Long-Term Liabilities Schedule (Oct 2026)":
        "Lịch nợ dài hạn bảng cân đối kế toán đã kiểm toán (Th10/2026)",
    "is a globally integrated producer and wholesale distributor of branded, nut-based healthy snacks, premium almonds, cashews, and food processing equipment (est. 1989, Canada; hubs in California, Vietnam, and Asia).":
        "là nhà sản xuất và nhà phân phối bán sỉ toàn cầu của các loại snack hữu ích từ hạt có thương hiệu, hạnh nhân cao cấp, hạt điều và thiết bị chế biến thực phẩm (thành lập năm 1989 tại Canada; có trung tâm tại California, Việt Nam và châu Á).",
    "Over 11 operating months in 2026, DOAU achieved cumulative turnover of":
        "Trong 11 tháng hoạt động năm 2026, DOAU đạt tổng doanh thu tích lũy",
    "487 active inventory SKUs":
        "487 SKU tồn kho đang hoạt động",
    " and 40 contracted wholesale accounts including":
        " và 40 tài khoản bán sỉ theo hợp đồng, gồm",
    "operates as a key regional supplier and wholesale distributor of processed nuts, agricultural commodities, and processing machinery.":
        "hoạt động như nhà cung cấp khu vực chủ chốt và nhà phân phối bán sỉ các loại hạt chế biến, hàng nông sản và máy móc chế biến.",
    "Over the 11-month period ending":
        "Trong kỳ 11 tháng kết thúc",
    "DOAU achieved cumulative net revenues of":
        "DOAU đạt doanh thu ròng tích lũy",
    ". While the business encountered gross margin compression earlier in Q2 due to commodity shifts,":
        ". Dù hoạt động kinh doanh gặp áp lực suy giảm biên lợi nhuận gộp ở đầu Q2 do biến động hàng hóa,",
    "results exhibited a decisive top-line rebound with monthly revenues reaching":
        "kết quả cho thấy doanh thu phục hồi mạnh với doanh thu tháng đạt",
    "Management enacted tight administrative expense controls throughout Q3, consolidating monthly overhead at":
        "Ban quản lý đã siết chặt kiểm soát chi phí hành chính trong toàn bộ Q3, đưa chi phí chung tháng về",
    ". This discipline curbed operational cash leakage while contract pricing realignments take effect across core SKUs.":
        ". Kỷ luật này hạn chế rò rỉ tiền mặt hoạt động trong khi điều chỉnh giá hợp đồng bắt đầu có hiệu lực trên các SKU cốt lõi.",
    "Deploy a credit collection taskforce to convert 80% of the":
        "Triển khai lực lượng thu hồi tín dụng để chuyển 80% của",
    "3rd-party 1–30 day receivables into cash within 25 days (+$446k cash), compressing the 118-day Tiền mặt Conversion Cycle toward <75 days.":
        "khoản phải thu bên thứ ba 1–30 ngày thành tiền mặt trong 25 ngày (+$446k tiền mặt), rút Chu kỳ chuyển đổi tiền mặt 118 ngày xuống dưới 75 ngày.",
    "DOAU registered cumulative sales of":
        "DOAU ghi nhận doanh thu tích lũy",
    " across 11 months of 2026. Thángly run-rates show three distinct phases:":
        " trong 11 tháng năm 2026. Tốc độ doanh thu theo tháng cho thấy ba giai đoạn riêng biệt:",
    "Q1 Baseline:":
        "Mốc Q1:",
    " Opened at $1,015k (Th1) on holiday restocking, stabilizing at $702k (Th2) and $685k (Th3).":
        " Bắt đầu ở $1,015k (Th1) do bổ sung hàng kỳ nghỉ, sau đó ổn định ở $702k (Th2) và $685k (Th3).",
    "Summer Trough (Th5–Th7):":
        "Đáy mùa hè (Th5–Th7):",
    " Softened to $713k in Th5 due to container delays and California almond harvest timing.":
        " Giảm xuống $713k trong tháng 5 do chậm container và thời điểm thu hoạch hạnh nhân California.",
    " Climbed from $977k (Th8) to ":
        " Tăng từ $977k (Th8) lên ",
    " (Tháng 11) on pre-holiday retail demand.":
        " (Tháng 11) nhờ nhu cầu bán lẻ trước kỳ nghỉ.",
    " Shifted from $1,359k (Tháng 10) to ":
        " Tăng từ $1,359k (Tháng 10) lên ",
    " (Tháng 11) as wholesale buyers built safety stock.":
        " (Tháng 11) khi khách mua bán sỉ xây dựng hàng dự phòng.",
    " Tháng 11 Giá vốn reached ":
        " Giá vốn tháng 11 đạt ",
    " (GM (2.8%)), reflecting fixed warehouse labor absorption.":
        " (GM (2.8%)), phản ánh chi phí nhân công kho cố định được hấp thụ.",
    " Hành chính moved to ":
        " Chi phí hành chính giảm về ",
    " ((13.8%) MoM); selling cost at $13k (0.5% of rev) stays below the 2.1% industry median.":
        " ((13.8%) MoM); chi phí bán hàng ở $13k (0.5% doanh thu) vẫn thấp hơn mức trung vị ngành 2.1%.",
    " Core wholesale sales declined (17.9%) from $15.10M (2025) to ":
        " Doanh thu bán sỉ cốt lõi giảm 17.9% từ $15.10M (2025) xuống ",
    " (2026) amid commodity deflation and pruning of uncollateralized accounts.":
        " (2026) trong bối cảnh giảm giá hàng hóa và cắt giảm tài khoản không có tài sản đảm bảo.",
    "Nguồn: P&L Statement & EBITDA Schedule (Th11 2026)":
        "Nguồn: Báo cáo P&L & lịch EBITDA (Th11 2026)",
    "Lợi nhuận trong phân phối nông sản bán sỉ phụ thuộc vào chênh lệch giữa chi phí mua hàng hóa thô và giá bán sỉ. Th11 2026 registered gross profit of":
        "Lợi nhuận trong phân phối nông sản bán sỉ phụ thuộc vào chênh lệch giữa chi phí mua hàng hóa thô và giá bán sỉ. Th11 2026 ghi nhận lợi nhuận gộp",
    " on revenue of $2,601k ((2.8%) GM), while Adjusted EBITDA stood at":
        " trên doanh thu $2,601k (GM (2.8%)), trong khi EBITDA điều chỉnh đạt",
    " Direct labor fell from $1,064k to ":
        " Nhân công trực tiếp giảm từ $1,064k xuống ",
    ", showing partial workforce flexing.":
        ", cho thấy khả năng điều chỉnh lực lượng lao động một phần.",
    " Fixed factory overhead rose from $1,665k to ":
        " Chi phí chung nhà máy cố định tăng từ $1,665k lên ",
    ", driving gross margin compression from +6.7% to -6.5%.":
        ", đẩy biên lợi nhuận gộp suy giảm từ +6.7% xuống -6.5%.",
    "Tổng chi phí hoạt động in Tháng 10 2026 declined":
        "Tổng chi phí hoạt động tháng 10/2026 giảm",
    "(so với $88k in Th10 2025), reflecting sharp structural savings in commercial freight offset by elevated warehousing and credit provisions.":
        "(so với $88k tháng 10/2025), phản ánh tiết kiệm cấu trúc mạnh trong vận tải thương mại nhưng bị bù đắp bởi chi phí kho bãi và dự phòng tín dụng cao hơn.",
    "Chi phí hành chính: +10.9% YoY on Storage & Bad Debts":
        "Chi phí hành chính: +10.9% YoY trên Chi phí lưu kho & Nợ khó đòi",
    " Hành chính expenses rose from ":
        " Chi phí hành chính tăng từ ",
    " Tiền lương hành chính remains the largest component at ":
        " Tiền lương hành chính vẫn là thành phần lớn nhất ở ",
    " (down from $37.2k in Th10 2025), while ":
        " (giảm từ $37.2k tháng 10/2025), trong khi ",
    " accounted for the YoY upward pressure.":
        " tạo áp lực tăng YoY.",
    "Chi phí bán hàng: -67.2% YoY Freight & Logistics Efficiency":
        "Chi phí bán hàng: Hiệu quả vận tải & logistics -67.2% YoY",
    " Chi phí bán hàng giảm mạnh from ":
        " Chi phí bán hàng giảm mạnh từ ",
    " in controllable savings (Cold Storage -$6.6k, Bad Debts -$8.1k, Hành chính/IT -$2.1k) lowers OPEX from 8.0% to 6.8% of revenue and cuts break-even volume by ~$200k/mo.":
        " trong tiết kiệm có thể kiểm soát (Kho lạnh -$6.6k, Nợ khó đòi -$8.1k, Hành chính/IT -$2.1k) làm giảm OPEX từ 8.0% xuống 6.8% doanh thu và cắt quy mô hòa vốn khoảng $200k/tháng.",
    "Nguồn: Bán hàng Sổ cái & Master Accounts":
        "Nguồn: Sổ cái bán hàng & tài khoản chính",
    "Nguồn: Pivot Historical so với Bán hàng Sổ cái (Th11 2026)":
        "Nguồn: Dữ liệu lịch sử pivot so với sổ cái bán hàng (Th11 2026)",
    " Falcon Trading's share dropped from ":
        " Tỷ trọng Falcon Trading giảm từ ",
    " (historical baseline) to ":
        " (mốc lịch sử) xuống ",
    ", reducing single-buyer dependency risk.":
        ", giảm rủi ro phụ thuộc vào một khách hàng.",
    " Dollarama surged from ":
        " Dollarama tăng từ ",
    " to ":
        " lên ",
    " and DOF-Vietnam rose from ":
        " và DOF-Vietnam tăng từ ",
    ", broadening revenue channels.":
        ", mở rộng kênh doanh thu.",
    " Wal-Th3t remained a core anchor at ":
        " Wal-Mart vẫn là trụ cột cốt lõi với ",
    " ($1,073k) with steady 30-day replenishment.":
        " ($1,073k) và chu kỳ bổ sung 30 ngày ổn định.",
    "Tart Cherry Bulk ($125k, 9.5% share)":
        "Tart Cherry Bulk ($125k, tỷ trọng 9.5%)",
    " yields just ":
        " chỉ tạo ",
    "Almond Natural Raw ($115k, 8.7%, 16.3% GM)":
        "Almond Natural Raw ($115k, 8.7%, GM 16.3%)",
    " and ":
        " và ",
    " drive core profitability.":
        " thúc đẩy lợi nhuận cốt lõi.",
    "Nguồn: Physical Hàng tồn kho Audit (Th11 2026)":
        "Nguồn: Kiểm tra tồn kho thực tế (Th11 2026)",
    "% Assets":
        "% Tài sản",
    "Nguồn: Balance Sheet Hàng tồn kho Schedule":
        "Nguồn: Lịch tồn kho bảng cân đối kế toán",
    "Physical inventory stands at ":
        "Tồn kho thực tế đạt ",
    " (39.7% of current assets), with calculated DSI averaging ~95 days versus the 60–70 day benchmark.":
        " (39.7% tài sản ngắn hạn), với DSI tính toán trung bình khoảng 95 ngày so với mốc chuẩn 60–70 ngày.",
    " Tổng inventory rose from $3.41M (Th10 2025) to ":
        " Tổng tồn kho tăng từ $3.41M (Th10 2025) lên ",
    " (Th10 2026) despite lower sales, tying up working capital.":
        " (Th10 2026) dù doanh thu giảm, làm khóa vốn lưu động.",
    " Tiền mặt fell from $1.24M to ":
        " Tiền mặt giảm từ $1.24M xuống ",
    " as liquidity shifted into raw almond/cashew stock.":
        " khi thanh khoản chuyển sang tồn kho hạnh nhân/hạt điều thô.",
    " Trade receivables edged down from $2.36M to ":
        " Khoản phải thu thương mại giảm nhẹ từ $2.36M xuống ",
    " on tighter credit limits.":
        " do hạn mức tín dụng chặt hơn.",
    " Executing the ":
        " Thực hiện ",
    " working capital release ($200k slow-moving SKUs, $300k excess almonds/cashews, $80k consignment packaging) lowers DSI from 95d toward 75d and cuts cold-storage OPEX by $72k/yr.":
        " giải phóng vốn lưu động ($200k SKU bán chậm, $300k hạnh nhân/hạt điều dư thừa, $80k bao bì ký gửi) giúp giảm DSI từ 95 ngày xuống khoảng 75 ngày và cắt OPEX kho lạnh $72k/năm.",
    "Hình 4. Vòng quay tồn kho (DSI) & $500k Working Capital Release Tracker":
        "Hình 4. Vòng quay tồn kho (DSI) & theo dõi giải phóng vốn lưu động $500k",
    "120 SKUs (>90d zero movement)":
        "120 SKU (>90 ngày không phát sinh giao dịch)",
    "-$6k/mo cold-storage carrying cost":
        "-$6k/tháng chi phí lưu kho lạnh",
    "Reduces DSI from 95d toward 75d":
        "Giảm DSI từ 95 ngày xuống khoảng 75 ngày",
    "Non-core bags & cartons":
        "Túi & thùng không cốt lõi",
    "Eliminates upfront procurement cash":
        "Loại bỏ tiền mua hàng trả trước",
    "487 Active SKUs":
        "487 SKU đang hoạt động",
    "+$580k Tiền mặt & -$72k/yr Storage":
        "+$580k tiền mặt & -$72k/năm lưu kho",
    "DOAU holds ":
        "DOAU giữ ",
    " in current assets versus ":
        " tài sản ngắn hạn so với ",
    " in current liabilities (NWC: ":
        " nợ ngắn hạn (NWC: ",
    " Excluding $0k Interco, ":
        " Không gồm $0k liên công ty, ",
    " and ":
        " và ",
    " represent 82.0%. Top 3 customers (":
        " chiếm 82.0%. 3 khách hàng hàng đầu (",
    ") account for 42.1% (Hình 4A), while ":
        ") chiếm 42.1% (Hình 4A), trong khi ",
    " drives overdue risk.":
        " tạo rủi ro quá hạn.",
    " Excluding $0k Interco and $0k Advances, ":
        " Không gồm $0k liên công ty và $0k tạm ứng, ",
    " represent 90.5%. Top 3 suppliers (":
        " chiếm 90.5%. 3 nhà cung cấp hàng đầu (",
    ") account for 45.4% (Hình 4B).":
        ") chiếm 45.4% (Hình 4B).",
    " Cumulative CFO of ":
        " CFO tích lũy ",
    " reflects mid-year inventory absorption (Th6 trough of -$1,324k), followed by Q3 stabilization (+$356k in Th9).":
        " phản ánh hấp thụ tồn kho giữa năm (đáy tháng 6 là -$1,324k), sau đó ổn định trong Q3 (+$356k tháng 9).",
    " Ròng CFI of ":
        " CFI ròng ",
    " stayed near flat, deferring non-essential capex.":
        " gần như bằng phẳng, hoãn capex không thiết yếu.",
    " Ròng CFF of ":
        " CFF ròng ",
    " (peaking +$971k in Th6) offset mid-year operating outflows.":
        " (đạt đỉnh +$971k tháng 6) bù đắp dòng tiền hoạt động ra giữa năm.",
    "Closing cash stands at ":
        "Tiền mặt cuối kỳ là ",
    "; collecting 80% of 3rd-party 1–30d AR ($1,585k) unlocks ":
        "; thu hồi 80% AR bên thứ ba 1–30 ngày ($1,585k) sẽ giải phóng ",
    " (lifting liquidity to ":
        " (nâng thanh khoản lên ",
    "). Meanwhile, ":
        "). Trong khi đó, ",
    " of the $5.81M LT debt (Hình 4) is intercompany-funded (Danway $2.82M, Dan-D-Foods Ltd $1.28M, DDP LLC $212k), limiting external bank debt to East West Bank ($1.00M) and Horseshoe ($500k).":
        " trong tổng nợ dài hạn $5.81M (Hình 4) được tài trợ liên công ty (Danway $2.82M, Dan-D-Foods Ltd $1.28M, DDP LLC $212k), giới hạn nợ ngân hàng bên ngoài ở East West Bank ($1.00M) và Horseshoe ($500k).",
    "East West Bank (Loan #1)":
        "East West Bank (Khoản vay #1)",
    "East West Bank (Loan #2)":
        "East West Bank (Khoản vay #2)",
    " 3rd-party 1–30 day receivables thành cash trong vòng 25 days (+$446k cash), compressing  118-day Tiền mặt Conversion Cycle toward <75 days.":
        " khoản phải thu bên thứ ba 1–30 ngày thành tiền mặt trong vòng 25 ngày (+$446k tiền mặt), rút chu kỳ chuyển đổi tiền mặt 118 ngày xuống dưới 75 ngày.",
    " trên 11 months của 2026. Thángly run-rates show three distinct phases:":
        " trong 11 tháng năm 2026. Tốc độ doanh thu theo tháng cho thấy ba giai đoạn riêng biệt:",
    " Opened tại $1,015k (Th1) on holiday restocking, stabilizing tại $702k (Th2) và $685k (Th3).":
        " Bắt đầu ở $1,015k (Th1) do bổ sung hàng kỳ nghỉ, sau đó ổn định ở $702k (Th2) và $685k (Th3).",
    "Summer Trough (Th5–Th7):":
        "Đáy mùa hè (Th5–Th7):",
    " Softened lên $713k trong Th5 do lên container delays và California almond harvest timing.":
        " Giảm xuống $713k trong tháng 5 do chậm container và thời điểm thu hoạch hạnh nhân California.",
    " (Tháng 11) on pre-holiday retail demand.":
        " (Tháng 11) nhờ nhu cầu bán lẻ trước kỳ nghỉ.",
    " (Tháng 11) như wholesale buyers built safety stock.":
        " (Tháng 11) khi khách mua bán sỉ xây dựng hàng dự phòng.",
    " Tháng 11 Giá vốn reached ":
        " Giá vốn tháng 11 đạt ",
    " Hành chính moved lên ":
        " Chi phí hành chính chuyển về ",
    "Nguồn: P&L Statement & EBITDA Schedule (Th11 2026)":
        "Nguồn: Báo cáo P&L & lịch EBITDA (Th11 2026)",
    "Th11 2026 registered gross profit của ":
        "Th11 2026 ghi nhận lợi nhuận gộp ",
    "Tổng chi phí hoạt động trong Tháng 10 2026 declined":
        "Tổng chi phí hoạt động trong tháng 10/2026 giảm",
    "(so với $88k trong Th10 2025), reflecting sharp structural savings trong commercial freight offset bởi elevated warehousing và credit provisions.":
        "(so với $88k tháng 10/2025), phản ánh tiết kiệm cấu trúc mạnh trong vận tải thương mại nhưng bị bù đắp bởi chi phí kho bãi và dự phòng tín dụng cao hơn.",
    "Chi phí hành chính: +10.9% YoY on Storage & Bad Debts":
        "Chi phí hành chính: +10.9% YoY trên Chi phí lưu kho & Nợ khó đòi",
    " Hành chính expenses rose từ ":
        " Chi phí hành chính tăng từ ",
    " Tiền lương hành chính remains  largest component tại ":
        " Tiền lương hành chính vẫn là thành phần lớn nhất ở ",
    "Chi phí bán hàng: -67.2% YoY Freight & Logistics Efficiency":
        "Chi phí bán hàng: Hiệu quả vận tải & logistics -67.2% YoY",
    " trong controllable savings (Cold Storage -$6.6k, Bad Debts -$8.1k, Hành chính/IT -$2.1k) lowers OPEX từ 8.0% lên 6.8% của revenue và cuts break-even volume bởi ~$200k/mo.":
        " trong tiết kiệm có thể kiểm soát (Kho lạnh -$6.6k, Nợ khó đòi -$8.1k, Hành chính/IT -$2.1k) làm giảm OPEX từ 8.0% xuống 6.8% doanh thu và cắt quy mô hòa vốn khoảng $200k/tháng.",
    "Nguồn: Bán hàng Sổ cái & Master Accounts":
        "Nguồn: Sổ cái bán hàng & tài khoản chính",
    "Nguồn: Pivot Historical so với Bán hàng Sổ cái (Th11 2026)":
        "Nguồn: Dữ liệu lịch sử pivot so với sổ cái bán hàng (Th11 2026)",
    " Wal-Th3t remained a core anchor tại ":
        " Wal-Mart vẫn là trụ cột cốt lõi với ",
    "Nguồn: Physical Hàng tồn kho Audit (Th11 2026)":
        "Nguồn: Kiểm tra tồn kho thực tế (Th11 2026)",
    "Nguồn: Balance Sheet Hàng tồn kho Schedule":
        "Nguồn: Lịch tồn kho bảng cân đối kế toán",
    " Tổng inventory rose từ $3.41M (Th10 2025) lên ":
        " Tổng tồn kho tăng từ $3.41M (Th10 2025) lên ",
    " (Th10 2026) despite lower sales, tying lên working capital.":
        " (Th10 2026) dù doanh thu giảm, làm khóa vốn lưu động.",
    " Tiền mặt fell từ $1.24M lên ":
        " Tiền mặt giảm từ $1.24M xuống ",
    "Hình 4. Vòng quay tồn kho (DSI) & $500k Working Capital Release Tracker":
        "Hình 4. Vòng quay tồn kho (DSI) & theo dõi giải phóng vốn lưu động $500k",
    "+$580k Tiền mặt & -$72k/yr Storage":
        "+$580k tiền mặt & -$72k/năm lưu kho",
    ") account cho 42.1% (Hình 4A), trong khi ":
        ") chiếm 42.1% (Hình 4A), trong khi ",
    ") account cho 45.4% (Hình 4B).":
        ") chiếm 45.4% (Hình 4B).",
    "Hình 1. Tài sản cố định & Lịch Capex":
        "Hình 1. Tài sản cố định & lịch chi đầu tư vốn",
    "Dòng tiền đầu tư ròng (CFI/Capex)":
        "Dòng tiền đầu tư ròng (CFI/chi đầu tư vốn)",
    " reflects mid-year inventory absorption (Th6 trough của -$1,324k), followed bởi Q3 stabilization (+$356k trong Th9).":
        " phản ánh hấp thụ tồn kho giữa năm (đáy tháng 6 là -$1,324k), sau đó ổn định trong Q3 (+$356k tháng 9).",
    " (peaking +$971k trong Th6) offset mid-year operating outflows.":
        " (đạt đỉnh +$971k tháng 6) bù đắp dòng tiền hoạt động ra giữa năm.",
    " của  $5.81M LT debt (Hình 4) là intercompany-funded (Danway $2.82M, Dan-D-Foods Ltd $1.28M, DDP LLC $212k), limiting external bank debt lên East West Bank ($1.00M) và Horseshoe ($500k).":
        " trong tổng nợ dài hạn $5.81M (Hình 4) được tài trợ liên công ty (Danway $2.82M, Dan-D-Foods Ltd $1.28M, DDP LLC $212k), giới hạn nợ ngân hàng bên ngoài ở East West Bank ($1.00M) và Horseshoe ($500k).",
    "Nguồn: Monthly Doanh thu Ledgers":
        "Nguồn: Sổ cái doanh thu theo tháng",
    " trên 11 tháng của 2026. Monthly tốc độ cho thấy ba riêng biệt giai đoạn:":
        " trong 11 tháng năm 2026. Tốc độ doanh thu theo tháng cho thấy ba giai đoạn riêng biệt:",
    "Summer đáy (Th5–Th7):":
        "Đáy mùa hè (Th5–Th7):",
    " giảm lên $713k trong Th5 do lên container chậm và California almond thu hoạch thời điểm.":
        " giảm xuống $713k trong tháng 5 do container chậm và thời điểm thu hoạch hạnh nhân California.",
    "Nguồn: Aggregated Monthly P&L Sổ cái (007-DOAU Data)":
        "Nguồn: Sổ cái P&L tổng hợp theo tháng (007-DOAU Data)",
    " Targeting ":
        " Nhắm tới ",
    " trong có thể kiểm soát tiết kiệm (Cold lưu kho -$6.6k, Bad Debts -$8.1k, Hành chính/IT -$2.1k) giảm OPEX từ 8.0% lên 6.8% của Doanh thu và cắt hòa vốn volume bởi ~$200k/mo.":
        " trong tiết kiệm có thể kiểm soát (Kho lạnh -$6.6k, Nợ khó đòi -$8.1k, Hành chính/IT -$2.1k) làm giảm OPEX từ 8.0% xuống 6.8% doanh thu và cắt quy mô hòa vốn khoảng $200k/tháng.",
    "Raisin, California Org":
        "Nho khô, California hữu cơ",
    "Tart Cherry Bulk ($125k, tỷ trọng 9.5%)":
        "Cherry chua số lượng lớn ($125k, tỷ trọng 9.5%)",
    "Raisin, California Organic 12x2.5lb":
        "Nho khô, California hữu cơ 12x2.5lb",
    "Nguồn: Monthly Indirect Dòng tiền Sổ cái (2026)":
        "Nguồn: Sổ cái dòng tiền gián tiếp theo tháng (2026)",
    " phản ánh giữa năm Hàng tồn kho absorption (Th6 đáy của -$1,324k), sau đó bởi Q3 ổn định (+$356k trong Th9).":
        " phản ánh hấp thụ tồn kho giữa năm (đáy tháng 6 là -$1,324k), sau đó ổn định trong Q3 (+$356k tháng 9).",
    "Source: Monthly Revenue Ledgers":
        "Nguồn: Sổ cái doanh thu theo tháng",
    "Source: Aggregated Monthly P&L Ledger (007-DOAU Data)":
        "Nguồn: Sổ cái P&L tổng hợp theo tháng (007-DOAU Data)",
    "Source: Monthly Indirect Cash Flow Ledger (2026)":
        "Nguồn: Sổ cái dòng tiền gián tiếp theo tháng (2026)",
    " across 11 months of 2026. Monthly run-rates show three distinct phases:":
        " trong 11 tháng năm 2026. Tốc độ doanh thu theo tháng cho thấy ba giai đoạn riêng biệt:",
    "Summer Trough (May–Jul):":
        "Đáy mùa hè (Th5–Th7):",
    " Softened to $713k in May due to container delays and California almond harvest timing.":
        " Giảm xuống $713k trong tháng 5 do container chậm và thời điểm thu hoạch hạnh nhân California.",
    " in controllable savings (Cold Storage -$6.6k, Bad Debts -$8.1k, Admin/IT -$2.1k) lowers OPEX from 8.0% to 6.8% of revenue and cuts break-even volume by ~$200k/mo.":
        " trong tiết kiệm có thể kiểm soát (Kho lạnh -$6.6k, Nợ khó đòi -$8.1k, Hành chính/IT -$2.1k) làm giảm OPEX từ 8.0% xuống 6.8% doanh thu và cắt quy mô hòa vốn khoảng $200k/tháng.",
    " reflects mid-year inventory absorption (Jun trough of -$1,324k), followed by Q3 stabilization (+$356k in Sep).":
        " phản ánh hấp thụ tồn kho giữa năm (đáy tháng 6 là -$1,324k), sau đó ổn định trong Q3 (+$356k tháng 9).",
    "Page": "Trang",
    "Oct": "Th10",
    "Nov": "Th11",
    "Jan": "Th1",
    "Feb": "Th2",
    "Mar": "Th3",
    "Apr": "Th4",
    "May": "Th5",
    "Jun": "Th6",
    "Jul": "Th7",
    "Aug": "Th8",
    "Sep": "Th9",
    "Dec": "Th12",
}


VI_WORD_TRANSLATIONS = {
    "the": "",
    "and": "và",
    "of": "của",
    "from": "từ",
    "to": "đến",
    "with": "với",
    "for": "cho",
    "while": "trong khi",
    "as": "như",
    "by": "bởi",
    "at": "tại",
    "in": "trong",
    "across": "trên",
    "over": "hơn",
    "into": "thành",
    "within": "trong vòng",
    "throughout": "trong suốt",
    "before": "trước",
    "after": "sau",
    "due": "do",
    "than": "hơn",
    "above": "trên",
    "below": "dưới",
    "through": "qua",
    "all": "tất cả",
    "out": "ra",
    "up": "lên",
    "down": "xuống",
    "is": "là",
    "are": "là",
    "was": "là",
    "were": "là",
    "be": "là",
    "has": "có",
    "have": "có",
    "had": "đã có",
    "this": "này",
    "that": "đó",
    "these": "những",
    "those": "những",
    "which": "mà",
    "but": "nhưng",
    "if": "nếu",
    "not": "không",
    "no": "không",
    "only": "chỉ",
    "more": "hơn",
    "less": "ít hơn",
    "most": "phần lớn",
    "other": "khác",
    "such": "như vậy",
    "both": "cả hai",
    "each": "mỗi",
    "every": "mọi",
    "cash": "tiền mặt",
    "days": "ngày",
    "receivables": "khoản phải thu",
    "toward": "hướng tới",
    "gross": "gộp",
    "profit": "lợi nhuận",
    "registered": "ghi nhận",
    "freight": "vận tải",
    "storage": "lưu kho",
    "break-even": "hòa vốn",
    "commercial": "thương mại",
    "component": "thành phần",
    "controllable": "có thể kiểm soát",
    "credit": "tín dụng",
    "cuts": "cắt",
    "declined": "giảm",
    "elevated": "cao",
    "expenses": "chi phí",
    "largest": "lớn nhất",
    "lowers": "giảm",
    "offset": "bù đắp",
    "provisions": "dự phòng",
    "reflecting": "phản ánh",
    "remains": "vẫn",
    "revenue": "doanh thu",
    "rose": "tăng",
    "accounts": "tài khoản",
    "historical": "lịch sử",
    "raw": "thô",
    "stock": "tồn kho",
    "anchor": "trụ cột",
    "core": "cốt lõi",
    "remained": "vẫn",
    "almonds": "hạnh nhân",
    "capital": "vốn",
    "physical": "thực tế",
    "release": "giải phóng",
    "schedule": "lịch",
    "working": "lưu động",
    "despite": "dù",
    "fell": "giảm",
    "inventory": "tồn kho",
    "lower": "thấp hơn",
    "sales": "bán hàng",
    "tying": "khóa",
    "account": "tài khoản",
    "bank": "ngân hàng",
    "debt": "nợ",
    "external": "bên ngoài",
    "followed": "sau đó",
    "intercompany-funded": "tài trợ liên công ty",
    "limiting": "giới hạn",
    "mid-year": "giữa năm",
    "operating": "hoạt động",
    "outflows": "dòng tiền ra",
    "peaking": "đạt đỉnh",
    "reflects": "phản ánh",
    "stabilization": "ổn định",
    "trough": "đáy",
    "capex": "chi đầu tư vốn",
    "cycle": "chu kỳ",
    "compressing": "rút",
    "conversion": "chuyển đổi",
    "months": "tháng",
    "run-rates": "tốc độ",
    "show": "cho thấy",
    "three": "ba",
    "distinct": "riêng biệt",
    "phases": "giai đoạn",
    "opened": "bắt đầu",
    "holiday": "kỳ nghỉ",
    "restocking": "bổ sung hàng",
    "stabilizing": "ổn định",
    "softened": "giảm",
    "container": "container",
    "delays": "chậm",
    "harvest": "thu hoạch",
    "timing": "thời điểm",
    "climbed": "tăng",
    "pre-holiday": "trước kỳ nghỉ",
    "retail": "bán lẻ",
    "demand": "nhu cầu",
    "shifted": "tăng",
    "wholesale": "bán sỉ",
    "buyers": "người mua",
    "built": "xây dựng",
    "safety": "dự phòng",
    "reached": "đạt",
    "moved": "chuyển",
    "selling": "bán hàng",
    "cost": "chi phí",
    "stays": "vẫn",
    "below": "dưới",
    "industry": "ngành",
    "median": "trung vị",
    "declined": "giảm",
    "commercial": "thương mại",
    "reflecting": "phản ánh",
    "sharp": "mạnh",
    "structural": "cấu trúc",
    "savings": "tiết kiệm",
    "offset": "bù đắp",
    "warehousing": "kho bãi",
}


_ORDERED_TRANSLATIONS = tuple(
    sorted(VI_TRANSLATIONS.items(), key=lambda item: len(item[0]), reverse=True)
)


def _translate_text(text: str) -> str:
    for english, vietnamese in _ORDERED_TRANSLATIONS:
        if re.fullmatch(r"\w+", english):
            text = re.sub(
                rf"\b{re.escape(english)}\b",
                vietnamese,
                text,
                flags=re.IGNORECASE,
            )
        else:
            text = text.replace(english, vietnamese)
    for english, vietnamese in VI_WORD_TRANSLATIONS.items():
        text = re.sub(
            rf"\b{re.escape(english)}\b",
            vietnamese,
            text,
            flags=re.IGNORECASE,
        )
    return text


class _VietnameseHTMLParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._style_depth = 0

    def handle_starttag(self, tag: str, attrs) -> None:
        self.parts.append(self.get_starttag_text() or "")
        if tag == "style":
            self._style_depth += 1

    def handle_startendtag(self, tag: str, attrs) -> None:
        self.parts.append(self.get_starttag_text() or "")

    def handle_endtag(self, tag: str) -> None:
        self.parts.append(f"</{tag}>")
        if tag == "style" and self._style_depth:
            self._style_depth -= 1

    def handle_data(self, data: str) -> None:
        if self._style_depth:
            self.parts.append(data)
        else:
            self.parts.append(escape(_translate_text(data), quote=False))

    def handle_entityref(self, name: str) -> None:
        self.parts.append(f"&{name};")

    def handle_charref(self, name: str) -> None:
        self.parts.append(f"&#{name};")

    def handle_comment(self, data: str) -> None:
        self.parts.append(f"<!--{data}-->")

    def handle_decl(self, decl: str) -> None:
        self.parts.append(f"<!{decl}>")

    def handle_pi(self, data: str) -> None:
        self.parts.append(f"<?{data}>")


def translate_report_html(html: str) -> str:
    """Translate visible report text while preserving markup and CSS."""
    parser = _VietnameseHTMLParser()
    parser.feed(html)
    parser.close()
    translated = "".join(parser.parts)
    return translated.replace('<html lang="en">', '<html lang="vi">')
