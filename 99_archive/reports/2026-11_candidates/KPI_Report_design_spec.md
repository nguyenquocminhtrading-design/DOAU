# Strategic KPI Report – Design Spec cho AI Agent

Mục tiêu: dựng lại deck 12 slide "Strategic KPI Report – Openform Agency" bằng **Python (python-pptx) hoặc HTML**, giữ nguyên giao diện nhưng **mọi chữ và số đều sửa được**, biểu đồ và gauge cập nhật theo số liệu.
File tham chiếu đã hoàn chỉnh: `KPI_Report_editable.html` (mọi slide đã dựng, dùng làm chuẩn đối chiếu).

## 0. Quy tắc bắt buộc
1. **Không dùng ảnh chụp cho chữ, số, gauge, donut, thanh tiến độ, biểu đồ.** Bản gốc dùng ảnh PNG cho các biểu đồ này nên không sửa được. Hãy vẽ lại bằng:
   - PPTX: native chart (`add_chart`: bar, pie, doughnut), shape (`ROUNDED_RECTANGLE`, `BLOCK_ARC`, `OVAL`, `FREEFORM`), text box.
   - HTML: SVG + CSS, `contenteditable`, JS cập nhật khi nhập số.
2. Mỗi giá trị hiển thị là **một text box riêng**, tách khỏi nhãn, để sửa độc lập.
3. Chỉ ảnh chụp thật (5 ảnh stock) được là ảnh. Mọi decor khác (vòng tròn, chấm, thanh) là shape vector.
4. Mọi thứ nằm trong canvas **20 × 11.25 in (16:9)**. HTML dùng 1 in = 96 px, tức 1920 × 1080 px. Cỡ chữ: `px = pt × 4/3`.
5. Không để chữ tràn ra khỏi box. Font gốc (Prachason Neue) hẹp hơn Inter, nên cần chừa ~10% bề ngang.

## 1. Design tokens
| Token | Hex | Dùng cho |
|---|---|---|
| navy | `#133179` | chữ chính, nền slide 1/2/12, thẻ tối, thanh đáy |
| blue | `#438DD2` | thẻ nhấn, vòng tròn decor, phần "Actual", thanh sáng |
| mid | `#0F64B4` | lát pie thứ 2, dải phễu thứ 2 |
| light | `#ADD0F1` | track của gauge/thanh, viền thẻ, lát pie thứ 4 |
| pale | `#EAF3FC` | nền thẻ KPI sáng |
| white | `#FFFFFF` | nền slide sáng, chữ trên nền navy |

**Font**: gốc Prachason Neue (Light cho tiêu đề, Regular/Medium/Bold cho thân). Thay thế web: **Inter** 300/400/500/700.

| Vai trò | Cỡ (pt) | Weight | Ghi chú |
|---|---|---|---|
| Tiêu đề bìa | 141 | 300 | trắng, 2 dòng, line-height 1.0 |
| "Thank You" | 150–170 | 300 | trắng, 1 dòng |
| Tiêu đề slide | 96 (84 nếu dài, như slide 6) | 300 | navy, line-height 1.0, letter-spacing -0.02em |
| Số KPI lớn | 34–39 | 700 | navy hoặc trắng |
| Tiêu đề nhóm ("Portfolio Impact:") | 22 | 700, gạch chân | |
| Thân, nhãn | 17–21 | 400 | |
| Brand "Openform Agency" | 22 | 400 | góc trên trái (1.32, 0.95) mọi slide |

## 2. Thành phần dùng lại
- **Thanh đáy**: dải blue toàn chiều ngang `y=10.93, h=0.32`; khối navy `x=-0.4→8.5, y=10.7, h=0.55`, bo góc trên-phải 0.3 in. Slide 7 chỉ có dải blue. Slide 2 chỉ có dải blue. Slide 12 khối navy dài tới x≈14.
- **Vòng tròn decor (ring)**: hình tròn blue có lỗ tròn bên trong, thường bị cắt bởi mép slide (góc trên-phải hoặc dưới-phải). Dùng `BLOCK_ARC`/`DONUT` (PPTX) hoặc `radial-gradient` (HTML).
- **Lưới chấm (dots)**: pattern chấm nhỏ màu light, 0.6–1.4 in, đặt cạnh tiêu đề.
- **Thẻ (card)**: bo góc 0.3–0.45 in; thẻ sáng nền pale + viền 2 px light; thẻ nhấn nền blue; thẻ tối nền navy.
- **Icon chip**: ô vuông bo góc 0.68 in, nền trắng + glyph blue (trên thẻ blue/navy) hoặc nền blue + glyph trắng (trên thẻ sáng), hoặc nền trắng viền navy (danh sách).
- **Gauge nửa vòng**: cung 180°, track light, phần giá trị navy, nét dày. Bind với text giá trị: `dash = value/100`.
- **Donut**: track light hoặc blue, phần giá trị navy hoặc trắng, bắt đầu từ 12 giờ, chạy thuận chiều kim đồng hồ.
- **Thanh tiến độ**: pill cao 0.2 in, track light, fill navy (hoặc blue trên nền navy), rộng = value%.
- **Ảnh bo góc**: `object-fit: cover`, bo 0.35–0.4 in.

## 3. Chi tiết từng slide
Toạ độ là (x, y, w, h) tính bằng inch từ góc trên-trái.

### Slide 1 – Bìa
- **Nền**: navy cho vùng trên (0,0,20,7.12), trắng bên dưới.
- Brand trắng (1.32,0.95) + đường kẻ ngang trắng (4.14,1.31,w6.03). Ô viền trắng "Reporting Period / January – December 2030" (10.52,0.86,3.15×0.79), chữ 15 pt.
- Tiêu đề "Strategic / KPI Report" 141 pt trắng, bắt đầu (1.23,~1.35). Phụ đề "Performance Review & Business Growth Analysis" 31 pt trắng (1.32,5.83).
- Bên phải: khối blue bo góc (13.83,1.55,4.78×5.6) làm khung; ảnh chân dung (15.66,0.86,3.7×5.92) bo 0.4 (ảnh: tay cầm tablet cạnh laptop có dashboard); ring blue (đường kính ~2.06) tại (11.6,4.44).
- Khối navy góc dưới-phải (13.83,8.92→) bo góc trên-trái, chứa "Prepared For:" (14.5,9.43) 22 pt đậm, "Executive Management Team" 20 pt, "Date: 29 December 2030" 15 pt.
- 3 thẻ trắng viền light 2.7×2.7 tại y=7.57, x = 1.27 / 4.48 / 7.68: nhãn + giá trị ở trên (17 pt đậm), mini chart bên dưới.
  - Revenue Growth **+14.2%** (mini bar chart tăng dần), Annual Revenue **$48.3M** (mini area chart), KPI Achievement **92%** (donut, số ở giữa).

### Slide 2 – Table of Contents
- **Nền navy toàn trang**. Tiêu đề "Table of / Contents" trắng 96 pt (1.3,2.1).
- Ring light (đường kính ~1.6) tại (8.4,2.7). Ring blue cắt ở góc dưới-phải.
- Hai cột, mỗi dòng: số "01." (21 pt) | tên | số trang | mũi tên ↗ | đường kẻ trắng mờ dưới dòng (rộng 6).
  - Cột trái x=1.3 (tên +0.9, trang +5.8, mũi tên +6.5), y = 6.0, 7.0, 7.9, 8.9.
  - Cột phải x=11.1, y = 4.0, 5.0, 5.9, 6.9, 7.9, 8.9.
- Nội dung: 01 Executive Summary 03 · 02 Annual Revenue Target 04 · 03 Additional Key KPI Performance 05 · 04 Additional Key KPI Performance 06 · 05 Social Media Engagement 07 · 06 Team & Employee Performance 08 · 07 ESG & Sustainability Metrics 09 · 08 Key Insights 10 · 09 Strategic Priorities & Action Plan 11 · 10 Thank You 12.
- (Mục 03 và 04 trùng tên trong bản gốc; nên đổi mục 04 thành "Portfolio Composition" nếu người dùng đồng ý.)

### Slide 3 – Executive Summary
- Tiêu đề 2 dòng (1.3,2.1). Ring light nhỏ (8.6,1.9, r≈0.8). Đoạn mô tả 20 pt lorem ipsum (9.3,3.0,w9.5).
- **Bảng "Performance Highlights"**: panel navy (1.2,5.6,17.6×4.7) bo 0.35. Nhãn trắng bo phải (1.2,6.0,5.8×0.8) chữ navy đậm "Performance Highlights:".
- Tiêu đề cột "KPI" (2.3,7.1) và "Result" (9.3,7.1), trắng đậm.
- 4 hàng, bước 0.55 in, bắt đầu y=7.65: nhãn trắng x=2.3 | thanh tiến độ x=9.3,w5.9 (track light, fill blue) | giá trị trắng đậm x=15.6 | đường kẻ trắng 30% dưới hàng.

| Hàng | Giá trị |
|---|---|
| Annual Revenue Achievement | 94.6% |
| Operating Margin | 22.8% |
| Employee Retention | 91% |
| Overall KPI Achievement | 92% |

### Slide 4 – Annual Revenue Target
- Tiêu đề 1 dòng 96 pt (1.32,1.95), cần rộng ≥15.5 in. Ring blue lớn bị cắt ở mép phải (tâm ~19.6,2.7).
- **2 thẻ blue** (1.33,4.2) và (4.83,4.2), 3.1×2.7, bo 0.45: icon chip trắng, nhãn trắng 17 pt, số 34.6 pt đậm, mô tả 17 pt.
  - Revenue Growth **+14.2%** – "Year - over - Year Growth"; Target Achievement **94.6%** – "Annual Target Reached".
- **Thẻ trắng viền blue** (1.32,7.22,6.62×2.7): icon chip blue, "Revenue Target", **$48.3M** (34.6 pt), "of $51.0M Target", gạch navy ngắn; donut lớn (5.14,7.32, Ø2.49) "Achieved **94%**" (track blue, fill navy); donut nhỏ "**5%** Remaining" (Ø1.16).
- **Thẻ biểu đồ** (8.34,4.2,10.04×5.72) viền blue: tiêu đề "Quarterly Revenue Progress" + **$48.3M**; legend Target ($M) navy / Actual ($M) blue; **biểu đồ cột ngang nhóm**, trục 0–20 ($5/bước).

| Quý | Target ($M) | Actual ($M) |
|---|---|---|
| Q1 | 11.9 | 10.4 |
| Q2 | 13.0 | 15.7 |
| Q3 | 14.0 | 17.5 |
| Q4 | 16.2 | 18.7 |

  PPTX: dùng native clustered bar chart. HTML: mỗi thanh có nhãn số sửa được.

### Slide 5 – Additional Key KPI Performance
- Tiêu đề căn giữa 2 dòng (3.71,1.55,w12.6). Ring blue góc trên-phải, ring blue góc dưới-trái, thanh đáy chuẩn.
- **2 thẻ navy** 4.35×5.01 tại x=1.76 và 6.42 (y=5.12): icon chip, tiêu đề trắng đậm; bên trong 2 ô nửa trong suốt (3.3×1.49, y=6.47 và 8.11): nhãn Target / Actual, số 39 pt trắng đậm, donut (Ø1.3).
  - **Customer Retention**: Target 90%, Actual 92%. **Conversion Rate**: Target 65%, Actual 69%.
- **2 thẻ sáng** (11.09,5.15) và (11.09,7.74), 7.14×2.38: icon chip blue, tiêu đề đậm; hai cặp "nhãn + số 34 pt + gauge nửa vòng" Target (x=11.6) và Actual (x=15.0), vạch dọc giữa.
  - **On-Time Delivery**: Target 95%, Actual 97%. **Customer Satisfaction**: Target 83%, Actual 85%.

### Slide 6 – Portfolio Composition
- Tiêu đề 2 dòng (1.3,1.9), nên dùng ~84 pt để không đè lên cột phải. Khối navy dọc góc trên-phải (x≥19.1, bo góc dưới-trái), dots, quarter-ring blue (15.4,2.7, 1.4).
- **Pie chart** bên trái (tâm ≈ (4.9,7.2), Ø≈4.3), nhãn tên + % bên ngoài mỗi lát. Bắt đầu từ 12 giờ, chạy thuận chiều kim đồng hồ:

| Lát | % | Màu |
|---|---|---|
| Core Products | 38 | navy |
| Professional Services | 26 | mid |
| Digital Solutions | 18 | blue |
| Subscription Services | 12 | light |
| (phần còn lại, không nhãn trong bản gốc) | 6 | `#D3E6F8` |

- Cột giữa (x=8.9): "Portfolio Impact:" (đậm, gạch chân); **5** – Key Business Areas; **91%** – Portfolio Performance Achievement (số 34 pt đậm, nhãn 20 pt cách số 1.7 in để không bị xuống dòng như bản gốc).
- "Portfolio Highlights:" + 3 hàng icon chip (viền navy) + câu: "Balanced revenue contribution across multiple business segments." / "Core offerings remained the primary growth driver." / "Digital solutions continued expanding market share."
- Ảnh (15.4,4.6,4.9×5.3) bo trái 0.4 (cùng ảnh với bìa, cắt khác).

### Slide 7 – Digital & Social Media Engagement
- Tiêu đề căn giữa 2 dòng (2.9,1.55,w14.3). Ring blue lớn góc trên-phải, dots (17,3.6). Chỉ có dải blue ở đáy.
- Trái: "Digital Performance Overview:" (đậm, gạch chân, 1.5,4.85). Mỗi mục: nhãn 18 pt, thanh tiến độ (rộng 3.85), giá trị bên phải, đường kẻ light dưới.
  - Cột 1 (x=1.5): Website Traffic Growth 92% · New User Acquisition 86% · Social Media Growth 89% · Engagement Rate 94%.
  - Cột 2 (x=6.7, bắt đầu từ hàng 2): Lead Conversion Rate 88% · Email Open Rate 91% · Campaign ROI Achievement 96%.
- Phải: "Campaign Performance" (12.55,4.85) + **biểu đồ phễu 5 mức** (x=15.13..17.4, y=6.18..9.84, 4 dải: navy, mid, blue, light). Độ rộng mỗi mức tỉ lệ với giá trị. Nhãn căn phải bên trái phễu, giá trị bên phải (x=17.55).

| Mức | Giá trị |
|---|---|
| Content Reach Expansion | 100% |
| Organic Traffic Growth | 80% |
| Customer Engagement Growth | 62.9% |
| Brand Awareness Increase | 54.3% |
| Lead Conversion Improvement | 45.7% |

### Slide 8 – Team & Employee Performance
- Ảnh dọc (1.3,2.3,5.3×7.4) bo 0.4 (người phụ nữ thuyết trình trước bảng trắng). Tiêu đề 2 dòng (7.2,1.8). Ring blue góc dưới-phải.
- **Thẻ blue** (7.2,5.4,3.3×2.4): icon chip, "Total Employees", **840+** (34.6 pt), "Employees All Departments".
- **5 thẻ sáng** 3.3×1.7: nhãn 15 pt, số 39 pt đậm, gauge nửa vòng Ø1.5 góc dưới-phải của thẻ.
  - Hàng 1 (y=6.0): x=10.8 Performance Target Achieved **89%**; x=14.4 High Performers **31%**.
  - Hàng 2 (y=7.9): x=7.2 Internal Promotion Rate **13%**; x=10.8 Employee Satisfaction **93%**; x=14.4 Retention Rate **91%**.

### Slide 9 – ESG & Sustainability Metrics
- Tiêu đề 3 dòng (1.3,1.9,w9.1). Đoạn lorem 20 pt (10.0,3.0,w8.8). "ESG Performance:" (14.8,5.3). Ảnh bo (1.3,7.9,5.3×2.2): tài liệu biểu đồ + kính lúp. Ring blue góc trên-phải.
- **3 thẻ sáng** 3.7×4.0 (y=6.2) tại x=7.1, 11.0, 15.0:
  - **ESG-aligned Portfolio**: Target **60%** (by 2030) | YTD Status **55%**.
  - **Paperless transactions**: Target **80%** (of total) | YTD Status **70%**.
  - **Community investments**: Target **$500K** (annual) | YTD Status **$410K**. Hai thẻ đầu có gauge nửa vòng bên trái số; thẻ thứ 3 có 4 thanh ngang mini bên phải số.
- Mỗi thẻ: tiêu đề 20 pt đậm; khối Target (nhãn + số 34 pt + đơn vị); đường kẻ; khối YTD Status.

### Slide 10 – Key Insights
- Tiêu đề "Key Insights" (9.4,7.1). Ring blue nhỏ (6.3,2.1), ring blue góc dưới-phải.
- Trái: "Positive Drivers:" (1.3,3.55) + 5 hàng (bước 0.95) icon chip viền navy + câu 19–20 pt:
  1. Revenue growth accelerated during the second half of the year.
  2. Customer satisfaction remained consistently high.
  3. Operational efficiency improved across business functions.
  4. Digital marketing generated stronger lead conversion.
  5. Employee capability continued improving through training initiatives.
- Phải: panel pale viền light (9.4,2.6,8.4×4.1), "Improvement Areas:" + 5 bullet: Expand emerging business segments. / Increase recurring revenue contribution. / Enhance customer retention programs. / Improve regional market penetration. / Strengthen predictive performance analytics.

### Slide 11 – Strategic Priorities & Next Action Plan
- Tiêu đề 4 dòng (1.3,3.8,w7.6). Ring blue góc trên-phải.
- "Strategic Priorities" (9.2,2.0): 7 hàng bước 0.52 từ y=2.55; mỗi hàng: vòng tròn rỗng (viền navy) | nhãn | gạch ngang navy | kết quả (18 pt):

| Ưu tiên | Mục tiêu |
|---|---|
| Revenue Growth | Increase annual revenue by 15% |
| Customer Experience | Achieve 96% satisfaction |
| Digital Expansion | Grow online revenue by 25% |
| Operational Excellence | Improve efficiency by 10% |
| Innovation | Launch 6 strategic initiatives |
| Talent Development | Increase leadership readiness |
| Sustainability | Reduce emissions by another 10% |

- Thẻ "Next 12-Month Roadmap" (9.2,6.7,9.6×3.7) nền pale: 4 hàng bước 0.72: chấm tròn | Q1–Q4 đậm | gạch | mô tả.
  Q1 Optimize business operations and KPI monitoring. · Q2 Expand digital initiatives and customer acquisition. · Q3 Scale strategic partnerships & innovation projects. · Q4 Evaluate performance outcomes & prepare the next annual strategy.

### Slide 12 – Thank You
- Nền navy phần trên (0–7.1), ảnh biểu đồ + kính lúp phủ phần dưới (0,7.1,20×4.15) với gradient trắng mờ ở trên. Khối navy thanh đáy bên trái.
- "Thank You" 150–170 pt trắng, một dòng (1.3,1.5). Đoạn cảm ơn 22 pt trắng (1.3,5.3,w10.9): "Thank you for your attention and continued commitment to driving sustainable growth, operational excellence, and long-term business success."
- Thẻ liên hệ trắng đổ bóng (13.4,2.8,5.1×6.1): "Get In Touch:" 26 pt đậm; Phone Number +123-456-7890 · Website www.reallygreatsite.com · Email hello@reallygreatsite.com · Address 123 Anywhere St., Any City (nhãn 21 pt đậm, giá trị 17 pt).

## 4. Hướng dẫn kỹ thuật theo công cụ
### Python (python-pptx)
- `prs.slide_width = Inches(20); prs.slide_height = Inches(11.25)`.
- Viết helper `text(slide, x,y,w,h, str, pt, bold, color)`, `card(...)`, `ring(...)` (autoshape `DONUT` với `adjustments`), `gauge(...)` (shape `BLOCK_ARC` với góc), `bar(...)`.
- Biểu đồ cột (slide 4), pie (slide 6): `slide.shapes.add_chart` để dữ liệu sửa được trong PowerPoint. Phễu (slide 7): 4 hình `TRAPEZOID`/freeform, rộng tỉ lệ giá trị.
- Với gauge/donut, đặt giá trị trong text box riêng; chấp nhận việc chỉnh cung bằng tay khi đổi số (hoặc dùng native doughnut chart 2 điểm [v, 100-v] để cập nhật qua "Edit Data").
- Ảnh: `add_picture` rồi crop (`crop_left/right/top/bottom`) cho khớp khung; dùng `MSO_SHAPE.ROUNDED_RECTANGLE` + fill ảnh nếu cần bo góc.
- Dùng theme font/colour thay vì hard-code, đặt tên shape có ý nghĩa (`kpi_s5_ontime_target_value`).

### HTML
- Mỗi slide là `<section>` 1920×1080, scale bằng CSS variable; text là `contenteditable`; số được bind bằng `data-for`/id; JS `input` listener cập nhật `stroke-dasharray`, width, `d` của path (pie) và `points` (phễu).
- Paste chỉ nhận plain text. In ra PDF bằng `@media print` (mỗi slide một trang).

## 5. Tiêu chí nghiệm thu
- 12 slide đủ nội dung, đúng thứ tự, đúng số liệu ở các bảng trên.
- Đổi một số bất kỳ (ví dụ 92% → 50%) thì gauge/donut/thanh/biểu đồ tương ứng đổi theo.
- Không có chữ tràn hoặc đè lên nhau ở bất kỳ slide nào; tiêu đề ≤ 2–4 dòng như mô tả.
- Màu và font đúng bảng tokens; khoảng cách lề ≥ 0.5 in (trừ decor cố ý bị cắt mép).
- Ảnh stock chỉ dùng cho slide 1, 6, 8, 9, 12; còn lại là vector.

## 6. Ghi chú về bản gốc
- Font Prachason Neue không có trên web nên bản HTML dùng Inter; chữ rộng hơn ~8–10%.
- Lát "Other 6%" của pie và nhãn số trên thanh biểu đồ (slide 4) là bổ sung để biểu đồ sửa được; bản gốc không có nhãn này.
- Đoạn lorem ipsum ở slide 3 và 9 là nội dung giữ chỗ.
