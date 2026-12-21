# Báo Cáo Tổng Hợp Chỉ Số Data Mart (KPI-01 đến KPI-05 & Đối Soát)

- **Thời điểm tạo (UTC):** `2026-12-20T19:33:36.869708+00:00`
- **Số dòng `fact_export_line`:** `101,977` | `dim_customer`: `5,323` | `dim_exporter`: `1,255` | `dim_market`: `169` | `dim_product`: `86` | `dim_date`: `210`

## 1. Kết quả đối soát 3 tầng (Raw = Staging = Fact = Mart)

| report_month | raw_rows | staging_rows | fact_rows | mart_rows | raw_usd | mart_usd | row_diff | usd_diff | reconcile_status |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 2026-02 | 11,026 | 11,026 | 11,026 | 11,026 | 148,818,791.02 | 148,818,791.02 | 0 | 0.00 | PASS |
| 2026-03 | 14,692 | 14,692 | 14,692 | 14,692 | 172,454,570.87 | 172,454,570.87 | 0 | 0.00 | PASS |
| 2026-04 | 14,769 | 14,769 | 14,769 | 14,769 | 185,344,470.65 | 185,344,470.65 | 0 | 0.00 | PASS |
| 2026-05 | 15,142 | 15,142 | 15,142 | 15,142 | 275,084,653.89 | 275,084,653.89 | 0 | 0.00 | PASS |
| 2026-06 | 14,791 | 14,791 | 14,791 | 14,791 | 183,728,765.48 | 183,728,765.48 | 0 | 0.00 | PASS |
| 2026-07 | 15,765 | 15,765 | 15,765 | 15,765 | 200,303,200.95 | 200,303,200.95 | 0 | 0.00 | PASS |
| 2026-08 | 15,792 | 15,792 | 15,792 | 15,792 | 202,854,078.33 | 202,854,078.33 | 0 | 0.00 | PASS |

## 2. KPI-01 & KPI-02: Kim ngạch và tăng trưởng tháng (Reported vs Clean Analytical)

| report_month | line_count | reported_usd | clean_usd | anomaly_usd | mom_reported_pct | mom_clean_pct |
| --- | --- | --- | --- | --- | --- | --- |
| 2026-02 | 11,026 | 148,818,791.02 | 114,701,894.45 | 34,116,896.57 | — | — |
| 2026-03 | 14,692 | 172,454,570.87 | 172,454,166.76 | 404.11 | 15.88 | 50.35 |
| 2026-04 | 14,769 | 185,344,470.65 | 185,029,881.44 | 314,589.21 | 7.47 | 7.29 |
| 2026-05 | 15,142 | 275,084,653.89 | 217,644,861.92 | 57,439,791.97 | 48.42 | 17.63 |
| 2026-06 | 14,791 | 183,728,765.48 | 183,649,074.40 | 79,691.08 | -33.21 | -15.62 |
| 2026-07 | 15,765 | 200,303,200.95 | 200,209,929.57 | 93,271.38 | 9.02 | 9.02 |
| 2026-08 | 15,792 | 202,854,078.33 | 202,747,667.71 | 106,410.61 | 1.27 | 1.27 |

## 3. KPI-04: Chỉ số tập trung thị trường quốc tế (HHI)

- **Số thị trường quốc tế hoạt động:** `167`
- **Tổng kim ngạch quốc tế (Clean Analytical):** `USD 1,234,371,510.14`
- **Chỉ số HHI (thang 0–10.000):** `924.90` *(ngưỡng DOJ/FTC: < 1.500 là thị trường phân tán / không tập trung cao)*
- **Tỷ trọng Top 5 thị trường (CR5):** `59.50%` | **Top 10 (CR10):** `75.54%`

## 4. KPI-03a: Top 15 Thị trường nhập khẩu quốc tế (Clean Analytical)

| market_name_std | region_group | line_count | clean_usd | share_pct |
| --- | --- | --- | --- | --- |
| China | East Asia | 3,951 | 221,949,602.49 | 17.98 |
| United States of America | North America | 13,279 | 212,376,075.44 | 17.21 |
| Singapore | Southeast Asia | 4,394 | 155,254,569.87 | 12.58 |
| Japan | East Asia | 5,220 | 72,443,329.32 | 5.87 |
| South Korea | East Asia | 14,784 | 72,394,971.36 | 5.86 |
| Australia | Oceania | 3,931 | 48,670,370.44 | 3.94 |
| Hong Kong | East Asia | 1,800 | 44,811,636.94 | 3.63 |
| Taiwan | East Asia | 7,992 | 43,064,698.97 | 3.49 |
| Germany | Europe | 639 | 30,749,937.00 | 2.49 |
| Netherlands | Europe | 994 | 30,687,285.19 | 2.49 |
| Canada | North America | 1,958 | 29,715,558.46 | 2.41 |
| Switzerland | Europe | 267 | 22,869,916.83 | 1.85 |
| United Arab Emirates | Middle East | 1,371 | 22,830,581.02 | 1.85 |
| Russian Federation | Europe | 1,319 | 22,773,066.96 | 1.84 |
| United Kingdom | Europe | 1,022 | 18,618,706.31 | 1.51 |

## 5. KPI-03b: Cơ cấu sản phẩm theo nhóm HS 4 chữ số

| hs_code_4 | hs4_group_name_vi | line_count | reported_usd | clean_usd | clean_share_pct |
| --- | --- | --- | --- | --- | --- |
| 2008 | Quả, quả hạch và các phần ăn được khác của cây chế biến/bảo quản khác (gồm hạt điều chế biến, trái cây sấy) | 43,992 | 737,294,563.46 | 688,523,950.24 | 53.94 |
| 2009 | Nước ép trái cây, quả hạch (kể cả hèm nho và nước dừa) và nước ép rau | 25,485 | 442,091,192.77 | 400,512,746.38 | 31.38 |
| 2005 | Rau khác đã chế biến hoặc bảo quản, không đông lạnh | 5,780 | 45,783,335.32 | 44,295,927.33 | 3.47 |
| 2006 | Rau quả hạt và vỏ quả bảo quản bằng đường (sấy tẩm, tráng đường) | 1,915 | 41,284,205.27 | 41,284,205.27 | 3.23 |
| 2007 | Mứt, thạch trái cây, mứt cam chanh, bột nghiền và bột nhão quả/hạt | 15,930 | 40,772,208.80 | 40,767,965.47 | 3.19 |
| 2004 | Rau khác đã chế biến hoặc bảo quản, đông lạnh | 3,073 | 34,956,515.17 | 34,646,171.17 | 2.71 |
| 2001 | Rau quả hạt chế biến hoặc bảo quản bằng giấm hoặc axit axetic | 5,282 | 22,923,393.26 | 22,923,393.26 | 1.80 |
| 2003 | Nấm và nấm cục đã chế biến hoặc bảo quản theo cách khác | 319 | 2,921,220.44 | 2,921,220.44 | 0.23 |
| 2002 | Cà chua đã chế biến hoặc bảo quản theo cách khác trừ bằng giấm | 201 | 561,896.69 | 561,896.69 | 0.04 |

## 6. Phân loại khách hàng (Định danh vs Phi định danh)

| customer_type | is_identifiable | customer_entities | lines_all | reported_usd | clean_usd |
| --- | --- | --- | --- | --- | --- |
| IDENTIFIED_B2B | 1 | 5,305 | 91,325.00 | 1,307,292,512.86 | 1,272,137,701.14 |
| RETAIL_AIRPORT | 0 | 13 | 8,682.00 | 60,814,366.35 | 3,897,795.06 |
| PASSENGER | 0 | 4 | 1,970.00 | 481,651.98 | 401,980.05 |

## 7. KPI-05: Top 15 Nhà nhập khẩu B2B định danh (Sau Entity Resolution, Clean Analytical)

| customer_display_name | raw_variant_count | declaration_count_clean | line_count_clean | clean_usd_value | avg_usd_per_decl | distinct_markets_clean | active_months_clean |
| --- | --- | --- | --- | --- | --- | --- | --- |
| OLAM INTERNATIONAL LIMITED | 2 | 2,585 | 4,303 | 328,355,758.13 | 127,023.50 | 36 | 7 |
| SAM'S (SHANGHAI) INVESTMENT CO. LTD. | 2 | 209 | 294 | 41,790,915.57 | 199,956.53 | 1 | 7 |
| STAR SNACKS CO. LLC | 3 | 305 | 1,139 | 30,321,794.49 | 99,415.72 | 1 | 7 |
| HK GOLDLAND DEVELOPMENT LIMITED | 1 | 53 | 125 | 22,532,157.56 | 425,135.05 | 1 | 5 |
| FLAGFOOD AG | 1 | 86 | 102 | 19,876,684.78 | 231,124.24 | 1 | 7 |
| REHENG INTERNATIONAL PTE. LTD | 1 | 277 | 434 | 17,457,489.41 | 63,023.43 | 1 | 7 |
| CHAMGOEUL CO., LTD. | 1 | 79 | 88 | 14,412,033.44 | 182,430.80 | 1 | 7 |
| OLDE THOMPSON LLC | 1 | 119 | 168 | 14,326,125.40 | 120,387.61 | 1 | 7 |
| NATURAL RAW C PTY LTD | 1 | 353 | 461 | 12,868,142.62 | 36,453.66 | 3 | 7 |
| TROPIKAL GLOBAL L.L.C - FZ | 2 | 97 | 116 | 10,178,305.37 | 104,930.98 | 1 | 7 |
| ALL MARKET SINGAPORE PTE. LTD. | 2 | 156 | 195 | 9,180,284.43 | 58,847.98 | 3 | 7 |
| CHINA PLAITED PRODUCTS IMP. & EXP. CORP.LTD. | 1 | 52 | 73 | 8,910,306.68 | 171,352.05 | 1 | 7 |
| H2COCO PTY LTD | 3 | 462 | 765 | 8,475,401.59 | 18,345.03 | 3 | 7 |
| HAINAN XIAO BROTHERS IMPORT AND EXPORT TRADING CO., LTD | 1 | 97 | 108 | 8,053,457.43 | 83,025.33 | 1 | 7 |
| FENGLE FOODS (KUNSHAN) CO. LTD. | 3 | 117 | 127 | 7,668,205.87 | 65,540.22 | 1 | 7 |

## 8. Case Study: Doanh nghiệp OEM Nước ép trái cây (HS 2009) vào Hoa Kỳ

- **Quy mô lát cắt:** `5,357` dòng hàng | `2,184` tờ khai | `260` nhà nhập khẩu B2B định danh
- **Kim ngạch khai báo:** `USD 81,532,372.98` | **Kim ngạch Clean Analytical:** `USD 81,532,364.83`

### 8.1. Top 10 mã HS 8 chữ số nhóm 2009 xuất sang Hoa Kỳ

| hs_code_8 | lines | clean_usd |
| --- | --- | --- |
| 20098999 | 3,956 | 65,734,647.86 |
| 20098920 | 853 | 10,155,353.56 |
| 20094900 | 18 | 1,746,056.90 |
| 20099099 | 111 | 1,679,197.90 |
| 20094100 | 188 | 1,330,964.18 |
| 20091200 | 52 | 238,547.59 |
| 20093900 | 52 | 206,198.41 |
| 20096100 | 31 | 171,930.89 |
| 20097100 | 24 | 126,015.96 |
| 20098190 | 15 | 67,436.22 |

### 8.2. Top 15 Nhà nhập khẩu nước ép (HS 2009) tại Hoa Kỳ

| customer_display_name | declarations | lines | clean_usd |
| --- | --- | --- | --- |
| OLDE THOMPSON LLC | 119 | 168 | 14,326,125.40 |
| ADVANCED BUSINESS STRATEGIES LLC | 275 | 362 | 6,851,196.69 |
| VINUT USA LLC | 106 | 544 | 5,254,666.16 |
| ALL MARKET SINGAPORE PTE. LTD. | 52 | 66 | 3,873,603.72 |
| ITI TROPICALS | 14 | 49 | 3,413,471.09 |
| LUNG TANG INTERNATIONAL TRADING COMPANY. | 120 | 272 | 2,799,573.25 |
| MARICARMEN MANESES DENNICK FRUITSOURCE, LLC | 6 | 11 | 2,525,979.64 |
| NILO BRANDS INC | 27 | 118 | 2,489,437.21 |
| KING JUICE COMPANY, INCORPORATED | 74 | 97 | 2,212,737.25 |
| MELA WATER INC | 43 | 57 | 2,012,790.01 |
| CONCORD SALES AND MARKETING LLC | 47 | 65 | 1,910,330.65 |
| AMERICAN BEVERAGE MARKETERS | 32 | 32 | 1,775,232.00 |
| GLOBAL GARLIC INC | 52 | 146 | 1,574,316.50 |
| B T M USA INC | 49 | 59 | 1,226,134.87 |
| GRACEKENNEDY FOODS (USA) LLC | 48 | 57 | 1,047,609.86 |
