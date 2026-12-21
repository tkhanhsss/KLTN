# Báo Cáo Thực Nghiệm Đánh Giá Hiệu Năng & Khả Năng Mở Rộng (Benchmark BM-01 & BM-02)

- **Thời điểm đo (UTC):** `2026-12-20T19:35:23.167651+00:00`
- **Môi trường:** DuckDB nhúng cục bộ + Python 3.13 + Parquet phân vùng tháng

## 1. BM-01: Khả năng mở rộng của Pipeline ETL theo quy mô (1 → 3 → 7 tháng)

| Kịch bản | Số tháng | Số dòng nạp | Thời gian (giây) | Thông lượng (dòng/giây) | Dung lượng DuckDB (MB) | Peak Python RAM (MB) |
|---|---:|---:|---:|---:|---:|---:|
| 1_month (T2) | 1 | 11,026 | 0.947 | 11,641.3 | 15.76 | 2.00 |
| 3_months (T2-T4) | 3 | 40,487 | 2.830 | 14,307.3 | 48.76 | 2.03 |
| 7_months (T2-T8) | 7 | 101,977 | 8.517 | 11,973.3 | 95.26 | 2.04 |

## 2. BM-02: So sánh độ trễ truy vấn 5 KPI — Bảng phẳng Raw vs Star Schema vs Mart tổng hợp (trung vị 10 lần lặp)

| Truy vấn KPI | Raw phẳng (ms) | Star Schema (ms) | Mart tổng hợp (ms) | Tăng tốc Raw → Star | Tăng tốc Raw → Mart |
|---|---:|---:|---:|---:|---:|
| KPI-01 & 02: Monthly Export Value & MoM% | 8.73 | 5.72 | 3.05 | **1.5x** | **2.9x** |
| KPI-03a: Top 15 International Markets Share | 15.79 | 5.17 | 2.67 | **3.0x** | **5.9x** |
| KPI-03b: Product Structure by HS4 Group | 12.19 | 4.34 | 2.33 | **2.8x** | **5.2x** |
| KPI-04: International Market Concentration (HHI) | 15.55 | 4.75 | 2.41 | **3.3x** | **6.5x** |
| KPI-05: Top 15 Identified B2B Customers (Entity Resolved) | 78.80 | 26.87 | 2.33 | **2.9x** | **33.8x** |
