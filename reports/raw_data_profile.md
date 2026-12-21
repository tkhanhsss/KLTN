# Báo Cáo Khảo Sát Dữ Liệu Nguồn (Raw Data Profile — T2–T8/2026)

- **Thời điểm sinh báo cáo (UTC):** `2026-12-20T18:35:57.707564+00:00`
- **Tệp nguồn:** `data_20_X_T2_T8_2026.xlsx`
- **Quy mô:** `101,977` dòng hàng | `36,684` tờ khai | `85` mã HS8 Chương 20
- **Phạm vi ngày tờ khai:** `2026-02-03` → `2026-08-31` (07 tháng)
- **Tổng trị giá USD khai báo:** `USD 1,368,588,531.19`

## 1. Phân bố theo kỳ tháng

| Kỳ tháng | Số dòng | Số tờ khai | Tổng trị giá USD | Ngày nhỏ nhất | Ngày lớn nhất |
|---|---:|---:|---:|---|---|
| 2026-02 | 11,026 | 4,416 | 148,818,791.02 | 2026-02-03 | 2026-02-28 |
| 2026-03 | 14,692 | 6,250 | 172,454,570.87 | 2026-03-01 | 2026-03-31 |
| 2026-04 | 14,769 | 6,319 | 185,344,470.65 | 2026-04-01 | 2026-04-30 |
| 2026-05 | 15,142 | 6,601 | 275,084,653.89 | 2026-05-01 | 2026-05-31 |
| 2026-06 | 14,791 | 6,464 | 183,728,765.48 | 2026-06-01 | 2026-06-30 |
| 2026-07 | 15,765 | 6,634 | 200,303,200.95 | 2026-07-01 | 2026-07-31 |
| 2026-08 | 15,792 | 6,634 | 202,854,078.33 | 2026-08-01 | 2026-08-31 |

## 2. Tổng hợp các khuyết tật dữ liệu phát hiện (Đầu vào thiết kế Staging & QA)

| Hạng mục kiểm tra | Số lượng phát hiện | Ghi chú tác động kỹ thuật |
|---|---:|---|
| Lệch `Đơn giá Nguyên tệ` vs `Đơn giá USD` (khi `Nguyên tệ=USD`, >1%) | 10,175 dòng | Tổng trị giá khai báo USD 183,550,447.55; gây tăng vọt bất thường Tháng 5 |
| Ngoại lệ đơn giá/trị giá cực đoan (>100 USD/kg hoặc >5M USD/dòng) | 10 dòng | Tổng trị giá USD 34,626,450.97 (gồm dòng MORNING DEW USD 34,12M) |
| Thiếu `Tên nước nhập khẩu` (NULL/trống) | 7,453 dòng | USD 11,134,647.63 (7,31% dòng) |
| `Tên nước nhập khẩu` = `Viet Nam` | 14,885 dòng | USD 87,977,645.72 (bán lẻ sân bay & xuất tại chỗ/DNCX) |
| `Ngày hợp đồng` giả (`1900-12-30` / `1901-01-30`) | 12,163 dòng | 11,93% dữ liệu; cần chuẩn hóa về NULL + gắn cờ |
| `Ngày hợp đồng > Ngày tờ khai` / năm > 2026 | 248 / 20 dòng | Cần gắn cờ bất thường logic thời gian |
| `MST Cty xuất khẩu` bị cắt số `0` đầu (9 hoặc 12 số) | 58,048 dòng | Cần LPAD về 10/13 ký tự `VARCHAR` và ẩn danh hóa |
| `MST` gắn với >1 tên doanh nghiệp xuất khẩu | 3 MST | Dùng MST chuẩn làm Business Key của `dim_exporter` |
| Đơn vị tính `Thể tích (barrel)` (ánh xạ nhầm từ thùng carton) | 7,912 dòng | Tuyệt đối không quy đổi sang lít |
| Đơn vị tính khối lượng quy đổi chuẩn được sang `kg` (`kg/tấn/lbs`) | 19,966 dòng | Phủ 58.24% tổng kim ngạch USD |
| Giá trị `'0'` ở `Nguyên tệ` / `Thanh toán` / `Số hợp đồng` | 89 / 1,321 / 10,525 dòng | Chuẩn hóa về `UNKNOWN` / `NULL` |
| Nhà nhập khẩu giao tới ≥ 2 quốc gia đích | 480 đối tác | Căn cứ tách riêng `dim_market` khỏi `dim_customer` |

## 3. Lát cắt Case Study (Hoa Kỳ + HS 2009 Nước ép trái cây)

- **Số dòng hàng:** `5,357` | **Tổng kim ngạch USD:** `USD 81,532,372.98` | **Số nhà nhập khẩu:** `277`
