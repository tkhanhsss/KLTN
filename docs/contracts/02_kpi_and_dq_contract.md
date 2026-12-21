# KPI CONTRACT, DATA DICTIONARY CHUẨN HÓA & KẾ HOẠCH KIỂM THỬ (MẪU E3 & E4)

*(Khóa cứng cho phạm vi 07 tháng T2–T8/2026: `101.977` dòng hàng, `36.684` tờ khai, `85` mã HS8 Chương 20)*

---

## PHẦN 1. HỢP ĐỒNG CHỈ SỐ QUẢN TRỊ (KPI CONTRACT)

> **Nguyên tắc đối soát hai góc nhìn (Dual-Scope Reporting):** Do dữ liệu gốc chứa các bất thường đơn giá/trị giá nghiêm trọng (vd: `10.175` dòng có `Nguyên tệ=USD` nhưng `Đơn giá Nguyên tệ ≠ Đơn giá USD`, và `1` dòng `MORNING DEW` `USD 34,12M`), mọi chỉ số kim ngạch đều định nghĩa rõ phạm vi tính:
> - **Phạm vi Đối soát (Reported Scope):** Toàn bộ `101.977` dòng hợp lệ về cấu trúc Chương 20 HS → dùng để đối soát khớp 100% giữa `Raw = Staging = Fact = Mart`.
> - **Phạm vi Phân tích Sạch (Analytical Clean Scope):** Các dòng có `is_analytical_valid = TRUE` (không bị cờ lỗi lệch giá cực đoan/outlier) và tùy KPI lọc `market_scope = 'INTERNATIONAL'` hoặc `is_identifiable = TRUE` → dùng cho nhận định thị trường & khách hàng để tránh kết luận sai lệch.

| Mã KPI | Tên chỉ tiêu | Công thức chuẩn (SQL Logic) | Nguồn / Grain tính | Quy tắc QA & Chống nhân bản |
|---|---|---|---|---|
| **KPI-01** | Tổng kim ngạch xuất khẩu (USD) | `SUM(f.reported_usd_value)` (cả Reported & Clean Analytical) | `fact_export_line` (1 dòng hàng) | Đối soát tuyệt đối với `SUM(raw.Trị giá USD)` theo từng tháng (`diff < 0.01`). |
| **KPI-02** | Tăng trưởng kim ngạch tháng (MoM %) | `(Rev_t - Rev_{t-1}) / NULLIF(Rev_{t-1}, 0) * 100` | `mart_market_monthly` (theo `report_month`) | So sánh MoM giữa Reported vs Clean để chỉ rõ tác động nhiễu Tháng 2 & Tháng 5. |
| **KPI-03** | Tỷ trọng thị trường & nhóm sản phẩm (%) | `Rev_group / SUM(Rev_total) * 100` theo `dim_market` hoặc `dim_product.hs_code_4/8` | `mart_market_monthly` | Tổng tỷ trọng toàn bộ các nhóm (gồm `DOMESTIC_OR_EPE` & `UNKNOWN` khi chưa lọc) phải bằng `100.00%` (`±0.01%`). |
| **KPI-04** | Chỉ số tập trung thị trường (HHI) | `SUM(POWER(market_share_pct, 2))` trên thang `0 – 10.000` (tính trên `market_scope = 'INTERNATIONAL'`) | `mart_market_monthly` lọc thị trường quốc tế | Ghi rõ ngưỡng đánh giá (DOJ/FTC: `<1.500` phân tán, `1.500–2.500` tập trung vừa, `>2.500` tập trung cao); loại trừ `Viet Nam` và `UNKNOWN` khi tính HHI quốc tế. |
| **KPI-05** | Quy mô, tần suất & giá trị bình quân khách hàng | `SUM(reported_usd_value)`, `COUNT(DISTINCT declaration_no)`, `SUM(reported_usd_value) / COUNT(DISTINCT declaration_no)` | `mart_customer_summary` lọc `is_identifiable = TRUE` | Bắt buộc dùng `COUNT(DISTINCT declaration_no)` (không dùng `COUNT(*)`) vì 1 tờ khai có từ 1 đến 100 dòng hàng! |

---

## PHẦN 2. DATA DICTIONARY CHUẨN HÓA (SỬA CÁC LỖI KIỂU DỮ LIỆU TỪ TỪ ĐIỂN GỐC)

### 2.1. Hiệu chỉnh kiểu dữ liệu quan trọng so với `data_dictionary_20_X_T2_T8_2026.xlsx`

| Trường nguồn | Kiểu ghi trong từ điển gốc | Vấn đề thực tế phát hiện | Kiểu chuẩn trong DuckDB (Staging/Mart) | Quy tắc biến đổi |
|---|---|---|---|---|
| `MST Cty xuất khẩu` | `INT` | Tràn `INT32` (13 chữ số) và bị Excel cắt mất số `0` đầu (722 MST 9 số, 36 MST 12 số) | `VARCHAR` (lưu dạng hash + mã `EXP_xxxx` ở Mart) | Nếu độ dài 9→`LPAD(10,'0')`, độ dài 12→`LPAD(13,'0')`, sau đó SHA-256 + salt và ánh xạ `EXP_0001..EXP_1254`. |
| `Số tờ khai` | `INT` | 12 chữ số (tràn `INT32`) | `VARCHAR(20)` | Lưu chuỗi chuẩn không mất chữ số. |
| `HS code` | `INT` | Mã phân loại danh mục, không mang ý nghĩa tính toán số học | `VARCHAR(8)` | Chuẩn hóa 8 ký tự, kiểm tra regex `^20[0-9]{6}$`. |
| `Tên nuớc xuất khẩu` | `NVARCHAR(50)` | Lỗi chính tả dấu tiếng Việt trong tên cột gốc (`nuớc`) | `export_country_name VARCHAR` | Ánh xạ tên cột chuẩn tiếng Anh ngay khi vào Staging. |
| `Ngày hợp đồng` | `DATE` | `12.163` dòng mang serial giả `365`/`396` (`1900-12-30`/`1901-01-30`), 20 dòng sau 2026 | `contract_date DATE` (nullable) | Chuyển giá trị `< '2020-01-01'` hoặc `> '2026-12-31'` thành `NULL` + bật cờ `dq_invalid_contract_date_flag`. |
| `Đơn vị tính` | `NVARCHAR(50)` | `7.912` dòng `Thể tích (barrel)` thực chất là thùng carton | `raw_uom VARCHAR` + `std_weight_kg DECIMAL(18,4)` | Chỉ quy đổi `kg (×1)`, `tấn (×1000)`, `lbs (×0.45359237)`; mọi đơn vị đóng gói/barrel giữ `std_weight_kg = NULL`. |

### 2.2. Cấu trúc các bảng tầng Mart (Star Schema)

- **`fact_export_line`** *(Grain: 1 dòng = 1 dòng hàng trên tờ khai xuất khẩu)*:
  - Khóa chính: `export_line_sk VARCHAR PRIMARY KEY` (`SHA256(report_month || '|' || source_month_row_num)`)
  - Khóa ngoại: `date_sk INT`, `customer_sk INT`, `exporter_sk INT`, `market_sk INT`, `product_sk INT`
  - Thuộc tính thoái hóa (Degenerate Dimensions): `declaration_no`, `declaration_full`, `report_month`, `export_type`, `incoterms`, `transport_mode`, `payment_method`, `currency_code`, `origin_country`, `customs_office`, `product_description`, `contract_date`
  - Chỉ số đo lường: `raw_uom`, `raw_quantity`, `std_weight_kg`, `is_weight_convertible`, `unit_price_orig`, `unit_price_usd`, `reported_usd_value`, `implied_orig_usd_value`
  - Cờ chất lượng (DQ Flags): `dq_price_mismatch_flag`, `dq_extreme_outlier_flag`, `dq_invalid_contract_date_flag`, `is_analytical_valid`
- **`dim_date`**: `date_sk (YYYYMMDD)`, `full_date`, `year`, `quarter`, `month`, `year_month`, `day_of_week`, `is_weekend`
- **`dim_customer`**: `customer_sk`, `customer_norm_key`, `customer_display_name`, `customer_type` (`IDENTIFIED_B2B` | `RETAIL_AIRPORT` | `PASSENGER` | `UNKNOWN`), `is_identifiable`, `raw_variant_count`
- **`dim_exporter`** *(Ẩn danh)*: `exporter_sk`, `exporter_tax_id_hash`, `exporter_code` (`EXP_0001..EXP_1254`), `raw_name_variant_count`
- **`dim_market`**: `market_sk`, `market_name_std`, `market_scope` (`INTERNATIONAL` | `DOMESTIC_OR_EPE` | `UNKNOWN`), `region_group`
- **`dim_product`**: `product_sk`, `hs_code_8`, `hs_code_6`, `hs_code_4`, `hs4_group_name_vi`, `is_juice_hs2009`
- **Các đối tượng tổng hợp phục vụ BI:** `mart_market_monthly`, `mart_customer_summary`, `vw_case_study_usa_juice`
- **Các bảng siêu dữ liệu (Metadata & Audit):** `meta_file_manifest`, `meta_pipeline_runs`, `meta_reconciliation_log`

---

## PHẦN 3. KẾ HOẠCH KIỂM THỬ & BÁO CÁO MINH CHỨNG (MẪU E4)

| Test ID | Nhóm | Quy tắc / Kịch bản kiểm thử | Đầu vào & Điều kiện PASS | Mức độ |
|---|---|---|---|---|
| **DQ-01** | Completeness & Validity | Đủ 33 cột nguồn; không NULL ở các trường khóa/thời gian/giá trị; 100% `hs_code_8` khớp `^20[0-9]{6}$` | `0` bản ghi vi phạm | CRITICAL |
| **DQ-02** | Uniqueness & Referential Integrity | `export_line_sk` và PK mọi bảng Dimension duy nhất 100%; `0` khóa ngoại mồ côi khi JOIN `fact_export_line` với 5 bảng `dim_*` | `0` trùng khóa, `0` orphan FK | CRITICAL |
| **DQ-03** | Business Rules & Anomaly Flagging | `Qty × up_usd ≈ reported_usd_value` (`<1%`); gắn cờ đúng dòng `curr='USD'` lệch giá (`>1%`), dòng outlier cực đoan, và chuyển sentinel `Ngày hợp đồng` về `NULL` | 100% bất thường được gắn cờ chính xác, `0` ngày HĐ năm 1900/1901 còn sót | HIGH |
| **DQ-04** | Privacy Compliance | `dim_exporter` không chứa MST thật (10/13 số), không chứa địa chỉ/số điện thoại thật | `0` bản ghi rò rỉ PII doanh nghiệp VN ở tầng Mart | CRITICAL |
| **REC-01** | Source-to-Target Reconciliation | Theo từng tháng `2026-02..2026-08`: `COUNT(Raw) == COUNT(Staging) == COUNT(Fact)` và `ABS(SUM_USD(Raw) - SUM_USD(Mart)) < 0.01` | Chênh lệch dòng = `0`, chênh lệch USD `< 0.01` trên cả 7 tháng | CRITICAL |
| **ETL-01** | Idempotency | Chạy lại toàn bộ pipeline lần 2 và chạy lại riêng Tháng 05/2026 | Số dòng `fact_export_line`, tổng USD và số dòng `dim_*` giữ nguyên 100% | CRITICAL |
| **FT-01** | Fault Injection (Schema) | Nạp tệp tháng bị xóa mất 1 cột bắt buộc (`HS code`) | Pipeline fail-fast, ghi `FAILED` vào `meta_pipeline_runs`, Mart cũ không bị hỏng | HIGH |
| **FT-02** | Fault Injection (HS Scope) | Bơm 5 bản ghi HS ngoài Chương 20 (`08013200`) | Rule `DQ-01` phát hiện đúng 5/5 bản ghi và báo FAIL | HIGH |
| **FT-03** | Fault Injection (Value) | Bơm 5 bản ghi có `Trị giá USD <= 0` hoặc `NULL` | Rule `DQ-03` phát hiện đúng 5/5 bản ghi và báo FAIL | HIGH |
| **FT-04** | Fault Injection (Replay) | Nạp lại cùng tệp tháng 2 lần liên tiếp | Manifest ghi nhận hash trùng / Delete–Insert bảo toàn số dòng (`0` duplicate) | HIGH |
| **FT-05** | Fault Injection (JOIN Fan-out) | Cố ý cài lỗi nhân dòng trong truy vấn JOIN thử nghiệm | Rule `REC-01` lập tức phát hiện sai lệch tổng USD và báo FAIL | CRITICAL |
| **FT-06** | Fault Injection (MST & Entity) | Bơm bản ghi MST 9 số mất số `0` đầu & biến thể dấu câu tên nhà nhập khẩu | Staging tự động pad MST về 10 ký tự và hợp nhất đúng thực thể nhà nhập khẩu | MEDIUM |
