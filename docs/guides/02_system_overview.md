# Tổng Quan Dự Án: Hệ Thống Đang Chạy và Xử Lý Những Gì?

Tài liệu này giải thích một cách trực quan và đầy đủ toàn bộ những gì dự án **Customer & Market Data Mart (HS Chương 20, T2–T8/2026)** đang vận hành — từ dữ liệu đầu vào, các bước làm sạch và mô hình hóa, cơ chế kiểm thử đến đầu ra phục vụ phân tích kinh doanh.

---

## 1. Tóm tắt ngắn (Bản 30 giây trình bày với giảng viên)

> Đề tài nhận đầu vào là **1 tệp Excel tờ khai hải quan thô** gồm **101.977 dòng hàng** (36.684 tờ khai, 33 cột) của ngành rau quả chế biến Việt Nam (HS Chương 20) trong 07 tháng từ `03/02/2026` đến `31/08/2026`. Hệ thống xây dựng một quy trình **ETL bằng Python + Parquet + DuckDB** theo kiến trúc 3 tầng (**Raw → Staging → Mart**), tự động xử lý 12 nhóm khuyết tật dữ liệu thực tế (cắt số `0` mã số thuế, trùng tên khách hàng, ngày hợp đồng giả, đơn vị tính `barrel` gây hiểu nhầm, cụm ngoại lệ đơn giá `92,15 triệu USD`), ẩn danh hóa doanh nghiệp xuất khẩu Việt Nam và tổ chức lại thành **mô hình hình sao (Kimball Star Schema)**. Kho dữ liệu cho phép nạp tăng trưởng từng tháng không trùng lặp (Delete–Insert), tự động đối soát chính xác 100% giữa 3 tầng, vượt qua **11/11 bài kiểm thử tự động** (gồm 6 kịch bản tiêm lỗi chủ đích), tăng tốc truy vấn KPI từ **2,9x đến 33,8x** và xuất sẵn các tệp Parquet sạch cho **Power BI Desktop**.

---

## 2. Dữ liệu đầu vào và 12 vấn đề thực tế hệ thống phải xử lý

Nguồn dữ liệu gốc (`data_20_X_T2_T8_2026.xlsx`, dung lượng ~19,5 MB) chứa **101.977 dòng hàng** trải dài trên **85 mã HS 8 chữ số** (thuộc 9 nhóm HS4 từ `2001` đến `2009`) với tổng trị giá khai báo `USD 1.368.588.531,19`.

Qua khảo sát định lượng (`src/split_monthly.py` → `reports/raw_data_profile.md`), dữ liệu thô tồn tại nhiều lỗi thực tế không thể đưa thẳng vào Power BI. Bảng dưới đây tổng hợp các vấn đề phát hiện và cách pipeline xử lý cụ thể trong `sql/02_staging_transform.sql`:

| STT | Vấn đề trong dữ liệu nguồn | Quy mô phát hiện | Cách hệ thống xử lý tự động |
|---:|---|---:|---|
| 1 | **Tệp Excel phẳng khổng lồ, dồn chung 7 tháng** | 101.977 dòng / 33 cột | Tách thành 07 tệp Parquet theo từng `report_month` (`2026-02`..`2026-08`) kèm `monthly_manifest.json` lưu SHA-256 để mô phỏng luồng nạp định kỳ hàng tháng. |
| 2 | **Mã số thuế (MST) doanh nghiệp VN bị Excel cắt mất số `0` ở đầu** (còn 9 hoặc 12 số thay vì 10/13 số) | 58.048 dòng | Khôi phục số `0` bằng `LPAD` về chuẩn 10/13 ký tự kiểu chuỗi (`VARCHAR`) và gắn cờ `dq_mst_padded_flag`. |
| 3 | **3 MST gắn với nhiều cách viết tên doanh nghiệp khác nhau & yêu cầu bảo mật PII** | 1.254 doanh nghiệp VN | Lấy MST đã chuẩn hóa làm Business Key, **băm 1 chiều SHA-256 kèm muối (salt)** và thay toàn bộ thông tin định danh (MST, tên, địa chỉ, SĐT) bằng mã giả danh `EXP_0001`..`EXP_1254` ở tầng Mart. |
| 4 | **Tên công ty nhập khẩu nước ngoài viết không đồng nhất** (dấu chấm/phẩy, `CO., LTD` vs `COMPANY LIMITED`, `L.L.C` vs `LLC`...) | 5.734 chuỗi tên gốc | Chuẩn hóa ký tự + hậu tố pháp lý bằng Regex kết hợp bảng ánh xạ `config/customer_mapping.csv` (**Entity Resolution**), gộp còn **5.323 thực thể** (giảm 411 biến thể trùng). |
| 5 | **Trộn lẫn khách hàng B2B định danh với khách lẻ / hành khách sân bay** | 13 nhãn bán lẻ sân bay (8.682 dòng) + 4 nhãn hành khách (1.970 dòng) | Phân loại `customer_type` thành `IDENTIFIED_B2B` (5.305 thực thể, chiếm `99,66%` kim ngạch sạch), `RETAIL_AIRPORT`, `PASSENGER` và `UNKNOWN`; đặt cờ `is_identifiable` mà không lọc nhầm doanh nghiệp thật có chữ `RETAIL` trong tên. |
| 6 | **Nước nhập khẩu thiếu hoặc ghi `Viet Nam`** (xuất tại chỗ, DNCX, bán lẻ miễn thuế sân bay) | 7.453 dòng thiếu + 14.885 dòng `Viet Nam` | Ánh xạ qua `config/market_region_map.csv` thành 169 thị trường (167 quốc tế + `Viet Nam` + `UNKNOWN`), tách rõ cột `market_scope` (`INTERNATIONAL` / `DOMESTIC_ON_SPOT` / `UNKNOWN`) và `region_group` (không bỏ sót quốc gia nào). |
| 7 | **Một nhà nhập khẩu nhận hàng tại nhiều quốc gia đích khác nhau** | 480 đối tác (ví dụ `OLAM INTERNATIONAL LIMITED` giao tới 36 thị trường) | Thiết kế Star Schema **tách độc lập `dim_market` khỏi `dim_customer`**, tránh làm sai lệch địa lý khi gộp theo khách hàng. |
| 8 | **Ngoại lệ đơn giá / trị giá nghiêm trọng làm méo xu hướng tháng** | 623 dòng (`0,61%`) gây chênh `92,15 triệu USD` (chính là cụm bán lẻ sân bay 03/05 `57,44 triệu USD` và 1 dòng tháng 2 `34,12 triệu USD`) | **Không xóa dòng** để giữ nguyên đối soát kiểm toán. Gắn cờ `dq_severe_price_anomaly_flag` và `is_analytical_valid` nhằm cung cấp song song 2 lát cắt: **Reported (`1.368,59 triệu USD`)** và **Clean Analytical (`1.276,44 triệu USD`)**. |
| 9 | **Lệch đơn giá nguyên tệ so với đơn giá USD (>1%) khi `Nguyên tệ = USD`** | 10.175 dòng | Gắn cờ cảnh báo mềm `dq_price_mismatch_flag` và tính cột tham chiếu `implied_orig_usd_value` phục vụ kiểm toán. |
| 10 | **Đơn vị tính không đồng nhất và lỗi ánh xạ `Thể tích (barrel)`** (thực chất là thùng carton) | 7.912 dòng `barrel`; 19.966 dòng khối lượng chuẩn (`58,24%` kim ngạch) | Chỉ quy đổi sang `std_weight_kg` cho 3 đơn vị khối lượng chắc chắn (`kg`, `tấn`, `lbs`). Tuyệt đối **không quy đổi** `barrel`, `hộp`, `gói`, `túi`, `thùng`; gắn cờ `is_mislabeled_barrel_flag` và `is_weight_convertible`. |
| 11 | **Ngày hợp đồng giả (sentinel `1900-12-30` / `1901-01-30`) hoặc lớn hơn ngày tờ khai / năm > 2026** | 12.163 ngày giả + 248 ngày sau tờ khai + 20 dòng năm > 2026 | Chuyển ngày ngoài khoảng `[2020-01-01, 2026-12-31]` về `NULL` và gắn cờ `dq_invalid_contract_date_flag`. |
| 12 | **Giá trị rác `'0'` ở `Nguyên tệ`, `Phương thức thanh toán`, `Số hợp đồng`** | 89 / 1.321 / 10.525 dòng | Chuẩn hóa về `UNKNOWN` (với cột phân loại) hoặc `NULL` (với số hợp đồng). |

---

## 3. Luồng chạy End-to-End của hệ thống

```mermaid
flowchart TD
    A["Tệp Excel gốc (101.977 dòng, 33 cột)"] -->|"src/split_monthly.py"| B["07 tệp Parquet theo tháng (data/raw_monthly/) + monthly_manifest.json"]
    A -->|"src/split_monthly.py"| S["Mẫu 525 dòng ẩn danh (data/sample/export_sample_anon.parquet)"]
    A -->|"src/split_monthly.py"| P["Báo cáo profiling (reports/raw_data_profile.md)"]

    B -->|"src/cli.py -> src/etl_pipeline.py (Pre-check Schema)"| C["Tầng RAW: raw.export_declarations + meta.file_manifest"]
    C -->|"sql/02_staging_transform.sql (Làm sạch, Entity Resolution, Ẩn danh, Gắn cờ DQ)"| D["Tầng STAGING: staging.stg_export_lines"]
    D -->|"sql/03_mart_dimensions.sql + sql/04_mart_fact_and_views.sql"| E["Tầng MART: Star Schema (1 Fact + 5 Dim) + 2 Bảng tổng hợp + 1 View Case Study"]

    E -->|"Tự động đối soát & DQ Checks"| F["meta.pipeline_runs & meta.reconciliation_log (0 dòng lệch, 0.00 USD lệch)"]
    E -->|"export_mart_for_powerbi()"| G["data/mart_exports/ (09 Parquet + 03 CSV cho Power BI Desktop)"]
    E -->|"sql/05_kpi_queries.sql"| H["reports/kpi_summary.md & .json"]
    E -->|"tests/ (pytest) & src/benchmark.py"| I["11/11 Test PASS + reports/benchmark_results.md"]
```

### Vai trò của từng thành phần mã nguồn

- **`src/split_monthly.py`**: Đọc tệp Excel gốc (dùng bộ đọc XML chuẩn an toàn với kiểu dữ liệu Excel), kiểm tra phạm vi ngày, tách 7 phân vùng Parquet tháng, tính mã băm SHA-256 cho `monthly_manifest.json`, sinh tập mẫu 525 dòng ẩn danh (`75 dòng/tháng`, `seed=42`) và sinh báo cáo khảo sát `reports/raw_data_profile.*`.
- **`src/etl_pipeline.py`**: Bộ điều phối ETL chính (`ExportDataMartPipeline`), đảm nhiệm:
  1. Khởi tạo schema & nạp 3 bảng danh mục chuẩn từ `config/` (`hs20_reference.csv`, `market_region_map.csv`, `customer_mapping.csv`).
  2. Kiểm tra cấu trúc cột đầu vào (**Fail-fast Schema Validation** — thiếu cột bắt buộc là dừng ngay trước khi chạm vào kho).
  3. Nạp từng tháng trong **transaction** theo cơ chế **Delete–Insert cô lập theo `report_month`**.
  4. Chạy bộ kiểm tra chất lượng (**DQ-01 đến DQ-04**) và **đối soát tự động 3 tầng** (`Raw = Staging = Fact = Mart`); nếu vi phạm trong chế độ strict sẽ **rollback** để bảo vệ dữ liệu đang sạch trong Mart.
  5. Ghi nhật ký vận hành (`meta.file_manifest`, `meta.pipeline_runs`, `meta.reconciliation_log`).
  6. Xuất 09 tệp Parquet + 03 tệp CSV cho Power BI và tổng hợp báo cáo 5 KPI (`reports/kpi_summary.*`).
- **`src/cli.py`** *(lệnh `uv run kltn-etl`)*: Giao diện dòng lệnh 1 bước với 5 lệnh con: `run-all`, `run-month`, `run-sample`, `export-bi`, `status`.
- **`sql/01` → `sql/05`**: Toàn bộ logic định nghĩa bảng, biến đổi dữ liệu, xây Star Schema và truy vấn 5 KPI được viết tách bạch bằng SQL chuẩn hóa (dễ bảo trì và dễ chuyển sang PostgreSQL nếu cần).
- **`src/benchmark.py`**: Tự động đo hiệu năng thực nghiệm 2 bài toán (`BM-01`: mở rộng quy mô 1 → 3 → 7 tháng; `BM-02`: so sánh độ trễ 5 KPI giữa bảng phẳng Raw, Star Schema và Mart tổng hợp qua trung vị 10 lần lặp).
- **`tests/`**: Bộ kiểm thử tự động `pytest` gồm 11 bài test (chi tiết ở Mục 6).

---

## 4. Kiến trúc dữ liệu 3 tầng trong DuckDB (`warehouse/kltn_export.duckdb`)

Hệ thống tổ chức thành **4 schema rõ ràng** trong cùng một cơ sở dữ liệu DuckDB (~95,26 MB cho cả 7 tháng):

1. **Schema `meta` (Quản trị & Danh mục tham chiếu):**
   - `meta.file_manifest`: theo dõi 7 tệp nguồn theo `report_month`, `file_sha256`, số dòng, tổng USD và `load_count` (số lần nạp).
   - `meta.pipeline_runs`: nhật ký từng lần chạy (`run_id`, chế độ, trạng thái `SUCCESS`/`FAILED`, thời lượng).
   - `meta.reconciliation_log`: nhật ký đối soát từng tháng giữa Raw, Staging, Fact và Mart.
   - `meta.ref_hs20`, `meta.ref_market_region`, `meta.ref_customer_mapping`: 3 bảng tham chiếu nạp từ `config/*.csv`.
2. **Schema `raw` (Tầng dữ liệu thô bất biến):**
   - `raw.export_declarations` (`101.977` dòng): giữ nguyên 33 cột gốc từ Parquet tháng cộng thêm metadata (`report_month`, `source_file_name`, `source_month_row_num`) để truy vết nguồn gốc từng dòng hàng.
3. **Schema `staging` (Tầng làm sạch, chuẩn hóa & gắn cờ):**
   - `staging.stg_export_lines` (`101.977` dòng): áp dụng đủ 12 quy tắc xử lý ở Mục 2, sinh khóa đại diện `export_line_sk = sha256(report_month || '|' || source_month_row_num)` đảm bảo xác định và bất biến khi nạp lại.
4. **Schema `mart` (Tầng trình diễn — Kimball Star Schema & Bảng tổng hợp):**
   - **Định nghĩa hạt dữ liệu (Grain):** `1 dòng trong fact_export_line = 1 dòng hàng trên tờ khai hải quan xuất khẩu` (khóa chính `export_line_sk`).
   - **Bảng sự kiện (Fact):** `mart.fact_export_line` (`101.977` dòng, kết nối 5 khóa ngoại `*_sk`, không có khóa ngoại mồ côi).
   - **05 bảng chiều (Dimensions):**
     - `mart.dim_date` (`210` ngày, `2026-02-03` → `2026-08-31`, theo kỳ tháng/quý/tuần).
     - `mart.dim_customer` (`5.323` bản ghi: `5.305` B2B định danh + `17` bán lẻ sân bay/hành khách + `1` `UNKNOWN`).
     - `mart.dim_exporter` (`1.255` bản ghi: `1.254` mã ẩn danh `EXP_0001..EXP_1254` + `1` `UNKNOWN`, tuyệt đối không chứa tên/MST thật).
     - `mart.dim_market` (`169` bản ghi: `167` thị trường quốc tế + `Viet Nam` + `UNKNOWN`, kèm `market_scope` và `region_group`).
     - `mart.dim_product` (`86` bản ghi: `85` mã HS8 Chương 20 + `1` `UNKNOWN`, phân cấp HS8 → HS6 → HS4 và cờ `is_juice_hs2009`).
   - **02 bảng tổng hợp sẵn (Pre-aggregated Marts) & 01 View chuyên đề:**
     - `mart.mart_market_monthly`: tổng hợp sẵn theo tháng × thị trường × sản phẩm (phục vụ KPI-01..04).
     - `mart.mart_customer_summary`: tổng hợp sẵn xuyên suốt 7 tháng theo từng thực thể khách hàng (số tờ khai, số dòng, kim ngạch sạch, giá trị bình quân/tờ khai, số thị trường đích, số tháng hoạt động — phục vụ KPI-05).
     - `mart.vw_case_study_usa_juice`: lát cắt riêng cho Case Study doanh nghiệp OEM nước ép trái cây (HS `2009`) xuất sang thị trường Hoa Kỳ.

---

## 5. Ba cơ chế kỹ thuật trọng tâm của phần Data Engineering

1. **Tách bạch 2 lát cắt số liệu (Auditability vs Analytical Cleanliness):**
   - Thay vì xóa 623 dòng bất thường đơn giá (sẽ làm lệch kiểm toán khi đối chiếu với tổng khai báo), hệ thống giữ đủ `101.977` dòng và quản lý bằng cột cờ `is_analytical_valid`.
   - Nhờ đó, **lát cắt Reported** khớp tuyệt đối `USD 1.368.588.531,19` với tệp gốc, còn **lát cắt Clean Analytical** (`USD 1.276.437.476,25`) loại bỏ được đột biến giả `57,44 triệu USD` ngày 03/05 và `34,12 triệu USD` tháng 2 để phản ánh đúng xu hướng kinh doanh.
2. **Nạp tăng trưởng lũy đẳng (Partition-Isolated Delete–Insert):**
   - Mỗi lần nạp 1 tháng (kể cả chạy lại nhiều lần), pipeline chỉ xóa và ghi lại đúng phân vùng `WHERE report_month = $report_month` trên `raw`, `staging`, `fact_export_line` và `mart_market_monthly`, sau đó làm mới Dimension/Summary và đối soát.
   - Chạy lại `2026-05` lần 2 không làm thay đổi số dòng (`15.142`) hay tổng USD (`275.084.653,89`), chỉ cập nhật `load_count = 2` trong `meta.file_manifest`.
3. **Bảo mật dữ liệu & Khả năng tái lập độc lập (Reproducibility):**
   - `.gitignore` chặn tuyệt đối tệp Excel nguồn (`data/raw_source/`), Parquet tháng (`data/raw_monthly/`), tệp xuất Mart (`data/mart_exports/`) và cơ sở dữ liệu DuckDB cục bộ (`warehouse/*.duckdb`).
   - Tầng Mart chỉ chứa mã giả danh `EXP_0001..1254` cho doanh nghiệp xuất khẩu Việt Nam; tên nhà nhập khẩu nước ngoài được hiển thị theo cho phép của đơn vị thực tập.
   - Tập mẫu 525 dòng ẩn danh (`data/sample/export_sample_anon.parquet`) đi kèm trong kho mã nguồn giúp bất kỳ ai tái lập toàn bộ pipeline và kiểm thử trên máy sạch mà không cần tệp gốc.

---

## 6. Kiểm thử tự động (11/11 PASS) & Thực nghiệm hiệu năng

### 6.1. Bộ kiểm thử tự động `pytest` (`tests/`)

- **05 bài kiểm thử chuẩn (`tests/test_dq_and_reconciliation.py`):**
  1. `DQ-01..DQ-04` trên tập mẫu ẩn danh (tính đầy đủ, đúng định dạng HS `^20xxxxxx`, duy nhất khóa chính, 0 khóa ngoại mồ côi, trị giá/số lượng dương, không còn ngày hợp đồng sentinel, 0 PII trong `dim_exporter`).
  2. `REC-01`: đối soát chính xác tuyệt đối số dòng và tổng USD giữa `Raw = Staging = Fact = Mart` (sai số `< 0,01 USD`).
  3. `ETL-01`: chạy lại toàn bộ tập mẫu lần 2 — số dòng Fact, tổng USD và số bản ghi 4 bảng Dim không đổi, `load_count >= 2`.
  4. `DQ-03c`: khẳng định các dòng `Thể tích (barrel)` không bao giờ bị quy đổi sang `std_weight_kg`.
  5. Kiểm chứng kho đầy đủ 7 tháng (`101.977` dòng, `USD 1.368.588.531,19`, `0` quốc gia chưa ánh xạ vùng, `0` lỗi lọc nhầm công ty B2B có chữ `RETAIL`).
- **06 bài kiểm thử tiêm lỗi chủ đích — Fault Injection (`tests/test_fault_injection.py`):**
  - `FT-01`: Xóa cột bắt buộc `HS code` → Fail-fast chặn ngay bằng `SchemaValidationError`, giữ nguyên vẹn dữ liệu tháng trước đó trong Mart.
  - `FT-02`: Tiêm 5 dòng sai chương HS (`08013200`) → `DQ-01b` bắt đủ 5/5 và rollback.
  - `FT-03`: Tiêm 5 dòng trị giá USD âm / bằng 0 / `NULL` → `DQ-03a` bắt đủ 5/5 và rollback.
  - `FT-04`: Nạp lặp lại cùng một tệp tháng `2026-05` hai lần → không trùng dòng, `load_count = 2`.
  - `FT-05`: Mô phỏng lỗi JOIN nhân dòng (fan-out) trong `mart_market_monthly` → hàm đối soát tự động bắt lỗi (`status = FAIL`, báo đúng `row_diff` và `usd_diff`).
  - `FT-06`: Tiêm MST 9 chữ số bị cắt số `0` và 3 biến thể viết khác nhau của `STAR SNACKS` → tự động nối số `0`, gộp thành 1 `exporter_sk` và 1 `customer_sk` (`STAR SNACKS CO. LLC`, `raw_variant_count = 3`).

### 6.2. Thực nghiệm Benchmark (`reports/benchmark_results.md`)

- **BM-01 (Khả năng mở rộng quy mô nạp 1 → 3 → 7 tháng):**
  - 1 tháng (`11.026` dòng): `0,95 giây` | DuckDB `15,76 MB` | Peak Python RAM `2,00 MB`.
  - 3 tháng (`40.487` dòng): `2,83 giây` | DuckDB `48,76 MB` | Peak Python RAM `2,03 MB`.
  - 7 tháng (`101.977` dòng): `8,52 giây` (~11.973 dòng/giây) | DuckDB `95,26 MB` | Peak Python RAM `2,04 MB` (tăng trưởng tuyến tính, bộ nhớ Python gần như phẳng nhờ đẩy toàn bộ xử lý xuống SQL của DuckDB).
- **BM-02 (Độ trễ truy vấn 5 KPI — trung vị 10 lần lặp, bảng phẳng Raw → Mart tổng hợp):**
  - `KPI-01 & 02` (Kim ngạch tháng & MoM%): `8,73 ms → 3,05 ms` (**nhanh hơn 2,9x**).
  - `KPI-03a` (Top 15 thị trường): `15,79 ms → 2,67 ms` (**nhanh hơn 5,9x**).
  - `KPI-03b` (Cơ cấu sản phẩm HS4): `12,19 ms → 2,33 ms` (**nhanh hơn 5,2x**).
  - `KPI-04` (Chỉ số tập trung HHI): `15,55 ms → 2,41 ms` (**nhanh hơn 6,5x**).
  - `KPI-05` (Top 15 khách hàng B2B sau Entity Resolution): `78,80 ms → 2,33 ms` (**nhanh hơn 33,8x**).

---

## 7. Kết quả 5 KPI và Case Study đã sinh tự động (`reports/kpi_summary.md`)

- **KPI-01 & KPI-02 (Kim ngạch & Tăng trưởng MoM%):** Tổng 7 tháng đạt `1.276,44 triệu USD` (Clean Analytical; Reported: `1.368,59 triệu USD`), đỉnh vào tháng 5 (`217,64 triệu USD`, `+17,63%` MoM sạch), ổn định quanh `200–203 triệu USD` trong tháng 7–8.
- **KPI-03a & KPI-04 (Thị trường & Mức độ tập trung HHI):**
  - `167` thị trường quốc tế đạt tổng `1.234,37 triệu USD` (Clean).
  - **`HHI = 924,90`** (nhỏ hơn ngưỡng 1.500 → cơ cấu thị trường xuất khẩu phân tán lành mạnh, không phụ thuộc đơn cực).
  - **`CR5 = 59,50%`** (Trung Quốc `17,98%`, Hoa Kỳ `17,21%`, Singapore `12,58%`, Nhật Bản `5,87%`, Hàn Quốc `5,86%`); **`CR10 = 75,54%`**.
- **KPI-03b (Cơ cấu sản phẩm HS4):** Hai nhóm chủ lực **`2008`** (trái cây/hạt chế biến, hạt điều, trái cây sấy: `688,52 triệu USD`, `53,94%`) và **`2009`** (nước ép trái cây & nước dừa: `400,51 triệu USD`, `31,38%`) chiếm tới **`85,32%`** tổng kim ngạch sạch.
- **KPI-05 (Khách hàng B2B định danh):** `5.305` thực thể B2B chiếm `99,66%` kim ngạch sạch (`1.272,14 triệu USD`), dẫn đầu là `OLAM INTERNATIONAL LIMITED` (`328,36 triệu USD`, 36 thị trường), `SAM'S (SHANGHAI) INVESTMENT CO. LTD.` (`41,79 triệu USD`) và `STAR SNACKS CO. LLC` (`30,32 triệu USD`).
- **Case Study (OEM Nước ép HS `2009` vào Hoa Kỳ):** `5.357` dòng hàng, `2.184` tờ khai, `260` nhà nhập khẩu B2B định danh, kim ngạch sạch `81,53 triệu USD` — tập trung tới `93,08%` vào hai mã `20098999` (`65,73 triệu USD`) và `20098920` (`10,16 triệu USD`), với các khách hàng trọng điểm như `OLDE THOMPSON LLC`, `ADVANCED BUSINESS STRATEGIES LLC`, `VINUT USA LLC`, `ALL MARKET SINGAPORE PTE. LTD.` và `ITI TROPICALS`.

---

## 8. Hiện trạng sản phẩm trong thư mục dự án

### Đã hoàn thiện và kiểm chứng
- **Pipeline ETL, CLI & SQL 3 tầng:** `src/`, `sql/`, `config/`, `pyproject.toml`, `uv.lock`.
- **Kho dữ liệu DuckDB & Tệp xuất Power BI:** `warehouse/kltn_export.duckdb` và `data/mart_exports/` (09 Parquet + 03 CSV).
- **Bộ kiểm thử & Báo cáo định lượng tự động:** `tests/` (11/11 PASS), `reports/raw_data_profile.*`, `reports/kpi_summary.*`, `reports/benchmark_results.*`.
- **Sơ đồ kỹ thuật chuẩn draw.io đen trắng (300 DPI):** `docs/figures/fig1_architecture_3layers.png`, `fig2_star_schema_erd.png`, `fig3_etl_idempotency_flow.png` (kèm tệp nguồn `.drawio` và `.dbml`).
- **Báo cáo KLTN (61 trang đúng mẫu APD):** `docs/report/mau-bao-cao-chuan.docx` (đủ Mở đầu, Chương 1 mở rộng cơ sở lý luận & tổng quan nghiên cứu dạng văn xuôi, Chương 2 kỹ thuật chi tiết, Chương 3 sơ thảo với số liệu thật, Kết luận và 13 Tài liệu tham khảo).

### Phần dự kiến hoàn thiện ở bước tiếp theo (sau nhận xét của GVHD)
- Xây dựng tệp **Power BI Desktop (`.pbix`)** từ `data/mart_exports/` theo `docs/contracts/03_powerbi_build_guide.md`, chụp ảnh Dashboard thật bổ sung vào Mục 3.3 của báo cáo và bổ sung Phụ lục.
- *(Nếu giảng viên yêu cầu chuyển hệ quản trị)*: Chuyển lớp lưu trữ từ DuckDB sang PostgreSQL dựa trên cùng thiết kế Star Schema và SQL 3 tầng hiện có.
