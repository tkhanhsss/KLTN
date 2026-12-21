# Hướng Dẫn Xây Dựng Dashboard Power BI Desktop (Đọc Trực Tiếp Tầng Mart Parquet)

## 1. Cài đặt Power BI Desktop (1 lệnh PowerShell)
```powershell
winget install --id 9NTXR16HNW1T -s msstore --accept-package-agreements --accept-source-agreements
```

## 2. Kết nối dữ liệu tầng Mart (`data/mart_exports/`)
Pipeline đã tự động xuất 9 tệp Parquet chuẩn hóa tại `data/mart_exports/` (không cần cài driver ODBC DuckDB):
- **Bảng Fact:** `fact_export_line.parquet` (`101.977` dòng)
- **05 Bảng Dimension:** `dim_date.parquet`, `dim_customer.parquet`, `dim_exporter.parquet`, `dim_market.parquet`, `dim_product.parquet`
- **Bảng/View tổng hợp nhanh:** `mart_market_monthly.parquet`, `mart_customer_summary.parquet`, `vw_case_study_usa_juice.parquet`

**Cách nạp trong Power BI Desktop:**
1. Chọn **Home → Get Data → More... → Parquet**.
2. Nạp 6 bảng Star Schema (`fact_export_line` và 5 bảng `dim_*`) vào Model.
3. Vào tab **Model View**, xác nhận 5 quan hệ `1 → *` (Single direction):
   - `dim_date[date_sk]` → `fact_export_line[date_sk]`
   - `dim_customer[customer_sk]` → `fact_export_line[customer_sk]`
   - `dim_exporter[exporter_sk]` → `fact_export_line[exporter_sk]`
   - `dim_market[market_sk]` → `fact_export_line[market_sk]`
   - `dim_product[product_sk]` → `fact_export_line[product_sk]`

## 3. Bộ công thức DAX chuẩn (Tạo bảng `_Measures`)

```dax
// KPI-01a: Kim ngạch khai báo gốc (dùng đối soát Raw = Mart)
Reported Export USD = SUM(fact_export_line[reported_usd_value])

// KPI-01b: Kim ngạch sạch (lọc 623 dòng lỗi đơn giá nghiêm trọng)
Clean Export USD =
CALCULATE(
    SUM(fact_export_line[reported_usd_value]),
    fact_export_line[is_analytical_valid] = TRUE()
)

// Chênh lệch do bất thường đơn giá
Anomaly USD Impact = [Reported Export USD] - [Clean Export USD]

// KPI-02: Tăng trưởng kim ngạch tháng (MoM % - Clean)
MoM Growth % (Clean) =
VAR CurrentMonth = [Clean Export USD]
VAR PrevMonth =
    CALCULATE(
        [Clean Export USD],
        DATEADD(dim_date[full_date], -1, MONTH)
    )
RETURN
    DIVIDE(CurrentMonth - PrevMonth, PrevMonth)

// Số tờ khai duy nhất (CHỐNG NHÂN BẢN DÒNG HÀNG)
Unique Declarations = DISTINCTCOUNT(fact_export_line[declaration_no])

// KPI-05: Kim ngạch bình quân / tờ khai (Clean)
Avg Clean USD per Decl =
DIVIDE(
    [Clean Export USD],
    CALCULATE(
        DISTINCTCOUNT(fact_export_line[declaration_no]),
        fact_export_line[is_analytical_valid] = TRUE()
    )
)

// KPI-04: Chỉ số tập trung thị trường quốc tế HHI (thang 0–10.000)
International HHI =
VAR TotalIntl =
    CALCULATE(
        [Clean Export USD],
        ALLSELECTED(dim_market),
        dim_market[market_scope] = "INTERNATIONAL"
    )
RETURN
    SUMX(
        FILTER(
            VALUES(dim_market[market_name_std]),
            CALCULATE(MAX(dim_market[market_scope])) = "INTERNATIONAL"
        ),
        VAR SharePct = DIVIDE([Clean Export USD], TotalIntl) * 100
        RETURN SharePct * SharePct
    )

// Sản lượng quy đổi chuẩn (kg) - chỉ tính cho kg/tấn/lbs
Std Weight (Tons) =
DIVIDE(
    CALCULATE(
        SUM(fact_export_line[std_weight_kg]),
        fact_export_line[is_analytical_valid] = TRUE()
    ),
    1000
)
```

## 4. Bố cục 02 Trang Dashboard (khớp Mục 3.3 Đề cương)

### Trang 1: Market & Product Overview (Phân tích Thị trường & Sản phẩm)
- **Slicer thanh trên:** `dim_date[year_month]`, `dim_market[market_scope]` (mặc định `INTERNATIONAL`), `dim_market[region_group]`, `dim_product[hs_code_4]`.
- **05 KPI Cards:** `Clean Export USD`, `Reported Export USD`, `Anomaly USD Impact`, `Unique Declarations`, `International HHI` (`924,90`).
- **Biểu đồ 1 (Line & Clustered Column):** So sánh xu hướng tháng `Reported Export USD` vs `Clean Export USD` + đường `MoM Growth % (Clean)` (làm nổi bật trực quan tác động lỗi Tháng 2 & Tháng 5!).
- **Biểu đồ 2 (Horizontal Bar):** Top 15 Thị trường nhập khẩu (`dim_market[market_name_std]`) theo `Clean Export USD` & `% Tỷ trọng`.
- **Biểu đồ 3 (Treemap / Bar):** Cơ cấu nhóm sản phẩm `dim_product[hs_code_4]` (HS 2008: 53,94%, HS 2009: 31,38%...).

### Trang 2: Customer Intelligence & Case Study Hoa Kỳ – HS 2009
- **Slicer thanh trên:** `dim_customer[is_identifiable]` (mặc định `TRUE`), `dim_market[market_name_std]` (chọn `United States of America` khi demo Case Study), `dim_product[is_juice_hs2009]` (chọn `TRUE` khi demo Case Study).
- **04 KPI Cards:** Số nhà nhập khẩu B2B định danh, `Clean Export USD`, `Unique Declarations`, `Avg Clean USD per Decl`.
- **Biểu đồ 1 (Bar Chart):** Top 15 Nhà nhập khẩu B2B (`dim_customer[customer_display_name]`) theo `Clean Export USD` (hiển thị tooltip `raw_variant_count` để khoe kết quả Entity Resolution!).
- **Biểu đồ 2 (Scatter Plot):** `Unique Declarations` (trục X) vs `Clean Export USD` (trục Y) — nhận diện nhóm khách hàng mua lớn & đều đặn.
- **Bảng chi tiết (Table — Sàng lọc đối tác tiềm năng):** `customer_display_name`, `hs_code_8`, `Unique Declarations`, `Clean Export USD`, `Avg Clean USD per Decl`, `raw_variant_count` — bấm bộ lọc `USA + HS 2009` sẽ lọc ngay 260 nhà nhập khẩu nước ép tại Hoa Kỳ (dẫn đầu `OLDE THOMPSON LLC`, `ADVANCED BUSINESS STRATEGIES LLC`, `VINUT USA LLC`, `ALL MARKET SINGAPORE PTE. LTD.`...).
