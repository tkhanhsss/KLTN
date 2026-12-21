# Customer & Market Data Mart — Xuất Khẩu FMCG Việt Nam Nhóm Rau Quả Chế Biến (HS Chương 20, T2–T8/2026)

## 1. Thông tin đề tài
- **Tên đề tài:** Xây dựng Customer & Market Data Mart cho hoạt động xuất khẩu FMCG Việt Nam nhóm rau quả chế biến từ dữ liệu hải quan (giai đoạn T2–T8/2026).
- **Định hướng chuyên môn:** Data Engineering (DE).
- **Câu hỏi nghiên cứu chính:** Customer & Market Data Mart cần được thiết kế với kiến trúc phân tầng, định nghĩa hạt dữ liệu (Grain) và quy trình xử lý ETL như thế nào để biến đổi dữ liệu hải quan xuất khẩu rau quả chế biến từ trạng thái thô sang chuẩn hóa, hỗ trợ cập nhật theo tháng và phục vụ phân tích nhất quán theo thị trường, sản phẩm và khách hàng?
- **Câu hỏi phụ 1 (Kỹ thuật & Chất lượng):** Hệ thống quy tắc kiểm tra chất lượng, kiểm thử lỗi chủ đích (fault injection) và cơ chế đối soát tự động sau ETL giúp phát hiện các khuyết tật dữ liệu trọng yếu, đảm bảo tính lũy đẳng (idempotency) và nhất quán số liệu giữa Raw – Staging – Mart như thế nào?
- **Câu hỏi phụ 2 (Ứng dụng kinh doanh):** Hạ tầng Customer & Market Data Mart cung cấp những chỉ số và góc nhìn thực tiễn nào để đánh giá cơ cấu thị trường, mức độ tập trung (HHI) và nhận diện nhóm nhà nhập khẩu trọng điểm (minh họa case study doanh nghiệp OEM nước ép trái cây HS 2009 thâm nhập thị trường Hoa Kỳ)?

## 2. Nguồn dữ liệu & Cam kết đạo đức
- **Nguồn:** Dữ liệu tờ khai hải quan xuất khẩu Chương 20 HS do đơn vị thực tập cung cấp.
- **Phạm vi khóa cứng:** 07 tháng hoàn chỉnh từ `03/02/2026` đến `31/08/2026` (`101.977` dòng hàng, `36.684` tờ khai, `85` mã HS 8 chữ số).
- **Cam kết bảo mật:**
  - Tệp dữ liệu gốc `data/raw_source/data_20_X_T2_T8_2026.xlsx` và kho dữ liệu đầy đủ **không được đưa lên kho mã nguồn công khai** (đã chặn qua `.gitignore`).
  - Thông tin định danh doanh nghiệp xuất khẩu Việt Nam (`MST`, tên công ty, địa chỉ, điện thoại) được **giả danh hóa** (`EXP_0001..EXP_1254`) tại tầng Staging/Mart.
  - Kho mã nguồn đính kèm tập dữ liệu mẫu nhỏ đã ẩn danh tại `data/sample/export_sample_anon.parquet` để giảng viên và hội đồng tái lập toàn bộ luồng xử lý và kiểm thử độc lập trên môi trường sạch.

## 3. Cấu trúc thư mục
```text
KLTN/
├── README.md                 # Tổng quan dự án, cấu trúc thư mục & hướng dẫn chạy
├── pyproject.toml            # Khai báo dự án, thư viện, CLI entrypoint (kltn-etl) & cấu hình pytest
├── uv.lock                   # Lockfile đảm bảo tái lập môi trường nhất quán bằng uv
├── .python-version           # Phiên bản Python chuẩn của dự án (3.13)
├── .gitignore                # Chặn tệp nguồn/PII, DuckDB cục bộ, .venv và file tạm Word
├── config/                   # Cấu hình pipeline, bảng danh mục HS20, ánh xạ thị trường & khách hàng
├── data/
│   ├── raw_source/           # (Gitignored) Tệp Excel gốc & từ điển dữ liệu do đơn vị thực tập cung cấp
│   ├── raw_monthly/          # (Gitignored) 07 tệp Parquet tách theo tháng (2026-02..2026-08) & manifest
│   ├── sample/               # Tập mẫu 525 dòng đã ẩn danh dùng để chạy kiểm chứng tái lập trên máy sạch
│   └── mart_exports/         # (Gitignored) 09 tệp Parquet + 03 CSV tầng Mart xuất cho Power BI Desktop
├── sql/                      # Mã SQL DDL, Staging, Star Schema (Dim/Fact), Mart Views & KPI
├── src/                      # Mã nguồn lõi Data Engineering: CLI, split_monthly, ETL pipeline, benchmark
├── scripts/                  # Công cụ phụ trợ: xuất sơ đồ draw.io (render_drawio.py) & báo cáo Word (build_report.py)
├── tests/                    # Bộ kiểm thử tự động pytest (DQ-01..04, REC-01, ETL-01, Fault Injection FT-01..06)
├── warehouse/                # (Gitignored) Cơ sở dữ liệu DuckDB cục bộ (kltn_export.duckdb, kltn_sample.duckdb)
├── bi/                       # Tầng Power BI Desktop (.pbix & ảnh chụp Dashboard ở Chương 3)
├── reports/                  # Báo cáo profiling, kết quả KPI và kết quả benchmark sinh tự động từ mã
└── docs/
    ├── report/               # Sản phẩm nộp giảng viên: Báo cáo KLTN (mau-bao-cao-chuan.docx) & Đề cương
    ├── guides/               # Hướng dẫn chạy trên máy mới (01_setup_and_run_guide.md) & Tổng quan hệ thống (02_system_overview.md)
    ├── contracts/            # Hồ sơ thiết kế kỹ thuật (Phiếu đề xuất E1, KPI/DQ Contract E3-E4, hướng dẫn Power BI)
    ├── figures/              # Sơ đồ PNG 300 DPI & tệp nguồn chuẩn draw.io/DBML (figures/source/)
    └── references/           # Tài liệu hướng dẫn KLTN 7 tuần của khoa
```

## 4. Yêu cầu môi trường & Cài đặt (sử dụng `uv`)
- **Python:** 3.11+ (khóa chuẩn `3.13` trong `.python-version`, quản lý qua `uv`)
- **Package Manager:** [`uv`](https://docs.astral.sh/uv/) (`pyproject.toml` + `uv.lock`)
- **SQL Engine:** DuckDB nhúng (`duckdb>=1.1.0`)
- **BI Tool:** Power BI Desktop

```powershell
# Đồng bộ môi trường ảo .venv và cài đặt toàn bộ thư viện theo uv.lock
uv sync

# (Tùy chọn) Chỉ cài lõi ETL không kèm nhóm dev/docs
uv sync --no-default-groups
```

## 5. Hướng dẫn chạy lần lượt (Cập nhật dần theo các mốc tuần)

### Bước 1 — Tách dữ liệu theo kỳ tháng, sinh mẫu ẩn danh & chạy profiling (Tuần 1)
```powershell
uv run python src/split_monthly.py
```
- Đầu ra:
  - `data/raw_monthly/export_2026_02.parquet` .. `export_2026_08.parquet`
  - `data/raw_monthly/monthly_manifest.json` (tên tệp, số dòng, tổng USD, SHA-256)
  - `data/sample/export_sample_anon.parquet` (525 dòng mẫu đã ẩn danh toàn bộ thông tin doanh nghiệp VN)
  - `reports/raw_data_profile.json` và `reports/raw_data_profile.md`

### Bước 2 — Chạy pipeline ETL 1 lệnh (Raw → Staging → Mart + Xuất BI & KPI)
```powershell
# Chạy toàn bộ 07 tháng (T2–T8/2026), đối soát, xuất Parquet cho Power BI và báo cáo KPI
uv run kltn-etl run-all
# (hoặc: uv run python -m src.cli run-all)

# Chạy lại riêng 01 tháng để kiểm chứng tính lũy đẳng (Delete–Insert)
uv run kltn-etl run-month --month 2026-05

# Xem nhật ký manifest và lịch sử chạy pipeline
uv run kltn-etl status
```

### Bước 3 — Chạy tái lập trên môi trường sạch (không cần tệp Excel gốc)
```powershell
# Chạy trọn vẹn ETL trên 525 dòng mẫu đã ẩn danh (data/sample/export_sample_anon.parquet)
uv run kltn-etl run-sample
```

### Bước 4 — Chạy bộ kiểm thử tự động & Thực nghiệm Benchmark
```powershell
# Chạy toàn bộ 11 bài test (DQ-01..04, REC-01, ETL-01 lũy đẳng và 06 kịch bản Fault Injection FT-01..06)
uv run pytest

# Chạy thực nghiệm Benchmark BM-01 (Scaling 1->3->7 tháng) và BM-02 (Query Latency Raw vs Star vs Mart)
uv run python -m src.benchmark
```

### Bước 5 — Kết nối Power BI Desktop
- Mở **Power BI Desktop** → **Get Data** → **Parquet** (hoặc **Folder** trỏ tới `data/mart_exports/`).
- Nạp các bảng Star Schema (`fact_export_line.parquet`, `dim_date.parquet`, `dim_customer.parquet`, `dim_exporter.parquet`, `dim_market.parquet`, `dim_product.parquet`) và bảng tổng hợp (`mart_market_monthly.parquet`, `mart_customer_summary.parquet`, `vw_case_study_usa_juice.parquet`).
- Thiết lập quan hệ `1 → *` từ 5 bảng `dim_*` tới `fact_export_line` qua các khóa `*_sk` và xây dựng 2 trang báo cáo (Thị trường & Khách hàng + Case Study Hoa Kỳ HS 2009).

## 6. Giới hạn nghiên cứu
- Các kết quả phân tích chỉ phản ánh phạm vi tập dữ liệu hải quan Chương 20 HS giai đoạn `T2–T8/2026` được cung cấp, không mặc định khái quát cho toàn bộ kim ngạch xuất khẩu quốc gia cả năm.
- Không quy đổi ước lượng các đơn vị đóng gói (`hộp/gói/túi/thùng/barrel`) sang khối lượng; chỉ quy đổi các đơn vị khối lượng chắc chắn (`kg`, `tấn`, `lbs`).
- Không suy diễn quan hệ nhân quả từ dữ liệu giao dịch quan sát.
