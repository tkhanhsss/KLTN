# Hướng Dẫn Cài Đặt và Chạy Dự Án Từ Đầu Trên Máy Mới

Tài liệu này hướng dẫn từng bước cách thiết lập môi trường bằng **`uv`** và chạy lại toàn bộ dự án **Customer & Market Data Mart (HS Chương 20, T2–T8/2026)** trên một máy tính mới.

Tùy vào việc máy mới **có** hay **không có** tệp Excel dữ liệu gốc (do chứa thông tin doanh nghiệp thật nên không đẩy lên Git), hãy chọn đúng kịch bản bên dưới:

- **Kịch bản A (Dữ liệu đầy đủ 7 tháng — 101.977 dòng):** Dành cho tác giả hoặc máy có tệp `data_20_X_T2_T8_2026.xlsx`.
- **Kịch bản B (Chạy kiểm chứng tái lập trên máy sạch — không cần tệp Excel gốc):** Dành cho giảng viên, hội đồng hoặc máy mới clone trực tiếp từ Git, sử dụng sẵn tập mẫu ẩn danh 525 dòng tại `data/sample/export_sample_anon.parquet`.

---

## 1. Yêu cầu hệ thống

- **Hệ điều hành:** Windows 10/11 (PowerShell 5.1+) — cũng tương thích macOS và Linux.
- **Công cụ bắt buộc:**
  - `Git` (nếu tải mã nguồn từ kho Git).
  - [`uv`](https://docs.astral.sh/uv/) (trình quản lý Python & gói thư viện; `uv` sẽ **tự động tải Python 3.13** theo tệp `.python-version` nếu máy chưa cài Python).
- **Công cụ tùy chọn:**
  - **Power BI Desktop** (để mở và trực quan hóa các bảng Mart xuất ra tại `data/mart_exports/`).
  - **Microsoft Word** (chỉ cần nếu muốn biên tập trực tiếp tệp báo cáo `docs/report/mau-bao-cao-chuan.docx`).
  - **Microsoft Edge / Chrome** (chỉ cần nếu muốn chạy `scripts/render_drawio.py` xuất lại ảnh sơ đồ từ `.drawio`).

---

## 2. Cài đặt môi trường từ đầu (Dùng chung cho cả 2 kịch bản)

### Bước 1 — Cài đặt `uv`

**Trên Windows (mở PowerShell):**
```powershell
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

**Trên macOS / Linux:**
```bash
curl -LsSf https://astral.sh/uv/install.sh | sh
```

Sau khi cài xong, **đóng cửa sổ terminal hiện tại và mở lại một cửa sổ mới**, rồi kiểm tra:
```powershell
uv --version
```
Nếu thấy in ra phiên bản (ví dụ `uv 0.14.0 ...`) là thành công.

### Bước 2 — Lấy mã nguồn dự án và vào thư mục gốc

```powershell
# Nếu tải từ Git:
git clone <URL_REPO_CUA_BAN> KLTN
cd KLTN

# Nếu copy thư mục dự án qua USB/Drive:
cd <duong_dan_toi_thu_muc>\KLTN
```

### Bước 3 — Đồng bộ môi trường Python và thư viện

Chạy duy nhất một lệnh:
```powershell
uv sync
```

Lệnh `uv sync` sẽ tự động làm toàn bộ các việc sau:
1. Kiểm tra phiên bản Python theo `.python-version` (`3.13`); nếu máy chưa có sẽ tự tải Python `3.13`.
2. Tạo môi trường ảo `.venv/` ngay trong thư mục dự án.
3. Cài đặt đúng chính xác phiên bản thư viện khóa trong `uv.lock` (lõi ETL: `duckdb`, `pandas`, `pyarrow`, `pyyaml`, `openpyxl`; nhóm kiểm thử `dev`: `pytest`; nhóm báo cáo `docs`: `python-docx`, `pillow`).
4. Cài đặt gói dự án `kltn-hs20-datamart` ở chế độ editable để dùng trực tiếp lệnh `uv run kltn-etl ...`.

> **Lưu ý:** Nếu chỉ muốn cài phần lõi ETL mà không cài thư viện kiểm thử/báo cáo, dùng `uv sync --no-default-groups`.

---

## 3. Kịch bản A — Chạy đầy đủ 07 tháng dữ liệu thật (khi có tệp Excel gốc)

### Bước A1 — Đặt tệp dữ liệu nguồn đúng vị trí

Tạo thư mục (nếu chưa có) và sao chép tệp Excel gốc vào đúng đường dẫn cấu hình trong `config/pipeline_config.yaml`:

```text
KLTN/data/raw_source/data_20_X_T2_T8_2026.xlsx
```

*(Tùy chọn bảo mật)* Nếu muốn đặt khóa muối băm (salt) riêng cho quá trình ẩn danh hóa mã số thuế doanh nghiệp xuất khẩu Việt Nam, khai báo biến môi trường trước khi chạy ETL:
```powershell
$env:KLTN_ANON_SALT = "chuoi_bi_mat_cua_ban"
```
Nếu không đặt, hệ thống tự dùng giá trị mặc định trong `config/pipeline_config.yaml` (`kltn_hs20_2026_local_salt`).

### Bước A2 — Tách phân vùng tháng, sinh mẫu ẩn danh và khảo sát dữ liệu nguồn

```powershell
uv run python src/split_monthly.py
```

**Kết quả tạo ra:**
- `data/raw_monthly/export_2026_02.parquet` … `export_2026_08.parquet` (07 tệp Parquet tách theo kỳ tháng).
- `data/raw_monthly/monthly_manifest.json` (tên tệp, số dòng, tổng USD, mã băm SHA-256 từng tháng).
- `data/sample/export_sample_anon.parquet` (525 dòng mẫu đã ẩn danh toàn bộ thông tin doanh nghiệp VN).
- `reports/raw_data_profile.json` và `reports/raw_data_profile.md` (báo cáo khảo sát 12 nhóm khuyết tật dữ liệu nguồn).

### Bước A3 — Chạy Pipeline ETL 1 lệnh (Raw → Staging → Mart + Xuất Power BI & KPI)

```powershell
uv run kltn-etl run-all
```
*(Tương đương `uv run python -m src.cli run-all`.)*

**Kết quả tạo ra:**
- Cơ sở dữ liệu DuckDB hoàn chỉnh tại `warehouse/kltn_export.duckdb` (`101.977` dòng, 07 tháng `2026-02` đến `2026-08`).
- `data/mart_exports/`: **09 tệp Parquet + 03 tệp CSV** cho Power BI Desktop.
- `reports/kpi_summary.json` và `reports/kpi_summary.md`: bảng tổng hợp đối soát 3 tầng, 5 KPI và Case Study Hoa Kỳ HS 2009.

### Bước A4 — Kiểm tra nhật ký hệ thống và kiểm chứng nạp lại lũy đẳng (Idempotency)

```powershell
# Xem bảng manifest 7 tháng và lịch sử các lần chạy pipeline
uv run kltn-etl status

# Chạy nạp lại riêng 1 tháng (ví dụ 2026-05) để kiểm chứng cơ chế Delete–Insert không sinh trùng
uv run kltn-etl run-month --month 2026-05

# Kiểm tra lại status: thấy load_count của 2026-05 tăng lên 2, số dòng & tổng USD không đổi
uv run kltn-etl status
```

### Bước A5 — Chạy toàn bộ bộ kiểm thử tự động & Thực nghiệm Benchmark

```powershell
# Chạy đủ 11 bài kiểm thử (DQ-01..04, đối soát 3 tầng, lũy đẳng, 6 bài Fault Injection FT-01..06)
uv run pytest

# Chạy thực nghiệm Benchmark BM-01 (mở rộng 1->3->7 tháng) và BM-02 (độ trễ Raw vs Star vs Mart)
uv run python -m src.benchmark
```

Kết quả mong đợi:
- `uv run pytest`: **`11 passed`** (`0 failed`, `0 skipped`).
- `uv run python -m src.benchmark`: sinh mới `reports/benchmark_results.json` và `reports/benchmark_results.md`.

### Bước A6 — Kết nối Power BI Desktop

1. Mở **Power BI Desktop** → **Get Data** → **Parquet** (hoặc **Folder** trỏ vào `KLTN\data\mart_exports\`).
2. Nạp 6 bảng Star Schema (`fact_export_line.parquet`, `dim_date.parquet`, `dim_customer.parquet`, `dim_exporter.parquet`, `dim_market.parquet`, `dim_product.parquet`) cùng 3 bảng/view tổng hợp (`mart_market_monthly.parquet`, `mart_customer_summary.parquet`, `vw_case_study_usa_juice.parquet`).
3. Thiết lập quan hệ Star Schema và xây dựng Dashboard tương tác theo hướng dẫn chi tiết tại `docs/contracts/03_powerbi_build_guide.md`.

---

## 4. Kịch bản B — Chạy kiểm chứng tái lập trên máy sạch (KHÔNG cần tệp Excel gốc)

Kịch bản này dành cho giảng viên, hội đồng hoặc bất kỳ ai clone mã nguồn từ Git để kiểm chứng quy trình ETL và bộ test mà không cần dữ liệu thật của doanh nghiệp.

Sau khi hoàn thành **Bước 1–3 ở Mục 2** (`uv sync`), chỉ cần chạy 2 lệnh:

```powershell
# 1. Chạy trọn vẹn ETL 3 tầng (Raw -> Staging -> Mart) trên 525 dòng mẫu đã ẩn danh
uv run kltn-etl run-sample

# 2. Chạy bộ kiểm thử tự động (DQ, đối soát 3 tầng, lũy đẳng, Fault Injection FT-01..06)
uv run pytest
```

**Kết quả mong đợi trên máy sạch:**
- `uv run kltn-etl run-sample`: tạo kho mẫu `warehouse/kltn_sample.duckdb` trong khoảng `1–2 giây`, in ra **7/7 quy tắc `DQ-01..DQ-04` đạt `[PASS]`** với `0` vi phạm.
- `uv run pytest`: **`10 passed, 1 skipped`**.
  - 10 bài test chạy trên tập mẫu ẩn danh và 6 kịch bản tiêm lỗi chủ đích (`FT-01..FT-06`) đều đạt `PASSED`.
  - Bài test thứ 11 (`test_full_warehouse_dq_and_reconciliation`) tự động `SKIPPED` một cách có chủ đích vì máy sạch không chứa kho đầy đủ `warehouse/kltn_export.duckdb`.

---

## 5. Các lệnh phụ trợ (Dành cho tác giả cập nhật sơ đồ & báo cáo Word)

```powershell
# Xuất lại 3 sơ đồ PNG 300 DPI trắng đen từ tệp nguồn docs/figures/source/*.drawio
uv run python scripts/render_drawio.py

# Dựng lại phần nội dung báo cáo Word (giữ nguyên trang bìa & Mục lục)
# LƯU Ý: Phải đóng tệp docs/report/mau-bao-cao-chuan.docx trong Word trước khi chạy
uv run python scripts/build_report.py
```

---

## 6. Xử lý các lỗi thường gặp (Troubleshooting)

| Triệu chứng / Lỗi | Nguyên nhân | Cách khắc phục |
|---|---|---|
| `'uv' is not recognized...` sau khi vừa cài `uv` | Terminal cũ chưa nạp `PATH` mới | Đóng mở lại PowerShell, hoặc chạy tạm `$env:Path = "$env:USERPROFILE\.local\bin;$env:Path"` |
| `FileNotFoundError: ... data_20_X_T2_T8_2026.xlsx` khi chạy `split_monthly.py` | Chưa copy tệp Excel gốc vào `data/raw_source/` | Đặt tệp vào `data/raw_source/data_20_X_T2_T8_2026.xlsx`, hoặc dùng Kịch bản B (`uv run kltn-etl run-sample`) nếu không có tệp gốc |
| `IO Error: Cannot open file "warehouse/kltn_export.duckdb" ... being used by another process` | Tệp DuckDB đang bị khóa bởi phiên kết nối khác (DBeaver, DuckDB CLI, Jupyter) | Đóng công cụ đang mở file `.duckdb` rồi chạy lại lệnh |
| `PermissionError` khi chạy `scripts/build_report.py` | Tệp `docs/report/mau-bao-cao-chuan.docx` đang mở trong Microsoft Word | Lưu & đóng Microsoft Word trước khi chạy lại script |
| PowerShell chặn lệnh cài `uv` vì Execution Policy | Chính sách bảo mật mặc định của Windows | Dùng đúng cờ `-ExecutionPolicy ByPass` như lệnh ở Bước 1 Mục 2 |

---

## 7. Gợi ý kịch bản chạy Demo nhanh (3–5 phút)

Khi trình bày trực tiếp trước giảng viên hướng dẫn hoặc hội đồng, chạy đúng 4 lệnh sau:

```powershell
# 1. Xem trạng thái kho dữ liệu 7 tháng đã nạp và lịch sử chạy
uv run kltn-etl status

# 2. Chạy nạp lại trực tiếp tháng 2026-05 để chứng minh tính lũy đẳng (không nhân đôi dòng/tiền)
uv run kltn-etl run-month --month 2026-05

# 3. Chạy kiểm chứng tái lập trên tập mẫu 525 dòng ẩn danh
uv run kltn-etl run-sample

# 4. Chạy toàn bộ 11 bài test tự động (gồm 6 bài Fault Injection FT-01..06)
uv run pytest
```
