# Tầng Trực Quan Hóa — Power BI Desktop (`bi/`)

Thư mục này lưu trữ tệp báo cáo Power BI Desktop (`.pbix`) và ảnh chụp giao diện Dashboard phục vụ **Chương 3 (Mục 3.3)**.

## Tệp dự kiến bàn giao
- `kltn_export_dashboard.pbix` — Báo cáo Power BI gồm 02 trang tương tác:
  1. **Trang 1:** Tổng quan Thị trường, Xu hướng (Reported vs. Clean) & Chỉ số tập trung HHI.
  2. **Trang 2:** Phân tích Sản phẩm HS20, Khách hàng B2B & Case Study Hoa Kỳ – Nước ép trái cây (HS 2009).
- `screenshots/` — Ảnh chụp màn hình Model View (Star Schema) và 02 trang Dashboard để chèn vào Chương 3.

## Nguồn dữ liệu đầu vào
- Kết nối trực tiếp tới 09 tệp Parquet đã xuất sẵn tại `../data/mart_exports/` (sinh tự động bởi lệnh `uv run kltn-etl run-all`).
- Xem hướng dẫn chi tiết từng bước cài đặt Power BI, tạo quan hệ Star Schema và viết công thức DAX tại [03_powerbi_build_guide.md](../docs/contracts/03_powerbi_build_guide.md).
