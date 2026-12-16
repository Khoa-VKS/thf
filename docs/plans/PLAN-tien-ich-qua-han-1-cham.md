# Kế hoạch Nâng cấp 3 Tiện ích Nhanh cho Tổng hợp Quá hạn (`PLAN-tien-ich-qua-han-1-cham.md`)

> **Trạng thái**: Sẵn sàng triển khai (`/create`)  
> **Phạm vi**: `qlahs_app/config.py` và `qlahs_app/ui.py` (`OverdueSummaryDialog`)  
> **Nguyên tắc**: Tận dụng sẵn `load_app_config()` / `save_app_config()` trong `config.py`, giữ nguyên sự ổn định của luồng đối chiếu & xuất file hiện có.

---

## 1. Mục tiêu 3 tiện ích mới

1. **Ghi nhớ đường dẫn & tùy chọn gần nhất**
   - Lưu vào file cấu hình của phần mềm (`save_app_config`) các trường:
     - `overdue_last_source`: Thư mục hoặc file `.zip` nguồn dữ liệu quá hạn gần nhất.
     - `overdue_last_explain`: Đường dẫn File Giải trình (`.xlsx`) gần nhất.
     - `overdue_last_out_dir`: Thư mục lưu kết quả `DATA TỔNG.xlsx` + 4 Poster gần nhất.
     - `overdue_last_min_days`: Số ngày lọc Nguồn tin quá hạn (mặc định `15`).
     - `overdue_last_template`: Mẫu Poster đã chọn gần nhất.
   - Khi mở `OverdueSummaryDialog`, tự động điền lại các đường dẫn/tùy chọn trên nếu file/thư mục vẫn còn tồn tại trên máy.

2. **Nút "📂 Mở thư mục kết quả"**
   - Đặt ngay cạnh các nút thao tác trong `OverdueSummaryDialog` (mặc định `DISABLED`, tự động bật `NORMAL` ngay khi xuất xong `DATA TỔNG.xlsx` hoặc nếu đã có `overdue_last_out_dir` hợp lệ).
   - Khi bấm: mở thẳng thư mục chứa `DATA TỔNG.xlsx` và 4 ảnh PNG Poster bằng Windows Explorer (`os.startfile(out_dir)`), không phải tự tìm lại.

3. **Nút "⚡ 1 Chạm: Chạy & Xuất Luôn"**
   - Cho phép chạy gộp cả 2 bước chỉ bằng 1 lần bấm:
     1. Nếu chưa chọn thư mục lưu (hoặc muốn đổi), hỏi chọn thư mục lưu 1 lần (nếu đã có `overdue_last_out_dir` hợp lệ thì có thể dùng luôn hoặc xác nhận nhanh).
     2. Tự động chạy tuần tự trong 1 luồng nền kèm `LoadingDialog`:
        - Nạp File Giải trình → Quét dữ liệu → Đối chiếu & tính Pivot → Ghi `DATA_TONG_*.xlsx` (Native Pivot) → Kết xuất 4 ảnh PNG Poster.
     3. Cập nhật nhật ký kết quả đầy đủ, bật nút **Mở thư mục kết quả** và hỏi/thông báo hoàn tất.

---

## 2. Thiết kế kỹ thuật

1. **`qlahs_app/config.py`**:
   - Bổ sung 5 khóa mặc định vào `DEFAULT_APP_CONFIG`: `overdue_last_source`, `overdue_last_explain`, `overdue_last_out_dir`, `overdue_last_min_days`, `overdue_last_template`.
2. **`qlahs_app/ui.py` (`OverdueSummaryDialog`)**:
   - Trong `__init__`: nạp `load_app_config()`, tự điền `source_var`, `explain_var`, `out_dir_var`, `min_days_var`, `tpl_var` (chỉ điền đường dẫn nếu `os.path.exists(...)`).
   - Thêm dòng chọn **Thư mục lưu kết quả** (tùy chọn hiển thị sẵn thư mục đã nhớ) + nút **📂 Mở thư mục kết quả** (`_open_out_dir()`).
   - Thêm nút **⚡ 1 Chạm: Chạy & Xuất Luôn** (`_run_and_export_one_click()`), tái sử dụng `LoadingDialog` cập nhật 5 chặng liên tiếp (1/5 → 5/5) và lưu lại cấu hình bằng `save_app_config()`.

---

## 3. Kế hoạch kiểm thử (`/create`)

- Chạy `python -m py_compile qlahs_app/config.py qlahs_app/ui.py` đảm bảo không lỗi cú pháp.
- Smoke test Tkinter: khởi tạo `OverdueSummaryDialog`, kiểm tra tự nạp config, kiểm tra `_save_overdue_prefs()`, `_open_out_dir()` (không mở thật khi test, kiểm tra guard) và trạng thái nút.
- Chạy `python -m unittest tests/test_overdue_aggregator.py -v` đảm bảo toàn bộ test vẫn PASS.
