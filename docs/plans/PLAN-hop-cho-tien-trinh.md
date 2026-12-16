# Kế hoạch Thêm Hộp Chờ Tiến Trình (`PLAN-hop-cho-tien-trinh.md`)

> **Trạng thái**: Sẵn sàng triển khai (`/create`)  
> **Phạm vi**: `qlahs_app/ui.py` (`OverdueSummaryDialog`) và `qlahs_app/overdue_aggregator.py` (callback tiến trình tùy chọn)  
> **Nguyên tắc**: Tái sử dụng `LoadingDialog` sẵn có của hệ thống (có thanh chạy động, bộ đếm thời gian `Đang chạy: 00:00`, chặn thao tác nhầm khi đang xử lý) — không tạo UI dư thừa, không ảnh hưởng luồng xử lý khác.

---

## 1. Mục tiêu

Khi người dùng bấm **"🚀 Chạy Tổng Hợp & Đối Chiếu"** hoặc **"⚡ Xuất DATA TỔNG.xlsx + 4 Ảnh Poster"** trong `OverdueSummaryDialog`:
- Hiển thị ngay hộp chờ `LoadingDialog` ở giữa cửa sổ với thanh tiến trình động và đồng hồ đếm giây.
- Cập nhật dòng trạng thái theo từng chặng thực tế để người dùng biết phần mềm đang chạy tới đâu (không bị tưởng là treo):
  - **Khi Tổng hợp & Đối chiếu (`_run_process`)**:
    1. `Đang đọc File Giải trình...`
    2. `Đang quét dữ liệu Vụ án, Tạm giữ, Tạm giam, Nguồn tin...`
    3. `Đang đối chiếu giải trình & tính bảng Pivot...`
  - **Khi Xuất Excel & 4 Poster (`_export_all`)**:
    1. `Đang ghi 8 sheet dữ liệu & dựng PivotTable gốc qua Excel...`
    2. `Đang xuất 4 ảnh PNG Poster...`
- Tự động đóng hộp chờ (`close()`) an toàn trong mọi tình huống (thành công hoặc lỗi) trước khi hiện `messagebox` thông báo kết quả/lỗi.

---

## 2. Thiết kế kỹ thuật

1. **Trong `qlahs_app/ui.py` (`OverdueSummaryDialog`)**:
   - Tạo helper `_close_loading(dlg)` đóng hộp chờ an toàn (`try/except`).
   - Trong `_run_process()`:
     - Khởi tạo `loading = LoadingDialog(self, title="Tổng hợp Danh sách Quá hạn", message="Đang chuẩn bị tổng hợp dữ liệu...")`.
     - Truyền callback cập nhật tiến trình (hoặc gọi `self.after(0, lambda msg=...: loading.update_status(msg))`) qua từng bước trong `worker()`.
     - Đóng `loading` trong `_on_done()` và `_on_error()`.
   - Trong `_export_all()`:
     - Khởi tạo `loading = LoadingDialog(self, title="Xuất DATA TỔNG & Poster", message="Đang xuất file DATA TỔNG.xlsx và dựng PivotTable...")`.
     - Cập nhật trạng thái sang `"Đang xuất 4 ảnh PNG Poster..."` sau khi `export_data_tong_xlsx()` xong và trước khi gọi `export_overdue_posters()`.
     - Đóng `loading` trong `_on_exported()` và `_on_error()`.

2. **Kiểm tra phương thức `LoadingDialog` sẵn có**:
   - Nếu `LoadingDialog` chưa có hoặc tên method cập nhật chữ khác (`set_status` / `update_message`), chuẩn hóa method `update_status(message=None, sub=None)` ngay trên `LoadingDialog` (giữ tương thích ngược 100% với các chỗ đang gọi `LoadingDialog` khác).

---

## 3. Kế hoạch kiểm thử (`/create`)

- Chạy `python -m py_compile qlahs_app/ui.py` đảm bảo không lỗi cú pháp.
- Khởi tạo `QLAHSApp()`, `OverdueSummaryDialog(app)` và `LoadingDialog(app)` trong script kiểm tra Tkinter headless/smoke test để xác nhận mở, cập nhật trạng thái và đóng hộp chờ sạch sẽ không lỗi `TclError`.
- Chạy lại `python -m unittest tests/test_overdue_aggregator.py -v` đảm bảo toàn bộ test vẫn PASS.
