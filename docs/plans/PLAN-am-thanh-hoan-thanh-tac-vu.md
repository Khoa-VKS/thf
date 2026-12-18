# Kế hoạch: Phát Âm thanh Thông báo Khi Hoàn thành Tác vụ (Chuẩn Phong cách Mở Phần mềm)

## 1. Mục tiêu
Tái sử dụng cơ chế tổng hợp âm thanh WAV cục bộ bằng `winsound` (đang có ở `_play_xp_startup_sound()` trong [ui.py](file:///d:/THF/qlahs_app/ui.py#L93-L142)) để phát **âm thanh thông báo êm tai, trong trẻo** ngay khi phần mềm hoàn thành các bước xử lý quan trọng (tổng hợp, lọc án, đối chiếu, xuất Excel/Poster).

> [!IMPORTANT]
> **Nguyên tắc an toàn**:
> - Chạy hoàn toàn trong `daemon thread` với `try...except`, không bao giờ làm đơ UI hay gây crash nếu máy không có thiết bị âm thanh.
> - Không cần cài thêm thư viện ngoài (chỉ dùng `winsound`, `wave`, `math`, `struct` có sẵn trong Python).
> - Có cơ chế chống chồng âm (debounce / `SND_PURGE`) và cho phép bật/tắt trong cấu hình (`sound_enabled`, mặc định `True`).

---

## 2. Chuỗi phụ thuộc & Kiến trúc Dùng chung
Hiện tại `_play_xp_startup_sound()` nằm trong [ui.py](file:///d:/THF/qlahs_app/ui.py). Nếu để nguyên ở đó, các module khác như [overdue_ui.py](file:///d:/THF/qlahs_app/overdue_ui.py) hay [hsksdt/dialog.py](file:///d:/THF/qlahs_app/hsksdt/dialog.py) gọi vào sẽ dễ gây import vòng (circular import).

**Giải pháp**: Tách thành module tiện ích nhỏ gọn **`qlahs_app/sound_fx.py`**:
- `play_startup_sound()`: Giữ nguyên giai điệu khởi động XP hiện có (ưu tiên `startup.wav` nếu tồn tại).
- `play_completion_sound()`: Phát giai điệu hoàn thành tác vụ (hợp âm tăng tiến trong trẻo kiểu thông báo thành công Windows, hoặc ưu tiên `done.wav` nếu có; cache file `.wav` tạm trong `%TEMP%` một lần duy nhất để phát tức thì các lần sau mà không phải tính lại sóng sin).
- Kiểm tra `CURRENT_CONFIG.get("sound_enabled", True)` (và bỏ qua nếu biến môi trường `QLAHS_SILENT=1` được bật khi chạy test tự động).

---

## 3. Kế hoạch Triển khai theo Từng Giai đoạn

### Giai đoạn 1: Tạo module âm thanh dùng chung (`qlahs_app/sound_fx.py`)
- Trích xuất `_play_xp_startup_sound()` từ [ui.py](file:///d:/THF/qlahs_app/ui.py) sang `qlahs_app/sound_fx.py` (giữ alias `_play_xp_startup_sound` trong `ui.py` để tương thích ngược).
- Bổ sung `play_completion_sound()` với cơ chế cache file WAV tại `%TEMP%\qlahs_done.wav` và debounce (tránh phát 2 lần liên tiếp trong vòng 0.5 giây).
- Thêm tùy chọn checkbox `"🔊 Phát âm thanh thông báo khi hoàn thành"` trong `SettingsDialog` (mặc định bật).

### Giai đoạn 2: Gắn điểm phát âm thanh vào Luồng A (`ui.py`)
- Sau khi **Nạp / Hợp nhất dữ liệu** xong (trước khi hiện hộp thoại kết quả).
- Sau khi **Xuất Excel & Chart**, **Xuất Theo Yêu Cầu**, hoặc **Xuất nhanh Ảnh PNG** xong.
- Sau khi **Phân tích Biến động 2 Kỳ (Diff)** hoặc **Bù đắp Đơn vị** hoàn tất.

### Giai đoạn 3: Gắn điểm phát âm thanh vào Luồng B (`overdue_ui.py` & `hsksdt/dialog.py`)
- **Tổng Hợp Quá Hạn** ([overdue_ui.py](file:///d:/THF/qlahs_app/overdue_ui.py)):
  - Khi `_on_done(...)` hoàn tất chạy tổng hợp & đối chiếu.
  - Khi `_on_exported(...)` xuất xong `DATA TỔNG.xlsx` + 4 Poster.
  - Khi `_on_unit_exported(...)` xuất xong dữ liệu riêng đơn vị.
- **Hồ Sơ KS Điện Tử** ([hsksdt/dialog.py](file:///d:/THF/qlahs_app/hsksdt/dialog.py)):
  - Khi hoàn thành **Bước 1** (Tổng hợp & Lọc án kiểm tra).
  - Khi hoàn thành **Bước 2** (Cập nhật file tổng / Xuất báo cáo & Poster).

---

## 4. Kế hoạch Kiểm tra & Xác minh
- **Tự động**:
  - Viết test kiểm tra `play_startup_sound()` và `play_completion_sound()` tạo file WAV hợp lệ, không raise exception khi mock `winsound` hoặc khi tắt âm (`QLAHS_SILENT=1`).
  - Chạy lại toàn bộ các bộ test (`test_overdue_aggregator.py`, `test_hsksdt_unified.py`, `test_qlahs_suite.py`) để đảm bảo không ảnh hưởng luồng xử lý.
- **Thủ công**:
  - Mở phần mềm từ [1_Chay_Phan_Mem_Python.bat](file:///d:/THF/1_Chay_Phan_Mem_Python.bat), chạy thử 1 tác vụ ở Luồng A (nạp/xuất), 1 tác vụ ở Tổng hợp quá hạn, và 1 tác vụ ở HSKSĐT để nghe trực tiếp âm thanh hoàn thành trước khi hiện hộp thoại `"Hoàn tất"`.
