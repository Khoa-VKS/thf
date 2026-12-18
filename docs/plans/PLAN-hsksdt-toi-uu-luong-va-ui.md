# Kế hoạch Sửa đổi: Tối ưu Luồng Cập nhật File Tổng Cố định (Bước 1 & Bước 2) và Tinh gọn Giao diện Nhật ký HSKSĐT

> **Trạng thái**: Chờ duyệt (`/plan`)
> **Phạm vi**: `qlahs_app/hsksdt/core.py`, `qlahs_app/hsksdt/excel_enhancer.py`, `qlahs_app/hsksdt/dialog.py`, `tests/test_hsksdt_unified.py`

---

## 1. Mục tiêu rõ ràng

1. **Bước 1 trơn tru tuyệt đối**:
   - Đọc File Tổng cố định (ví dụ `HSKSDT.xlsx` / `11082026.xlsx`) qua bản sao tạm để **không bao giờ tự giữ khóa file**.
   - Tìm ra các Mã vụ án (MVA) mới & cập nhật thông tin từ các file đơn vị -> **tự động ghi nối vào File Tổng cố định** (kể cả khi người dùng đang mở File Tổng trong cửa sổ Excel).
   - Xuất `DANH_SACH_KIEM_TRA.xlsx` (tự tạo `output_dir` nếu chưa tồn tại) và hiển thị lên màn hình người dùng.
2. **Bước 2 trơn tru tuyệt đối**:
   - Sau khi người dùng nhập kết quả trên `DANH_SACH_KIEM_TRA.xlsx`, lưu và chạy Bước 2 -> **so sánh & cập nhật một lần nữa vào File Tổng cố định** đúng các trường kiểm tra (bảo toàn `NOTE KIỂM TRA`, điền `NOTE NGÀY KIỂM TRA` khi trống), làm mới `BẢNG THEO DÕI` / `PHÂN TÍCH` và xuất Poster PNG.
3. **Tinh gọn Giao diện Audit Log (`HsksdtDialog`)**:
   - **Xóa bỏ Tab 4 `📝 Nhật ký & Audit Đối soát` (`self.tab_log` / `self.tree_audit`)** — bảng thống kê trùng lặp không cần thiết.
   - Chỉ giữ lại **ô nhật ký văn bản (`log_text`)** hiển thị trực tiếp tiến trình từng bước (hình 1), vẫn giữ ghi file log JSONL ngầm theo tháng để tra cứu khi cần.

---

## 2. Rủi ro & Lưu ý Quan trọng

> [!IMPORTANT]
> **Xử lý khi File Tổng cố định đang mở trong Excel**:
> Trên Windows, nếu người dùng đang mở `HSKSDT.xlsx` trên màn hình Excel, việc gọi `win32.DispatchEx("Excel.Application")` sẽ tạo một tiến trình Excel ngầm thứ 2 và bị chặn `PermissionError` hoặc mở ở chế độ `Read-Only`. Giải pháp sẽ ưu tiên tìm Workbook đang mở qua `GetActiveObject("Excel.Application")` để ghi trực tiếp và lưu (`wb.Save()`), chỉ fallback sang `DispatchEx` khi file chưa mở.

> [!WARNING]
> **Tránh mất dữ liệu khi đang mở Read-Only hoặc bị khóa cứng**:
> Nếu Workbook đang mở ở chế độ `Read-Only` hoặc bị tiến trình lạ khóa cứng (như Windows Preview Pane), tuyệt đối không ghi ép làm hỏng file. Hệ thống phải tự tạo backup và đẩy gói thay đổi vào hàng chờ `Pending Sync` để người dùng bấm 1 nút đồng bộ lại mà **không phải chạy lại Bước 1 từ đầu**.

---

## 3. Chuỗi Phụ thuộc

1. **Phase 1 (`core.py` + `excel_enhancer.py`)** là nền tảng dữ liệu & COM: sửa cách đọc bản sao tạm, bổ sung `os.makedirs(output_dir, exist_ok=True)`, nâng cấp `update_fixed_master_via_com` hỗ trợ `GetActiveObject` + `Pending Sync`.
2. **Phase 2 (`dialog.py`)** phụ thuộc Phase 1: bỏ Tab 4 `tree_audit`, giữ ô nhật ký `log_text`, và bổ sung nút đẩy hàng chờ `Pending Sync` (chỉ hiện khi có gói chờ).
3. **Phase 3 (`tests/test_hsksdt_unified.py`)** phụ thuộc Phase 1 & 2: cập nhật và bổ sung unit test kiểm chứng toàn bộ luồng mới.

---

## 4. Phân rã Từng Giai đoạn (Phase-by-Phase)

### Phase 1: Zero-Lock Read & Smart COM Sync (`core.py`, `excel_enhancer.py`)
- **Task 1.1 — Zero-Lock Read (`qlahs_app/hsksdt/core.py`)**:
  - Trong `load_existing_master_df(file_path)`: copy `file_path` sang file tạm trong `tempfile` trước khi mở bằng `openpyxl` / `pandas`, xóa file tạm trong khối `finally`. Đảm bảo quá trình rà soát đối chiếu MVA không bao giờ khóa `HSKSDT.xlsx` gốc.
  - Trong `buoc_1_tong_hop_va_loc` & `buoc_2_cap_nhat_va_bao_cao`: gọi `os.makedirs(output_dir, exist_ok=True)` ngay khi xác định `output_dir`.
- **Task 1.2 — Smart COM Sync (`qlahs_app/hsksdt/excel_enhancer.py`)**:
  - Bổ sung helper `_find_open_workbook(abs_path)` dùng `win32com.client.GetActiveObject("Excel.Application")` để kiểm tra xem `HSKSDT.xlsx` có đang mở trong cửa sổ Excel hiện hành không.
  - Nếu **đang mở và không Read-Only**: cập nhật trực tiếp sheet `DATA` (nối MVA mới ở Bước 1 / cập nhật trường kiểm tra ở Bước 2), gọi `wb.RefreshAll()`, `excel.CalculateFull()`, `wb.Save()`, và **không** gọi `wb.Close()` hay `excel.Quit()` để người dùng tiếp tục xem ngay trên màn hình.
  - Nếu **chưa mở**: giữ nguyên luồng `DispatchEx` chạy ngầm, `Save()`, `Close()`, `Quit()`, `gc.collect()`.
- **Task 1.3 — Hàng chờ Pending Sync (`qlahs_app/hsksdt/core.py`)**:
  - Khi `update_fixed_master_via_com` vẫn không ghi được (ví dụ file đang mở Read-Only), tự động lưu thay đổi chờ xử lý ra `logs/pending_sync_hsksdt.json` và trả cờ `pending_sync_saved: True`.
  - Bổ sung hàm `flush_pending_sync(fixed_master_path)` để đẩy phần chờ vào File Tổng ngay khi file rảnh.

### Phase 2: Tinh gọn Giao diện Nhật ký (`qlahs_app/hsksdt/dialog.py`)
- **Task 2.1 — Xóa bỏ Tab 4 `📝 Nhật ký & Audit Đối soát`**:
  - Gỡ bỏ `self.tab_log`, `self.nb_results.add(self.tab_log, ...)`, `self.tree_audit` và hàm `_refresh_audit_tree()` trong `qlahs_app/hsksdt/dialog.py` (khu vực dòng 506–615).
  - Giữ lại **ô nhật ký văn bản (`log_text`)** làm nơi hiển thị duy nhất các thông báo Bước 1, Bước 2, danh sách MVA mới, cảnh báo và trạng thái đồng bộ File Tổng.
  - Vẫn giữ gọi `log_audit_event(...)` ghi file `.log` ngầm theo tháng ở `core.py` (không làm mất lịch sử hệ thống).
- **Task 2.2 — Nút Đồng bộ Hàng chờ (khi có `pending_sync`)**:
  - Nếu Bước 1 hoặc Bước 2 phát sinh `pending_sync_saved`, hiển thị nút `🔄 Đẩy thay đổi chờ vào File Tổng` trên thanh công cụ để đồng bộ 1 chạm mà không cần chạy lại Bước 1.

### Phase 3: Kiểm thử & Xác minh (`tests/test_hsksdt_unified.py`)
- **Task 3.1 — Kiểm thử tự động (Automated)**:
  - Bổ sung test cho `load_existing_master_df` (đọc an toàn qua bản sao tạm), `os.makedirs(output_dir)` khi thư mục đích chưa tồn tại, cơ chế `pending_sync` + `flush_pending_sync`, và mock `GetActiveObject` khi Excel đang mở.
  - Chạy `python -m unittest discover -s tests -v`.
- **Task 3.2 — Kiểm thử thực tế (Manual)**:
  - Chạy [1_Chay_Phan_Mem_Python.bat](file:///d:/THF/1_Chay_Phan_Mem_Python.bat) -> mở `📁 8. Hồ sơ KS Điện tử`:
    1. Kiểm tra `HSKSDT.xlsx` được ghi nhớ mặc định; mở `HSKSDT.xlsx` trong Excel.
    2. Chạy Bước 1 với `Z:\Siêu máy tính CNTT\Data_QH\DATA 14122026 8H45\DATA VA` -> xác nhận MVA mới tự động cập nhật vào `HSKSDT.xlsx` và xuất `DANH_SACH_KIEM_TRA.xlsx`.
    3. Sửa/lưu `DANH_SACH_KIEM_TRA.xlsx` -> chạy Bước 2 -> xác nhận cập nhật lại đúng các trường vào `HSKSDT.xlsx` và làm mới Pivot/Poster.
    4. Xác nhận Notebook chỉ còn 3 tab (không còn Tab 4 `tree_audit`), ô nhật ký `log_text` hiển thị đầy đủ rõ ràng.
  - Đóng gói lại bằng [2_Dong_Goi_Thanh_File_EXE.bat](file:///d:/THF/2_Dong_Goi_Thanh_File_EXE.bat).
