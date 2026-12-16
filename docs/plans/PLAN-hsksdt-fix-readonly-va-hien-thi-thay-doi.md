# Kế hoạch Xử lý Triệt để Lỗi Read-Only & Hiển thị Rõ Sự Thay đổi trên File Tổng (`PLAN-hsksdt-fix-readonly-va-hien-thi-thay-doi.md`)

> [!IMPORTANT]
> **Nguyên nhân gốc rễ vừa phát hiện**:
> 1. **Bị `Read-Only` khi mở `11082026.xlsx`**: Do `win32com` gặp lỗi hoặc tiến trình `EXCEL.EXE` chạy ngầm chưa nhả khóa file (`gc.collect()` / kiểm tra `wb.ReadOnly` / kiểm tra file đang mở trước khi chạy) nên khi người dùng mở file tổng bị báo `Read-Only` và dữ liệu mới không được lưu xuống.
> 2. **Chưa thấy rõ sự thay đổi cụ thể**: Các dòng mới thêm/cập nhật nằm ở cuối ~6.000 dòng trong `DATA` mà không có đánh dấu màu hay bảng đối soát thay đổi trực tiếp trên App.

---

## 1. Khắc phục Triệt để Lỗi `Read-Only` & Khóa File Ngầm (`excel_enhancer.py`)

1. **Kiểm tra khóa file trước khi mở Excel COM (`_is_file_locked`)**:
   - Thử mở file ở chế độ độc quyền trước khi gọi `DispatchEx("Excel.Application")`. Nếu file `11082026.xlsx` đang được mở ở ngoài, **dừng ngay và báo rõ** để người dùng đóng lại, tuyệt đối không mở ngầm bản `Read-Only`.
2. **Kiểm tra `wb.ReadOnly` & Nhả khóa 100% sau khi Save**:
   - Nếu `wb.ReadOnly == True`, không cho phép xử lý tiếp mà đóng ngay và báo lỗi.
   - Sau `wb.Save()` và `wb.Close(SaveChanges=False)` → `excel.Quit()` → giải phóng tham chiếu COM (`del ws_data, wb, excel` + `gc.collect()`), đảm bảo **không còn tiến trình `EXCEL.EXE` ngầm giữ khóa file** — người dùng bấm **`📂 Mở File Tổng`** là mở được quyền sửa bình thường ngay lập tức.

---

## 2. Hiển thị Rõ Sự Thay đổi Cụ thể (Cả trên App lẫn trong Excel `DATA`)

### A. Trên App (`HsksdtDialog`) — Click vào là thấy ngay thay đổi
- **Sau Bước 1**:
  - Hiện rõ bảng danh sách **các vụ án mới vừa thêm vào sheet `DATA` của File Tổng** (kèm số dòng thực tế trong Excel, ví dụ `Dòng 6015..6180`, `ĐƠN VỊ`, `MÃ VỤ ÁN`, `TÊN VỤ ÁN`, `NGÀY KTVA`) và bảng `DANH_SACH_KIEM_TRA.xlsx`.
  - Bấm **`📂 Mở File Tổng`** là mở thẳng `11082026.xlsx` (không bị Read-Only) để kiểm chứng ngay các dòng mới ở cuối `DATA`.
- **Sau Bước 2**:
  - Hiện rõ bảng **các vụ án vừa được cập nhật `NOTE LÀM GIÀU DỮ LIỆU` + `NOTE NGÀY KIỂM TRA`** (kèm số dòng trong `DATA`, giá trị mới cập nhật, trạng thái Đạt/Lỗi), tự động làm mới `BẢNG THEO DÕI`, `PHÂN TÍCH` và xuất `Poster_Kiem_Tra_Ho_So.png`.

### B. Bên trong chính Sheet `DATA` của File Excel Tổng (`11082026.xlsx`)
- **Ở Bước 1**: Các dòng mới vừa nối vào cuối bảng `Table2` được **tô màu nền xanh dương nhạt (`#E0F2FE`) ở ô `STT` / `MÃ VỤ ÁN`** để khi mở Excel hoặc lọc theo màu là nhận ra ngay những vụ vừa thêm.
- **Ở Bước 2**: Các ô `NOTE LÀM GIÀU DỮ LIỆU` vừa cập nhật được **tô màu trực quan** (xanh lá nhạt `#DCFCE7` cho Đạt/`ĐÃ ĐÍNH KÈM`/`TẠM ỔN`, đỏ nhạt `#FEE2E2` cho vụ có lỗi) và chạy `RefreshAll()` đồng bộ toàn bộ PivotTable.

---

## 3. Lộ trình Thực thi Multi-Agent (Sau khi bạn duyệt "YES")

1. **Agent 1 (`Excel COM & Lock Safety Specialist`)**: Nâng cấp `qlahs_app/hsksdt/excel_enhancer.py` (kiểm tra khóa file trước khi chạy, check `wb.ReadOnly`, giải phóng COM triệt để bằng `gc.collect()`, tô màu đánh dấu dòng mới Bước 1 & ô cập nhật Bước 2, trả về danh sách chi tiết dòng/mã vừa thay đổi).
2. **Agent 2 (`Desktop UI Change-Tracker Specialist`)**: Cập nhật `qlahs_app/hsksdt/core.py` & `qlahs_app/hsksdt/dialog.py` hiển thị rõ danh sách **Thay đổi cụ thể trên File Tổng** (số dòng Excel, `MÃ VỤ ÁN`, trạng thái cập nhật) và đảm bảo cảnh báo rõ nếu file đang mở.
3. **Agent 3 (`Quality Inspector & EXE Builder`)**: Chạy toàn bộ test (`tests/`), đóng gói lại `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe` (khi bạn đã đóng cửa sổ `.exe` cũ), và kiểm tra thực tế trên bản sao `11082026.xlsx` không bị `Read-Only`.
