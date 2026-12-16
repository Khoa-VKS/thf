# Kế hoạch Nâng cấp Giao diện & Trải nghiệm UI HSKSĐT (`PLAN-ui-hsksdt-chuan-ux.md`)

> [!IMPORTANT]
> **Vấn đề hiện tại**: Luồng nghiệp vụ backend (`core.py`, `excel_enhancer.py`, `poster_generator.py`) đã chạy đúng, nhưng giao diện `HsksdtDialog` hiện tại chỉ hiển thị **dòng chữ log** — sau khi đưa dữ liệu vào không nhảy số/bảng kết quả trực tiếp, và người dùng phải tự mở thư mục mới thấy file/ảnh.

---

## 1. Mục tiêu Nâng cấp UI/UX cho `HsksdtDialog`

1. **Đưa dữ liệu vào là nhảy kết quả xem trước ngay (Auto-Preview)**:
   - Ngay khi chọn **File Tổng cố định** hoặc chọn **File `DANH_SACH_KIEM_TRA.xlsx`** ở Bước 2: tự động đọc nhanh (trên luồng nền) để **nhảy ngay 4 thẻ KPI** (`Tổng hồ sơ / Đã KT`, `Đạt`, `Lỗi`, `Tỷ lệ lỗi`) và **nạp sẵn bảng `BẢNG THEO DÕI` & `PHÂN TÍCH`**, không cần đợi bấm chạy mới thấy số.
   - Ở Bước 1: ngay khi chọn thư mục/file đơn vị, hiển thị ngay **số file & số dòng đọc được**; chạy xong Bước 1 tự động hiển thị danh sách vụ cần kiểm tra ngay trên bảng `Treeview` trong app.

2. **Chạy xong tự động nhảy ra Kết quả trực quan (Không cần mò vào thư mục)**:
   - Tổ chức phần hiển thị kết quả của `HsksdtDialog` thành **3 Tab `ttk.Notebook` rõ ràng**:
     - **Tab 1 — `📋 Danh sách Cần Kiểm tra` (Bước 1)**: Hiện trực tiếp các vụ `>= N ngày` vừa lọc được (`STT`, `ĐƠN VỊ`, `MÃ VỤ ÁN`, `TÊN VỤ ÁN`, `SỐ NGÀY KTVA`).
     - **Tab 2 — `📊 Bảng Theo Dõi & Phân Tích` (Bước 2)**: Hiện 2 bảng `ttk.Treeview` thật:
       - `BẢNG THEO DÕI` (đợt kiểm tra mới nhất — lọc các vụ đang mắc lỗi).
       - `PHÂN TÍCH` (đủ 22 đơn vị cố định `PHÒNG 1..3`, `KHU VỰC 1..19` + 3 tỷ lệ).
     - **Tab 3 — `🖼️ Xem trước Poster PNG`**: Hiện trực tiếp ảnh Poster PNG (`ImageTk.PhotoImage`) ngay trong app + cho phép đổi nhanh **Mẫu Poster (1–8)** và bấm **"Cập nhật lại Poster"** ngay tại chỗ.
   - **Tự động chuyển Tab & Tự mở kết quả**:
     - Chạy xong Bước 1 → tự nhảy sang **Tab 1** + mở ngay `DANH_SACH_KIEM_TRA.xlsx` (nếu bật checkbox *"Tự động mở file/ảnh sau khi chạy"*, mặc định **BẬT**).
     - Chạy xong Bước 2 → tự nhảy sang **Tab 2 / Tab 3 (Poster)** + tùy chọn tự mở ảnh Poster / thư mục kết quả.

---

## 2. Lộ trình Thực thi Multi-Agent (Sau khi bạn duyệt "YES")

1. **Agent 1 (`Backend Preview Helper`)**: Bổ sung hàm đọc nhanh `preview_hsksdt_file(file_path)` trong `qlahs_app/hsksdt/core.py` (trả về KPI, `bang_theo_doi_rows`, `phan_tich_rows` chỉ trong < 1 giây, không ghi file) và hàm `buoc_1` trả kèm `preview_kt_rows` (top 200 dòng cần kiểm tra).
2. **Agent 2 (`Desktop UI Specialist`)**: Nâng cấp `qlahs_app/hsksdt/dialog.py` với `ttk.Notebook` 3 Tab (`Danh sách KT`, `Bảng Theo Dõi & Phân Tích`, `Xem trước Poster PNG`), Auto-Preview khi chọn file, auto-switch Tab sau khi chạy, và checkbox *"Tự động mở kết quả sau khi chạy"*.
3. **Agent 3 (`Quality Inspector & EXE Builder`)**: Chạy lại toàn bộ test (`tests/test_hsksdt_unified.py`, `tests/test_overdue_aggregator.py`, `tests/test_qlahs_suite.py`), đóng gói lại `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`, và cập nhật `walkthrough.md`.
