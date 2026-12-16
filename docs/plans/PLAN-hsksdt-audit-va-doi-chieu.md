# Kế hoạch Bổ sung Đối soát Chi tiết & Audit Log Từng Bước cho HSKSĐT (`PLAN-hsksdt-audit-va-doi-chieu.md`)

> [!IMPORTANT]
> **Mục tiêu**: Giữ nguyên luồng nghiệp vụ HSKSĐT chuẩn hiện tại, bổ sung cơ chế **so sánh đối chiếu minh bạch (khớp cập nhật vs mã mới bổ sung)** và **Audit Log chi tiết từng bước** (lưu file lâu dài + hiển thị trực tiếp trên app) để người dùng dễ dàng đối soát kiểm tra ở mọi thời điểm.

---

## 1. Luồng 4 Bước Chuẩn & Audit Log Từng Bước

### Thứ tự 1 — Sau Bước 1 (Tổng hợp, Bổ sung Tổng Cố định & Tự mở DS Kiểm tra)
1. Quét 22–23 file đơn vị → chuẩn hóa & đối chiếu với **File Tổng Cố định**.
2. Tự động **Backup** File Tổng Cố định → bổ sung các vụ mới phát sinh vào `DATA` (Excel Table) → `RefreshAll()`.
3. Xuất `DANH_SACH_KIEM_TRA.xlsx`, **tự động hiển thị ngay trên Tab 1 (`📋 DS Cần Kiểm Tra`)** và **tự động mở file `DANH_SACH_KIEM_TRA.xlsx`** bằng Excel để cán bộ kiểm tra thực tế ngay.
4. **Ghi Audit Log Bước 1**: Thời gian, danh sách file đơn vị đã đọc, tổng số vụ đầu vào, số vụ đã có trong Tổng, số vụ mới bổ sung, số vụ lọc cần kiểm tra (`>= N ngày`), đường dẫn file Backup, đường dẫn `DANH_SACH_KIEM_TRA.xlsx`.

### Thứ tự 2 — Bước 2 (So sánh Đối chiếu & Cập nhật vào Danh sách Tổng Cố định)
1. Nạp file `DANH_SACH_KIEM_TRA.xlsx` đã điền kết quả kiểm tra.
2. Hệ thống **tự động so sánh đối chiếu** theo khóa ghép `ĐƠN VỊ + MÃ VỤ ÁN` với **Danh sách Tổng Cố định**:
   - **Mã đã có**: Cập nhật kết quả kiểm tra mới (`NOTE LÀM GIÀU DỮ LIỆU`, `NOTE NGÀY KIỂM TRA`, `NOTE KIỂM TRA`, `GHI CHÚ ĐỂ BÁO TÌNH HÌNH`, `NOTE KIỂM TRA LÀM GIÀU LẦN 2`), **bảo toàn 100% các cột ghi chú tay cũ**.
   - **Mã mới chưa có trong File Tổng**: Tự động **bổ sung dòng mới** vào cuối bảng `DATA` của File Tổng Cố định, tự động mở rộng Excel Table (`tbl.Resize`) và điền công thức `NGÀY HIỆN TẠI SO VỚI NGÀY KTVA`.
   - **Mã loại trừ (`ĐÃ ĐĂNG KÝ XÓA` / `KHÔNG TÍNH`)**: Đánh dấu và loại trừ khỏi thống kê lỗi.
3. Chạy `RefreshAll()` + `CalculateFull()` để cập nhật toàn bộ `BẢNG THEO DÕI`, `PV LẤY TT PT`, `PHÂN TÍCH`.
4. **Ghi Audit Log Bước 2**: Thời gian, file kiểm tra đầu vào, số dòng đã kiểm tra, **số mã khớp & cập nhật**, **số mã mới chưa có được bổ sung**, số vụ loại trừ (`ĐÃ ĐĂNG KÝ XÓA`), đường dẫn file Backup, kết quả `RefreshAll()`.

### Thứ tự 3 — Tự động Cập nhật Poster PNG theo Kết quả Bước 2
1. Lấy dữ liệu các vụ mắc lỗi của đợt `NOTE NGÀY KIỂM TRA` mới nhất (từ kết quả Bước 2 / `BẢNG THEO DÕI`).
2. Render **`Poster_Kiem_Tra_Ho_So.png`** (dùng `qlahs_app/poster_template.html`, 8 mẫu), hiển thị trực tiếp lên **Tab 3 (`🖼️ Xem trước Poster PNG`)** + tự động mở ảnh Poster nếu bật tùy chọn tự mở.
3. **Ghi Audit Log Poster**: Thời gian, mẫu Poster đã chọn (1–8), ngày lọc, số đơn vị có lỗi, tổng số vụ lỗi lên Poster, đường dẫn ảnh PNG.

### Thứ tự 4 — Hệ thống Audit Log Tập trung (`audit_logger.py` + Tab Đối soát)
- **Lưu file bền vững cạnh `.exe`**: `logs/hsksdt_audit_YYYYMM.log` (định dạng JSONL hoặc text có cấu trúc rõ ràng từng phiên chạy) để tra cứu lại bất cứ lúc nào.
- **Hiển thị trực tiếp trên Tab 4 (`📝 Nhật ký & Audit Đối soát`)**:
  - Bảng đối soát tóm tắt các phiên chạy gần nhất (`Thời gian | Bước | Nguồn | Cập nhật | Thêm mới | Lỗi | Backup | Trạng thái`) + chi tiết log từng bước.
  - Nút **`📂 Mở File Audit Log`** để mở trực tiếp file log đối soát.

---

## 2. Lộ trình Thực thi Multi-Agent (Sau khi bạn duyệt "YES")

1. **Agent 1 (`Audit Logger & Reconciliation Backend`)**:
   - Tạo `qlahs_app/hsksdt/audit_logger.py` (ghi & đọc `logs/hsksdt_audit_YYYYMM.log` cạnh `.exe`/project root).
   - Nâng cấp `buoc_1_tong_hop_va_loc` và `buoc_2_cap_nhat_va_bao_cao` trong `qlahs_app/hsksdt/core.py` trả về đầy đủ số liệu đối soát (`matched_updated`, `new_appended_to_master`, `excluded_count`, `backup_path`, `audit_entry`) và tự động ghi Audit Log cho từng bước.
2. **Agent 2 (`Desktop UI Audit Specialist`)**:
   - Cập nhật `qlahs_app/hsksdt/dialog.py`: hiển thị bảng **Đối soát & Audit Log** trên Tab 4 (`Treeview` lịch sử các bước + chi tiết đối soát + nút **`📂 Mở File Audit Log`**), đảm bảo Bước 1 luôn tự hiển thị Tab 1 & tự mở `DANH_SACH_KIEM_TRA.xlsx`, Bước 2 tự đối chiếu bổ sung mã mới & tự cập nhật Poster PNG.
3. **Agent 3 (`Quality Inspector & EXE Builder`)**:
   - Bổ sung unit test cho `audit_logger.py` và kiểm chứng trường hợp Bước 2 **gặp mã mới chưa có trong File Tổng → tự bổ sung + ghi Audit Log** trong `tests/test_hsksdt_unified.py`.
   - Chạy toàn bộ test suite (`tests/`), đóng gói lại `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`, và cập nhật `walkthrough.md`.
