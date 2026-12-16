# Kế hoạch Chuẩn hóa Bước 1 & Bước 2 Real-time + Bảo toàn Cột `NOTE KIỂM TRA` (`PLAN-hsksdt-buoc1-buoc2-realtime.md`)

> [!IMPORTANT]
> **3 Nguyên tắc Bắt buộc đã chốt với người dùng**:
> 1. **Giữ nguyên cột `NOTE KIỂM TRA`**: Không tự động ghi đè chữ `"ĐÃ KIỂM TRA"` vào cột `NOTE KIỂM TRA`; kết quả kiểm tra nằm ở cột **`NOTE LÀM GIÀU DỮ LIỆU`**.
> 2. **`NOTE NGÀY KIỂM TRA` real-time có điều kiện**: Chỉ tự điền ngày thực tế (`dd/mm/yyyy`) khi ô `NOTE NGÀY KIỂM TRA` đang trống; nếu người dùng đã nhập sẵn ngày thì giữ nguyên.
> 3. **Bảo toàn 100% dữ liệu cũ**: Ở Bước 1 và Bước 2, các mã vụ án đã có trong File Tổng Cố định giữ nguyên toàn bộ dữ liệu cũ; Bước 1 chỉ bổ sung các mã mới phát sinh và tự động mở `DANH_SACH_KIEM_TRA.xlsx`.

---

## 1. Thay đổi Kỹ thuật Cụ thể

1. **Trong `qlahs_app/hsksdt/core.py`**:
   - Bỏ dòng ép `raw_note_kt = "ĐÃ KIỂM TRA"` ở Bước 2 (`buoc_2_cap_nhat_va_bao_cao`), **không ghi đè cột `NOTE KIỂM TRA`** vào `df_tong`.
   - Chỉ cập nhật `NOTE LÀM GIÀU DỮ LIỆU`, `NOTE NGÀY KIỂM TRA` (tự điền ngày real-time nếu trống), `GHI CHÚ ĐỂ BÁO TÌNH HÌNH`, `NOTE KIỂM TRA LÀM GIÀU LẦN 2` khi có nội dung mới.
   - Đánh dấu tiêu chí "đã kiểm tra" dựa hoàn toàn vào cột **`NOTE LÀM GIÀU DỮ LIỆU`** (khác rỗng).
   - Ở Bước 1 (`buoc_1_tong_hop_va_loc`), giữ nguyên toàn bộ dữ liệu cũ trong File Tổng cố định, chỉ bổ sung các mã mới phát sinh (`all_new_rows`) và ghi rõ vào Audit Log `BUOC_1`.

2. **Trong `qlahs_app/hsksdt/excel_enhancer.py`**:
   - Trong `update_fixed_master_via_com`: **loại bỏ `"NOTE KIỂM TRA"` khỏi danh sách `check_update_cols`** để cột `NOTE KIỂM TRA` trong File Tổng Cố định được bảo toàn 100% (chỉ cập nhật `NOTE LÀM GIÀU DỮ LIỆU`, `NOTE NGÀY KIỂM TRA`, `GHI CHÚ ĐỂ BÁO TÌNH HÌNH`, `NOTE KIỂM TRA LÀM GIÀU LẦN 2` — và ở Bước 1 chỉ nối thêm dòng mới `appended_count`, không chạm vào dòng cũ).

3. **Kiểm thử & Đóng gói (`tests/test_hsksdt_unified.py`, `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec`)**:
   - Bổ sung test xác nhận cột `NOTE KIỂM TRA` cũ được giữ nguyên 100%, `NOTE NGÀY KIỂM TRA` chỉ tự điền ngày real-time khi ô trống, và Bước 1 chỉ thêm mã mới phát sinh mà không sửa đè dữ liệu cũ.
   - Chạy toàn bộ test suite (`tests/`) và đóng gói lại `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`.
