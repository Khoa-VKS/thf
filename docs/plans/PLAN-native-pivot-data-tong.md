# Kế hoạch Hoàn thiện Native PivotTable & Dữ liệu DATA TỔNG (`PLAN-native-pivot-data-tong.md`)

> **Trạng thái**: Sẵn sàng triển khai (`/create`)  
> **Phạm vi**: `qlahs_app/overdue_aggregator.py` và `tests/test_overdue_aggregator.py`  
> **Nguyên tắc**: Giữ nguyên Native Excel PivotTable (`win32com.client`) + bảng PivotTable Fields đầy đủ, không sửa luồng xử lý của các danh sách khác.

---

## 1. Mục tiêu 3 điểm tinh chỉnh từ file mẫu của người dùng

1. **Sắp xếp `ĐƠN VỊ` giảm dần theo số `QUÁ HẠN` (không xếp Z→A, không xếp theo `Grand Total`)**
   - Hiện tại `AutoSort(2, ...)` của Excel COM chỉ sắp xếp theo `Grand Total` (gộp cả `ĐÃ GIẢI TRÌNH` + `QUÁ HẠN`), khiến đơn vị có nhiều `ĐÃ GIẢI TRÌNH` nhưng ít/không có `QUÁ HẠN` (như `PHÒNG 3`: 8 `ĐÃ GIẢI TRÌNH`, 0 `QUÁ HẠN`) bị đẩy lên cao hơn đơn vị có nhiều `QUÁ HẠN`.
   - **Giải pháp**: Dùng đúng thứ tự đơn vị đã được tính trong `compute_pivot_summary()` (sắp xếp giảm dần theo `QUÁ HẠN`, rồi mới tới `Grand Total` và tên đơn vị), chuyển sang chế độ sắp xếp thủ công (`AutoSort` tắt / `xlManual = -4135`) rồi gán `PivotItems(unit).Position = idx + 1` trong `_upgrade_all_data_tong_pivots_via_com()`.
   - Với `PV VỤ ÁN` (lấy từ `DATA_TONG_14122026_16h45.xlsx` làm chuẩn): `PHÒNG 2` (34) → `KHU VỰC 1` (15) → `KHU VỰC 17` (15) → `KHU VỰC 8` (14) → `KHU VỰC 7` (13) → `PHÒNG 7` (9) → `PHÒNG 1` (8) → `KHU VỰC 16` (8)... và `PHÒNG 3` (0 quá hạn) xuống cuối.

2. **`PV TẠM GIAM` tự động ẩn giai đoạn `Sơ thẩm` trên Pivot**
   - Giữ nguyên toàn bộ 1.445 dòng trong sheet `DATA TẠM GIAM` (không xóa dữ liệu gốc).
   - Riêng trên `PV TẠM GIAM`, trong `PivotFields("Giai đoạn")`, ẩn mục `"Sơ thẩm"` (`PivotItems("Sơ thẩm").Visible = False`), chỉ hiển thị `Điều tra`, `Phúc thẩm`, `Truy tố` (khớp với tổng 422 trong file bạn đã thao tác tay).
   - Tính toán `QUÁ HẠN` để xếp thứ tự đơn vị trên `PV TẠM GIAM` cũng chỉ tính theo các giai đoạn đang hiển thị (`Điều tra`, `Phúc thẩm`, `Truy tố`), đảm bảo thứ tự `ĐƠN VỊ` trên `PV TẠM GIAM` khớp tuyệt đối với bảng Pivot hiển thị.

3. **Sửa lỗi hiển thị ngày `NGÀY CẬP NHẬT` bị cắt thành 4 chữ số (`4632`, `4630`, `4628`)**
   - Nguyên nhân: Trong `_normalize_date_text()` (`qlahs_app/overdue_aggregator.py`), regex sửa lỗi gõ thừa năm (`20266 -> 2026`) đang chạy trước khi quy đổi số serial ngày Excel 5 chữ số (như `46326`, `46300`), làm số serial Excel 5 chữ số bị cắt mất chữ số cuối.
   - **Giải pháp**: Trong `_normalize_date_text()`, kiểm tra nếu giá trị là số serial ngày Excel hợp lệ (`40000 <= n <= 60000`) thì quy đổi trực tiếp từ gốc `1899-12-30` sang định dạng `DD/MM/YYYY` trước khi áp dụng regex sửa năm.

4. **Giữ nguyên cấu trúc Expand/Collapse & Totals**
   - `ĐÃ GIẢI TRÌNH` luôn thu gọn (`ShowDetail = False`), `QUÁ HẠN` luôn mở rộng (`ShowDetail = True`) để hiện chi tiết từng giai đoạn (`Điều tra`, `Phúc thẩm`, `Sơ thẩm`, `Truy tố`) và cột `QUÁ HẠN Total`, `Grand Total`.
   - Khi thiếu Excel COM (môi trường test không có Office), fallback openpyxl vẫn giữ nguyên thứ tự giảm dần theo `QUÁ HẠN` và logic lọc `PV TẠM GIAM`.

---

## 2. Kế hoạch kiểm thử (`/create`)

- Bổ sung unit test trong `tests/test_overdue_aggregator.py` kiểm tra:
  - `_normalize_date_text` chuyển đúng số serial Excel 5 chữ số (vd `46326`) thành `DD/MM/YYYY` và vẫn sửa đúng `14/12/20266` → `14/12/2026`.
  - Thứ tự đơn vị trong `compute_pivot_summary` xếp giảm dần theo `QUÁ HẠN` (đơn vị có `ĐÃ GIẢI TRÌNH` cao nhưng `QUÁ HẠN = 0` phải nằm dưới đơn vị có `QUÁ HẠN > 0`).
  - Logic ẩn `Sơ thẩm` trên `PV TẠM GIAM` cho tổng đúng (không mất dòng ở `DATA TẠM GIAM`).
- Chạy lại `python -m unittest tests/test_overdue_aggregator.py -v` và xuất thử `DATA TỔNG.xlsx` từ `DATA_14122026_8H45.zip` + `GIẢI_TRÌNH.xlsx` để kiểm chứng bằng Excel COM.
