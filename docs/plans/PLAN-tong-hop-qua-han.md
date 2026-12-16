# KẾ HOẠCH: TỔNG HỢP QUÁ HẠN, ĐỐI CHIẾU GIẢI TRÌNH & XUẤT ẢNH POSTER

## 1. Mục tiêu
- **Đầu vào**: 1 Thư mục (hoặc `.zip`) chứa dữ liệu quá hạn + 1 **File Giải trình** (`.xlsx`).
- **Đầu ra 1**: File **`DATA TỔNG.xlsx`** gồm 8 sheet (`4 DATA` + `4 PV`), giữ nguyên đầy đủ dữ liệu gốc, tách cột `Thông tin vụ án`, và Pivot xếp **Quá hạn giảm dần**.
- **Đầu ra 2**: **4 ảnh PNG Poster** (Vụ án, Tạm giam, Tạm giữ, Nguồn tin) xuất tự động từ [poster_template.html](file:///d:/KHOA%20L%E1%BA%ACP%20TR%C3%8CNH/Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline/qlahs_app/poster_template.html).

> [!IMPORTANT]
> **An toàn hệ thống**: Toàn bộ tính năng mới được viết thành các hàm riêng và 1 chế độ riêng trên giao diện — **không sửa logic cũ**, đảm bảo **0% ảnh hưởng** tới các luồng Vụ án, Tin báo, Bị can hiện tại.

---

## 2. Quy tắc Xử lý 4 Nhóm Dữ liệu

| Nhóm | Nguồn file | Xử lý riêng | Khớp Giải trình (`NOTE GIẢI TRÌNH`) |
|---|---|---|---|
| **Vụ án** | `DATA VA/*.xlsx` | Tách `Thông tin vụ án` thành các cột (`MÃ VỤ ÁN`, `TÊN VỤ ÁN`, `Số QĐ`, `Ngày KT`, `Thời hạn`, `Quá hạn`), vẫn giữ cột gốc. | Khớp theo `MÃ VỤ ÁN` |
| **Tạm giữ** | `TẠM GIỮ/*.xlsx` | Giữ nguyên toàn bộ cột gốc + gắn `ĐƠN VỊ`. | Khớp theo `NC_...` / `Mã bị can` / `MÃ VỤ ÁN` |
| **Tạm giam** | `TẠM GIAM/*.TG.xlsx` | Giữ nguyên toàn bộ cột gốc + **khử trùng theo `Mã người bị giam giữ` (`NC_...`)**. | Khớp theo `NC_...` / `Mã bị can` / `MÃ VỤ ÁN` |
| **Nguồn tin** | `NGUỒN TIN.xlsx` | Giữ nguyên toàn bộ cột gốc + **lọc `Quá hạn >= 15 ngày`** + rút gọn tên `ĐƠN VỊ`. | Khớp theo `Mã tin báo` |

---

## 3. Ba Quy tắc Cốt lõi

### A. Xác định `ĐƠN VỊ` (Chống lưu nhầm tên file)
1. **Ưu tiên 1**: Lấy trực tiếp từ tên file (`KHU VỰC 1.DT.xlsx` → `KHU VỰC 1`).
2. **Ưu tiên 2 (Khi tên file bị lưu lộn)**: Tự động kiểm tra chéo bằng bộ nhận diện cũ trong [normalizers.py](file:///d:/KHOA%20L%E1%BA%ACP%20TR%C3%8CNH/Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline/qlahs_app/normalizers.py) (mã vụ án/tin báo + cột `Đơn vị thụ lý`) để tự sửa về đúng đơn vị.

### B. Làm sạch File Giải trình trước khi khớp
> [!WARNING]
> File giải trình thực tế có nhiều dữ liệu nhiễu; hệ thống sẽ tự động dọn sạch trước khi đối chiếu:
- Bỏ dòng tiêu đề phụ (`Mã vụ án`, `Column19`–`Column21`), bỏ file tạm `~$*.xlsx`.
- Tách ô chứa nhiều mã trên nhiều dòng; xóa khoảng trắng thừa / sửa lỗi ký tự (`VA_ E01`, `VA_E01,59`, dấu `–`).
- Chuẩn hóa tên đơn vị (`KV5`, `VKSND Khu vực 5` → `KHU VỰC 5`).

### C. Pivot Table & Xuất Ảnh Poster
- 4 sheet `PV *` giữ nguyên định dạng, màu sắc, cấu trúc y hệt `DATA TỔNG.xlsx` mẫu; **sắp xếp các đơn vị theo `QUÁ HẠN` giảm dần**; dùng công thức `COUNTIFS` động.
- Nạp thẳng 4 bảng `PV *` vào 4 preset (`vuan`, `tamgiam`, `tamgiu`, `tinbao`) của `poster_template.html` để xuất ra **4 file ảnh PNG**.

---

## 4. Các bước Triển khai (5 Bước)

1. **Bước 1 — Đọc & Làm sạch File Giải trình** (`parsers.py` / `normalizers.py`): Tạo hàm đọc file giải trình trả về từ điển tra cứu sạch.
2. **Bước 2 — Quét Thư mục/Zip & Tách cột** (`parsers.py`): Đọc 4 nhóm file, tách cột `Thông tin vụ án`, nhận diện `ĐƠN VỊ` 2 tầng, khử trùng `NC_...`, lọc Nguồn tin `>= 15 ngày`.
3. **Bước 3 — Đối chiếu & Tính Pivot** (`reconcilers.py`): Gắn `ĐÃ GIẢI TRÌNH` / `QUÁ HẠN` và dựng 4 bảng thống kê xếp giảm dần theo `QUÁ HẠN`.
4. **Bước 4 — Xuất Excel & Ảnh Poster** (`exporters.py`): Xuất `DATA TỔNG.xlsx` (8 sheet) + render 4 ảnh PNG từ `poster_template.html`.
5. **Bước 5 — Giao diện & Kiểm thử** (`ui.py`, `tests/`): Thêm nút/chế độ mới trên UI và chạy test trên bộ mẫu `DATA_14122026_8H45.zip` + chạy lại toàn bộ `test_qlahs_suite.py` để xác nhận không ảnh hưởng luồng cũ.
