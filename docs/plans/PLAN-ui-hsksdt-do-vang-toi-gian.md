# Kế hoạch Tái thiết kế Giao diện HSKSĐT: Chủ đạo Đỏ – Vàng VKSND & Tối giản Nút bấm

> **Trạng thái**: Chờ duyệt (`/plan`)
> **Phạm vi**: `qlahs_app/hsksdt/dialog.py` (chỉ chỉnh sửa giao diện `HsksdtDialog`, giữ nguyên 100% logic nghiệp vụ trong `core.py` và `excel_enhancer.py`)

---

## 1. Mục tiêu

1. **Bộ nhận diện Đỏ – Vàng trang nghiêm, chuyên nghiệp (VKSND)**:
   - Thay thế tông xanh dương/xanh lá rời rạc hiện tại bằng bảng màu thống nhất **Đỏ Thẫm (`#991B1B` / `#B91C1C`) – Vàng Ánh Kim (`#D97706` / `#FEF3C7`) – Nền Trắng Sạch (`#FFFDF9`)**.
2. **Tối giản tối đa số nút bấm & thao tác**:
   - Giảm từ ~14 nút rải rác hiện nay xuống **2 nút hành động chính** (Bước 1 & Bước 2) + các nút chọn/mở cực gọn dạng biểu tượng (`📁`, `📂`).
   - Tự động ẩn nút `🔄 Đẩy thay đổi chờ` khi không có dữ liệu chờ; gom các ô tùy chọn phụ (`File Tổng cũ`, `File Tổng Bước 1`) vào mục thu gọn **"⚙️ Tùy chọn nâng cao"** (mặc định đóng) vì người dùng đã dùng `HSKSDT.xlsx` / `11082026.xlsx` cố định.
3. **Bố cục 2 Cột (Sidebar Trái + Workspace Phải) rộng rãi hơn**:
   - Đưa phần thiết lập & 2 nút chạy Bước 1 / Bước 2 sang **Sidebar Trái (~340px)**.
   - Giải phóng toàn bộ **Vùng Phải** cho 4 thẻ KPI, 3 Tab dữ liệu/Poster và ô **Nhật ký Xử lý (`txt_log`)** ở đáy — giúp bảng dữ liệu & ảnh Poster hiển thị rộng và cao hơn rõ rệt.

---

## 2. Rủi ro & Lưu ý

> [!IMPORTANT]
> **Bảo toàn 100% tên thuộc tính & hàm xử lý**:
> Giữ nguyên toàn bộ tên biến widget (`fixed_master_var`, `b1_source_var`, `b2_kt_var`, `txt_log`, `nb_results`, `btn_b1_run`, `btn_b2_run`, `btn_flush_pending`, `tree_kt`, `tree_bang_td`, `tree_phan_tich`, `lbl_poster_preview`) để không ảnh hưởng tới luồng chạy nền và bộ test.

> [!WARNING]
> **Hiển thị ô Nhật ký (`txt_log`)**:
> Trong vùng Workspace Phải, `log_box` (`txt_log`) bắt buộc phải `pack(side=tk.BOTTOM, fill=tk.X)` **trước** `self.nb_results.pack(fill=tk.BOTH, expand=True)` để không bao giờ bị che khuất.

---

## 3. Bảng màu & Bố cục Chi tiết

### Bảng màu Đỏ – Vàng VKSND
| Thành phần | Mã màu | Vai trò |
| :--- | :--- | :--- |
| **Header / Thanh tiêu đề** | `#7F1D1D` (Đỏ đậm) + chữ `#FEF3C7` (Vàng kem) | Tạo điểm nhấn trang trọng, nhận diện ngành |
| **Nút Bước 1 (Chính)** | `#B91C1C` (Đỏ tươi) / hover `#991B1B`, chữ `#FFFFFF` | Hành động chính đầu quy trình |
| **Nút Bước 2 (Hoàn tất)** | `#B45309` (Vàng hổ phách đậm), chữ `#FFFFFF` | Hành động chốt kết quả & xuất Poster |
| **Viền / Nhấn KPI** | `#DC2626` (Đỏ), `#D97706` (Vàng), `#15803D` (Đạt) | Phân cấp số liệu trực quan |
| **Nền Sidebar / Workspace** | `#FFFBEB` (Kem nhạt) / `#FFFFFF` | Dịu mắt, tương phản cao |

### Cấu trúc 2 Cột Tối giản Nút bấm
- **Sidebar Trái (`width=345px`)**:
  1. **Thẻ File Tổng Mặc định**: Hiển thị tên file đang ghim (ví dụ `HSKSDT.xlsx` / `11082026.xlsx`) + 1 nút gọn `Đổi` (chữ nhỏ).
  2. **Bước 1 — Tổng hợp & Lọc án**:
     - Ô đường dẫn Nguồn đơn vị + 1 nút gọn `📁` (chọn thư mục; giữ chọn nhiều file trong tùy chọn nâng cao).
     - Ô `Số ngày ≥ 16`.
     - **Nút lớn: `▶ BƯỚC 1: TỔNG HỢP & LỌC ÁN`** (Đỏ `#B91C1C`).
  3. **Bước 2 — Cập nhật & Poster**:
     - Ô `File DS Kiểm tra` (tự điền từ Bước 1) + 1 nút gọn `📄` (đổi file nếu cần).
     - Chọn `Mẫu Poster (1-8)` + `Ngày lọc`.
     - **Nút lớn: `⚡ BƯỚC 2: CẬP NHẬT & POSTER`** (Vàng đậm `#B45309`).
  4. **Mục thu gọn `▸ Tùy chọn nâng cao`** (mặc định đóng): Chứa `Chọn nhiều File (.xlsx)`, `File Tổng cũ`, `File Tổng Bước 1`, checkbox `Tự mở kết quả`.
  5. **Thanh Mở nhanh (2 nút gọn)**: `📂 Mở File Tổng` và `📁 Mở Thư mục`. *(Nút `🔄 Đẩy thay đổi chờ` chỉ `pack()` hiện lên khi có dữ liệu chờ, bình thường ẩn hoàn toàn).*
- **Workspace Phải (`expand=True`)**:
  - **4 Thẻ KPI**: `Tổng đã KT`, `Đạt`, `Lỗi`, `Tỷ lệ lỗi`.
  - **Ô Nhật ký Xử lý (`txt_log`, `height=6`)**: Cố định ở đáy (`side=tk.BOTTOM`).
  - **Notebook 3 Tab**: `📋 DS Cần Kiểm Tra`, `📊 Bảng Theo Dõi & Phân Tích`, `🖼️ Xem trước Poster PNG` (nút `Xuất lại Poster` giữ gọn góc phải tab 3).

---

## 4. Kế hoạch Triển khai & Kiểm chứng

### Phase 1: Tái cấu trúc `_build_ui` trong `qlahs_app/hsksdt/dialog.py`
- Chuyển sang bố cục 2 cột (Sidebar Trái + Workspace Phải) với bảng màu Đỏ – Vàng.
- Gộp/ẩn các nút phụ vào mục `Tùy chọn nâng cao`, ẩn/hiện động `btn_flush_pending`.
- Đảm bảo `log_box` (`txt_log`) luôn được `pack(side=tk.BOTTOM)` trước `nb_results`.

### Phase 2: Kiểm chứng
- **Automated**:
  - `python -m py_compile qlahs_app\hsksdt\dialog.py`
  - Smoke test Tkinter kiểm tra `nb_results` có 3 tab, `txt_log` hiển thị (`winfo_height() >= 80`, nằm trong cửa sổ `dlg`), các nút chính tồn tại.
  - Chạy `python -m unittest tests/test_hsksdt_unified.py -v` (đạt 13/13 PASS).
- **Manual**: Mở [1_Chay_Phan_Mem_Python.bat](file:///d:/THF/1_Chay_Phan_Mem_Python.bat) -> `📁 8. Hồ sơ KS Điện tử` -> kiểm tra giao diện Đỏ – Vàng 2 cột, thao tác Bước 1 -> Bước 2 trực tiếp.
