# Kế hoạch Hợp nhất HSKSĐT & QLAHS thành 1 Dự án Độc lập Đóng gói EXE (`PLAN-tich-hop-du-an-thong-nhat.md`)

> [!IMPORTANT]
> **Mục tiêu**: Hợp nhất **Module Tổng hợp & Chuẩn hóa QLAHS (`qlahs_app/`)** và **Module Hồ sơ Kiểm sát Điện tử (`vks-tong-hop-an/`)** thành **1 dự án Desktop duy nhất, độc lập hoàn toàn**, đóng gói ra **1 file `.exe`** chạy trên mọi máy Windows không cần cài Python.

---

## 1. Kiến trúc Dự án Thống nhất

```text
Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline/
├── Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py   # Entrypoint duy nhất
├── Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec    # Spec đóng gói EXE thống nhất
├── 1_Chay_Phan_Mem_Python.bat
├── 2_Dong_Goi_Thanh_File_EXE.bat
├── 3_Chay_Kiem_Thu_Tu_Dong.bat
├── config_qlahs.json                     # Cấu hình chung (lưu cạnh .exe)
├── unit_lookup_cache.json
├── logo_vks.ico
├── logo_header_vksnd_tphcm.png
└── qlahs_app/
    ├── __init__.py
    ├── config.py                         # Quản lý đường dẫn ghi được cạnh .exe + get_resource_path
    ├── parsers.py / normalizers.py / exporters.py / reconcilers.py / overdue_aggregator.py
    ├── ui.py                             # Giao diện chính + nút "8. Hồ sơ KS Điện tử"
    ├── poster_template.html              # Dùng chung 8 mẫu Poster cho cả QLAHS & HSKSĐT
    └── hsksdt/                           # Module HSKSĐT tích hợp từ vks-tong-hop-an/backend/
        ├── __init__.py
        ├── core.py                       # Bước 1 & Bước 2 (không phụ thuộc Web Server)
        ├── excel_enhancer.py             # File Tổng cố định + Auto-Backup + Excel Table + PivotTable + PHÂN TÍCH
        ├── poster_generator.py           # Render từ qlahs_app/poster_template.html qua get_resource_path
        └── dialog.py                     # Cửa sổ Tkinter HsksdtDialog (thay thế hoàn toàn Web UI)
```

---

## 2. Thiết kế Chức năng HSKSĐT trên Desktop App (`HsksdtDialog`)

Trên thanh công cụ chính của `QLAHSApp` (`qlahs_app/ui.py`), thêm nút **`📁 8. Hồ sơ KS Điện tử`** (bên cạnh `⏱ 7. Tổng hợp Quá hạn`):
- **Thiết lập File Tổng Cố định (1 lần duy nhất)**: Lưu vào `config_qlahs.json` (cạnh file `.exe`), tự động ẩn các ô chọn File Tổng thủ công thừa.
- **Bước 1 (Tổng hợp đơn vị & Tách án cần kiểm tra)**:
  - Chọn thư mục 22–23 file đơn vị (hoặc nhiều file lẻ) + ngưỡng ngày (`>= 16 ngày`).
  - Tự **Backup** + tích hợp vụ mới thẳng vào File Tổng cố định (`DATA` Table), xuất đúng **1 file `DANH_SACH_KIEM_TRA.xlsx`**.
- **Bước 2 (Cập nhật kết quả, Làm mới Pivot & Xuất Poster PNG 8 mẫu)**:
  - Chọn `DANH_SACH_KIEM_TRA.xlsx` đã điền kết quả + chọn **Mẫu Poster (1–8)** + ngày lọc Poster (mặc định mới nhất).
  - Tự **Backup** + cập nhật thẳng kết quả vào File Tổng cố định + `RefreshAll()` (`BẢNG THEO DÕI`, `PV LẤY TT PT`, `PHÂN TÍCH`), xuất **`Poster_Kiem_Tra_Ho_So.png`** (dùng chung `qlahs_app/poster_template.html`), gom file đơn vị & tồn đọng lần 2 vào `Gui_Don_Vi/`.
  - Có nút mở nhanh **`📂 Mở File Tổng`**, **`🖼️ Mở Ảnh Poster`**, **`📁 Mở Thư mục Kết quả`** + hộp chờ tiến trình không đơ UI.

---

## 3. Các Điểm Kỹ thuật Bắt buộc để Đóng gói EXE Chạy Độc lập

> [!WARNING]
> Khi đóng gói PyInstaller `--onefile`, thư mục `sys._MEIPASS` là thư mục tạm chỉ đọc và sẽ bị xóa sau khi tắt app.

1. **`get_resource_path` cho `poster_template.html`**:
   - `qlahs_app/hsksdt/poster_generator.py` phải gọi `get_resource_path(os.path.join("qlahs_app", "poster_template.html"))` để tìm đúng file mẫu Poster bên trong `.exe`.
2. **Đường dẫn lưu Config ghi được (`config_qlahs.json`)**:
   - Không lưu `config.json` vào `_MEIPASS`; lưu `fixed_master_path` vào `config_qlahs.json` nằm ngay cạnh file `.exe` (`os.path.dirname(sys.executable)` khi `getattr(sys, "frozen", False)`).
3. **Cập nhật `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec`**:
   - Bổ sung `hiddenimports` cho `qlahs_app.hsksdt.*`, `PIL`, `win32com.client`, `pythoncom`, `pywintypes`, `pandas`, `openpyxl`, `et_xmlfile`.
   - Đóng gói `datas`: `logo_vks.ico`, `logo_header_vksnd_tphcm.png`, `qlahs_app/poster_template.html`.

---

## 4. Lộ trình Thực thi Multi-Agent (Sau khi bạn duyệt "YES")

1. **Agent 1 (`Backend Integration Specialist`)**: Di chuyển & chuẩn hóa `vks-tong-hop-an/backend/*` sang `qlahs_app/hsksdt/`, dùng chung `get_resource_path` và `config_qlahs.json`.
2. **Agent 2 (`Desktop UI Specialist`)**: Xây dựng `HsksdtDialog` trong `qlahs_app/hsksdt/dialog.py` và gắn nút `8. Hồ sơ KS Điện tử` vào `qlahs_app/ui.py`.
3. **Agent 3 (`Build & Quality Inspector`)**: Cập nhật `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec` + `2_Dong_Goi_Thanh_File_EXE.bat`, chạy toàn bộ test (`tests/` + test HSKSĐT), build thử `.exe` xác nhận chạy độc lập, và lập `walkthrough.md`.
