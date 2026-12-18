# Kế hoạch Kiểm chứng Luồng Nghiệp vụ, Gộp Công cụ & Đồng bộ Giao diện Đỏ–Vàng

## 1. Kết quả Verify Liên kết Luồng Nghiệp vụ Hiện tại
Qua rà soát mã nguồn [ui.py](file:///d:/THF/qlahs_app/ui.py), các chức năng hiện có trên Sidebar (14 nút) thực chất chia thành **2 nhóm dữ liệu hoàn toàn khác nhau**:

### Nhóm A — Luồng Xử lý Hồ sơ QLAHS (Liên kết chặt qua `self.records`)
Tất cả các nút sau đều đọc/ghi chung tập dữ liệu `self.records` và `self.data_format` đang nạp trong `QLAHSApp`:
1. **Đầu vào (đổ dữ liệu vào `self.records`)**:
   - `📂 Chọn File (.xlsx)` (`on_open_excel`) → Nạp 1 hoặc nhiều file vào `self.records`.
   - `📋 Dán từ Clipboard` (`on_paste_clipboard`) → Dán bảng từ clipboard vào `self.records`.
   - `⚡ Đối Chiếu Hợp Nhất` (`on_reconcile_multiple_files`) → Hợp nhất nhiều file vào `self.records` + sinh `self.reconcile_summary`.
   - `🔗 Bù Đắp Đơn Vị` (`on_enrich_units_from_reference`) → Bổ sung cột Đơn vị trực tiếp lên `self.records` đang nạp.
   - `🗑️ Xóa danh sách` (`on_clear`) → Làm rỗng `self.records`.
2. **Xử lý, Phân tích & Xuất đầu ra (đều yêu cầu phải có `self.records` từ bước 1)**:
   - `📥 Xuất Excel & Chart` (`on_export_excel`) → Xuất báo cáo Excel tổng hợp + biểu đồ.
   - `📑 Xuất Theo Yêu Cầu` (`on_custom_list_export`) → Lọc chuyên đề & xuất danh sách/ảnh PNG (đang bị trùng công năng với thanh `quick_bar` ở vùng làm việc chính).
   - `📝 Trích Yếu Báo Cáo` (`on_report_summary`) → Tạo trích yếu văn bản từ `self.records`.
   - `🔄 Biến Động 2 Kỳ (Diff)` (`on_diff_analysis`) → So sánh `self.records` hiện tại với file kỳ trước.
   - `📈 Dashboard Đối Chiếu` (`show_reconciliation_dashboard`) → Xem kết quả từ `on_reconcile_multiple_files`.
   - `📊 Ma Trận Pivot` → Chỉ chuyển sang Tab 2 của `notebook` ngay trên màn hình chính.

### Nhóm B — 2 Chuyên đề Nghiệp vụ Độc lập (Không dùng `self.records`)
1. `⏱️ Tổng Hợp Quá Hạn` ([overdue_ui.py](file:///d:/THF/qlahs_app/overdue_ui.py)) → Tự nạp Thư mục/ZIP + File Giải trình, xuất `DATA TỔNG.xlsx` + 4 Poster. *(Đã chuẩn form Đỏ–Vàng).*
2. `📁 Hồ sơ KS Điện tử` ([hsksdt/dialog.py](file:///d:/THF/qlahs_app/hsksdt/dialog.py)) → Tự nạp dữ liệu HSKSDT, đối chiếu & xuất Poster. *(Đã chuẩn form Đỏ–Vàng).*

> [!IMPORTANT]
> **Nguyên nhân gây rối hiện tại**:
> - Nhóm A và Nhóm B đang bị trộn lẫn dưới cùng mục `CÔNG CỤ NGHIỆP VỤ`.
> - Nhóm A bị chia nhỏ thành quá nhiều nút rời rạc (11 nút) dù chung 1 luồng `Nạp → Phân tích/Bù đắp → Xuất`.

---

## 2. Kiến trúc Gộp Gọn (Chỉ Luồng A) & Đồng bộ Giao diện Đỏ–Vàng

### Phạm vi áp dụng
- **Luồng B (`Tổng Hợp Quá Hạn` & `Hồ Sơ KS Điện Tử`)**: **GIỮ NGUYÊN 100%** (không sửa đổi code hay giao diện của `overdue_ui.py` và `hsksdt/` vì đã triển khai chuẩn).
- **Luồng A (`QLAHSApp` trong [ui.py](file:///d:/THF/qlahs_app/ui.py))**: Gộp gọn các công cụ dùng chung `self.records` và đồng bộ giao diện sang tone **Đỏ–Vàng** (`#8B0000` / `#991B1B` Đỏ Đô, `#D97706` / `#F59E0B` Vàng Kim, `#FFFBEB` / `#FFFDF7` Kem Ấm), giữ nguyên 100% logic xử lý trong `parsers.py`, `reconcilers.py`, `exporters.py`.

### Cấu trúc Sidebar Mới (7 nút, chia 3 nhóm rạch ròi)

1. **NHÓM 1: HỒ SƠ QLAHS (Luồng chính)**
   - **`📂 Nạp & Hợp Nhất Dữ Liệu`**: Gộp `Chọn File (.xlsx)`, `Dán Clipboard`, `Đối Chiếu Hợp Nhất` vào 1 hộp thoại/menu chọn nguồn gọn gàng (kèm nút nhỏ `🧹 Xóa` hoặc đặt trong thanh công cụ bảng để bỏ nút `Xóa danh sách` khỏi sidebar).
   - **`📊 Phân Tích & Trích Yếu`** *(Công cụ nghiệp vụ gộp #1)*: Mở cửa sổ đồng form Đỏ–Vàng gồm **3 Tab** trên cùng 1 giao diện:
     - Tab 1: **Trích Yếu Báo Cáo** (từ `ReportSummaryDialog`).
     - Tab 2: **Biến Động 2 Kỳ (Diff)** (từ `DiffAnalysisDialog`).
     - Tab 3: **Bù Đắp Đơn Vị & Đối Chiếu** (gộp `on_enrich_units_from_reference` + `ReconciliationDashboardDialog`).
   - **`⚡ Xuất Báo Cáo & Poster`** *(Công cụ xuất gộp)*: Nút xuất chính mở lựa chọn giữa *Xuất Excel Tổng & Chart* hoặc *Xuất Chuyên Đề / Poster Theo Yêu Cầu* (giảm trùng lặp với `quick_bar`).

2. **NHÓM 2: CHUYÊN ĐỀ ĐỘC LẬP (2 Công cụ nghiệp vụ chuẩn)**
   - **`⏱️ Tổng Hợp Quá Hạn`** (Giữ nguyên giao diện Đỏ–Vàng đã chuẩn).
   - **`📁 Hồ Sơ KS Điện Tử (HSKSDT)`** (Giữ nguyên giao diện Đỏ–Vàng đã chuẩn).

3. **NHÓM 3: HỆ THỐNG**
   - **`⚙️ Cài Đặt Quy Tắc`** (Bỏ nút `Ma Trận Pivot` vì đã là Tab 2 ngay trên màn hình chính; đồng bộ `SettingsDialog` sang tone Đỏ–Vàng).

### Đồng bộ Giao diện Chính (`QLAHSApp`) sang Tone Đỏ–Vàng
- **Header & Sidebar**: Chuyển nền Sidebar từ xanh đen `#0F172A` sang Đỏ Sẫm sang trọng (`#450A0A` / `#7F1D1D`) với đường viền nhấn Vàng Kim (`#F59E0B`).
- **5 Thẻ KPI & Bảng dữ liệu**: Đồng bộ viền/tiêu đề hài hòa trên nền kem ấm `#FFFBEB`, giữ nguyên thông số cảnh báo trực quan.
- **Các Dialog con được gộp (`Phân Tích & Trích Yếu`, `SettingsDialog`)**: Thiết kế đồng form Header Đỏ Đô + viền Vàng Kim + nền `#FFFDF7` giống hệt `OverdueSummaryDialog` và `HsksdtDialog`.

---

## 3. Phân công Đa Agent (Phase 2 — Sau khi được duyệt)
1. **`frontend-specialist`**: Thiết kế Hub `AnalysisAndSummaryDialog` (3 Tab: Trích yếu, Diff 2 kỳ, Bù đắp & Đối chiếu) và cập nhật Sidebar + Theme Đỏ–Vàng cho `QLAHSApp` trong [ui.py](file:///d:/THF/qlahs_app/ui.py).
2. **`backend-specialist`**: Kết nối sạch sẽ các callback `self.records`, `self.reconcile_summary`, `on_enrich_units_from_reference` vào Hub mới và hộp thoại Nạp/Xuất gộp, đảm bảo không mất tính năng hay tương thích ngược.
3. **`quality-inspector`**: Chạy toàn bộ bộ test (`tests/test_qlahs_suite.py`, `tests/test_overdue_aggregator.py`, `tests/test_hsksdt_unified.py`), `py_compile`, smoke test khởi tạo `QLAHSApp` và cập nhật `walkthrough.md`.

---

## 4. Kế hoạch Kiểm tra & Xác minh
- **Tự động**: Chạy toàn bộ unit tests trong `tests/` và `py_compile` trên tất cả module.
- **Thủ công**: Mở `1_Chay_Phan_Mem_Python.bat`, kiểm tra luồng `Nạp/Hợp nhất → Phân Tích & Trích Yếu (3 Tab) → Xuất Báo Cáo`, và mở 2 chuyên đề độc lập `Tổng Hợp Quá Hạn` + `HSKSDT`.
