# KẾ HOẠCH: TÁI THIẾT KẾ GIAO DIỆN HIỆN ĐẠI & KHOA HỌC (`qlahs_app/ui.py`)

## 1. Vấn đề hiện tại (Qua ảnh chụp màn hình)
- **13 nút chức năng** xếp trên cùng 1 hàng ngang với quá nhiều màu sắc tương phản mạnh → rối mắt, khó phân biệt nhóm chức năng.
- **Tràn chiều ngang**: Nút `Cài Đặt` ở góc phải bị cắt mất chữ thành `Đặt C`.
- **Trộn lẫn luồng**: Nút nạp dữ liệu, xuất báo cáo, công cụ đa file và nút xem giao diện nằm lẫn lộn với nhau.

---

## 2. Giải pháp Thiết kế Mới: **Sidebar Trái + Vùng Làm Việc Phải**

```
┌─────────────────────────────────────────────────────────────────────────┐
│ HEADER: Logo VKSND TP.HCM | Tên Phần Mềm | Offline Badge | Đồng hồ      │
├──────────────────┬──────────────────────────────────────────────────────┤
│ SIDEBAR TRÁI     │ VÙNG LÀM VIỆC CHÍNH (BÊN PHẢI)                       │
│ (~225px, Navy)   │                                                      │
│                  │ [5 Thẻ KPI: Tổng số | Hết thời hiệu | Khẩn cấp | ...]│
│ 📥 NẠP DỮ LIỆU   │                                                      │
│  • Chọn File     │ [Thanh Xuất Nhanh: Danh sách nhanh | Mẫu ảnh | Xuất] │
│  • Dán Clipboard │                                                      │
│  • Xóa danh sách │ ┌──────────────────────────────────────────────────┐ │
│                  │ │ [Tab 1: Danh sách] [Tab 2: Ma Trận Pivot]        │ │
│ 📤 XUẤT BÁO CÁO  │ │ Thanh tìm kiếm & bộ lọc (Tỉnh, Giai đoạn, TT)    │ │
│  • Xuất Excel    │ │                                                  │ │
│  • Xuất Theo YC  │ │              BẢNG DỮ LIỆU CHÍNH                  │ │
│                  │ │                                                  │ │
│ 🛠️ CÔNG CỤ       │ └──────────────────────────────────────────────────┘ │
│  • Đối Chiếu     │                                                      │
│  • Bù Đắp ĐV     │                                                      │
│  • Biến Động 2 Kỳ│                                                      │
│  • Trích Yếu BC  │                                                      │
│  • Tổng Hợp QH   │                                                      │
│                  │                                                      │
│ ⚙️ HỆ THỐNG      │                                                      │
│  • Dashboard     │                                                      │
│  • Ma Trận Pivot │                                                      │
│  • Cài Đặt       │                                                      │
└──────────────────┴──────────────────────────────────────────────────────┘
```

> [!IMPORTANT]
> **Nguyên tắc An toàn (0% Regression)**:
> - Chỉ thay đổi bố cục (layout) trong `MainApp._build_ui` của [ui.py](file:///d:/KHOA%20L%E1%BA%ACP%20TR%C3%8CNH/Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline/qlahs_app/ui.py).
> - Giữ nguyên **100% tên thuộc tính widget** (`self.btn_dashboard`, `self.notebook`, `self.lbl_header_clock`, `self.lbl_status`, `self.tree`...) và **100% hàm `command=`** hiện có.

---

## 3. Chuẩn Thẩm mỹ Hiện đại (UI/UX)
- **Bảng màu đồng bộ**: Sidebar nền tối `#0F172A` (Slate 900), chữ `#E2E8F0`, hiệu ứng hover `#1E293B`, chỉ giữ **1–2 nút hành động chính** dùng màu nhấn (Primary Blue `#2563EB` / Emerald `#059669`) thay vì 13 màu sặc sỡ.
- **Nhóm chức năng rõ ràng**: Có tiêu đề nhóm nhỏ (`NẠP DỮ LIỆU`, `XUẤT BÁO CÁO`, `CÔNG CỤ NGHIỆP VỤ`, `HỆ THỐNG`) và đường phân cách mảnh.
- **Không bao giờ tràn màn hình**: Mọi nút trên Sidebar đều căn trái (`anchor="w"`), đủ rộng `225px`, tương thích tốt cả màn hình laptop `1366x768` lẫn `1920x1080`.

---

## 4. Các bước Triển khai & Kiểm thử
1. **Bước 1**: Refactor hàm dựng giao diện chính trong [ui.py](file:///d:/KHOA%20L%E1%BA%ACP%20TR%C3%8CNH/Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline/qlahs_app/ui.py) thành bố cục `Sidebar + Main Workspace`, bổ sung helper tạo nút Sidebar có hiệu ứng hover mượt.
2. **Bước 2**: Kiểm tra biên dịch `python -m py_compile qlahs_app/ui.py`.
3. **Bước 3**: Chạy toàn bộ 59 bài test tự động (`tests/test_qlahs_suite.py` + `tests/test_overdue_aggregator.py`) và mở app thực tế để chụp/kiểm tra bố cục mới.
