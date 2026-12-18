# Kế hoạch Sửa lỗi Hiển thị Ô Nhật ký Văn bản (`txt_log`) trong `HsksdtDialog`

> **Trạng thái**: Chờ duyệt (`/plan`)
> **Phạm vi**: `qlahs_app/hsksdt/dialog.py`

---

## 1. Nguyên nhân gốc rễ

Trong [dialog.py](file:///d:/THF/qlahs_app/hsksdt/dialog.py):
- Dòng 411 gọi `self.nb_results.pack(fill=tk.BOTH, expand=True)` **trước** khi tạo và `pack` khung `log_box` (`self.txt_log`) ở dòng 517–526.
- Theo cơ chế `pack()` của Tkinter, widget có `expand=True` được `pack` trước (`nb_results`) sẽ chiếm toàn bộ không gian dọc còn lại của `body`, đẩy `log_box` xuống ngoài vùng hiển thị của cửa sổ nên người dùng không thấy màn hình log text.

---

## 2. Mục tiêu

1. **Hiển thị rõ ràng 100% ô nhật ký văn bản (`self.txt_log`, hình 1)** ngay trên màn hình `HsksdtDialog`, không bị `nb_results` che hay đẩy khuất ở bất kỳ độ phân giải nào.
2. **Giữ nguyên việc đã loại bỏ bảng Audit Log (`tree_audit`, hình 2)** — Notebook chỉ còn 3 tab (`DS Cần Kiểm Tra`, `Bảng Theo Dõi & Phân Tích`, `Xem trước Poster PNG`).

---

## 3. Rủi ro & Lưu ý

> [!IMPORTANT]
> **Thứ tự `pack()` trong Tkinter**:
> Mọi khung cố định chiều cao ở đáy cửa sổ (`log_box`) **bắt buộc phải được `pack(side=tk.BOTTOM, fill=tk.X, ...)` trước** `self.nb_results.pack(fill=tk.BOTH, expand=True)` (hoặc đặt trong `ttk.PanedWindow` dọc) để `nb_results` tự co lại nhường chỗ cho `txt_log`.

---

## 4. Kế hoạch Sửa đổi Chi tiết

### Phase 1: Sửa bố cục `pack()` trong `qlahs_app/hsksdt/dialog.py`
- **Task 1.1**: Di chuyển phần khởi tạo & `pack` của `log_box` (`LabelFrame` `📝 Nhật ký Xử lý` chứa `self.txt_log` và `log_scroll`) lên **trước** `self.nb_results.pack(fill=tk.BOTH, expand=True)` (hoặc dùng `log_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))` trước dòng 411).
- **Task 1.2**: Thiết lập `height=6` (hoặc `7`) cho `self.txt_log` với `log_box.pack_propagate(True)` để chiều cao ô log ổn định (~115–130px), luôn nhìn thấy trọn vẹn cả khi thu nhỏ cửa sổ.

### Phase 2: Kiểm chứng Tự động & Trực quan
- **Automated**:
  - Chạy `python -m py_compile qlahs_app\hsksdt\dialog.py`.
  - Chạy smoke test Tkinter kiểm tra `winfo_height()` và `winfo_ismapped()` của `dlg.txt_log` sau `update_idletasks()` (đảm bảo `txt_log` có chiều cao > 0 và nằm trong phạm vi chiều cao cửa sổ `dlg.winfo_height()`).
  - Chạy `python -m unittest tests/test_hsksdt_unified.py -v`.
- **Manual**: Mở [1_Chay_Phan_Mem_Python.bat](file:///d:/THF/1_Chay_Phan_Mem_Python.bat) -> `📁 8. Hồ sơ KS Điện tử` -> xác nhận ô `📝 Nhật ký Xử lý` hiển thị rõ ràng bên dưới 3 tab kết quả và không còn bảng `tree_audit`.
