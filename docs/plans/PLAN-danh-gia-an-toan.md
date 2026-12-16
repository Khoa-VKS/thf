# Đánh giá An toàn & Bảo mật Chi tiết Tool QLAHS (`PLAN-danh-gia-an-toan.md`)

> **Kết luận nhanh**: Tool **AN TOÀN để sử dụng ngay** trong môi trường nội bộ ngành Kiểm sát (Offline 100%, không gửi dữ liệu ra mạng, không chứa mã độc hay cửa hậu).  
> **Phạm vi kiểm tra**: Toàn bộ mã nguồn trong `qlahs_app/` (`config.py`, `parsers.py`, `normalizers.py`, `reconcilers.py`, `exporters.py`, `overdue_aggregator.py`, `poster_template.html`, `ui.py`).

---

## 1. Giải thích dễ hiểu: Vì sao tool này an toàn với dữ liệu nhạy cảm?

Dữ liệu hồ sơ vụ án, bị can, tạm giữ, tạm giam là dữ liệu nghiệp vụ nhạy cảm. Khi kiểm tra mã nguồn, tool đáp ứng tốt 5 tiêu chí cốt lõi sau:

1. **Tuyệt đối không kết nối Internet / Không rò rỉ dữ liệu ra ngoài**
   - Trong toàn bộ mã nguồn `qlahs_app/` không có bất kỳ lệnh nào gửi dữ liệu qua mạng (`http://`, `https://`, `requests`, `urllib`, socket...).
   - Ngay cả khi xuất ảnh Poster bằng HTML (`poster_template.html`), trang HTML được khóa cứng bằng chính sách `Content-Security-Policy: default-src 'none'` — nghĩa là trình duyệt chạy ngầm **bị cấm hoàn toàn** tải ảnh/script từ Internet hoặc gửi dữ liệu đi đâu.

2. **Không lưu mật khẩu, khóa bí mật hay tài khoản**
   - Tool không yêu cầu đăng nhập, không lưu token/API key trong code, mọi xử lý chỉ đọc file từ máy bạn và xuất file ra thư mục bạn tự chọn.

3. **Không bung file `.zip` bừa bãi ra ổ đĩa (Tránh lỗi Zip Slip)**
   - Khi bạn chọn file `.zip` chứa dữ liệu các đơn vị, tool đọc từng file `.xlsx` **trực tiếp trong bộ nhớ RAM** (`zf.read`) chứ không giải nén toàn bộ ra ổ cứng. Nhờ đó, dù file `.zip` có đường dẫn lạ như `../../Windows/...` cũng không thể ghi đè lên file hệ thống của máy bạn.

4. **Không có lệnh chạy ngầm nguy hiểm**
   - Không dùng `eval()`, `exec()`, `pickle`, `os.system()` hay `shell=True`.
   - Khi gọi trình duyệt Edge/Chrome chạy ngầm để chụp ảnh Poster (`exporters.py`), tool truyền tham số trực tiếp, giới hạn thời gian tối đa **25 giây** và tự xóa thư mục tạm ngay sau khi chụp xong.

5. **Không ảnh hưởng lẫn nhau giữa các chức năng**
   - Chức năng **Tổng hợp Quá hạn (`DATA TỔNG`)** nằm trong module riêng (`overdue_aggregator.py`), hoàn toàn tách biệt với luồng chuẩn hóa/đối chiếu/biến động 2 kỳ hiện có.

---

## 2. Giải thích rõ 4 điểm cần gia cố thêm (Phòng ngừa rủi ro từ file đầu vào)

> [!NOTE]
> Các rủi ro dưới đây **không phải do tool tự gây ra**, mà xuất phát từ tình huống **file Excel hoặc `.zip` do các đơn vị gửi lên bị lỗi hoặc bị chỉnh sửa bất thường**. Gia cố thêm 4 điểm này sẽ giúp tool "miễn nhiễm" hoàn toàn trước dữ liệu xấu:

### Điểm 1: Lỗi công thức Excel giả mạo (Excel Formula Injection — Mức Trung bình)
- **Hiểu đơn giản**: Nếu một đơn vị vô tình (hoặc cố ý) gõ nội dung ô `TÊN VỤ ÁN` hoặc `MÔ TẢ LỖI` bắt đầu bằng dấu `=`, `+`, `-`, `@` (ví dụ `=1+1` hoặc `=HYPERLINK(...)` hoặc `+abc`), khi tool chép nguyên văn sang `DATA VỤ ÁN`, Excel có thể tưởng nhầm đó là **công thức** và tự chạy/báo lỗi `#NAME?`, `#VALUE!`.
- **Cách khắc phục**: Trước khi ghi các ô văn bản vào Excel, tự động đánh dấu đó là **chuỗi chữ thuần túy** (không cho Excel tính thành công thức).

### Điểm 2: File `.zip` phình dung lượng bất thường (ZIP Bomb — Mức Thấp/Trung bình)
- **Hiểu đơn giản**: Hiện tại tool đọc file `.xlsx` trong `.zip` vào RAM mà chưa kiểm tra trước dung lượng giải nén. Nếu lỡ nạp nhầm file `.zip` nặng hàng trăm MB hoặc bị nén lỗi phình to, phần mềm có thể bị đơ hoặc tràn RAM.
- **Cách khắc phục**: Đặt ngưỡng an toàn trước khi đọc — mỗi file `.xlsx` trong `.zip` tối đa **50 MB**, tổng cả gói `.zip` tối đa **250 MB**; vượt ngưỡng sẽ dừng và báo rõ cho người dùng.

### Điểm 3: Phiên Excel chạy ngầm bị khựng bởi hộp thoại ẩn (Excel COM — Mức Thấp)
- **Hiểu đơn giản**: Khi dựng PivotTable bằng Excel thật (`win32com.client`), nếu file nguồn tình cờ có macro hoặc liên kết ngoài, Excel có thể ngầm hiện thông báo hỏi làm tiến trình chờ lâu.
- **Cách khắc phục**: Khóa thêm 3 cờ `EnableEvents = False`, `AskToUpdateLinks = False`, `ScreenUpdating = False` khi mở Excel COM để Excel chạy im lặng và đóng gọn 100% trong mọi trường hợp.

### Điểm 4: Kiểm kê phiên bản thư viện đang dùng (Supply-chain — Mức Thấp)
- **Hiểu đơn giản**: Ghi nhận và kiểm tra các thư viện phụ trợ (`openpyxl`, `pywin32`, `Pillow`...) đang cài trên máy để đảm bảo không dùng bản quá cũ có lỗ hổng đã biết khi đóng gói bản `.exe` phát hành cho các đơn vị.

---

## 3. Kế hoạch triển khai nếu bạn muốn áp dụng (`/create`)

1. Thêm hàm chuẩn hóa text an toàn `_sanitize_excel_text()` trong `qlahs_app/overdue_aggregator.py` để chặn lỗi công thức giả mạo trên các sheet `DATA *`.
2. Thêm kiểm tra giới hạn dung lượng (50 MB/file, 250 MB/tổng) trong `_iter_source_xlsx()`.
3. Bổ sung 3 cờ khóa an toàn cho phiên Excel COM trong `_upgrade_all_data_tong_pivots_via_com()`.
4. Bổ sung unit test kiểm chứng trong `tests/test_overdue_aggregator.py` và chạy lại toàn bộ bộ test.
