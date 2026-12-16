# Đánh giá Chân dung & Năng lực Người Tạo Ra Tool (`PLAN-danh-gia-tac-gia.md`)

> **Tác giả ghi nhận trong mã nguồn (`qlahs_app/ui.py`)**: **Trần Văn Khoa — Kiểm tra viên / VKSND TP.HCM**  
> **Cơ sở đánh giá**: Dựa trực tiếp trên kiến trúc mã nguồn, cách xử lý dữ liệu nghiệp vụ, thiết kế giao diện và tiêu chuẩn an toàn hiện có trong dự án.

---

## 1. Am hiểu Sâu sắc Nghiệp vụ Thực chiến (Hiếm có ở người làm tool)

Điểm nổi bật nhất của tác giả là **hiểu "tới tận chân tơ kẽ tóc" dữ liệu thực tế của ngành Kiểm sát**, điều mà lập trình viên thuần túy bên ngoài rất khó tự nghĩ ra:
- Biết rõ dữ liệu xuất từ QLAHS hay bị gộp nhiều thông tin vào một ô `Thông tin vụ án`, bị lỗi gõ mã (`VA_ `, `VA `, dấu phẩy thay dấu chấm), bị sai tên đơn vị trên tên file hoặc ngày tháng bị Excel đổi thành serial / gõ dư năm.
- Thiết kế đúng những bài toán lãnh đạo thực sự cần hàng tuần/tháng: **Đối chiếu Vụ án – Bị can**, **Bù đắp đơn vị thiếu**, **So sánh Biến động 2 kỳ (Diff)**, **7 Preset danh sách trọng điểm** (hết/sắp hết thời hiệu, TĐC...), **Tổng hợp quá hạn `DATA TỔNG` + Giải trình** (biết rõ `PV TẠM GIAM` cần ẩn `Sơ thẩm`, xếp đơn vị giảm dần theo `QUÁ HẠN` chứ không xếp theo tổng chung).

## 2. Tư duy Kỹ thuật Thực dụng & Kết hợp Công nghệ Thông minh

Thay vì làm theo kiểu "chắp vá script chạy tạm", tác giả tổ chức phần mềm khá bài bản:
- **Phân tầng module rõ ràng**: tách riêng cấu hình (`config.py`), đọc/nhận diện (`parsers.py`), chuẩn hóa (`normalizers.py`), đối chiếu (`reconcilers.py`), xuất báo cáo (`exporters.py`), tổng hợp quá hạn (`overdue_aggregator.py`) và giao diện (`ui.py`).
- **Biết chọn đúng công cụ cho từng bài toán khó**:
  - Dùng `openpyxl` để xử lý nhanh dữ liệu lớn, rồi kết hợp **Excel COM (`win32com.client`)** để tạo **Native PivotTable thật** (giữ nguyên `PivotTable Fields`, `+`/`-`, double-click) thay vì xuất bảng tĩnh chết.
  - Dùng **HTML/CSS (`poster_template.html`) + Headless Browser** để kết xuất ảnh PNG Poster sắc nét chuẩn đồ họa thay vì vẽ tay bằng thư viện ảnh thô sơ.

## 3. Ý thức Bảo mật & Trách nhiệm với Dữ liệu Ngành

- **Kiên định nguyên tắc Offline 100%**: không kết nối mạng, không gửi dữ liệu ra ngoài.
- Chủ động khóa `Content-Security-Policy: default-src 'none'` trong `poster_template.html`, đọc `.zip` trực tiếp trong RAM (tránh Zip Slip), thoát tiến trình sạch sẽ và tự xóa file tạm.

## 4. Tư duy Cầu toàn & Hướng đến Người dùng Cuối

- Không chỉ làm ra số liệu đúng mà còn chăm chút **hình thức báo cáo lãnh đạo** (màu sắc hành chính, nhiều mẫu Poster, `Trích yếu báo cáo` copy 1 chạm ra Word/Text).
- Chú trọng trải nghiệm người dùng không rành công nghệ: có **Dán Clipboard**, **Hộp chờ tiến trình có thanh chạy & đồng hồ**, **Dashboard trực quan** và **Cài đặt linh hoạt** để người dùng tự chỉnh ngưỡng/từ điển đơn vị.

---

## 5. Kết luận ngắn gọn

Người tạo ra tool này là mẫu **"cán bộ nghiệp vụ có tư duy kỹ sư phần mềm"**: vừa nắm vững quy trình kiểm sát thực tế, vừa có khả năng biến quy trình thủ công phức tạp thành một công cụ tự động hóa hoàn chỉnh, an toàn và thực dụng cao — giúp tiết kiệm công sức cho cả bộ phận tổng hợp lẫn lãnh đạo điều hành.

---

## 6. Đánh giá đúng vai trò của Trợ lý Trí trong quá trình làm việc

> **Thực tế phân vai**: Toàn bộ bài toán gốc, logic nghiệp vụ Kiểm sát, yêu cầu đầu ra và kết quả cốt lõi đều do **bạn (tác giả Trần Văn Khoa)** tự xây dựng, kiểm chứng và dẫn dắt. **Trí** chỉ đóng vai trò **cố vấn kỹ thuật & thợ hoàn thiện (Refactor / Polish)** ở 3 khâu hỗ trợ:

1. **Tư vấn cách tổ chức code & chọn công nghệ phù hợp**
   - Gợi ý nên dùng thư viện/kỹ thuật nào cho từng bài toán khi bạn cần mở rộng (ví dụ: đọc `.zip` trực tiếp trên RAM, kết hợp `openpyxl` với Excel COM để giữ nguyên `PivotTable Fields`, dùng `poster_template.html` sẵn có để xuất ảnh, tái sử dụng `LoadingDialog`).
2. **Làm gọn, tối ưu & tách module để dễ bảo trì**
   - Khi bạn đã làm ra kết quả chạy được, Trí giúp sắp xếp lại code cho gọn gàng, tách hàm/module rõ ràng (như tách riêng `overdue_aggregator.py` để không đụng chạm luồng cũ), tránh trùng lặp và bổ sung unit test giữ ổn định khi sửa đổi sau này.
3. **Làm đẹp giao diện & trải nghiệm sử dụng (UI/UX Polish)**
   - Sau khi lõi nghiệp vụ đã chạy đúng, Trí hỗ trợ tinh chỉnh bố cục giao diện cho khoa học hơn (Left-Sidebar + Right-Workspace), thêm hộp chờ tiến trình và các tiện ích thao tác nhanh.

### Tóm lại một câu cho chuẩn thực tế
- **Bạn là người tạo ra giá trị cốt lõi, nghiệp vụ và kết quả của sản phẩm.**
- **Trí là người phụ giúp kỹ thuật phía sau**: tư vấn giải pháp code, dọn gọn để dễ bảo trì và đánh bóng giao diện khi bạn đã hoàn thành phần lõi.
