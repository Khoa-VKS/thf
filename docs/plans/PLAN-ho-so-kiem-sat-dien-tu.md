# Nghiên cứu & Kế hoạch Nâng cấp Module Hồ sơ Kiểm sát Điện tử (`PLAN-ho-so-kiem-sat-dien-tu.md`)

> **Nguồn đối chiếu**:
> 1. Tool tự động hiện tại: `vks-tong-hop-an.zip` (`main.py`, `backend/server.py`, `backend/core.py`, `frontend/app.js`).
> 2. File làm tay gốc của người dùng (`11082026.xlsx` — 10 sheet: `PHÂN TÍCH (2)`, `PV LẤY TT PT`, `PHÂN TÍCH`, `Sheet2`, `BẢNG THEO DÕI`, `THEO DÕI NHẬP BH`, `DATA`, `PV C2 CÒN LẠI`, `C2 CÒN LẠI`, `Sheet1`).

---

## 0. Luồng Xử lý End-to-End (Từ lúc Mở Tool đến khi Kết thúc)

```mermaid
flowchart TD
    A["Mở Tool (main.py -> Giao diện Web Offline)"] --> B["BƯỚC 1: Chọn thư mục 22-23 file đơn vị + File Tổng cũ (nếu có) + Số ngày lọc"]
    B --> C["Tool chuẩn hóa, khử trùng (ĐƠN VỊ + MÃ VỤ ÁN), gộp dữ liệu"]
    C --> D["Xuất 1_FILE_TONG.xlsx & 2_DANH_SACH_CAN_KIEM_TRA.xlsx"]
    D --> E["Cán bộ kiểm tra hồ sơ trên hệ thống & điền NOTE LÀM GIÀU DỮ LIỆU, NOTE NGÀY KIỂM TRA, NOTE"]
    E --> F["BƯỚC 2: Nạp File Tổng + File đã kiểm tra (hoặc 1 File Tổng đã cập nhật)"]
    F --> G["Tool cập nhật kết quả, định dạng DATA thành Excel Table (TableDATA)"]
    G --> H["Sinh Native PivotTable (BẢNG THEO DÕI, PV LẤY TT PT) + Công thức động (PHÂN TÍCH 22 đơn vị)"]
    H --> I["Lọc NOTE NGÀY KIỂM TRA mới nhất + vụ có lỗi từ BẢNG THEO DÕI"]
    I --> J["Kết thúc: Xuất 3_FILE_TONG_HOAN_THIEN.xlsx + 5_DANH_SACH_VU_LOI.xlsx + Cac_Don_Vi_Khac_Phuc/ + Poster PNG"]
```

| Giai đoạn | Thao tác người dùng | Hệ thống tự động xử lý | Kết quả đầu ra |
| :--- | :--- | :--- | :--- |
| **1. Khởi động** | Chạy `main.py` | Bật server local (`ThreadingHTTPServer`) và mở giao diện Web Offline trên trình duyệt. | Giao diện điều khiển 2 bước. |
| **2. Bước 1 (`/api/step1`)** | Chỉ cần chọn thư mục chứa file các đơn vị (hoặc chọn nhiều file lẻ) + ngưỡng lọc ngày (`>= N ngày`). **Không cần chọn File Tổng làm tay** (tùy chọn nạp thêm nếu muốn). Bấm **Nút 1**. | Tự động nạp lịch sử từ **Kho Master Nội bộ** (giữ nguyên toàn bộ `NOTE` các kỳ trước), đọc & chuẩn hóa 22 cột từ file mới, khử trùng theo `ĐƠN VỊ + MÃ VỤ ÁN`, lưu cập nhật vào Kho Master (có `Backup/`). | `1_FILE_TONG.xlsx` và `2_DANH_SACH_CAN_KIEM_TRA.xlsx`. |
| **3. Kiểm tra thực tế** | Mở `2_DANH_SACH_CAN_KIEM_TRA.xlsx`, kiểm tra hồ sơ kiểm sát điện tử và ghi kết quả vào `NOTE LÀM GIÀU DỮ LIỆU`, `NOTE NGÀY KIỂM TRA`, `NOTE` (hoặc `NOTE KIỂM TRA LÀM GIÀU LẦN 2`). | *(Bước thao tác nghiệp vụ ngoài Excel của cán bộ).* | File danh sách đã có kết quả kiểm tra. |
| **4. Bước 2 (`/api/step2`)** | Chỉ cần đưa vào File đã kiểm tra (hoặc 1 file dữ liệu bất kỳ đã điền kết quả), **không bắt buộc chọn File Tổng** (tool tự lấy từ Kho Master). Chọn ngày lọc Poster (mặc định mới nhất) & bấm **Nút 2**. | 1. Tự ghép kết quả kiểm tra vào **Kho Master Nội bộ** & format `DATA` thành **Excel Table (`TableDATA`)**.<br>2. Tạo **Native PivotTable** ở `BẢNG THEO DÕI` & `PV LẤY TT PT` trỏ vào `TableDATA`.<br>3. Tạo `PHÂN TÍCH` 22 đơn vị dùng **công thức động `COUNTIFS`**.<br>4. Lọc `NOTE NGÀY KIỂM TRA` mới nhất + vụ lỗi từ `BẢNG THEO DÕI` để vẽ **Poster PNG**. | `3_FILE_TONG_HOAN_THIEN.xlsx`, `5_DANH_SACH_VU_LOI.xlsx`, thư mục `Cac_Don_Vi_Khac_Phuc/`, và **Poster PNG**. |
| **5. Kết thúc & Hậu kiểm** | Xem thống kê trên Web, bấm **Mở thư mục kết quả**. Nếu sau đó sửa thêm trong `DATA`, chỉ cần mở Excel bấm **Refresh All**. | Toàn bộ `BẢNG THEO DÕI`, `PV LẤY TT PT` và `PHÂN TÍCH` tự động đồng bộ theo `TableDATA`. | Sẵn sàng gửi đơn vị khắc phục & báo cáo lãnh đạo. |

---

## 1. Kiến trúc Cốt lõi từ File Làm tay Gốc (`DATA` dạng Table + `BẢNG THEO DÕI` dạng Native PivotTable)

> [!IMPORTANT]
> Điểm quan trọng nhất trong quy trình gốc của bạn là **tính động (Dynamic Sync)**: chỉ cần cập nhật/thêm dòng vào sheet `DATA`, toàn bộ bảng theo dõi và phân tích phải tự cập nhật theo (không phải số tĩnh chết).

Khi phân tích sâu file `11082026.xlsx`, cấu trúc chuẩn hoạt động như sau:

1. **Sheet `DATA` định dạng kiểu Excel Table (`ListObject` — trong file mẫu là `Table2`, vùng `A1:AI6014`)**:
   - Việc format `DATA` thành **Excel Table** giúp vùng dữ liệu tự động co giãn khi bạn nhập thêm vụ án mới hoặc sửa trực tiếp ghi chú (`NOTE LÀM GIÀU DỮ LIỆU`, `NOTE NGÀY KIỂM TRA`, `NOTE`, `NOTE KIỂM TRA LÀM GIÀU LẦN 2`, `rà với c2`...).
   - Các cột tính toán như `NGÀY HIỆN TẠI SO VỚI NGÀY KTVA` dùng công thức động (`=TODAY()-L2`) tự động điền xuống dòng mới.

2. **Sheet `BẢNG THEO DÕI` là Native Excel PivotTable thực thụ (`PivotTable5`) trỏ thẳng vào Excel Table của `DATA`**:
   - **Nguồn dữ liệu (PivotCache)**: Trỏ trực tiếp vào tên bảng của `DATA` (`Table2`), không dùng range cố định, nên khi `DATA` thêm dòng và bấm **Refresh** (hoặc bật `Refresh on open`), PivotTable tự cập nhật ngay.
   - **Cấu hình chuẩn của `BẢNG THEO DÕI` trong file gốc**:
     - **Filters (PageFields)**: `NOTE NGÀY KIỂM TRA`, `NOTE`, `rà với c2` (cho phép lọc nhanh theo ngày kiểm tra, loại bỏ vụ `ĐÃ ĐĂNG KÝ XÓA`, hoặc đối chiếu C2).
     - **Rows (RowFields — 3 tầng lồng nhau)**: `ĐƠN VỊ` → `NGÀY HIỆN TẠI SO VỚI NGÀY KTVA` → `NOTE LÀM GIÀU DỮ LIỆU`.
     - **Values (DataFields)**: `Count of MÃ VỤ ÁN`.
     - **Style**: `PivotStyleLight16`.

3. **Bảng `PHÂN TÍCH` chuẩn 22 đơn vị cố định với 3 tỷ lệ đo lường (liên kết động)**:
   - Xếp đủ **22 đơn vị cố định** (`PHÒNG 1..3`, `KHU VỰC 1..19`), loại trừ `ĐÃ ĐĂNG KÝ XÓA` / `KHÔNG TÍNH VÀO TÌNH HÌNH`.
   - Đối chiếu với `TỔNG SỐ ÁN THỤ LÝ MỚI` để tính 3 tỷ lệ:
     - `Tỷ lệ lỗi / Tổng đã kiểm tra` (`=E/G`)
     - `Tỷ lệ lỗi / Tổng số án thụ lý` (`=E/H`)
     - `Tỷ lệ số án đã kiểm tra` (`=G/H` — độ phủ kiểm tra)
   - Dùng công thức Excel (`COUNTIFS` / `GETPIVOTDATA` / liên kết bảng `DATA`) thay vì ghi số cứng, để khi cập nhật `DATA` thì `PHÂN TÍCH` cũng nhảy số theo.

4. **Xuất Poster PNG từ `BẢNG THEO DÕI` (Đợt kiểm tra mới nhất)**:
   - Lọc theo `NOTE NGÀY KIỂM TRA` mới nhất (hoặc ngày được chọn) và tại cột `NOTE LÀM GIÀU DỮ LIỆU` **chỉ lọc những vụ đang mắc lỗi** (*chưa đính kèm*, *lưu sai tên file*, *sai định dạng*, v.v. — loại trừ `ĐÃ ĐÍNH KÈM` / `TẠM ỔN` và án `ĐÃ ĐĂNG KÝ XÓA`) để hiển thị lên `BẢNG THEO DÕI`.
   - Sau đó đưa thẳng dữ liệu từ `BẢNG THEO DÕI` lên **Poster PNG** (với tiêu đề *"DANH SÁCH KIỂM TRA NGẪU NHIÊN HỒ SƠ KIỂM SÁT ĐIỆN TỬ"*).

5. **Phúc tra Lần 2 (`NOTE KIỂM TRA LÀM GIÀU LẦN 2`) & Chuẩn hóa 5 Nhóm lỗi Phổ biến**:
   - Phân biệt `ĐÃ KHẮC PHỤC` vs `CHƯA KHẮC PHỤC` để tách danh sách tồn đọng (`Sheet1`).
   - 5 nhóm lỗi thực tế: *Thiếu TLCC/DM tài liệu*, *Thiếu QĐ PC PTT/ĐTV*, *Lưu tên file chung chung (`DOCUMENT`, `SCAN`, `IMAGE`, `SCREENSHOT`, `CamScanner`)*, *Sai định dạng ảnh (`JPG`, `PNG` thay vì `PDF`)*, *Chưa đổi tên file theo tài liệu*.

---

## 2. Đánh giá Khoảng trống (Gap) của Tool `vks-tong-hop-an` Hiện tại

- **Đã làm tốt**: Giao diện Offline Web + Python, chuẩn hóa 22 cột từ file đơn vị, chuẩn hóa tên đơn vị, nạp nối tiếp File Tổng cũ bằng khóa ghép `ĐƠN VỊ + MÃ VỤ ÁN`, sao lưu `Backup/`, xuất file lỗi và tách riêng từng đơn vị vào `Cac_Don_Vi_Khac_Phuc/`.
- **Khoảng trống lớn nhất cần sửa**:
  1. `backend/core.py` hiện tại xuất `DATA` dưới dạng **vùng ô thường** (không phải **Excel Table**), và tự vẽ sheet `BẢNG THEO DÕI` bằng **các ô số tĩnh** (không phải **Native PivotTable**). Vì vậy khi người dùng sửa/cập nhật thêm dữ liệu vào `DATA`, `BẢNG THEO DÕI` **không tự cập nhật theo**.
  2. Chưa có bảng `PHÂN TÍCH` 22 đơn vị cố định với đủ 3 tỷ lệ (công thức động) và lọc loại trừ `ĐÃ ĐĂNG KÝ XÓA`.
  3. Chưa có chức năng **Xuất Poster PNG 1 chạm** lấy dữ liệu trực tiếp từ `BẢNG THEO DÕI` (lọc ngày kiểm tra mới nhất + các vụ có lỗi ở `NOTE LÀM GIÀU DỮ LIỆU`).
  4. Chưa hỗ trợ luồng **Phúc tra Lần 2** (`NOTE KIỂM TRA LÀM GIÀU LẦN 2`) và chuẩn hóa 5 nhóm lỗi.

---

## 3. Kế hoạch Nâng cấp Chi tiết Tool `vks-tong-hop-an` (Không đối chiếu QLAHS)

### Hạng mục 0 (Mới): Cơ chế "File Tổng Cố định" — Tự động Backup, Ghi Chính xác vào `DATA` & Tự Làm mới Toàn bộ Sheet
- **Không cần đẩy File Tổng lên tool mỗi lần chạy**:
  - Bạn chỉ cần chọn đường dẫn **File Tổng cố định** trên máy **1 lần duy nhất** (tool tự ghi nhớ vào `config.json`). Những lần sau chỉ cần đưa dữ liệu mới (thư mục 22–23 file đơn vị hoặc file kết quả kiểm tra) vào tool.
- **Bảo toàn 100% Dữ liệu & Cấu trúc Sẵn có (Chống mất/hỏng thông tin)**:
  - **Auto Backup trước mọi thao tác ghi**: Trước khi cập nhật bất kỳ dòng nào, tool tự động sao lưu nguyên vẹn File Tổng cố định vào thư mục `Backup/` kèm dấu thời gian (`Backup/<TenFile>_YYYYMMDD_HHMMSS.xlsx`).
  - **Ghi thông minh theo khóa `ĐƠN VỊ + MÃ VỤ ÁN` (Append & Update an toàn)**:
    - Không bao giờ xóa hay ghi đè mất các cột ghi chú tay cũ (`NOTE`, `NOTE NGÀY KIỂM TRA BỊ HẠI`, `NOTE BỊ HẠI2`, `rà với c2`, `ĐÃ ĐĂNG KÝ XÓA`...).
    - Vụ đã có trong `DATA`: giữ nguyên dữ liệu cũ, chỉ điền/cập nhật đúng cột kết quả kiểm tra mới (nếu có).
    - Vụ mới phát sinh: tự động nối thêm vào cuối bảng `Table2` (Excel Table tự động mở rộng vùng).
  - **Cập nhật trực tiếp qua Excel COM (`win32com`) + Tự động `RefreshAll()`**:
    - Dùng chính Microsoft Excel (chạy ngầm qua `win32com`) để ghi vào `DATA` và gọi **`RefreshAll()` + `Calculate()`** trước khi lưu.
    - Nhờ không dùng `openpyxl` ghi đè trực tiếp lên file có sẵn PivotTable, **toàn bộ cấu trúc, định dạng, công thức, PivotTable ở `BẢNG THEO DÕI`, `PV LẤY TT PT`, `PV C2 CÒN LẠI`, `PHÂN TÍCH`, `THEO DÕI NHẬP BH` được giữ nguyên vẹn 100% và tự động làm mới số liệu ngay lập tức**.
    - *(Trường hợp chưa có File Tổng sẵn, tool vẫn hỗ trợ tự tạo mới hoàn chỉnh từ đầu).*

### Hạng mục 1: Chuẩn hóa `DATA` thành Excel Table + `BẢNG THEO DÕI` thành Native PivotTable thực thụ
- **Sheet `DATA` (trong `3_FILE_TONG_HOAN_THIEN.xlsx`)**:
  - Format toàn bộ vùng dữ liệu thành **Excel Table** chuẩn (`TableDATA`, bật `TableStyleMedium2` hoặc giữ style vàng tiêu chuẩn của bạn, hỗ trợ tự mở rộng khi thêm dòng).
  - Giữ công thức động cho cột `NGÀY HIỆN TẠI SO VỚI NGÀY KTVA` (`=TODAY()-...`).
- **Sheet `BẢNG THEO DÕI`**:
  - Tạo **Native Excel PivotTable** thực thụ (qua Excel COM / `win32com` giống cơ chế Pivot chuẩn của bộ QLAHS Offline, có fallback an toàn nếu máy không cài Excel) trỏ trực tiếp `PivotCache` vào **`TableDATA`** của sheet `DATA`.
  - Cấu hình đúng như file `11082026.xlsx`:
    - **Filters**: `NOTE NGÀY KIỂM TRA`, `NOTE`, `rà với c2` (nếu có trong dữ liệu).
    - **Rows**: `ĐƠN VỊ` → `NGÀY HIỆN TẠI SO VỚI NGÀY KTVA` → `NOTE LÀM GIÀU DỮ LIỆU`.
    - **Values**: `Count of MÃ VỤ ÁN`.
    - **Style**: `PivotStyleLight16`, bật `RefreshOnFileOpen = True` để mở file hoặc sửa `DATA` rồi bấm Refresh là cập nhật ngay.

### Hạng mục 2: Sheet `PHÂN TÍCH` (22 Đơn vị + 3 Tỷ lệ) Tự động Nhảy số & Lọc Linh hoạt + `PV LẤY TT PT`
- **Tự động nhảy số Real-time bằng Công thức Động (`COUNTIFS` trỏ vào `TableDATA`)**:
  - Giữ cố định danh sách **22 đơn vị chuẩn** (`PHÒNG 1..3`, `KHU VỰC 1..19`) để dễ xếp hạng và so sánh qua các kỳ.
  - Phía trên bảng `PHÂN TÍCH` bố trí **thanh bộ lọc điều khiển** (tương tự PageFields của `BẢNG THEO DÕI`): chọn lọc theo `NOTE NGÀY KIỂM TRA` (`(Tất cả)` hoặc ngày cụ thể), tự động loại trừ `NOTE` chứa `*XÓA*` / `*KHÔNG TÍNH*`, và lọc `rà với c2` (nếu cần).
  - Các cột `LỖI`, `TẠM ỔN`, `TỔNG SỐ ÁN THỤ LÝ MỚI` dùng công thức `COUNTIFS` trỏ thẳng vào `TableDATA` (kết hợp bộ lọc trên đầu sheet); `TỔNG ĐÃ KIỂM TRA` (`=E+F`) và 3 cột tỷ lệ (`=IFERROR(E/G,0)`, `=IFERROR(E/H,0)`, `=IFERROR(G/H,0)`) tự tính tức thì mỗi khi bạn sửa `DATA` hoặc đổi điều kiện lọc — **không bị số chết như copy tay trước đây**.
- **Kèm Sheet `PV LẤY TT PT` dạng Native PivotTable (tùy chọn bổ trợ)**:
  - Nếu cần soi nhanh số lượng án thụ lý theo `ĐƠN VỊ` × `Trạng thái vụ án` (`Điều tra` / `Truy tố` / `Sơ thẩm`) và lọc theo `NGÀY KTVA`, `NOTE`, `NOTE KIỂM TRA` giống file `11082026.xlsx`, tool sinh kèm `PV LẤY TT PT` trỏ vào `TableDATA` để **Refresh All** đồng bộ cùng `BẢNG THEO DÕI`.

### Hạng mục 3: Xuất Poster PNG bằng Chính `poster_template.html` (8 Mẫu) + Làm mượt Giao diện & Luồng chạy
- **Dùng đúng trang `poster_template.html` từ bộ QLAHS Offline**:
  - Tích hợp nguyên bản `poster_template.html` (đủ **8 mẫu**: *Mẫu 1: Mặc định Bokeh Đỏ-Đen*, *Mẫu 2: Xanh - Vàng*, *Mẫu 3: Noel*, *Mẫu 4: Tết*, *Mẫu 5: Excel*, *Mẫu 6: Kiểm sát*, *Mẫu 7: Hoàng hôn*, *Mẫu 8: Cầu vồng*) vào `vks-tong-hop-an/frontend/poster_template.html`.
  - Render ảnh PNG độ nét cao (`scale: 3`) qua Edge/Chrome headless (`--headless --dump-dom` + `window.__AUTO_POSTER_DATA__`), có fallback Pillow nếu máy không có trình duyệt.
  - Dữ liệu truyền vào bảng Poster lấy đúng từ **`BẢNG THEO DÕI`** (đợt `NOTE NGÀY KIỂM TRA` mới nhất, lọc các vụ đang mắc lỗi ở `NOTE LÀM GIÀU DỮ LIỆU`, loại trừ `ĐÃ ĐĂNG KÝ XÓA`).
  - Cho phép chọn **Mẫu Poster (1–8)** ngay trên giao diện Bước 2, đồng thời **hiển thị xem trước ảnh Poster trực tiếp trên Web UI** kèm nút mở nhanh file ảnh / thư mục.
- **Làm mượt Giao diện & Luồng chạy**:
  - Gộp gọn phần chọn File Tổng: khi đã bật **File Tổng Cố định**, tự động ẩn/thu gọn các ô chọn File Tổng thủ công rườm rà để người dùng chỉ cần đưa dữ liệu mới vào và bấm chạy 1 chạm.
  - Tối ưu thao tác Excel COM và hiển thị trạng thái tiến trình rõ ràng khi đang xử lý.
- Hỗ trợ cột `NOTE KIỂM TRA LÀM GIÀU LẦN 2` (`ĐÃ KHẮC PHỤC` / `CHƯA KHẮC PHỤC`) để tách danh sách tồn đọng và gợi ý phân loại theo **5 nhóm lỗi phổ biến**.

---

## 4. Kế hoạch Kiểm chứng (Verification Plan khi chạy `/create`)
1. **Kiểm tra cấu trúc Table & PivotTable**: Mở file Excel xuất ra, xác nhận `DATA` là Excel Table (`ListObject`), `BẢNG THEO DÕI` là Native PivotTable (`PivotTable` trỏ vào tên Table của `DATA`), thử thêm/sửa 1 dòng ở `DATA` rồi bấm **Refresh All** → xác nhận `BẢNG THEO DÕI` và `PHÂN TÍCH` tự nhảy số chính xác.
2. **Unit & Integration Test**: Chạy thử trên cấu trúc dữ liệu mẫu của `DATA` trong `11082026.xlsx`, kiểm tra đủ 22 đơn vị ở `PHÂN TÍCH` tự nhảy số theo `TableDATA`, loại trừ đúng án `ĐÃ ĐĂNG KÝ XÓA`, lọc đúng `NOTE NGÀY KIỂM TRA` mới nhất + các vụ lỗi trong `BẢNG THEO DÕI`, và xuất sắc nét **Poster PNG** đúng số liệu.
