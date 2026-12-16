# Đánh giá Toàn diện Tất cả Chức năng, Hiệu quả & Điểm Ưu việt của Tool QLAHS (`PLAN-danh-gia-hieu-qua-uu-viet.md`)

> **Phạm vi đánh giá**: Toàn bộ 8 module lõi trong `qlahs_app/` (`config.py`, `parsers.py`, `normalizers.py`, `reconcilers.py`, `exporters.py`, `overdue_aggregator.py`, `poster_template.html`, `ui.py`).  
> **Kết luận chung**: Đây là một hệ thống xử lý nghiệp vụ QLAHS **đầy đủ vòng đời dữ liệu** — từ nạp thô đa định dạng, chuẩn hóa thông minh, đối chiếu liên thông, phân tích biến động 2 kỳ, xuất Excel/Native Pivot đa chiều, đến kết xuất Poster ảnh báo cáo lãnh đạo và tổng hợp quá hạn `DATA TỔNG`.

---

## 1. Đánh giá chi tiết từng nhóm chức năng

### Nhóm 1: Nạp & Tự động nhận diện Dữ liệu Đa nguồn (`parsers.py`)
- **Chức năng chính**:
  - Hỗ trợ cả **Chọn File Excel (`.xlsx`)** lẫn **Dán trực tiếp từ Clipboard** (`parse_clipboard_data`) — không cần lưu file trung gian khi copy bảng từ phần mềm QLAHS.
  - **Tự động nhận diện định dạng (`detect_data_format`) & chọn sheet dữ liệu tốt nhất (`select_best_data_sheet`)**: tự phân biệt được báo cáo **Vụ án**, **Chi tiết bị can** (`parse_defendant_detail_rows`), **Tin báo** (`parse_qlahs_tin_bao_rows`, `parse_qlahs_raw_tin_bao_copy_rows`), hoặc file đã chuẩn hóa (`parse_standardized_*`).
  - **Adaptive Column Mapping (`detect_header_row`, `infer_column_mapping`, `parse_adaptive_rows`)**: tự dò dòng tiêu đề trong 15 dòng đầu, bỏ dấu tiếng Việt để khớp cột ngay cả khi file đơn vị gửi lên bị đổi thứ tự cột hoặc sai nhẹ tên cột.
- **Hiệu quả ưu việt**: Loại bỏ hoàn toàn thao tác dọn dòng tiêu đề thừa, gộp/tách sheet và sửa tên cột bằng tay trước khi xử lý.

### Nhóm 2: Chuẩn hóa Dữ liệu & Nhận diện Nghiệp vụ Thông minh (`normalizers.py`)
- **Chức năng chính**:
  - **Nhận diện đơn vị VKS (`detect_file_unit`, `clean_vks_unit_name`, `parse_case_code_unit`, `parse_tin_bao_code_unit`)**: chuẩn hóa đồng bộ tên đơn vị về chuẩn `KHU VỰC 1..19`, `PHÒNG 1..7`; kết hợp **bộ quy tắc từ điển đơn vị/alias tùy chỉnh** trong `SettingsDialog` và tự suy luận từ mã vụ án/tin báo khi thiếu tên đơn vị.
  - **Chuẩn hóa Kiểm sát viên / Điều tra viên (`split_officers`, `clean_person_name`, `extract_officers_from_text`)**: tách sạch danh sách cán bộ thụ lý từ các ô chứa nhiều tên/chức danh dính liền.
  - **Nhận diện giai đoạn tố tụng & trạng thái (`detect_procedural_stage`, `normalize_case_stage_and_status`, `normalize_tin_bao_status`)**: tự phân loại đúng `Điều tra`, `Truy tố`, `Sơ thẩm`, `Phúc thẩm`, `Tạm đình chỉ`, `Đình chỉ`...
  - **Cảnh báo thời hiệu & mức độ khẩn cấp (`update_case_urgency_and_statute`)**: tự tính toán tình trạng thời hiệu truy cứu TNHS (đã hết thời hiệu, sắp hết theo ngưỡng cấu hình trong `SettingsDialog`, hoặc thiếu ngày hết thời hiệu).
  - **Sửa lỗi ngày tháng an toàn (`parse_date_safely`, `format_date_str`)**: xử lý cả ngày chuẩn Excel, chuỗi `DD/MM/YYYY`, `M/D/YYYY`, số serial Excel và lỗi gõ dư năm.
- **Hiệu quả ưu việt**: Biến dữ liệu thô "lộn xộn nhiều kiểu gõ" của nhiều đơn vị thành một bảng dữ liệu chuẩn hóa thống nhất 100%, lọc/tìm kiếm tức thì trên giao diện.

### Nhóm 3: Đối chiếu Hợp nhất, Liên kết Vụ án – Bị can & Bù đắp Đơn vị (`reconcilers.py`, `ReconciliationDashboardDialog`)
- **Chức năng chính**:
  - **Đối chiếu & hợp nhất nhiều file Vụ án / Tin báo (`reconcile_and_merge_multiple_case_lists`, `reconcile_and_merge_multiple_tin_bao_lists`)**: gộp nhiều kỳ hoặc nhiều đơn vị, khử trùng bản ghi thông minh, giữ lại thông tin đầy đủ nhất.
  - **Liên kết Vụ án ↔ Bị can (`reconcile_and_link_cases_defendants`)**: tự động ghép danh sách chi tiết bị can vào danh sách vụ án, tách riêng nhóm **đã khớp** và **chưa khớp (unlinked)** để rà soát sót lọt.
  - **Bù Đắp Đơn Vị (`enrich_units_from_reference_records`)**: khi danh sách chính còn thiếu/khuyết tên đơn vị (`KHÔNG RÕ`), cho phép nạp file tham chiếu để tự động điền bù đơn vị chính xác theo mã/tên.
  - **Dashboard Đối Chiếu (`ReconciliationDashboardDialog`)**: hiển thị trực quan tỷ lệ khớp, thống kê từng file nạp vào, nút xem nhanh bảng hoặc xuất thẳng Excel hợp nhất.
- **Hiệu quả ưu việt**: Thay thế hoàn toàn hàng loạt công thức `VLOOKUP`/`XLOOKUP` phức tạp dễ sai lệch trên Excel khi phải ghép file Vụ án với file Bị can hoặc gộp dữ liệu toàn thành phố.

### Nhóm 4: So sánh Biến động 2 Kỳ (`compare_two_qlahs_periods`, `DiffAnalysisDialog`, `export_diff_to_excel`)
- **Chức năng chính**:
  - Nạp 2 file **Kỳ Trước** và **Kỳ Này** (hỗ trợ cả Vụ án lẫn Tin báo).
  - Tự động phân loại biến động: **Phát sinh mới**, **Đã kết thúc / Ra khỏi danh sách**, **Thay đổi trạng thái / giai đoạn / thời hạn**, và **Không đổi**.
  - Hiển thị chia tab trực quan ngay trên app và cho phép **Xuất Excel Biến động (`export_diff_to_excel`)** + **Trích yếu nhanh** từ kết quả biến động.
- **Hiệu quả ưu việt**: Lãnh đạo và kiểm sát viên nhìn thấy ngay trong vài giây: kỳ này tăng/giảm bao nhiêu vụ, vụ nào vừa chuyển giai đoạn hoặc vừa phát sinh mới.

### Nhóm 5: Xuất Danh sách Theo Yêu cầu (7 Preset Nghiệp vụ) & Tùy biến Cột (`CustomListExportDialog`, `filter_records_by_preset`, `export_custom_list_to_excel`)
- **Chức năng chính**: Tích hợp sẵn **7 mẫu danh sách chuyên đề** trong `config.py` (`BUILTIN_CUSTOM_LIST_PRESETS`):
  1. `1. Danh sách Quá hạn`
  2. `2. DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS`
  3. `3. DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS`
  4. `4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU`
  5. `5. Danh sách Án TĐC (Tạm đình chỉ)`
  6. `6. Danh sách Tin báo TĐC (Tạm đình chỉ)`
  7. `7. Danh sách Cần rà soát bổ sung ngày hết thời hiệu`
  - Cho phép **lọc theo từng đơn vị**, **chọn/sắp xếp cột muốn xuất**, lưu cấu hình preset riêng, và xuất trực tiếp ra **Excel** hoặc **Ảnh Poster** theo mẫu đã chọn (`Xuất Ảnh Theo Mẫu`).
- **Hiệu quả ưu việt**: Chỉ 1 cú bấm để trích xuất đúng danh sách chuyên đề gửi từng đơn vị kiểm tra, không cần tạo filter tay nhiều lần.

### Nhóm 6: Hệ thống Ma trận Pivot Excel & Pivot Gốc (Native Excel COM) (`exporters.py`)
- **Chức năng chính**:
  - **Xuất Excel & Chart (`export_case_records_to_excel`, `export_tin_bao_to_excel`, `export_reconciliation_excel`)**: tạo file Excel đẹp chuẩn hành chính, có sẵn **Ma trận điều hành lãnh đạo (`create_executive_pivot_sheet`)**, **Ma trận rủi ro thời hiệu (`create_case_risk_statute_pivot_sheet`)**, **Pivot theo giai đoạn VKS (`create_simple_stage_pivot_sheet`)**, **Danh sách gửi từng đơn vị (`create_unit_dispatch_sheet`)**, và biểu đồ trực quan.
  - **Nâng cấp Native PivotTable thật qua Excel COM (`try_add_native_excel_pivot`, `try_add_native_excel_pivot_case`, `try_add_native_excel_pivot_tin_bao`)**: tạo PivotTable gốc của Microsoft Excel (kéo thả được `PivotTable Fields`, bấm `+`/`-`, double-click xem chi tiết dòng).
  - **Tab `Bảng Pivot Table Ma Trận Điều Hành Lãnh Đạo`** ngay trên giao diện chính để xem số liệu tổng hợp trước khi xuất file.

### Nhóm 7: Tổng hợp Quá hạn Toàn diện `DATA TỔNG` & 4 Poster Ảnh (`overdue_aggregator.py`, `OverdueSummaryDialog`, `poster_template.html`)
- **Chức năng chính**:
  - Đọc 1 lần cả thư mục hoặc `.zip` (`DATA VA`, `TẠM GIỮ`, `TẠM GIAM`, `NGUỒN TIN.xlsx`) + **File Giải trình (`.xlsx`)**.
  - Tự tách ô `Thông tin vụ án` thành 7 cột chi tiết, giữ nguyên mọi cột gốc, ưu tiên tên file làm tên đơn vị + fallback theo mã vụ án/tin báo khi đặt tên file nhầm, khử trùng `TẠM GIAM`, lọc `NGUỒN TIN` theo ngưỡng ngày.
  - Xuất `DATA_TONG_*.xlsx` **8 sheet** với **4 Native PivotTable** (thu gọn `ĐÃ GIẢI TRÌNH`, mở rộng `QUÁ HẠN`, tự ẩn `Sơ thẩm` ở `PV TẠM GIAM`, xếp `ĐƠN VỊ` giảm dần theo số `QUÁ HẠN`) + **4 ảnh PNG Poster** sắc nét từ `poster_template.html` (nhiều mẫu giao diện chọn sẵn).

### Nhóm 8: Trích yếu Báo cáo, Cài đặt Linh hoạt & Trải nghiệm Giao diện (`ReportSummaryDialog`, `SettingsDialog`, `LoadingDialog`, `ui.py`)
- **Trích yếu Báo cáo (`generate_executive_brief_text`, `ReportSummaryDialog`)**: tự động sinh đoạn văn bản tổng hợp số liệu (copy 1 chạm, lưu `.txt` hoặc `.doc`) để dán thẳng vào báo cáo tuần/tháng.
- **Cài đặt Ngưỡng & Từ điển Đơn vị (`SettingsDialog`)**: người dùng tự chỉnh ngưỡng ngày cảnh báo sắp hết thời hiệu, thêm/xóa alias đơn vị mà không cần sửa code.
- **Giao diện hiện đại & Hộp chờ (`LoadingDialog`)**: thanh điều hướng bên trái gọn gàng, 5 thẻ KPI đổi số tức thời, bộ lọc đa tiêu chí, và hộp chờ có thanh chạy động + đồng hồ đếm thời gian cho các tác vụ nặng.

---

## 2. Đánh giá Tổng thể: Điểm Ưu việt Vượt trội

1. **Chuyên sâu đúng thực tế dữ liệu VKS (không phải tool Excel chung chung)**: xử lý được những ca rất "đặc thù" của QLAHS như ô gộp nhiều dòng, file bị lưu nhầm tên đơn vị, mã vụ án dính dấu phẩy/khoảng trắng, ngày bị Excel biến thành serial, hay tách riêng giai đoạn `Sơ thẩm` trên Pivot Tạm giam.
2. **Tự động hóa trọn vẹn từ Dữ liệu thô → Excel chuẩn → Ảnh Poster → Trích yếu văn bản**: tiết kiệm **80–90% thời gian** tổng hợp định kỳ (từ hàng giờ làm tay xuống còn vài chục giây).
3. **An toàn & Offline 100%**: toàn bộ xử lý diễn ra cục bộ trên máy người dùng, không phụ thuộc mạng Internet, không gửi dữ liệu hồ sơ án ra ngoài.
4. **Dễ dùng cho người không rành Excel nâng cao**: người dùng không cần biết viết hàm `VLOOKUP`, `COUNTIFS`, không cần tự dựng PivotTable hay căn chỉnh in ấn mà vẫn ra file Excel có Native PivotTable thật và ảnh Poster đẹp.

---

## 3. Một vài điểm nhỏ có thể tối ưu thêm trong tương lai (nếu cần)

1. **Lưu lại đường dẫn làm việc gần nhất** trong `OverdueSummaryDialog` (để lần sau mở app không cần chọn lại File Giải trình hay thư mục xuất).
2. **Thêm nút "Mở thư mục kết quả"** ngay sau khi xuất xong Excel / Poster / Diff để truy cập file trong 1 cú click.
3. **Tích hợp 4 lớp gia cố an toàn** đã nêu trong [PLAN-danh-gia-an-toan.md](file:///d:/KHOA%20L%E1%BA%ACP%20TR%C3%8CNH/Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline/PLAN-danh-gia-an-toan.md) (chống Formula Injection, giới hạn dung lượng `.zip`, khóa cờ an toàn Excel COM).
