# Kế hoạch Dọn dẹp & Tái cấu trúc Toàn bộ Thư mục (`PLAN-clean-workspace.md`)

> [!IMPORTANT]
> **Nguyên tắc An toàn Tuyệt đối**: KHÔNG xóa bất kỳ file nào trước khi hoàn tất **Bước 0: Backup toàn bộ hiện trạng ban đầu**. Mọi file đang được code hoặc PyInstaller spec tham chiếu đều đã được kiểm tra chéo (`USED` vs `unused`).

---

## Bước 0: Backup Toàn bộ Hiện trạng Ban đầu (Bắt buộc trước khi Clean)
- Tạo bản sao lưu nén toàn bộ thư mục `Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline` hiện tại (trừ `.agent/` nếu quá nặng, hoặc lưu thành file zip độc lập ở thư mục cha `d:\KHOA LẬP TRÌNH\BACKUP_QLAHS_FULL_YYYYMMDD_HHMMSS.zip`).
- Kiểm tra mở được file `.zip` backup và xác nhận đủ số lượng file trước khi thực hiện bất kỳ thao tác xóa/di chuyển nào.

---

## Phân loại Chi tiết Toàn bộ File & Thư mục Hiện có

### 1. Nhóm GIỮ LẠI & BẢO TRÌ (Core Production + Assets đang dùng + Tests)
| Thành phần | Dung lượng | Lý do giữ lại |
| :--- | :---: | :--- |
| `qlahs_app/` | 1.77 MB | Mã nguồn lõi QLAHS Desktop v1.1 (8 chức năng chính + `poster_template.html`). |
| `Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py` | 1.7 KB | Điểm khởi chạy chính của QLAHS Desktop. |
| `Phan_Mem_Chuan_Hoa_QLAHS_Web_Offline.html` | 149 KB | Bản Web Offline độc lập (giữ nếu vẫn dùng/xuất mẫu HTML). |
| `Phan_Mem_Chuan_Hoa_QLAHS_v1.1.spec` | 1.2 KB | Cấu hình đóng gói EXE phiên bản mới nhất (`v1.1`). |
| `1_Chay_Phan_Mem_Python.bat`, `2_Dong_Goi_Thanh_File_EXE.bat`, `3_Chay_Kiem_Thu_Tu_Dong.bat` | 0.7 KB | Bộ script chạy app, đóng gói EXE và chạy kiểm thử tự động. |
| `config_qlahs.json`, `unit_lookup_cache.json` | 5.1 MB | Cấu hình cơ quan & bộ nhớ tra cứu đơn vị đang dùng (`USED`). |
| `logo_vks.ico`, `logo_header_vksnd_tphcm.png` | 108 KB | 2 file icon/logo duy nhất được code và `.spec` tham chiếu (`USED`). |
| `tests/` | 0.19 MB | Bộ kiểm thử tự động (`test_qlahs_suite.py`, `test_overdue_aggregator.py`). |
| `vks-tong-hop-an/` | 0.91 MB | Tool Giám sát Hồ sơ Kiểm sát Điện tử độc lập. |
| `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.1.zip` | 42.3 MB | Gói phát hành EXE v1.1 mới nhất (có thể chuyển gọn vào thư mục `releases/`). |
| `Huong_Dan_Su_Dung_v1.0.txt`, `GEMINI.md`, `backups/` | 6.4 MB | Tài liệu hướng dẫn, cấu hình agent và backup thời hiệu cũ. |

---

### 2. Nhóm TÁCH RIÊNG SANG THƯ MỤC KHÁC
- **Tách bộ Danh mục KPI chuẩn & Nghiên cứu Data Analyst** ra thành thư mục độc lập tại `d:\KHOA LẬP TRÌNH\KPI_va_Data_Analyst_VKSND_TPHCM\`:
  - `Danh_Muc_KPI_Chuan_VKSND_TPHCM_v1.xlsx` (208.7 KB)
  - `PLAN-kpi-vksnd-tphcm.md`
  - `PLAN-data-analyst-qlahs.md`
  - `PLAN-phan-tich-sau-data-analyst-vks.md`
  - `PLAN-quy-trinh-chuan-data-analyst-vksnd.md`
  *(Nếu bạn muốn xóa hẳn thay vì tách riêng, chỉ cần báo lại trước khi chạy).*
- **Gom các file `PLAN-*.md` kỹ thuật còn lại** vào `docs/plans/` để thư mục gốc gọn gàng, chỉ còn các file khởi chạy chính.

---

### 3. Nhóm NÊN XÓA / DỌN DẸP (Giải phóng ~310+ MB rác & trùng lặp)
| Nhóm file/thư mục xóa | Dung lượng | Lý do an toàn khi xóa |
| :--- | :---: | :--- |
| `build/` | 109.09 MB | Cache build tạm của PyInstaller, tự sinh lại khi chạy `2_Dong_Goi_Thanh_File_EXE.bat`. |
| `dist/` | 82.10 MB | Bản build trùng lặp đã được đóng gói vào `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.1.zip`. |
| `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.0/` + `.zip` + `v1.0.spec` | 81.95 MB | Phiên bản v1.0 cũ đã lỗi thời, thay thế bởi v1.1. |
| `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.1/` (thư mục giải nén) | 41.66 MB | Trùng lặp y hệt với `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.1.zip`. |
| `scratch/` | 8.17 MB | 28 file thử nghiệm tạm thời trong quá trình phát triển. |
| `*.bak` (`Desktop.py.bak`, `Web_Offline.html.bak`, `unit_lookup_cache.json.bak_before_79k`) | 1.0 MB | Bản sao lưu cũ trước các đợt sửa trước đây. |
| `patch_add_features.py`, `patch_reconcile_tin_bao.py`, `chaythu.bat`, `Neu`, `windows_xp_phi_n_b_n_2026.html`, `debug_*.log`, `__pycache__/` | 131 KB | Script vá code 1 lần đã chạy xong, file nháp, log 0 byte. |
| Ảnh logo/crop dư (`emblem_crop.png`, `logo_b64.txt`, `logo_tru_so_vks_full.png`, `tru_so_vksnd_tphcm*.png`, `vks_emblem_exact.png`, `vks_icon_raw.png`) | 1.8 MB | Đã kiểm tra chéo 100% không được tham chiếu trong code hay `.spec`. |
| File kết quả test cũ (`Ket_Qua_*.xlsx`, `File_Mau_Copy_Tu_QLAHS.xlsx`, `Du_Lieu_Mau_Vu_An_Raw.csv`, `du_lieu_doi_chieu_raw.txt`) | 4.3 MB | Dữ liệu xuất thử từ tháng 11/2026. |

---

## Kế hoạch Thực thi Multi-Agent (Sau khi bạn xác nhận đồng ý)
1. **Agent 1 (Backup & Snapshot)**: Nén backup toàn bộ hiện trạng ban đầu ra `d:\KHOA LẬP TRÌNH\BACKUP_QLAHS_FULL_YYYYMMDD_HHMMSS.zip` và kiểm tra tính toàn vẹn.
2. **Agent 2 (Tách KPI & Dọn dẹp)**: Di chuyển bộ KPI sang `d:\KHOA LẬP TRÌNH\KPI_va_Data_Analyst_VKSND_TPHCM\`, gom `PLAN-*.md` vào `docs/plans/`, chuyển bản phát hành v1.1 vào `releases/`, và xóa an toàn nhóm file rác (~310+ MB).
3. **Agent 3 (`quality-inspector`)**: Chạy lại toàn bộ bộ kiểm thử (`3_Chay_Kiem_Thu_Tu_Dong.bat` và `vks-tong-hop-an/tests_verify.py`) để bảo đảm mọi chức năng đều chạy xanh 100% sau khi dọn dẹp.
