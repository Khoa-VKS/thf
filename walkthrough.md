# QLAHS Workspace Cleanup, Separation & Verification Walkthrough

## 1. Orchestration Summary

| Agent | Role | Key Contributions |
| :--- | :--- | :--- |
| **Agent 1** | Backup & Snapshot Specialist | Created and verified a full pre-cleanup archive of the workspace (`179` files, `368.53 MB`, `testzip()` integrity check passed). |
| **Agent 2** | Workspace Cleanup & Refactor Specialist | Separated 5 KPI/Data Analyst files into `d:\KHOA LẬP TRÌNH\KPI_va_Data_Analyst_VKSND_TPHCM\`, organized 10 `PLAN-*.md` files into `docs/plans/`, moved `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.1.zip` into `releases/`, and removed 6 temporary/duplicate directories plus 30 junk files (**329.11 MB freed**). |
| **Agent 3** | Quality Inspector & Test Engineer | Executed the QLAHS `unittest` suite, the `vks-tong-hop-an` verification suite, core module import checks, and root asset/configuration checks after cleanup. |

---

## 2. Backup Path & Verification

- **Backup Archive**: `d:\KHOA LẬP TRÌNH\BACKUP_QLAHS_FULL_20261215_170256.zip`
- **Archive Contents**: 179 files (`368.53 MB`)
- **Integrity Verification**: `zipfile.ZipFile.testzip()` passed with no corrupted entries.

---

## 3. Separated KPI Folder & Cleaned Workspace Structure

- **Separated KPI / Data Analyst Folder**: `d:\KHOA LẬP TRÌNH\KPI_va_Data_Analyst_VKSND_TPHCM\` (5 KPI/Data Analyst files moved out of the QLAHS workspace).
- **Organized Docs & Releases**:
  - 10 technical `PLAN-*.md` documents moved to `docs/plans/`
  - `Bo_Phan_Mem_Chuan_Hoa_QLAHS_v1.1.zip` moved to `releases/`
- **Space Reclaimed**: **329.11 MB freed** by deleting 6 temporary/duplicate directories and 30 junk files.
- **Cleaned Workspace Root** (`d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline`):
  - Directories: `.agent`, `backups`, `docs`, `qlahs_app`, `releases`, `tests`, `vks-tong-hop-an`, `__pycache__`
  - Launchers & Build: `1_Chay_Phan_Mem_Python.bat`, `2_Dong_Goi_Thanh_File_EXE.bat`, `3_Chay_Kiem_Thu_Tu_Dong.bat`, `Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py`, `Phan_Mem_Chuan_Hoa_QLAHS_v1.1.spec`, `Phan_Mem_Chuan_Hoa_QLAHS_Web_Offline.html`
  - Docs & Rules: `GEMINI.md`, `Huong_Dan_Su_Dung_v1.0.txt`
  - Core Assets & Configs: `config_qlahs.json`, `logo_header_vksnd_tphcm.png`, `logo_vks.ico`, `unit_lookup_cache.json`

---

## 4. Post-Cleanup Verification Results

### 4.1. QLAHS Test Suite
Command:
```powershell
python -m unittest discover -s tests -p "test_*.py" -v
```
- **Result**: `Ran 61 tests in 23.223s` — **60 passed, 1 failed** (exit code `1`).
- **Failure Detail**:
  - `test_all_pivot_tables_sorted_descending_by_total` (`test_qlahs_suite.TestThoiHieuStandardization`) at `tests/test_qlahs_suite.py:1468`:
    - `AssertionError: '50.0%' != '3'` (`grid[1][-1]` returned `'50.0%'` instead of `'3'`).

### 4.2. `vks-tong-hop-an` Verification Suite
Command:
```powershell
python "d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\vks-tong-hop-an\tests_verify.py"
```
- **Result**: **ALL PASS** (exit code `0`).
- **Observed Output**:
  - `[UNIT TESTS] PASS`
  - `Root files (Fixed Master mode): ['Gui_Don_Vi', 'Poster_Kiem_Tra_Ho_So.png']`
  - `Poster PNG size (HTML template): (2580, 1326)`
  - `[INTEGRATION TEST] ALL PASS`

### 4.3. Core Imports Verification
Command:
```powershell
python -c "import qlahs_app.ui, qlahs_app.exporters, qlahs_app.overdue_aggregator; print('IMPORTS_OK')"
```
- **Result**: `IMPORTS_OK` (exit code `0`).

### 4.4. Core Root Assets & Configs Verification
All 4 required files exist in the workspace root and are non-empty:

| File | Size (Bytes) | Status |
| :--- | ---: | :--- |
| `logo_vks.ico` | 96,899 | Verified |
| `logo_header_vksnd_tphcm.png` | 13,636 | Verified |
| `config_qlahs.json` | 654 | Verified |
| `unit_lookup_cache.json` | 5,243,301 | Verified |

---

## 5. Unified QLAHS v1.2 Integration & Standalone `.exe` Build

### 5.1. Multi-Agent Contributions

| Agent | Role | Key Contributions |
| :--- | :--- | :--- |
| **Agent 1** | Backend Integration Specialist | Integrated HSKSĐT backend into `qlahs_app/hsksdt/` (`__init__.py`, `config_store.py`, `excel_enhancer.py`, `poster_generator.py`, `core.py`) with frozen `.exe` path support (`config_store` writes `hsksdt_config.json` next to `.exe`, `poster_generator` resolves `qlahs_app/poster_template.html` via `get_resource_path`). Existing QLAHS modules untouched. |
| **Agent 2** | Desktop UI Specialist | Created `qlahs_app/hsksdt/dialog.py` (`HsksdtDialog`) and added the `📁 8. Hồ sơ KS Điện tử` button to `qlahs_app/ui.py` without altering existing QLAHS features. |
| **Agent 3** | Build & Quality Inspector | Created `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec`, updated `2_Dong_Goi_Thanh_File_EXE.bat`, added `tests/test_hsksdt_unified.py`, ran the unified test suites, and built `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`. |

### 5.2. Unified Project Architecture

- **Desktop Entrypoint**: `Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py` -> `qlahs_app/ui.py` (8 feature buttons, including `📁 8. Hồ sơ KS Điện tử`).
- **Core QLAHS Modules**: `qlahs_app/config.py`, `qlahs_app/exporters.py`, `qlahs_app/overdue_aggregator.py`, and related normalizers/reconcilers.
- **Unified HSKSĐT Package (`qlahs_app/hsksdt/`)**:
  - `core.py`: Master aggregation, 22-column standardization, exclusion & error-group helpers (`is_excluded_case`, `classify_error_group`, `is_case_error`), and `buoc_2_cap_nhat_va_bao_cao`.
  - `excel_enhancer.py`: Excel COM / openpyxl enhancement (`TableDATA`, PivotTables `BẢNG THEO DÕI` and `PV LẤY TT PT`, dynamic `PHÂN TÍCH`).
  - `poster_generator.py`: Renders `Poster_Kiem_Tra_Ho_So.png` from `qlahs_app/poster_template.html` (8 styles) with Pillow fallback.
  - `config_store.py`: Persists `hsksdt_config.json` next to the frozen `.exe` (or project root in source mode).
  - `dialog.py`: Tkinter `HsksdtDialog` modal for HSKSĐT workflows.
- **Build Configuration**: `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec` & `2_Dong_Goi_Thanh_File_EXE.bat`.

### 5.3. Unified Verification Results

1. **Overdue Aggregator & HSKSĐT Unified Tests**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py tests/test_hsksdt_unified.py -v
   ```
   - **Result**: `Ran 10 tests in 16.748s` — **OK** (10 passed, 0 failed, exit code `0`).
   - Verified `is_excluded_case`, `classify_error_group`, `is_case_error`, `POSTER_TEMPLATE_PATH` existence, and end-to-end `buoc_2_cap_nhat_va_bao_cao` generating `FILE_TONG_HOAN_THIEN.xlsx` (`TableDATA`, PivotTables, `PHÂN TÍCH` with `COUNTIFS`) and `Poster_Kiem_Tra_Ho_So.png`.

2. **QLAHS Main Suite**:
   ```powershell
   python -m unittest tests/test_qlahs_suite.py -v
   ```
   - **Result**: `Ran 54 tests in 46.418s` — **OK** (54 passed, 0 failed, exit code `0`).

### 5.4. Standalone `.exe` Build Output

Command:
```powershell
pyinstaller --noconfirm "d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec"
```
- **Exit Code**: `0` (Duration: `1m2s`)
- **Output Path**: `d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`
- **File Size**: `48,910,970` bytes (**46.65 MB**)

---

## 6. HSKSĐT UI/UX Overhaul, Preview Helpers & v1.2 EXE Rebuild

### 6.1. Multi-Agent Contributions

| Agent | Role | Key Contributions |
| :--- | :--- | :--- |
| **Agent 1** | Backend Preview Helper | Added `preview_hsksdt_file(file_path, target_date=None)` and `preview_kt_rows` in `buoc_1_tong_hop_va_loc` inside `qlahs_app/hsksdt/core.py`. |
| **Agent 2** | Desktop UI Specialist | Upgraded `qlahs_app/hsksdt/dialog.py` (`HsksdtDialog`) with a 4-Tab `ttk.Notebook` (`📋 DS Cần Kiểm Tra`, `📊 Bảng Theo Dõi & Phân Tích`, `🖼️ Xem trước Poster PNG` via `PIL.ImageTk.PhotoImage`, `📝 Nhật ký Xử lý`), Auto-Preview on Fixed Master / `DANH_SACH_KIEM_TRA.xlsx`, `auto_open_results` checkbox in `config_store`, and Auto-Switch Tab & Auto-Open after Step 1 / Step 2. |
| **Agent 3** | Quality Inspector & EXE Builder | Added `'PIL.ImageTk'` to `hiddenimports` in `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec`, extracted `_build_preview_kt_rows` in `qlahs_app/hsksdt/core.py` so both `single_master` and standard branches of `buoc_1_tong_hop_va_loc` return `preview_kt_rows`, added unit tests for `preview_hsksdt_file` and `preview_kt_rows` in `tests/test_hsksdt_unified.py`, ran all verification suites, and rebuilt the standalone `.exe`. |

### 6.2. Verification Results

1. **Overdue Aggregator & HSKSĐT Unified Tests**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py tests/test_hsksdt_unified.py -v
   ```
   - **Result**: `Ran 12 tests in 18.292s` — **OK** (12 passed, 0 failed, exit code `0`).
   - Includes `test_buoc_1_tong_hop_va_loc_preview_kt_rows` and `test_preview_hsksdt_file`.

2. **QLAHS Main Suite**:
   ```powershell
   python -m unittest tests/test_qlahs_suite.py -v
   ```
   - **Result**: `Ran 54 tests in 60.576s` — **OK** (54 passed, 0 failed, exit code `0`).

### 6.3. Rebuilt Standalone `.exe` Output

Command:
```powershell
pyinstaller --noconfirm "d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec"
```
- **Exit Code**: `0` (Duration: `1m7s`)
- **Output Path**: `d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`
- **File Size**: `48,923,633` bytes (**46.66 MB**)

---

## 7. HSKSĐT Persistent Audit Log, Step 2 Reconciliation & v1.2 EXE Rebuild

### 7.1. Multi-Agent Contributions

| Agent | Role | Key Contributions |
| :--- | :--- | :--- |
| **Agent 1** | Audit Logger & Reconciliation Backend | Created `qlahs_app/hsksdt/audit_logger.py` (`get_current_audit_log_path`, `log_audit_event`, `read_recent_audit_events`) writing monthly UTF-8 JSONL logs to `logs/hsksdt_audit_YYYYMM.log`; updated `qlahs_app/hsksdt/core.py` so Step 2 appends brand-new checked cases not yet in `df_tong` (`new_appended_to_master`), tracks `matched_updated` & `excluded_count`, and logs every workflow step. |
| **Agent 2** | Desktop UI Audit Specialist | Upgraded Tab 4 of `qlahs_app/hsksdt/dialog.py` to `📝 Nhật ký & Audit Đối soát` with `self.tree_audit`, `📂 Mở File Audit Log`, Step 2 reconciliation summary logging, and Poster re-export audit logging. |
| **Agent 3** | Quality Inspector & EXE Builder | Added `'qlahs_app.hsksdt.audit_logger'` to `hiddenimports` in `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec`, added `test_audit_logger_and_step2_appends_new_checked_case` in `tests/test_hsksdt_unified.py`, ran all verification suites, and rebuilt `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`. |

### 7.2. Verification Results

1. **Overdue Aggregator & HSKSĐT Unified Tests**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py tests/test_hsksdt_unified.py -v
   ```
   - **Result**: `Ran 13 tests in 21.418s` — **OK** (13 passed, 0 failed, exit code `0`).
   - Includes `test_audit_logger_and_step2_appends_new_checked_case` verifying `log_audit_event`, `read_recent_audit_events`, and `buoc_2_cap_nhat_va_bao_cao` appending brand-new checked cases (`new_appended_to_master >= 1`), updating matched cases (`matched_updated >= 1`), and recording `audit_log_path`.

2. **QLAHS Main Suite**:
   ```powershell
   python -m unittest tests/test_qlahs_suite.py -v
   ```
   - **Result**: `Ran 54 tests in 49.518s` — **OK** (54 passed, 0 failed, exit code `0`).

### 7.3. Rebuilt Standalone `.exe` Output

Command:
```powershell
pyinstaller --noconfirm "d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec"
```
- **Exit Code**: `0` (Duration: `49s`)
- **Output Path**: `d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`
- **File Size**: `48,929,584` bytes (**46.66 MB**)

---

## 8. `NOTE KIỂM TRA` Preservation, Conditional Real-Time Date Fill, `added_mava_list` Audit Logging & v1.2 EXE Rebuild

### 8.1. Multi-Agent Contributions

| Agent | Role | Key Contributions |
| :--- | :--- | :--- |
| **Agent 1** | Core & Excel COM Specialist | Updated `qlahs_app/hsksdt/excel_enhancer.py` and `qlahs_app/hsksdt/core.py` so `NOTE KIỂM TRA` in File Tổng is 100% preserved (no longer overwritten with `"ĐÃ KIỂM TRA"`), `NOTE NGÀY KIỂM TRA` only auto-fills `today_str` when blank (preserving any explicit date in `df_kt`), and `buoc_1_tong_hop_va_loc` records `"added_mava_list"` in `result_data` (including `single_master` mode) and in the `BUOC_1` Audit Log. |
| **Agent 2** | Desktop UI Audit Specialist | Updated `qlahs_app/hsksdt/dialog.py` (`_on_step1_done`) to log `added_mava_list` in the UI Audit tab. |
| **Agent 3** | Quality Inspector & EXE Builder | Added `test_step2_preserves_note_kiem_tra_and_conditional_date_fill` and `test_buoc_1_returns_and_logs_added_mava_list` in `tests/test_hsksdt_unified.py`, ensured `single_master` mode returns `"added_mava_list": []`, ran all verification suites, and rebuilt `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`. |

### 8.2. Verification Results

1. **Overdue Aggregator & HSKSĐT Unified Tests**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py tests/test_hsksdt_unified.py -v
   ```
   - **Result**: `Ran 15 tests in 26.914s` — **OK** (15 passed, 0 failed, exit code `0`).
   - Verified `NOTE KIỂM TRA` preservation (`"GIỮ NGUYÊN CỘT NÀY"` / `"GHI CHÚ CŨ"`), conditional `NOTE NGÀY KIỂM TRA` fill (auto-fills `today_str` when blank, preserves `"10/12/2026"` when provided), and `added_mava_list` returned and logged in `BUOC_1` Audit Log.

2. **QLAHS Main Suite**:
   ```powershell
   python -m unittest tests/test_qlahs_suite.py -v
   ```
   - **Result**: `Ran 54 tests in 50.453s` — **OK** (54 passed, 0 failed, exit code `0`).

### 8.3. Rebuilt Standalone `.exe` Output

Command:
```powershell
pyinstaller --noconfirm "d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec"
```
- **Exit Code**: `0` (Duration: `6.4s` incremental EXE assembly after stopping running `Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe` processes)
- **Output Path**: `d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`
- **File Size**: `48,929,995` bytes (**46.66 MB**)

---

## 9. Read-Only Lock Safety, Excel Row Change Highlighting, `changes_preview` & v1.2 EXE Rebuild

### 9.1. Multi-Agent Contributions

| Agent | Role | Key Contributions |
| :--- | :--- | :--- |
| **Agent 1** | Excel COM & Lock Safety Specialist | Added `_is_file_locked`, `wb.ReadOnly` detection, `gc.collect()` COM cleanup, cell highlighting (`#E0F2FE` for newly appended `STT` / `MÃ VỤ ÁN` cells, `#DCFCE7` / `#FEE2E2` via `_tint_note_cell` for updated `NOTE LÀM GIÀU DỮ LIỆU`), and `changes_preview` tracking in `qlahs_app/hsksdt/excel_enhancer.py`. |
| **Agent 2** | Desktop UI Change-Tracker Specialist | Wired `changes_preview` into `qlahs_app/hsksdt/core.py` and `qlahs_app/hsksdt/dialog.py` so Step 1 and Step 2 log exact Excel row ranges and changed rows in the UI and Audit tab. |
| **Agent 3** | Quality Inspector & EXE Builder | Added `test_com_update_changes_preview_and_lock_safety` in `tests/test_hsksdt_unified.py` verifying `changes_preview`, `_is_file_locked(copy_path) == False` after COM return, `PermissionError` lock detection, and clean `(False, {"error": ...})` return without spawning Excel; ran all verification suites and rebuilt `dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`. |

### 9.2. Verification Results

1. **Overdue Aggregator & HSKSĐT Unified Tests**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py tests/test_hsksdt_unified.py -v
   ```
   - **Result**: `Ran 16 tests in 30.696s` — **OK** (16 passed, 0 failed, exit code `0`).
   - Verified `test_com_update_changes_preview_and_lock_safety` with real Excel COM (`changes_preview` returned for `CẬP NHẬT` row 2 and `THÊM MỚI` row 3, `_is_file_locked(copy_path) == False` immediately after return, `_is_file_locked` returns `True` on `PermissionError`, and `update_fixed_master_via_com` returns `(False, {"error": ...})` without invoking `win32com.client.DispatchEx`).

2. **QLAHS Main Suite**:
   ```powershell
   python -m unittest tests/test_qlahs_suite.py -v
   ```
   - **Result**: `Ran 54 tests in 60.628s` — **OK** (54 passed, 0 failed, exit code `0`).

### 9.3. Rebuilt Standalone `.exe` Output

Command:
```powershell
pyinstaller --noconfirm "d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.spec"
```
- **Exit Code**: `0` (Duration: `49s`)
- **Output Path**: `d:\KHOA LẬP TRÌNH\Bo_Phan_Mem_Chuan_Hoa_QLAHS_Offline\dist\Phan_Mem_Chuan_Hoa_QLAHS_v1.2.exe`
- **File Size**: `48,954,005` bytes (**46.69 MB**)

---

## 10. Tối ưu Luồng Đồng bộ Excel COM, Hàng đợi Pending Sync & Gọn nhẹ UI HSKSĐT

### 10.1. Đóng góp Đa Tác nhân (3-Agent Orchestration)

| Agent | Vai trò | Đóng góp chính |
| :--- | :--- | :--- |
| **Agent 1** | Core & Excel COM Specialist | Cập nhật `qlahs_app/hsksdt/core.py` (`load_existing_master_df` đọc qua bản sao tạm `tempfile` để không giữ khóa file gốc; `buoc_1_tong_hop_va_loc` & `buoc_2_cap_nhat_va_bao_cao` tự động tạo `output_dir` bằng `os.makedirs(output_dir, exist_ok=True)`; bổ sung hàng đợi `get_pending_sync_path`, `save_pending_sync`, `has_pending_sync`, `clear_pending_sync`, `flush_pending_sync` và `_sync_fixed_master_with_pending_fallback` đặt `pending_sync_saved: True` khi File Tổng bị khóa/Read-Only). Cập nhật `qlahs_app/hsksdt/excel_enhancer.py` thêm `_find_open_workbook(abs_path)` dùng `GetActiveObject("Excel.Application")` để cập nhật trực tiếp workbook đang mở không Read-Only (`synced_via_open_excel: True`, không gọi `Close`/`Quit`), hoặc fallback về `DispatchEx`. |
| **Agent 2** | Desktop UI Specialist | Tinh gọn `qlahs_app/hsksdt/dialog.py`: loại bỏ Tab 4 (`tab_log`, `tree_audit`, `_refresh_audit_table`), giữ lại `txt_log`, đồng thời bổ sung `btn_flush_pending`, `_flush_pending_sync` và `_refresh_pending_sync_button` để đồng bộ lại hàng đợi khi người dùng đóng/mở khóa File Tổng. |
| **Agent 3** | QA & Test Engineer | Bổ sung 4 unit test mới vào `tests/test_hsksdt_unified.py`: `test_load_existing_master_df_uses_temp_copy_without_locking`, `test_buoc_1_creates_nonexistent_output_dir`, `test_pending_sync_queue_on_locked_master_and_flush`, và `test_open_excel_com_attachment_updates_without_closing`; kiểm tra biên dịch `py_compile` và chạy toàn bộ bộ kiểm thử `tests/test_hsksdt_unified.py`. |

### 10.2. Kết quả Kiểm thử

1. **Kiểm tra cú pháp (`py_compile`)**:
   ```powershell
   python -m py_compile qlahs_app\hsksdt\core.py qlahs_app\hsksdt\excel_enhancer.py qlahs_app\hsksdt\dialog.py tests\test_hsksdt_unified.py
   ```
   - **Kết quả**: Exit code `0` (cả 4 tệp biên dịch sạch, không lỗi cú pháp).

2. **Bộ kiểm thử `tests/test_hsksdt_unified.py` (trong Sandbox)**:
   ```powershell
   python -m unittest tests/test_hsksdt_unified.py -v
   ```
   - **Kết quả**: `Ran 13 tests in 77.547s` — `11/13` đạt (bao gồm toàn bộ 4 unit test mới), `2/13` thất bại do giới hạn Sandbox không cho phép khởi tạo Excel COM (`Access is denied`: `test_buoc_2_cap_nhat_va_bao_cao_end_to_end` và `test_com_update_changes_preview_and_lock_safety`).

3. **Bộ kiểm thử `tests/test_hsksdt_unified.py` (ngoài Sandbox — Excel COM thực tế)**:
   ```powershell
   python -m unittest tests/test_hsksdt_unified.py -v
   ```
   - **Kết quả**: `Ran 13 tests in 32.142s` — **OK** (`13/13` đạt, `0` lỗi, exit code `0`).

---

## 11. Khắc phục Lệch Ngày qua Excel COM & Đồng bộ Tổng Đã Kiểm Tra trên Poster HSKSĐT

### 11.1. Nguyên nhân gốc rễ (Root Causes)
1. **Lệch ngày -1 ngày khi ghi qua Excel COM (`qlahs_app/hsksdt/excel_enhancer.py`)**: `_to_excel_value(..., is_date_col=True)` trước đây trả về đối tượng `datetime` naive của Python; khi truyền qua `pywin32` COM sang Excel, giá trị bị chuyển đổi múi giờ/UTC dẫn đến lùi 1 ngày (ví dụ `16/12/2026` bị ghi thành `15/12/2026`).
2. **Sai lệch dòng `TỔNG CỘNG` trên Poster (`qlahs_app/hsksdt/core.py`, `qlahs_app/hsksdt/poster_generator.py`)**: Dòng `TỔNG CỘNG` của bảng Poster dùng `total_checked` (tổng số vụ đã kiểm tra trên toàn bộ các đơn vị, bao gồm cả đơn vị không có lỗi) thay vì tổng cột `checked` của các đơn vị thực tế hiển thị trong `unit_rows`, khiến người xem cộng từng dòng thấy không khớp với `TỔNG CỘNG`.

### 11.2. Đóng góp Đa Tác nhân (3-Agent Orchestration)

| Agent | Vai trò | Đóng góp chính |
| :--- | :--- | :--- |
| **Agent 1** | Excel COM Date Fix Specialist | Sửa `qlahs_app/hsksdt/excel_enhancer.py`: `_to_excel_value(..., is_date_col=True)` trả về chuỗi ISO `"YYYY-MM-DD"` thay vì `datetime` naive, và `update_fixed_master_via_com` thiết lập `NumberFormat = "dd/mm/yyyy"` cho các ô ngày. |
| **Agent 2** | Poster & Core Aggregation Specialist | Sửa `qlahs_app/hsksdt/core.py` & `qlahs_app/hsksdt/poster_generator.py`: Dòng `TỔNG CỘNG` trên Poster và `total_checked` trong `unit_rows` luôn bằng tổng `checked` của các đơn vị được hiển thị trong `unit_rows` (kể cả khi `total_kt` trên toàn bộ đơn vị không lỗi lớn hơn). |
| **Agent 3** | QA & Test Engineer | Bổ sung 2 unit test vào `tests/test_hsksdt_unified.py`: `test_com_date_not_shifted_by_timezone` (kiểm chứng `_to_excel_value("16/12/2026", is_date_col=True) == "2026-12-16"` và ghi/đọc lại qua Excel COM thực tế + `openpyxl` ra đúng `2026-12-16`, không bị lệch thành `2026-12-15`) và `test_poster_total_checked_matches_unit_rows_sum` (mock `_find_headless_browser` & `subprocess.run` để kiểm chứng HTML Poster sinh dòng `TỔNG CỘNG` với `checked = 15` bằng tổng `10 + 5` của `unit_rows`, dù truyền `total_checked=50`). |

### 11.3. Kết quả Kiểm thử

1. **Kiểm tra cú pháp (`py_compile`)**:
   ```powershell
   python -m py_compile d:\THF\qlahs_app\hsksdt\excel_enhancer.py d:\THF\qlahs_app\hsksdt\core.py d:\THF\qlahs_app\hsksdt\poster_generator.py d:\THF\tests\test_hsksdt_unified.py
   ```
   - **Kết quả**: Exit code `0` (cả 4 tệp biên dịch sạch, không lỗi cú pháp).

2. **Bộ kiểm thử `tests/test_hsksdt_unified.py` (trong Sandbox)**:
   ```powershell
   python -m unittest tests/test_hsksdt_unified.py -v
   ```
   - **Kết quả**: `Ran 15 tests in 79.322s` — `12/15` đạt (bao gồm `test_poster_total_checked_matches_unit_rows_sum`), `3/15` thất bại do giới hạn Sandbox chặn Excel COM (`Access is denied` / thiếu sheet COM: `test_buoc_2_cap_nhat_va_bao_cao_end_to_end`, `test_com_date_not_shifted_by_timezone`, `test_com_update_changes_preview_and_lock_safety`).

3. **Bộ kiểm thử `tests/test_hsksdt_unified.py` (ngoài Sandbox — Excel COM thực tế)**:
   ```powershell
   python -m unittest tests/test_hsksdt_unified.py -v
   ```
   - **Kết quả**: `Ran 15 tests in 45.106s` — **OK** (`15/15` đạt, `0` lỗi, exit code `0`).

---

## 12. Thiết kế lại Giao diện Đỏ - Vàng cho `qlahs_app/overdue_ui.py` & Kiểm tra Chất lượng (Phase 3)

### 12.1. Tóm tắt Thay đổi Giao diện (`qlahs_app/overdue_ui.py`)
- **Bảng màu Đỏ - Vàng đồng bộ VKS (`LoadingDialog` & `OverdueSummaryDialog`)**:
  - Header Đỏ thẫm (`#8B0000`) kết hợp thanh nhấn Vàng (`#F59E0B`, 3px) và huy hiệu VKS Đỏ - Vàng trên `LoadingDialog`.
  - Nền cửa sổ kem ấm (`#FFFBEB`), các thẻ nội dung (`card_bg = "#FFFDF7"`) viền Vàng nhạt (`#FDE68A`), ô nhập liệu viền nhấn `#D97706`, nút phụ nền `#FEF3C7` chữ `#78350F`, và nút chính sử dụng tông Đỏ (`#8B0000` / `#991B1B`).
  - Giữ nguyên toàn bộ luồng nghiệp vụ và các hàm xử lý của `OverdueSummaryDialog` (Tổng hợp danh sách quá hạn & Đối chiếu giải trình).

### 12.2. Kết quả Kiểm thử & Kiểm tra Chất lượng
1. **Unit Tests (`tests/test_overdue_aggregator.py`)**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py -v
   ```
   - **Kết quả**: `Ran 20 tests in 3.796s` — **OK (skipped=1)** (`19` đạt, `0` lỗi, `1` bỏ qua: `test_full_pipeline_on_sample_zip` do `'Không có file zip mẫu DATA_14122026_8H45.zip'`; exit code `0`).
   - Bao gồm `test_overdue_summary_dialog_smoke_and_corrupted_prefs_fallback` đạt.

2. **Kiểm tra biên dịch cú pháp (`py_compile`)**:
   ```powershell
   python -m py_compile qlahs_app/overdue_ui.py qlahs_app/ui.py run_tong_hop_qua_han.py Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py
   ```
   - **Kết quả**: Exit code `0` (cả 4 tệp biên dịch sạch, không lỗi cú pháp).

3. **Kiểm tra Import Entrypoint Desktop**:
   ```powershell
   python -c "import Phan_Mem_Chuan_Hoa_QLAHS_Desktop; print('DESKTOP_IMPORT_OK')"
   ```
   - **Kết quả**: `DESKTOP_IMPORT_OK` (exit code `0`).

4. **Tkinter Smoke Test trên `OverdueSummaryDialog`**:
   ```powershell
   python -c "import tkinter as tk; from qlahs_app.overdue_ui import OverdueSummaryDialog; root = tk.Tk(); root.withdraw(); dlg = OverdueSummaryDialog(root); dlg.update_idletasks(); print('TITLE:', dlg.title()); print('GEOMETRY:', dlg.geometry()); dlg.destroy(); root.destroy(); print('TK_SMOKE_OK')"
   ```
   - **Kết quả**: `TITLE: ⏱️ Tổng Hợp Danh Sách Quá Hạn & Đối Chiếu Giải Trình (DATA TỔNG)`, `GEOMETRY: 1x1+0+0`, `TK_SMOKE_OK` (exit code `0`).

---

## 13. Hợp nhất Luồng A (Stream A) & Đồng bộ Giao diện Đỏ - Vàng cho `qlahs_app/ui.py` (Phase 3)

### 13.1. Tóm tắt Hợp nhất & Đồng bộ Giao diện
- **Hợp nhất công cụ nghiệp vụ & đồng bộ bảng màu Đỏ - Vàng VKS trên `qlahs_app/ui.py`**:
  - Đồng bộ giao diện Đỏ - Vàng (`QLAHSApp`, `AnalysisAndSummaryDialog`, `_open_load_hub`, `_open_export_hub`, `SettingsDialog`) với phong cách Đỏ thẫm - Vàng kim của VKSND TP.HCM.
  - Luồng B (`qlahs_app/overdue_ui.py`, `qlahs_app/hsksdt/*`) không bị tác động bởi các chỉnh sửa của Luồng A (theo `git status -s`).

### 13.2. Kết quả Kiểm thử & Kiểm tra Chất lượng (Thực tế Quan sát)
1. **Kiểm tra trạng thái Git (`git status -s`)**:
   - Xác nhận `qlahs_app/ui.py` được chỉnh sửa (` M qlahs_app/ui.py`), các tệp của Luồng B (`AM qlahs_app/overdue_ui.py`, ` M qlahs_app/hsksdt/core.py`, ` M qlahs_app/hsksdt/dialog.py`, ` M qlahs_app/hsksdt/excel_enhancer.py`, ` M qlahs_app/hsksdt/poster_generator.py`) giữ nguyên trạng thái trước đó, không bị chỉnh sửa thêm bởi Luồng A.

2. **Bộ kiểm thử `tests/test_qlahs_suite.py`**:
   ```powershell
   python -m unittest tests/test_qlahs_suite.py
   ```
   - **Kết quả**: `Ran 54 tests in 283.964s` — `FAILED (failures=2)` (`52` đạt, `2` thất bại, exit code `1`):
     - `test_all_pivot_tables_sorted_descending_by_total` (`tests/test_qlahs_suite.py:1468`): `AssertionError: '50.0%' != '3'`.
     - `test_filter_records_by_preset_canh_bao_and_can_bo_sung_ngay` (`tests/test_qlahs_suite.py:964`): `AssertionError: Lists differ: ['TB_04', 'TB_05', 'TB_06'] != ['TB_04', 'TB_05']`.

3. **Bộ kiểm thử `tests/test_overdue_aggregator.py`**:
   ```powershell
   python -m unittest tests/test_overdue_aggregator.py
   ```
   - **Kết quả**: `Ran 20 tests in 3.590s` — **OK (skipped=1)** (`19` đạt, `0` thất bại, `1` bỏ qua; exit code `0`).

4. **Bộ kiểm thử `tests/test_hsksdt_unified.py` (trong Sandbox)**:
   ```powershell
   python -m unittest tests/test_hsksdt_unified.py
   ```
   - **Kết quả**: `Ran 15 tests in 77.949s` — `FAILED (failures=3)` (`12` đạt, `3` thất bại do giới hạn Sandbox chặn Excel COM `Access is denied` / thiếu sheet `'PV LẤY TT PT'`: `test_buoc_2_cap_nhat_va_bao_cao_end_to_end`, `test_com_date_not_shifted_by_timezone`, `test_com_update_changes_preview_and_lock_safety`; exit code `1`).

5. **Kiểm tra biên dịch cú pháp (`py_compile`)**:
   ```powershell
   python -m py_compile qlahs_app/ui.py qlahs_app/overdue_ui.py Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py run_tong_hop_qua_han.py
   ```
   - **Kết quả**: Exit code `0` (cả 4 tệp biên dịch sạch, không lỗi cú pháp).

6. **Tkinter Smoke Test toàn diện**:
   - Khởi tạo và hủy sạch sẽ lần lượt `QLAHSApp`, `AnalysisAndSummaryDialog(app, app=app)`, `_open_load_hub()`, `_open_export_hub()`, `SettingsDialog(app, config={}, on_save_cb=None)` và `OverdueSummaryDialog(app)`.
   - **Kết quả**: `TK_SMOKE_ALL_OK` (exit code `0`).

---

## 14. Tách Module Âm thanh (`qlahs_app/sound_fx.py`), Nút Loa Kiểm thử & Âm báo Hoàn tất (Phase 3)

### 14.1. Tóm tắt Thay đổi
- **Module âm thanh dùng chung (`qlahs_app/sound_fx.py`)**:
  - Cung cấp `play_startup_sound(force: bool = False)` (và alias `play_completion_sound = play_startup_sound`) phát âm báo 5 nốt theo phong cách Windows XP bất đồng bộ trên daemon thread qua `winsound.PlaySound`.
  - Hỗ trợ tệp `startup.wav` tùy chỉnh (nếu tồn tại qua `get_resource_path("startup.wav")`), hoặc tự tổng hợp PCM mono 16-bit 22050 Hz và lưu cache vào tệp tạm `qlahs_xp_startup.wav` bằng thao tác ghi nguyên tử (`os.replace`).
  - Bảo vệ luồng với `_play_lock` và `_wav_cache_lock`, cơ chế chống dội (`_DEBOUNCE_SECONDS = 0.5`, bỏ qua khi `force=True`), tự động tắt tiếng khi `QLAHS_SILENT=1`, và nuốt ngoại lệ trong worker để không ảnh hưởng luồng giao diện.
- **Nút Loa cạnh nút Cài Đặt (`qlahs_app/ui.py`)**:
  - Bổ sung `self.btn_sound_test` (nút `🔊`) đặt cạnh nút `⚙️  Cài Đặt Quy Tắc` trong `sys_row`, gọi `play_startup_sound(force=True)` khi nhấn; đồng thời giữ `_play_xp_startup_sound = play_startup_sound`.
- **Âm báo hoàn tất tác vụ**:
  - **`qlahs_app/overdue_ui.py` (`OverdueSummaryDialog`)**: gọi `play_startup_sound()` khi hoàn tất tổng hợp (`_on_done`), xuất Excel/Poster toàn bộ (`_on_exported`) và xuất riêng từng đơn vị/KSV (`_on_unit_exported`).
  - **`qlahs_app/hsksdt/dialog.py`**: gọi `play_startup_sound()` khi hoàn tất thành công Bước 1 (`_on_step1_done`), Bước 2 (`_on_step2_done`) và xuất lại Poster (`_on_reexport_done`).

### 14.2. Kết quả Kiểm thử & Kiểm tra Chất lượng (Thực tế Quan sát)
1. **Unit Tests (`tests/test_sound_fx.py`)**:
   ```powershell
   python -m unittest tests/test_sound_fx.py -v
   ```
   - **Kết quả**: `Ran 7 tests in 0.341s` — **OK** (`7` đạt, `0` thất bại, exit code `0`).

2. **Unit Tests (`tests/test_overdue_aggregator.py` với `QLAHS_SILENT=1`)**:
   ```powershell
   $env:QLAHS_SILENT="1"; python -m unittest tests/test_overdue_aggregator.py
   ```
   - **Kết quả**: `Ran 20 tests in 7.277s` — **OK (skipped=1)** (`19` đạt, `0` thất bại, `1` bỏ qua; exit code `0`).

3. **Kiểm tra biên dịch cú pháp (`py_compile`)**:
   ```powershell
   python -m py_compile qlahs_app/sound_fx.py qlahs_app/ui.py qlahs_app/overdue_ui.py qlahs_app/hsksdt/dialog.py
   ```
   - **Kết quả**: Exit code `0` (cả 4 tệp biên dịch sạch, không lỗi cú pháp).

4. **Tkinter Smoke Test cho nút Loa `btn_sound_test`**:
   - Khởi tạo `QLAHSApp`, kiểm tra `hasattr(app, "btn_sound_test")`, mock `winsound.PlaySound`, gọi `app.btn_sound_test.invoke()`, và hủy `app.destroy()`.
   - **Kết quả**: `HAS_BTN_SOUND_TEST: True`, `PLAYSOUND_CALLED: True CALL_COUNT: 1`, `TK_SOUND_SMOKE_OK` (exit code `0`).



---

## 15. Tách Nhánh Độc Lập `module/tong-hop-qua-han`, Đồng Bộ `THFILE-LastVersion` & Sửa Lỗi Lọc `can_bo_sung_ngay`

### 15.1. Tóm tắt Thay đổi
- **Nhánh độc lập `origin/module/tong-hop-qua-han` (`0914e5c`)**:
  - Đóng gói riêng module Tổng hợp quá hạn gồm 14 tệp (`qlahs_app/overdue_aggregator.py`, `qlahs_app/overdue_ui.py`, `qlahs_app/ui.py` shim, `run_tong_hop_qua_han.py`, `tests/test_overdue_aggregator.py`, tài liệu & assets liên quan) lên nhánh orphan riêng để các dự án khác clone về chỉnh sửa độc lập.
  - Kiểm thử trên nhánh: `python -m unittest tests/test_overdue_aggregator.py` -> `Ran 20 tests in 13.819s` (**OK**).
- **Đồng bộ `main` theo `THFILE-LastVersion` (`fe981b6`)**:
  - Sao lưu trạng thái làm việc trước đó vào `git stash` (`backup-before-lastversion-fe981b6`) và fast-forward `main` từ `7ae8edc` lên `fe981b6`.
- **Sửa lỗi hồi quy lọc `can_bo_sung_ngay` (`qlahs_app/exporters.py`)**:
  - Bổ sung điều kiện `and "trong thời hiệu" not in combined_low` vào `has_no_th_date` trong `filter_records_by_preset` để không gộp nhầm hồ sơ đang `"Trong thời hiệu"` vào nhóm thiếu ngày thời hiệu (`TB_06` trong `test_filter_records_by_preset_canh_bao_and_can_bo_sung_ngay`).

### 15.2. Kết quả Kiểm thử Toàn bộ
```powershell
python -m unittest discover -s tests -p "test_*.py"
```
- **Kết quả**: `Ran 96 tests in 86.603s` — **OK** (96/96 đạt, exit code `0`).

---

## 16. Sửa Nhận Diện Copy Tay Đa Dòng, Mở Rộng 14 Cột Mới (Gói 3) & Round-Trip 44 Cột

### 16.1. Tóm tắt Thay đổi
- **Sửa phân loại `CASE` vs `CASE_REPORT` (`qlahs_app/parsers.py`)**:
  - Bổ sung `has_multiline_case_signals` (`"thông tin thụ lý"`, `"số thụ lý:"`, `"ngày thụ lý:"`, `"đơn vị vks thụ lý:"`, `"quyết định tạm đình chỉ"`, `"quyết định đình chỉ"`) để ngăn `is_case_report` nhận nhầm các file copy tay đa dòng (có `"trạng thái biểu mẫu"`, `"trạng thái vụ án"`, `"lưu hành nội bộ"` nhưng không có `"cán bộ thụ lý"`).
  - Không làm ảnh hưởng các báo cáo phẳng 8 cột (`Danh_sách_hồ_sơ_vụ_án_hình_sự_16122026.xlsx`, `Danh sách hồ sơ vụ án hình sự_23122026.xlsx`).
- **Mở rộng schema vụ án từ 30 → 44 cột (`qlahs_app/normalizers.py`, `qlahs_app/parsers.py`, `qlahs_app/exporters.py`)**:
  - Bổ sung 14 cột phát sinh mới (append sau `ten_don_vi_moi_nhat`):
    - Nhóm A (4 cột): `so_qd_tdc_dc`, `ngay_qd_tdc_dc`, `co_quan_qd_tdc_dc`, `thoi_diem_xay_ra`
    - Nhóm B (4 cột): `so_cao_trang`, `ngay_cao_trang`, `don_vi_cao_trang`, `ngay_chuyen_toa`
    - Nhóm C (6 cột): `so_bi_can_da_phe_chuan`, `so_bi_can_tam_dinh_chi`, `so_bi_can_dinh_chi`, `so_bi_can_tam_giam`, `so_bi_can_duoi_18`, `so_bi_can_phap_nhan`
  - Chuẩn hóa nhãn `Bị can/bị cáo đầu vụ:` và `Tổng bị can/bị cáo khởi tố:`.
  - Mở rộng sheet `Danh_Sach_Hop_Nhat_Chuan_Hoa` (`A`–`AR`, 10 nhóm màu, `auto_filter` động) và **giữ nguyên 100%** sheet `Danh_Sach_Gui_Don_Vi` (8 cột).
- **Hỗ trợ đọc ngược (round-trip) file 44 cột (`qlahs_app/parsers.py`)**:
  - Ánh xạ đủ 14 cột mới trong `parse_standardized_case_rows` và chặn nhánh `"số qđ"`/`"ngày qđ"` của khởi tố không bắt nhầm `"số qđ tđc / đc"` / `"ngày qđ tđc / đc"`.
  - Định dạng `DD/MM/YYYY` cho 4 cột ngày mới (`ngay_qd_tdc_dc`, `thoi_diem_xay_ra`, `ngay_cao_trang`, `ngay_chuyen_toa`).
- **Unit tests (`tests/test_qlahs_suite.py`)**:
  - Thêm `test_detect_multiline_copy_tay_with_form_status_and_repeated_headers`, `test_detect_flat_case_report_not_hijacked_by_qd_khoi_to_label`, và `test_round_trip_standardized_44_col_case_rows`.

### 16.2. Kết quả Kiểm chứng
- **Hợp nhất thực tế (`D:\như`)**:
  - `như 23122026.xlsx`: `CASE`, **283/283** vụ.
  - `như 23122026 tđc đc'.xlsx`: `CASE`, **135/135** vụ (`134` TĐC + `1` ĐC).
  - `Danh sách hồ sơ vụ án hình sự_23122026.xlsx`: `CASE_REPORT`, **8/8** vụ.
  - Round-trip `Ket_Qua_Ra_Soat_Doi_Chieu_QLAHS_23122026_14h34.xlsx`: **284/284** vụ, bảo toàn cả `so_qd_khoi_to`/`ngay_qd_khoi_to` (**256/256**) và đủ 14/14 cột mới.
- **Kiểm thử hồi quy các file ngày 16/12 & thư mục con**: 7/7 file đọc sạch, không phát sinh lỗi (`COPY_TAY.xlsx`: `457`, `Danh_sách_hồ_sơ_vụ_án_hình_sự_16122026.xlsx`: `460`, `16h10.xlsx`: `460`, `16h06.xlsx`: `456`).
- **Kiểm thử tự động toàn bộ**:
  ```powershell
  python -m unittest discover -s tests -p "test_*.py"
  ```
  - **Kết quả**: `Ran 99 tests in 90.346s` — **OK** (99/99 đạt, exit code `0`).

---

## 17. Bồi Đắp Số/Ngày/Cơ Quan TĐC–ĐC Từ Sổ Tổng Hợp Cũ (Streaming Offline)

### 17.1. Tóm tắt Thay đổi
- **Module mới (`qlahs_app/tdc_lookup.py`)**:
  - `load_tdc_lookup_from_tong_hop(...)`: đọc streaming `read_only=True, data_only=True` các file nặng (vd `Tong_hop_Vu_an.xlsx`, ~77.3 MB, `76,313` × `264`), tự ánh xạ 3 cột mã vụ án (`Mã vụ án PM`, `Mã vụ án file QLA`, `MÃ LÀM BÁO CÁO > MÃ VA PM`), ưu tiên `CQĐT` (dự phòng `VKS` khi CQĐT trống), chọn ngày QĐ mới nhất khi trùng mã; không in/log nội dung hồ sơ.
  - `enrich_cases_tdc_from_lookup(...)`: chỉ điền vào ô đang trống (`overwrite=False`) cho `so_qd_tdc_dc`, `ngay_qd_tdc_dc`, `co_quan_qd_tdc_dc` và trả thống kê đếm.
- **Giao diện (`qlahs_app/ui.py`)**:
  - Bổ sung nút **`📋  Bồi Đắp TĐC/ĐC`** ngay dưới `Hồ Sơ KS Điện Tử` (nhóm `CHUYÊN ĐỀ ĐỘC LẬP`), chạy nền có thanh tiến trình offline 100%, cập nhật trực tiếp vào bảng đang mở.
- **Kiểm thử (`tests/test_tdc_lookup.py`)**:
  - Unit test dùng 100% dữ liệu giả lập kiểm chứng 3 cột khóa, ưu tiên `CQĐT` → dự phòng `VKS`, chọn ngày mới nhất, và chỉ điền ô đang trống.

### 17.2. Kết quả Kiểm thử
- `py_compile`: Sạch không lỗi cú pháp.
- `python -m unittest discover -s tests -p "test_*.py"`: **`Ran 100 tests in 92.532s` — OK** (exit code `0`).
