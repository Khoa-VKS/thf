# -*- coding: utf-8 -*-
"""
Excel COM & Dynamic Sheet Enhancer for VKSND TP.HCM Electronic Case Monitoring:
1. Safe non-destructive update of a user's Fixed Master Excel file via Excel COM
   (auto-backup first, append new rows / update check columns into DATA Table,
   call RefreshAll() + Calculate() so all PivotTables & formulas sync automatically).
2. Native Excel Table (TableDATA) + Native PivotTables (BẢNG THEO DÕI, PV LẤY TT PT)
   + Dynamic Formula Sheet (PHÂN TÍCH with 22 fixed units & 3 ratios) on new outputs.
"""

import gc
import os
import re
import shutil
import unicodedata
from datetime import datetime

FIXED_22_UNITS = [
    "PHÒNG 1", "PHÒNG 2", "PHÒNG 3",
    "KHU VỰC 1", "KHU VỰC 2", "KHU VỰC 3", "KHU VỰC 4", "KHU VỰC 5",
    "KHU VỰC 6", "KHU VỰC 7", "KHU VỰC 8", "KHU VỰC 9", "KHU VỰC 10",
    "KHU VỰC 11", "KHU VỰC 12", "KHU VỰC 13", "KHU VỰC 14", "KHU VỰC 15",
    "KHU VỰC 16", "KHU VỰC 17", "KHU VỰC 18", "KHU VỰC 19",
]


def _norm(val):
    if val is None:
        return ""
    s = unicodedata.normalize("NFD", str(val))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.replace("Đ", "D").replace("đ", "d").upper().strip()


def _compound_key(don_vi, ma_va):
    return f"{_norm(don_vi)}___{_norm(ma_va)}"


def _is_file_locked(file_path):
    """Check if a file is currently locked by another process (e.g., open in Excel)."""
    if not file_path or not os.path.exists(file_path):
        return False
    try:
        with open(file_path, "r+b"):
            return False
    except (PermissionError, OSError):
        return True


def _find_open_workbook(abs_path):
    """Check if abs_path is already open in any active Excel instance via Windows ROT. Returns (excel, wb) or (None, None)."""
    target = os.path.normcase(os.path.abspath(abs_path))
    try:
        import pythoncom
        import win32com.client as win32

        rot = pythoncom.GetRunningObjectTable()
        ctx = pythoncom.CreateBindCtx(0)
        for mk in rot:
            try:
                disp_name = mk.GetDisplayName(ctx, None)
            except Exception:
                continue
            if not disp_name:
                continue
            try:
                if os.path.normcase(os.path.abspath(disp_name)) == target:
                    obj = rot.GetObject(mk)
                    wb = win32.Dispatch(obj.QueryInterface(pythoncom.IID_IDispatch))
                    excel = wb.Application
                    return excel, wb
            except Exception:
                continue
    except Exception:
        pass

    try:
        import win32com.client as win32

        excel = win32.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            try:
                wb_full = getattr(wb, "FullName", None) or getattr(wb, "Path", "")
                if wb_full and os.path.normcase(os.path.abspath(wb_full)) == target:
                    return excel, wb
            except Exception:
                continue
    except Exception:
        pass
    return None, None


def _tint_note_cell(cell, val):
    """Highlight NOTE LÀM GIÀU DỮ LIỆU cell: light green if ĐÃ ĐÍNH KÈM / TẠM ỔN, light red otherwise."""
    norm_val = _norm(val)
    if "DA DINH KEM" in norm_val or "TAM ON" in norm_val:
        cell.Interior.Color = 0xE7FCDC  # #DCFCE7 (BGR)
    else:
        cell.Interior.Color = 0xE2E2FE  # #FEE2E2 (BGR)


def _backup_fixed_file(file_path):
    """Create timestamped backup in Backup/ next to the Fixed Master file."""
    if not file_path or not os.path.exists(file_path):
        return None
    parent = os.path.dirname(os.path.abspath(file_path))
    backup_dir = os.path.join(parent, "Backup")
    os.makedirs(backup_dir, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(file_path))
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(backup_dir, f"{stem}_{ts}{ext}")
    shutil.copy2(file_path, dst)
    return dst


def _col_letter(idx_1based):
    res = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _to_excel_value(val, is_date_col=False):
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat", "null", ""):
        return ""
    if is_date_col:
        if hasattr(val, "strftime"):
            return val.strftime("%Y-%m-%d")
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                return datetime.strptime(s[:10], fmt).strftime("%Y-%m-%d")
            except Exception:
                pass
    return val


def _add_phan_tich_sheet_com(wb, ws_data_name="DATA", table_name="TableDATA", has_ra_c2=False):
    """
    Create or rebuild 'PHÂN TÍCH' sheet with 22 fixed units, top filter controls,
    and dynamic COUNTIFS formulas pointing directly to the DATA Excel Table.
    """
    # Delete existing PHÂN TÍCH if present
    for s in list(wb.Sheets):
        if s.Name == "PHÂN TÍCH":
            s.Delete()
            break

    ws_pt = wb.Sheets.Add(After=wb.Sheets(wb.Sheets.Count))
    ws_pt.Name = "PHÂN TÍCH"

    # Top filter control bar (Rows 1-2)
    ws_pt.Cells(1, 1).Value = "BỘ LỌC ĐỘNG:"
    ws_pt.Cells(1, 1).Font.Bold = True
    ws_pt.Cells(1, 2).Value = "NGÀY KIỂM TRA:"
    ws_pt.Cells(1, 3).Value = "(Tất cả)"  # C1: filter date or "(Tất cả)"
    ws_pt.Cells(1, 3).Interior.Color = 0xD9F2FF
    ws_pt.Cells(1, 3).Font.Bold = True

    ws_pt.Cells(1, 4).Value = "LOẠI TRỪ NOTE:"
    ws_pt.Cells(1, 5).Value = "*XÓA*"    # E1: exclude pattern
    ws_pt.Cells(1, 5).Interior.Color = 0xFFE6E6

    ws_pt.Cells(1, 6).Value = "LỌC RÀ C2:"
    ws_pt.Cells(1, 7).Value = "(Tất cả)"  # G1
    ws_pt.Cells(1, 7).Interior.Color = 0xD9F2FF

    # Header Row (Row 4)
    headers = [
        "STT CỐ ĐỊNH", "ĐƠN VỊ", "LỖI", "TẠM ỔN", "TỔNG ĐÃ KIỂM TRA",
        "TỔNG SỐ ÁN THỤ LÝ MỚI", "TỶ LỆ LỖI TRÊN TỔNG SỐ ĐÃ KIỂM TRA",
        "TỶ LỆ LỖI TRÊN TỔNG SỐ ÁN THỤ LÝ", "TỶ LỆ SỐ ÁN ĐÃ KIỂM TRA"
    ]
    for c_i, h in enumerate(headers, 1):
        cell = ws_pt.Cells(4, c_i)
        cell.Value = h
        cell.Font.Name = "Segoe UI"
        cell.Font.Size = 10
        cell.Font.Bold = True
        cell.Font.Color = 0xFFFFFF
        cell.Interior.Color = 0x826015  # #156082 BGR
        cell.HorizontalAlignment = -4108
        cell.VerticalAlignment = -4108
        cell.WrapText = True
    ws_pt.Rows(4).RowHeight = 32

    # Build dynamic COUNTIFS referencing TableDATA structured columns
    # Note: Excel COM uses English function names when using .Formula
    tbl = table_name
    date_cond_part = f', IF($C$1="(Tất cả)", "*", $C$1)'
    # If filter is "(Tất cả)", we shouldn't filter out blank NOTE NGÀY KIỂM TRA for total cases!
    # So we use IF($C$1="(Tất cả)", COUNTIFS(...), COUNTIFS(..., Table[NOTE NGÀY KIỂM TRA], $C$1))
    excl_expr = f'{tbl}[NOTE], "<>"&$E$1, {tbl}[NOTE], "<>*KHÔNG TÍNH*"'
    c2_cond_part = f', {tbl}[rà với c2], $G$1' if has_ra_c2 else ""

    for idx, unit_name in enumerate(FIXED_22_UNITS, 1):
        r = 4 + idx
        ws_pt.Cells(r, 1).Value = idx
        ws_pt.Cells(r, 1).HorizontalAlignment = -4108
        ws_pt.Cells(r, 2).Value = unit_name
        ws_pt.Cells(r, 2).Font.Bold = True

        # Col C (3): LỖI = checked (non-empty NOTE LÀM GIÀU DỮ LIỆU) AND NOT ĐÃ ĐÍNH KÈM AND NOT TẠM ỔN AND NOT excluded
        loi_all = (
            f'COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, '
            f'{tbl}[NOTE LÀM GIÀU DỮ LIỆU], "<>", '
            f'{tbl}[NOTE LÀM GIÀU DỮ LIỆU], "<>*ĐÃ ĐÍNH KÈM*", '
            f'{tbl}[NOTE LÀM GIÀU DỮ LIỆU], "<>*TẠM ỔN*", '
            f'{excl_expr})'
        )
        loi_date = (
            f'COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, '
            f'{tbl}[NOTE LÀM GIÀU DỮ LIỆU], "<>", '
            f'{tbl}[NOTE LÀM GIÀU DỮ LIỆU], "<>*ĐÃ ĐÍNH KÈM*", '
            f'{tbl}[NOTE LÀM GIÀU DỮ LIỆU], "<>*TẠM ỔN*", '
            f'{tbl}[NOTE NGÀY KIỂM TRA], $C$1, '
            f'{excl_expr})'
        )
        ws_pt.Cells(r, 3).Formula = f'=IF($C$1="(Tất cả)", {loi_all}, {loi_date})'
        ws_pt.Cells(r, 3).NumberFormat = "#,##0"

        # Col D (4): TẠM ỔN / ĐÃ ĐÍNH KÈM
        ok_all = (
            f'(COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {tbl}[NOTE LÀM GIÀU DỮ LIỆU], "*ĐÃ ĐÍNH KÈM*", {excl_expr}) + '
            f'COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {tbl}[NOTE LÀM GIÀU DỮ LIỆU], "*TẠM ỔN*", {excl_expr}))'
        )
        ok_date = (
            f'(COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {tbl}[NOTE LÀM GIÀU DỮ LIỆU], "*ĐÃ ĐÍNH KÈM*", {tbl}[NOTE NGÀY KIỂM TRA], $C$1, {excl_expr}) + '
            f'COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {tbl}[NOTE LÀM GIÀU DỮ LIỆU], "*TẠM ỔN*", {tbl}[NOTE NGÀY KIỂM TRA], $C$1, {excl_expr}))'
        )
        ws_pt.Cells(r, 4).Formula = f'=IF($C$1="(Tất cả)", {ok_all}, {ok_date})'
        ws_pt.Cells(r, 4).NumberFormat = "#,##0"

        # Col E (5): TỔNG ĐÃ KIỂM TRA = C + D
        ws_pt.Cells(r, 5).Formula = f'=C{r}+D{r}'
        ws_pt.Cells(r, 5).NumberFormat = "#,##0"

        # Col F (6): TỔNG SỐ ÁN THỤ LÝ MỚI (all non-excluded cases for unit)
        if has_ra_c2:
            tot_expr = (
                f'IF($G$1="(Tất cả)", '
                f'COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {excl_expr}), '
                f'COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {excl_expr}{c2_cond_part}))'
            )
            ws_pt.Cells(r, 6).Formula = f'={tot_expr}'
        else:
            ws_pt.Cells(r, 6).Formula = f'=COUNTIFS({tbl}[ĐƠN VỊ], $B{r}, {excl_expr})'
        ws_pt.Cells(r, 6).NumberFormat = "#,##0"

        # Col G (7): TỶ LỆ LỖI / TỔNG ĐÃ KIỂM TRA
        ws_pt.Cells(r, 7).Formula = f'=IFERROR(C{r}/E{r}, 0)'
        ws_pt.Cells(r, 7).NumberFormat = "0.0%"

        # Col H (8): TỶ LỆ LỖI / TỔNG ÁN THỤ LÝ
        ws_pt.Cells(r, 8).Formula = f'=IFERROR(C{r}/F{r}, 0)'
        ws_pt.Cells(r, 8).NumberFormat = "0.0%"

        # Col I (9): TỶ LỆ SỐ ÁN ĐÃ KIỂM TRA
        ws_pt.Cells(r, 9).Formula = f'=IFERROR(E{r}/F{r}, 0)'
        ws_pt.Cells(r, 9).NumberFormat = "0.0%"

    # Total row (Row 27)
    r_tot = 4 + len(FIXED_22_UNITS) + 1
    ws_pt.Cells(r_tot, 2).Value = "TỔNG CỘNG"
    ws_pt.Cells(r_tot, 2).Font.Bold = True
    for c_i in (3, 4, 5, 6):
        col_l = _col_letter(c_i)
        ws_pt.Cells(r_tot, c_i).Formula = f'=SUM({col_l}5:{col_l}{r_tot - 1})'
        ws_pt.Cells(r_tot, c_i).Font.Bold = True
        ws_pt.Cells(r_tot, c_i).NumberFormat = "#,##0"
    ws_pt.Cells(r_tot, 7).Formula = f'=IFERROR(C{r_tot}/E{r_tot}, 0)'
    ws_pt.Cells(r_tot, 8).Formula = f'=IFERROR(C{r_tot}/F{r_tot}, 0)'
    ws_pt.Cells(r_tot, 9).Formula = f'=IFERROR(E{r_tot}/F{r_tot}, 0)'
    for c_i in (7, 8, 9):
        ws_pt.Cells(r_tot, c_i).Font.Bold = True
        ws_pt.Cells(r_tot, c_i).NumberFormat = "0.0%"

    # Borders & Column widths
    rng = ws_pt.Range(f"A4:I{r_tot}")
    rng.Borders.LineStyle = 1
    rng.Borders.Weight = 2
    widths = [12, 16, 10, 12, 16, 18, 20, 20, 18]
    for idx_w, w in enumerate(widths, 1):
        ws_pt.Columns(idx_w).ColumnWidth = w


def enhance_new_master_via_com(file_path, latest_check_date=None):
    """
    Convert a freshly saved 3_FILE_TONG_HOAN_THIEN.xlsx into a dynamic Excel workbook:
    - Format DATA sheet range as a native Excel Table ('TableDATA').
    - Replace static BẢNG THEO DÕI with a real Native PivotTable pointing to 'TableDATA'.
    - Add 'PV LẤY TT PT' Native PivotTable pointing to 'TableDATA'.
    - Add 'PHÂN TÍCH' sheet (22 fixed units + 3 ratios) with dynamic COUNTIFS formulas.
    - RefreshAll & Save.
    Returns (True, info_dict) or (False, error_str) gracefully if Excel COM unavailable.
    """
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        return False, f"Excel COM không khả dụng: {e}"

    abs_path = os.path.abspath(file_path)
    excel = None
    wb = None
    pythoncom.CoInitialize()
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False

        wb = excel.Workbooks.Open(abs_path)
        ws_data = wb.Sheets("DATA")

        # Determine used range on DATA
        last_row = ws_data.Cells(ws_data.Rows.Count, 9).End(-4162).Row  # xlUp on col I (MÃ VỤ ÁN)
        if last_row < 2:
            last_row = ws_data.UsedRange.Rows.Count
        last_col = ws_data.UsedRange.Columns.Count
        table_ref = f"A1:{_col_letter(last_col)}{last_row}"

        # Remove any existing ListObjects then create TableDATA
        while ws_data.ListObjects.Count > 0:
            ws_data.ListObjects(1).Unlist()
        tbl = ws_data.ListObjects.Add(1, ws_data.Range(table_ref), None, 1)  # xlSrcRange, xlYes
        tbl.Name = "TableDATA"

        # Read headers on DATA to verify column names
        headers = [str(ws_data.Cells(1, c).Value or "").strip() for c in range(1, last_col + 1)]
        has_ra_c2 = "rà với c2" in headers

        # Create PivotCache pointing to TableDATA
        pc = wb.PivotCaches().Create(SourceType=1, SourceData="TableDATA")  # xlDatabase

        # 1. Native PivotTable on BẢNG THEO DÕI
        for s in list(wb.Sheets):
            if s.Name == "BẢNG THEO DÕI":
                s.Delete()
                break
        ws_btd = wb.Sheets.Add(After=ws_data)
        ws_btd.Name = "BẢNG THEO DÕI"

        pt_btd = pc.CreatePivotTable(
            TableDestination=ws_btd.Range("A5"),
            TableName="PivotBangTheoDoi"
        )
        pt_btd.TableStyle2 = "PivotStyleLight16"
        # Filters (PageFields)
        for pf_name in ["NOTE NGÀY KIỂM TRA", "NOTE", "rà với c2"]:
            if pf_name in headers:
                pf = pt_btd.PivotFields(pf_name)
                pf.Orientation = 3  # xlPageField
        # RowFields: ĐƠN VỊ -> NGÀY HIỆN TẠI SO VỚI NGÀY KTVA -> NOTE LÀM GIÀU DỮ LIỆU
        for rf_idx, rf_name in enumerate(["ĐƠN VỊ", "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA", "NOTE LÀM GIÀU DỮ LIỆU"], 1):
            if rf_name in headers:
                rf = pt_btd.PivotFields(rf_name)
                rf.Orientation = 1  # xlRowField
                rf.Position = rf_idx
        if "MÃ VỤ ÁN" in headers:
            pt_btd.AddDataField(pt_btd.PivotFields("MÃ VỤ ÁN"), "Count of MÃ VỤ ÁN", -4112)  # xlCount

        pc.RefreshOnFileOpen = True

        # 2. Native PivotTable on PV LẤY TT PT
        for s in list(wb.Sheets):
            if s.Name == "PV LẤY TT PT":
                s.Delete()
                break
        ws_pv = wb.Sheets.Add(After=ws_btd)
        ws_pv.Name = "PV LẤY TT PT"
        pt_pv = pc.CreatePivotTable(
            TableDestination=ws_pv.Range("A5"),
            TableName="PivotLayTTPT"
        )
        pt_pv.TableStyle2 = "PivotStyleLight16"
        for pf_name in ["NGÀY KTVA", "NOTE", "NOTE KIỂM TRA"]:
            if pf_name in headers:
                pt_pv.PivotFields(pf_name).Orientation = 3
        for rf_idx, rf_name in enumerate(["ĐƠN VỊ", "Trạng thái vụ án"], 1):
            if rf_name in headers:
                rf = pt_pv.PivotFields(rf_name)
                rf.Orientation = 1
                rf.Position = rf_idx
        if "MÃ VỤ ÁN" in headers:
            pt_pv.AddDataField(pt_pv.PivotFields("MÃ VỤ ÁN"), "Count of MÃ VỤ ÁN", -4112)

        # 3. Dynamic PHÂN TÍCH sheet (22 fixed units + 3 ratios)
        _add_phan_tich_sheet_com(wb, ws_data_name="DATA", table_name="TableDATA", has_ra_c2=has_ra_c2)

        wb.RefreshAll()
        excel.CalculateFull()
        wb.Save()
        return True, {"table_name": "TableDATA", "rows": last_row - 1}
    except Exception as e:
        return False, str(e)
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def update_fixed_master_via_com(fixed_master_path, df_updates, mode="step2"):
    """
    Safely update user's Fixed Master Excel file in-place via Excel COM:
    - Step 1: Backup file into Backup/<name>_YYYYMMDD_HHMMSS.xlsx.
    - Step 2: Open in Excel COM (preserving ALL sheets, PivotTables, formatting, manual notes).
    - Step 3: Match rows in sheet 'DATA' by (ĐƠN VỊ, MÃ VỤ ÁN):
        * Existing rows: NEVER overwrite manual notes (NOTE, Bị hại, rà với c2...).
          Only update inspection columns when df_updates provides non-empty new values.
        * New rows: append cleanly at bottom of DATA and resize its Excel Table (ListObject).
    - Step 4: Call wb.RefreshAll() & CalculateFull() so BẢNG THEO DÕI, PV LẤY TT PT,
      PHÂN TÍCH, THEO DÕI NHẬP BH, etc. all update automatically!
    """
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        return False, {"error": f"Excel COM không khả dụng: {e}"}

    if not fixed_master_path or not os.path.exists(fixed_master_path):
        return False, {"error": "File Tổng cố định không tồn tại."}

    backup_path = _backup_fixed_file(fixed_master_path)
    abs_path = os.path.abspath(fixed_master_path)

    excel = None
    wb = None
    ws_data = None
    tbl = None
    attached_to_open_excel = False
    orig_display_alerts = None
    orig_screen_updating = None
    pythoncom.CoInitialize()
    try:
        open_excel, open_wb = _find_open_workbook(abs_path)
        if open_wb is not None:
            if getattr(open_wb, "ReadOnly", False):
                return False, {
                    "error": f"File '{os.path.basename(fixed_master_path)}' mở ở chế độ Read-Only. Vui lòng đóng các cửa sổ Excel đang giữ file này rồi thử lại!",
                    "backup_path": backup_path,
                    "locked_or_readonly": True,
                }
            attached_to_open_excel = True
            excel = open_excel
            wb = open_wb
            try:
                orig_display_alerts = excel.DisplayAlerts
                excel.DisplayAlerts = False
            except Exception:
                orig_display_alerts = None
            try:
                orig_screen_updating = excel.ScreenUpdating
                excel.ScreenUpdating = False
            except Exception:
                orig_screen_updating = None
        else:
            if _is_file_locked(fixed_master_path):
                return False, {
                    "error": f"File '{os.path.basename(fixed_master_path)}' đang được mở trong Excel. Vui lòng đóng file lại rồi thử lại!",
                    "backup_path": backup_path,
                    "locked_or_readonly": True,
                }
            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False

            wb = excel.Workbooks.Open(abs_path)
            if getattr(wb, "ReadOnly", False):
                return False, {
                    "error": f"File '{os.path.basename(fixed_master_path)}' mở ở chế độ Read-Only. Vui lòng đóng các cửa sổ Excel đang giữ file này rồi thử lại!",
                    "backup_path": backup_path,
                    "locked_or_readonly": True,
                }

        for s in wb.Sheets:
            if s.Name.strip().upper() == "DATA":
                ws_data = s
                break
        if ws_data is None:
            return False, {"error": "Không tìm thấy sheet 'DATA' trong File Tổng cố định."}

        last_col = ws_data.Cells(1, ws_data.Columns.Count).End(-4159).Column  # xlToLeft
        headers = [str(ws_data.Cells(1, c).Value or "").strip() for c in range(1, last_col + 1)]
        col_map = {h: idx + 1 for idx, h in enumerate(headers) if h}

        col_dv = col_map.get("ĐƠN VỊ")
        col_mava = col_map.get("MÃ VỤ ÁN")
        if not col_dv or not col_mava:
            return False, {"error": "Sheet DATA thiếu cột 'ĐƠN VỊ' hoặc 'MÃ VỤ ÁN'."}

        last_row = ws_data.Cells(ws_data.Rows.Count, col_mava).End(-4162).Row  # xlUp
        existing_keys = {}
        if last_row >= 2:
            dv_vals = ws_data.Range(ws_data.Cells(2, col_dv), ws_data.Cells(last_row, col_dv)).Value
            mv_vals = ws_data.Range(ws_data.Cells(2, col_mava), ws_data.Cells(last_row, col_mava)).Value
            # Single row edge case returns scalar instead of tuple of tuples
            if not isinstance(dv_vals, tuple):
                dv_vals = ((dv_vals,),)
                mv_vals = ((mv_vals,),)
            for offset, (dv_row, mv_row) in enumerate(zip(dv_vals, mv_vals)):
                key = _compound_key(dv_row[0], mv_row[0])
                if key != "___":
                    existing_keys[key] = 2 + offset

        # Columns allowed to update on existing rows (preserve all manual notes!)
        check_update_cols = [
            "NOTE LÀM GIÀU DỮ LIỆU",
            "NOTE NGÀY KIỂM TRA",
            "GHI CHÚ ĐỂ BÁO TÌNH HÌNH",
            "NOTE KIỂM TRA LÀM GIÀU LẦN 2",
        ]
        date_col_names = {"NGÀY KTVA", "NGÀY TIẾP NHẬN HỐ SƠ", "THỜI HẠN XỬ LÝ", "NOTE NGÀY KIỂM TRA", "NGÀY BÁO TÌNH HÌNH"}

        updated_count = 0
        appended_count = 0
        curr_end_row = last_row
        changes_preview = []
        stt_col = col_map.get("STT", 1 if last_col >= 1 else None)

        for _, row in df_updates.iterrows():
            dv = row.get("ĐƠN VỊ", "")
            mava = row.get("MÃ VỤ ÁN", "")
            key = _compound_key(dv, mava)
            if key == "___":
                continue

            if key in existing_keys:
                if mode == "step2":
                    r_idx = existing_keys[key]
                    row_changed = False
                    changed_details = []
                    for cname in check_update_cols:
                        if cname in col_map and cname in df_updates.columns:
                            new_val = _to_excel_value(row.get(cname), is_date_col=(cname in date_col_names))
                            if new_val != "":
                                target_cell = ws_data.Cells(r_idx, col_map[cname])
                                target_cell.Value = new_val
                                if cname in date_col_names:
                                    try:
                                        target_cell.NumberFormat = "dd/mm/yyyy"
                                    except Exception:
                                        pass
                                if cname == "NOTE LÀM GIÀU DỮ LIỆU":
                                    _tint_note_cell(target_cell, new_val)
                                row_changed = True
                                changed_details.append(f"{cname}: {new_val}")
                    if row_changed:
                        updated_count += 1
                        if len(changes_preview) < 200:
                            changes_preview.append({
                                "excel_row": r_idx,
                                "action": "CẬP NHẬT",
                                "don_vi": str(_to_excel_value(dv)),
                                "ma_va": str(_to_excel_value(mava)),
                                "ten_va": str(_to_excel_value(row.get("TÊN VỤ ÁN", ""))),
                                "detail": "; ".join(changed_details),
                            })
            else:
                curr_end_row += 1
                new_r = curr_end_row
                note_val_for_detail = ""
                for cname, c_idx in col_map.items():
                    if cname == "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA" and "NGÀY KTVA" in col_map:
                        ktva_col_l = _col_letter(col_map["NGÀY KTVA"])
                        ws_data.Cells(new_r, c_idx).Formula = f"=TODAY()-{ktva_col_l}{new_r}"
                    elif cname in df_updates.columns:
                        val = _to_excel_value(row.get(cname), is_date_col=(cname in date_col_names))
                        if val != "":
                            target_cell = ws_data.Cells(new_r, c_idx)
                            target_cell.Value = val
                            if cname in date_col_names:
                                try:
                                    target_cell.NumberFormat = "dd/mm/yyyy"
                                except Exception:
                                    pass
                            if mode == "step2" and cname == "NOTE LÀM GIÀU DỮ LIỆU":
                                _tint_note_cell(target_cell, val)
                                note_val_for_detail = str(val)
                if stt_col:
                    ws_data.Cells(new_r, stt_col).Interior.Color = 0xFEF2E0  # #E0F2FE (BGR)
                ws_data.Cells(new_r, col_mava).Interior.Color = 0xFEF2E0  # #E0F2FE (BGR)
                existing_keys[key] = new_r
                appended_count += 1
                if len(changes_preview) < 200:
                    changes_preview.append({
                        "excel_row": new_r,
                        "action": "THÊM MỚI",
                        "don_vi": str(_to_excel_value(dv)),
                        "ma_va": str(_to_excel_value(mava)),
                        "ten_va": str(_to_excel_value(row.get("TÊN VỤ ÁN", ""))),
                        "detail": note_val_for_detail or "Thêm vụ án mới",
                    })

        # Resize Excel Table (ListObject) if rows were appended
        if appended_count > 0 and ws_data.ListObjects.Count > 0:
            tbl = ws_data.ListObjects(1)
            new_ref = f"A1:{_col_letter(last_col)}{curr_end_row}"
            tbl.Resize(ws_data.Range(new_ref))

        try:
            wb.RefreshAll()
        except Exception:
            pass
        try:
            excel.CalculateFull()
        except Exception:
            pass
        wb.Save()

        return True, {
            "backup_path": backup_path,
            "updated_count": updated_count,
            "appended_count": appended_count,
            "total_rows": curr_end_row - 1,
            "changes_preview": changes_preview,
            "synced_via_open_excel": attached_to_open_excel,
        }
    except Exception as e:
        return False, {"error": str(e), "backup_path": backup_path}
    finally:
        if attached_to_open_excel:
            try:
                if excel is not None and orig_screen_updating is not None:
                    excel.ScreenUpdating = orig_screen_updating
            except Exception:
                pass
            try:
                if excel is not None and orig_display_alerts is not None:
                    excel.DisplayAlerts = orig_display_alerts
            except Exception:
                pass
        else:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass
        try:
            del tbl
        except Exception:
            pass
        try:
            del ws_data
        except Exception:
            pass
        try:
            del wb
        except Exception:
            pass
        try:
            del excel
        except Exception:
            pass
        gc.collect()
        pythoncom.CoUninitialize()
