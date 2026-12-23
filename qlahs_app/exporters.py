#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import base64
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, date
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, PieChart, Reference
except ImportError:
    openpyxl = None
    BarChart = None
    PieChart = None
    Reference = None

from qlahs_app.config import (
    CURRENT_CONFIG,
    DEFAULT_APP_CONFIG,
    CASE_UNIT_DISPATCH_COLS,
    TIN_BAO_UNIT_DISPATCH_COLS,
    get_resource_path,
)
from qlahs_app.normalizers import *

POSTER_TEMPLATE_NAMES = {
    1: "Mẫu 1: Mặc định (Bokeh Đỏ-Đen)",
    2: "Mẫu 2: Xanh - Vàng",
    3: "Mẫu 3: Noel",
    4: "Mẫu 4: Tết",
    5: "Mẫu 5: Excel",
    6: "Mẫu 6: Kiểm sát",
    7: "Mẫu 7: Hoàng hôn",
    8: "Mẫu 8: Cầu vồng",
}

def build_pivot_tin_bao_summary(records):
    """Xây dựng bảng tổng hợp Pivot: Đơn vị VKS thụ lý × Kết quả giải quyết tin báo."""
    common_order = ["Khởi tố", "Không khởi tố", "Tạm đình chỉ", "Đang giải quyết", "Chuyển nơi khác", "Không thụ lý", "Đã nhập"]
    results_found = set()
    units_found = set()
    for r in records:
        kq = r.get("ket_qua_giai_quyet", "").strip() or "Đang giải quyết"
        results_found.add(kq)
        u = r.get("vks_thu_ly", "").strip() or "Chưa rõ đơn vị VKS"
        units_found.add(u)

    sorted_results = [x for x in common_order if x in results_found]
    for x in sorted(results_found):
        if x not in sorted_results:
            sorted_results.append(x)

    matrix = {}
    for u in units_found:
        matrix[u] = {k: 0 for k in sorted_results}
        matrix[u]["_total"] = 0

    for r in records:
        u = r.get("vks_thu_ly", "").strip() or "Chưa rõ đơn vị VKS"
        kq = r.get("ket_qua_giai_quyet", "").strip() or "Đang giải quyết"
        if u in matrix and kq in matrix[u]:
            matrix[u][kq] += 1
            matrix[u]["_total"] += 1

    sorted_units = sorted(matrix.keys(), key=lambda x: matrix[x]["_total"], reverse=True)
    return matrix, sorted_results, sorted_units



def set_range_border(ws, cell_range, border=None):
    """Thiết lập viền ô cho dải ô merge trong openpyxl."""
    if border is None:
        thin_side = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    for row in ws[cell_range]:
        for cell in row:
            cell.border = border



def _is_missing_thoi_hieu_date_text(text_low: str) -> bool:
    return (
        "cần rà soát bổ sung" in text_low
        or "thiếu ngày" in text_low
        or "chưa rõ thời hiệu" in text_low
    )


def _is_expired_thoi_hieu_text(text_raw: str, text_low: str) -> bool:
    if _is_missing_thoi_hieu_date_text(text_low):
        return False
    return (
        "⚠️" in text_raw
        or "đã hết" in text_low
        or "hết thời hiệu hôm nay" in text_low
        or "đã quá" in text_low
        or "quá hạn" in text_low
        or "quá thời hiệu" in text_low
        or ("hết thời hiệu" in text_low and "sắp" not in text_low)
    )


def _summarize_thoi_hieu_4cols(records):
    """Tổng hợp bảng 4 cột chuẩn (Đơn vị, Đã hết, Sắp hết, Tổng cộng), lọc > 0 và xếp giảm dần."""
    unit_map = {}
    for r in records or []:
        u = str(r.get("vks_thu_ly") or "").strip() or "Chưa rõ đơn vị VKS"
        raw_text = " ".join(
            str(r.get(k) or "").strip()
            for k in ("canh_bao_chi_tiet_thoi_hieu", "canh_bao_thoi_hieu", "muc_do_khan_cap")
        )
        low_text = raw_text.lower()
        if _is_missing_thoi_hieu_date_text(low_text):
            continue

        is_het_hom_nay = "hết thời hiệu hôm nay" in low_text
        is_da_het = (not is_het_hom_nay) and _is_expired_thoi_hieu_text(raw_text, low_text)
        is_sap_het = (not is_da_het) and (not is_het_hom_nay) and (
            "sắp hết" in low_text or any(e in raw_text for e in ("🔴", "🟠", "🟡"))
        )
        if not is_da_het and not is_sap_het:
            continue

        if u not in unit_map:
            unit_map[u] = {"da_het": 0, "sap_het": 0}
        if is_da_het:
            unit_map[u]["da_het"] += 1
        else:
            unit_map[u]["sap_het"] += 1

    rows = []
    for u, counts in unit_map.items():
        tot = counts["da_het"] + counts["sap_het"]
        if tot > 0:
            rows.append((u, counts["da_het"], counts["sap_het"], tot))
    rows.sort(key=lambda item: (-item[3], -item[1], item[0]))
    return rows


def _filter_tin_bao_pivot_warning_records(records):
    """Lọc các bản ghi thuộc 3 nhóm cảnh báo trên Pivot_Thoi_Hieu_Tin_Bao để đồng bộ Danh_Sach_Gui_Don_Vi."""
    target_labels = {
        "Đã hết thời hiệu truy cứu TNHS",
        "Hết thời hiệu hôm nay",
        "Sắp hết thời hiệu truy cứu TNHS",
    }
    filtered = []
    for r in records or []:
        detail = str(r.get("canh_bao_chi_tiet_thoi_hieu") or "").strip()
        if detail in target_labels:
            filtered.append(r)
            continue
        raw_text = " ".join(
            str(r.get(k) or "").strip()
            for k in ("canh_bao_chi_tiet_thoi_hieu", "canh_bao_thoi_hieu", "muc_do_khan_cap")
        )
        low_text = raw_text.lower()
        if _is_missing_thoi_hieu_date_text(low_text):
            continue
        if (
            "hết thời hiệu hôm nay" in low_text
            or _is_expired_thoi_hieu_text(raw_text, low_text)
            or "sắp hết" in low_text
        ):
            filtered.append(r)
    return filtered


def _summarize_thoi_hieu_grid(records: list[dict]) -> list[list[str]]:
    """Tổng hợp trực tiếp từ records ra lưới 2 chiều khớp 100% cấu trúc PivotTable (4 hoặc 5 cột)."""
    unit_map: dict[str, dict[str, int]] = {}
    for r in records or []:
        u = str(r.get("vks_thu_ly") or "").strip() or "Chưa rõ đơn vị"
        raw_text = " ".join(
            str(r.get(k) or "").strip()
            for k in ("canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu", "muc_do_khan_cap")
        )
        low_text = raw_text.lower()
        is_missing = _is_missing_thoi_hieu_date_text(low_text)

        is_het_hom_nay = "hết thời hiệu hôm nay" in low_text
        is_da_het = (
            (not is_het_hom_nay)
            and (not is_missing)
            and ("sắp hết" not in low_text)
            and ("đã hết" in low_text)
        )
        is_sap_het = (
            (not is_het_hom_nay)
            and (not is_da_het)
            and ("sắp hết" in low_text or any(e in raw_text for e in ("🔴", "🟠", "🟡")))
        )
        if not is_het_hom_nay and not is_da_het and not is_sap_het:
            continue

        if u not in unit_map:
            unit_map[u] = {"da_het": 0, "het_hom_nay": 0, "sap_het": 0}
        if is_het_hom_nay:
            unit_map[u]["het_hom_nay"] += 1
        elif is_da_het:
            unit_map[u]["da_het"] += 1
        else:
            unit_map[u]["sap_het"] += 1

    items: list[tuple[str, int, int, int, int]] = []
    for u, counts in unit_map.items():
        da_het = counts["da_het"]
        het_hom_nay = counts["het_hom_nay"]
        sap_het = counts["sap_het"]
        tong = da_het + het_hom_nay + sap_het
        if tong > 0:
            items.append((u, da_het, het_hom_nay, sap_het, tong))

    if not items:
        return []

    items.sort(key=lambda item: (-item[4], -item[1], -item[2], item[0]))

    tot_da_het = sum(item[1] for item in items)
    tot_het_hom_nay = sum(item[2] for item in items)
    tot_sap_het = sum(item[3] for item in items)
    tot_all = sum(item[4] for item in items)

    if tot_het_hom_nay > 0:
        header = [
            "ĐƠN VỊ",
            "Đã hết thời hiệu truy cứu TNHS",
            "Hết thời hiệu hôm nay",
            "Sắp hết thời hiệu truy cứu TNHS",
            "TỔNG CỘNG",
        ]
        data_rows = [
            [
                u,
                str(da_het) if da_het > 0 else "",
                str(het_hom_nay) if het_hom_nay > 0 else "",
                str(sap_het) if sap_het > 0 else "",
                str(tong),
            ]
            for u, da_het, het_hom_nay, sap_het, tong in items
        ]
        total_row = [
            "TỔNG CỘNG",
            str(tot_da_het),
            str(tot_het_hom_nay),
            str(tot_sap_het),
            str(tot_all),
        ]
    else:
        header = [
            "ĐƠN VỊ",
            "Đã hết thời hiệu truy cứu TNHS",
            "Sắp hết thời hiệu truy cứu TNHS",
            "TỔNG CỘNG",
        ]
        data_rows = [
            [
                u,
                str(da_het) if da_het > 0 else "",
                str(sap_het) if sap_het > 0 else "",
                str(tong),
            ]
            for u, da_het, _, sap_het, tong in items
        ]
        total_row = [
            "TỔNG CỘNG",
            str(tot_da_het),
            str(tot_sap_het),
            str(tot_all),
        ]

    return [header, *data_rows, total_row]


def _clean_poster_category_label(raw: str, max_len: int = 38) -> str:
    """Chuẩn hóa và rút gọn nhãn phân loại hiển thị trên poster."""
    txt = " ".join(str(raw or "").split()).strip()
    if not txt:
        return "Hồ sơ"
    if len(txt) > max_len:
        return txt[: max_len - 3].rstrip() + "..."
    return txt


def _resolve_poster_record_category(rec: dict, ft: str) -> str:
    """Xác định nhãn phân loại dòng cho từng bản ghi khi tổng hợp lưới poster theo preset."""
    if ft in ("qua_han", "vu_an_het_thoi_hieu", "vu_an_sap_het_thoi_hieu", "can_bo_sung_ngay"):
        raw = (
            str(rec.get("muc_do_khan_cap") or "").strip()
            or str(rec.get("trang_thai") or "").strip()
            or "Hồ sơ"
        )
        return _clean_poster_category_label(raw)

    if ft == "an_tdc" or str(rec.get("giai_doan") or "").strip() or _is_case_record_for_filter(rec):
        raw = str(rec.get("giai_doan") or "").strip() or (
            "Tạm đình chỉ" if ft == "an_tdc" else "Đang giải quyết"
        )
        return _clean_poster_category_label(raw)

    if ft == "tin_bao_tdc" or str(rec.get("ket_qua_giai_quyet") or "").strip() or _is_tin_bao_record_for_filter(rec):
        raw = (
            str(rec.get("ket_qua_giai_quyet") or "").strip()
            or str(rec.get("trang_thai") or "").strip()
            or ("Tạm đình chỉ" if ft == "tin_bao_tdc" else "Đang giải quyết")
        )
        return _clean_poster_category_label(raw)

    raw = (
        str(rec.get("muc_do_khan_cap") or "").strip()
        or str(rec.get("trang_thai") or "").strip()
        or "Hồ sơ"
    )
    return _clean_poster_category_label(raw)


def _summarize_preset_to_poster_grid(
    records: list[dict],
    filter_type: str,
    unit_filter: str = "",
) -> list[list[str]]:
    """Tổng hợp dữ liệu đã lọc theo preset ra lưới 2 chiều cho poster HTML."""
    filtered = filter_records_by_preset(records or [], filter_type, unit_filter=unit_filter)
    if not filtered:
        return []

    ft = (filter_type or "").strip().lower()
    if ft == "canh_bao_thoi_hieu":
        return _summarize_thoi_hieu_grid(filtered)

    if ft in ("", "all") and any(
        _is_tin_bao_record_for_filter(r) and str(r.get("canh_bao_thoi_hieu") or "").strip()
        for r in filtered
    ):
        th_grid = _summarize_thoi_hieu_grid(filtered)
        if th_grid:
            return th_grid

    cat_totals: dict[str, int] = {}
    unit_counts: dict[str, dict[str, int]] = {}
    for rec in filtered:
        unit_name = str(rec.get("vks_thu_ly") or "").strip() or "Chưa rõ đơn vị"
        cat_label = _resolve_poster_record_category(rec, ft)
        cat_totals[cat_label] = cat_totals.get(cat_label, 0) + 1
        if unit_name not in unit_counts:
            unit_counts[unit_name] = {}
        unit_counts[unit_name][cat_label] = unit_counts[unit_name].get(cat_label, 0) + 1

    if not unit_counts:
        return []

    sorted_cats = sorted(cat_totals.keys(), key=lambda c: (-cat_totals[c], c))
    if len(sorted_cats) > 4:
        top_cats = sorted_cats[:4]
        col_labels = list(top_cats)
        if "Khác" not in col_labels:
            col_labels.append("Khác")
        top_set = set(top_cats)
    else:
        col_labels = sorted_cats
        top_set = set(sorted_cats)

    unit_rows_data: list[tuple[str, list[int], int]] = []
    for unit_name, counts_map in unit_counts.items():
        merged: dict[str, int] = {c: 0 for c in col_labels}
        for cat_label, cnt in counts_map.items():
            target_col = cat_label if cat_label in top_set else "Khác"
            merged[target_col] = merged.get(target_col, 0) + cnt
        row_vals = [merged[c] for c in col_labels]
        unit_total = sum(row_vals)
        if unit_total > 0:
            unit_rows_data.append((unit_name, row_vals, unit_total))

    if not unit_rows_data:
        return []

    unit_rows_data.sort(key=lambda item: (-item[2], item[0]))

    header_row = ["ĐƠN VỊ", *col_labels, "TỔNG CỘNG"]
    unit_rows = [
        [
            unit_name,
            *(str(v) if v > 0 else "" for v in row_vals),
            str(unit_total),
        ]
        for unit_name, row_vals, unit_total in unit_rows_data
    ]

    col_totals = [sum(item[1][idx] for item in unit_rows_data) for idx in range(len(col_labels))]
    grand_total = sum(item[2] for item in unit_rows_data)
    total_row = [
        "TỔNG CỘNG",
        *(str(t) if t > 0 else "" for t in col_totals),
        str(grand_total),
    ]
    return [header_row, *unit_rows, total_row]


def _shorten_unit_name_for_poster(name: str) -> str:
    """Rút gọn tên đơn vị hiển thị trên poster (Phòng X, Khu vực X, Văn phòng, Thanh tra)."""
    s = str(name or "").strip()
    if not s:
        return s
    m_p = re.search(r"\(P(\d+)\)", s, re.IGNORECASE)
    if m_p:
        return f"Phòng {m_p.group(1)}"
    m_ph = re.search(r"Phòng\s*(\d+)", s, re.IGNORECASE)
    if m_ph:
        return f"Phòng {m_ph.group(1)}"
    m_kv = re.search(r"khu\s*vực\s*(\d+)", s, re.IGNORECASE)
    if m_kv:
        return f"Khu vực {m_kv.group(1)}"
    if re.match(r"^Văn\s*phòng", s, re.IGNORECASE):
        return "Văn phòng"
    if re.match(r"^Thanh\s*tra", s, re.IGNORECASE):
        return "Thanh tra"
    s = re.sub(r"\s*-\s*(?:Tp\.?\s*Hồ\s*Chí\s*Minh|VKSND\s*TP\.?\s*HCM)\s*$", "", s, flags=re.IGNORECASE)
    return s.strip()


def create_tin_bao_thoi_hieu_pivot_sheet(wb, records, title="Pivot_Thoi_Hieu_Tin_Bao", index=1, report_title=None):
    """
    Tạo Sheet Pivot Table 4 cột chuẩn cho Tin báo:
    - ĐƠN VỊ
    - Đã hết thời hiệu truy cứu TNHS (gộp 'đã hết' và 'hết thời hiệu hôm nay')
    - Sắp hết thời hiệu truy cứu TNHS
    - TỔNG CỘNG
    Chỉ giữ đơn vị có TỔNG CỘNG > 0, sắp xếp giảm dần theo TỔNG CỘNG.
    """
    if not records:
        return None

    rows = _summarize_thoi_hieu_4cols(records)
    tot_da_het = sum(r[1] for r in rows)
    tot_sap_het = sum(r[2] for r in rows)
    tot_all = sum(r[3] for r in rows)

    ws = wb.create_sheet(title=title, index=index)
    ws.views.sheetView[0].showGridLines = True

    NAVY = "07172C"
    NAVY_LIGHT = "0F2942"
    RED_HEADER = "DC2626"
    WHITE = "FFFFFF"
    BORDER_CLR = "CBD5E1"
    ZEBRA_BG = "F8FAFC"

    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )
    double_bottom_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="double", color="0F172A"),
    )

    now = datetime.now()
    if not report_title:
        time_str = f"{now.hour}H{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"
        report_title = f"DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU CẬP NHẬT LÚC {time_str}"

    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 22
    ws.merge_cells("A2:D3")
    c_title = ws.cell(row=2, column=1, value=report_title)
    c_title.font = Font(name="Calibri", size=13, bold=True, color="B91C1C")
    c_title.alignment = Alignment(horizontal="center", vertical="center")

    headers = [
        ("ĐƠN VỊ", NAVY_LIGHT, "left"),
        ("Đã hết thời hiệu truy cứu TNHS", "1E3A8A", "center"),
        ("Sắp hết thời hiệu truy cứu TNHS", "1E3A8A", "center"),
        ("TỔNG CỘNG", RED_HEADER, "center"),
    ]
    ws.row_dimensions[4].height = 30
    for idx_c, (h_text, bg_hex, h_align) in enumerate(headers, 1):
        c = ws.cell(row=4, column=idx_c, value=h_text)
        c.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        c.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
        c.border = thin_border

    cur_row = 5
    for u_idx, (u, da_het, sap_het, tot_u) in enumerate(rows, 1):
        ws.row_dimensions[cur_row].height = 22
        bg_c = ZEBRA_BG if u_idx % 2 == 0 else WHITE

        c_u = ws.cell(row=cur_row, column=1, value=u)
        c_u.font = Font(name="Calibri", size=11)
        c_u.alignment = Alignment(horizontal="left", vertical="center")
        c_u.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_u.border = thin_border

        c_dh = ws.cell(row=cur_row, column=2, value=da_het if da_het > 0 else "")
        c_dh.font = Font(name="Calibri", size=11, bold=(da_het > 0), color="B91C1C" if da_het > 0 else "0F172A")
        c_dh.alignment = Alignment(horizontal="right", vertical="center")
        c_dh.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_dh.border = thin_border

        c_sh = ws.cell(row=cur_row, column=3, value=sap_het if sap_het > 0 else "")
        c_sh.font = Font(name="Calibri", size=11, bold=(sap_het > 0))
        c_sh.alignment = Alignment(horizontal="right", vertical="center")
        c_sh.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_sh.border = thin_border

        c_tot = ws.cell(row=cur_row, column=4, value=tot_u)
        c_tot.font = Font(name="Calibri", size=11, bold=True, color="1E3A8A")
        c_tot.alignment = Alignment(horizontal="right", vertical="center")
        c_tot.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_tot.border = thin_border

        cur_row += 1

    ws.row_dimensions[cur_row].height = 26
    tot_row_vals = [
        ("TỔNG CỘNG", "left", WHITE),
        (tot_da_het, "right", WHITE),
        (tot_sap_het, "right", WHITE),
        (tot_all, "right", "FCA5A5"),
    ]
    for idx_c, (val, h_align, fg_hex) in enumerate(tot_row_vals, 1):
        c = ws.cell(row=cur_row, column=idx_c, value=val)
        c.font = Font(name="Calibri", size=11, bold=True, color=fg_hex)
        c.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        c.alignment = Alignment(horizontal=h_align, vertical="center")
        c.border = double_bottom_border

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 16

    ws.freeze_panes = "B5"
    return ws


def create_tin_bao_status_pivot_sheet(
    wb,
    records,
    title="Pivot_Tinh_Trang_Vu_Viec",
    index=1,
    report_title=None,
):
    """Tạo Sheet Pivot Table thống kê Tình trạng giải quyết vụ việc (Đang giải quyết / Tạm đình chỉ...) theo Đơn vị VKS."""
    if not records:
        return None

    def _norm_status_label(rec):
        raw = str(rec.get("ket_qua_giai_quyet") or "").strip()
        low = raw.lower()
        if "tạm đình chỉ" in low or "tam dinh chi" in low:
            return "Tạm đình chỉ"
        if "đang giải quyết" in low or "dang giai quyet" in low or "đang xử lý" in low:
            return "Đang giải quyết"
        return raw or "Đang giải quyết"

    unit_status = {}
    all_statuses = set()
    for rec in records:
        u = str(rec.get("vks_thu_ly") or "Chưa phân loại đơn vị").strip()
        st = _norm_status_label(rec)
        all_statuses.add(st)
        if u not in unit_status:
            unit_status[u] = {}
        unit_status[u][st] = unit_status[u].get(st, 0) + 1

    preferred = ["Đang giải quyết", "Tạm đình chỉ"]
    ordered_statuses = [s for s in preferred if s in all_statuses] + sorted(
        s for s in all_statuses if s not in preferred
    )

    sorted_units = sorted(
        unit_status.keys(),
        key=lambda u: sum(unit_status[u].values()),
        reverse=True,
    )

    ws = wb.create_sheet(title=title, index=index)
    ws.views.sheetView[0].showGridLines = True

    NAVY_LIGHT = "0F2942"
    RED_HEADER = "DC2626"
    WHITE = "FFFFFF"
    BORDER_CLR = "CBD5E1"
    ZEBRA_BG = "F8FAFC"

    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )
    double_bottom_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="double", color="0F172A"),
    )

    now = datetime.now()
    if not report_title:
        time_str = f"{now.hour}H{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"
        report_title = f"THỐNG KÊ TÌNH TRẠNG GIẢI QUYẾT VỤ VIỆC CẬP NHẬT LÚC {time_str}"

    total_cols = len(ordered_statuses) + 2
    last_col_letter = get_column_letter(total_cols)
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 22
    ws.merge_cells(f"A2:{last_col_letter}3")
    c_title = ws.cell(row=2, column=1, value=report_title)
    c_title.font = Font(name="Calibri", size=13, bold=True, color="B91C1C")
    c_title.alignment = Alignment(horizontal="center", vertical="center")

    headers = [("ĐƠN VỊ", NAVY_LIGHT, "left")]
    for st in ordered_statuses:
        headers.append((st, "1E3A8A", "center"))
    headers.append(("TỔNG CỘNG", RED_HEADER, "center"))

    ws.row_dimensions[4].height = 30
    for idx_c, (h_text, bg_hex, h_align) in enumerate(headers, 1):
        c = ws.cell(row=4, column=idx_c, value=h_text)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        c.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
        c.border = thin_border

    cur_row = 5
    for idx_r, u in enumerate(sorted_units):
        ws.row_dimensions[cur_row].height = 21
        row_bg = ZEBRA_BG if idx_r % 2 == 1 else WHITE
        row_fill = PatternFill(start_color=row_bg, end_color=row_bg, fill_type="solid")

        c_u = ws.cell(row=cur_row, column=1, value=u)
        c_u.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        c_u.fill = row_fill
        c_u.alignment = Alignment(horizontal="left", vertical="center")
        c_u.border = thin_border

        row_tot = 0
        for col_offset, st in enumerate(ordered_statuses, 2):
            cnt = unit_status[u].get(st, 0)
            row_tot += cnt
            c_v = ws.cell(row=cur_row, column=col_offset, value=cnt)
            c_v.font = Font(name="Calibri", size=10, color="0F172A")
            c_v.fill = row_fill
            c_v.alignment = Alignment(horizontal="center", vertical="center")
            c_v.number_format = "#,##0"
            c_v.border = thin_border

        c_tot = ws.cell(row=cur_row, column=total_cols, value=row_tot)
        c_tot.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
        c_tot.fill = row_fill
        c_tot.alignment = Alignment(horizontal="center", vertical="center")
        c_tot.number_format = "#,##0"
        c_tot.border = double_bottom_border if idx_r == len(sorted_units) - 1 else thin_border
        cur_row += 1

    ws.row_dimensions[cur_row].height = 24
    tot_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    c_lbl = ws.cell(row=cur_row, column=1, value="TỔNG CỘNG")
    c_lbl.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    c_lbl.fill = tot_fill
    c_lbl.alignment = Alignment(horizontal="left", vertical="center")
    c_lbl.border = double_bottom_border

    grand_tot = 0
    for col_offset, st in enumerate(ordered_statuses, 2):
        col_sum = sum(unit_status[u].get(st, 0) for u in sorted_units)
        grand_tot += col_sum
        c_s = ws.cell(row=cur_row, column=col_offset, value=col_sum)
        c_s.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        c_s.fill = tot_fill
        c_s.alignment = Alignment(horizontal="center", vertical="center")
        c_s.number_format = "#,##0"
        c_s.border = double_bottom_border

    c_gt = ws.cell(row=cur_row, column=total_cols, value=grand_tot)
    c_gt.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
    c_gt.fill = tot_fill
    c_gt.alignment = Alignment(horizontal="center", vertical="center")
    c_gt.number_format = "#,##0"
    c_gt.border = double_bottom_border

    ws.column_dimensions["A"].width = 30
    for col_offset in range(2, total_cols + 1):
        ws.column_dimensions[get_column_letter(col_offset)].width = 22
    ws.freeze_panes = "B5"
    return ws



def try_add_native_excel_pivot(
    out_filepath,
    data_sheet_name,
    pivot_sheet_name,
    table_name,
    row_field,
    col_field,
    val_field,
    val_caption,
    row_header_caption,
    col_header_caption,
    banner_prefix,
    after_sheet_name=None,
    header_row=5,
    sort_desc=True,
    include_col_items=None,
):
    """
    Nâng cấp sheet Pivot tĩnh thành PivotTable gốc của Microsoft Excel (qua COM)
    để người dùng giữ nguyên bảng PivotTable Fields (kéo thả, lọc, double-click xem chi tiết).
    Nếu máy không cài Microsoft Excel hoặc COM lỗi, tự động giữ nguyên bảng thống kê tĩnh.
    """
    try:
        import win32com.client
    except ImportError:
        return False

    excel = None
    wb_com = None
    try:
        abs_path = os.path.abspath(out_filepath)
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb_com = excel.Workbooks.Open(abs_path)
        ws_data = wb_com.Sheets(data_sheet_name)

        last_row = ws_data.UsedRange.Row + ws_data.UsedRange.Rows.Count - 1
        last_col = ws_data.Cells(header_row, ws_data.Columns.Count).End(-4159).Column  # xlToLeft
        if last_row <= header_row or last_col <= 1:
            wb_com.Close(SaveChanges=False)
            return False

        src_range = ws_data.Range(ws_data.Cells(header_row, 1), ws_data.Cells(last_row, last_col))

        # Xác định vị trí đặt sheet Pivot trước khi xóa sheet cũ
        place_first = (after_sheet_name == "__FIRST__")
        ws_anchor = None if place_first else (wb_com.Sheets(after_sheet_name) if after_sheet_name else ws_data)

        # Xóa sheet tĩnh cũ nếu đã tồn tại để thay bằng PivotTable gốc
        for sh in wb_com.Sheets:
            if sh.Name == pivot_sheet_name:
                sh.Delete()
                break

        if place_first:
            ws_pivot = wb_com.Sheets.Add(Before=wb_com.Sheets(1))
        else:
            ws_pivot = wb_com.Sheets.Add(After=ws_anchor)
        ws_pivot.Name = pivot_sheet_name
        ws_pivot = wb_com.Sheets(pivot_sheet_name)

        pc = wb_com.PivotCaches().Create(SourceType=1, SourceData=src_range)  # xlDatabase = 1
        pt = pc.CreatePivotTable(TableDestination=ws_pivot.Range("A3"), TableName=table_name)

        pf_row = pt.PivotFields(row_field)
        pf_row.Orientation = 1  # xlRowField

        pf_col = pt.PivotFields(col_field)
        pf_col.Orientation = 2  # xlColumnField

        df = pt.AddDataField(pt.PivotFields(val_field), val_caption, -4112)  # xlCount

        if include_col_items:
            try:
                allowed = {str(item).strip() for item in include_col_items}
                col_items = list(pf_col.PivotItems())
                matched = [pi for pi in col_items if str(pi.Name).strip() in allowed]
                if matched:
                    for pi in matched:
                        try:
                            pi.Visible = True
                        except Exception:
                            pass
                    for pi in col_items:
                        if str(pi.Name).strip() not in allowed:
                            try:
                                pi.Visible = False
                            except Exception:
                                pass
            except Exception:
                pass

        # Đổi tên nhãn mặc định sang tiếng Việt chuẩn mà vẫn giữ nguyên PivotTable Fields
        try:
            pt.CompactLayoutRowHeader = row_header_caption
            pt.CompactLayoutColumnHeader = col_header_caption
            pt.GrandTotalName = "TỔNG CỘNG"
        except Exception:
            pass

        try:
            pt.TableStyle2 = "PivotStyleMedium2"
        except Exception:
            pass

        if sort_desc:
            try:
                pt.RefreshTable()
            except Exception:
                pass
            sort_targets = []
            for cand in (getattr(df, "Name", None), val_caption, getattr(df, "Caption", None)):
                if cand and cand not in sort_targets:
                    sort_targets.append(cand)
            try:
                pf_row_sort = pt.PivotFields(row_field)
            except Exception:
                pf_row_sort = pf_row
            for target_name in sort_targets:
                try:
                    pf_row_sort.AutoSort(2, target_name)  # 2 = xlDescending
                    break
                except Exception:
                    continue
            try:
                pt.Update()
                pt.RefreshTable()
            except Exception:
                pass

        # Thêm tiêu đề danh sách ở dòng 1-2 (gộp ô theo đúng bề rộng bảng Pivot)
        try:
            pt_cols = max(pt.TableRange2.Columns.Count, 5)
            now = datetime.now()
            time_str = f"{now.hour}H{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"
            banner_txt = f"{banner_prefix} CẬP NHẬT LÚC {time_str}"
            title_rng = ws_pivot.Range(ws_pivot.Cells(1, 1), ws_pivot.Cells(2, pt_cols))
            title_rng.Merge()
            title_rng.Value = banner_txt
            title_rng.Font.Name = "Calibri"
            title_rng.Font.Size = 13
            title_rng.Font.Bold = True
            title_rng.HorizontalAlignment = -4108  # xlCenter
            title_rng.VerticalAlignment = -4108    # xlCenter
            ws_pivot.Rows(1).RowHeight = 20
            ws_pivot.Rows(2).RowHeight = 22
        except Exception:
            pass

        ws_pivot.Columns.AutoFit()
        if place_first:
            ws_pivot.Move(Before=wb_com.Sheets(1))
        elif after_sheet_name:
            try:
                ws_pivot.Move(After=wb_com.Sheets(after_sheet_name))
            except Exception:
                pass
        ws_pivot.Activate()

        wb_com.Save()
        wb_com.Close(SaveChanges=False)
        return True
    except Exception:
        try:
            if wb_com is not None:
                wb_com.Close(SaveChanges=False)
        except Exception:
            pass
        return False
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass



def try_add_native_excel_pivot_tin_bao(out_filepath, sheet_name="Pivot_Thoi_Hieu_Tin_Bao"):
    """Tạo PivotTable gốc Excel cho Tin báo (Đơn vị VKS thụ lý x Cảnh báo chi tiết)."""
    return try_add_native_excel_pivot(
        out_filepath=out_filepath,
        data_sheet_name="Danh_Sach_Tin_Bao_Chuan_Hoa",
        pivot_sheet_name=sheet_name,
        table_name="PivotThoiHieuTinBao",
        row_field="Đơn vị VKS thụ lý",
        col_field="Cảnh báo chi tiết",
        val_field="Mã tin báo",
        val_caption="Số lượng vụ việc",
        row_header_caption="ĐƠN VỊ",
        col_header_caption="CẢNH BÁO THỜI HIỆU",
        banner_prefix="DANH SÁCH VỤ VIỆC CẢNH BÁO THỜI HIỆU TRUY CỨU TNHS",
        after_sheet_name="__FIRST__",
        header_row=5,
        sort_desc=True,
        include_col_items={
            "Đã hết thời hiệu truy cứu TNHS",
            "Hết thời hiệu hôm nay",
            "Sắp hết thời hiệu truy cứu TNHS",
        },
    )


def try_add_native_excel_pivot_tin_bao_status(out_filepath, sheet_name="Pivot_Tinh_Trang_Vu_Viec"):
    """Tạo PivotTable gốc Excel cho Tin báo (Đơn vị VKS thụ lý x Tình trạng / Kết quả giải quyết)."""
    return try_add_native_excel_pivot(
        out_filepath=out_filepath,
        data_sheet_name="Danh_Sach_Tin_Bao_Chuan_Hoa",
        pivot_sheet_name=sheet_name,
        table_name="PivotTinhTrangVuViec",
        row_field="Đơn vị VKS thụ lý",
        col_field="Tình trạng / Kết quả giải quyết",
        val_field="Mã tin báo",
        val_caption="Số lượng vụ việc",
        row_header_caption="ĐƠN VỊ",
        col_header_caption="TÌNH TRẠNG GIẢI QUYẾT",
        banner_prefix="THỐNG KÊ TÌNH TRẠNG GIẢI QUYẾT VỤ VIỆC THEO ĐƠN VỊ",
        after_sheet_name="Pivot_Thoi_Hieu_Tin_Bao",
        header_row=5,
        sort_desc=True,
    )



def _infer_case_banner_prefix(records) -> str:
    """Suy luận tiêu đề chuẩn cho Pivot Vụ án dựa trên dữ liệu thời hiệu thực tế."""
    expired_cnt = 0
    upcoming_cnt = 0
    for rec in records or []:
        rem = rec.get("so_ngay_thoi_hieu_con_lai")
        cb = str(rec.get("canh_bao_thoi_hieu") or "").strip().lower()
        if isinstance(rem, (int, float)):
            if rem <= 0:
                expired_cnt += 1
            else:
                upcoming_cnt += 1
        elif cb:
            if "đã hết thời hiệu" in cb or "hết thời hiệu hôm nay" in cb:
                expired_cnt += 1
            elif "sắp hết" in cb or "khẩn cấp" in cb or "rất gấp" in cb or "🔴" in cb or "🟠" in cb or "🟡" in cb:
                upcoming_cnt += 1
    if upcoming_cnt > 0 and expired_cnt == 0:
        return "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS"
    if expired_cnt > 0 and upcoming_cnt == 0:
        return "DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS"
    if upcoming_cnt > 0 and expired_cnt > 0:
        return "DANH SÁCH VỤ ÁN CẢNH BÁO HẾT THỜI HIỆU TRUY CỨU TNHS"
    return "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS"


def try_add_native_excel_pivot_case(
    out_filepath,
    data_sheet_name,
    sheet_name="Pivot_Giai_Doan_VKS",
    banner_prefix=None,
):
    """Tạo PivotTable gốc Excel cho Vụ án (Đơn vị VKS thụ lý x Giai đoạn tố tụng)."""
    header_row = 4 if data_sheet_name == "So_Vu_An_Da_Lam_Giau" else 5
    effective_banner = (banner_prefix or "").strip() or "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS"
    return try_add_native_excel_pivot(
        out_filepath=out_filepath,
        data_sheet_name=data_sheet_name,
        pivot_sheet_name=sheet_name,
        table_name="PivotGiaiDoanVKS",
        row_field="Đơn vị VKS thụ lý",
        col_field="Giai đoạn tố tụng",
        val_field="Mã vụ án",
        val_caption="Số lượng vụ án",
        row_header_caption="ĐƠN VỊ",
        col_header_caption="GIAI ĐOẠN TỐ TỤNG",
        banner_prefix=effective_banner,
        after_sheet_name="__FIRST__",
        header_row=header_row,
        sort_desc=True,
    )



def export_tin_bao_to_excel(records, out_filepath):
    """Xuất file Excel chuẩn hóa Danh sách Tin báo về tội phạm (hỗ trợ cả 35 cột đơn file và 36 cột hợp nhất đa nguồn)."""
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    wb_out = openpyxl.Workbook()

    ws1 = wb_out.active
    ws1.title = "Danh_Sach_Tin_Bao_Chuan_Hoa"
    ws1.views.sheetView[0].showGridLines = True

    has_sources = bool(records and any(r.get("nguon_du_lieu") for r in records))

    cols_config_base = [
        ("stt", "STT", 7, "center", "1E3A8A"),
        ("ma_tin_bao", "Mã tin báo", 18, "center", "1E3A8A"),
        ("loai_tin", "Loại tin", 12, "center", "1E3A8A"),
        ("nguon_tin", "Phân loại nguồn tin", 16, "center", "1E3A8A"),
        ("tinh_tiet_phuc_tap", "Phức tạp", 10, "center", "1E3A8A"),

        ("nguoi_bao_tin", "Người / Cơ quan báo tin", 24, "left", "1E40AF"),
        ("nguoi_bi_to_giac", "Người / Đối tượng bị tố giác", 24, "left", "1E40AF"),
        ("cccd_nguoi_bao", "CCCD / Định danh", 16, "center", "1E40AF"),
        ("sdt_nguoi_bao", "Số điện thoại", 14, "center", "1E40AF"),
        ("dia_chi_nguoi_bao", "Địa chỉ người báo", 25, "left", "1E40AF"),

        ("thoi_gian_dia_diem", "Thời gian & Địa điểm", 22, "left", "0F766E"),
        ("noi_dung_tin_bao", "Nội dung tóm tắt nguồn tin", 38, "left", "0F766E"),
        ("dieu_luat", "Thông tin điều luật / Tội danh", 30, "left", "0F766E"),
        ("chuong_toi", "Chương BLHS", 24, "left", "0F766E"),
        ("muc_do_nghiem_trong", "Mức độ tội", 16, "center", "0F766E"),

        ("don_vi_tiep_nhan", "Đơn vị tiếp nhận ban đầu", 24, "left", "0369A1"),
        ("ngay_tiep_nhan_tin", "Ngày tiếp nhận tin", 14, "center", "0369A1"),
        ("ngay_cqdt_nhan", "Ngày CQĐT thụ lý", 14, "center", "0369A1"),
        ("dieu_tra_vien", "Điều tra viên (ĐTV)", 20, "left", "0369A1"),
        ("ngay_vks_nhan", "Ngày VKS tiếp nhận", 14, "center", "0369A1"),
        ("so_thu_ly", "Số thụ lý (Số TL)", 14, "center", "0369A1"),
        ("ngay_vks_thu_ly", "Ngày VKS thụ lý", 14, "center", "0369A1"),
        ("vks_thu_ly", "Đơn vị VKS thụ lý", 24, "left", "0369A1"),

        ("ksv_chinh", "Kiểm sát viên thụ lý chính", 22, "left", "5B21B6"),
        ("ksv_phoi_hop", "KSV phối hợp / giúp việc", 20, "left", "5B21B6"),
        ("don_vi_giai_quyet", "Đơn vị giải quyết", 20, "left", "5B21B6"),

        ("thoi_han_tu_ngay", "Thời hạn từ ngày", 14, "center", "991B1B"),
        ("thoi_han_den_ngay", "Thời hạn đến ngày", 14, "center", "991B1B"),
        ("so_ngay_con_lai", "Số ngày còn lại", 15, "center", "991B1B"),
        ("muc_do_khan_cap", "Cảnh báo tiến độ / Thời hạn", 25, "left", "991B1B"),
        ("ket_qua_giai_quyet", "Tình trạng / Kết quả giải quyết", 18, "center", "991B1B"),

        ("ngay_tam_dinh_chi", "Ngày tạm đình chỉ", 14, "center", "991B1B"),
        ("ly_do_tam_dinh_chi", "Lý do tạm đình chỉ", 24, "left", "334155"),
        ("ngay_het_thoi_hieu", "Ngày hết thời hiệu truy cứu", 16, "center", "991B1B"),
        ("so_ngay_con_lai_thoi_hieu", "Số ngày còn lại thời hiệu", 15, "center", "991B1B"),
        ("canh_bao_thoi_hieu", "Cảnh báo tiến độ / Khẩn cấp", 25, "center", "991B1B"),
        ("canh_bao_chi_tiet_thoi_hieu", "Cảnh báo chi tiết", 25, "center", "991B1B"),
        ("ghi_chu", "Ghi chú", 20, "left", "334155"),
    ]

    if has_sources:
        cols_config = [
            ("stt", "STT", 7, "center", "1E3A8A"),
            ("nguon_du_lieu", "Nguồn dữ liệu đối chiếu", 30, "left", "1E3A8A"),
        ] + [c for c in cols_config_base if c[0] != "stt"]
        groups_config = [
            ("A4:F4", "1. NHẬN DIỆN, ĐỐI CHIẾU & NGUỒN TIN", "1E3A8A", "E0E7FF"),
            ("G4:K4", "2. NGƯỜI BÁO TIN & ĐỐI TƯỢNG BỊ TỐ GIÁC", "1E40AF", "DBEAFE"),
            ("L4:P4", "3. NỘI DUNG NGUỒN TIN & TỘI DANH", "0F766E", "CCFBF1"),
            ("Q4:X4", "4. TIẾP NHẬN & THỤ LÝ KIỂM SÁT", "0369A1", "E0F2FE"),
            ("Y4:AA4", "5. CÁN BỘ KIỂM SÁT THỤ LÝ", "5B21B6", "EDE9FE"),
            ("AB4:AF4", "6. THỜI HẠN & TIẾN ĐỘ GIẢI QUYẾT", "991B1B", "FEE2E2"),
            ("AG4:AM4", "7. TẠM ĐÌNH CHỈ & THỜI HIỆU TRUY CỨU TNHS (ĐẶC BIỆT CHÚ Ý)", "991B1B", "FEE2E2"),
        ]
        freeze_cell = "D6"
        banner_sub = f"BẢNG HỢP NHẤT & ĐỐI CHIẾU ĐA NGUỒN DANH SÁCH TIN BÁO TỐ GIÁC TỘI PHẠM QLAHS (Tổng hợp {len(records):,} tin báo)"
    else:
        cols_config = cols_config_base
        groups_config = [
            ("A4:E4", "1. NHẬN DIỆN & NGUỒN TIN", "1E3A8A", "E0E7FF"),
            ("F4:J4", "2. NGƯỜI BÁO TIN & ĐỐI TƯỢNG BỊ TỐ GIÁC", "1E40AF", "DBEAFE"),
            ("K4:O4", "3. NỘI DUNG NGUỒN TIN & TỘI DANH", "0F766E", "CCFBF1"),
            ("P4:W4", "4. TIẾP NHẬN & THỤ LÝ KIỂM SÁT", "0369A1", "E0F2FE"),
            ("X4:Z4", "5. CÁN BỘ KIỂM SÁT THỤ LÝ", "5B21B6", "EDE9FE"),
            ("AA4:AE4", "6. THỜI HẠN & TIẾN ĐỘ GIẢI QUYẾT", "991B1B", "FEE2E2"),
            ("AF4:AL4", "7. TẠM ĐÌNH CHỈ & THỜI HIỆU TRUY CỨU TNHS (ĐẶC BIỆT CHÚ Ý)", "991B1B", "FEE2E2"),
        ]
        freeze_cell = "C6"
        banner_sub = f"BẢNG TỔNG HỢP & CHUẨN HÓA DANH SÁCH TIN BÁO TỐ GIÁC TỘI PHẠM QLAHS (Tổng hợp {len(records):,} tin báo)"

    max_col_letter = get_column_letter(len(cols_config))

    ws1.row_dimensions[1].height = 28
    ws1.row_dimensions[2].height = 20
    ws1.row_dimensions[3].height = 10
    ws1.row_dimensions[4].height = 26
    ws1.row_dimensions[5].height = 32

    # Banner Header
    ws1.merge_cells(f"A1:{max_col_letter}1")
    cell_b1 = ws1["A1"]
    cell_b1.value = "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH"
    cell_b1.font = Font(name="Segoe UI", size=15, bold=True, color="FFFFFF")
    cell_b1.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    cell_b1.alignment = Alignment(horizontal="center", vertical="center")

    ws1.merge_cells(f"A2:{max_col_letter}2")
    cell_b2 = ws1["A2"]
    time_stamp_full = datetime.now().strftime("%d/%m/%Y %H:%M")
    cell_b2.value = f"{banner_sub} - Xuất ngày: {time_stamp_full}"
    cell_b2.font = Font(name="Segoe UI", size=10, italic=True, color="E0E7FF")
    cell_b2.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    cell_b2.alignment = Alignment(horizontal="center", vertical="center")

    # Dòng nhóm 4
    for rng, gtitle, bg_c, fg_c in groups_config:
        ws1.merge_cells(rng)
        first_c = ws1[rng.split(":")[0]]
        first_c.value = gtitle
        first_c.font = Font(name="Segoe UI", size=10, bold=True, color=bg_c)
        first_c.fill = PatternFill(start_color=fg_c, end_color=fg_c, fill_type="solid")
        first_c.alignment = Alignment(horizontal="center", vertical="center")
        set_range_border(ws1, rng)

    # Dòng 5: Chi tiết các cột
    for c_idx, (_, col_title, width, _, bg_c) in enumerate(cols_config, start=1):
        c = ws1.cell(row=5, column=c_idx)
        c.value = col_title
        c.font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        col_letter = get_column_letter(c_idx)
        ws1.column_dimensions[col_letter].width = width

    # Ghi dữ liệu dòng 6 trở đi
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    font_data = Font(name="Segoe UI", size=9)
    font_data_bold = Font(name="Segoe UI", size=9, bold=True)

    fill_even = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_odd = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_overdue = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_urgent = PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid")
    fill_warning = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    fill_safe = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")

    for r_idx, rec in enumerate(records, start=6):
        ws1.row_dimensions[r_idx].height = 22
        base_fill = fill_even if (r_idx % 2 == 0) else fill_odd
        urg = rec.get("muc_do_khan_cap", "")

        for c_idx, (col_key, _, _, align, _) in enumerate(cols_config, start=1):
            c = ws1.cell(row=r_idx, column=c_idx)
            val = rec.get(col_key, "")
            c.border = cell_border
            c.font = font_data
            c.alignment = Alignment(horizontal=align, vertical="center")

            # 1. Định dạng Ngày tháng chuẩn Excel DD/MM/YYYY cho tất cả các cột ngày
            if col_key in ("ngay_tiep_nhan_tin", "ngay_cqdt_nhan", "ngay_vks_nhan", "ngay_vks_thu_ly",
                           "thoi_han_tu_ngay", "thoi_han_den_ngay", "ngay_tam_dinh_chi", "ngay_het_thoi_hieu"):
                dt_obj = parse_date_safely(val)
                if dt_obj:
                    c.value = dt_obj
                    c.number_format = "DD/MM/YYYY"
                else:
                    c.value = str(val or "")
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.fill = base_fill

            # 2. Cột Cảnh báo tiến độ / Thời hạn giải quyết (Group 6)
            elif col_key == "muc_do_khan_cap":
                c.value = str(val or "")
                c.font = font_data_bold
                c.alignment = Alignment(horizontal="center", vertical="center")
                val_s = str(val or "")
                if "🔴" in val_s or "quá hạn" in val_s.lower():
                    c.fill = fill_overdue
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
                elif "🟠" in val_s or "khẩn cấp" in val_s.lower():
                    c.fill = fill_urgent
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="C2410C")
                elif "🟡" in val_s or "cảnh báo" in val_s.lower():
                    c.fill = fill_warning
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="854D0E")
                elif "🟢" in val_s:
                    c.fill = fill_safe
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="166534")
                else:
                    c.fill = base_fill

            elif col_key == "so_ngay_con_lai":
                c.value = str(val or "")
                c.font = font_data_bold
                c.alignment = Alignment(horizontal="center", vertical="center")
                if "-" in str(val) or "quá" in str(val).lower():
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="DC2626")
                c.fill = base_fill

            # 3. Cột Số ngày còn lại thời hiệu TNHS (Group 7)
            elif col_key == "so_ngay_con_lai_thoi_hieu":
                c.value = str(val or "")
                c.font = font_data_bold
                c.alignment = Alignment(horizontal="center", vertical="center")
                val_s = str(val or "").lower()
                if "quá" in val_s or "-" in val_s:
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
                    c.fill = fill_overdue
                elif "còn" in val_s:
                    m_d = re.search(r'\b(\d+)\b', val_s)
                    if m_d and int(m_d.group(1)) <= 30:
                        c.fill = fill_warning
                        c.font = Font(name="Segoe UI", size=9, bold=True, color="854D0E")
                    else:
                        c.fill = base_fill
                else:
                    c.fill = base_fill

            # 4. Cột Cảnh báo thời hiệu & Cảnh báo chi tiết (Group 7)
            elif col_key in ("canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu"):
                c.value = str(val or "")
                c.alignment = Alignment(horizontal="center", vertical="center")
                val_s = str(val or "")
                if "🔴" in val_s or "quá hạn" in val_s.lower() or "đã hết" in val_s.lower():
                    c.fill = fill_overdue
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
                elif "🟠" in val_s or "khẩn cấp" in val_s.lower() or "rất gấp" in val_s.lower():
                    c.fill = fill_urgent
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="C2410C")
                elif "🟡" in val_s or "sắp hết" in val_s.lower():
                    c.fill = fill_warning
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="854D0E")
                elif "🟢" in val_s or "còn" in val_s.lower() or "trong thời hiệu" in val_s.lower():
                    c.fill = fill_safe
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="166534")
                elif "⚠️" in val_s:
                    c.fill = fill_urgent
                    c.font = Font(name="Segoe UI", size=9, bold=True, color="C2410C")
                else:
                    c.fill = base_fill

            else:
                c.value = str(val or "")
                c.fill = base_fill

            if col_key in ("cccd_nguoi_bao", "sdt_nguoi_bao", "so_thu_ly"):
                c.number_format = "@"

    ws1.freeze_panes = freeze_cell
    ws1.auto_filter.ref = f"A5:{max_col_letter}{len(records) + 5}"

    # Sheet 1: Pivot tổng hợp Thời hiệu truy cứu TNHS (Đơn vị VKS x Cảnh báo chi tiết)
    create_tin_bao_thoi_hieu_pivot_sheet(wb_out, records, title="Pivot_Thoi_Hieu_Tin_Bao", index=0)
    # Sheet 2: Pivot tổng hợp Tình trạng giải quyết vụ việc (Đơn vị VKS x Đang giải quyết / Tạm đình chỉ)
    create_tin_bao_status_pivot_sheet(wb_out, records, title="Pivot_Tinh_Trang_Vu_Viec", index=1)
    # Sheet 3: Danh sách gửi đơn vị lọc đúng theo các vụ việc cảnh báo trên Pivot_Thoi_Hieu_Tin_Bao
    dispatch_records = _filter_tin_bao_pivot_warning_records(records)
    create_unit_dispatch_sheet(
        wb_out, dispatch_records, TIN_BAO_UNIT_DISPATCH_COLS,
        banner_prefix="DANH SÁCH VỤ VIỆC CẢNH BÁO THỜI HIỆU TRUY CỨU TNHS",
        sheet_name="Danh_Sach_Gui_Don_Vi", index=2
    )

    wb_out.active = 0
    wb_out.save(out_filepath)
    try_add_native_excel_pivot_tin_bao(out_filepath, sheet_name="Pivot_Thoi_Hieu_Tin_Bao")
    try_add_native_excel_pivot_tin_bao_status(out_filepath, sheet_name="Pivot_Tinh_Trang_Vu_Viec")
    return out_filepath


def build_pivot_case_summary(records):
    """Tính toán ma trận Pivot Table cho Sổ vụ án: Đơn vị VKS thụ lý × Phân loại tội phạm."""
    if not records:
        return {}, [], []

    crime_types_order = ["Ít nghiêm trọng", "Nghiêm trọng", "Rất nghiêm trọng", "Đặc biệt nghiêm trọng"]
    found_types = []
    for r in records:
        lt = r.get("loai_toi", "").strip() or "Chưa phân loại"
        if lt not in found_types:
            found_types.append(lt)

    crime_cols = [c for c in crime_types_order if c in found_types]
    for c in found_types:
        if c not in crime_cols:
            crime_cols.append(c)

    matrix = {}
    for r in records:
        unit = r.get("vks_thu_ly", "").strip() or "Chưa rõ đơn vị"
        lt = r.get("loai_toi", "").strip() or "Chưa phân loại"

        if unit not in matrix:
            matrix[unit] = {
                "total_cases": 0,
                "crimes": {c: 0 for c in crime_cols},
            }
        matrix[unit]["total_cases"] += 1
        if lt not in matrix[unit]["crimes"]:
            matrix[unit]["crimes"][lt] = 0
        matrix[unit]["crimes"][lt] += 1

    sorted_units = sorted(matrix.keys(), key=lambda u: matrix[u]["total_cases"], reverse=True)
    return matrix, crime_cols, sorted_units



def build_pivot_stage_summary(records):
    """Tính toán ma trận Pivot Table: Đơn vị VKS thụ lý × Giai đoạn tố tụng (Điều tra, Truy tố, Sơ thẩm, Phúc thẩm...)."""
    if not records:
        return {}, [], []

    stages_order = ["Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm", "Thi hành án"]
    found_stages = []
    for r in records:
        gd = r.get("giai_doan", "").strip() or "Điều tra"
        if gd not in found_stages:
            found_stages.append(gd)

    active_stages = [s for s in stages_order if s in found_stages]
    for s in found_stages:
        if s not in active_stages:
            active_stages.append(s)

    if not active_stages:
        active_stages = ["Điều tra", "Truy tố", "Sơ thẩm"]

    matrix = {}
    for r in records:
        u = r.get("vks_thu_ly", "").strip() or "Chưa rõ đơn vị VKS"
        gd = r.get("giai_doan", "").strip() or "Điều tra"
        if u not in matrix:
            matrix[u] = {
                "total_cases": 0,
                "stages": {s: 0 for s in active_stages},
            }
        matrix[u]["total_cases"] += 1
        if gd not in matrix[u]["stages"]:
            matrix[u]["stages"][gd] = 0
        matrix[u]["stages"][gd] += 1

    sorted_units = sorted(matrix.keys(), key=lambda u: matrix[u]["total_cases"], reverse=True)
    return matrix, active_stages, sorted_units



def create_unit_dispatch_sheet(wb, records, cols_spec, banner_prefix, sheet_name="Danh_Sach_Gui_Don_Vi", index=None):
    """
    Tạo Sheet danh sách rút gọn gồm các cột thông tin chi tiết cần thiết để gửi cho các đơn vị.
    - Dòng 1: Tiêu đề danh sách gộp ô từ cột A đến cột cuối (cập nhật ngày giờ thực tế).
    - Dòng 2: Tiêu đề cột có AutoFilter và định dạng bảng xanh dương chuyên nghiệp.
    - Dòng 3+: Dữ liệu chi tiết xen kẽ màu nền, chuẩn hóa ngày tháng Excel.
    """
    ws = wb.create_sheet(title=sheet_name, index=index)
    ws.views.sheetView[0].showGridLines = True

    max_col_letter = get_column_letter(len(cols_spec))

    now = datetime.now()
    time_str = f"{now.hour}H{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"
    banner_txt = f"{banner_prefix} CẬP NHẬT LÚC {time_str}"

    ws.merge_cells(f"A1:{max_col_letter}1")
    c_banner = ws.cell(row=1, column=1, value=banner_txt)
    c_banner.font = Font(name="Calibri", size=12, bold=True, color="000000")
    c_banner.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    # Dòng 2: Tiêu đề cột
    ws.row_dimensions[2].height = 24
    for c_idx, (key, title, width, align) in enumerate(cols_spec, start=1):
        c = ws.cell(row=2, column=c_idx, value=title)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
        ws.column_dimensions[get_column_letter(c_idx)].width = width

    # Dòng 3+: Dữ liệu (sắp xếp A-Z theo tên Đơn vị VKS thụ lý)
    sorted_records = sorted(records, key=lambda r: str(r.get("vks_thu_ly") or "").strip().lower())
    for r_idx, rec in enumerate(sorted_records, start=1):
        row_num = 2 + r_idx
        ws.row_dimensions[row_num].height = 20
        bg_clr = "D9E1F2" if r_idx % 2 == 1 else "FFFFFF"
        fill_row = PatternFill(start_color=bg_clr, end_color=bg_clr, fill_type="solid")

        for c_idx, (key, title, width, align) in enumerate(cols_spec, start=1):
            if key == "stt":
                val = r_idx
            else:
                val = rec.get(key, "")

            cell = ws.cell(row=row_num, column=c_idx)
            if "ngay" in key and val and str(val).strip():
                d_obj = parse_date_safely(str(val).strip())
                if d_obj:
                    cell.value = d_obj
                    cell.number_format = "dd/mm/yyyy"
                else:
                    cell.value = str(val).strip()
            else:
                cell.value = val

            cell.font = Font(name="Calibri", size=10, color="0F172A")
            cell.fill = fill_row
            cell.border = thin_border
            cell.alignment = Alignment(horizontal=align, vertical="center")

    last_row = 2 + len(records)
    if records:
        ws.auto_filter.ref = f"A2:{max_col_letter}{last_row}"
    ws.freeze_panes = "A3"
    return ws



def build_executive_master_pivot_summary(records):
    """Tính toán ma trận đa chiều 360° phục vụ Lãnh đạo Viện / Lãnh đạo Phòng."""
    stages_order = ["Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm"]
    found_stages = set()
    for r in records:
        gd = r.get("giai_doan", "").strip() or "Điều tra"
        found_stages.add(gd)

    active_stages = [s for s in stages_order if s in found_stages]
    for s in sorted(found_stages):
        if s not in active_stages and s not in ("Chưa rõ", ""):
            active_stages.append(s)
    if not active_stages:
        active_stages = ["Điều tra", "Truy tố", "Sơ thẩm"]

    unit_stats = {}
    tot_all = len(records)
    for r in records:
        u = r.get("vks_thu_ly", "").strip() or "Chưa rõ đơn vị VKS"
        gd = r.get("giai_doan", "").strip() or "Điều tra"
        urg_raw = (
            str(r.get("muc_do_khan_cap") or "")
            + " "
            + str(r.get("canh_bao_thoi_hieu") or "")
            + " "
            + str(r.get("canh_bao_chi_tiet_thoi_hieu") or "")
        )
        urg = urg_raw.lower()
        st_va = str(r.get("trang_thai_vu_an") or "").lower()
        lt = str(r.get("loai_toi") or "").lower()

        # Số lượng bị can
        tbc_str = str(r.get("tong_bi_can") or "").strip()
        tbc = int(tbc_str) if tbc_str.isdigit() else (1 if r.get("bi_can_dau_vu") else 0)

        if u not in unit_stats:
            unit_stats[u] = {
                "total_cases": 0,
                "total_defendants": 0,
                "stages": {s: 0 for s in active_stages},
                "qua_han": 0,
                "khan_cap": 0,
                "rat_gap": 0,
                "sap_het": 0,
                "binh_thuong": 0,
                "tam_dinh_chi": 0,
                "thieu_ngay": 0,
                "toi_it": 0,
                "toi_nt": 0,
                "toi_rnt": 0,
                "toi_dbnt": 0,
            }

        st = unit_stats[u]
        st["total_cases"] += 1
        st["total_defendants"] += tbc
        if gd not in st["stages"]:
            st["stages"][gd] = 0
        st["stages"][gd] += 1

        # Phân loại rủi ro thời hiệu & tiến độ (Đ.230 BLTTHS & Đ.27 BLHS)
        # ƯU TIÊN KIỂM TRA CẢNH BÁO THỜI HIỆU TRUY CỨU TNHS TRƯỚC HẾT ĐỂ TRÁNH BỊ TẠM ĐÌNH CHỈ NUỐT MẤT
        if _is_missing_thoi_hieu_date_text(urg):
            st["thieu_ngay"] += 1
        elif _is_expired_thoi_hieu_text(urg_raw, urg):
            st["qua_han"] += 1
        elif "🔴" in urg or "khẩn cấp" in urg:
            st["khan_cap"] += 1
        elif "🟠" in urg or "rất gấp" in urg:
            st["rat_gap"] += 1
        elif "🟡" in urg or "sắp hết" in urg:
            st["sap_het"] += 1
        elif "tạm đình chỉ" in st_va or "tạm đình chỉ" in urg or "⏸" in urg:
            st["tam_dinh_chi"] += 1
        elif any(k in st_va or k in urg for k in ("đình chỉ", "xét xử", "hoàn thành", "đã giải quyết", "kết thúc điều tra", "cáo trạng")):
            pass
        else:
            st["binh_thuong"] += 1

        # Phân loại tội danh
        if "ít" in lt:
            st["toi_it"] += 1
        elif "rất" in lt:
            st["toi_rnt"] += 1
        elif "đặc biệt" in lt:
            st["toi_dbnt"] += 1
        elif "nghiêm trọng" in lt:
            st["toi_nt"] += 1

    sorted_units = sorted(unit_stats.keys(), key=lambda x: unit_stats[x]["total_cases"], reverse=True)
    return unit_stats, active_stages, sorted_units, tot_all



def build_executive_tin_bao_pivot_summary(records):
    """Tính toán ma trận đa chiều phục vụ Lãnh đạo Viện / Lãnh đạo Phòng đối với nguồn Tin báo."""
    common_order = ["Khởi tố", "Không khởi tố", "Tạm đình chỉ", "Đang giải quyết", "Chuyển nơi khác", "Không thụ lý", "Đã nhập"]
    found_results = set()
    for r in records:
        kq = r.get("ket_qua_giai_quyet", "").strip() or "Đang giải quyết"
        found_results.add(kq)

    active_outcomes = [x for x in common_order if x in found_results]
    for x in sorted(found_results):
        if x not in active_outcomes:
            active_outcomes.append(x)
    if not active_outcomes:
        active_outcomes = ["Khởi tố", "Không khởi tố", "Tạm đình chỉ", "Đang giải quyết"]

    unit_stats = {}
    tot_all = len(records)
    for r in records:
        u = r.get("vks_thu_ly", "").strip() or "Chưa rõ đơn vị VKS"
        kq = r.get("ket_qua_giai_quyet", "").strip() or "Đang giải quyết"
        urg_raw = (
            str(r.get("muc_do_khan_cap") or "")
            + " "
            + str(r.get("canh_bao_thoi_hieu") or "")
            + " "
            + str(r.get("canh_bao_chi_tiet_thoi_hieu") or "")
        )
        urg = urg_raw.lower()

        if u not in unit_stats:
            unit_stats[u] = {
                "total_tb": 0,
                "outcomes": {k: 0 for k in active_outcomes},
                "qua_han": 0,      # Đã hết thời hiệu truy cứu TNHS
                "khan_cap": 0,     # Còn <= urgent_days ngày
                "rat_gap": 0,      # Còn (urgent_days+1)-very_urgent_days ngày
                "sap_het": 0,      # Còn (very_urgent_days+1)-warning_days ngày
                "binh_thuong": 0,  # Trong thời hiệu / An toàn
                "tam_dinh_chi": 0, # Tạm đình chỉ giải quyết
                "thieu_ngay": 0,   # Cần rà soát bổ sung / thiếu ngày
                "da_giai_quyet": 0 # Khởi tố / Không khởi tố...
            }

        st = unit_stats[u]
        st["total_tb"] += 1
        if kq not in st["outcomes"]:
            st["outcomes"][kq] = 0
        st["outcomes"][kq] += 1

        # Phân loại rủi ro thời hiệu & tiến độ (Đ.230 BLTTHS)
        if _is_missing_thoi_hieu_date_text(urg):
            st["thieu_ngay"] += 1
        elif _is_expired_thoi_hieu_text(urg_raw, urg):
            st["qua_han"] += 1
        elif "🔴" in urg or "khẩn cấp" in urg:
            st["khan_cap"] += 1
        elif "🟠" in urg or "rất gấp" in urg:
            st["rat_gap"] += 1
        elif "🟡" in urg or "sắp hết" in urg:
            st["sap_het"] += 1
        elif "tạm đình chỉ" in kq.lower() or "tạm đình chỉ" in urg:
            st["tam_dinh_chi"] += 1
        elif any(k in kq.lower() for k in ("khởi tố", "không khởi tố", "đã nhập", "chuyển nơi khác", "không thụ lý")):
            st["da_giai_quyet"] += 1
        else:
            st["binh_thuong"] += 1

    sorted_units = sorted(unit_stats.keys(), key=lambda x: unit_stats[x]["total_tb"], reverse=True)
    return unit_stats, active_outcomes, sorted_units, tot_all



def build_officer_assignment_pivot_summary(records, is_tin_bao=False):
    """Tính toán ma trận phân công nghiệp vụ: Lãnh đạo Phòng / KSV x Khối lượng & Tiến độ giải quyết."""
    officer_stats = {}
    tot_all = len(records)
    for r in records:
        if is_tin_bao:
            ksv = str(r.get("ksv_chinh") or "").strip() or "Chưa phân công KSV"
            status = str(r.get("ket_qua_giai_quyet") or "").strip() or "Đang giải quyết"
            urg = str(r.get("muc_do_khan_cap") or "").lower()
        else:
            ksv = str(r.get("can_bo_giai_quyet") or "").strip() or "Chưa phân công KSV"
            status = str(r.get("trang_thai_vu_an") or r.get("giai_doan") or "").strip() or "Đang thụ lý"
            urg = str(r.get("muc_do_khan_cap") or "").lower()

        if ksv not in officer_stats:
            officer_stats[ksv] = {
                "total": 0,
                "qua_han": 0,
                "khan_cap": 0,
                "tam_dinh_chi": 0,
                "hoan_thanh": 0,
                "status_map": {}
            }
        st = officer_stats[ksv]
        st["total"] += 1
        st["status_map"][status] = st["status_map"].get(status, 0) + 1
        if "⚠️" in urg or "hết thời hiệu" in urg or "quá hạn" in urg:
            st["qua_han"] += 1
        elif "🔴" in urg or "khẩn cấp" in urg:
            st["khan_cap"] += 1
        elif "tạm đình chỉ" in status.lower() or "⏸" in urg:
            st["tam_dinh_chi"] += 1
        elif any(k in status.lower() for k in ("xét xử", "đình chỉ", "hoàn thành", "khởi tố", "không khởi tố")):
            st["hoan_thanh"] += 1

    sorted_officers = sorted(officer_stats.keys(), key=lambda x: officer_stats[x]["total"], reverse=True)
    return officer_stats, sorted_officers, tot_all



def create_simple_stage_pivot_sheet(wb, records, title="Pivot_Giai_Doan_VKS", index=None, report_title=None):
    """
    Tạo Sheet Pivot Table tự động theo mẫu bảng tổng hợp của VKS:
    - Tiêu đề gộp dòng 2-3: DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS CẬP NHẬT LÚC ...
    - Hàng: ĐƠN VỊ (Đơn vị VKS thụ lý)
    - Cột: Giai đoạn tố tụng (Điều tra, Truy tố, Sơ thẩm, Phúc thẩm...), TỔNG SỐ VỤ, Tỷ lệ %
    - Dòng cuối: TỔNG CỘNG
    """
    matrix, active_stages, sorted_units = build_pivot_stage_summary(records)
    tot_all = len(records)

    ws = wb.create_sheet(title=title, index=index)
    ws.views.sheetView[0].showGridLines = True

    NAVY = "07172C"
    NAVY_LIGHT = "0F2942"
    WHITE = "FFFFFF"
    BORDER_CLR = "CBD5E1"
    ZEBRA_BG = "F8FAFC"

    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )
    double_bottom_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="double", color="0F172A"),
    )

    col_gt = len(active_stages) + 2
    col_pct = col_gt + 1
    last_col_letter = get_column_letter(col_pct)

    # Dòng 2-3: Tiêu đề bảng tổng hợp gộp từ cột A đến cột cuối (Tỷ lệ %)
    now = datetime.now()
    if not report_title:
        time_str = f"{now.hour}H{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"
        report_title = f"DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS CẬP NHẬT LÚC {time_str}"

    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 22
    ws.merge_cells(f"A2:{last_col_letter}3")
    c_title = ws.cell(row=2, column=1, value=report_title)
    c_title.font = Font(name="Calibri", size=13, bold=True, color="000000")
    c_title.alignment = Alignment(horizontal="center", vertical="center")

    # Dòng 4: ĐƠN VỊ | [Stages...] | TỔNG SỐ VỤ | Tỷ lệ %
    ws.row_dimensions[4].height = 26
    c_rl = ws.cell(row=4, column=1, value="ĐƠN VỊ")
    c_rl.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    c_rl.fill = PatternFill(start_color=NAVY_LIGHT, end_color=NAVY_LIGHT, fill_type="solid")
    c_rl.alignment = Alignment(horizontal="left", vertical="center")
    c_rl.border = thin_border

    for idx_s, s in enumerate(active_stages, 2):
        c = ws.cell(row=4, column=idx_s, value=s)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    c_gt = ws.cell(row=4, column=col_gt, value="TỔNG SỐ VỤ")
    c_gt.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    c_gt.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    c_gt.alignment = Alignment(horizontal="center", vertical="center")
    c_gt.border = thin_border

    c_pct_h = ws.cell(row=4, column=col_pct, value="Tỷ lệ %")
    c_pct_h.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    c_pct_h.fill = PatternFill(start_color="047857", end_color="047857", fill_type="solid")
    c_pct_h.alignment = Alignment(horizontal="center", vertical="center")
    c_pct_h.border = thin_border

    # Data rows
    cur_row = 5
    for u_idx, u in enumerate(sorted_units, 1):
        ws.row_dimensions[cur_row].height = 22
        st = matrix[u]
        pct = (st["total_cases"] / tot_all * 100) if tot_all > 0 else 0.0
        bg_c = ZEBRA_BG if u_idx % 2 == 0 else WHITE

        c_u = ws.cell(row=cur_row, column=1, value=u)
        c_u.font = Font(name="Calibri", size=11)
        c_u.alignment = Alignment(horizontal="left", vertical="center")
        c_u.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_u.border = thin_border

        for idx_s, s in enumerate(active_stages, 2):
            v = st["stages"].get(s, 0)
            c = ws.cell(row=cur_row, column=idx_s, value=v if v > 0 else "")
            c.font = Font(name="Calibri", size=11, bold=(v > 0))
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
            c.border = thin_border

        c_tot = ws.cell(row=cur_row, column=col_gt, value=st["total_cases"])
        c_tot.font = Font(name="Calibri", size=11, bold=True, color="1E3A8A")
        c_tot.alignment = Alignment(horizontal="right", vertical="center")
        c_tot.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_tot.border = thin_border

        c_p = ws.cell(row=cur_row, column=col_pct, value=f"{pct:.1f}%")
        c_p.font = Font(name="Calibri", size=11)
        c_p.alignment = Alignment(horizontal="right", vertical="center")
        c_p.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        c_p.border = thin_border

        cur_row += 1

    # TỔNG CỘNG row
    ws.row_dimensions[cur_row].height = 26
    c_gt_label = ws.cell(row=cur_row, column=1, value="TỔNG CỘNG")
    c_gt_label.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    c_gt_label.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    c_gt_label.alignment = Alignment(horizontal="left", vertical="center")
    c_gt_label.border = double_bottom_border

    for idx_s, s in enumerate(active_stages, 2):
        tot_s = sum(matrix[u]["stages"].get(s, 0) for u in sorted_units)
        c = ws.cell(row=cur_row, column=idx_s, value=tot_s)
        c.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = double_bottom_border

    c_all_gt = ws.cell(row=cur_row, column=col_gt, value=tot_all)
    c_all_gt.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    c_all_gt.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    c_all_gt.alignment = Alignment(horizontal="right", vertical="center")
    c_all_gt.border = double_bottom_border

    c_all_pct = ws.cell(row=cur_row, column=col_pct, value="100.0%")
    c_all_pct.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    c_all_pct.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    c_all_pct.alignment = Alignment(horizontal="right", vertical="center")
    c_all_pct.border = double_bottom_border

    # Adjust column widths
    ws.column_dimensions["A"].width = 38
    for idx_s in range(2, col_pct + 1):
        col_letter = get_column_letter(idx_s)
        ws.column_dimensions[col_letter].width = 16

    ws.freeze_panes = "B5"
    return ws


def create_tin_bao_status_pivot_sheet(
    wb,
    records,
    title="Pivot_Tinh_Trang_Vu_Viec",
    index=1,
    report_title=None,
):
    """Tạo Sheet Pivot Table thống kê Tình trạng giải quyết vụ việc (Đang giải quyết / Tạm đình chỉ...) theo Đơn vị VKS."""
    if not records:
        return None

    def _norm_status_label(rec):
        raw = str(rec.get("ket_qua_giai_quyet") or "").strip()
        low = raw.lower()
        if "tạm đình chỉ" in low or "tam dinh chi" in low:
            return "Tạm đình chỉ"
        if "đang giải quyết" in low or "dang giai quyet" in low or "đang xử lý" in low:
            return "Đang giải quyết"
        return raw or "Đang giải quyết"

    unit_status = {}
    all_statuses = set()
    for rec in records:
        u = str(rec.get("vks_thu_ly") or "Chưa phân loại đơn vị").strip()
        st = _norm_status_label(rec)
        all_statuses.add(st)
        if u not in unit_status:
            unit_status[u] = {}
        unit_status[u][st] = unit_status[u].get(st, 0) + 1

    preferred = ["Đang giải quyết", "Tạm đình chỉ"]
    ordered_statuses = [s for s in preferred if s in all_statuses] + sorted(
        s for s in all_statuses if s not in preferred
    )

    sorted_units = sorted(
        unit_status.keys(),
        key=lambda u: sum(unit_status[u].values()),
        reverse=True,
    )

    ws = wb.create_sheet(title=title, index=index)
    ws.views.sheetView[0].showGridLines = True

    NAVY_LIGHT = "0F2942"
    RED_HEADER = "DC2626"
    WHITE = "FFFFFF"
    BORDER_CLR = "CBD5E1"
    ZEBRA_BG = "F8FAFC"

    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )
    double_bottom_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="double", color="0F172A"),
    )

    now = datetime.now()
    if not report_title:
        time_str = f"{now.hour}H{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"
        report_title = f"THỐNG KÊ TÌNH TRẠNG GIẢI QUYẾT VỤ VIỆC CẬP NHẬT LÚC {time_str}"

    total_cols = len(ordered_statuses) + 2
    last_col_letter = get_column_letter(total_cols)
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 22
    ws.merge_cells(f"A2:{last_col_letter}3")
    c_title = ws.cell(row=2, column=1, value=report_title)
    c_title.font = Font(name="Calibri", size=13, bold=True, color="B91C1C")
    c_title.alignment = Alignment(horizontal="center", vertical="center")

    headers = [("ĐƠN VỊ", NAVY_LIGHT, "left")]
    for st in ordered_statuses:
        headers.append((st, "1E3A8A", "center"))
    headers.append(("TỔNG CỘNG", RED_HEADER, "center"))

    ws.row_dimensions[4].height = 30
    for idx_c, (h_text, bg_hex, h_align) in enumerate(headers, 1):
        c = ws.cell(row=4, column=idx_c, value=h_text)
        c.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        c.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
        c.border = thin_border

    cur_row = 5
    for idx_r, u in enumerate(sorted_units):
        ws.row_dimensions[cur_row].height = 21
        row_bg = ZEBRA_BG if idx_r % 2 == 1 else WHITE
        row_fill = PatternFill(start_color=row_bg, end_color=row_bg, fill_type="solid")

        c_u = ws.cell(row=cur_row, column=1, value=u)
        c_u.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        c_u.fill = row_fill
        c_u.alignment = Alignment(horizontal="left", vertical="center")
        c_u.border = thin_border

        row_tot = 0
        for col_offset, st in enumerate(ordered_statuses, 2):
            cnt = unit_status[u].get(st, 0)
            row_tot += cnt
            c_v = ws.cell(row=cur_row, column=col_offset, value=cnt)
            c_v.font = Font(name="Calibri", size=10, color="0F172A")
            c_v.fill = row_fill
            c_v.alignment = Alignment(horizontal="center", vertical="center")
            c_v.number_format = "#,##0"
            c_v.border = thin_border

        c_tot = ws.cell(row=cur_row, column=total_cols, value=row_tot)
        c_tot.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
        c_tot.fill = row_fill
        c_tot.alignment = Alignment(horizontal="center", vertical="center")
        c_tot.number_format = "#,##0"
        c_tot.border = double_bottom_border if idx_r == len(sorted_units) - 1 else thin_border
        cur_row += 1

    ws.row_dimensions[cur_row].height = 24
    tot_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    c_lbl = ws.cell(row=cur_row, column=1, value="TỔNG CỘNG")
    c_lbl.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    c_lbl.fill = tot_fill
    c_lbl.alignment = Alignment(horizontal="left", vertical="center")
    c_lbl.border = double_bottom_border

    grand_tot = 0
    for col_offset, st in enumerate(ordered_statuses, 2):
        col_sum = sum(unit_status[u].get(st, 0) for u in sorted_units)
        grand_tot += col_sum
        c_s = ws.cell(row=cur_row, column=col_offset, value=col_sum)
        c_s.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        c_s.fill = tot_fill
        c_s.alignment = Alignment(horizontal="center", vertical="center")
        c_s.number_format = "#,##0"
        c_s.border = double_bottom_border

    c_gt = ws.cell(row=cur_row, column=total_cols, value=grand_tot)
    c_gt.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
    c_gt.fill = tot_fill
    c_gt.alignment = Alignment(horizontal="center", vertical="center")
    c_gt.number_format = "#,##0"
    c_gt.border = double_bottom_border

    ws.column_dimensions["A"].width = 30
    for col_offset in range(2, total_cols + 1):
        ws.column_dimensions[get_column_letter(col_offset)].width = 22
    ws.freeze_panes = "B5"
    return ws



def create_case_risk_statute_pivot_sheet(wb, records, title="Ma_Tran_Rui_Ro_Thoi_Hieu", index=None):
    """
    Tạo Sheet Ma trận Rủi ro Thời hiệu truy cứu TNHS & Khẩn cấp dành cho Vụ án (Điều 230 BLTTHS & Điều 27 BLHS):
    Đơn vị VKS thụ lý x Phân loại mức độ khẩn cấp & thời hiệu.
    """
    unit_stats, _, sorted_units, tot_all = build_executive_master_pivot_summary(records)

    ws = wb.create_sheet(title=title, index=index)
    ws.views.sheetView[0].showGridLines = True

    # 1. Title Banner
    ws.merge_cells("A1:J1")
    t1 = ws["A1"]
    t1.value = "MA TRẬN GIÁM SÁT RỦI RO THỜI HIỆU TRUY CỨU TNHS & TIẾN ĐỘ VỤ ÁN (THEO Đ.230 BLTTHS & Đ.27 BLHS)"
    t1.font = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
    t1.fill = PatternFill(start_color="7F1D1D", end_color="7F1D1D", fill_type="solid")
    t1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:J2")
    t2 = ws["A2"]
    t2.value = f"★ Báo cáo rà soát chuyên sâu các vụ án tạm đình chỉ, sắp hết hạn & hết thời hiệu - Toàn viện: {tot_all:,} vụ án ★"
    t2.font = Font(name="Segoe UI", size=10, bold=True, color="047857")
    t2.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    t2.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    cell_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )
    double_bottom_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="double", color="0F172A")
    )

    u_days, vu_days, w_days = _get_warning_thresholds()
    risk_headers = [
        ("STT", 6), ("Đơn vị VKS thụ lý", 34), ("Tổng số vụ", 14),
        ("Hết thời hiệu ⚠️ (Đ.230)", 24), (f"🔴 Khẩn cấp (≤{u_days} ngày)", 20), (f"🟠 Rất gấp ({u_days + 1}-{vu_days} ngày)", 20),
        (f"🟡 Sắp hết ({vu_days + 1}-{w_days} ngày)", 20), (f"🟢 Trong hạn (>{w_days} ngày)", 20), ("⏸️ Tạm đình chỉ", 18), ("Tỷ lệ %", 12)
    ]
    ws.row_dimensions[4].height = 26
    for i, (h, w) in enumerate(risk_headers, start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="991B1B", end_color="991B1B", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = cell_border
        ws.column_dimensions[get_column_letter(i)].width = w

    for u_idx, u in enumerate(sorted_units, start=1):
        curr_row = 4 + u_idx
        ws.row_dimensions[curr_row].height = 22
        st = unit_stats[u]
        pct = (st["total_cases"] / tot_all * 100) if tot_all else 0
        bg_row = "F8FAFC" if u_idx % 2 == 0 else "FFFFFF"
        vals = [
            u_idx, u, st["total_cases"],
            st["qua_han"] or "", st["khan_cap"] or "", st["rat_gap"] or "",
            st["sap_het"] or "", st["binh_thuong"] or "", st["tam_dinh_chi"] or "",
            f"{pct:.1f}%"
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell_item = ws.cell(row=curr_row, column=c_idx, value=val)
            cell_item.border = cell_border
            align = "left" if c_idx == 2 else "center"
            cell_item.alignment = Alignment(horizontal=align, vertical="center")
            cell_item.fill = PatternFill(start_color=bg_row, end_color=bg_row, fill_type="solid")
            if c_idx == 4 and st["qua_han"] > 0:
                cell_item.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                cell_item.font = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
            elif c_idx == 5 and st["khan_cap"] > 0:
                cell_item.fill = PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")
                cell_item.font = Font(name="Segoe UI", size=9, bold=True, color="DC2626")

    tot_r_idx = 5 + len(sorted_units)
    ws.row_dimensions[tot_r_idx].height = 26
    tot_vals = [
        "∑", "TỔNG CỘNG TOÀN VIỆN", tot_all,
        sum(unit_stats[u]["qua_han"] for u in sorted_units),
        sum(unit_stats[u]["khan_cap"] for u in sorted_units),
        sum(unit_stats[u]["rat_gap"] for u in sorted_units),
        sum(unit_stats[u]["sap_het"] for u in sorted_units),
        sum(unit_stats[u]["binh_thuong"] for u in sorted_units),
        sum(unit_stats[u]["tam_dinh_chi"] for u in sorted_units),
        "100.0%"
    ]
    for c_idx, val in enumerate(tot_vals, start=1):
        cell_item = ws.cell(row=tot_r_idx, column=c_idx, value=val)
        cell_item.border = double_bottom_border
        cell_item.font = Font(name="Segoe UI", size=9, bold=True, color="0F172A")
        cell_item.fill = PatternFill(start_color="FCA5A5", end_color="FCA5A5", fill_type="solid")
        cell_item.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center")

    ws.freeze_panes = "C5"
    return ws



def create_executive_pivot_sheet(wb, records, title_prefix="BÁO CÁO TỔNG QUAN MA TRẬN PIVOT", title="Tong_Quan_Pivot_Lanh_Dao", index=None):
    """
    Tạo Sheet Báo cáo Tổng quan Pivot Table đa chiều phục vụ Lãnh đạo Viện / Lãnh đạo Phòng:
    - Bảng 1: Bảng Pivot gọn Đơn vị VKS × Giai đoạn tố tụng (Đúng y như mẫu người dùng yêu cầu).
    - Bảng 2: Ma trận đa chiều toàn diện 360° (Giai đoạn + Thời hiệu khẩn cấp + Phân loại tội danh + Số bị can).
    """
    unit_stats, active_stages, sorted_units, tot_all = build_executive_master_pivot_summary(records)

    ws = wb.create_sheet(title=title, index=index)
    ws.views.sheetView[0].showGridLines = True

    NAVY = "07172C"
    NAVY_LIGHT = "0F2942"
    BLUE = "0B2545"
    GOLD = "FBBF24"
    WHITE = "FFFFFF"
    BORDER_CLR = "CBD5E1"
    ZEBRA_BG = "F8FAFC"

    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )
    double_bottom_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="double", color="0F172A"),
    )

    # 1. Header Banner Lãnh Đạo
    ws.merge_cells("A1:R1")
    ws["A1"] = "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH"
    ws["A1"].font = Font(name="Segoe UI", size=12, bold=True, color=GOLD)
    ws["A1"].fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:R2")
    ws["A2"] = f"{title_prefix.upper()}"
    ws["A2"].font = Font(name="Segoe UI", size=14, bold=True, color=WHITE)
    ws["A2"].fill = PatternFill(start_color=BLUE, end_color=BLUE, fill_type="solid")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 34

    ws.merge_cells("A3:R3")
    ws["A3"] = f"★ Báo cáo số liệu quản lý điều hành & rà soát đối chiếu toàn Viện - Tổng số: {tot_all:,} vụ án ★"
    ws["A3"].font = Font(name="Segoe UI", size=10, bold=True, color="047857")
    ws["A3"].fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 24

    # 2. BẢNG 1: PIVOT THEO ĐƠN VỊ VKS VÀ GIAI ĐOẠN TỐ TỤNG (ĐÚNG YÊU CẦU NGƯỜI DÙNG)
    b1_last_col = get_column_letter(len(active_stages) + 4)
    ws.merge_cells(f"A5:{b1_last_col}5")
    ws["A5"] = "🏛️ BẢNG 1: PIVOT THEO ĐƠN VỊ VKS VÀ TIẾN TRÌNH GIAI ĐOẠN TỐ TỤNG (ĐIỀU TRA - TRUY TỐ - SƠ THẨM)"
    ws["A5"].font = Font(name="Segoe UI", size=10, bold=True, color="1E3A8A")
    ws["A5"].fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    ws["A5"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[5].height = 24

    b1_headers = ["STT", "Đơn vị VKS thụ lý (Row Labels)"] + active_stages + ["Grand Total", "Tỷ lệ %"]
    ws.row_dimensions[6].height = 26
    for c_idx, h in enumerate(b1_headers, 1):
        cell = ws.cell(row=6, column=c_idx, value=h)
        cell.font = Font(name="Segoe UI", size=9, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color=NAVY_LIGHT, end_color=NAVY_LIGHT, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    cur_row = 7
    for u_idx, u_name in enumerate(sorted_units, 1):
        ws.row_dimensions[cur_row].height = 22
        st = unit_stats[u_name]
        pct = (st["total_cases"] / tot_all * 100) if tot_all > 0 else 0.0
        bg_row = ZEBRA_BG if u_idx % 2 == 0 else WHITE

        ws.cell(row=cur_row, column=1, value=u_idx).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=cur_row, column=2, value=u_name).alignment = Alignment(horizontal="left", vertical="center")

        col_pos = 3
        for s in active_stages:
            val = st["stages"].get(s, 0)
            c = ws.cell(row=cur_row, column=col_pos, value=val if val > 0 else "")
            c.alignment = Alignment(horizontal="center", vertical="center")
            if val > 0:
                c.font = Font(name="Segoe UI", size=9, bold=True, color="0F172A")
            col_pos += 1

        c_tot = ws.cell(row=cur_row, column=col_pos, value=st["total_cases"])
        c_tot.alignment = Alignment(horizontal="center", vertical="center")
        c_tot.font = Font(name="Segoe UI", size=9, bold=True, color="1E3A8A")

        c_pct = ws.cell(row=cur_row, column=col_pos + 1, value=f"{pct:.1f}%")
        c_pct.alignment = Alignment(horizontal="center", vertical="center")

        for c_i in range(1, len(b1_headers) + 1):
            cell = ws.cell(row=cur_row, column=c_i)
            cell.border = thin_border
            if cell.fill.fill_type is None:
                cell.fill = PatternFill(start_color=bg_row, end_color=bg_row, fill_type="solid")

        cur_row += 1

    # Dòng Grand Total Bảng 1
    ws.row_dimensions[cur_row].height = 26
    ws.cell(row=cur_row, column=1, value="∑").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=cur_row, column=2, value="Grand Total (TỔNG CỘNG CHUNG)").alignment = Alignment(horizontal="center", vertical="center")

    col_pos = 3
    for s in active_stages:
        s_tot = sum(unit_stats[u]["stages"].get(s, 0) for u in sorted_units)
        ws.cell(row=cur_row, column=col_pos, value=s_tot).alignment = Alignment(horizontal="center", vertical="center")
        col_pos += 1

    ws.cell(row=cur_row, column=col_pos, value=tot_all).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=cur_row, column=col_pos + 1, value="100.0%").alignment = Alignment(horizontal="center", vertical="center")

    for c_i in range(1, len(b1_headers) + 1):
        cell = ws.cell(row=cur_row, column=c_i)
        cell.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        cell.border = double_bottom_border

    # 3. BẢNG 2: MA TRẬN TỔNG HỢP TOÀN DIỆN SỐ LIỆU ĐIỀU HÀNH DÀNH CHO LÃNH ĐẠO (ĐIỀU HÀNH 360°)
    cur_row += 3
    b2_title_row = cur_row
    ws.merge_cells(f"A{b2_title_row}:R{b2_title_row}")
    ws[f"A{b2_title_row}"] = "⚖️ BẢNG 2: MA TRẬN ĐA CHIỀU TOÀN DIỆN PHỤC VỤ CÔNG TÁC QUẢN LÝ, CHỈ ĐẠO & ĐIỀU HÀNH (DÀNH CHO LÃNH ĐẠO)"
    ws[f"A{b2_title_row}"].font = Font(name="Segoe UI", size=11, bold=True, color="991B1B")
    ws[f"A{b2_title_row}"].fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    ws[f"A{b2_title_row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[b2_title_row].height = 26

    # Header Cấp 1 (Group Banner Bảng 2)
    cur_row += 1
    g1_row = cur_row
    ws.row_dimensions[g1_row].height = 22

    GROUPS_B2 = [
        ("A", "B", "1. ĐƠN VỊ VKS THỤ LÝ", "0F2942", "FFFFFF"),
        ("C", "E", "2. TIẾN TRÌNH GIAI ĐOẠN TỐ TỤNG", "1E3A8A", "DBEAFE"),
        ("F", "K", "3. CẢNH BÁO THỜI HIỆU & KHẨN CẤP (ĐẶC BIỆT CHÚ Ý)", "991B1B", "FEE2E2"),
        ("L", "O", "4. PHÂN LOẠI TÍNH CHẤT TỘI PHẠM", "166534", "DCFCE7"),
        ("P", "R", "5. TỔNG HỢP BỊ CAN & CƠ CẤU", "581C87", "F3E8FF"),
    ]
    for c_start, c_end, g_title, bg_c, fg_c in GROUPS_B2:
        range_str = f"{c_start}{g1_row}:{c_end}{g1_row}"
        ws.merge_cells(range_str)
        top_cell = ws[f"{c_start}{g1_row}"]
        top_cell.value = g_title
        top_cell.font = Font(name="Segoe UI", size=9, bold=True, color=fg_c)
        top_cell.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        top_cell.alignment = Alignment(horizontal="center", vertical="center")

    # Header Cấp 2 (Columns Header Bảng 2)
    cur_row += 1
    h2_row = cur_row
    ws.row_dimensions[h2_row].height = 26

    COLS_B2 = [
        ("STT", 6, "center", "0F2942"),
        ("Đơn vị VKS thụ lý", 36, "left", "0F2942"),
        ("Điều tra", 11, "center", "1E3A8A"),
        ("Truy tố", 11, "center", "1E3A8A"),
        ("Sơ thẩm", 11, "center", "1E3A8A"),
        ("Quá hạn ⚠️", 13, "center", "991B1B"),
        ("Khẩn cấp 🔴", 13, "center", "991B1B"),
        ("Rất gấp 🟠", 12, "center", "991B1B"),
        ("Sắp hết 🟡", 12, "center", "991B1B"),
        ("Trong hạn 🟢", 13, "center", "991B1B"),
        ("Tạm đình chỉ ⏸️", 14, "center", "991B1B"),
        ("Ít NT", 11, "center", "166534"),
        ("Nghiêm trọng", 13, "center", "166534"),
        ("Rất NT", 11, "center", "166534"),
        ("Đặc biệt NT", 13, "center", "166534"),
        ("Tổng số vụ", 12, "center", "581C87"),
        ("Tổng bị can", 12, "center", "581C87"),
        ("Tỷ lệ %", 11, "center", "581C87"),
    ]

    for c_idx, (col_title, col_w, col_align, col_bg) in enumerate(COLS_B2, 1):
        cell = ws.cell(row=h2_row, column=c_idx, value=col_title)
        cell.font = Font(name="Segoe UI", size=9, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color=col_bg, end_color=col_bg, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        col_letter = get_column_letter(c_idx)
        if ws.column_dimensions[col_letter].width is None or ws.column_dimensions[col_letter].width < col_w:
            ws.column_dimensions[col_letter].width = col_w

    # Điền dữ liệu Bảng 2
    cur_row += 1
    fill_red_light = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_red_bold = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
    fill_amber_light = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    font_amber_bold = Font(name="Segoe UI", size=9, bold=True, color="92400E")

    for u_idx, u_name in enumerate(sorted_units, 1):
        ws.row_dimensions[cur_row].height = 22
        st = unit_stats[u_name]
        pct = (st["total_cases"] / tot_all * 100) if tot_all > 0 else 0.0
        bg_row = ZEBRA_BG if u_idx % 2 == 0 else WHITE

        row_vals = [
            u_idx,
            u_name,
            st["stages"].get("Điều tra", 0) or "",
            st["stages"].get("Truy tố", 0) or "",
            st["stages"].get("Sơ thẩm", 0) or "",
            st["qua_han"] or "",
            st["khan_cap"] or "",
            st["rat_gap"] or "",
            st["sap_het"] or "",
            st["binh_thuong"] or "",
            st["tam_dinh_chi"] or "",
            st["toi_it"] or "",
            st["toi_nt"] or "",
            st["toi_rnt"] or "",
            st["toi_dbnt"] or "",
            st["total_cases"],
            st["total_defendants"],
            f"{pct:.1f}%",
        ]

        for c_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=cur_row, column=c_idx, value=val)
            align = "left" if c_idx == 2 else "center"
            cell.alignment = Alignment(horizontal=align, vertical="center")
            cell.border = thin_border
            cell.fill = PatternFill(start_color=bg_row, end_color=bg_row, fill_type="solid")
            cell.font = Font(name="Segoe UI", size=9)

            if c_idx == 6 and val: # Quá hạn
                cell.fill = fill_red_light
                cell.font = font_red_bold
            elif c_idx == 7 and val: # Khẩn cấp
                cell.fill = fill_amber_light
                cell.font = font_amber_bold
            elif c_idx in (16, 17): # Tổng vụ, tổng bị can
                cell.font = Font(name="Segoe UI", size=9, bold=True, color="0F172A")

        cur_row += 1

    # Dòng Grand Total Bảng 2
    ws.row_dimensions[cur_row].height = 26
    ws.cell(row=cur_row, column=1, value="∑").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=cur_row, column=2, value="Grand Total (TỔNG CỘNG TOÀN VIỆN)").alignment = Alignment(horizontal="center", vertical="center")

    tot_vals = [
        sum(unit_stats[u]["stages"].get("Điều tra", 0) for u in sorted_units),
        sum(unit_stats[u]["stages"].get("Truy tố", 0) for u in sorted_units),
        sum(unit_stats[u]["stages"].get("Sơ thẩm", 0) for u in sorted_units),
        sum(unit_stats[u]["qua_han"] for u in sorted_units),
        sum(unit_stats[u]["khan_cap"] for u in sorted_units),
        sum(unit_stats[u]["rat_gap"] for u in sorted_units),
        sum(unit_stats[u]["sap_het"] for u in sorted_units),
        sum(unit_stats[u]["binh_thuong"] for u in sorted_units),
        sum(unit_stats[u]["tam_dinh_chi"] for u in sorted_units),
        sum(unit_stats[u]["toi_it"] for u in sorted_units),
        sum(unit_stats[u]["toi_nt"] for u in sorted_units),
        sum(unit_stats[u]["toi_rnt"] for u in sorted_units),
        sum(unit_stats[u]["toi_dbnt"] for u in sorted_units),
        tot_all,
        sum(unit_stats[u]["total_defendants"] for u in sorted_units),
        "100.0%",
    ]

    for c_i, val in enumerate(tot_vals, 3):
        ws.cell(row=cur_row, column=c_i, value=val).alignment = Alignment(horizontal="center", vertical="center")

    for c_i in range(1, 19):
        cell = ws.cell(row=cur_row, column=c_i)
        cell.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        cell.border = double_bottom_border

    ws.freeze_panes = "C7"
    return ws



def export_case_records_to_excel(records, out_filepath, banner_prefix=None):
    """Xuất file Excel Sổ vụ án chuyên nghiệp với định dạng ngày tháng chuẩn Excel,
    phân nhóm tiêu đề 2 cấp, tô màu khẩn cấp, bật AutoFilter và cố định dòng cột.
    Bao gồm 4 Sheet:
    - Sheet 1: Tong_Quan_Pivot_Lanh_Dao (Báo cáo Đa Chiều Toàn Diện Lãnh Đạo)
    - Sheet 2: Pivot_Giai_Doan_VKS (Ma Trận Pivot Đơn vị VKS x Giai đoạn tố tụng)
    - Sheet 3: Danh_Sach_Vu_An_Chuan_Hoa (Sổ 26 cột nghiệp vụ chuẩn hóa)
    - Sheet 4: Tong_Hop_Pivot_Table (Bảng phân tích khẩn cấp thời hiệu & tội phạm)
    """
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    for rec in records:
        normalize_case_stage_and_status(rec)

    wb = openpyxl.Workbook()
    effective_banner = (banner_prefix or "").strip() or _infer_case_banner_prefix(records)
    create_simple_stage_pivot_sheet(
        wb,
        records,
        title="Pivot_Giai_Doan_VKS",
        index=0,
        report_title=effective_banner,
    )
    create_unit_dispatch_sheet(
        wb, records, CASE_UNIT_DISPATCH_COLS,
        banner_prefix="DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS",
        sheet_name="Danh_Sach_Gui_Don_Vi", index=1
    )

    ws1 = wb.create_sheet("Danh_Sach_Vu_An_Chuan_Hoa", index=2)
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])
    ws1.views.sheetView[0].showGridLines = True

    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    double_bottom_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="double", color="0F172A"),
    )

    # 26 Cột chuẩn hóa theo đúng cấu trúc nghiệp vụ
    COLUMNS_26 = [
        ("stt", "STT", 6, "center", "0F2942"),
        ("ma_vu_an", "Mã vụ án", 28, "center", "0F2942"),
        ("ten_vu_an", "Tên vụ án / Nội dung / QĐ TĐC", 38, "left", "0F2942"),
        ("tinh_thanh", "Tỉnh / Thành phố", 18, "center", "0F2942"),
        ("so_qd_khoi_to", "Số QĐ khởi tố", 14, "center", "1E3A8A"),
        ("ngay_qd_khoi_to", "Ngày ra QĐ khởi tố", 16, "center", "1E3A8A"),
        ("don_vi_khoi_to", "Đơn vị ra QĐ khởi tố", 30, "left", "1E3A8A"),
        ("so_thu_ly", "Số thụ lý", 14, "center", "0E7490"),
        ("ngay_thu_ly", "Ngày thụ lý", 16, "center", "0E7490"),
        ("loai_thu_ly", "Loại thụ lý", 16, "center", "0E7490"),
        ("vks_thu_ly", "Đơn vị VKS thụ lý", 34, "left", "0E7490"),
        ("ngay_tiep_nhan", "Ngày tiếp nhận hồ sơ", 16, "center", "991B1B"),
        ("thoi_han_giai_quyet", "Thời hạn giải quyết", 16, "center", "991B1B"),
        ("ngay_het_thoi_hieu", "Ngày hết thời hiệu TNHS", 18, "center", "991B1B"),
        ("so_ngay_con_lai", "Số ngày còn lại", 15, "center", "991B1B"),
        ("muc_do_khan_cap", "Mức độ khẩn cấp", 24, "center", "991B1B"),
        ("canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 26, "center", "991B1B"),
        ("bi_can_dau_vu", "Bị can đầu vụ & CCCD", 26, "left", "4C1D95"),
        ("tong_bi_can", "Tổng số bị can", 14, "center", "4C1D95"),
        ("dieu_luat", "Thông tin tội danh / Điều luật", 36, "left", "4C1D95"),
        ("loai_toi", "Phân loại tội", 18, "center", "4C1D95"),
        ("can_bo_thu_ly", "Cán bộ thụ lý", 18, "left", "334155"),
        ("can_bo_giai_quyet", "Cán bộ giải quyết (KSV)", 28, "left", "334155"),
        ("giai_doan", "Giai đoạn tố tụng", 16, "center", "334155"),
        ("trang_thai_vu_an", "Trạng thái vụ án", 22, "center", "334155"),
        ("trang_thai_bieu_mau", "Trạng thái biểu mẫu", 22, "left", "334155"),
    ]

    # Banner Header (Rows 1-3)
    ws1.merge_cells("A1:Z1")
    ws1["A1"] = "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH"
    ws1["A1"].font = Font(name="Segoe UI", size=12, bold=True, color="FBBF24")
    ws1["A1"].fill = PatternFill(start_color="07172C", end_color="07172C", fill_type="solid")
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:Z2")
    ws1["A2"] = "BẢNG CHUẨN HÓA DỮ LIỆU SỔ THỤ LÝ & THEO DÕI THỜI HIỆU TRUY CỨU TNHS"
    ws1["A2"].font = Font(name="Segoe UI", size=15, bold=True, color="FFFFFF")
    ws1["A2"].fill = PatternFill(start_color="0B2545", end_color="0B2545", fill_type="solid")
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 34

    ws1.merge_cells("A3:Z3")
    ws1["A3"] = f"★ Tự động chuẩn hóa dữ liệu QLAHS - Tổng số: {len(records)} vụ án - 100% Bảo mật Offline ★"
    ws1["A3"].font = Font(name="Segoe UI", size=10, bold=True, color="991B1B")
    ws1["A3"].fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    ws1["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[3].height = 24

    # Row 4: Group Header Banners
    GROUP_BANNERS = [
        ("A4:D4", "1. THÔNG TIN VỤ ÁN", "0F2942", "F8FAFC"),
        ("E4:G4", "2. QUYẾT ĐỊNH KHỞI TỐ", "1E3A8A", "DBEAFE"),
        ("H4:K4", "3. THỤ LÝ KIỂM SÁT", "0E7490", "CFFAFE"),
        ("L4:Q4", "4. TIẾN ĐỘ & CẢNH BÁO THỜI HIỆU TNHS (ĐẶC BIỆT CHÚ Ý)", "991B1B", "FEE2E2"),
        ("R4:U4", "5. BỊ CAN & TỘI DANH", "4C1D95", "EDE9FE"),
        ("V4:Z4", "6. PHÂN CÔNG & TRẠNG THÁI TỐ TỤNG", "334155", "F1F5F9"),
    ]
    ws1.row_dimensions[4].height = 24
    for range_str, g_title, bg_color, text_color in GROUP_BANNERS:
        ws1.merge_cells(range_str)
        top_cell = ws1[range_str.split(":")[0]]
        top_cell.value = g_title
        top_cell.font = Font(name="Segoe UI", size=10, bold=True, color=text_color)
        top_cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")
        top_cell.alignment = Alignment(horizontal="center", vertical="center")
        for row_c in ws1[range_str]:
            for c in row_c:
                c.border = thin_border
                c.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")

    # Row 5: Column Headers
    ws1.row_dimensions[5].height = 32
    for col_idx, (k, title, width, align, bg_color) in enumerate(COLUMNS_26, 1):
        cell = ws1.cell(row=5, column=col_idx, value=title)
        cell.font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        col_letter = get_column_letter(col_idx)
        ws1.column_dimensions[col_letter].width = width

    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_slate = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_urgent_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_urgent_amber = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_urgent_yellow = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")

    font_urgent_red = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
    font_urgent_amber = Font(name="Segoe UI", size=9, bold=True, color="92400E")
    font_urgent_yellow = Font(name="Segoe UI", size=9, bold=True, color="854D0E")
    font_regular = Font(name="Segoe UI", size=9, color="0F172A")
    font_bold = Font(name="Segoe UI", size=9, bold=True, color="0F172A")
    font_date = Font(name="Segoe UI", size=9, bold=True, color="1E293B")

    date_field_keys = {"ngay_qd_khoi_to", "ngay_thu_ly", "ngay_tiep_nhan", "thoi_han_giai_quyet", "ngay_het_thoi_hieu"}
    today_date = date.today()

    for r_idx, rec in enumerate(records, 6):
        normalize_case_stage_and_status(rec)
        ws1.row_dimensions[r_idx].height = 24
        base_fill = fill_white if r_idx % 2 == 0 else fill_slate

        d_het_han = parse_date_safely(rec.get("ngay_het_thoi_hieu"))
        days_left = (d_het_han - today_date).days if d_het_han else None

        if days_left is not None:
            if days_left <= 7:
                urgency_fill = fill_urgent_red
                urgency_font = font_urgent_red
            elif days_left <= 15:
                urgency_fill = fill_urgent_amber
                urgency_font = font_urgent_amber
            else:
                urgency_fill = fill_urgent_yellow
                urgency_font = font_urgent_yellow
        else:
            urgency_fill = base_fill
            urgency_font = font_regular

        for c_idx, (k, _, _, align, _) in enumerate(COLUMNS_26, 1):
            cell = ws1.cell(row=r_idx, column=c_idx)
            val = rec.get(k, "")
            cell.border = thin_border

            if k in date_field_keys:
                d_val = parse_date_safely(val)
                if d_val:
                    cell.value = d_val
                    cell.number_format = 'DD/MM/YYYY'
                else:
                    cell.value = str(val or "")
                    cell.number_format = '@'
                cell.font = font_date
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if k == "ngay_het_thoi_hieu":
                    cell.fill = urgency_fill
                    cell.font = urgency_font
                else:
                    cell.fill = base_fill
            elif k in ("so_ngay_con_lai", "muc_do_khan_cap", "canh_bao_thoi_hieu"):
                val_str = str(val or "")
                cell.value = val_str
                cell.number_format = '@'
                cell.alignment = Alignment(horizontal="center", vertical="center")
                val_low = val_str.lower()
                if "⏸" in val_str or "tạm đình chỉ" in val_low:
                    cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="475569")
                elif "⏹" in val_str or "đình chỉ" in val_low:
                    cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="64748B")
                elif "✔" in val_str or "hoàn thành" in val_low or "đã giải quyết" in val_low:
                    cell.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="047857")
                elif "⚖" in val_str or "đã xét xử" in val_low:
                    cell.fill = PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="581C87")
                else:
                    cell.fill = urgency_fill
                    cell.font = urgency_font
            elif k in ("loai_toi",):
                cell.value = str(val or "")
                cell.number_format = '@'
                cell.alignment = Alignment(horizontal="center", vertical="center")
                lt_low = str(val).lower()
                if "rất nghiêm trọng" in lt_low or "đặc biệt" in lt_low:
                    cell.fill = fill_urgent_red
                    cell.font = font_urgent_red
                elif "nghiêm trọng" in lt_low:
                    cell.fill = fill_urgent_amber
                    cell.font = font_urgent_amber
                elif "ít nghiêm trọng" in lt_low:
                    cell.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="1D4ED8")
                else:
                    cell.fill = base_fill
                    cell.font = font_regular
            else:
                cell.value = val
                cell.fill = base_fill
                cell.font = font_bold if k in ("ma_vu_an", "stt", "tong_bi_can") else font_regular
                cell.alignment = Alignment(horizontal=align, vertical="center")
                if k in ("stt", "tong_bi_can") and isinstance(val, int):
                    cell.number_format = '#,##0'
                else:
                    cell.number_format = '@'

    # AutoFilter on row 5 and FreezePanes at C6
    ws1.auto_filter.ref = f"A5:Z{ws1.max_row}"
    ws1.freeze_panes = "C6"

    wb.active = 0
    wb.save(out_filepath)
    try_add_native_excel_pivot_case(
        out_filepath,
        data_sheet_name="Danh_Sach_Vu_An_Chuan_Hoa",
        banner_prefix=effective_banner,
    )





def export_reconciliation_excel(records, out_filepath, banner_prefix=None):
    """Xuất file Excel đối chiếu & rà soát dữ liệu 29 cột chuyên nghiệp,
    bao gồm 5 Sheet:
    - Sheet 1: Tong_Quan_Pivot_Lanh_Dao (Báo cáo Đa Chiều Toàn Diện Lãnh Đạo)
    - Sheet 2: Pivot_Giai_Doan_VKS (Ma Trận Pivot Đơn vị VKS x Giai đoạn tố tụng)
    - Sheet 3: Danh_Sach_Hop_Nhat_Chuan_Hoa (Dữ liệu hợp nhất 29 cột nghiệp vụ)
    - Sheet 4: Bao_Cao_Ra_Soat_Doi_Chieu (Báo cáo phân công Lãnh đạo & đối chiếu)
    - Sheet 5: Tong_Hop_Pivot_Table (Bảng tổng hợp theo đơn vị VKS và loại tội)
    """
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    # Chuẩn hóa sạch toàn bộ tên cán bộ & lãnh đạo (xóa mọi tiền tố PVT, Đ/c, KSV...) ngay từ đầu
    for rec in records:
        normalize_case_stage_and_status(rec)
        if not rec.get("lanh_dao_vien") and not rec.get("lanh_dao_phong"):
            ld_v, ld_p, ksv, cb_tl = split_officers(rec.get("can_bo_giai_quyet", ""), rec.get("can_bo_thu_ly", ""))
            rec["lanh_dao_vien"] = ld_v
            rec["lanh_dao_phong"] = ld_p
            rec["can_bo_giai_quyet"] = ksv
            rec["can_bo_thu_ly"] = cb_tl
        else:
            if rec.get("lanh_dao_vien"):
                rec["lanh_dao_vien"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["lanh_dao_vien"]).split(";")]))
            if rec.get("lanh_dao_phong"):
                rec["lanh_dao_phong"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["lanh_dao_phong"]).split(";")]))
            if rec.get("can_bo_giai_quyet"):
                rec["can_bo_giai_quyet"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["can_bo_giai_quyet"]).split(";")]))
            if rec.get("can_bo_thu_ly"):
                rec["can_bo_thu_ly"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["can_bo_thu_ly"]).split(";")]))

    wb_out = openpyxl.Workbook()
    effective_banner = (banner_prefix or "").strip() or _infer_case_banner_prefix(records)
    create_simple_stage_pivot_sheet(
        wb_out,
        records,
        title="Pivot_Giai_Doan_VKS",
        index=0,
        report_title=effective_banner,
    )
    create_unit_dispatch_sheet(
        wb_out, records, CASE_UNIT_DISPATCH_COLS,
        banner_prefix="DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS",
        sheet_name="Danh_Sach_Gui_Don_Vi", index=1
    )

    # Sheet 3: Danh sách hợp nhất
    ws1 = wb_out.create_sheet(title="Danh_Sach_Hop_Nhat_Chuan_Hoa", index=2)
    if "Sheet" in wb_out.sheetnames:
        wb_out.remove(wb_out["Sheet"])
    ws1.views.sheetView[0].showGridLines = True
    
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )
    double_bottom_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="double", color="0F172A")
    )
    
    # 29 Columns (với Lãnh đạo Viện & Lãnh đạo Phòng tách riêng)
    COLUMNS_29 = [
        ("stt", "STT", 6, "center", "0F2942"),
        ("nguon_du_lieu", "Nguồn dữ liệu đối chiếu", 24, "center", "0F2942"),
        ("ma_vu_an", "Mã vụ án", 28, "center", "0F2942"),
        ("ten_vu_an", "Tên vụ án / Nội dung / QĐ TĐC", 38, "left", "0F2942"),
        ("tinh_thanh", "Tỉnh / Thành phố", 18, "center", "0F2942"),
        
        ("so_qd_khoi_to", "Số QĐ khởi tố", 14, "center", "1E3A8A"),
        ("ngay_qd_khoi_to", "Ngày ra QĐ khởi tố", 16, "center", "1E3A8A"),
        ("don_vi_khoi_to", "Đơn vị ra QĐ khởi tố", 30, "left", "1E3A8A"),
        
        ("so_thu_ly", "Số thụ lý", 14, "center", "0E7490"),
        ("ngay_thu_ly", "Ngày thụ lý", 16, "center", "0E7490"),
        ("loai_thu_ly", "Loại thụ lý", 16, "center", "0E7490"),
        ("vks_thu_ly", "Đơn vị VKS thụ lý", 34, "left", "0E7490"),
        
        ("ngay_tiep_nhan", "Ngày tiếp nhận hồ sơ", 16, "center", "991B1B"),
        ("thoi_han_giai_quyet", "Thời hạn giải quyết / Xử lý", 16, "center", "991B1B"),
        ("ngay_het_thoi_hieu", "Ngày hết thời hiệu TNHS", 18, "center", "991B1B"),
        ("so_ngay_con_lai", "Số ngày còn lại", 15, "center", "991B1B"),
        ("muc_do_khan_cap", "Cảnh báo tiến độ / Khẩn cấp", 28, "center", "991B1B"),
        ("canh_bao_thoi_hieu", "Cảnh báo chi tiết", 28, "center", "991B1B"),
        
        ("bi_can_dau_vu", "Bị can đầu vụ & CCCD", 26, "left", "166534"),
        ("tong_bi_can", "Tổng số bị can", 14, "center", "166534"),
        ("dieu_luat", "Thông tin tội danh / Điều luật", 36, "left", "166534"),
        ("loai_toi", "Phân loại tội", 18, "center", "166534"),
        
        ("lanh_dao_vien", "Lãnh đạo Viện phụ trách", 24, "center", "581C87"),
        ("lanh_dao_phong", "Lãnh đạo Phòng phụ trách", 28, "center", "581C87"),
        ("can_bo_giai_quyet", "Kiểm sát viên giải quyết", 28, "left", "581C87"),
        ("can_bo_thu_ly", "Cán bộ thụ lý / Chuyên viên", 22, "left", "581C87"),

        ("giai_doan", "Giai đoạn tố tụng", 16, "center", "334155"),
        ("trang_thai_vu_an", "Trạng thái vụ án", 24, "center", "334155"),
        ("trang_thai_bieu_mau", "Trạng thái biểu mẫu", 22, "left", "334155"),
        ("ten_don_vi_moi_nhat", "TÊN ĐƠN VỊ CẬP NHẬT MỚI NHẤT", 32, "left", "0E7490"),

        ("so_qd_tdc_dc", "Số QĐ TĐC / ĐC", 20, "center", "475569"),
        ("ngay_qd_tdc_dc", "Ngày QĐ TĐC / ĐC", 16, "center", "475569"),
        ("co_quan_qd_tdc_dc", "Cơ quan ra QĐ TĐC / ĐC", 30, "left", "475569"),
        ("thoi_diem_xay_ra", "Thời điểm xảy ra vụ án", 18, "center", "475569"),

        ("so_cao_trang", "Số cáo trạng", 18, "center", "1D4ED8"),
        ("ngay_cao_trang", "Ngày ban hành cáo trạng", 18, "center", "1D4ED8"),
        ("don_vi_cao_trang", "Đơn vị ban hành cáo trạng", 28, "left", "1D4ED8"),
        ("ngay_chuyen_toa", "Ngày chuyển hồ sơ sang Tòa", 18, "center", "1D4ED8"),

        ("so_bi_can_da_phe_chuan", "Số bị can đã phê chuẩn", 14, "center", "15803D"),
        ("so_bi_can_tam_dinh_chi", "Số bị can tạm đình chỉ", 14, "center", "15803D"),
        ("so_bi_can_dinh_chi", "Số bị can đình chỉ", 13, "center", "15803D"),
        ("so_bi_can_tam_giam", "Số bị can đang tạm giam", 14, "center", "15803D"),
        ("so_bi_can_duoi_18", "Số bị can dưới 18 tuổi", 14, "center", "15803D"),
        ("so_bi_can_phap_nhan", "Số bị can là pháp nhân", 14, "center", "15803D"),
    ]
    last_col_letter = get_column_letter(len(COLUMNS_29))
    
    # Rows 1-3 Banner Title
    ws1.merge_cells(f"A1:{last_col_letter}1")
    ws1["A1"] = "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH"
    ws1["A1"].font = Font(name="Segoe UI", size=12, bold=True, color="FBBF24")
    ws1["A1"].fill = PatternFill(start_color="07172C", end_color="07172C", fill_type="solid")
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 28
    
    ws1.merge_cells(f"A2:{last_col_letter}2")
    ws1["A2"] = "KẾT QUẢ RÀ SOÁT, ĐỐI CHIẾU & HỢP NHẤT DỮ LIỆU ĐA NGUỒN QLAHS"
    ws1["A2"].font = Font(name="Segoe UI", size=15, bold=True, color="FFFFFF")
    ws1["A2"].fill = PatternFill(start_color="0B2545", end_color="0B2545", fill_type="solid")
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 34
    
    ws1.merge_cells(f"A3:{last_col_letter}3")
    ws1["A3"] = f"★ Đã đối chiếu & hợp nhất thành công: {len(records):,} vụ án - Tách riêng Lãnh đạo Viện, Lãnh đạo Phòng & Kiểm sát viên ★"
    ws1["A3"].font = Font(name="Segoe UI", size=10, bold=True, color="047857")
    ws1["A3"].fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    ws1["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[3].height = 24
    
    # Row 4: Group Header Banners (7 Nhóm màu)
    GROUP_BANNERS = [
        ("A4:E4", "1. THÔNG TIN VỤ ÁN & NGUỒN ĐỐI CHIẾU", "0F2942", "F8FAFC"),
        ("F4:H4", "2. QUYẾT ĐỊNH KHỞI TỐ", "1E3A8A", "DBEAFE"),
        ("I4:L4", "3. THỤ LÝ KIỂM SÁT", "0E7490", "CFFAFE"),
        ("M4:R4", "4. TIẾN ĐỘ, QUÁ HẠN & THỜI HIỆU TNHS (ĐẶC BIỆT CHÚ Ý)", "991B1B", "FEE2E2"),
        ("S4:V4", "5. BỊ CAN & TỘI DANH", "166534", "DCFCE7"),
        ("W4:Z4", "6. PHÂN CÔNG LÃNH ĐẠO & CÁN BỘ NGHIỆP VỤ", "581C87", "F3E8FF"),
        ("AA4:AD4", "7. TIẾN ĐỘ, TRẠNG THÁI & ĐƠN VỊ MỚI NHẤT", "334155", "F1F5F9"),
        ("AE4:AH4", "8. QUYẾT ĐỊNH TĐC / ĐC & THỜI ĐIỂM XẢY RA", "475569", "F1F5F9"),
        ("AI4:AL4", "9. CÁO TRẠNG & CHUYỂN TÒA", "1D4ED8", "DBEAFE"),
        ("AM4:AR4", "10. THỐNG KÊ CHI TIẾT BỊ CAN / BỊ CÁO", "15803D", "DCFCE7"),
    ]
    ws1.row_dimensions[4].height = 24
    for range_str, g_title, bg_color, text_color in GROUP_BANNERS:
        ws1.merge_cells(range_str)
        top_cell = ws1[range_str.split(":")[0]]
        top_cell.value = g_title
        top_cell.font = Font(name="Segoe UI", size=10, bold=True, color=text_color)
        top_cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")
        top_cell.alignment = Alignment(horizontal="center", vertical="center")
        
    # Row 5: Column Headers
    ws1.row_dimensions[5].height = 28
    for col_idx, (col_key, col_title, width, align, bg_c) in enumerate(COLUMNS_29, 1):
        cell = ws1.cell(row=5, column=col_idx)
        cell.value = col_title
        cell.font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        col_letter = get_column_letter(col_idx)
        ws1.column_dimensions[col_letter].width = width

    # Write Data Rows
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    
    fill_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_red = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
    
    fill_amber = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    font_amber = Font(name="Segoe UI", size=9, bold=True, color="92400E")
    
    fill_yellow = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    font_yellow = Font(name="Segoe UI", size=9, bold=True, color="854D0E")

    fill_purple_ld = PatternFill(start_color="FAF5FF", end_color="FAF5FF", fill_type="solid")
    font_ld_v = Font(name="Segoe UI", size=9, bold=True, color="581C87")
    font_ld_p = Font(name="Segoe UI", size=9, bold=True, color="6B21A8")

    DATE_FIELDS = {
        "ngay_qd_khoi_to", "ngay_thu_ly", "ngay_tiep_nhan", "thoi_han_giai_quyet",
        "ngay_het_thoi_hieu", "ngay_qd_tdc_dc", "thoi_diem_xay_ra",
        "ngay_cao_trang", "ngay_chuyen_toa",
    }

    for r_idx, rec in enumerate(records, 6):
        ws1.row_dimensions[r_idx].height = 23
        row_fill = fill_zebra if r_idx % 2 == 0 else fill_white

        # Tách và chuẩn hóa sạch tên cán bộ/lãnh đạo (loại bỏ mọi tiền tố chức danh PVT, TP, KSV...)
        if not rec.get("lanh_dao_vien") and not rec.get("lanh_dao_phong"):
            ld_v, ld_p, ksv, cb_tl = split_officers(rec.get("can_bo_giai_quyet", ""), rec.get("can_bo_thu_ly", ""))
            rec["lanh_dao_vien"] = ld_v
            rec["lanh_dao_phong"] = ld_p
            rec["can_bo_giai_quyet"] = ksv
            rec["can_bo_thu_ly"] = cb_tl
        else:
            if rec.get("lanh_dao_vien"):
                rec["lanh_dao_vien"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["lanh_dao_vien"]).split(";")]))
            if rec.get("lanh_dao_phong"):
                rec["lanh_dao_phong"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["lanh_dao_phong"]).split(";")]))
            if rec.get("can_bo_giai_quyet"):
                rec["can_bo_giai_quyet"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["can_bo_giai_quyet"]).split(";")]))
            if rec.get("can_bo_thu_ly"):
                rec["can_bo_thu_ly"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["can_bo_thu_ly"]).split(";")]))
            
        for c_idx, (col_key, _, _, align, _) in enumerate(COLUMNS_29, 1):
            cell = ws1.cell(row=r_idx, column=c_idx)
            val = rec.get(col_key, "")
            
            if col_key == "stt":
                cell.value = r_idx - 5
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_key in DATE_FIELDS:
                dt_obj = parse_date_safely(val)
                if dt_obj:
                    cell.value = dt_obj
                    cell.number_format = "DD/MM/YYYY"
                else:
                    cell.value = str(val or "")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_key == "so_ngay_con_lai":
                if val is not None and str(val).strip() != "":
                    try:
                        cell.value = int(val)
                    except ValueError:
                        cell.value = str(val)
                else:
                    cell.value = ""
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.value = str(val or "")
                cell.alignment = Alignment(horizontal=align, vertical="center")
                
            cell.border = thin_border
            cell.fill = row_fill
            cell.font = Font(name="Segoe UI", size=9)

            # Cột Lãnh đạo Viện & Lãnh đạo Phòng: Nổi bật trang trọng
            if col_key == "lanh_dao_vien" and val:
                cell.fill = fill_purple_ld
                cell.font = font_ld_v
            elif col_key == "lanh_dao_phong" and val:
                cell.fill = fill_purple_ld
                cell.font = font_ld_p

            # Cột Cảnh báo tiến độ / Khẩn cấp: Tô màu chuẩn nghiệp vụ
            if col_key in ("muc_do_khan_cap", "canh_bao_thoi_hieu") and val:
                val_str = str(val)
                val_low = val_str.lower()
                if "🔴" in val_str or "quá hạn" in val_low or "quá thời hiệu" in val_low:
                    cell.fill = fill_red
                    cell.font = font_red
                elif "🟠" in val_str:
                    cell.fill = fill_amber
                    cell.font = font_amber
                elif "🟡" in val_str:
                    cell.fill = fill_yellow
                    cell.font = font_yellow
                elif "⏸" in val_str or "tạm đình chỉ" in val_low:
                    cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="475569")
                elif "⏹" in val_str or "đình chỉ" in val_low:
                    cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="64748B")
                elif "✔" in val_str or "hoàn thành" in val_low or "đã giải quyết" in val_low:
                    cell.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="047857")
                elif "⚖" in val_str or "đã xét xử" in val_low:
                    cell.fill = PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")
                    cell.font = Font(name="Segoe UI", size=9, bold=True, color="581C87")
                    
    ws1.auto_filter.ref = f"A5:{last_col_letter}{len(records) + 5}"
    ws1.freeze_panes = "D6"

    wb_out.active = 0
    wb_out.save(out_filepath)
    try_add_native_excel_pivot_case(
        out_filepath,
        data_sheet_name="Danh_Sach_Hop_Nhat_Chuan_Hoa",
        banner_prefix=effective_banner,
    )



def export_case_enriched_to_excel(case_records, linked_defs, unlinked_defs, out_filepath):
    """
    Xuất file Excel liên thông & làm giàu dữ liệu Sổ vụ án ⟷ Bị can QLAHS.
    Gồm 5 Sheet chuyên nghiệp:
    - Sheet 1: Tong_Quan_Pivot_Lanh_Dao (Báo cáo Đa Chiều Toàn Diện Lãnh Đạo)
    - Sheet 2: Pivot_Giai_Doan_VKS (Ma Trận Pivot Đơn vị VKS x Giai đoạn tố tụng)
    - Sheet 3: So_Vu_An_Da_Lam_Giau (Sổ vụ án 24 cột đã bổ sung chi tiết danh sách bị can)
    - Sheet 4: Chi_Tiet_Bi_Can_Lien_Thong (15 cột bị can đã khớp chính xác với hồ sơ vụ án)
    - Sheet 5: Bi_Can_Cho_Xac_Minh_PM_Cu (12 cột bị can mã cũ chờ đối soát từ phần mềm cũ)
    """
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    for rec in case_records:
        normalize_case_stage_and_status(rec)
        if not rec.get("lanh_dao_vien") and not rec.get("lanh_dao_phong"):
            ld_v, ld_p, ksv, cb_tl = split_officers(rec.get("can_bo_giai_quyet", ""), rec.get("can_bo_thu_ly", ""))
            rec["lanh_dao_vien"] = ld_v
            rec["lanh_dao_phong"] = ld_p
            rec["can_bo_giai_quyet"] = ksv
            rec["can_bo_thu_ly"] = cb_tl
        else:
            if rec.get("lanh_dao_vien"):
                rec["lanh_dao_vien"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["lanh_dao_vien"]).split(";")]))
            if rec.get("lanh_dao_phong"):
                rec["lanh_dao_phong"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["lanh_dao_phong"]).split(";")]))
            if rec.get("can_bo_giai_quyet"):
                rec["can_bo_giai_quyet"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["can_bo_giai_quyet"]).split(";")]))
            if rec.get("can_bo_thu_ly"):
                rec["can_bo_thu_ly"] = "; ".join(filter(None, [clean_person_name(x) for x in str(rec["can_bo_thu_ly"]).split(";")]))

    wb_out = openpyxl.Workbook()
    create_simple_stage_pivot_sheet(
        wb_out,
        case_records,
        title="Pivot_Giai_Doan_VKS",
        index=0,
        report_title=_infer_case_banner_prefix(case_records),
    )
    create_unit_dispatch_sheet(
        wb_out, case_records, CASE_UNIT_DISPATCH_COLS,
        banner_prefix="DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS",
        sheet_name="Danh_Sach_Gui_Don_Vi", index=1
    )

    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    # Sheet 3: Sổ vụ án đã làm giàu
    ws3 = wb_out.create_sheet(title="So_Vu_An_Da_Lam_Giau", index=2)
    if "Sheet" in wb_out.sheetnames:
        wb_out.remove(wb_out["Sheet"])
    ws3.views.sheetView[0].showGridLines = True

    COLUMNS_CASE = [
        ("stt", "STT", 6, "center", "0F2942"),
        ("nguon_du_lieu", "Nguồn dữ liệu đối chiếu", 24, "center", "0F2942"),
        ("ma_vu_an", "Mã vụ án", 28, "center", "0F2942"),
        ("ten_vu_an", "Tên vụ án / Nội dung", 38, "left", "0F2942"),
        ("tinh_thanh", "Tỉnh / Thành phố", 18, "center", "0F2942"),
        ("so_qd_khoi_to", "Số QĐ khởi tố", 14, "center", "1E3A8A"),
        ("ngay_qd_khoi_to", "Ngày ra QĐ khởi tố", 16, "center", "1E3A8A"),
        ("don_vi_khoi_to", "Đơn vị ra QĐ", 28, "left", "1E3A8A"),
        ("so_thu_ly", "Số thụ lý", 14, "center", "0E7490"),
        ("ngay_thu_ly", "Ngày thụ lý", 16, "center", "0E7490"),
        ("loai_thu_ly", "Loại thụ lý", 16, "center", "0E7490"),
        ("vks_thu_ly", "Đơn vị VKS thụ lý", 34, "left", "0E7490"),
        ("thoi_han_giai_quyet", "Thời hạn giải quyết", 16, "center", "991B1B"),
        ("bi_can_dau_vu", "Bị can đầu vụ & CCCD", 28, "left", "166534"),
        ("tong_bi_can", "Tổng số bị can", 14, "center", "166534"),
        ("danh_sach_bi_can_chi_tiet", "Danh sách chi tiết bị can đã làm giàu", 46, "left", "166534"),
        ("dieu_luat", "Tội danh / Điều luật", 36, "left", "166534"),
        ("loai_toi", "Phân loại tội", 18, "center", "166534"),
        ("lanh_dao_vien", "Lãnh đạo Viện", 22, "center", "581C87"),
        ("lanh_dao_phong", "Lãnh đạo Phòng", 24, "center", "581C87"),
        ("can_bo_giai_quyet", "Kiểm sát viên", 24, "left", "581C87"),
        ("can_bo_thu_ly", "Cán bộ thụ lý", 20, "left", "581C87"),
        ("giai_doan", "Giai đoạn tố tụng", 16, "center", "334155"),
        ("trang_thai_vu_an", "Trạng thái vụ án", 24, "center", "334155"),
    ]

    # Banner rows 1-3
    ws3.merge_cells("A1:X1")
    ws3["A1"] = "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH"
    ws3["A1"].font = Font(name="Segoe UI", size=12, bold=True, color="FBBF24")
    ws3["A1"].fill = PatternFill(start_color="07172C", end_color="07172C", fill_type="solid")
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells("A2:X2")
    ws3["A2"] = "SỔ QUẢN LÝ VỤ ÁN HÌNH SỰ ĐÃ LIÊN THÔNG & LÀM GIÀU DANH SÁCH BỊ CAN"
    ws3["A2"].font = Font(name="Segoe UI", size=15, bold=True, color="FFFFFF")
    ws3["A2"].fill = PatternFill(start_color="0B2545", end_color="0B2545", fill_type="solid")
    ws3["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[2].height = 34

    ws3.merge_cells("A3:X3")
    enriched_cnt = sum(1 for c in case_records if c.get("danh_sach_bi_can_chi_tiet"))
    ws3["A3"] = f"★ Tổng số: {len(case_records):,} vụ án — Đã liên thông & làm giàu thành công: {enriched_cnt:,} vụ án ({len(linked_defs):,} bị can) ★"
    ws3["A3"].font = Font(name="Segoe UI", size=10, bold=True, color="047857")
    ws3["A3"].fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    ws3["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[3].height = 24

    ws3.row_dimensions[4].height = 28
    for col_idx, (fkey, label, width, align_h, col_hex) in enumerate(COLUMNS_CASE, 1):
        cell = ws3.cell(4, col_idx, label)
        cell.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=col_hex, end_color=col_hex, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        ws3.column_dimensions[get_column_letter(col_idx)].width = width

    for r_idx, c in enumerate(case_records, 5):
        ws3.row_dimensions[r_idx].height = 24
        for c_idx, (k, _, _, align_h, _) in enumerate(COLUMNS_CASE, 1):
            val = c.get(k, "")
            cell = ws3.cell(r_idx, c_idx, val)
            cell.font = Font(name="Segoe UI", size=10)
            cell.border = thin_border
            if k in ("stt", "tong_bi_can", "so_qd_khoi_to", "so_thu_ly", "ngay_qd_khoi_to", "ngay_thu_ly", "thoi_han_giai_quyet", "giai_doan", "trang_thai_vu_an"):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif k in ("ma_vu_an",):
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if c.get("danh_sach_bi_can_chi_tiet") and k == "danh_sach_bi_can_chi_tiet":
                cell.fill = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")

    ws3.freeze_panes = "A5"
    ws3.auto_filter.ref = f"A4:{get_column_letter(len(COLUMNS_CASE))}{len(case_records)+4}"

    wb_out.active = 0
    wb_out.save(out_filepath)
    try_add_native_excel_pivot_case(
        out_filepath,
        data_sheet_name="So_Vu_An_Da_Lam_Giau",
        banner_prefix=_infer_case_banner_prefix(case_records),
    )



def build_pivot_summary(records):
    """Tính toán ma trận Pivot Table: Tỉnh/Thành × Giai đoạn và Trạng thái hồ sơ."""
    if not records:
        return {}, [], []

    stages_order = ["Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm", "Thi hành án"]
    found_stages = []
    for r in records:
        gd = r.get("giai_doan", "").strip() or "Chưa rõ"
        if gd not in found_stages:
            found_stages.append(gd)

    stages = [s for s in stages_order if s in found_stages]
    for s in found_stages:
        if s not in stages:
            stages.append(s)

    matrix = {}
    for r in records:
        prov = r.get("tinh_thanh", "").strip() or "Khác / Chưa rõ"
        gd = r.get("giai_doan", "").strip() or "Chưa rõ"
        tt = r.get("trang_thai", "").strip() or "Khác"
        va = r.get("ma_vu_an", "").strip()

        if prov not in matrix:
            matrix[prov] = {
                "total_defendants": 0,
                "cases": set(),
                "stages": {s: 0 for s in stages},
                "status": {},
            }
        matrix[prov]["total_defendants"] += 1
        if va:
            matrix[prov]["cases"].add(va)
        if gd not in matrix[prov]["stages"]:
            matrix[prov]["stages"][gd] = 0
        matrix[prov]["stages"][gd] += 1
        matrix[prov]["status"][tt] = matrix[prov]["status"].get(tt, 0) + 1

    sorted_provinces = sorted(matrix.keys(), key=lambda p: matrix[p]["total_defendants"], reverse=True)
    return matrix, stages, sorted_provinces



def export_records_to_excel(records, out_filepath):
    """Xuất file Excel gồm 2 Sheet: Sheet 1 Danh sách 12 cột, Sheet 2 Bảng Pivot Table Tổng hợp."""
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    wb = openpyxl.Workbook()

    # Sheet 1: Danh sách chuẩn hóa 12 cột
    ws1 = wb.active
    ws1.title = "Danh_Sach_Chuan_Hoa"
    ws1.views.sheetView[0].showGridLines = True

    NAVY_VKS = "0A2540"     # Xanh Kiểm sát đậm
    CRIMSON_VKS = "991B1B"  # Đỏ Tư pháp
    GOLD_VKS = "D97706"     # Vàng Phù hiệu

    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    headers12 = [col_title for _, col_title, _ in COLUMNS_12]
    ws1.row_dimensions[1].height = 28
    for c_idx, h_title in enumerate(headers12, start=1):
        cell = ws1.cell(row=1, column=c_idx, value=h_title)
        cell.font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=NAVY_VKS, end_color=NAVY_VKS, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    for idx, rec in enumerate(records, start=1):
        r = idx + 1
        ws1.row_dimensions[r].height = 26
        vals = [
            int(rec["stt"]) if str(rec["stt"]).isdigit() else idx,
            rec["ma_vu_an"],
            rec["ten_vu_an"],
            rec["cqdt"],
            rec["tinh_thanh"],
            rec["giai_doan"],
            rec["ma_bi_can"],
            rec["ten_bi_can"],
            rec["ngay_sinh"],
            rec["so_cccd"],
            rec["dieu_luat"],
            rec["trang_thai"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws1.cell(row=r, column=c_idx, value=val)
            c.font = Font(name="Times New Roman", size=11, bold=(c_idx in (2, 5, 8)))
            c.border = thin_border
            if c_idx == 1:
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (2, 7, 9, 10):
                c.number_format = "@"
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (5, 6, 12):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws1.freeze_panes = "A2"
    if records:
        ws1.auto_filter.ref = f"A1:L{len(records)+1}"
    widths12 = [8, 24, 34, 28, 20, 14, 26, 22, 14, 16, 36, 18]
    for c_idx, w in enumerate(widths12, start=1):
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # Sheet 2: Bảng Pivot Table Tổng hợp theo Tỉnh/Thành & Giai đoạn
    ws2 = wb.create_sheet(title="Tong_Hop_Pivot_Table")
    ws2.views.sheetView[0].showGridLines = True

    matrix, stages, sorted_provinces = build_pivot_summary(records)

    ws2.merge_cells("A1:G1")
    t_cell = ws2.cell(row=1, column=1, value="VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH")
    t_cell.font = Font(name="Times New Roman", size=13, bold=True, color="FFFFFF")
    t_cell.fill = PatternFill(start_color=NAVY_VKS, end_color=NAVY_VKS, fill_type="solid")
    t_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 30

    ws2.merge_cells("A2:G2")
    sub_cell = ws2.cell(row=2, column=1, value="HỆ THỐNG TỔNG HỢP VÀ XỬ LÝ DỮ LIỆU NTQLAHS - BÁO CÁO PIVOT TABLE TỔNG HỢP")
    sub_cell.font = Font(name="Times New Roman", size=11, bold=True, color="991B1B")
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[2].height = 24

    pivot_headers = ["STT", "Tỉnh / Thành phố", "Số vụ án", "Tổng số bị can"] + [f"GĐ: {s}" for s in stages] + ["Tỷ lệ %"]
    ws2.row_dimensions[4].height = 26
    for c_idx, h_text in enumerate(pivot_headers, start=1):
        cell = ws2.cell(row=4, column=c_idx, value=h_text)
        cell.font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=CRIMSON_VKS, end_color=CRIMSON_VKS, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    total_records = len(records)
    current_row = 5
    for p_idx, prov in enumerate(sorted_provinces, start=1):
        data = matrix[prov]
        ws2.row_dimensions[current_row].height = 24
        pct = (data["total_defendants"] / total_records * 100) if total_records > 0 else 0
        row_vals = [
            p_idx,
            prov,
            len(data["cases"]),
            data["total_defendants"],
        ] + [data["stages"].get(s, 0) for s in stages] + [f"{pct:.1f}%"]

        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws2.cell(row=current_row, column=c_idx, value=val)
            cell.font = Font(name="Times New Roman", size=11, bold=(c_idx in (2, 4)))
            cell.border = thin_border
            if c_idx in (1, 3, 4) or c_idx > 4:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        current_row += 1

    # Dòng Tổng cộng chung
    ws2.row_dimensions[current_row].height = 26
    ws2.cell(row=current_row, column=1, value="").border = thin_border
    c_total_lbl = ws2.cell(row=current_row, column=2, value="TỔNG CỘNG CHUNG")
    c_total_lbl.font = Font(name="Times New Roman", size=11, bold=True, color=NAVY_VKS)
    c_total_lbl.border = thin_border
    c_total_lbl.alignment = Alignment(horizontal="center", vertical="center")

    all_cases = len(set(r.get("ma_vu_an", "").strip() for r in records if r.get("ma_vu_an", "").strip()))
    c_cases = ws2.cell(row=current_row, column=3, value=all_cases)
    c_cases.font = Font(name="Times New Roman", size=11, bold=True, color=NAVY_VKS)
    c_cases.border = thin_border
    c_cases.alignment = Alignment(horizontal="center", vertical="center")

    c_defs = ws2.cell(row=current_row, column=4, value=total_records)
    c_defs.font = Font(name="Times New Roman", size=11, bold=True, color=NAVY_VKS)
    c_defs.border = thin_border
    c_defs.alignment = Alignment(horizontal="center", vertical="center")

    for s_idx, s in enumerate(stages, start=5):
        s_total = sum(matrix[p]["stages"].get(s, 0) for p in sorted_provinces)
        c_stg = ws2.cell(row=current_row, column=s_idx, value=s_total)
        c_stg.font = Font(name="Times New Roman", size=11, bold=True, color=NAVY_VKS)
        c_stg.border = thin_border
        c_stg.alignment = Alignment(horizontal="center", vertical="center")

    pct_col_idx = 5 + len(stages)
    c_pct = ws2.cell(row=current_row, column=pct_col_idx, value="100.0%")
    c_pct.font = Font(name="Times New Roman", size=11, bold=True, color=NAVY_VKS)
    c_pct.border = thin_border
    c_pct.alignment = Alignment(horizontal="center", vertical="center")

    for c_idx in range(1, pct_col_idx + 1):
        cell = ws2.cell(row=current_row, column=c_idx)
        cell.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 24
    ws2.column_dimensions["C"].width = 14
    ws2.column_dimensions["D"].width = 16
    for idx in range(len(stages)):
        col_letter = get_column_letter(5 + idx)
        ws2.column_dimensions[col_letter].width = 16
    ws2.column_dimensions[get_column_letter(pct_col_idx)].width = 14

    wb.active = 0
    wb.save(out_filepath)



def generate_executive_brief_text(records, data_format="CASE", config=None):
    """
    Tự động sinh đoạn văn bản trích yếu số liệu báo cáo nghiệp vụ chuẩn văn phong ngành Kiểm sát.
    Sẵn sàng sao chép nhanh (Ctrl+C) hoặc lưu tệp Word/Text báo cáo Lãnh đạo Viện / Phòng.
    """
    cfg = config or (CURRENT_CONFIG if "CURRENT_CONFIG" in globals() else DEFAULT_APP_CONFIG)
    agency = cfg.get("agency_name", "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH")
    author = cfg.get("author_title", "Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM")
    thresholds = cfg.get("warning_thresholds", {"urgent_days": 30, "very_urgent_days": 60, "warning_days": 90})

    now_str = datetime.now().strftime("%d/%m/%Y lúc %H:%M")
    is_tin_bao = (data_format == "TIN_BAO")
    label_type = "Nguồn tin về tội phạm (Tin báo & Tố giác)" if is_tin_bao else "Hồ sơ vụ án hình sự"

    total = len(records)
    if total == 0:
        return f"{agency}\nBÁO CÁO TRÍCH YẾU NGHIỆP VỤ\n(Chưa có dữ liệu nào được nạp vào phần mềm)"

    # Phân loại tiến độ & trạng thái
    resolved = sum(1 for r in records if any(k in str(r.get("ket_qua_giai_quyet") or r.get("trang_thai_vu_an") or r.get("trang_thai") or "").lower() for k in ["đã giải quyết", "kết luận", "đình chỉ", "khởi tố"]))
    suspended = sum(1 for r in records if any(k in str(r.get("ket_qua_giai_quyet") or r.get("muc_do_khan_cap") or r.get("trang_thai_vu_an") or "").lower() for k in ["tạm đình chỉ", "đình nã", "truy nã"]))
    in_progress = max(0, total - resolved - suspended)

    # Thống kê cảnh báo thời hiệu & thời hạn
    overdue = sum(1 for r in records if any("quá hạn" in str(r.get(f) or "").lower() for f in ["muc_do_khan_cap", "canh_bao_thoi_hieu"]))
    red = sum(1 for r in records if any("🔴" in str(r.get(f) or "") for f in ["muc_do_khan_cap", "canh_bao_thoi_hieu"]))
    orange = sum(1 for r in records if any("🟠" in str(r.get(f) or "") for f in ["muc_do_khan_cap", "canh_bao_thoi_hieu"]))
    yellow = sum(1 for r in records if any("🟡" in str(r.get(f) or "") for f in ["muc_do_khan_cap", "canh_bao_thoi_hieu"]))
    green = sum(1 for r in records if any("🟢" in str(r.get(f) or "") for f in ["muc_do_khan_cap", "canh_bao_thoi_hieu"]))

    # Danh sách các hồ sơ khẩn cấp (Overdue, Red, Orange)
    urgent_records = [
        r for r in records
        if any(sym in (str(r.get("muc_do_khan_cap") or "") + " " + str(r.get("canh_bao_thoi_hieu") or "")).lower() for sym in ["🔴", "quá hạn", "khẩn cấp"])
    ]

    # Phân bổ theo KSV
    ksv_map = {}
    for r in records:
        ksv = r.get("ksv_chinh") or r.get("can_bo_giai_quyet") or "Chưa phân công KSV"
        ksv_map[ksv] = ksv_map.get(ksv, 0) + 1
    top_ksv = sorted(ksv_map.items(), key=lambda x: x[1], reverse=True)[:8]

    # Phân bổ theo Đơn vị VKS thụ lý
    unit_map = {}
    for r in records:
        u = r.get("vks_thu_ly") or "Chưa rõ đơn vị"
        unit_map[u] = unit_map.get(u, 0) + 1
    top_units = sorted(unit_map.items(), key=lambda x: x[1], reverse=True)

    lines = []
    lines.append(agency.upper())
    lines.append("=" * 78)
    lines.append("BÁO CÁO TRÍCH YẾU TỔNG HỢP TIẾN ĐỘ & THỜI HIỆU TRUY CỨU TRÁCH NHIỆM HÌNH SỰ")
    lines.append(f"(Số liệu tổng hợp tự động từ phần mềm QLAHS tính đến {now_str})")
    lines.append("-" * 78)
    lines.append("")

    lines.append(f"I. TỔNG QUAN TÌNH HÌNH QUẢN LÝ {label_type.upper()}:")
    lines.append(f"  • Tổng số hồ sơ đang quản lý theo dõi: {total:,} hồ sơ (100.0%)")
    lines.append(f"  • Hồ sơ đang trong thời hạn giải quyết: {in_progress:,} hồ sơ ({in_progress / total * 100:.1f}%)")
    lines.append(f"  • Hồ sơ đã giải quyết / kết luận xử lý: {resolved:,} hồ sơ ({resolved / total * 100:.1f}%)")
    lines.append(f"  • Hồ sơ đang tạm đình chỉ giải quyết: {suspended:,} hồ sơ ({suspended / total * 100:.1f}%)")
    if not is_tin_bao:
        stg_map = {}
        for r in records:
            gd = r.get("giai_doan", "").strip() or "Chưa rõ"
            stg_map[gd] = stg_map.get(gd, 0) + 1
        stg_parts = []
        for s in ("Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm", "Thi hành án"):
            if s in stg_map:
                stg_parts.append(f"{s}: {stg_map[s]:,} vụ ({stg_map[s] / total * 100:.1f}%)")
        for s, cnt in stg_map.items():
            if s not in ("Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm", "Thi hành án", "Chưa rõ"):
                stg_parts.append(f"{s}: {cnt:,} vụ ({cnt / total * 100:.1f}%)")
        if stg_parts:
            lines.append(f"  • Phân bổ Giai đoạn tố tụng: " + " | ".join(stg_parts))
    lines.append("")

    lines.append("II. THEO DÕI TIẾN ĐỘ & THỜI HIỆU TRUY CỨU TNHS (ĐẶC BIỆT CHÚ Ý):")
    lines.append(f"  • ⚠️ Đã quá thời hạn giải quyết / Quá thời hiệu TNHS: {overdue:,} hồ sơ")
    lines.append(f"  • 🔴 Khẩn cấp / Cấp bách (Thời hạn còn ≤ {thresholds.get('urgent_days', 30)} ngày): {red:,} hồ sơ")
    lines.append(f"  • 🟠 Rất gấp (Thời hạn còn 31 - {thresholds.get('very_urgent_days', 60)} ngày): {orange:,} hồ sơ")
    lines.append(f"  • 🟡 Sắp hết hạn (Thời hạn còn 61 - {thresholds.get('warning_days', 90)} ngày): {yellow:,} hồ sơ")
    lines.append(f"  • 🟢 Trong hạn bình thường (Thời hạn còn > {thresholds.get('warning_days', 90)} ngày): {green:,} hồ sơ")
    lines.append("")

    if urgent_records:
        lines.append(f"III. DANH SÁCH {min(len(urgent_records), 20)} HỒ SƠ KHẨN CẤP / QUÁ HẠN CẦN TẬP TRUNG CHỈ ĐẠO XỬ LÝ:")
        for idx, r in enumerate(urgent_records[:20], 1):
            code = r.get("ma_tin_bao") or r.get("ma_vu_an") or f"STT {idx}"
            title = r.get("noi_dung_tin_bao") or r.get("ten_vu_an") or "Chưa có tên/nội dung"
            title = (title[:75] + "...") if len(title) > 75 else title
            ksv = r.get("ksv_chinh") or r.get("can_bo_giai_quyet") or "Chưa phân công"
            unit = r.get("vks_thu_ly") or ""
            due = r.get("thoi_han_den_ngay") or r.get("ngay_het_thoi_hieu") or "Chưa rõ"
            urg = r.get("muc_do_khan_cap") or r.get("canh_bao_thoi_hieu") or "Khẩn cấp"
            lines.append(f"  {idx}. [{code}] {title}")
            lines.append(f"     -> Đơn vị: {unit} | KSV: {ksv}")
            lines.append(f"     -> Hạn / Thời hiệu: {due} | Tiến độ: {urg}")
        if len(urgent_records) > 20:
            lines.append(f"  ... và còn {len(urgent_records) - 20} hồ sơ khẩn cấp khác (xem chi tiết tại bảng xuất Excel).")
        lines.append("")

    if top_units:
        lines.append("IV. CƠ CẤU HỒ SƠ THEO ĐƠN VI VKS THỤ LÝ:")
        for u_name, u_cnt in top_units[:10]:
            lines.append(f"  • {u_name}: {u_cnt:,} hồ sơ ({u_cnt / total * 100:.1f}%)")
        lines.append("")

    if top_ksv:
        lines.append("V. TÌNH HÌNH PHÂN CÔNG THEO KIỂM SÁT VIÊN THỤ LÝ (TOP 8):")
        for ksv_name, ksv_cnt in top_ksv:
            lines.append(f"  • KSV {ksv_name}: {ksv_cnt:,} hồ sơ ({ksv_cnt / total * 100:.1f}%)")
        lines.append("")

    lines.append("=" * 78)
    lines.append(f"Người lập trích yếu báo cáo: {author}")
    lines.append("Phần Mềm Chuẩn Hóa & Đối Chiếu Dữ Liệu QLAHS (Version 2.1 Offline)")
    return "\n".join(lines)


# ==============================================================================
# HỆ THỐNG SO SÁNH BIẾN ĐỘNG 2 KỲ BÁO CÁO (DIFF ANALYSIS ENGINE)
# ==============================================================================

def export_diff_to_excel(diff_data, out_filepath, title_old="Kỳ Trước", title_new="Kỳ Này"):
    """
    Xuất báo cáo phân tích biến động giữa 2 kỳ thành tệp Excel chuyên nghiệp đa Sheet có Biểu đồ BarChart.
    """
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    wb = openpyxl.Workbook()
    stats = diff_data["stats"]
    is_tin_bao = (diff_data.get("data_format") == "TIN_BAO")
    cols_def = COLUMNS_TIN_BAO_35 if is_tin_bao else COLUMNS_CASE_24

    font_title = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
    font_bold = Font(name="Segoe UI", size=9, bold=True, color="1E293B")
    font_regular = Font(name="Segoe UI", size=9)
    thin_border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
                         top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

    # Sheet 1: Tổng quan biến động
    ws1 = wb.active
    ws1.title = "Tong_Quan_Bien_Dong"
    ws1.views.sheetView[0].showGridLines = True

    ws1.merge_cells("A1:G1")
    t1 = ws1["A1"]
    t1.value = "BÁO CÁO PHÂN TÍCH SO SÁNH BIẾN ĐỘNG GIỮA 2 KỲ BÁO CÁO QLAHS"
    t1.font = font_title
    t1.fill = PatternFill(start_color="0A2540", end_color="0A2540", fill_type="solid")
    t1.alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 32

    ws1.merge_cells("A2:G2")
    t2 = ws1["A2"]
    t2.value = f"Kỳ trước: {title_old}  |  Kỳ này: {title_new}  •  Thời điểm đối chiếu: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    t2.font = Font(name="Segoe UI", size=9, italic=True, color="475569")
    t2.alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 20

    # Bảng chỉ số
    headers_stat = ["STT", "Chỉ Tiêu So Sánh Biến Động Nghiệp Vụ", "Số Lượng", "Tỷ Lệ %", "Đánh Giá Chiều Hướng Biến Động"]
    ws1.row_dimensions[4].height = 24
    for i, h in enumerate(headers_stat, 1):
        c = ws1.cell(row=4, column=i, value=h)
        c.font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center")

    tot_n = stats["total_new"] or 1
    stat_rows = [
        ("1", f"Tổng số hồ sơ Kỳ trước ({title_old})", stats["total_old"], "-", "Mốc đối chiếu ban đầu"),
        ("2", f"Tổng số hồ sơ Kỳ này ({title_new})", stats["total_new"], "100.0%", "Hiện trạng theo dõi hiện tại"),
        ("3", "Chênh lệch ròng (Tăng / Giảm)", f"{'+' if stats['net_change'] >= 0 else ''}{stats['net_change']}", f"{abs(stats['net_change']) / (stats['total_old'] or 1) * 100:.1f}%", "Xu hướng khối lượng công việc"),
        ("4", "✨ Số hồ sơ mới thụ lý / Mới phát sinh trong kỳ", stats["n_added"], f"{stats['n_added'] / tot_n * 100:.1f}%", "🟢 Thụ lý mới"),
        ("5", "✅ Số hồ sơ đã giải quyết xong / Kết thúc trong kỳ", stats["n_resolved"], f"{stats['n_resolved'] / (stats['total_old'] or 1) * 100:.1f}%", "🔵 Đã giải quyết / Đạt kết quả"),
        ("6", "⚠️ Số hồ sơ chuyển mức khẩn cấp thời hiệu / Quá hạn", stats["n_worsened"], f"{stats['n_worsened'] / tot_n * 100:.1f}%", "🔴 Nguy cơ quá hạn thời hiệu"),
        ("7", "⏸ Số hồ sơ tiếp tục tồn đọng / Tạm đình chỉ kéo dài", stats["n_continued"], f"{stats['n_continued'] / tot_n * 100:.1f}%", "⚪ Cần tiếp tục theo dõi"),
    ]

    for r_i, (stt, name, val, pct, note) in enumerate(stat_rows, 5):
        ws1.row_dimensions[r_i].height = 20
        c1 = ws1.cell(row=r_i, column=1, value=stt)
        c2 = ws1.cell(row=r_i, column=2, value=name)
        c3 = ws1.cell(row=r_i, column=3, value=val)
        c4 = ws1.cell(row=r_i, column=4, value=pct)
        c5 = ws1.cell(row=r_i, column=5, value=note)
        for c in (c1, c2, c3, c4, c5):
            c.border = thin_border
            c.font = font_regular
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c2.alignment = Alignment(horizontal="left", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c5.alignment = Alignment(horizontal="left", vertical="center")
        if r_i == 8:
            c2.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        elif r_i == 9:
            c2.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        elif r_i == 10 and stats["n_worsened"] > 0:
            c2.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            c3.font = Font(name="Segoe UI", size=9, bold=True, color="991B1B")

    ws1.column_dimensions["A"].width = 8
    ws1.column_dimensions["B"].width = 46
    ws1.column_dimensions["C"].width = 16
    ws1.column_dimensions["D"].width = 14
    ws1.column_dimensions["E"].width = 30

    # Nhúng biểu đồ cột BarChart trực quan
    if BarChart and Reference:
        try:
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = "CƠ CẤU BIẾN ĐỘNG HỒ SƠ GIỮA 2 KỲ BÁO CÁO"
            chart.y_axis.title = "Số lượng hồ sơ"
            chart.x_axis.title = "Nhóm biến động"
            data_ref = Reference(ws1, min_col=3, min_row=4, max_row=11)
            cats_ref = Reference(ws1, min_col=2, min_row=5, max_row=11)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.width = 17
            chart.height = 10
            ws1.add_chart(chart, "G4")
        except Exception:
            pass

    # Hàm phụ ghi danh sách chi tiết từng sheet
    def write_diff_sheet(title, rec_list, header_color):
        ws = wb.create_sheet(title=title)
        ws.views.sheetView[0].showGridLines = True
        ws.row_dimensions[1].height = 26
        # Headers
        for c_idx, (_, col_name, col_w) in enumerate(cols_def, start=1):
            cell = ws.cell(row=1, column=c_idx, value=col_name)
            cell.font = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(c_idx)].width = max(10, min(col_w // 8, 35))

        for r_idx, r in enumerate(rec_list, start=2):
            ws.row_dimensions[r_idx].height = 20
            for c_idx, (k, _, _) in enumerate(cols_def, start=1):
                val = r.get(k, "")
                if c_idx == 1:
                    val = r_idx - 1
                c = ws.cell(row=r_idx, column=c_idx, value=val)
                c.border = thin_border
                c.font = font_regular
                c.alignment = Alignment(horizontal="center" if c_idx in (1, 2) else "left", vertical="center")

    write_diff_sheet("1.Moi_Thu_Ly_Trong_Ky", diff_data["added"], "047857")
    write_diff_sheet("2.Da_Giai_Quyet_Trong_Ky", diff_data["resolved"], "1D4ED8")
    write_diff_sheet("3.Chuyen_Cap_Khan_Cap", diff_data["worsened"], "B91C1C")
    write_diff_sheet("4.Tiep_Tuc_Ton_Dong", diff_data["continued"], "475569")

    wb.active = 0
    wb.save(out_filepath)
    return out_filepath


# ==============================================================================
# BỘ LỌC CHUYÊN ĐỀ & XUẤT EXCEL DANH SÁCH TÙY BIẾN
# ==============================================================================

def _to_number_safe(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _get_warning_thresholds() -> tuple[int, int, int]:
    thresholds = CURRENT_CONFIG.get("warning_thresholds", {}) if isinstance(CURRENT_CONFIG, dict) else {}
    if not isinstance(thresholds, dict):
        thresholds = {}

    def _parse_int(key: str, default: int) -> int:
        raw = thresholds.get(key, default)
        try:
            return int(raw) if raw is not None else default
        except (TypeError, ValueError):
            return default

    return (
        _parse_int("urgent_days", 30),
        _parse_int("very_urgent_days", 60),
        _parse_int("warning_days", 90),
    )


def _get_warning_days_threshold() -> int:
    return _get_warning_thresholds()[2]


def _is_case_record_for_filter(rec: dict) -> bool:
    has_case_keys = bool(
        str(rec.get("ma_vu_an") or "").strip()
        or str(rec.get("so_qd_khoi_to") or "").strip()
        or str(rec.get("giai_doan") or "").strip()
    )
    if has_case_keys:
        return True
    has_tin_bao_keys = bool(
        str(rec.get("ma_tin_bao") or "").strip()
        or str(rec.get("ket_qua_giai_quyet") or "").strip()
    )
    return not has_tin_bao_keys


def _is_tin_bao_record_for_filter(rec: dict) -> bool:
    if str(rec.get("ma_tin_bao") or "").strip():
        return True
    return not (
        str(rec.get("ma_vu_an") or "").strip()
        or str(rec.get("so_qd_khoi_to") or "").strip()
    )


def filter_records_by_preset(records: list[dict], filter_type: str, unit_filter: str = "") -> list[dict]:
    """Lọc danh sách bản ghi vụ án / tin báo theo bộ lọc chuyên đề và đơn vị VKS thụ lý."""
    if not records:
        return []

    uf = (unit_filter or "").strip().lower()
    if uf:
        base = [r for r in records if uf in str(r.get("vks_thu_ly") or "").lower()]
    else:
        base = list(records)

    ft = (filter_type or "").strip().lower()
    if ft in ("", "all"):
        return base

    warning_days = _get_warning_days_threshold()
    result = []

    for rec in base:
        if ft == "qua_han":
            days_left = _to_number_safe(rec.get("so_ngay_con_lai"))
            status_txt = f"{rec.get('trang_thai') or ''} {rec.get('muc_do_khan_cap') or ''}".lower()
            if (days_left is not None and days_left < 0) or ("quá hạn" in status_txt):
                result.append(rec)

        elif ft == "vu_an_het_thoi_hieu":
            if not _is_case_record_for_filter(rec):
                continue
            days_th = _to_number_safe(rec.get("so_ngay_thoi_hieu_con_lai"))
            cb_th = " ".join(
                str(rec.get(k) or "")
                for k in ("canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu")
            ).lower()
            if _is_missing_thoi_hieu_date_text(cb_th) and (days_th is None or days_th > 0):
                continue
            is_cb_expired = (
                not _is_missing_thoi_hieu_date_text(cb_th)
                and ("đã hết" in cb_th or "hết thời hiệu hôm nay" in cb_th or ("hết thời hiệu" in cb_th and "sắp" not in cb_th))
            )
            if (days_th is not None and days_th <= 0) or is_cb_expired:
                result.append(rec)

        elif ft == "vu_an_sap_het_thoi_hieu":
            if not _is_case_record_for_filter(rec):
                continue
            days_th = _to_number_safe(rec.get("so_ngay_thoi_hieu_con_lai"))
            cb_th = str(rec.get("canh_bao_thoi_hieu") or "")
            cb_th_low = cb_th.lower()
            is_expired = (days_th is not None and days_th <= 0) or (
                not _is_missing_thoi_hieu_date_text(cb_th_low)
                and "hết thời hiệu" in cb_th_low
                and "sắp hết" not in cb_th_low
            )
            if is_expired:
                continue
            if (
                (days_th is not None and 0 < days_th <= warning_days)
                or ("sắp hết" in cb_th_low)
                or any(e in cb_th for e in ("🔴", "🟠", "🟡"))
            ):
                result.append(rec)

        elif ft == "canh_bao_thoi_hieu":
            combined = " ".join(
                str(rec.get(k) or "")
                for k in ("canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu", "muc_do_khan_cap", "trang_thai")
            )
            combined_low = combined.lower()
            days_left = _to_number_safe(rec.get("so_ngay_con_lai"))
            days_th = _to_number_safe(rec.get("so_ngay_thoi_hieu_con_lai"))
            is_missing = _is_missing_thoi_hieu_date_text(combined_low)
            has_real_thoi_hieu_alert = (
                "đã hết" in combined_low
                or "hết thời hiệu hôm nay" in combined_low
                or any(e in combined for e in ("🔴", "🟠", "🟡"))
            )
            if is_missing and not has_real_thoi_hieu_alert:
                continue
            has_numeric_warn = (
                (days_left is not None and days_left <= warning_days)
                or (days_th is not None and days_th <= warning_days)
            )
            if (
                any(e in combined for e in ("🔴", "🟠", "🟡", "⚠️"))
                or (not is_missing and any(kw in combined_low for kw in ("quá hạn", "hết thời hiệu", "sắp hết")))
                or has_numeric_warn
            ):
                result.append(rec)

        elif ft == "can_bo_sung_ngay":
            combined = " ".join(
                str(rec.get(k) or "")
                for k in ("canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu", "muc_do_khan_cap", "trang_thai", "trang_thai_vu_an")
            )
            combined_low = combined.lower()
            has_no_th_date = (
                not str(rec.get("ngay_het_thoi_hieu") or "").strip()
                and not _is_expired_thoi_hieu_text(combined, combined_low)
                and "sắp hết" not in combined_low
                and "trong thời hiệu" not in combined_low
            )
            if _is_missing_thoi_hieu_date_text(combined_low) or has_no_th_date:
                result.append(rec)

        elif ft == "an_tdc":
            if not _is_case_record_for_filter(rec):
                continue
            txt = f"{rec.get('giai_doan') or ''} {rec.get('trang_thai') or ''} {rec.get('trang_thai_vu_an') or ''}".lower()
            if "tạm đình chỉ" in txt or "tđc" in txt:
                result.append(rec)

        elif ft == "tin_bao_tdc":
            if not _is_tin_bao_record_for_filter(rec):
                continue
            txt = f"{rec.get('trang_thai') or ''} {rec.get('ket_qua_giai_quyet') or ''}".lower()
            if "tạm đình chỉ" in txt or "tđc" in txt:
                result.append(rec)

        else:
            result.append(rec)

    return result


_CUSTOM_EXPORT_KEY_FALLBACKS = {
    "toi_danh": ("dieu_luat", "toi_danh_hien_hanh"),
    "dieu_luat": ("toi_danh",),
    "trang_thai": ("trang_thai_vu_an", "ket_qua_giai_quyet"),
    "trang_thai_vu_an": ("trang_thai",),
    "so_ngay_thoi_hieu_con_lai": ("so_ngay_con_lai",),
    "so_ngay_con_lai": ("so_ngay_thoi_hieu_con_lai",),
}


def _get_custom_export_value(rec: dict, key: str):
    if key.startswith("extra:"):
        extra = rec.get("extra_fields") or {}
        val = extra.get(key[6:], "")
        return "" if val is None else val
    val = rec.get(key, "")
    if val is None or val == "":
        extra = rec.get("extra_fields") or {}
        if key in extra:
            val = extra.get(key, "")
    if val is None or val == "":
        for fb_key in _CUSTOM_EXPORT_KEY_FALLBACKS.get(key, ()):
            fb_val = rec.get(fb_key, "")
            if fb_val is not None and fb_val != "":
                return fb_val
    return "" if val is None else val


def export_custom_list_to_excel(
    records: list[dict],
    output_path: str,
    preset_or_columns,
    title: str = "",
    group_by_unit: bool = False,
    unit_filter: str = "",
    include_thoi_hieu_pivot: bool | None = None,
    filter_type: str = "",
) -> str:
    """Xuất danh sách hồ sơ tùy biến theo preset hoặc danh sách cột ra file Excel."""
    if openpyxl is None:
        raise RuntimeError("Thư viện openpyxl chưa được cài đặt.")

    if isinstance(preset_or_columns, dict):
        raw_columns = preset_or_columns.get("columns") or []
        filter_type = filter_type or preset_or_columns.get("filter_type", "") or ""
        sort_by = preset_or_columns.get("sort_by", "") or ""
        sort_desc = bool(preset_or_columns.get("sort_desc", False))
        report_title = title or preset_or_columns.get("name", "") or "DANH SÁCH HỒ SƠ THEO YÊU CẦU"
    else:
        raw_columns = list(preset_or_columns or [])
        filter_type = filter_type or ""
        sort_by = ""
        sort_desc = False
        report_title = title or "DANH SÁCH HỒ SƠ THEO YÊU CẦU"

    if filter_type or (unit_filter or "").strip():
        data_records = filter_records_by_preset(records or [], filter_type, unit_filter=unit_filter)
    else:
        data_records = list(records or [])

    if sort_by:
        non_empty = []
        empty = []
        for r in data_records:
            val = _get_custom_export_value(r, sort_by)
            if val is None or str(val).strip() == "":
                empty.append(r)
            else:
                non_empty.append(r)

        def _sort_key(r):
            val = _get_custom_export_value(r, sort_by)
            num = _to_number_safe(val)
            if num is not None:
                return (0, num, "")
            return (1, 0.0, str(val).strip().lower())

        non_empty.sort(key=_sort_key, reverse=sort_desc)
        data_records = non_empty + empty

    columns = []
    for col in raw_columns:
        if len(col) >= 3:
            columns.append((str(col[0]), str(col[1]), int(col[2] or 18)))
        elif len(col) == 2:
            columns.append((str(col[0]), str(col[1]), 18))

    if not columns or columns[0][0].lower() != "stt":
        columns = [("stt", "STT", 6)] + columns

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh_Sach_Theo_Yeu_Cau"
    ws.views.sheetView[0].showGridLines = True

    thin_side = Side(border_style="thin", color="CBD5E1")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    last_col_letter = get_column_letter(len(columns))

    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = report_title
    ws["A1"].font = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color="0A2540", end_color="0A2540", fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{last_col_letter}2")
    subtitle_parts = [
        f"Thời điểm xuất: {datetime.now().strftime('%d/%m/%Y %H:%M')}",
        f"Tổng số hồ sơ: {len(data_records):,}",
    ]
    if (unit_filter or "").strip():
        subtitle_parts.append(f"Đơn vị lọc: {unit_filter.strip()}")
    ws["A2"] = "  |  ".join(subtitle_parts)
    ws["A2"].font = Font(name="Segoe UI", size=9, italic=True, color="475569")
    ws["A2"].fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    ws.row_dimensions[3].height = 26

    for c_idx, (_, col_label, col_w) in enumerate(columns, start=1):
        cell = ws.cell(row=3, column=c_idx, value=col_label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        excel_w = max(10, min(col_w // 8, 45)) if col_w > 60 else max(6, min(col_w, 60))
        ws.column_dimensions[get_column_letter(c_idx)].width = excel_w

    fill_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_red = Font(name="Segoe UI", size=9, bold=True, color="991B1B")
    fill_orange = PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid")
    font_orange = Font(name="Segoe UI", size=9, bold=True, color="9A3412")
    fill_yellow = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    font_yellow = Font(name="Segoe UI", size=9, bold=True, color="854D0E")
    font_regular = Font(name="Segoe UI", size=9, color="1E293B")

    for r_idx, rec in enumerate(data_records, start=1):
        excel_row = r_idx + 3
        ws.row_dimensions[excel_row].height = 22
        for c_idx, (col_key, _, _) in enumerate(columns, start=1):
            val = r_idx if col_key.lower() == "stt" else _get_custom_export_value(rec, col_key)
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.border = thin_border
            cell.font = font_regular
            cell.alignment = Alignment(
                horizontal="center" if col_key.lower() == "stt" else "left",
                vertical="center",
                wrap_text=True,
            )

            s_val = str(val)
            s_low = s_val.lower()
            if "🔴" in s_val or "quá hạn" in s_low or "đã hết thời hiệu" in s_low or "hết thời hiệu hôm nay" in s_low:
                cell.fill = fill_red
                cell.font = font_red
            elif "🟠" in s_val:
                cell.fill = fill_orange
                cell.font = font_orange
            elif "🟡" in s_val or "sắp hết" in s_low:
                cell.fill = fill_yellow
                cell.font = font_yellow

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{last_col_letter}{max(3, 3 + len(data_records))}"

    if group_by_unit:
        ws_unit = wb.create_sheet(title="Thong_Ke_Theo_Don_Vi")
        ws_unit.views.sheetView[0].showGridLines = True

        ws_unit.merge_cells("A1:D1")
        ws_unit["A1"] = "THỐNG KÊ SỐ LƯỢNG HỒ SƠ THEO ĐƠN VỊ VKS THỤ LÝ"
        ws_unit["A1"].font = Font(name="Segoe UI", size=12, bold=True, color="FFFFFF")
        ws_unit["A1"].fill = PatternFill(start_color="0A2540", end_color="0A2540", fill_type="solid")
        ws_unit["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_unit.row_dimensions[1].height = 28

        unit_headers = [("STT", 8), ("Đơn vị VKS thụ lý", 42), ("Số lượng hồ sơ", 18), ("Tỷ lệ %", 14)]
        ws_unit.row_dimensions[2].height = 24
        for c_idx, (h_label, h_w) in enumerate(unit_headers, start=1):
            c = ws_unit.cell(row=2, column=c_idx, value=h_label)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = thin_border
            ws_unit.column_dimensions[get_column_letter(c_idx)].width = h_w

        unit_counts = {}
        for rec in data_records:
            u_name = str(rec.get("vks_thu_ly") or "").strip() or "Chưa rõ đơn vị VKS"
            unit_counts[u_name] = unit_counts.get(u_name, 0) + 1

        sorted_units = sorted(unit_counts.keys(), key=lambda x: (-unit_counts[x], x.lower()))
        total_cnt = len(data_records) or 1

        for idx, u_name in enumerate(sorted_units, start=1):
            row_i = idx + 2
            cnt = unit_counts[u_name]
            ws_unit.row_dimensions[row_i].height = 20
            vals = [idx, u_name, cnt, f"{cnt / total_cnt * 100:.1f}%"]
            for c_idx, v in enumerate(vals, start=1):
                c = ws_unit.cell(row=row_i, column=c_idx, value=v)
                c.font = font_regular
                c.border = thin_border
                c.alignment = Alignment(
                    horizontal="left" if c_idx == 2 else "center",
                    vertical="center",
                    wrap_text=True,
                )

        total_row = len(sorted_units) + 3
        ws_unit.row_dimensions[total_row].height = 22
        total_vals = ["", "TỔNG CỘNG", len(data_records), "100.0%" if data_records else "0.0%"]
        total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        total_font = Font(name="Segoe UI", size=10, bold=True, color="0F172A")
        for c_idx, v in enumerate(total_vals, start=1):
            c = ws_unit.cell(row=total_row, column=c_idx, value=v)
            c.font = total_font
            c.fill = total_fill
            c.border = thin_border
            c.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center")

        ws_unit.freeze_panes = "A3"

    eff_ft = (filter_type or "").strip().lower()
    is_case_thoi_hieu_ft = eff_ft in ("vu_an_sap_het_thoi_hieu", "vu_an_het_thoi_hieu")
    should_add_thoi_hieu_pivot = (
        include_thoi_hieu_pivot is True
        or (include_thoi_hieu_pivot is None and (eff_ft == "canh_bao_thoi_hieu" or is_case_thoi_hieu_ft))
    )

    if should_add_thoi_hieu_pivot:
        if is_case_thoi_hieu_ft:
            grid = _summarize_preset_to_poster_grid(data_records, eff_ft)
            if not grid:
                grid = [
                    ["ĐƠN VỊ", "Điều tra", "TỔNG CỘNG"],
                    ["TỔNG CỘNG", "0", "0"],
                ]
            pv_sheet_title = "Pivot_Giai_Doan_VKS"
            pv_banner_prefix = (
                "DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS"
                if eff_ft == "vu_an_het_thoi_hieu"
                else "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS"
            )
        else:
            grid = _summarize_thoi_hieu_grid(data_records)
            if not grid:
                grid = [
                    ["ĐƠN VỊ", "Đã hết thời hiệu truy cứu TNHS", "Sắp hết thời hiệu truy cứu TNHS", "TỔNG CỘNG"],
                    ["TỔNG CỘNG", "0", "0", "0"],
                ]
            pv_sheet_title = "Pivot_Thoi_Hieu_Tin_Bao"
            pv_banner_prefix = "DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU"

        ws_pivot = wb.create_sheet(title=pv_sheet_title, index=0)
        ws_pivot.views.sheetView[0].showGridLines = True

        n_cols = len(grid[0])
        last_pv_col = get_column_letter(n_cols)
        now_pv = datetime.now()
        time_str_pv = f"{now_pv.hour}H{now_pv.minute:02d} NGÀY {now_pv.strftime('%d/%m/%Y')}"
        banner_txt_pv = f"{pv_banner_prefix} CẬP NHẬT LÚC {time_str_pv}"

        ws_pivot.row_dimensions[1].height = 24
        ws_pivot.row_dimensions[2].height = 18
        ws_pivot.merge_cells(f"A1:{last_pv_col}2")
        c_pv_title = ws_pivot.cell(row=1, column=1, value=banner_txt_pv)
        c_pv_title.font = Font(name="Calibri", size=13, bold=True, color="B91C1C")
        c_pv_title.alignment = Alignment(horizontal="center", vertical="center")

        NAVY_PV = "07172C"
        NAVY_LIGHT_PV = "0F2942"
        RED_HEADER_PV = "DC2626"
        WHITE_PV = "FFFFFF"
        ZEBRA_BG_PV = "F8FAFC"
        double_bottom_pv = Border(
            left=thin_side,
            right=thin_side,
            top=thin_side,
            bottom=Side(style="double", color="0F172A"),
        )

        ws_pivot.row_dimensions[4].height = 30
        for c_idx, h_text in enumerate(grid[0], start=1):
            if c_idx == 1:
                bg_hex, h_align = NAVY_LIGHT_PV, "left"
            elif c_idx == n_cols:
                bg_hex, h_align = RED_HEADER_PV, "center"
            else:
                bg_hex, h_align = "1E3A8A", "center"
            c_hdr = ws_pivot.cell(row=4, column=c_idx, value=h_text)
            c_hdr.font = Font(name="Calibri", size=11, bold=True, color=WHITE_PV)
            c_hdr.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
            c_hdr.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
            c_hdr.border = thin_border

        cur_pv_row = 5
        for r_idx, row_vals in enumerate(grid[1:-1], start=1):
            ws_pivot.row_dimensions[cur_pv_row].height = 22
            bg_c = ZEBRA_BG_PV if r_idx % 2 == 0 else WHITE_PV
            for c_idx, raw_v in enumerate(row_vals, start=1):
                if c_idx == 1:
                    cell_v = raw_v
                    c_font = Font(name="Calibri", size=11)
                    c_align = Alignment(horizontal="left", vertical="center")
                else:
                    num_v = _to_number_safe(raw_v) if raw_v != "" else None
                    cell_v = int(round(num_v)) if num_v is not None else ""
                    if c_idx == n_cols:
                        c_font = Font(name="Calibri", size=11, bold=True, color="1E3A8A")
                    elif c_idx == 2 and isinstance(cell_v, int) and cell_v > 0:
                        c_font = Font(name="Calibri", size=11, bold=True, color="B91C1C")
                    else:
                        c_font = Font(name="Calibri", size=11, bold=isinstance(cell_v, int) and cell_v > 0)
                    c_align = Alignment(horizontal="right", vertical="center")
                c_cell = ws_pivot.cell(row=cur_pv_row, column=c_idx, value=cell_v)
                c_cell.font = c_font
                c_cell.alignment = c_align
                c_cell.fill = PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid")
                c_cell.border = thin_border
            cur_pv_row += 1

        ws_pivot.row_dimensions[cur_pv_row].height = 26
        for c_idx, raw_v in enumerate(grid[-1], start=1):
            if c_idx == 1:
                cell_v = raw_v
                h_align = "left"
                fg_hex = WHITE_PV
            else:
                num_v = _to_number_safe(raw_v)
                cell_v = int(round(num_v)) if num_v is not None else 0
                h_align = "right"
                fg_hex = "FCA5A5" if c_idx == n_cols else WHITE_PV
            c_tot = ws_pivot.cell(row=cur_pv_row, column=c_idx, value=cell_v)
            c_tot.font = Font(name="Calibri", size=11, bold=True, color=fg_hex)
            c_tot.fill = PatternFill(start_color=NAVY_PV, end_color=NAVY_PV, fill_type="solid")
            c_tot.alignment = Alignment(horizontal=h_align, vertical="center")
            c_tot.border = double_bottom_pv

        ws_pivot.column_dimensions["A"].width = 36
        for c_idx in range(2, n_cols):
            ws_pivot.column_dimensions[get_column_letter(c_idx)].width = 24
        ws_pivot.column_dimensions[last_pv_col].width = 16
        ws_pivot.freeze_panes = "B5"

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(output_path)

    if should_add_thoi_hieu_pivot and data_records:
        col_labels = [lbl for _, lbl, _ in columns]
        unit_col_label = next((lbl for lbl in col_labels if lbl.strip().lower() == "đơn vị vks thụ lý"), None)
        warn_col_label = next(
            (lbl for lbl in col_labels if lbl.strip().lower() == "cảnh báo thời hiệu"),
            None,
        ) or next(
            (lbl for lbl in col_labels if lbl.strip().lower() == "cảnh báo chi tiết"),
            None,
        )
        if unit_col_label and warn_col_label:
            val_col_label = next(
                (lbl for lbl in col_labels if lbl not in (unit_col_label, warn_col_label)),
                None,
            )
            if val_col_label:
                try:
                    try_add_native_excel_pivot(
                        out_filepath=output_path,
                        data_sheet_name="Danh_Sach_Theo_Yeu_Cau",
                        pivot_sheet_name="Pivot_Thoi_Hieu_Tin_Bao",
                        table_name="PivotThoiHieuCustom",
                        row_field=unit_col_label,
                        col_field=warn_col_label,
                        val_field=val_col_label,
                        val_caption="Số vụ",
                        row_header_caption="ĐƠN VỊ",
                        col_header_caption="Cảnh báo thời hiệu",
                        banner_prefix="DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
                        header_row=3,
                        sort_desc=True,
                        include_col_items={
                            "Đã hết thời hiệu truy cứu TNHS",
                            "Hết thời hiệu hôm nay",
                            "Sắp hết thời hiệu truy cứu TNHS",
                        },
                    )
                except Exception:
                    pass

    return output_path


def _load_pil_font(size: int, bold: bool = False):
    from PIL import ImageFont

    candidates = (
        ["segoeuib.ttf", "arialbd.ttf", "tahomabd.ttf"]
        if bold
        else ["segoeui.ttf", "arial.ttf", "tahoma.ttf"]
    )
    win_fonts_dir = os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts")
    for name in candidates:
        for path in (os.path.join(win_fonts_dir, name), name):
            try:
                return ImageFont.truetype(path, size=size)
            except OSError:
                continue
    return ImageFont.load_default()


def extract_pivot_table_grid(
    excel_filepath: str,
    sheet_name: str = "Pivot_Thoi_Hieu_Tin_Bao",
) -> list[list[str]]:
    """Đọc nguyên bản bảng PivotTable (giữ đủ các cột thực tế) thành lưới chuỗi 2 chiều."""
    if openpyxl is None or not excel_filepath or not os.path.exists(excel_filepath):
        return []

    wb = None
    try:
        wb = openpyxl.load_workbook(excel_filepath, data_only=True, read_only=True)
        target_sheet = sheet_name
        if target_sheet not in wb.sheetnames:
            for cand in ("Pivot_Thoi_Hieu_Tin_Bao", "Pivot_Giai_Doan_VKS"):
                if cand in wb.sheetnames:
                    target_sheet = cand
                    break
            else:
                pivot_cands = [s for s in wb.sheetnames if s.startswith("Pivot_")]
                if not pivot_cands:
                    return []
                target_sheet = pivot_cands[0]
        ws = wb[target_sheet]

        col_indices = []
        header_row = []
        data_rows = []
        total_row = None

        for row in ws.iter_rows(values_only=True):
            if not col_indices:
                start_col = None
                for col_idx, cell_val in enumerate(row):
                    txt = str(cell_val).strip().lower() if cell_val is not None else ""
                    if txt in ("đơn vị", "row labels"):
                        start_col = col_idx
                        break
                if start_col is not None:
                    for col_idx in range(start_col, len(row)):
                        cell_val = row[col_idx]
                        txt = str(cell_val).strip() if cell_val is not None else ""
                        if not txt:
                            break
                        low = txt.lower()
                        if low == "row labels":
                            txt = "ĐƠN VỊ"
                        elif low == "grand total":
                            txt = "TỔNG CỘNG"
                        col_indices.append(col_idx)
                        header_row.append(txt)
                    if len(col_indices) < 2:
                        col_indices = []
                        header_row = []
                continue

            vals = [row[c_idx] if c_idx < len(row) else None for c_idx in col_indices]
            if all(v is None or str(v).strip() == "" for v in vals):
                continue

            unit_name = str(vals[0]).strip() if vals[0] is not None else ""
            if not unit_name:
                continue

            if unit_name.lower() in ("tổng cộng", "grand total"):
                tot_cells = ["TỔNG CỘNG"]
                for v in vals[1:]:
                    num = _to_number_safe(v)
                    if num is not None:
                        tot_cells.append(str(int(round(num))))
                    else:
                        s_v = str(v).strip() if v is not None else ""
                        tot_cells.append(s_v if s_v else "0")
                total_row = tot_cells
                break

            data_cells = []
            num_cols = len(vals) - 1
            for idx_v, v in enumerate(vals[1:]):
                is_last = idx_v == num_cols - 1
                num = _to_number_safe(v)
                if num is not None:
                    int_v = int(round(num))
                    if int_v == 0 and not is_last:
                        data_cells.append("")
                    else:
                        data_cells.append(str(int_v))
                else:
                    s_v = str(v).strip() if v is not None else ""
                    data_cells.append(s_v if s_v else ("0" if is_last else ""))

            if any(c != "" for c in data_cells[:-1]) or data_cells[-1] not in ("", "0"):
                data_rows.append([unit_name, *data_cells])

        if not data_rows:
            return []

        if total_row is None:
            tot_cells = ["TỔNG CỘNG"]
            for c_pos in range(1, len(header_row)):
                if "%" in str(header_row[c_pos]).lower() or "tỷ lệ" in str(header_row[c_pos]).lower():
                    tot_cells.append("100.0%")
                else:
                    col_sum = sum(int(_to_number_safe(r[c_pos]) or 0) for r in data_rows)
                    tot_cells.append(str(col_sum))
            total_row = tot_cells

        sort_col_idx = len(header_row) - 1
        for h_idx, h_txt in enumerate(header_row):
            h_low = str(h_txt or "").strip().lower()
            if any(k in h_low for k in ("tổng cộng", "tổng số vụ", "tổng số tin", "grand total")):
                sort_col_idx = h_idx
                break
        else:
            if len(header_row) >= 3 and ("%" in str(header_row[-1]).lower() or "tỷ lệ" in str(header_row[-1]).lower()):
                sort_col_idx = len(header_row) - 2

        data_rows.sort(key=lambda r: (-(_to_number_safe(r[sort_col_idx]) or 0), str(r[0]).lower()))

        return [header_row, *data_rows, total_row]
    except Exception:
        return []
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def extract_pivot_table_rows(
    excel_filepath: str,
    sheet_name: str = "Pivot_Thoi_Hieu_Tin_Bao",
) -> list[tuple[str, int, int, int]]:
    """Đọc số liệu tổng hợp (Đơn vị, Đã hết, Sắp hết, Tổng cộng) trực tiếp từ sheet PivotTable trong file Excel."""
    if openpyxl is None or not excel_filepath or not os.path.exists(excel_filepath):
        return []

    wb = None
    try:
        wb = openpyxl.load_workbook(excel_filepath, data_only=True, read_only=True)
        target_sheet = sheet_name
        if target_sheet not in wb.sheetnames:
            for cand in ("Pivot_Thoi_Hieu_Tin_Bao", "Pivot_Giai_Doan_VKS"):
                if cand in wb.sheetnames:
                    target_sheet = cand
                    break
            else:
                pivot_cands = [s for s in wb.sheetnames if s.startswith("Pivot_")]
                if not pivot_cands:
                    return []
                target_sheet = pivot_cands[0]
        ws = wb[target_sheet]

        unit_col = None
        idx_da_het = None
        idx_sap_het = None
        rows = []

        def _cell_int(row_vals, col_idx):
            if col_idx is None or col_idx >= len(row_vals):
                return 0
            num = _to_number_safe(row_vals[col_idx])
            return int(round(num)) if num is not None else 0

        for row in ws.iter_rows(values_only=True):
            if unit_col is None:
                for col_idx, cell_val in enumerate(row):
                    txt = str(cell_val).strip().lower() if cell_val is not None else ""
                    if txt in ("đơn vị", "row labels"):
                        unit_col = col_idx
                        break
                if unit_col is not None:
                    for col_idx, cell_val in enumerate(row):
                        txt = str(cell_val).strip().lower() if cell_val is not None else ""
                        if txt == "đã hết thời hiệu truy cứu tnhs":
                            idx_da_het = col_idx
                        elif txt == "sắp hết thời hiệu truy cứu tnhs":
                            idx_sap_het = col_idx
                continue

            unit_val = row[unit_col] if unit_col < len(row) else None
            unit_name = str(unit_val).strip() if unit_val is not None else ""
            if not unit_name:
                continue
            if unit_name.lower() in ("tổng cộng", "grand total"):
                continue

            da_het = _cell_int(row, idx_da_het)
            sap_het = _cell_int(row, idx_sap_het)
            tong = da_het + sap_het
            if tong > 0:
                rows.append((unit_name, da_het, sap_het, tong))

        rows.sort(key=lambda item: -item[3])
        return rows
    except Exception:
        return []
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def _find_headless_browser() -> str:
    """Tìm đường dẫn trình duyệt Edge/Chrome hỗ trợ chạy headless trên Windows."""
    candidates = [
        shutil.which("msedge"),
        shutil.which("chrome"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return ""


def _render_poster_via_html(
    rows: list[tuple[str, int, int, int]],
    out_png_path: str,
    title: str = "DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
    subtitle: str = "",
    grid: list[list[str]] | None = None,
    template_id: int = 1,
    dept1: str = "",
    dept2: str = "",
) -> bool:
    """Render ảnh PNG chất lượng cao từ trang HTML poster_template.html thông qua trình duyệt headless."""
    html_template_path = get_resource_path(os.path.join("qlahs_app", "poster_template.html"))
    browser_exe = _find_headless_browser()
    if not html_template_path or not os.path.isfile(html_template_path) or not browser_exe:
        return False

    try:
        with open(html_template_path, "r", encoding="utf-8") as f:
            html_content = f.read()
        if "<!--__AUTO_POSTER_SCRIPT__-->" not in html_content:
            return False

        if not subtitle:
            now = datetime.now()
            subtitle = f"CẬP NHẬT LÚC {now.hour}h{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"

        if grid:
            raw_data = "\n".join("\t".join(str(c) for c in row) for row in grid)
        else:
            tot_het = sum(r[1] for r in rows)
            tot_sap = sum(r[2] for r in rows)
            tot_all = sum(r[3] for r in rows)

            lines = ["ĐƠN VỊ\tĐã hết thời hiệu truy cứu TNHS\tSắp hết thời hiệu truy cứu TNHS\tTỔNG CỘNG"]
            for unit, da_het, sap_het, tong in rows:
                lines.append(f"{unit}\t{da_het or ''}\t{sap_het or ''}\t{tong}")
            lines.append(f"TỔNG CỘNG\t{tot_het}\t{tot_sap}\t{tot_all}")
            raw_data = "\n".join(lines)

        payload = {
            "title": title,
            "subtitle": subtitle,
            "rawData": raw_data,
            "scale": 3,
            "template": max(1, min(8, int(template_id or 1))),
        }
        if dept1:
            payload["dept1"] = dept1
        if dept2:
            payload["dept2"] = dept2
        payload_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
        inject_script = f"<script>window.__AUTO_POSTER_DATA__ = {payload_json};</script>"
        rendered_html = html_content.replace("<!--__AUTO_POSTER_SCRIPT__-->", inject_script, 1)

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_html = os.path.join(tmp_dir, "poster_render.html")
            with open(tmp_html, "w", encoding="utf-8") as f:
                f.write(rendered_html)

            proc = subprocess.run(
                [
                    browser_exe,
                    "--headless",
                    "--disable-gpu",
                    "--no-first-run",
                    "--virtual-time-budget=3000",
                    "--dump-dom",
                    Path(tmp_html).as_uri(),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="ignore",
                timeout=25,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )

        match = re.search(r"data:image/png;base64,([A-Za-z0-9+/=]+)", proc.stdout or "")
        if not match:
            return False

        png_bytes = base64.b64decode(match.group(1))
        out_dir = os.path.dirname(os.path.abspath(out_png_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(out_png_path, "wb") as f:
            f.write(png_bytes)
        return os.path.isfile(out_png_path) and os.path.getsize(out_png_path) > 0
    except Exception:
        return False


def _extract_pivot_banner_subtitle(excel_filepath: str) -> str:
    """Trích xuất chuỗi 'CẬP NHẬT LÚC ... NGÀY ...' từ banner dòng 1-3 của sheet Pivot Excel."""
    if openpyxl is None or not excel_filepath or not os.path.exists(excel_filepath):
        return ""
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_filepath, data_only=True, read_only=True)
        candidates = [s for s in ("Pivot_Thoi_Hieu_Tin_Bao", "Pivot_Giai_Doan_VKS") if s in wb.sheetnames]
        if not candidates:
            candidates = [s for s in wb.sheetnames if s.startswith("Pivot_")]
        for sh_name in candidates:
            ws = wb[sh_name]
            for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                if r_idx >= 3:
                    break
                for cell_val in row:
                    txt = str(cell_val or "").strip()
                    if not txt:
                        continue
                    m = re.search(
                        r"(CẬP\s+NHẬT\s+LÚC\s+\d{1,2}\s*[Hh:]\s*\d{2}\s+NGÀY\s+\d{2}/\d{2}/\d{4})",
                        txt,
                        re.IGNORECASE,
                    )
                    if m:
                        raw_sub = re.sub(r"\s+", " ", m.group(1)).strip().upper()
                        return re.sub(r"(\d{1,2})\s*[H:]\s*(\d{2})", r"\1h\2", raw_sub)
        return ""
    except Exception:
        return ""
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def export_thoi_hieu_summary_png(
    records: list[dict],
    out_png_path: str,
    pivot_excel_path: str = "",
    template_id: int = 1,
    title: str = "",
    filter_type: str = "",
    unit_filter: str = "",
    subtitle: str = "",
    updated_at: datetime | None = None,
    pivot_sheet_name: str = "",
) -> str:
    """Xuất bảng tổng hợp cảnh báo thời hiệu (ưu tiên đọc nguyên bản PivotTable -> HTML poster 2580px, fallback Pillow)."""
    title_txt = (title or "").strip()
    if not title_txt:
        ft_low = (filter_type or "").strip().lower()
        if ft_low == "vu_an_sap_het_thoi_hieu":
            title_txt = "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS"
        elif ft_low == "vu_an_het_thoi_hieu":
            title_txt = "DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS"
        elif records and any("ma_vu_an" in r and not _is_tin_bao_record_for_filter(r) for r in records):
            title_txt = _infer_case_banner_prefix(records)
        else:
            title_txt = "DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU"

    sub_txt = (subtitle or "").strip()
    if not sub_txt and pivot_excel_path:
        sub_txt = _extract_pivot_banner_subtitle(pivot_excel_path)
    if not sub_txt:
        ref_dt = updated_at if isinstance(updated_at, datetime) else datetime.now()
        sub_txt = f"CẬP NHẬT LÚC {ref_dt.hour}h{ref_dt.minute:02d} NGÀY {ref_dt.strftime('%d/%m/%Y')}"

    grid: list[list[str]] = []
    if pivot_excel_path and os.path.exists(pivot_excel_path):
        try:
            target_pv_sheet = (pivot_sheet_name or "").strip() or "Pivot_Thoi_Hieu_Tin_Bao"
            grid = extract_pivot_table_grid(pivot_excel_path, sheet_name=target_pv_sheet)
        except Exception:
            grid = []
    if not grid and filter_type:
        grid = _summarize_preset_to_poster_grid(records, filter_type, unit_filter=unit_filter)

    if not grid:
        grid = _summarize_thoi_hieu_grid(records)

    if grid and _render_poster_via_html(
        [],
        out_png_path,
        title=title_txt,
        subtitle=sub_txt,
        grid=grid,
        template_id=template_id,
    ):
        return out_png_path

    rows = []
    if pivot_excel_path and os.path.exists(pivot_excel_path):
        try:
            rows = extract_pivot_table_rows(pivot_excel_path)
        except Exception:
            rows = []
    if not rows and len(grid) >= 3:
        hdr_low = [str(c).strip().lower() for c in grid[0]]
        idx_da_het = next((i for i, h in enumerate(hdr_low) if h == "đã hết thời hiệu truy cứu tnhs"), None)
        idx_hom_nay = next((i for i, h in enumerate(hdr_low) if h == "hết thời hiệu hôm nay"), None)
        idx_sap_het = next((i for i, h in enumerate(hdr_low) if h == "sắp hết thời hiệu truy cứu tnhs"), None)
        for g_row in grid[1:-1]:
            u_name = str(g_row[0]).strip() if g_row else ""
            if not u_name or u_name.lower() in ("tổng cộng", "grand total"):
                continue
            da_het_v = int(round(_to_number_safe(g_row[idx_da_het]) or 0)) if idx_da_het is not None and idx_da_het < len(g_row) else 0
            hom_nay_v = int(round(_to_number_safe(g_row[idx_hom_nay]) or 0)) if idx_hom_nay is not None and idx_hom_nay < len(g_row) else 0
            sap_het_v = int(round(_to_number_safe(g_row[idx_sap_het]) or 0)) if idx_sap_het is not None and idx_sap_het < len(g_row) else 0
            da_het_comb = da_het_v + hom_nay_v
            tong_v = da_het_comb + sap_het_v
            if tong_v > 0:
                rows.append((u_name, da_het_comb, sap_het_v, tong_v))
        rows.sort(key=lambda item: (-item[3], -item[1], item[0]))
    if not rows:
        rows = _summarize_thoi_hieu_4cols(records)

    try:
        from PIL import Image, ImageDraw, ImageFilter
    except ImportError as exc:
        raise RuntimeError("Thư viện Pillow (PIL) chưa được cài đặt để xuất ảnh PNG.") from exc

    tot_da_het = sum(r[1] for r in rows)
    tot_sap_het = sum(r[2] for r in rows)
    tot_all = sum(r[3] for r in rows)

    s = 2
    W = 860
    img_w = W * s  # 1720px cố định

    pad_x = 36 * s
    top_pad = 24 * s
    bottom_pad = 30 * s
    table_w = img_w - pad_x * 2  # 788 * s

    col_widths = [268 * s, 185 * s, 185 * s, 150 * s]
    col_xs = [pad_x]
    for cw in col_widths[:-1]:
        col_xs.append(col_xs[-1] + cw)

    logo_block_h = 52 * s
    title_h = 34 * s
    sub_h = 24 * s
    gap_after_sub = 18 * s
    header_h = 54 * s
    gap_after_header = 8 * s
    row_h = 40 * s
    row_gap = 6 * s
    total_h = 46 * s
    gap_before_total = 4 * s

    body_count = max(len(rows), 1)
    body_h = body_count * row_h + max(body_count - 1, 0) * row_gap
    img_h = (
        top_pad
        + logo_block_h
        + title_h
        + sub_h
        + gap_after_sub
        + header_h
        + gap_after_header
        + body_h
        + gap_before_total
        + total_h
        + bottom_pad
    )

    # Nền gradient sáng #f5f7fa -> #ffffff -> #e8edf3
    grad_strip = Image.new("RGB", (1, img_h))
    mid_y = img_h // 2
    c_top = (245, 247, 250)
    c_mid = (255, 255, 255)
    c_bot = (232, 237, 243)
    grad_px = []
    for yy in range(img_h):
        if yy <= mid_y:
            t = yy / max(mid_y, 1)
            rgb = tuple(int(c_top[i] + (c_mid[i] - c_top[i]) * t) for i in range(3))
        else:
            t = (yy - mid_y) / max(img_h - 1 - mid_y, 1)
            rgb = tuple(int(c_mid[i] + (c_bot[i] - c_mid[i]) * t) for i in range(3))
        grad_px.append(rgb)
    grad_strip.putdata(grad_px)
    base_img = grad_strip.resize((img_w, img_h), Image.Resampling.BILINEAR).convert("RGBA")

    # Các quầng bokeh mềm màu xanh lá nhạt & xám nhạt ở viền
    bokeh_layer = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
    b_draw = ImageDraw.Draw(bokeh_layer)
    bokeh_blobs = [
        (-80 * s, -60 * s, 260 * s, 220 * s, (154, 184, 118, 52)),
        (img_w - 220 * s, -40 * s, img_w + 110 * s, 260 * s, (148, 163, 184, 48)),
        (-100 * s, img_h // 2 - 120 * s, 180 * s, img_h // 2 + 160 * s, (148, 163, 184, 40)),
        (img_w - 190 * s, img_h - 240 * s, img_w + 100 * s, img_h + 70 * s, (154, 184, 118, 56)),
        (-60 * s, img_h - 180 * s, 220 * s, img_h + 80 * s, (148, 163, 184, 46)),
    ]
    for x0, y0, x1, y1, color in bokeh_blobs:
        b_draw.ellipse([x0, y0, x1, y1], fill=color)
    bokeh_layer = bokeh_layer.filter(ImageFilter.GaussianBlur(radius=42 * s))
    img = Image.alpha_composite(base_img, bokeh_layer)

    # Layer bóng đổ mềm cho các viên thuốc & logo
    shadow_layer = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
    sh_draw = ImageDraw.Draw(shadow_layer)

    logo_x = pad_x
    logo_y = top_pad
    logo_sz = 44 * s
    sh_draw.rounded_rectangle(
        [logo_x + 2 * s, logo_y + 3 * s, logo_x + logo_sz + 2 * s, logo_y + logo_sz + 3 * s],
        radius=10 * s,
        fill=(15, 23, 42, 38),
    )

    y_cursor = top_pad + logo_block_h + title_h + sub_h + gap_after_sub
    y_header = y_cursor
    pill_gap = 6 * s
    w_hdr_left = col_widths[0] + col_widths[1] + col_widths[2] - pill_gap
    x_hdr_right = col_xs[3]
    sh_draw.rounded_rectangle(
        [pad_x, y_header + 3 * s, pad_x + w_hdr_left, y_header + header_h + 3 * s],
        radius=12 * s,
        fill=(15, 23, 42, 26),
    )
    sh_draw.rounded_rectangle(
        [x_hdr_right, y_header + 3 * s, pad_x + table_w, y_header + header_h + 3 * s],
        radius=12 * s,
        fill=(15, 23, 42, 30),
    )

    y_row_sim = y_header + header_h + gap_after_header
    for _ in range(body_count):
        sh_draw.rounded_rectangle(
            [pad_x, y_row_sim + 2 * s, pad_x + table_w, y_row_sim + row_h + 2 * s],
            radius=10 * s,
            fill=(15, 23, 42, 18),
        )
        y_row_sim += row_h + row_gap

    y_tot_sim = y_row_sim - row_gap + gap_before_total
    sh_draw.rounded_rectangle(
        [pad_x, y_tot_sim + 3 * s, pad_x + table_w, y_tot_sim + total_h + 3 * s],
        radius=12 * s,
        fill=(15, 23, 42, 34),
    )

    shadow_layer = shadow_layer.filter(ImageFilter.GaussianBlur(radius=4 * s))
    img = Image.alpha_composite(img, shadow_layer).convert("RGB")
    draw = ImageDraw.Draw(img)

    font_brand_top = _load_pil_font(11 * s, bold=True)
    font_brand_sub = _load_pil_font(12 * s, bold=True)
    font_title = _load_pil_font(23 * s, bold=True)
    font_sub = _load_pil_font(14 * s, bold=True)
    font_hdr = _load_pil_font(13 * s, bold=True)
    font_unit = _load_pil_font(14 * s, bold=True)
    font_num = _load_pil_font(15 * s, bold=False)
    font_num_bold = _load_pil_font(16 * s, bold=True)
    font_tot = _load_pil_font(15 * s, bold=True)

    # Vẽ logo tòa nhà nền đỏ gradient (#DC1C24 -> #B01017) bo góc
    logo_grad = Image.new("RGBA", (logo_sz, logo_sz), (0, 0, 0, 0))
    lg_draw = ImageDraw.Draw(logo_grad)
    for ly in range(logo_sz):
        t = ly / max(logo_sz - 1, 1)
        rc = int(220 + (176 - 220) * t)
        gc = int(28 + (16 - 28) * t)
        bc = int(36 + (23 - 36) * t)
        lg_draw.line([(0, ly), (logo_sz, ly)], fill=(rc, gc, bc, 255))
    mask = Image.new("L", (logo_sz, logo_sz), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, logo_sz - 1, logo_sz - 1], radius=10 * s, fill=255)
    img.paste(logo_grad, (logo_x, logo_y), mask)

    # Hình tòa nhà trắng sắc nét bên trong logo
    cx_l = logo_x + logo_sz / 2
    draw.polygon(
        [
            (cx_l, logo_y + 8 * s),
            (logo_x + 9 * s, logo_y + 16 * s),
            (logo_x + logo_sz - 9 * s, logo_y + 16 * s),
        ],
        fill="#FFFFFF",
    )
    draw.rectangle([logo_x + 10 * s, logo_y + 17 * s, logo_x + logo_sz - 10 * s, logo_y + 19 * s], fill="#FFFFFF")
    for col_offset in (-9, -3, 3, 9):
        bx = cx_l + col_offset * s
        draw.rectangle([bx - 1.5 * s, logo_y + 21 * s, bx + 1.5 * s, logo_y + 32 * s], fill="#FFFFFF")
    draw.rectangle([logo_x + 9 * s, logo_y + 33 * s, logo_x + logo_sz - 9 * s, logo_y + 36 * s], fill="#FFFFFF")

    brand_x = logo_x + logo_sz + 10 * s
    draw.text((brand_x, logo_y + 13 * s), "BỘ PHẬN CNTT", fill="#D71920", font=font_brand_top, anchor="lm")
    draw.text((brand_x, logo_y + 31 * s), "VP VKSND TP.HCM", fill="#1A1A1A", font=font_brand_sub, anchor="lm")

    # Tiêu đề chính & phụ
    now = datetime.now()
    title_txt = "DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU"
    sub_txt = f"CẬP NHẬT LÚC {now.hour}h{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"

    y_title = top_pad + logo_block_h
    draw.text((img_w / 2, y_title + title_h / 2), title_txt, fill="#D71920", font=font_title, anchor="mm")
    y_sub = y_title + title_h
    draw.text((img_w / 2, y_sub + sub_h / 2), sub_txt, fill="#1A1A1A", font=font_sub, anchor="mm")

    # Header dạng viên thuốc bo tròn
    draw.rounded_rectangle(
        [pad_x, y_header, pad_x + w_hdr_left, y_header + header_h],
        radius=12 * s,
        fill="#D2D5DA",
    )
    for div_x in (col_xs[1], col_xs[2]):
        draw.line(
            [(div_x, y_header + 10 * s), (div_x, y_header + header_h - 10 * s)],
            fill="#B8BDC5",
            width=max(1, s),
        )
    draw.rounded_rectangle(
        [x_hdr_right, y_header, pad_x + table_w, y_header + header_h],
        radius=12 * s,
        fill="#D71920",
    )

    draw.text((col_xs[0] + 18 * s, y_header + header_h / 2), "ĐƠN VỊ", fill="#1A1A1A", font=font_hdr, anchor="lm")
    draw.multiline_text(
        (col_xs[1] + col_widths[1] / 2, y_header + header_h / 2),
        "ĐÃ HẾT THỜI HIỆU\nTRUY CỨU TNHS",
        fill="#1A1A1A",
        font=font_hdr,
        anchor="mm",
        align="center",
        spacing=3 * s,
    )
    draw.multiline_text(
        (col_xs[2] + col_widths[2] / 2, y_header + header_h / 2),
        "SẮP HẾT THỜI HIỆU\nTRUY CỨU TNHS",
        fill="#1A1A1A",
        font=font_hdr,
        anchor="mm",
        align="center",
        spacing=3 * s,
    )
    draw.text(
        (col_xs[3] + col_widths[3] / 2, y_header + header_h / 2),
        "TỔNG CỘNG",
        fill="#FFFFFF",
        font=font_hdr,
        anchor="mm",
    )

    # Các hàng dữ liệu dạng viên thuốc bo tròn xen kẽ #FFFFFF / #F3F4F6
    y_row = y_header + header_h + gap_after_header
    if rows:
        for idx, (u, da_het, sap_het, tot_u) in enumerate(rows):
            pill_bg = "#F3F4F6" if idx % 2 == 1 else "#FFFFFF"
            draw.rounded_rectangle(
                [pad_x, y_row, pad_x + table_w, y_row + row_h],
                radius=10 * s,
                fill=pill_bg,
                outline="#E5E7EB",
                width=max(1, s),
            )
            for div_x in (col_xs[1], col_xs[2], col_xs[3]):
                draw.line(
                    [(div_x, y_row + 8 * s), (div_x, y_row + row_h - 8 * s)],
                    fill="#E5E7EB",
                    width=max(1, s),
                )

            short_u = _shorten_unit_name_for_poster(u)
            draw.text((col_xs[0] + 18 * s, y_row + row_h / 2), short_u, fill="#1A1A1A", font=font_unit, anchor="lm")
            if da_het > 0:
                draw.text(
                    (col_xs[1] + col_widths[1] / 2, y_row + row_h / 2),
                    str(da_het),
                    fill="#1A1A1A",
                    font=font_num_bold,
                    anchor="mm",
                )
            if sap_het > 0:
                draw.text(
                    (col_xs[2] + col_widths[2] / 2, y_row + row_h / 2),
                    str(sap_het),
                    fill="#1A1A1A",
                    font=font_num,
                    anchor="mm",
                )
            draw.text(
                (col_xs[3] + col_widths[3] / 2, y_row + row_h / 2),
                str(tot_u),
                fill="#D71920",
                font=font_num_bold,
                anchor="mm",
            )
            y_row += row_h + row_gap
    else:
        draw.rounded_rectangle(
            [pad_x, y_row, pad_x + table_w, y_row + row_h],
            radius=10 * s,
            fill="#FFFFFF",
            outline="#E5E7EB",
            width=max(1, s),
        )
        draw.text(
            (pad_x + table_w / 2, y_row + row_h / 2),
            "Không có đơn vị nào có vụ việc cảnh báo hết/sắp hết thời hiệu.",
            fill="#64748B",
            font=font_num,
            anchor="mm",
        )
        y_row += row_h + row_gap

    # Hàng cuối TỔNG CỘNG: viên thuốc đen #1A1A1A, ô cuối lồng viên thuốc đỏ #D71920
    y_tot = y_row - row_gap + gap_before_total
    draw.rounded_rectangle(
        [pad_x, y_tot, pad_x + table_w, y_tot + total_h],
        radius=12 * s,
        fill="#1A1A1A",
    )
    draw.rounded_rectangle(
        [col_xs[3], y_tot, pad_x + table_w, y_tot + total_h],
        radius=12 * s,
        fill="#D71920",
    )
    draw.text((col_xs[0] + 18 * s, y_tot + total_h / 2), "TỔNG CỘNG", fill="#FFFFFF", font=font_tot, anchor="lm")
    draw.text(
        (col_xs[1] + col_widths[1] / 2, y_tot + total_h / 2),
        str(tot_da_het),
        fill="#FFFFFF",
        font=font_tot,
        anchor="mm",
    )
    draw.text(
        (col_xs[2] + col_widths[2] / 2, y_tot + total_h / 2),
        str(tot_sap_het),
        fill="#FFFFFF",
        font=font_tot,
        anchor="mm",
    )
    draw.text(
        (col_xs[3] + col_widths[3] / 2, y_tot + total_h / 2),
        str(tot_all),
        fill="#FFFFFF",
        font=font_tot,
        anchor="mm",
    )

    out_dir = os.path.dirname(os.path.abspath(out_png_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    img.save(out_png_path, format="PNG")
    return out_png_path


# ==============================================================================
# HỆ THỐNG CÁC CỬA SỔ HỘI THOẠI BỔ SUNG (DIALOGS)
# ==============================================================================

