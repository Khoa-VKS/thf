#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import json
import os
import queue
import re
import sys
import threading
import time
import unicodedata
from datetime import datetime, date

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

from qlahs_app.config import CURRENT_CONFIG
from qlahs_app.normalizers import *


def _get_warning_thresholds():
    """Return configured urgency day thresholds (urgent, very_urgent, warning)."""
    th = CURRENT_CONFIG.get("warning_thresholds", {}) if isinstance(CURRENT_CONFIG, dict) else {}
    defaults = (("urgent_days", 30), ("very_urgent_days", 60), ("warning_days", 90))
    values = []
    for key, default in defaults:
        try:
            values.append(int(th.get(key, default)))
        except (TypeError, ValueError):
            values.append(default)
    return tuple(values)

def parse_defendant_detail_rows(raw_rows, progress_cb=None, filename=""):
    """
    Bóc tách danh sách bị can chi tiết (định dạng 10 cột phẳng xuất từ QLAHS).
    Gồm: STT, Mã bị can, Họ tên, Ngày sinh, Giới tính, CCCD, Địa chỉ, Điều luật, Loại tội, Trạng thái.
    Hỗ trợ gom các dòng bổ sung khoản/điểm của cùng một bị can và chuẩn hóa ngày sinh DD/MM/YYYY.
    """
    if not raw_rows:
        return []

    header_rows = []
    for r_idx, row in enumerate(raw_rows):
        if not row:
            continue
        c0 = str(row[0] or "").strip().lower()
        c1 = str(row[1] or "").strip().lower() if len(row) > 1 and row[1] is not None else ""
        c2 = str(row[2] or "").strip().lower() if len(row) > 2 and row[2] is not None else ""
        if c0 == "stt" and ("mã bị can" in c1 or "họ tên" in c2):
            header_rows.append(r_idx)

    if not header_rows:
        header_rows = [0]

    records = []
    for blk_idx, hr in enumerate(header_rows):
        next_hr = header_rows[blk_idx + 1] if blk_idx + 1 < len(header_rows) else len(raw_rows)
        current_rec = None

        for r_idx in range(hr + 1, next_hr):
            row = raw_rows[r_idx]
            if not row:
                continue
            c0 = str(row[0] or "").strip().lower()
            c1 = str(row[1] or "").strip() if len(row) > 1 and row[1] is not None else ""
            c2 = str(row[2] or "").strip() if len(row) > 2 and row[2] is not None else ""
            c7 = str(row[7] or "").strip() if len(row) > 7 and row[7] is not None else ""

            if c0 == "stt" and ("mã bị can" in c1.lower() or "họ tên" in c2.lower()):
                continue

            if not c1 and not c2 and c7 and current_rec:
                current_rec["dieu_luat"] += "\n" + c7
                continue

            if c1 and (c1.startswith("VA_") or c1.startswith("E01") or c1.startswith("010") or re.match(r"^[A-Za-z0-9_\.]+$", c1)):
                if current_rec:
                    records.append(current_rec)

                ns_val = row[3] if len(row) > 3 else None
                ns_str = ""
                if isinstance(ns_val, (datetime, date)):
                    ns_str = ns_val.strftime("%d/%m/%Y")
                elif ns_val:
                    ns_raw = str(ns_val).strip()[:10]
                    m_dt = re.match(r"^(\d{4})-(\d{2})-(\d{2})", ns_raw)
                    if m_dt:
                        ns_str = f"{m_dt.group(3)}/{m_dt.group(2)}/{m_dt.group(1)}"
                    else:
                        ns_str = ns_raw

                cccd_val = str(row[5] or "").strip() if len(row) > 5 and row[5] is not None else ""
                if cccd_val.isdigit() and len(cccd_val) == 11:
                    cccd_val = "0" + cccd_val

                m_va = ""
                m_match = re.match(r"^(VA_[A-Za-z0-9_\.]+?)_\d{2,3}$", c1)
                if m_match:
                    m_va = m_match.group(1)

                addr = str(row[6] or "").strip() if len(row) > 6 and row[6] is not None else ""
                tinh_val = detect_province(addr) if addr else ""

                current_rec = {
                    "stt": len(records) + 1,
                    "nguon_du_lieu": filename,
                    "ma_vu_an": m_va,
                    "ten_vu_an": "",
                    "cqdt": "",
                    "tinh_thanh": tinh_val,
                    "giai_doan": "Điều tra",
                    "ma_bi_can": c1,
                    "ten_bi_can": c2,
                    "ngay_sinh": ns_str,
                    "so_cccd": cccd_val,
                    "gioi_tinh": str(row[4] or "").strip() if len(row) > 4 and row[4] is not None else "",
                    "dia_chi": addr,
                    "dieu_luat": c7,
                    "loai_toi": str(row[8] or "").strip() if len(row) > 8 and row[8] is not None else "",
                    "trang_thai": str(row[9] or "").strip() if len(row) > 9 and row[9] is not None else "",
                    "block_idx": blk_idx
                }

        if current_rec:
            records.append(current_rec)

    return records



def parse_qlahs_rows(raw_rows, progress_cb=None, filename=""):
    """Bóc tách danh sách dòng thô từ Excel QLAHS thành danh sách bản ghi 12 cột chuẩn.
    Tự động hỗ trợ cả 2 định dạng:
    - Định dạng A: Khối 5 cột thô (Bị can, Đình nã, Truy nã)
    - Định dạng B: Danh sách 10 cột chi tiết (Mã bị can, Họ tên, CCCD, Địa chỉ...)
    """
    if not raw_rows:
        return []

    is_detail_format = any(
        isinstance(row, (list, tuple)) and len(row) > 1 and
        str(row[0] or "").strip().lower() == "stt" and
        "mã bị can" in str(row[1] or "").strip().lower()
        for row in raw_rows[:15]
    )
    if is_detail_format:
        return parse_defendant_detail_rows(raw_rows, progress_cb, filename=filename)

    blocks = []
    current_block = None

    for row in raw_rows:
        vals = [row[i] if i < len(row) else None for i in range(5)]
        texts = []
        for v in vals:
            if v is None:
                texts.append("")
            else:
                s = str(v).strip()
                if s.startswith('="') and s.endswith('"'):
                    s = s[2:-1].strip()
                texts.append(s)

        if not any(texts):
            continue

        c0_low = texts[0].lower()
        c1_low = texts[1].lower()
        c2_low = texts[2].lower()
        if c0_low == "stt" or "thông tin hồ sơ" in c1_low or (c1_low == "" and c2_low == "họ tên"):
            continue

        b_lines = [x.strip() for x in texts[1].replace("\r\n", "\n").split("\n") if x.strip()]
        starts_new_block = any(RE_GIAI_DOAN_START.search(ln) for ln in b_lines)

        if starts_new_block:
            if current_block is not None:
                blocks.append(current_block)
            current_block = {"A": [], "B": [], "C": [], "D": [], "E": []}

        if current_block is None:
            current_block = {"A": [], "B": [], "C": [], "D": [], "E": []}

        for idx, key in enumerate(["A", "B", "C", "D", "E"]):
            if texts[idx]:
                current_block[key].append(texts[idx])

    if current_block is not None and any(current_block.values()):
        blocks.append(current_block)

    total_blocks = len(blocks)
    records = []
    for idx, blk in enumerate(blocks, start=1):
        if progress_cb and total_blocks > 300 and idx % 200 == 0:
            progress_cb(
                f"Đang chuẩn hóa & nhận dạng Tỉnh/Thành: {idx:,}/{total_blocks:,} bị can...",
                "Đang phân tích các giai đoạn và điều luật..."
            )

        a_lines = clean_lines(blk["A"])
        b_lines = clean_lines(blk["B"])
        c_lines = clean_lines(blk["C"])
        d_lines = clean_lines(blk["D"])
        e_lines = clean_lines(blk["E"])

        stt_val = idx
        for a_ln in a_lines:
            if a_ln.isdigit():
                stt_val = int(a_ln)
                break

        giai_doan = ""
        b_rem = []
        for ln in b_lines:
            m_gd = RE_GIAI_DOAN_VAL.match(ln)
            if m_gd and not giai_doan:
                giai_doan = m_gd.group(1).strip()
            else:
                b_rem.append(ln)

        ma_vu_an, ten_vu_an, cqdt = "", "", ""
        if len(b_rem) >= 3:
            ma_vu_an = b_rem[0]
            cqdt = b_rem[-1]
            ten_vu_an = " - ".join(b_rem[1:-1])
        elif len(b_rem) == 2:
            ma_vu_an = b_rem[0]
            if any(b_rem[1].lower().startswith(p) for p in CQDT_PREFIXES):
                cqdt = b_rem[1]
            else:
                ten_vu_an = b_rem[1]
        elif len(b_rem) == 1:
            ma_vu_an = b_rem[0]

        # Tự động đọc và nhận dạng Tỉnh/Thành bằng regex tiền biên dịch siêu tốc
        tinh_thanh = detect_province(cqdt, ten_vu_an)

        ngay_sinh, so_cccd = "", ""
        c_rem = []
        for ln in c_lines:
            m_ns = RE_NGAY_SINH.match(ln)
            m_cccd = RE_CCCD.match(ln)
            if m_ns and not ngay_sinh:
                ngay_sinh = m_ns.group(1).strip()
            elif m_cccd and not so_cccd:
                so_cccd = m_cccd.group(1).strip()
            else:
                c_rem.append(ln)

        ma_bi_can, ten_bi_can = "", ""
        if len(c_rem) >= 2:
            ma_bi_can = c_rem[0]
            ten_bi_can = " ".join(c_rem[1:])
        elif len(c_rem) == 1:
            if re.search(r"\d", c_rem[0]):
                ma_bi_can = c_rem[0]
            else:
                ten_bi_can = c_rem[0]

        dieu_luat = "; ".join(dict.fromkeys(d_lines))
        trang_thai = "; ".join(dict.fromkeys(e_lines))

        records.append({
            "stt": stt_val,
            "ma_vu_an": ma_vu_an,
            "ten_vu_an": ten_vu_an,
            "cqdt": cqdt,
            "tinh_thanh": tinh_thanh,
            "giai_doan": giai_doan,
            "ma_bi_can": ma_bi_can,
            "ten_bi_can": ten_bi_can,
            "ngay_sinh": ngay_sinh,
            "so_cccd": so_cccd,
            "dieu_luat": dieu_luat,
            "trang_thai": trang_thai,
        })

    return records



def parse_case_header_to_col_map(row):
    """
    Phân tích linh hoạt tiêu đề cột thành map vị trí tương ứng cho Sổ/Báo cáo vụ án QLAHS.
    Hỗ trợ mọi biến thể tiêu đề của QLAHS từ trực tuyến, kết xuất danh sách, hoặc copy tay.
    """
    r_strs = [str(c or "").strip().lower() for c in row]
    col_map = {
        "va": 1,
        "ma_va": None,
        "tl": None,
        "bc": None,
        "td": None,
        "lt": None,
        "cb": None,
        "tt": None,
        "bm": None,
        "dv": None,
        "dv_moi": None,
        "qd_tdc_dc": None,
        "thoi_diem_xay_ra": None,
    }
    has_explicit_va = False
    has_explicit_dv = False
    for idx, c_text in enumerate(r_strs):
        if not c_text:
            continue
        if "thông tin vụ án" in c_text:
            col_map["va"] = idx
            has_explicit_va = True
        elif c_text in ("mã vụ án", "mã va") or "mã vụ án" in c_text:
            col_map["ma_va"] = idx
            if not has_explicit_va:
                col_map["va"] = idx
        elif "thông tin thụ lý" in c_text:
            col_map["tl"] = idx
        elif "loại thụ lý" in c_text:
            if col_map["tl"] is None:
                col_map["tl"] = idx
        elif "thông tin bị can" in c_text or "bị can" in c_text:
            col_map["bc"] = idx
        elif "loại tội" in c_text:
            col_map["lt"] = idx
        elif ("tội danh" in c_text or c_text == "tội" or "thông tin tội danh" in c_text) and "loại tội" not in c_text:
            col_map["td"] = idx
        elif "cán bộ" in c_text or "kiểm sát viên" in c_text:
            col_map["cb"] = idx
        elif "trạng thái vụ án" in c_text and "2" not in c_text:
            col_map["tt"] = idx
        elif "trạng thái biểu mẫu" in c_text or "biểu mẫu" in c_text:
            col_map["bm"] = idx
        elif "quyết định tạm đình chỉ" in c_text or "quyết định đình chỉ" in c_text:
            col_map["qd_tdc_dc"] = idx
        elif "thời điểm xảy ra" in c_text:
            col_map["thoi_diem_xay_ra"] = idx
        elif "mới nhất" in c_text or "cập nhật mới" in c_text or "đơn vị cập nhật" in c_text:
            col_map["dv_moi"] = idx
        elif c_text in ("đơn vị2", "đơn vị 2", "đơn vị vks thụ lý", "vks thụ lý", "đơn vị thụ lý", "đơn vị vks"):
            col_map["dv"] = idx
            has_explicit_dv = True
        elif c_text in ("đơn vị3", "đơn vị 3") and not has_explicit_dv:
            col_map["dv"] = idx
            has_explicit_dv = True
        elif c_text in ("đơn vị", "vks") and col_map["dv"] is None:
            col_map["dv"] = idx
    return col_map



def detect_initial_case_col_map(raw_rows):
    """Xác định cấu trúc cột ban đầu từ hàng tiêu đề hoặc phân tích nội dung dữ liệu 35 dòng đầu."""
    for r in raw_rows[:25]:
        if not r or not isinstance(r, (list, tuple)):
            continue
        line_str = " ".join(str(c or "").strip().lower() for c in r)
        if "thông tin vụ án" in line_str or "mã vụ án" in line_str:
            return parse_case_header_to_col_map(r)

    col_map = {
        "va": None,
        "ma_va": None,
        "tl": None,
        "bc": None,
        "td": None,
        "lt": None,
        "cb": None,
        "tt": None,
        "bm": None,
        "dv": None,
        "dv_moi": None,
        "qd_tdc_dc": None,
        "thoi_diem_xay_ra": None,
    }
    col_scores = {}
    for r in raw_rows[:35]:
        if not r or not isinstance(r, (list, tuple)):
            continue
        for idx, val in enumerate(r):
            if val is None:
                continue
            v_s = str(val).strip().replace("\xa0", " ")
            v_low = v_s.lower()
            if not v_s:
                continue
            if idx not in col_scores:
                col_scores[idx] = set()
            is_va_cell = v_s.upper().startswith("VA_") or "số qđ khởi tố:" in v_low
            if is_va_cell:
                if "\n" in v_s or "số qđ khởi tố:" in v_low or "ngày ra qđ khởi tố:" in v_low:
                    col_scores[idx].add("va")
                else:
                    col_scores[idx].add("ma_va")
            if "số thụ lý:" in v_low or "ngày thụ lý:" in v_low or "thụ lý mới" in v_low:
                col_scores[idx].add("tl")
            if "tổng số bị can:" in v_low or "bị can đầu vụ:" in v_low:
                col_scores[idx].add("bc")
            if any(x in v_low for x in ("đặc biệt nghiêm trọng", "ít nghiêm trọng", "rất nghiêm trọng", "nghiêm trọng")):
                col_scores[idx].add("lt")
            if (
                not is_va_cell
                and not v_low.endswith((".xlsx", ".xls", ".csv"))
                and ("điều " in v_low or "khoản " in v_low or "tội " in v_low)
            ):
                col_scores[idx].add("td")
            if "cán bộ thụ lý:" in v_low or "cán bộ giải quyết:" in v_low:
                col_scores[idx].add("cb")
            if not v_low.endswith((".xlsx", ".xls", ".csv")) and is_procedural_status_text(v_s):
                col_scores[idx].add("tt")
            if is_form_status_text(v_s):
                col_scores[idx].add("bm")
            if re.match(r"^(?:phòng|khu vực|vksnd)\s+\d+", v_low):
                col_scores[idx].add("dv")

    for idx, tags in col_scores.items():
        if "va" in tags and col_map["va"] is None:
            col_map["va"] = idx
        if "ma_va" in tags and col_map["ma_va"] is None:
            col_map["ma_va"] = idx
        if "tl" in tags and col_map["tl"] is None:
            col_map["tl"] = idx
        if "bc" in tags and col_map["bc"] is None:
            col_map["bc"] = idx
        if "lt" in tags and col_map["lt"] is None:
            col_map["lt"] = idx
        if "td" in tags and col_map["td"] is None:
            col_map["td"] = idx
        if "cb" in tags and col_map["cb"] is None:
            col_map["cb"] = idx
        if "tt" in tags and col_map["tt"] is None:
            col_map["tt"] = idx
        if "bm" in tags and col_map["bm"] is None:
            col_map["bm"] = idx
        if "dv" in tags and col_map["dv"] is None:
            col_map["dv"] = idx

    if col_map["va"] is None:
        col_map["va"] = col_map["ma_va"] if col_map["ma_va"] is not None else 1

    return col_map



def parse_qlahs_case_report_rows(raw_rows, progress_cb=None, filename=""):
    file_context_unit = detect_file_unit(filename, raw_rows)
    """Bóc tách Báo cáo danh sách hồ sơ vụ án (8 cột: STT, Thông tin vụ án, Loại tội, Tội, Thông tin bị can, Loại thụ lý, Trạng thái vụ án, Trạng thái biểu mẫu)."""
    cases = []
    current_col_map = detect_initial_case_col_map(raw_rows)

    for r_i, row in enumerate(raw_rows, 1):
        if not row or not any(row):
            continue
        line_str = " ".join(str(c or "").lower() for c in row)
        if "thông tin vụ án" in line_str or "mã vụ án" in line_str:
            current_col_map = parse_case_header_to_col_map(row)
            continue
        c0 = str(row[0] if len(row) > 0 and row[0] is not None else "").strip()
        has_row_va_code = any(str(c or "").strip().upper().startswith(("VA_", "VA-")) for c in row)
        if c0.lower() == "stt" or "thời gian kết xuất" in line_str or ("danh sách hồ sơ" in line_str and not has_row_va_code):
            continue

        def get_c(c_idx):
            if c_idx is not None and len(row) > c_idx and row[c_idx] is not None:
                return str(row[c_idx]).strip().replace("\xa0", " ")
            return ""

        c1 = get_c(current_col_map.get("va"))
        if not c1 or c1.lower() == "thông tin vụ án" or (re.match(r"^column\d+$", c1.lower()) and not has_row_va_code):
            continue

        c2 = get_c(current_col_map.get("lt"))
        c3 = get_c(current_col_map.get("td"))
        c4 = get_c(current_col_map.get("bc"))
        c5 = get_c(current_col_map.get("tl"))
        c_cb = get_c(current_col_map.get("cb"))
        c_ma_va = get_c(current_col_map.get("ma_va"))
        c6 = get_c(current_col_map.get("tt"))
        c7 = get_c(current_col_map.get("bm"))
        c_dv = get_c(current_col_map.get("dv"))
        c_dv_moi = get_c(current_col_map.get("dv_moi"))

        # Lưới an toàn tự chữa lành nếu dữ liệu bị lệch cột
        if is_procedural_status_text(c_cb):
            if is_form_status_text(c6):
                c7 = c6
            c6 = c_cb
            c_cb = ""
        if is_procedural_status_text(c7) and not is_procedural_status_text(c6) and c6:
            c_cb = c6
            c6 = c7
            c7 = ""
        if is_form_status_text(c6) and not c7:
            c7 = c6
            c6 = ""

        lines = [ln.strip() for ln in c1.replace("\r\n", "\n").split("\n") if ln.strip()]
        ma_va = lines[0] if lines else ""
        if c_ma_va and (not ma_va or not ma_va.upper().startswith("VA_")):
            ma_va = c_ma_va
        ten_va = []
        so_qd = ""
        ngay_qd = ""
        ngay_tn = ""
        thoi_han = ""
        ngay_het_th = ""
        canh_bao = ""

        for ln in lines[1:]:
            ln_low = ln.lower()
            if ln_low.startswith("mã số qđ khởi tố vụ án:") or ln_low.startswith("số qđ khởi tố:"):
                so_qd = ln.split(":", 1)[1].strip()
            elif ln_low.startswith("ngày ra qđ khởi tố:"):
                ngay_qd = ln.split(":", 1)[1].strip()
            elif ln_low.startswith("ngày tiếp nhận hồ sơ:"):
                ngay_tn = ln.split(":", 1)[1].strip()
            elif ln_low.startswith("thời hạn xử lý:") or ln_low.startswith("thời hạn giải quyết:"):
                thoi_han = ln.split(":", 1)[1].strip()
            elif ln_low.startswith("ngày hết thời hiệu"):
                ngay_het_th = ln.split(":", 1)[1].strip()
            elif "quá hạn" in ln_low or "thời hiệu" in ln_low or "sắp hết" in ln_low:
                canh_bao = ln
            else:
                ten_va.append(ln)

        full_ten_va = " - ".join(ten_va)
        bc_dau_vu = ""
        tong_bc = ""
        if c4:
            for bc_ln in c4.split("\n"):
                bc_low = bc_ln.lower()
                if "bị can đầu vụ:" in bc_low:
                    bc_dau_vu = bc_ln.split(":", 1)[1].strip()
                elif "tổng số bị can:" in bc_low:
                    tong_bc = bc_ln.split(":", 1)[1].strip()
                elif not bc_dau_vu:
                    bc_dau_vu = bc_ln.strip()

        prov, vks_tl = parse_case_code_unit(ma_va, file_context_unit)
        raw_explicit_dv = c_dv_moi or c_dv
        if raw_explicit_dv:
            u_clean = clean_vks_unit_name(raw_explicit_dv)
            if u_clean and "chưa" not in u_clean.lower() and u_clean != "VKSND Thành phố Hồ Chí Minh":
                vks_tl = u_clean
            else:
                vks_tl = clean_vks_unit_name(vks_tl)
        else:
            vks_tl = clean_vks_unit_name(vks_tl)
        ksv_from_text = extract_officers_from_text(full_ten_va)
        raw_officer_src = c_cb if c_cb else ksv_from_text
        ld_v, ld_p, ksv, cb_tl = split_officers(raw_officer_src, "")

        # Nhận diện chính xác tuyệt đối Giai đoạn tố tụng từ trạng thái vụ án, tên file và loại thụ lý
        tt_va = c6
        gd_det = detect_procedural_stage(status_text=tt_va, filename=filename, loai_thu_ly=c5)
        if not tt_va:
            tt_va = f"{gd_det}: Đang giải quyết" if gd_det != "Điều tra" else "Điều tra: Đang THQCT và kiểm sát điều tra"

        tt_va_low = tt_va.lower()
        if "tạm đình chỉ" in tt_va_low:
            default_muc_do = "⏸️ Tạm đình chỉ vụ án"
        elif "đình chỉ" in tt_va_low:
            default_muc_do = "⏹️ Đình chỉ vụ án"
        elif any(x in tt_va_low for x in ("đã xét xử", "xét xử xong")):
            default_muc_do = "⚖️ Đã xét xử"
        elif any(x in tt_va_low for x in ("hoàn thành", "đã giải quyết", "kết thúc điều tra", "cáo trạng", "đã truy tố")):
            default_muc_do = "✔ Hoàn thành / Đã giải quyết"
        elif gd_det == "Truy tố":
            default_muc_do = "Đang THQCT & kiểm sát truy tố"
        elif gd_det == "Sơ thẩm":
            default_muc_do = "Đang kiểm sát xét xử sơ thẩm"
        elif gd_det == "Phúc thẩm":
            default_muc_do = "Đang kiểm sát xét xử phúc thẩm"
        elif gd_det == "Thi hành án":
            default_muc_do = "Đang kiểm sát thi hành án"
        else:
            default_muc_do = "Đang kiểm sát điều tra"

        muc_do = f"⚠️ {canh_bao}" if canh_bao else default_muc_do

        rec_item = {
            "stt": len(cases) + 1,
            "nguon_du_lieu": filename or "DS1: Hồ sơ vụ án",
            "ma_vu_an": ma_va,
            "ten_vu_an": full_ten_va,
            "tinh_thanh": prov,
            "so_qd_khoi_to": so_qd,
            "ngay_qd_khoi_to": ngay_qd,
            "don_vi_khoi_to": "Công an Thành phố Hồ Chí Minh",
            "so_thu_ly": "",
            "ngay_thu_ly": ngay_tn,
            "loai_thu_ly": c5 or "Thụ lý mới",
            "vks_thu_ly": vks_tl,
            "ngay_tiep_nhan": ngay_tn,
            "thoi_han_giai_quyet": thoi_han,
            "ngay_het_thoi_hieu": ngay_het_th,
            "so_ngay_con_lai": "",
            "muc_do_khan_cap": muc_do,
            "canh_bao_thoi_hieu": canh_bao or "",
            "bi_can_dau_vu": bc_dau_vu,
            "tong_bi_can": tong_bc or ("1" if bc_dau_vu else "0"),
            "dieu_luat": c3,
            "loai_toi": c2,
            "lanh_dao_vien": ld_v,
            "lanh_dao_phong": ld_p,
            "can_bo_giai_quyet": ksv,
            "can_bo_thu_ly": cb_tl,
            "giai_doan": gd_det,
            "trang_thai_vu_an": tt_va,
            "trang_thai_bieu_mau": c7,
            "ten_don_vi_moi_nhat": c_dv_moi or ""
        }
        normalize_case_stage_and_status(rec_item, filename=filename)
        cases.append(rec_item)

    return cases


def detect_data_format(raw_rows):
    """Tự động phân tích và nhận diện chính xác tuyệt đối định dạng dữ liệu đầu vào:
    - 'TIN_BAO': Danh sách chi tiết nguồn tin báo / tố giác tội phạm từ QLAHS
    - 'CASE_REPORT': Báo cáo hồ sơ vụ án chi tiết
    - 'CASE': Sổ vụ án / Sổ thụ lý vụ án / Án tạm đình chỉ / Sắp hết thời hiệu
    - 'DEFENDANT': Danh sách quản lý bị can 5 cột thô ban đầu
    """
    if not raw_rows:
        return "DEFENDANT"

    # Thu thập toàn bộ nội dung trong 25 dòng đầu tiên (không giới hạn cột)
    sample_text = " ".join(
        " ".join(str(cell or "").strip() for cell in (row[:50] if isinstance(row, (list, tuple)) else [row]))
        for row in raw_rows[:25]
    ).lower()

    # Dấu hiệu nhận biết chắc chắn: Mã tin báo thường có tiền tố 'TB_' (như TB_E01.59...)
    # Trong khi mã vụ án có tiền tố 'VA_' (như VA_E01.59...)
    has_tb_code = False
    has_va_code = False
    for row in raw_rows[:25]:
        if isinstance(row, (list, tuple)):
            for cell in row:
                cell_s = str(cell or "").strip().upper()
                if cell_s.startswith("TB_") or cell_s.startswith("TB-"):
                    has_tb_code = True
                elif cell_s.startswith("VA_") or cell_s.startswith("VA-"):
                    has_va_code = True

    # 0. Nhận diện Bảng danh sách vụ án đã chuẩn hóa phẳng (từ file kết quả đối chiếu hoặc người dùng tổng hợp/cập nhật)
    for row in raw_rows[:15]:
        if isinstance(row, (list, tuple)):
            r_str = " ".join(str(c or "").strip().lower() for c in row)
            if ("mã vụ án" in r_str or "mã va" in r_str) and (
                "đơn vị vks thụ lý" in r_str or "vks thụ lý" in r_str or 
                "mới nhất" in r_str or "số qđ khởi tố" in r_str or "nguồn dữ liệu" in r_str or "tiến độ & trạng thái" in r_str
            ):
                return "STANDARDIZED_CASE"

    # 0.1 Nhận diện Bảng danh sách Tin báo đã chuẩn hóa phẳng (từ file kết quả đối chiếu hoặc người dùng tổng hợp/cập nhật)
    for row in raw_rows[:15]:
        if isinstance(row, (list, tuple)):
            r_str = " ".join(str(c or "").strip().lower() for c in row)
            if ("mã tin báo" in r_str or "mã tb" in r_str) and (
                "đơn vị vks thụ lý" in r_str or "vks thụ lý" in r_str or 
                "mới nhất" in r_str or "người báo tin" in r_str or "nguồn dữ liệu" in r_str or 
                "thời hạn & tiến độ" in r_str or "ngày hết thời hiệu" in r_str or "cán bộ kiểm sát" in r_str
            ):
                return "STANDARDIZED_TIN_BAO"

    # 0.2 Nhận diện Sổ tin báo copy trực tiếp từ màn hình QLAHS (khối đa dòng 5 cột: STT, Thông tin tin báo, Thông tin tội danh, Trạng thái hồ sơ, Trạng thái biểu mẫu)
    for row in raw_rows[:15]:
        if isinstance(row, (list, tuple)):
            r_str = " ".join(str(c or "").strip().lower() for c in row)
            if "thông tin tin báo" in r_str and ("thông tin tội danh" in r_str or "trạng thái" in r_str or "biểu mẫu" in r_str or "giai đoạn tin báo" in r_str):
                return "TIN_BAO_RAW"
    if "thông tin tin báo" in sample_text and ("thông tin tội danh" in sample_text or "trạng thái biểu mẫu" in sample_text or "giai đoạn tin báo" in sample_text):
        return "TIN_BAO_RAW"

    # 1. Nhận diện Danh sách Tin báo về tội phạm (Ưu tiên cao nhất)
    # Lưu ý: Tin báo có thể có cột 'thời hiệu', 'tội', 'điều tra viên' nên phải kiểm tra Tin báo TRƯỚC Vụ án!
    is_tin_bao = (
        has_tb_code
        or "danh sách hồ sơ tin báo" in sample_text
        or "hồ sơ tin báo" in sample_text
        or "mã tin báo" in sample_text
        or "người bị tố giác" in sample_text
        or "thông tin xử lý tin báo" in sample_text
        or "ngày cq tổ chức tiếp nhận tin báo" in sample_text
        or "ngày hết hạn giải quyết" in sample_text
        or ("người báo tin" in sample_text and ("tin báo" in sample_text or "tố giác" in sample_text))
        or ("phân loại" in sample_text and "người báo tin" in sample_text)
        or ("tin báo" in sample_text and ("điều tra viên" in sample_text or "kiểm sát viên" in sample_text))
    )
    if is_tin_bao and not has_va_code:
        return "TIN_BAO"

    # 2. Nhận diện Danh sách Bị can / Truy nã / Đình nã (5 cột thô hoặc 10 cột chi tiết từ QLAHS)
    # Lưu ý QUAN TRỌNG: Danh sách bị can luôn chứa mã vụ án (VA_...) kèm theo từng bị can,
    # do đó PHẢI kiểm tra Danh sách Bị can / Truy nã TRƯỚC Sổ Vụ án!
    # Tuy nhiên, các báo cáo Tạm đình chỉ (TĐC) vụ án thường chứa từ "truy nã"/"đình nã" trong tên vụ án;
    # không được nhận nhầm thành DEFENDANT nếu có dấu hiệu rõ ràng của Báo cáo/Sổ Vụ án và không có cột định danh bị can.
    has_case_report_signals = (
        "danh sách hồ sơ vụ án" in sample_text
        or "hồ sơ vụ án" in sample_text
        or "thông tin vụ án" in sample_text
        or "trạng thái vụ án" in sample_text
        or "tổng số bị can:" in sample_text
        or "bị can đầu vụ:" in sample_text
    )
    has_strict_defendant_signals = (
        "trạng thái hồ sơ" in sample_text
        or "mã bị can" in sample_text
        or ("thông tin hồ sơ" in sample_text and "thông tin thụ lý" not in sample_text and "hồ sơ tin báo" not in sample_text)
        or ("giai đoạn:" in sample_text and ("ngày sinh:" in sample_text or "cccd:" in sample_text or "họ tên" in sample_text) and "số thụ lý:" not in sample_text and "thông tin thụ lý" not in sample_text)
    )
    is_defendant = has_strict_defendant_signals or (
        ("đình nã" in sample_text or "truy nã" in sample_text)
        and not has_case_report_signals
    )
    if is_defendant:
        return "DEFENDANT"

    # 3. Nhận diện Báo cáo Hồ sơ vụ án (bảng phẳng 1 dòng/vụ)
    # Lưu ý: File copy tay đa dòng từ màn hình QLAHS (vd. Án đang giải quyết, TĐC, ĐC)
    # cũng có 'trạng thái biểu mẫu', 'trạng thái vụ án', 'lưu hành nội bộ' nhưng KHÔNG có 'cán bộ thụ lý'.
    # Phải ưu tiên phân loại là 'CASE' nếu phát hiện tín hiệu khối đa dòng / cột 'thông tin thụ lý'.
    has_multiline_case_signals = (
        "thông tin thụ lý" in sample_text
        or "số thụ lý:" in sample_text
        or "ngày thụ lý:" in sample_text
        or "đơn vị vks thụ lý:" in sample_text
        or "quyết định tạm đình chỉ" in sample_text
        or "quyết định đình chỉ" in sample_text
    )
    is_case_report = (
        not has_multiline_case_signals
        and (
            "danh sách hồ sơ vụ án" in sample_text
            or ("thông tin vụ án" in sample_text and ("tội" in sample_text or "loại tội" in sample_text) and "loại thụ lý" in sample_text and "số thụ lý:" not in sample_text)
            or ("trạng thái biểu mẫu" in sample_text and "trạng thái vụ án" in sample_text and "cán bộ thụ lý" not in sample_text)
            or (has_va_code and "lưu hành nội bộ" in sample_text and "cán bộ thụ lý" not in sample_text)
        )
    )
    if is_case_report:
        return "CASE_REPORT"

    # 4. Nhận diện Sổ vụ án / Sổ thụ lý
    if (
        has_va_code
        or "thông tin vụ án" in sample_text
        or "thông tin thụ lý" in sample_text
        or "số thụ lý:" in sample_text
        or "số qđ khởi tố:" in sample_text
        or "cán bộ thụ lý:" in sample_text
        or "thời hiệu" in sample_text
        or "loại tội" in sample_text
    ):
        return "CASE"

    return "DEFENDANT"



def parse_qlahs_tin_bao_rows(raw_rows, progress_cb=None, filename=""):
    """
    Tự động phân tích và chuẩn hóa danh sách tin báo về tội phạm từ QLAHS thành 35 cột chuẩn.
    Hỗ trợ linh hoạt cả 2 định dạng phổ biến của QLAHS:
    - Định dạng A: Chi tiết 57 cột có nhóm tiêu đề gộp
    - Định dạng B: Báo cáo hồ sơ tin báo 23 cột phẳng
    """
    if not raw_rows:
        return []

    # Tự động phát hiện và chuyển hướng nếu là dữ liệu copy thô đa dòng từ màn hình QLAHS (5 cột)
    for row in raw_rows[:15]:
        if row and any("thông tin tin báo" in str(c or "").lower() for c in row):
            return parse_qlahs_raw_tin_bao_copy_rows(raw_rows, progress_cb=progress_cb, filename=filename)

    file_context_unit = detect_file_unit(filename, raw_rows) if filename else None

    header_idx = -1
    col_map = {}

    for idx, row in enumerate(raw_rows[:15]):
        if not row:
            continue
        row_str = " ".join(str(c or "").lower() for c in row)
        if (
            "mã tin báo" in row_str
            or "danh sách hồ sơ tin báo" in row_str
            or "hồ sơ tin báo" in row_str
            or "người bị tố giác" in row_str
            or "loại tin" in row_str
            or "phân loại" in row_str
        ):
            if any(k in str(c or "").lower() for c in row for k in ("mã tin báo", "người bị tố giác", "người báo tin", "loại tin", "phân loại")):
                header_idx = idx
                break

    if header_idx != -1:
        headers = [str(c or "").strip().lower() for c in raw_rows[header_idx]]
        top_headers = [str(c or "").strip().lower() for c in raw_rows[header_idx - 1]] if header_idx > 0 else []

        for c_idx, h in enumerate(headers):
            top_h = top_headers[c_idx] if c_idx < len(top_headers) else ""
            comb = f"{top_h} {h}".strip().lower()

            if "mã tin báo" in h or "mã tin" in h:
                col_map["ma_tin_bao"] = c_idx
            elif "bị tố giác" in h or "đối tượng bị tố giác" in h:
                col_map["nguoi_bi_to_giac"] = c_idx
            elif "người báo tin" in h or "người tố giác" in h:
                col_map["nguoi_bao_tin"] = c_idx
            elif "nội dung" in h or "hành vi & hậu quả" in h or "hành vi" in h:
                col_map["noi_dung_tin_bao"] = c_idx
            elif "sắp hết hạn" in h:
                col_map["sap_het_han"] = c_idx
            elif "quá hạn" in h:
                col_map["qua_han"] = c_idx
            elif "tình trạng" in h or "kết quả giải quyết" in h or "kết quả" in h:
                col_map["ket_qua_giai_quyet"] = c_idx
            elif "ngày tạm đình chỉ" in h:
                col_map["ngay_tam_dinh_chi"] = c_idx
            elif "lý do tạm đình chỉ" in h:
                col_map["ly_do_tam_dinh_chi"] = c_idx
            elif "thời hiệu" in h or "hết thời hiệu" in h:
                col_map["ngay_het_thoi_hieu"] = c_idx
            elif "đơn vị vks thụ lý" in h or "vks thụ lý" in h or "đơn vị thụ lý" in h or "đơn vị vks" in h or h in ("đơn vị", "vks", "cơ quan thụ lý"):
                col_map["vks_thu_ly"] = c_idx
            elif "tổ chức tiếp nhận" in h or "tiếp nhận tin" in h or "đơn vị tiếp nhận" in h:
                if "ngày" in h:
                    col_map["ngay_tiep_nhan_tin"] = c_idx
                else:
                    col_map["don_vi_tiep_nhan"] = c_idx
            elif "cqđt" in h:
                col_map["ngay_cqdt_nhan"] = c_idx
            elif "điều tra viên" in h or "đtv" in h:
                col_map["dieu_tra_vien"] = c_idx
            elif "vks tiếp nhận" in h or "ngày vks nhận" in h or "vks nhận" in h:
                col_map["ngay_vks_nhan"] = c_idx
            elif "ksv phối hợp" in h or "kiểm sát viên phối hợp" in h or "phối hợp" in h or "giúp việc" in h:
                col_map["ksv_phoi_hop"] = c_idx
            elif "ksv thụ lý chính" in h or "kiểm sát viên thụ lý" in h or "ksv thụ lý" in h or "kiểm sát viên chính" in h or "ksv chính" in h or "cán bộ thụ lý" in h or "cán bộ giải quyết" in h or "cán bộ kiểm sát" in h or "kiểm sát viên" in h or h == "ksv":
                if "ksv_chinh" not in col_map:
                    col_map["ksv_chinh"] = c_idx
                else:
                    col_map["ksv_phoi_hop"] = c_idx
            elif "số tl" in h or "số thụ lý" in h:
                col_map["so_thu_ly"] = c_idx
            elif "ngày vks thụ lý" in h:
                col_map["ngay_vks_thu_ly"] = c_idx
            elif "hết hạn giải quyết" in h or "thời hạn giải quyết đến" in h or "đến ngày" in h:
                col_map["thoi_han_den_ngay"] = c_idx
            elif "thời hạn giải quyết từ" in h or "từ ngày" in h:
                col_map["thoi_han_tu_ngay"] = c_idx
            elif "phân loại" in h:
                col_map["nguon_tin"] = c_idx
                if "loai_tin" not in col_map:
                    col_map["loai_tin"] = c_idx
            elif ("loại tin" in h and "báo" in h) or h == "loại tin":
                col_map["loai_tin"] = c_idx
            elif "nguồn tin" in h:
                col_map["nguon_tin"] = c_idx
            elif "tình tiết phức tạp" in h:
                col_map["tinh_tiet_phuc_tap"] = c_idx
            elif h == "tội" or "tội danh" in h or "điều luật" in h:
                col_map["dieu_luat"] = c_idx
            elif "chương" in h:
                col_map["chuong_toi"] = c_idx
            elif "bộ luật" in h:
                col_map["bo_luat"] = c_idx
            elif "mức độ nghiêm trọng" in h:
                col_map["muc_do_nghiem_trong"] = c_idx
            elif "cccd" in h or "cmnd" in h:
                col_map["cccd_nguoi_bao"] = c_idx
            elif "số điện thoại" in h or "sđt" in h:
                col_map["sdt_nguoi_bao"] = c_idx
            elif "địa chỉ" in h and ("người" in comb or "báo tin" in comb or c_idx < 30):
                col_map["dia_chi_nguoi_bao"] = c_idx
            elif "thời gian" in h:
                col_map["thoi_gian"] = c_idx
            elif "địa điểm" in h:
                col_map["dia_diem"] = c_idx
            elif "đơn vị giải quyết" in h:
                col_map["don_vi_giai_quyet"] = c_idx
            elif "bị can khởi tố" in h or "số lượng bị can" in h:
                col_map["so_bi_can_khoi_to"] = c_idx
            elif "ghi chú" in h:
                col_map["ghi_chu"] = c_idx
            elif "mới nhất" in h or "cập nhật mới" in h or "đơn vị cập nhật" in h:
                col_map["ten_don_vi_moi_nhat"] = c_idx

        data_rows = raw_rows[header_idx + 1:]
    else:
        # Dự phòng vị trí mặc định theo mẫu 57 cột chuẩn
        col_map = {
            "loai_tin": 1, "ma_tin_bao": 2, "ngay_cqdt_nhan": 5, "ngay_vks_nhan": 6,
            "nguon_tin": 7, "tinh_tiet_phuc_tap": 8, "thoi_han_tu_ngay": 9, "thoi_han_den_ngay": 10,
            "ngay_tiep_nhan_tin": 11, "don_vi_tiep_nhan": 13, "so_thu_ly": 14, "ngay_vks_thu_ly": 15,
            "vks_thu_ly": 16, "nguoi_bao_tin": 23, "dia_chi_nguoi_bao": 25, "cccd_nguoi_bao": 26,
            "sdt_nguoi_bao": 28, "thoi_gian": 30, "dia_diem": 31, "noi_dung_tin_bao": 32,
            "dieu_luat": 35, "muc_do_nghiem_trong": 37, "don_vi_giai_quyet": 41,
            "so_bi_can_khoi_to": 43, "ket_qua_giai_quyet": 44, "ghi_chu": 46,
            "ksv_phoi_hop": 55, "ksv_chinh": 56
        }
        data_rows = raw_rows[2:]

    today_date = date.today()
    records = []

    def get_val(r, key):
        idx = col_map.get(key)
        if idx is not None and idx < len(r):
            v = r[idx]
            if v is not None:
                return str(v).strip()
        return ""

    total_rows = len(data_rows)
    for r_idx, r in enumerate(data_rows, 1):
        if progress_cb and r_idx % 500 == 0:
            progress_cb(f"Đang chuẩn hóa tin báo: {r_idx:,}/{total_rows:,} dòng...", "Tính toán hạn luật định & phân loại kết quả...")

        if not r or not any(r):
            continue
        ma_tb = get_val(r, "ma_tin_bao")
        so_tl = get_val(r, "so_thu_ly")
        noi_dung = get_val(r, "noi_dung_tin_bao")
        nguoi_bao = get_val(r, "nguoi_bao_tin")
        nguoi_bi_to = get_val(r, "nguoi_bi_to_giac")

        if not ma_tb and not so_tl and not noi_dung and not nguoi_bao:
            continue
        if ma_tb.lower() in ("mã tin báo", "mã tin", "stt"):
            continue

        rec = {}
        rec["stt"] = len(records) + 1
        rec["ma_tin_bao"] = ma_tb
        rec["loai_tin"] = get_val(r, "loai_tin") or "Mới"
        rec["nguon_tin"] = get_val(r, "nguon_tin") or "Tin báo"
        rec["tinh_tiet_phuc_tap"] = get_val(r, "tinh_tiet_phuc_tap") or "Không"

        # Người báo tin & Người bị tố giác
        rec["nguoi_bao_tin"] = get_val(r, "nguoi_bao_tin")
        rec["nguoi_bi_to_giac"] = nguoi_bi_to
        rec["cccd_nguoi_bao"] = get_val(r, "cccd_nguoi_bao")
        rec["sdt_nguoi_bao"] = get_val(r, "sdt_nguoi_bao")
        rec["dia_chi_nguoi_bao"] = get_val(r, "dia_chi_nguoi_bao")

        # Nội dung & Tội danh
        tg = get_val(r, "thoi_gian")
        dd = get_val(r, "dia_diem")
        rec["thoi_gian_dia_diem"] = f"{tg} - {dd}".strip(" -") if (tg or dd) else ""
        rec["noi_dung_tin_bao"] = noi_dung
        rec["dieu_luat"] = get_val(r, "dieu_luat")
        rec["chuong_toi"] = get_val(r, "chuong_toi")
        rec["muc_do_nghiem_trong"] = get_val(r, "muc_do_nghiem_trong")

        # Tiếp nhận & Thụ lý Kiểm sát
        raw_dv_tn = get_val(r, "don_vi_tiep_nhan")
        rec["don_vi_tiep_nhan"] = clean_vks_unit_name(raw_dv_tn) if any(k in str(raw_dv_tn).lower() for k in ["vks", "kiểm sát", "phòng", "p2", "p1", "p3", "khu vực", "thqct"]) else str(raw_dv_tn or "").strip()
        rec["ngay_tiep_nhan_tin"] = format_date_str(get_val(r, "ngay_tiep_nhan_tin"))
        rec["ngay_cqdt_nhan"] = format_date_str(get_val(r, "ngay_cqdt_nhan"))
        rec["dieu_tra_vien"] = clean_person_name(get_val(r, "dieu_tra_vien"))
        rec["ngay_vks_nhan"] = format_date_str(get_val(r, "ngay_vks_nhan"))
        rec["so_thu_ly"] = so_tl
        rec["ngay_vks_thu_ly"] = format_date_str(get_val(r, "ngay_vks_thu_ly"))

        # Chuẩn hóa tên đơn vị VKS thụ lý
        raw_vks = get_val(r, "vks_thu_ly")
        rec["vks_thu_ly"] = clean_vks_unit_name(raw_vks)
        dv_moi = get_val(r, "ten_don_vi_moi_nhat")
        if dv_moi:
            u_std = clean_vks_unit_name(dv_moi)
            if u_std and "chưa" not in u_std.lower():
                rec["vks_thu_ly"] = u_std
        if not rec.get("vks_thu_ly") or "chưa" in str(rec["vks_thu_ly"]).lower():
            u_code = parse_tin_bao_code_unit(ma_tb, file_context_unit)
            if u_code:
                rec["vks_thu_ly"] = u_code
        rec.pop("ten_don_vi_moi_nhat", None)

        # Cán bộ Kiểm sát thụ lý
        raw_ksv = get_val(r, "ksv_chinh")
        if not raw_ksv or raw_ksv.startswith("="):
            raw_ksv = get_val(r, "ksv_phoi_hop")
        if raw_ksv and not get_val(r, "ksv_phoi_hop") and any(sep in str(raw_ksv) for sep in (",", ";", "\n", "/")):
            parts = [clean_person_name(p) for p in re.split(r'[,;\n/]', str(raw_ksv)) if clean_person_name(p)]
            rec["ksv_chinh"] = parts[0] if parts else ""
            rec["ksv_phoi_hop"] = "; ".join(parts[1:]) if len(parts) > 1 else ""
        else:
            rec["ksv_chinh"] = clean_person_name(raw_ksv)
            rec["ksv_phoi_hop"] = clean_person_name(get_val(r, "ksv_phoi_hop"))
        raw_dv_gq = get_val(r, "don_vi_giai_quyet")
        rec["don_vi_giai_quyet"] = clean_vks_unit_name(raw_dv_gq) if any(k in str(raw_dv_gq).lower() for k in ["vks", "kiểm sát", "phòng", "p2", "p1", "p3", "khu vực", "thqct"]) else str(raw_dv_gq or "").strip()

        # Thời hạn & Cảnh báo tiến độ
        from_d_str = get_val(r, "thoi_han_tu_ngay")
        to_d_str = get_val(r, "thoi_han_den_ngay")
        rec["thoi_han_tu_ngay"] = format_date_str(from_d_str)
        rec["thoi_han_den_ngay"] = format_date_str(to_d_str)

        due_date = parse_date_safely(to_d_str)
        days_left = None
        if due_date:
            days_left = (due_date - today_date).days

        kq_raw = get_val(r, "ket_qua_giai_quyet") or "Đang giải quyết"
        rec["ket_qua_giai_quyet"] = kq_raw
        # Tạm đình chỉ & Thời hiệu truy cứu TNHS
        rec["ngay_tam_dinh_chi"] = format_date_str(get_val(r, "ngay_tam_dinh_chi"))
        rec["ly_do_tam_dinh_chi"] = get_val(r, "ly_do_tam_dinh_chi")

        th_raw = get_val(r, "ngay_het_thoi_hieu")
        d_th = parse_date_safely(th_raw)
        rec["ngay_het_thoi_hieu"] = format_date_str(th_raw)

        urgent_days, very_urgent_days, warning_days = _get_warning_thresholds()

        # Tính toán cảnh báo Hết thời hiệu truy cứu TNHS cho Tin báo (Group 7 & Group 6)
        if d_th:
            days_th = (d_th - today_date).days
            if days_th < 0:
                rec["so_ngay_con_lai_thoi_hieu"] = f"Đã quá {-days_th} ngày"
                rec["canh_bao_thoi_hieu"] = f"⚠️ Đã quá hạn ({-days_th} ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Đã hết thời hiệu truy cứu TNHS"
                rec["so_ngay_con_lai"] = f"Đã quá {-days_th} ngày"
                rec["muc_do_khan_cap"] = f"⚠️ Đã hết thời hiệu truy cứu TNHS (Quá {-days_th} ngày)"
            elif days_th == 0:
                rec["so_ngay_con_lai_thoi_hieu"] = "Hôm nay hết hạn"
                rec["canh_bao_thoi_hieu"] = "🔴 Hết thời hiệu hôm nay (0 ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Hết thời hiệu hôm nay"
                rec["so_ngay_con_lai"] = "Hôm nay hết hạn"
                rec["muc_do_khan_cap"] = "🔴 Hết thời hiệu hôm nay (0 ngày)"
            elif days_th <= urgent_days:
                rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                rec["canh_bao_thoi_hieu"] = f"🔴 Khẩn cấp (Còn {days_th} ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                rec["muc_do_khan_cap"] = f"🔴 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
            elif days_th <= very_urgent_days:
                rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                rec["canh_bao_thoi_hieu"] = f"🟠 Rất gấp (Còn {days_th} ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                rec["muc_do_khan_cap"] = f"🟠 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
            elif days_th <= warning_days:
                rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                rec["canh_bao_thoi_hieu"] = f"🟡 Sắp hết hạn (Còn {days_th} ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                rec["muc_do_khan_cap"] = f"🟡 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
            else:
                rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                rec["canh_bao_thoi_hieu"] = f"🟢 Bình thường (Còn {days_th} ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Trong thời hiệu truy cứu TNHS"
                if "tạm đình chỉ" in kq_raw.lower() or rec["ngay_tam_dinh_chi"]:
                    rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                    rec["muc_do_khan_cap"] = f"⏸ Tạm đình chỉ (Còn {days_th} ngày thời hiệu)"
        elif "không tính" in str(th_raw).lower():
            rec["so_ngay_con_lai_thoi_hieu"] = "Không tính thời hiệu"
            rec["canh_bao_thoi_hieu"] = "⚪ Không tính thời hiệu"
            rec["canh_bao_chi_tiet_thoi_hieu"] = "Không tính thời hiệu truy cứu"
        elif "tạm đình chỉ" in kq_raw.lower() or rec["ngay_tam_dinh_chi"]:
            rec["so_ngay_con_lai_thoi_hieu"] = "Chưa có ngày"
            rec["canh_bao_thoi_hieu"] = "⚠️ Tạm đình chỉ (Chưa rõ thời hiệu)"
            rec["canh_bao_chi_tiet_thoi_hieu"] = "Cần rà soát bổ sung ngày hết thời hiệu"
            rec["so_ngay_con_lai"] = "Tạm đình chỉ"
            rec["muc_do_khan_cap"] = "⏸ Tạm đình chỉ giải quyết"
        else:
            rec["so_ngay_con_lai_thoi_hieu"] = ""
            rec["canh_bao_thoi_hieu"] = ""
            rec["canh_bao_chi_tiet_thoi_hieu"] = ""

        # Xác định mức độ khẩn cấp / tiến độ giải quyết (nếu chưa được ấn định bởi thời hiệu)
        if not d_th and ("tạm đình chỉ" not in kq_raw.lower() and not rec["ngay_tam_dinh_chi"]):
            if any(k in kq_raw.lower() for k in ("khởi tố", "không khởi tố", "đã nhập", "chuyển nơi khác", "không thụ lý")):
                rec["so_ngay_con_lai"] = "Đã giải quyết"
                rec["muc_do_khan_cap"] = f"✔ Đã giải quyết ({kq_raw})"
            elif days_left is not None:
                if days_left < 0:
                    rec["so_ngay_con_lai"] = f"-{abs(days_left)} ngày"
                    rec["muc_do_khan_cap"] = f"🔴 Quá hạn giải quyết ({abs(days_left)} ngày)"
                elif days_left <= urgent_days:
                    rec["so_ngay_con_lai"] = f"{days_left} ngày"
                    rec["muc_do_khan_cap"] = f"🟠 Khẩn cấp (Còn {days_left} ngày)"
                elif days_left <= very_urgent_days:
                    rec["so_ngay_con_lai"] = f"{days_left} ngày"
                    rec["muc_do_khan_cap"] = f"🟡 Cảnh báo hạn (Còn {days_left} ngày)"
                else:
                    rec["so_ngay_con_lai"] = f"{days_left} ngày"
                    rec["muc_do_khan_cap"] = f"🟢 Trong thời hạn (Còn {days_left} ngày)"
            else:
                qua_han_txt = get_val(r, "qua_han")
                sap_het_txt = get_val(r, "sap_het_han")
                if qua_han_txt:
                    rec["so_ngay_con_lai"] = f"-{qua_han_txt}"
                    rec["muc_do_khan_cap"] = f"🔴 Quá hạn giải quyết ({qua_han_txt})"
                elif sap_het_txt:
                    rec["so_ngay_con_lai"] = sap_het_txt
                    rec["muc_do_khan_cap"] = f"🟠 Khẩn cấp (Còn {sap_het_txt})"
                else:
                    rec["so_ngay_con_lai"] = "Chưa rõ"
                    rec["muc_do_khan_cap"] = "⚪ Chưa có ngày hết hạn"

        rec["so_bi_can_khoi_to"] = get_val(r, "so_bi_can_khoi_to") or "0"
        rec["ghi_chu"] = get_val(r, "ghi_chu")

        if filename:
            rec["nguon_du_lieu"] = filename
            curr_u = str(rec.get("vks_thu_ly") or "").strip()
            is_unspecific = (
                not curr_u or 
                "chưa xác định" in curr_u.lower() or 
                "chưa rõ" in curr_u.lower() or 
                "mã cũ" in curr_u.lower() or
                curr_u.lower() in ("tp. hồ chí minh", "vksnd thành phố hồ chí minh", "vksnd tp.hcm")
            )
            if file_context_unit and is_unspecific:
                rec["vks_thu_ly"] = file_context_unit

        normalize_tin_bao_status(rec)
        records.append(rec)

    return records



def parse_qlahs_raw_tin_bao_copy_rows(raw_rows, progress_cb=None, filename=""):
    """
    Bóc tách và chuẩn hóa dữ liệu Sổ tin báo copy thô đa dòng từ màn hình QLAHS thành các bản ghi 36 cột chuẩn.
    Hỗ trợ định dạng 5 cột:
    ['STT', 'Thông tin tin báo', 'Thông tin tội danh', 'Trạng thái hồ sơ', 'Trạng thái biểu mẫu']
    Mỗi tin báo là một khối dữ liệu nhiều dòng, bắt đầu bằng STT số nguyên hoặc mã TB_...
    """
    if not raw_rows:
        return []

    file_context_unit = detect_file_unit(filename, raw_rows) if filename else None
    blocks = []
    curr = []

    for row in raw_rows:
        if not row or not any(row):
            continue
        c0 = str(row[0] or "").strip()
        c1 = str(row[1] if len(row) > 1 and row[1] is not None else "").strip()
        line_str = " ".join(str(c or "").strip().lower() for c in row)

        # Bỏ qua dòng tiêu đề cột lặp lại khi người dùng copy dán nhiều trang
        if "thông tin tin báo" in line_str or c0.lower() == "stt":
            if curr:
                blocks.append(curr)
                curr = []
            continue

        # Bắt đầu một bản ghi tin báo mới: STT là số hoặc cột 2 bắt đầu bằng TB_ / TB- hoặc mã tin báo E01 / 0102
        is_new_block = (
            bool(re.match(r'^\d+(\.0*)?$', c0))
            or c1.upper().startswith("TB_")
            or c1.upper().startswith("TB-")
            or bool(re.match(r'^(?:E01\.59|\d{5,6}\s*-)', c1))
        )
        if is_new_block:
            if curr:
                blocks.append(curr)
            curr = [row]
        else:
            if curr:
                curr.append(row)

    if curr:
        blocks.append(curr)

    today_date = date.today()
    records = []
    total_blocks = len(blocks)

    for b_idx, block in enumerate(blocks):
        if progress_cb and (b_idx + 1) % 50 == 0:
            progress_cb(f"Đang bóc tách tin báo copy thô: {b_idx + 1:,}/{total_blocks:,} tin...", "Trích xuất KSV, thời hạn & tội danh...")

        rec = {}
        rec["stt"] = len(records) + 1

        col1_texts = [str(r[1]).strip() for r in block if len(r) > 1 and r[1] is not None and str(r[1]).strip()]
        col2_texts = [str(r[2]).strip() for r in block if len(r) > 2 and r[2] is not None and str(r[2]).strip()]
        col3_texts = [str(r[3]).strip() for r in block if len(r) > 3 and r[3] is not None and str(r[3]).strip()]

        if not col1_texts:
            continue

        # Mã tin báo: ưu tiên TB_ hoặc E01.59 hoặc 0102xx, nếu không lấy dòng đầu tiên
        ma_tb = ""
        for t in col1_texts:
            if t.upper().startswith("TB_") or t.upper().startswith("TB-") or "E01.59" in t.upper() or re.match(r'^\d{5,6}\s*-\s*\d+', t):
                ma_tb = t
                break
        if not ma_tb and col1_texts:
            ma_tb = col1_texts[0]
        rec["ma_tin_bao"] = ma_tb

        noi_dung_parts = []
        raw_han_status = ""
        for line in col1_texts:
            if line == ma_tb:
                continue
            clean_l = line.replace('\xa0', ' ').strip()
            m_vks_tl = re.match(r'^Ngày VKS thụ lý:\s*(.*)', clean_l, re.I)
            m_cq_tn = re.match(r'^Ngày CQ tổ chức tiếp nhận tin báo:\s*(.*)', clean_l, re.I)
            m_han_gq = re.match(r'^Ngày hết hạn giải quyết:\s*(.*)', clean_l, re.I)
            m_pc = re.match(r'^Ngày phân công THQCT:\s*(.*)', clean_l, re.I)
            m_pl = re.match(r'^Phân loại:\s*(.*)', clean_l, re.I)
            m_kpi = re.match(r'^Số điểm KPI:\s*(.*)', clean_l, re.I)
            m_th = re.match(r'^Ngày hết thời hiệu truy cứu TNHS:\s*(.*)', clean_l, re.I)
            m_han = re.match(r'^(?:Chưa đến hạn|Quá hạn)\s*\((.*)\)', clean_l, re.I)
            m_tdc = re.match(r'^(?:Số\s*Tđc|Số\s*TĐC|TĐC)\s*[:\s]?\s*([0-9A-Za-z\-_]+)(?:[./](\d{1,2}[./]\d{1,2}[./]\d{4}))?', clean_l, re.I)

            if m_vks_tl:
                rec["ngay_vks_thu_ly"] = format_date_str(m_vks_tl.group(1).strip())
            elif m_cq_tn:
                rec["ngay_tiep_nhan_tin"] = format_date_str(m_cq_tn.group(1).strip())
            elif m_han_gq:
                rec["thoi_han_den_ngay"] = format_date_str(m_han_gq.group(1).strip())
            elif m_pc:
                rec["ngay_cqdt_nhan"] = format_date_str(m_pc.group(1).strip())
            elif m_pl:
                pl_val = m_pl.group(1).strip()
                rec["loai_tin"] = pl_val
                rec["nguon_tin"] = pl_val
            elif m_kpi:
                rec["ghi_chu"] = f"KPI: {m_kpi.group(1).strip()}"
            elif m_th:
                rec["ngay_het_thoi_hieu"] = format_date_str(m_th.group(1).strip())
            elif clean_l == "Không tính thời hiệu" or "không tính thời hiệu" in clean_l.lower():
                rec["ngay_het_thoi_hieu"] = "Không tính thời hiệu"
            elif "đã hết thời hiệu" in clean_l.lower():
                pass
            elif clean_l in ("Đã hoàn thành", "Hoàn thành"):
                rec["ket_qua_giai_quyet"] = "Đã giải quyết"
            elif m_tdc:
                rec["so_thu_ly"] = m_tdc.group(1).strip()
                if m_tdc.group(2):
                    rec["ngay_tam_dinh_chi"] = format_date_str(m_tdc.group(2).replace('.', '/'))
                rec["ket_qua_giai_quyet"] = "Tạm đình chỉ"
            elif m_han:
                raw_han_status = clean_l
            else:
                noi_dung_parts.append(clean_l)

        rec["noi_dung_tin_bao"] = " ".join(noi_dung_parts)
        if not rec.get("loai_tin"):
            rec["loai_tin"] = "Mới"
        if not rec.get("nguon_tin"):
            rec["nguon_tin"] = "Tin báo"
        rec["tinh_tiet_phuc_tap"] = "Không"

        # Trích xuất KSV & cán bộ từ nội dung tin báo
        raw_ksv_str = extract_officers_from_text(rec["noi_dung_tin_bao"])
        if raw_ksv_str:
            tokens = [t.strip().lstrip('(').strip() for t in re.split(r'[;|\n]', raw_ksv_str) if t.strip()]
            ksv_main = ""
            ksv_subs = []
            for tok in tokens:
                sub_m = re.match(r'^(ksv|pvt|cv|tp|ptp)\s*[:\s-]\s*(.+)$', tok, re.I)
                if sub_m:
                    role, name = sub_m.group(1).upper(), clean_person_name(sub_m.group(2).strip())
                    if role == "KSV" and not ksv_main:
                        ksv_main = name
                    else:
                        ksv_subs.append(f"{role}: {name}")
                else:
                    c_tok = clean_person_name(tok)
                    if c_tok:
                        ksv_subs.append(c_tok)
            if not ksv_main and ksv_subs:
                ksv_main = ksv_subs.pop(0)
            rec["ksv_chinh"] = clean_person_name(ksv_main)
            rec["ksv_phoi_hop"] = "; ".join(ksv_subs)
        else:
            rec["ksv_chinh"] = ""
            rec["ksv_phoi_hop"] = ""

        # Col 2: Chương, Tội danh, Người tố giác / Bị tố giác
        for line in col2_texts:
            clean_l = line.replace('\xa0', ' ').strip()
            m_ch = re.match(r'^Chương:\s*(.*)', clean_l, re.I)
            m_toi = re.match(r'^Tội danh:\s*(.*)', clean_l, re.I)
            m_nguoi = re.match(r'^(?:Thông tin người tố giác|Người tố giác|Người báo tin):\s*(.*)', clean_l, re.I)
            m_bito = re.match(r'^(?:Thông tin người bị tố giác|Người bị tố giác|Đối tượng bị tố giác):\s*(.*)', clean_l, re.I)
            if m_ch:
                rec["chuong_toi"] = m_ch.group(1).strip()
            elif m_toi:
                rec["dieu_luat"] = m_toi.group(1).strip()
            elif m_nguoi:
                rec["nguoi_bao_tin"] = m_nguoi.group(1).strip()
            elif m_bito:
                rec["nguoi_bi_to_giac"] = m_bito.group(1).strip()

        # Col 3: Trạng thái hồ sơ
        if not rec.get("ket_qua_giai_quyet"):
            statuses = [s for s in col3_texts if s and "giai đoạn" not in s.lower() and "trạng thái" not in s.lower()]
            kq_raw = statuses[0] if statuses else "Đang giải quyết"
            if kq_raw == "Hoàn thành":
                kq_raw = "Đã giải quyết"
            rec["ket_qua_giai_quyet"] = kq_raw

        # Đơn vị VKS thụ lý
        u = parse_tin_bao_code_unit(rec["ma_tin_bao"], file_context_unit)
        rec["vks_thu_ly"] = u

        # Thời hạn & Cảnh báo khẩn cấp
        rec["thoi_han_tu_ngay"] = rec.get("ngay_vks_thu_ly", "")
        to_d_str = rec.get("thoi_han_den_ngay", "")
        due_date = parse_date_safely(to_d_str)

        urgent_days, very_urgent_days, _ = _get_warning_thresholds()
        kq_val = rec["ket_qua_giai_quyet"]
        if "tạm đình chỉ" in kq_val.lower():
            th_raw = rec.get("ngay_het_thoi_hieu")
            d_th = parse_date_safely(th_raw)
            if d_th:
                days_th = (d_th - today_date).days
                if days_th < 0:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Đã quá {-days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"⚠️ Đã quá hạn ({-days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Đã hết thời hiệu truy cứu TNHS"
                    rec["so_ngay_con_lai"] = f"Đã quá {-days_th} ngày"
                    rec["muc_do_khan_cap"] = f"⚠️ Đã hết thời hiệu truy cứu TNHS (Quá {-days_th} ngày)"
                elif days_th <= urgent_days:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"🔴 Sắp hết hạn (Còn {days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                    rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                    rec["muc_do_khan_cap"] = f"🔴 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
                else:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"🟢 Bình thường (Còn {days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Trong thời hiệu truy cứu TNHS"
                    rec["so_ngay_con_lai"] = "Tạm đình chỉ"
                    rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ giải quyết"
            elif "không tính" in str(th_raw).lower():
                rec["so_ngay_con_lai_thoi_hieu"] = "Không tính thời hiệu"
                rec["canh_bao_thoi_hieu"] = "⚪ Không tính thời hiệu"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Không tính thời hiệu truy cứu"
                rec["so_ngay_con_lai"] = "Tạm đình chỉ"
                rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ giải quyết"
            else:
                rec["so_ngay_con_lai_thoi_hieu"] = "Chưa rõ"
                rec["canh_bao_thoi_hieu"] = "⚠️ Tạm đình chỉ (Chưa rõ thời hiệu)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Cần rà soát bổ sung ngày hết thời hiệu"
                rec["so_ngay_con_lai"] = "Tạm đình chỉ"
                rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ giải quyết"
        elif "đã giải quyết" in kq_val.lower() or "hoàn thành" in kq_val.lower():
            rec["so_ngay_con_lai"] = "Đã giải quyết"
            rec["muc_do_khan_cap"] = "✔ Đã giải quyết (Hoàn thành)"
        elif due_date:
            days_left = (due_date - today_date).days
            if days_left < 0:
                rec["so_ngay_con_lai"] = f"-{abs(days_left)} ngày"
                rec["muc_do_khan_cap"] = f"🔴 Quá hạn giải quyết ({abs(days_left)} ngày)"
            elif days_left <= urgent_days:
                rec["so_ngay_con_lai"] = f"{days_left} ngày"
                rec["muc_do_khan_cap"] = f"🟠 Khẩn cấp (Còn {days_left} ngày)"
            elif days_left <= very_urgent_days:
                rec["so_ngay_con_lai"] = f"{days_left} ngày"
                rec["muc_do_khan_cap"] = f"🟡 Cảnh báo hạn (Còn {days_left} ngày)"
            else:
                rec["so_ngay_con_lai"] = f"{days_left} ngày"
                rec["muc_do_khan_cap"] = f"🟢 Trong thời hạn (Còn {days_left} ngày)"
        elif raw_han_status:
            rec["so_ngay_con_lai"] = raw_han_status
            rec["muc_do_khan_cap"] = f"🟢 {raw_han_status}"
        else:
            rec["so_ngay_con_lai"] = "Chưa rõ"
            rec["muc_do_khan_cap"] = "⚪ Chưa có ngày hết hạn"

        rec["so_bi_can_khoi_to"] = "0"
        if filename:
            rec["nguon_du_lieu"] = filename

        normalize_tin_bao_status(rec)
        records.append(rec)

    return records



def parse_qlahs_case_rows(raw_rows, progress_cb=None, filename=""):
    """Bóc tách dữ liệu Sổ vụ án / Sổ thụ lý / Án tạm đình chỉ thành 24 cột chuẩn."""
    file_context_unit = detect_file_unit(filename, raw_rows) if filename else None
    blocks = []
    current = []
    current_col_map = detect_initial_case_col_map(raw_rows)

    for row in raw_rows:
        if not row:
            continue
        line_str = " ".join(str(c or "").strip().lower() for c in row)
        c0 = row[0] if len(row) > 0 else None
        c1 = row[1] if len(row) > 1 else None

        c0_s = str(c0 or "").strip()
        c1_s = str(c1 or "").strip()

        # Dòng tiêu đề cột (có thể lặp lại nhiều lần khi người dùng copy dán nhiều trang nối tiếp nhau)
        if "thông tin vụ án" in line_str or "mã vụ án" in line_str:
            if current:
                blocks.append((current, current_col_map))
                current = []
            # Cập nhật ngay bản đồ cấu trúc cột tương ứng của bảng mới
            current_col_map = parse_case_header_to_col_map(row)
            continue

        if c0_s.lower() == "stt":
            continue

        # Kiểm tra xem có phải dòng bắt đầu của một vụ án mới (STT dạng số nguyên hoặc số thập phân)
        if re.match(r'^\d+(\.0*)?$', c0_s):
            if current:
                blocks.append((current, current_col_map))
            current = []

        if any(v is not None and str(v).strip() for v in row):
            current.append(row)

    if current:
        blocks.append((current, current_col_map))

    total_blocks = len(blocks)
    records = []

    for idx, (blk, col_map) in enumerate(blocks, 1):
        if progress_cb and total_blocks > 100 and idx % 50 == 0:
            progress_cb(
                f"Đang chuẩn hóa sổ vụ án: {idx:,}/{total_blocks:,} vụ án...",
                "Đang bóc tách số QĐ, thời hiệu, thụ lý và KSV..."
            )

        rec = {k: "" for k, _, _ in COLUMNS_CASE_24}
        rec["stt"] = idx
        ten_lines = []

        for r_idx, row in enumerate(blk):
            def get_cell_val(c_idx):
                if c_idx is not None and len(row) > c_idx and row[c_idx] is not None:
                    return str(row[c_idx]).strip().replace("\xa0", " ")
                return ""

            v_va = get_cell_val(col_map.get("va"))
            v_tl = get_cell_val(col_map.get("tl"))
            v_bc = get_cell_val(col_map.get("bc"))
            v_td = get_cell_val(col_map.get("td"))
            v_lt = get_cell_val(col_map.get("lt"))
            v_cb = get_cell_val(col_map.get("cb"))
            v_tt = get_cell_val(col_map.get("tt"))
            v_bm = get_cell_val(col_map.get("bm"))
            v_dv_moi = get_cell_val(col_map.get("dv_moi"))
            v_qd = get_cell_val(col_map.get("qd_tdc_dc"))
            v_tdxr = get_cell_val(col_map.get("thoi_diem_xay_ra"))

            # Lưới an toàn tự chữa lành nếu dữ liệu từng dòng bị xô lệch
            if is_procedural_status_text(v_cb):
                if is_form_status_text(v_tt):
                    v_bm = v_tt
                v_tt = v_cb
                v_cb = ""
            if is_procedural_status_text(v_bm) and not is_procedural_status_text(v_tt) and v_tt:
                v_cb = v_tt
                v_tt = v_bm
                v_bm = ""
            if is_form_status_text(v_tt) and not v_bm:
                v_bm = v_tt
                v_tt = ""

            if v_va:
                va_lines = [ln.strip() for ln in v_va.replace("\r\n", "\n").split("\n") if ln.strip()]
                for l_i, ln in enumerate(va_lines):
                    if r_idx == 0 and l_i == 0 and ln.startswith("VA_"):
                        rec["ma_vu_an"] = ln
                    else:
                        ln_low = ln.lower()
                        if ln_low.startswith("số qđ khởi tố:") or ln_low.startswith("mã số qđ khởi tố"):
                            rec["so_qd_khoi_to"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("ngày ra qđ khởi tố:"):
                            rec["ngay_qd_khoi_to"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("đơn vị ra qđ khởi tố:"):
                            rec["don_vi_khoi_to"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("ngày tiếp nhận hồ sơ:"):
                            rec["ngay_tiep_nhan"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("thời hạn giải quyết:") or ln_low.startswith("thời hạn xử lý:"):
                            rec["thoi_han_giai_quyet"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("ngày hết thời hiệu"):
                            rec["ngay_het_thoi_hieu"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("số cáo trạng:"):
                            rec["so_cao_trang"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("ngày ban hành cáo trạng:"):
                            rec["ngay_cao_trang"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("đơn vị ban hành cáo trạng:"):
                            rec["don_vi_cao_trang"] = ln.split(":", 1)[1].strip()
                        elif ln_low.startswith("ngày chuyển hồ sơ sang tòa:"):
                            rec["ngay_chuyen_toa"] = ln.split(":", 1)[1].strip()
                        elif "thời hiệu" in ln_low or "quá hạn" in ln_low or "sắp hết" in ln_low:
                            rec["canh_bao_thoi_hieu"] = ln
                        elif ln.startswith("VA_") and not rec["ma_vu_an"]:
                            rec["ma_vu_an"] = ln
                        else:
                            ten_lines.append(ln)

            if v_tl:
                tl_lines = [ln.strip() for ln in v_tl.replace("\r\n", "\n").split("\n") if ln.strip()]
                for ln in tl_lines:
                    v_tl_low = ln.lower()
                    if v_tl_low.startswith("số thụ lý:"):
                        rec["so_thu_ly"] = ln.split(":", 1)[1].strip()
                    elif v_tl_low.startswith("ngày thụ lý:"):
                        rec["ngay_thu_ly"] = ln.split(":", 1)[1].strip()
                    elif v_tl_low.startswith("loại thụ lý:"):
                        rec["loai_thu_ly"] = ln.split(":", 1)[1].strip()
                    elif v_tl_low.startswith("đơn vị vks thụ lý:"):
                        rec["vks_thu_ly"] = clean_vks_unit_name(ln.split(":", 1)[1].strip())
                    elif not rec["loai_thu_ly"] and any(x in v_tl_low for x in ("thụ lý mới", "phục hồi", "tiếp nhận")):
                        rec["loai_thu_ly"] = ln

            if v_cb:
                cb_lines = [ln.strip() for ln in v_cb.replace("\r\n", "\n").split("\n") if ln.strip()]
                for ln in cb_lines:
                    v_cb_low = ln.lower()
                    if v_cb_low.startswith("cán bộ thụ lý:"):
                        rec["can_bo_thu_ly"] = ln.split(":", 1)[1].strip()
                    elif v_cb_low.startswith("cán bộ giải quyết:"):
                        rec["can_bo_giai_quyet"] = ln.split(":", 1)[1].strip()
                    else:
                        if rec["can_bo_giai_quyet"]:
                            rec["can_bo_giai_quyet"] += "; " + ln
                        else:
                            rec["can_bo_giai_quyet"] = ln

            if v_bc:
                bc_lines = [ln.strip() for ln in v_bc.replace("\r\n", "\n").split("\n") if ln.strip()]
                for ln in bc_lines:
                    ln_clean = ln.lstrip("-•* ").strip()
                    v_bc_low = ln_clean.lower()
                    if v_bc_low.startswith("bị can đầu vụ:") or v_bc_low.startswith("bị can/bị cáo đầu vụ:"):
                        rec["bi_can_dau_vu"] = ln_clean.split(":", 1)[1].strip()
                    elif (
                        v_bc_low.startswith("tổng bị can khởi tố:")
                        or v_bc_low.startswith("tổng số bị can:")
                        or v_bc_low.startswith("tổng bị can/bị cáo khởi tố:")
                    ):
                        rec["tong_bi_can"] = ln_clean.split(":", 1)[1].strip()
                    elif v_bc_low.startswith("số bị can đã phê chuẩn:") or v_bc_low.startswith("số bị can/bị cáo đã phê chuẩn:"):
                        rec["so_bi_can_da_phe_chuan"] = ln_clean.split(":", 1)[1].strip()
                    elif v_bc_low.startswith("số bị can tạm đình chỉ:"):
                        rec["so_bi_can_tam_dinh_chi"] = ln_clean.split(":", 1)[1].strip()
                    elif v_bc_low.startswith("số bị can đình chỉ:"):
                        rec["so_bi_can_dinh_chi"] = ln_clean.split(":", 1)[1].strip()
                    elif v_bc_low.startswith("số bị can đang tạm giam:") or v_bc_low.startswith("số bị can/bị cáo đang tạm giam:"):
                        rec["so_bi_can_tam_giam"] = ln_clean.split(":", 1)[1].strip()
                    elif v_bc_low.startswith("số bị can dưới 18 tuổi:") or v_bc_low.startswith("số bị can/bị cáo dưới 18 tuổi:"):
                        rec["so_bi_can_duoi_18"] = ln_clean.split(":", 1)[1].strip()
                    elif v_bc_low.startswith("số bị can là pháp nhân:"):
                        rec["so_bi_can_phap_nhan"] = ln_clean.split(":", 1)[1].strip()
                    elif not rec["bi_can_dau_vu"]:
                        rec["bi_can_dau_vu"] = ln_clean

            if v_qd:
                qd_lines = [ln.strip() for ln in v_qd.replace("\r\n", "\n").split("\n") if ln.strip()]
                for ln in qd_lines:
                    q_low = ln.lower()
                    if q_low.startswith("số:"):
                        rec["so_qd_tdc_dc"] = ln.split(":", 1)[1].strip()
                    elif q_low.startswith("ngày:"):
                        rec["ngay_qd_tdc_dc"] = ln.split(":", 1)[1].strip()
                    elif q_low.startswith("cơ quan:"):
                        rec["co_quan_qd_tdc_dc"] = ln.split(":", 1)[1].strip()

            if v_tdxr and not rec["thoi_diem_xay_ra"]:
                rec["thoi_diem_xay_ra"] = v_tdxr

            if v_td:
                if rec["dieu_luat"]:
                    rec["dieu_luat"] += " | " + v_td
                else:
                    rec["dieu_luat"] = v_td

            if v_lt and not rec["loai_toi"]:
                rec["loai_toi"] = v_lt

            if v_tt:
                rec["trang_thai_vu_an"] = v_tt
                rec["giai_doan"] = detect_procedural_stage(v_tt, filename=filename, loai_thu_ly=rec.get("loai_thu_ly"))

            if v_bm:
                if rec["trang_thai_bieu_mau"]:
                    rec["trang_thai_bieu_mau"] += "; " + v_bm
                else:
                    rec["trang_thai_bieu_mau"] = v_bm

        # Phân tách chính xác Lãnh đạo Viện, Lãnh đạo Phòng, KSV và Cán bộ thụ lý
        ld_v, ld_p, ksv, cb_tl = split_officers(rec.get("can_bo_giai_quyet", ""), rec.get("can_bo_thu_ly", ""))
        rec["lanh_dao_vien"] = ld_v
        rec["lanh_dao_phong"] = ld_p
        rec["can_bo_giai_quyet"] = ksv
        rec["can_bo_thu_ly"] = cb_tl

        rec["ten_vu_an"] = " - ".join(ten_lines)
        prov = detect_province(rec["don_vi_khoi_to"], rec["vks_thu_ly"] + " " + rec["ten_vu_an"])
        if prov in ("Khác / Chưa rõ", "Chưa xác định") and (
            "hồ chí minh" in (rec["vks_thu_ly"] + " " + rec["ten_vu_an"]).lower()
            or "hải quan" in rec["don_vi_khoi_to"].lower()
        ):
            prov = "TP. Hồ Chí Minh"
        rec["tinh_thanh"] = prov

        # Ưu tiên kế thừa cột Tên đơn vị cập nhật mới nhất nếu có
        if v_dv_moi:
            rec["ten_don_vi_moi_nhat"] = v_dv_moi
            u_clean = clean_vks_unit_name(v_dv_moi)
            if u_clean and "chưa" not in u_clean.lower():
                rec["vks_thu_ly"] = u_clean
        elif rec.get("vks_thu_ly"):
            rec["vks_thu_ly"] = clean_vks_unit_name(rec["vks_thu_ly"])

        if not rec.get("vks_thu_ly") or "chưa" in str(rec["vks_thu_ly"]).lower():
            _, u_code = parse_case_code_unit(rec.get("ma_vu_an"), filename)
            if u_code and "chưa" not in str(u_code).lower():
                rec["vks_thu_ly"] = u_code

        # Tính toán mức độ khẩn cấp & số ngày còn lại đến thời hiệu
        update_case_urgency_and_statute(rec, filename=filename)

        # Gán nguồn dữ liệu đối chiếu và xử lý đơn vị từ tên file nếu là mã cũ
        if filename:
            rec["nguon_du_lieu"] = filename
            curr_u = str(rec.get("vks_thu_ly") or "").strip()
            is_unspecific = (
                not curr_u or 
                "chưa xác định" in curr_u.lower() or 
                "chưa rõ" in curr_u.lower() or 
                "mã cũ" in curr_u.lower() or
                curr_u.lower() in ("tp. hồ chí minh", "vksnd thành phố hồ chí minh", "vksnd tp.hcm")
            )
            if file_context_unit and is_unspecific:
                rec["vks_thu_ly"] = file_context_unit

        normalize_case_stage_and_status(rec, filename=filename)
        records.append(rec)

    return records



def select_best_data_sheet(wb):
    """Chọn sheet chứa dữ liệu vụ án / tin báo thực tế thay vì sheet pivot hay tổng quan."""
    sheetnames = wb.sheetnames
    if len(sheetnames) == 1:
        return wb.active

    # 1. Ưu tiên sheet có tên đặc thù chứa dữ liệu danh sách chi tiết
    PRIORITY_NAMES = [
        "danh_sach_hop_nhat_chuan_hoa", "danh_sach_chuan_hoa", "danh_sach_vu_an", 
        "danh_sach_tin_bao", "danh sách", "danh_sach", "data", "sheet1"
    ]
    for p_name in PRIORITY_NAMES:
        for sname in sheetnames:
            if p_name in sname.lower():
                ws = wb[sname]
                if (ws.max_row or 0) > 5:
                    return ws

    # 2. Bỏ qua các sheet Pivot/Báo cáo nếu có sheet khác nhiều dòng hơn
    best_sheet = wb.active
    max_score = -999999
    for sname in sheetnames:
        sname_low = sname.lower()
        ws = wb[sname]
        m_r = ws.max_row or 0
        is_pivot = any(k in sname_low for k in ["pivot", "tong_quan", "tong_hop", "bao_cao", "matrix"])
        score = m_r - (50000 if is_pivot else 0)
        if score > max_score:
            max_score = score
            best_sheet = ws

    return best_sheet



def parse_standardized_case_rows(raw_rows, progress_cb=None, filename=""):
    """
    Bóc tách bảng dữ liệu vụ án phẳng đã chuẩn hóa (26-30 cột do phần mềm xuất ra hoặc người dùng tổng hợp).
    Tự động nhận diện bản đồ cột theo tiêu đề và KẾ THỪA 100% cột 'TÊN ĐƠN VỊ CẬP NHẬT MỚI NHẤT'.
    """
    header_idx = None
    col_map = {}

    for r_i, row in enumerate(raw_rows[:15]):
        if not row:
            continue
        row_str = " ".join(str(c or "").lower() for c in row)
        if "mã vụ án" in row_str or "mã va" in row_str:
            header_idx = r_i
            for c_i, cell in enumerate(row):
                if cell is None:
                    continue
                c_low = str(cell).strip().lower()
                if c_low == "stt":
                    col_map["stt"] = c_i
                elif "nguồn dữ liệu" in c_low or "nguồn đối chiếu" in c_low:
                    col_map["nguon_du_lieu"] = c_i
                elif "mã vụ án" in c_low or "mã va" in c_low:
                    col_map["ma_vu_an"] = c_i
                elif "tên vụ án" in c_low or "nội dung" in c_low:
                    col_map["ten_vu_an"] = c_i
                elif "tỉnh" in c_low or "thành phố" in c_low:
                    col_map["tinh_thanh"] = c_i
                elif ("số qđ khởi tố" in c_low or "số qđ" in c_low) and "tđc" not in c_low and "đc" not in c_low:
                    col_map["so_qd_khoi_to"] = c_i
                elif ("ngày ra qđ" in c_low or "ngày qđ" in c_low) and "tđc" not in c_low and "đc" not in c_low:
                    col_map["ngay_qd_khoi_to"] = c_i
                elif "đơn vị ra qđ" in c_low or "cơ quan khởi tố" in c_low:
                    col_map["don_vi_khoi_to"] = c_i
                elif "số thụ lý" in c_low:
                    col_map["so_thu_ly"] = c_i
                elif "ngày thụ lý" in c_low:
                    col_map["ngay_thu_ly"] = c_i
                elif "loại thụ lý" in c_low:
                    col_map["loai_thu_ly"] = c_i
                elif "đơn vị vks thụ lý" in c_low or "vks thụ lý" in c_low or "đơn vị thụ lý" in c_low or "đơn vị vks" in c_low or c_low in ("đơn vị", "vks", "cơ quan thụ lý"):
                    col_map["vks_thu_ly"] = c_i
                elif "ngày tiếp nhận" in c_low:
                    col_map["ngay_tiep_nhan"] = c_i
                elif "thời hạn giải quyết" in c_low or "thời hạn xử lý" in c_low:
                    col_map["thoi_han_giai_quyet"] = c_i
                elif "ngày hết thời hiệu" in c_low:
                    col_map["ngay_het_thoi_hieu"] = c_i
                elif "số ngày còn lại" in c_low:
                    col_map["so_ngay_con_lai"] = c_i
                elif "cảnh báo tiến độ" in c_low or "mức độ khẩn cấp" in c_low or "khẩn cấp" in c_low:
                    col_map["muc_do_khan_cap"] = c_i
                elif "cảnh báo chi tiết" in c_low or "cảnh báo thời hiệu" in c_low:
                    col_map["canh_bao_thoi_hieu"] = c_i
                elif "bị can đầu vụ" in c_low:
                    col_map["bi_can_dau_vu"] = c_i
                elif "tổng số bị can" in c_low or "tổng bị can" in c_low:
                    col_map["tong_bi_can"] = c_i
                elif "tội danh" in c_low or "điều luật" in c_low:
                    col_map["dieu_luat"] = c_i
                elif "phân loại tội" in c_low or "loại tội" in c_low:
                    col_map["loai_toi"] = c_i
                elif "lãnh đạo viện" in c_low:
                    col_map["lanh_dao_vien"] = c_i
                elif "lãnh đạo phòng" in c_low:
                    col_map["lanh_dao_phong"] = c_i
                elif "kiểm sát viên" in c_low or "ksv" in c_low:
                    col_map["can_bo_giai_quyet"] = c_i
                elif "cán bộ thụ lý" in c_low or "chuyên viên" in c_low:
                    col_map["can_bo_thu_ly"] = c_i
                elif "giai đoạn" in c_low:
                    col_map["giai_doan"] = c_i
                elif "trạng thái vụ án" in c_low:
                    col_map["trang_thai_vu_an"] = c_i
                elif "trạng thái biểu mẫu" in c_low:
                    col_map["trang_thai_bieu_mau"] = c_i
                elif "mới nhất" in c_low or "cập nhật mới" in c_low or "đơn vị cập nhật" in c_low:
                    col_map["ten_don_vi_moi_nhat"] = c_i
                elif "số qđ tđc" in c_low:
                    col_map["so_qd_tdc_dc"] = c_i
                elif "ngày qđ tđc" in c_low:
                    col_map["ngay_qd_tdc_dc"] = c_i
                elif "cơ quan ra qđ tđc" in c_low:
                    col_map["co_quan_qd_tdc_dc"] = c_i
                elif "thời điểm xảy ra" in c_low:
                    col_map["thoi_diem_xay_ra"] = c_i
                elif "số cáo trạng" in c_low:
                    col_map["so_cao_trang"] = c_i
                elif "ngày ban hành cáo trạng" in c_low:
                    col_map["ngay_cao_trang"] = c_i
                elif "đơn vị ban hành cáo trạng" in c_low:
                    col_map["don_vi_cao_trang"] = c_i
                elif "ngày chuyển hồ sơ sang tòa" in c_low:
                    col_map["ngay_chuyen_toa"] = c_i
                elif "số bị can đã phê chuẩn" in c_low:
                    col_map["so_bi_can_da_phe_chuan"] = c_i
                elif "số bị can tạm đình chỉ" in c_low:
                    col_map["so_bi_can_tam_dinh_chi"] = c_i
                elif "số bị can đình chỉ" in c_low:
                    col_map["so_bi_can_dinh_chi"] = c_i
                elif "số bị can đang tạm giam" in c_low:
                    col_map["so_bi_can_tam_giam"] = c_i
                elif "số bị can dưới 18 tuổi" in c_low:
                    col_map["so_bi_can_duoi_18"] = c_i
                elif "số bị can là pháp nhân" in c_low:
                    col_map["so_bi_can_phap_nhan"] = c_i
            break

    if header_idx is None:
        return []

    records = []
    for r_i, row in enumerate(raw_rows[header_idx + 1:], 1):
        if not row or not any(row):
            continue

        def get_val(key):
            idx = col_map.get(key)
            if idx is not None and len(row) > idx and row[idx] is not None:
                return str(row[idx]).strip().replace("\xa0", " ")
            return ""

        ma_va = get_val("ma_vu_an")
        if not ma_va or not (ma_va.startswith("VA_") or "VA" in ma_va):
            continue

        rec = {k: "" for k, _, _ in COLUMNS_CASE_29}
        for k in rec.keys():
            rec[k] = get_val(k)

        # Định dạng ngày chuẩn DD/MM/YYYY
        for dk in (
            "ngay_qd_khoi_to", "ngay_thu_ly", "ngay_tiep_nhan", "thoi_han_giai_quyet",
            "ngay_het_thoi_hieu", "ngay_qd_tdc_dc", "thoi_diem_xay_ra",
            "ngay_cao_trang", "ngay_chuyen_toa",
        ):
            if rec.get(dk):
                rec[dk] = format_date_str(rec[dk])

        # Kế thừa nguồn dữ liệu
        rec["nguon_du_lieu"] = get_val("nguon_du_lieu") or filename or "Tập tin đã chuẩn hóa"

        # KẾ THỪA CỘT TÊN ĐƠN VỊ CẬP NHẬT MỚI NHẤT (CHO VỤ ÁN)
        don_vi_moi = get_val("ten_don_vi_moi_nhat")
        if don_vi_moi:
            rec["ten_don_vi_moi_nhat"] = don_vi_moi
            u_std = clean_vks_unit_name(don_vi_moi)
            if u_std and "chưa" not in u_std.lower():
                rec["vks_thu_ly"] = u_std
        elif rec.get("vks_thu_ly"):
            rec["vks_thu_ly"] = clean_vks_unit_name(rec["vks_thu_ly"])

        if not rec.get("vks_thu_ly") or "chưa" in str(rec["vks_thu_ly"]).lower():
            _, u_code = parse_case_code_unit(rec.get("ma_vu_an"), filename)
            if u_code and "chưa" not in str(u_code).lower():
                rec["vks_thu_ly"] = u_code

        normalize_case_stage_and_status(rec, filename=filename)
        records.append(rec)

    return records



def parse_standardized_tin_bao_rows(raw_rows, progress_cb=None, filename=""):
    """
    Bóc tách bảng dữ liệu tin báo phẳng đã chuẩn hóa (35-39 cột do phần mềm xuất ra hoặc người dùng tổng hợp).
    Tự động nhận diện bản đồ cột theo tiêu đề, kế thừa 100% cột 'TÊN ĐƠN VỊ CẬP NHẬT MỚI NHẤT',
    và tính toán đồng bộ cảnh báo thời hiệu truy cứu TNHS theo đúng quy định.
    """
    header_idx = None
    col_map = {}

    for r_i, row in enumerate(raw_rows[:15]):
        if not row:
            continue
        row_str = " ".join(str(c or "").lower() for c in row)
        has_exact_col = any(str(c or "").strip().lower() in ("mã tin báo", "mã tb", "mã tin") for c in row)
        if ("mã tin báo" in row_str or "mã tb" in row_str or "mã tin" in row_str) and has_exact_col:
            header_idx = r_i
            for c_i, cell in enumerate(row):
                if cell is None:
                    continue
                c_low = str(cell).strip().lower()
                if c_low == "stt":
                    col_map["stt"] = c_i
                elif "nguồn dữ liệu" in c_low or "nguồn đối chiếu" in c_low:
                    col_map["nguon_du_lieu"] = c_i
                elif "mã tin báo" in c_low or "mã tb" in c_low or "mã tin" in c_low:
                    col_map["ma_tin_bao"] = c_i
                elif "loại tin" in c_low:
                    col_map["loai_tin"] = c_i
                elif "phân loại nguồn" in c_low or "nguồn tin" in c_low or "phân loại" in c_low:
                    col_map["nguon_tin"] = c_i
                elif "phức tạp" in c_low:
                    col_map["tinh_tiet_phuc_tap"] = c_i
                elif "người báo tin" in c_low or "cơ quan báo tin" in c_low or "cq báo tin" in c_low:
                    col_map["nguoi_bao_tin"] = c_i
                elif "người bị tố giác" in c_low or "đối tượng bị tố giác" in c_low or "bị tố giác" in c_low:
                    col_map["nguoi_bi_to_giac"] = c_i
                elif "cccd" in c_low or "định danh" in c_low:
                    col_map["cccd_nguoi_bao"] = c_i
                elif "số điện thoại" in c_low or "sđt" in c_low:
                    col_map["sdt_nguoi_bao"] = c_i
                elif "địa chỉ người báo" in c_low or "địa chỉ" in c_low:
                    col_map["dia_chi_nguoi_bao"] = c_i
                elif "thời gian & địa điểm" in c_low or "thời gian" in c_low:
                    col_map["thoi_gian_dia_diem"] = c_i
                elif "nội dung" in c_low:
                    col_map["noi_dung_tin_bao"] = c_i
                elif "điều luật" in c_low or "tội danh" in c_low or c_low == "tội":
                    col_map["dieu_luat"] = c_i
                elif "chương blhs" in c_low or "chương" in c_low:
                    col_map["chuong_toi"] = c_i
                elif "mức độ tội" in c_low or "mức độ nghiêm trọng" in c_low:
                    col_map["muc_do_nghiem_trong"] = c_i
                elif "đơn vị tiếp nhận" in c_low:
                    col_map["don_vi_tiep_nhan"] = c_i
                elif "ngày tiếp nhận" in c_low or ("tiếp nhận" in c_low and "ngày" in c_low):
                    col_map["ngay_tiep_nhan_tin"] = c_i
                elif "ngày cqđt" in c_low or "cqđt thụ lý" in c_low or "ngày cqđt thụ lý" in c_low:
                    col_map["ngay_cqdt_nhan"] = c_i
                elif "điều tra viên" in c_low or "đtv" in c_low:
                    col_map["dieu_tra_vien"] = c_i
                elif "vks tiếp nhận" in c_low or "vks nhận" in c_low or "ngày vks nhận" in c_low:
                    col_map["ngay_vks_nhan"] = c_i
                elif "số thụ lý" in c_low or "số tl" in c_low:
                    col_map["so_thu_ly"] = c_i
                elif "ngày vks thụ lý" in c_low:
                    col_map["ngay_vks_thu_ly"] = c_i
                elif "đơn vị vks thụ lý" in c_low or "vks thụ lý" in c_low or "đơn vị thụ lý" in c_low or "đơn vị vks" in c_low or c_low in ("đơn vị", "vks", "cơ quan thụ lý"):
                    col_map["vks_thu_ly"] = c_i
                elif "ksv phối hợp" in c_low or "kiểm sát viên phối hợp" in c_low or "phối hợp" in c_low or "giúp việc" in c_low:
                    col_map["ksv_phoi_hop"] = c_i
                elif "ksv thụ lý chính" in c_low or "kiểm sát viên thụ lý" in c_low or "ksv thụ lý" in c_low or "kiểm sát viên chính" in c_low or "ksv chính" in c_low or "cán bộ thụ lý" in c_low or "cán bộ giải quyết" in c_low or "cán bộ kiểm sát" in c_low or "kiểm sát viên" in c_low or c_low == "ksv":
                    if "ksv_chinh" not in col_map:
                        col_map["ksv_chinh"] = c_i
                    else:
                        col_map["ksv_phoi_hop"] = c_i
                elif "đơn vị giải quyết" in c_low:
                    col_map["don_vi_giai_quyet"] = c_i
                elif "thời hạn từ ngày" in c_low or "từ ngày" in c_low:
                    col_map["thoi_han_tu_ngay"] = c_i
                elif "thời hạn đến ngày" in c_low or "đến ngày" in c_low or "hết hạn giải quyết" in c_low or "hạn giải quyết" in c_low:
                    col_map["thoi_han_den_ngay"] = c_i
                elif "số ngày còn lại thời hiệu" in c_low:
                    col_map["so_ngay_con_lai_thoi_hieu"] = c_i
                elif "số ngày còn lại" in c_low and "so_ngay_con_lai" not in col_map:
                    col_map["so_ngay_con_lai"] = c_i
                elif "cảnh báo tiến độ" in c_low or "mức độ khẩn cấp" in c_low or "tiến độ / thời hạn" in c_low:
                    col_map["muc_do_khan_cap"] = c_i
                elif "kết quả giải quyết" in c_low or "tình trạng" in c_low:
                    col_map["ket_qua_giai_quyet"] = c_i
                elif "ngày tạm đình chỉ" in c_low:
                    col_map["ngay_tam_dinh_chi"] = c_i
                elif "lý do tạm đình chỉ" in c_low:
                    col_map["ly_do_tam_dinh_chi"] = c_i
                elif "ngày hết thời hiệu" in c_low:
                    col_map["ngay_het_thoi_hieu"] = c_i
                elif "cảnh báo thời hiệu" in c_low:
                    col_map["canh_bao_thoi_hieu"] = c_i
                elif "cảnh báo chi tiết" in c_low:
                    col_map["canh_bao_chi_tiet_thoi_hieu"] = c_i
                elif "ghi chú" in c_low:
                    col_map["ghi_chu"] = c_i
                elif "mới nhất" in c_low or "cập nhật mới" in c_low or "đơn vị cập nhật" in c_low:
                    col_map["ten_don_vi_moi_nhat"] = c_i
                elif "số qđ tđc" in c_low:
                    col_map["so_qd_tdc_dc"] = c_i
                elif "ngày qđ tđc" in c_low:
                    col_map["ngay_qd_tdc_dc"] = c_i
                elif "cơ quan ra qđ tđc" in c_low:
                    col_map["co_quan_qd_tdc_dc"] = c_i
                elif "thời điểm xảy ra" in c_low:
                    col_map["thoi_diem_xay_ra"] = c_i
                elif "số cáo trạng" in c_low:
                    col_map["so_cao_trang"] = c_i
                elif "ngày ban hành cáo trạng" in c_low:
                    col_map["ngay_cao_trang"] = c_i
                elif "đơn vị ban hành cáo trạng" in c_low:
                    col_map["don_vi_cao_trang"] = c_i
                elif "ngày chuyển hồ sơ sang tòa" in c_low:
                    col_map["ngay_chuyen_toa"] = c_i
                elif "số bị can đã phê chuẩn" in c_low:
                    col_map["so_bi_can_da_phe_chuan"] = c_i
                elif "số bị can tạm đình chỉ" in c_low:
                    col_map["so_bi_can_tam_dinh_chi"] = c_i
                elif "số bị can đình chỉ" in c_low:
                    col_map["so_bi_can_dinh_chi"] = c_i
                elif "số bị can đang tạm giam" in c_low:
                    col_map["so_bi_can_tam_giam"] = c_i
                elif "số bị can dưới 18 tuổi" in c_low:
                    col_map["so_bi_can_duoi_18"] = c_i
                elif "số bị can là pháp nhân" in c_low:
                    col_map["so_bi_can_phap_nhan"] = c_i
            break

    if header_idx is None:
        return []

    today_date = date.today()
    records = []
    for r_i, row in enumerate(raw_rows[header_idx + 1:], 1):
        if not row or not any(row):
            continue

        def get_val(key):
            idx = col_map.get(key)
            if idx is not None and len(row) > idx and row[idx] is not None:
                return str(row[idx]).strip().replace("\xa0", " ")
            return ""

        ma_tb = get_val("ma_tin_bao")
        so_tl = get_val("so_thu_ly")
        noi_dung = get_val("noi_dung_tin_bao")
        nguoi_bao = get_val("nguoi_bao_tin")

        if not ma_tb and not so_tl and not noi_dung and not nguoi_bao:
            continue
        if ma_tb.lower() in ("mã tin báo", "mã tin", "stt"):
            continue

        rec = {k: "" for k, _, _ in COLUMNS_TIN_BAO_35}
        for k in rec.keys():
            rec[k] = get_val(k)

        # Chuẩn hóa ngày tháng
        for dk in ("ngay_tiep_nhan_tin", "ngay_cqdt_nhan", "ngay_vks_nhan", "ngay_vks_thu_ly",
                   "thoi_han_tu_ngay", "thoi_han_den_ngay", "ngay_tam_dinh_chi", "ngay_het_thoi_hieu"):
            if rec.get(dk):
                rec[dk] = format_date_str(rec[dk])

        # Kế thừa nguồn dữ liệu
        rec["nguon_du_lieu"] = get_val("nguon_du_lieu") or filename or "Tập tin đã chuẩn hóa"

        # Đơn vị VKS thụ lý (Danh sách tin báo đã có sẵn đầy đủ)
        don_vi_moi = get_val("ten_don_vi_moi_nhat")
        if don_vi_moi:
            u_std = clean_vks_unit_name(don_vi_moi)
            if u_std and "chưa" not in u_std.lower():
                rec["vks_thu_ly"] = u_std
        elif rec.get("vks_thu_ly"):
            rec["vks_thu_ly"] = clean_vks_unit_name(rec["vks_thu_ly"])

        if not rec.get("vks_thu_ly") or "chưa" in str(rec["vks_thu_ly"]).lower():
            u_code = parse_tin_bao_code_unit(rec.get("ma_tin_bao"), filename)
            if u_code and "chưa" not in str(u_code).lower():
                rec["vks_thu_ly"] = u_code
        rec.pop("ten_don_vi_moi_nhat", None)

        # Chuẩn hóa tên cán bộ Kiểm sát & Điều tra viên
        raw_ksv = rec.get("ksv_chinh")
        if raw_ksv:
            if not rec.get("ksv_phoi_hop") and any(sep in str(raw_ksv) for sep in (",", ";", "\n", "/")):
                parts = [clean_person_name(p) for p in re.split(r'[,;\n/]', str(raw_ksv)) if clean_person_name(p)]
                if parts:
                    rec["ksv_chinh"] = parts[0]
                    if len(parts) > 1:
                        rec["ksv_phoi_hop"] = "; ".join(parts[1:])
            else:
                rec["ksv_chinh"] = clean_person_name(raw_ksv)
        if rec.get("ksv_phoi_hop"):
            rec["ksv_phoi_hop"] = clean_person_name(rec["ksv_phoi_hop"])
        if rec.get("dieu_tra_vien"):
            rec["dieu_tra_vien"] = clean_person_name(rec["dieu_tra_vien"])

        # Tính toán & đồng bộ cảnh báo thời hiệu / tiến độ
        th_raw = rec.get("ngay_het_thoi_hieu")
        d_th = parse_date_safely(th_raw)
        kq_raw = rec.get("ket_qua_giai_quyet") or "Đang giải quyết"

        if d_th:
            days_th = (d_th - today_date).days
            if days_th < 0:
                rec["so_ngay_con_lai_thoi_hieu"] = f"Đã quá {-days_th} ngày"
                rec["canh_bao_thoi_hieu"] = f"⚠️ Đã quá hạn ({-days_th} ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Đã hết thời hiệu truy cứu TNHS"
                rec["so_ngay_con_lai"] = f"Đã quá {-days_th} ngày"
                rec["muc_do_khan_cap"] = f"⚠️ Đã hết thời hiệu truy cứu TNHS (Quá {-days_th} ngày)"
            elif days_th == 0:
                rec["so_ngay_con_lai_thoi_hieu"] = "Hôm nay hết hạn"
                rec["canh_bao_thoi_hieu"] = "🔴 Hết thời hiệu hôm nay (0 ngày)"
                rec["canh_bao_chi_tiet_thoi_hieu"] = "Hết thời hiệu hôm nay"
                rec["so_ngay_con_lai"] = "Hôm nay hết hạn"
                rec["muc_do_khan_cap"] = "🔴 Hết thời hiệu hôm nay (0 ngày)"
            else:
                urgent_days, very_urgent_days, warning_days = _get_warning_thresholds()
                if days_th <= urgent_days:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"🔴 Khẩn cấp (Còn {days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                    rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                    rec["muc_do_khan_cap"] = f"🔴 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
                elif days_th <= very_urgent_days:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"🟠 Rất gấp (Còn {days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                    rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                    rec["muc_do_khan_cap"] = f"🟠 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
                elif days_th <= warning_days:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"🟡 Sắp hết hạn (Còn {days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Sắp hết thời hiệu truy cứu TNHS"
                    rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                    rec["muc_do_khan_cap"] = f"🟡 Sắp hết thời hiệu truy cứu TNHS (Còn {days_th} ngày)"
                else:
                    rec["so_ngay_con_lai_thoi_hieu"] = f"Còn {days_th} ngày"
                    rec["canh_bao_thoi_hieu"] = f"🟢 Bình thường (Còn {days_th} ngày)"
                    rec["canh_bao_chi_tiet_thoi_hieu"] = "Trong thời hiệu truy cứu TNHS"
                    if "tạm đình chỉ" in kq_raw.lower() or rec.get("ngay_tam_dinh_chi"):
                        rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                        rec["muc_do_khan_cap"] = f"⏸ Tạm đình chỉ (Còn {days_th} ngày thời hiệu)"
        elif "không tính" in str(th_raw).lower():
            rec["so_ngay_con_lai_thoi_hieu"] = "Không tính thời hiệu"
            rec["canh_bao_thoi_hieu"] = "⚪ Không tính thời hiệu"
            rec["canh_bao_chi_tiet_thoi_hieu"] = "Không tính thời hiệu truy cứu"
        elif "tạm đình chỉ" in kq_raw.lower() or rec.get("ngay_tam_dinh_chi"):
            rec["so_ngay_con_lai"] = "Tạm đình chỉ"
            rec["muc_do_khan_cap"] = "⏸ Tạm đình chỉ giải quyết"
            rec["so_ngay_con_lai_thoi_hieu"] = "Chưa có ngày"
            rec["canh_bao_thoi_hieu"] = "⚠️ Tạm đình chỉ (Chưa rõ thời hiệu)"
            rec["canh_bao_chi_tiet_thoi_hieu"] = "Cần rà soát bổ sung ngày hết thời hiệu"

        normalize_tin_bao_status(rec)
        records.append(rec)

    return records


# ==============================================================================
# ADAPTIVE SCHEMA READER & TEMPLATE HEADER INFERENCE
# ==============================================================================

FIELD_SYNONYMS: dict[str, list[str]] = {
    "ma_vu_an": [
        "ma vu an", "ma va", "ma hs", "ma ho so", "ma ho so vu an",
        "so ma va", "case id", "case code",
    ],
    "ma_tin_bao": [
        "ma tin bao", "ma tb", "ma nguon tin", "ma to giac",
        "so tin bao", "ma ho so tin bao",
    ],
    "so_thu_ly": [
        "so thu ly", "so tl", "so thu ly an", "so thu ly vu an",
        "so thu ly tin bao",
    ],
    "ngay_thu_ly": [
        "ngay thu ly", "ngay tl", "ngay tiep nhan", "ngay nhan tin",
        "ngay vao so", "ngay thu ly an",
    ],
    "so_qd_khoi_to": [
        "so qd khoi to", "so quyet dinh khoi to", "so qd kt", "so qdkt",
        "qd khoi to", "so khoi to", "so qd khoi to vu an",
    ],
    "ngay_khoi_to": [
        "ngay khoi to", "ngay kt", "ngay qd khoi to",
        "ngay ra qd khoi to", "ngay khoi to vu an",
    ],
    "ten_vu_an": [
        "ten vu an", "ten va", "ten ho so", "ten vu viec",
        "vu an", "ten nguon tin", "nguoi bi to giac",
    ],
    "noi_dung_tom_tat": [
        "noi dung tom tat", "tom tat noi dung", "noi dung vu an",
        "noi dung su viec", "tom tat vu an", "tom tat", "noi dung",
        "trich yeu", "dien bien",
    ],
    "toi_danh": [
        "toi danh", "toi danh chinh", "toi danh khoi to",
        "dieu luat", "dieu khoan", "toi pham", "toi danh blhs",
    ],
    "bi_can_dau_vu": [
        "bi can dau vu", "bi can", "ten bi can", "ho ten bi can",
        "bi can chinh", "doi tuong", "nguoi bi khoi to", "nguoi bao tin",
    ],
    "tong_bi_can": [
        "tong bi can", "so bi can", "so luong bi can",
        "sl bi can", "tong so bi can",
    ],
    "vks_thu_ly": [
        "vks thu ly", "don vi vks thu ly", "vien kiem sat", "vks",
        "don vi thu ly", "don vi kiem sat", "vks cap", "don vi",
    ],
    "don_vi_khoi_to": [
        "don vi khoi to", "co quan khoi to", "cq khoi to", "cqdt",
        "co quan dieu tra", "don vi ra qd khoi to", "co quan thu ly",
        "cq thu ly",
    ],
    "can_bo_thu_ly": [
        "can bo thu ly", "ksv thu ly", "kiem sat vien", "ksv",
        "can bo kiem sat", "kiem sat vien thu ly", "ksv chinh",
    ],
    "can_bo_giai_quyet": [
        "can bo giai quyet", "dieu tra vien", "dtv",
        "dieu tra vien thu ly", "can bo dieu tra", "nguoi giai quyet",
    ],
    "lanh_dao_vien": [
        "lanh dao vien", "ld vien", "vien truong",
        "pho vien truong", "lanh dao phu trach",
    ],
    "lanh_dao_phong": [
        "lanh dao phong", "ld phong", "truong phong",
        "pho truong phong", "lanh dao don vi",
    ],
    "giai_doan": [
        "giai doan", "giai doan to tung", "cap giai quyet", "buoc to tung",
    ],
    "trang_thai": [
        "trang thai", "trang thai ho so", "trang thai vu an",
        "tinh trang", "tinh trang ho so", "tien do", "tien do giai quyet",
    ],
    "ket_qua_giai_quyet": [
        "ket qua giai quyet", "ket qua", "ket qua xu ly",
        "huong giai quyet", "quyet dinh giai quyet", "ket qua tin bao",
    ],
    "han_giai_quyet": [
        "han giai quyet", "thoi han giai quyet", "ngay het han",
        "han dieu tra", "han truy to", "han xet xu",
        "ngay het han giai quyet", "thoi han",
    ],
    "so_ngay_con_lai": [
        "so ngay con lai", "con lai", "ngay con lai", "so ngay",
    ],
    "ngay_het_thoi_hieu": [
        "ngay het thoi hieu", "het thoi hieu", "thoi hieu",
        "thoi hieu truy cuu", "ngay het thoi hieu tctnhs", "han thoi hieu",
    ],
    "so_ngay_thoi_hieu_con_lai": [
        "so ngay thoi hieu con lai", "so ngay con lai thoi hieu",
        "thoi hieu con lai", "con lai thoi hieu",
    ],
    "canh_bao_thoi_hieu": [
        "canh bao thoi hieu", "canh bao chi tiet thoi hieu",
        "canh bao qua han", "tinh trang thoi hieu",
    ],
    "muc_do_khan_cap": [
        "muc do khan cap", "khan cap", "canh bao tien do",
        "muc do uu tien", "canh bao", "tien do & trang thai",
        "thoi han & tien do",
    ],
    "ngay_ket_thuc": [
        "ngay ket thuc", "ngay giai quyet", "ngay xong",
        "ngay ra quyet dinh", "ngay dinh chi", "ngay xet xu",
    ],
    "tinh_thanh": [
        "tinh thanh", "tinh", "dia phuong", "dia ban",
    ],
    "ghi_chu": [
        "ghi chu", "chu thich", "nhan xet", "de xuat",
        "kien nghi", "y kien", "note",
    ],
}

_ADAPTIVE_DATE_FIELDS = {
    "ngay_thu_ly",
    "ngay_khoi_to",
    "han_giai_quyet",
    "ngay_het_thoi_hieu",
    "ngay_ket_thuc",
}

_ADAPTIVE_DEFAULT_WIDTHS = {
    "ma_vu_an": 22,
    "ma_tin_bao": 22,
    "so_thu_ly": 16,
    "ngay_thu_ly": 14,
    "so_qd_khoi_to": 18,
    "ngay_khoi_to": 14,
    "ten_vu_an": 34,
    "noi_dung_tom_tat": 42,
    "toi_danh": 28,
    "bi_can_dau_vu": 24,
    "tong_bi_can": 14,
    "vks_thu_ly": 24,
    "don_vi_khoi_to": 24,
    "can_bo_thu_ly": 22,
    "can_bo_giai_quyet": 22,
    "lanh_dao_vien": 22,
    "lanh_dao_phong": 22,
    "giai_doan": 16,
    "trang_thai": 24,
    "ket_qua_giai_quyet": 26,
    "han_giai_quyet": 15,
    "so_ngay_con_lai": 18,
    "ngay_het_thoi_hieu": 16,
    "so_ngay_thoi_hieu_con_lai": 20,
    "canh_bao_thoi_hieu": 26,
    "muc_do_khan_cap": 28,
    "ngay_ket_thuc": 15,
    "tinh_thanh": 18,
    "ghi_chu": 28,
}


def strip_vietnamese_accents(text: str) -> str:
    """Loại bỏ dấu tiếng Việt (gồm đ/Đ), chuyển thường và gộp khoảng trắng."""
    if text is None:
        return ""
    s = str(text).replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = unicodedata.normalize("NFC", s)
    return re.sub(r"\s+", " ", s.lower()).strip()


def _match_header_to_field(norm_hdr: str) -> tuple[str, float]:
    """Khớp một tiêu đề đã chuẩn hóa với trường hệ thống, trả về (field_key, confidence)."""
    if not norm_hdr or norm_hdr in ("stt", "tt", "so thu tu"):
        return "", 0.0

    best_key = ""
    best_conf = 0.0
    hdr_tokens = set(norm_hdr.split())

    for field_key, synonyms in FIELD_SYNONYMS.items():
        if norm_hdr == field_key.replace("_", " "):
            return field_key, 0.98

        for syn in synonyms:
            if norm_hdr == syn:
                return field_key, 1.0

            conf = 0.0
            if len(syn) >= 4 and syn in norm_hdr:
                conf = min(0.95, 0.75 + 0.20 * (len(syn) / max(len(norm_hdr), 1)))
            elif len(norm_hdr) >= 4 and norm_hdr in syn:
                conf = min(0.80, 0.65 + 0.15 * (len(norm_hdr) / max(len(syn), 1)))
            else:
                syn_tokens = set(syn.split())
                if len(syn_tokens) >= 2 and syn_tokens.issubset(hdr_tokens):
                    conf = min(0.85, 0.70 + 0.15 * (len(syn_tokens) / max(len(hdr_tokens), 1)))

            if conf > best_conf:
                best_conf = conf
                best_key = field_key

    if best_conf < 0.65:
        return "", 0.0
    return best_key, round(best_conf, 4)


def detect_header_row(rows: list[list], max_scan: int = 15) -> int:
    """Quét tối đa max_scan dòng đầu và trả về chỉ số dòng tiêu đề tốt nhất (mặc định 0)."""
    if not rows:
        return 0

    best_idx = 0
    best_score = 0.0

    for r_idx in range(min(len(rows), max_scan)):
        row = rows[r_idx]
        if not isinstance(row, (list, tuple)) or not row:
            continue

        non_empty = 0
        matched = 0
        for cell in row:
            norm_cell = strip_vietnamese_accents(cell)
            if not norm_cell:
                continue
            non_empty += 1
            field_key, conf = _match_header_to_field(norm_cell)
            if field_key and conf >= 0.65:
                matched += 1

        if non_empty == 0:
            continue

        score = matched * 3.0 + non_empty * 0.5 + (1.0 if non_empty >= 2 and matched >= 1 else 0.0)
        if score > best_score:
            best_score = score
            best_idx = r_idx

    return best_idx


def infer_column_mapping(headers: list) -> dict[int, tuple[str, float, str]]:
    """Ánh xạ mỗi cột tiêu đề sang (field_key, confidence, original_header); loại trùng ưu tiên độ tin cậy cao."""
    raw_mapping: dict[int, tuple[str, float, str]] = {}
    best_col_for_field: dict[str, tuple[int, float]] = {}

    for col_idx, raw_hdr in enumerate(headers or []):
        orig_hdr = str(raw_hdr or "").strip()
        norm_hdr = strip_vietnamese_accents(orig_hdr)
        field_key, conf = _match_header_to_field(norm_hdr)
        raw_mapping[col_idx] = (field_key, conf, orig_hdr)

        if field_key:
            prev = best_col_for_field.get(field_key)
            if prev is None or conf > prev[1]:
                best_col_for_field[field_key] = (col_idx, conf)

    final_mapping: dict[int, tuple[str, float, str]] = {}
    for col_idx, (field_key, conf, orig_hdr) in raw_mapping.items():
        if field_key and best_col_for_field.get(field_key, (-1, 0.0))[0] != col_idx:
            final_mapping[col_idx] = ("", 0.0, orig_hdr)
        else:
            final_mapping[col_idx] = (field_key, conf, orig_hdr)

    return final_mapping


def parse_adaptive_rows(rows: list[list], column_mapping: dict | None = None, source_name: str = "") -> list[dict]:
    """Đọc dữ liệu bảng theo cấu trúc cột thích ứng, giữ cột chưa khớp vào extra_fields và chuẩn hóa trạng thái."""
    if not rows:
        return []

    header_idx = detect_header_row(rows)
    if column_mapping is None:
        headers = rows[header_idx] if header_idx < len(rows) else []
        column_mapping = infer_column_mapping(headers)

    if not column_mapping:
        return []

    normalized_mapping: dict[int, tuple[str, str]] = {}
    for col_idx, info in column_mapping.items():
        if isinstance(info, (list, tuple)):
            f_key = str(info[0] or "").strip() if len(info) > 0 else ""
            orig_hdr = str(info[2] or "").strip() if len(info) > 2 else ""
        else:
            f_key = str(info or "").strip()
            orig_hdr = f_key
        normalized_mapping[int(col_idx)] = (f_key, orig_hdr)

    records = []
    for row in rows[header_idx + 1:]:
        if not isinstance(row, (list, tuple)):
            continue
        if all(c is None or str(c).strip() == "" for c in row):
            continue

        # Bỏ qua dòng tổng cộng nếu không chứa mã vụ án / mã tin báo
        row_text_norm = " ".join(strip_vietnamese_accents(c) for c in row[:3] if c is not None).strip()
        has_code = any(
            str(c or "").strip().upper().startswith(("VA_", "TB_", "VA-", "TB-"))
            for c in row
        )
        if not has_code and (
            row_text_norm in ("tong", "tong cong", "cong", "total")
            or row_text_norm.startswith(("tong cong", "tong so ", "tong:", "cong:", "total "))
        ):
            continue

        rec = {
            "stt": len(records) + 1,
            "nguon_du_lieu": source_name,
            "extra_fields": {},
        }
        mapped_data_count = 0
        is_repeated_header = False

        for col_idx, (field_key, orig_hdr) in normalized_mapping.items():
            raw_val = row[col_idx] if col_idx < len(row) else None
            if raw_val is None:
                val = ""
            elif isinstance(raw_val, (datetime, date)):
                val = format_date_str(raw_val)
            elif isinstance(raw_val, float) and raw_val.is_integer():
                val = str(int(raw_val))
            else:
                val = str(raw_val).strip()

            if field_key in ("ma_vu_an", "ma_tin_bao", "ten_vu_an") and orig_hdr:
                if strip_vietnamese_accents(val) == strip_vietnamese_accents(orig_hdr):
                    is_repeated_header = True
                    break

            if field_key:
                if field_key in _ADAPTIVE_DATE_FIELDS and val:
                    if parse_date_safely(raw_val) is not None:
                        val = format_date_str(raw_val)
                elif field_key == "vks_thu_ly" and val:
                    val = clean_vks_unit_name(val)
                elif field_key == "tong_bi_can" and val:
                    try:
                        val = int(float(val))
                    except (TypeError, ValueError):
                        pass

                if val != "" or field_key not in rec:
                    rec[field_key] = val
                if val != "":
                    mapped_data_count += 1
            else:
                if orig_hdr and val != "" and strip_vietnamese_accents(orig_hdr) not in ("stt", "tt", "so thu tu"):
                    rec["extra_fields"][orig_hdr] = val

        if is_repeated_header:
            continue
        if mapped_data_count == 0 and not rec["extra_fields"]:
            continue

        if rec.get("so_ngay_thoi_hieu_con_lai") and not rec.get("so_ngay_con_lai_thoi_hieu"):
            rec["so_ngay_con_lai_thoi_hieu"] = rec["so_ngay_thoi_hieu_con_lai"]

        has_tb = bool(rec.get("ma_tin_bao") or rec.get("ket_qua_giai_quyet")) or "TB_" in str(rec.get("ma_vu_an") or "").upper()
        has_case = bool(rec.get("ma_vu_an") or rec.get("so_qd_khoi_to") or rec.get("giai_doan"))

        if has_tb and not (rec.get("ma_vu_an") or rec.get("so_qd_khoi_to")):
            normalize_tin_bao_status(rec)
        elif has_case:
            normalize_case_stage_and_status(rec, filename=source_name)
        elif has_tb:
            normalize_tin_bao_status(rec)
        else:
            normalize_case_stage_and_status(rec, filename=source_name)

        if rec.get("so_ngay_con_lai_thoi_hieu") and not rec.get("so_ngay_thoi_hieu_con_lai"):
            rec["so_ngay_thoi_hieu_con_lai"] = rec["so_ngay_con_lai_thoi_hieu"]

        records.append(rec)

    return records


def read_template_headers(filepath: str) -> list[tuple[str, str, int]]:
    """Đọc file Excel mẫu (.xlsx), nhận diện dòng tiêu đề và trả về [(suggested_field_key, original_header, default_width), ...]."""
    if openpyxl is None:
        raise RuntimeError("openpyxl chưa được cài đặt để đọc file Excel mẫu.")

    sample_rows = []
    wb = None
    try:
        try:
            wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
            ws = select_best_data_sheet(wb)
            for idx, row in enumerate(ws.iter_rows(values_only=True)):
                sample_rows.append(list(row) if row else [])
                if idx >= 29:
                    break
        except Exception:
            if wb is not None:
                wb.close()
            wb = openpyxl.load_workbook(filepath, data_only=True)
            ws = select_best_data_sheet(wb)
            max_r = min(ws.max_row or 0, 30)
            max_c = min(ws.max_column or 0, 80)
            for r in range(1, max_r + 1):
                sample_rows.append([ws.cell(row=r, column=c).value for c in range(1, max_c + 1)])
    finally:
        if wb is not None:
            wb.close()

    if not sample_rows:
        return []

    header_idx = detect_header_row(sample_rows)
    headers = sample_rows[header_idx] if header_idx < len(sample_rows) else []
    mapping = infer_column_mapping(headers)

    result: list[tuple[str, str, int]] = []
    for col_idx in sorted(mapping.keys()):
        field_key, _conf, orig_hdr = mapping[col_idx]
        if not orig_hdr:
            continue
        suggested_key = field_key if field_key else f"extra:{orig_hdr}"
        default_width = _ADAPTIVE_DEFAULT_WIDTHS.get(
            field_key,
            max(12, min(45, len(orig_hdr) + 6)),
        )
        result.append((suggested_key, orig_hdr, default_width))

    return result


def _has_defendant_markers(raw_rows: list[list]) -> bool:
    """Kiểm tra nhanh 15 dòng đầu xem bảng có dấu hiệu danh sách bị can hay không."""
    sample = " ".join(
        " ".join(str(c or "").strip().lower() for c in (r[:20] if isinstance(r, (list, tuple)) else [r]))
        for r in raw_rows[:15]
    )
    return any(
        kw in sample
        for kw in (
            "bị can", "bi can", "truy nã", "đình nã",
            "cccd", "cmnd", "ngày sinh", "họ tên", "họ và tên",
        )
    )


def load_excel_and_parse(filepath, progress_cb=None):
    """Đọc file Excel và chuẩn hóa dữ liệu, hỗ trợ tiến trình và tối ưu luồng bộ nhớ."""
    if progress_cb:
        progress_cb("Đang mở và đọc cấu trúc tập tin Excel...", os.path.basename(filepath))

    raw_rows = []
    # Thử đọc nhanh bằng read_only=True
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
        ws = select_best_data_sheet(wb)
        count = 0
        for row in ws.iter_rows(values_only=True):
            count += 1
            raw_rows.append(list(row) if row else [])
            if progress_cb and count % 500 == 0:
                progress_cb(
                    f"Đang tải dữ liệu Excel: đã nạp {count:,} dòng...",
                    os.path.basename(filepath)
                )
        wb.close()
    except Exception:
        # Dự phòng mở tiêu chuẩn nếu file có định dạng đặc thù
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = select_best_data_sheet(wb)
        max_r = ws.max_row
        max_c = min(ws.max_column, 80)
        for r in range(1, max_r + 1):
            raw_rows.append([ws.cell(row=r, column=c).value for c in range(1, max_c + 1)])
            if progress_cb and r % 500 == 0:
                progress_cb(
                    f"Đang tải dữ liệu Excel: {r:,}/{max_r:,} dòng...",
                    os.path.basename(filepath)
                )
        wb.close()

    fn_base = os.path.basename(filepath)
    fmt = detect_data_format(raw_rows)
    if fmt == "STANDARDIZED_CASE":
        if progress_cb:
            progress_cb(
                f"Phát hiện Danh sách Vụ án chuẩn hóa / tổng hợp ({len(raw_rows):,} dòng)...",
                "Đang kế thừa đơn vị cập nhật mới nhất, phân công KSV và tiến độ..."
            )
        recs = parse_standardized_case_rows(raw_rows, progress_cb, filename=fn_base)
        fmt = "CASE"
    elif fmt == "STANDARDIZED_TIN_BAO":
        if progress_cb:
            progress_cb(
                f"Phát hiện Danh sách Tin báo chuẩn hóa / tổng hợp ({len(raw_rows):,} dòng)...",
                "Đang kế thừa đơn vị cập nhật mới nhất và rà soát thời hiệu..."
            )
        recs = parse_standardized_tin_bao_rows(raw_rows, progress_cb, filename=fn_base)
        fmt = "TIN_BAO"
    elif fmt == "TIN_BAO_RAW":
        if progress_cb:
            progress_cb(
                f"Phát hiện định dạng Sổ tin báo copy trực tiếp ({len(raw_rows):,} dòng)...",
                "Đang bóc tách theo khối tin báo, trích xuất KSV & thời hạn..."
            )
        recs = parse_qlahs_raw_tin_bao_copy_rows(raw_rows, progress_cb, filename=fn_base)
        fmt = "TIN_BAO"
    elif fmt == "TIN_BAO":
        if progress_cb:
            progress_cb(
                f"Phát hiện định dạng Danh sách Tin báo về tội phạm ({len(raw_rows):,} dòng)...",
                "Đang bóc tách 30 cột chuẩn hóa, thời hạn & kiểm sát viên..."
            )
        recs = parse_qlahs_tin_bao_rows(raw_rows, progress_cb, filename=fn_base)
    elif fmt == "CASE_REPORT":
        if progress_cb:
            progress_cb(
                f"Phát hiện định dạng Báo cáo Hồ sơ vụ án ({len(raw_rows):,} dòng)...",
                "Đang bóc tách thông tin vụ án, hạn điều tra & cán bộ..."
            )
        recs = parse_qlahs_case_report_rows(raw_rows, progress_cb, filename=fn_base)
    elif fmt == "CASE":
        if progress_cb:
            progress_cb(
                f"Phát hiện định dạng Sổ Vụ án / Thụ lý ({len(raw_rows):,} dòng)...",
                "Đang bóc tách 24 cột chuẩn hóa chi tiết..."
            )
        recs = parse_qlahs_case_rows(raw_rows, progress_cb, filename=fn_base)
    else:
        if raw_rows and not _has_defendant_markers(raw_rows):
            adaptive_recs = parse_adaptive_rows(raw_rows, source_name=fn_base)
            if adaptive_recs and any(any(k in r for k in FIELD_SYNONYMS) for r in adaptive_recs):
                if progress_cb:
                    progress_cb(
                        f"Đã đọc thích ứng {len(adaptive_recs):,} bản ghi từ cấu trúc bảng tùy biến...",
                        fn_base,
                    )
                return "ADAPTIVE", adaptive_recs
        if progress_cb:
            progress_cb(
                f"Phát hiện định dạng Sổ Bị can ({len(raw_rows):,} dòng)...",
                "Đang bóc tách 12 cột chuẩn hóa..."
            )
        recs = parse_qlahs_rows(raw_rows, progress_cb, filename=fn_base)

    if fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
        for r in recs:
            normalize_case_stage_and_status(r, filename=fn_base)

    if not recs and raw_rows:
        adaptive_recs = parse_adaptive_rows(raw_rows, source_name=fn_base)
        if adaptive_recs:
            if progress_cb:
                progress_cb(
                    f"Đã đọc thích ứng {len(adaptive_recs):,} bản ghi từ cấu trúc bảng tùy biến...",
                    fn_base,
                )
            return "ADAPTIVE", adaptive_recs

    return fmt, recs



def parse_clipboard_data(clip_text, progress_cb=None):
    """Phân tích dữ liệu dán từ clipboard và tự động nhận diện định dạng."""
    if not clip_text:
        return "DEFENDANT", []
    lines = [l for l in clip_text.replace("\r\n", "\n").split("\n") if l.strip()]
    if not lines:
        return "DEFENDANT", []

    # Kiểm tra delimiter (tab hay comma)
    sample_first = lines[0]
    import csv, io
    if "\t" in sample_first:
        raw_rows = [l.split("\t") for l in lines]
    else:
        try:
            reader = csv.reader(io.StringIO(clip_text))
            raw_rows = [r for r in reader if r]
        except Exception:
            raw_rows = [l.split(",") for l in lines]

    fmt = detect_data_format(raw_rows)
    if fmt == "STANDARDIZED_CASE":
        if progress_cb:
            progress_cb(f"Nhận diện bảng Vụ án chuẩn hóa ({len(raw_rows):,} dòng)...", "Đang kế thừa đơn vị cập nhật mới nhất...")
        recs = parse_standardized_case_rows(raw_rows, progress_cb, filename="Clipboard")
        fmt = "CASE"
    elif fmt == "STANDARDIZED_TIN_BAO":
        if progress_cb:
            progress_cb(f"Nhận diện bảng Tin báo chuẩn hóa ({len(raw_rows):,} dòng)...", "Đang kế thừa đơn vị cập nhật mới nhất...")
        recs = parse_standardized_tin_bao_rows(raw_rows, progress_cb, filename="Clipboard")
        fmt = "TIN_BAO"
    elif fmt == "TIN_BAO":
        if progress_cb:
            progress_cb(f"Nhận diện định dạng Tin báo tội phạm ({len(raw_rows):,} dòng)...", "Đang bóc tách 35 cột...")
        recs = parse_qlahs_tin_bao_rows(raw_rows, progress_cb)
    elif fmt == "CASE_REPORT":
        if progress_cb:
            progress_cb(f"Nhận diện định dạng Báo cáo Hồ sơ vụ án ({len(raw_rows):,} dòng)...", "Đang bóc tách thông tin vụ án & thời hạn...")
        recs = parse_qlahs_case_report_rows(raw_rows, progress_cb, filename="Clipboard")
    elif fmt == "CASE":
        if progress_cb:
            progress_cb(f"Nhận diện định dạng Sổ Vụ án ({len(raw_rows):,} dòng)...", "Đang bóc tách cột chuẩn...")
        recs = parse_qlahs_case_rows(raw_rows, progress_cb, filename="Clipboard")
    else:
        if raw_rows and not _has_defendant_markers(raw_rows):
            adaptive_recs = parse_adaptive_rows(raw_rows, source_name="Clipboard")
            if adaptive_recs and any(any(k in r for k in FIELD_SYNONYMS) for r in adaptive_recs):
                if progress_cb:
                    progress_cb(
                        f"Đã đọc thích ứng {len(adaptive_recs):,} bản ghi từ clipboard...",
                        "Clipboard",
                    )
                return "ADAPTIVE", adaptive_recs
        if progress_cb:
            progress_cb(f"Nhận diện định dạng Sổ Bị can ({len(raw_rows):,} dòng)...", "Đang bóc tách 12 cột...")
        recs = parse_qlahs_rows(raw_rows, progress_cb, filename="Clipboard")

    if fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
        for r in recs:
            normalize_case_stage_and_status(r)

    if not recs and raw_rows:
        adaptive_recs = parse_adaptive_rows(raw_rows, source_name="Clipboard")
        if adaptive_recs:
            if progress_cb:
                progress_cb(
                    f"Đã đọc thích ứng {len(adaptive_recs):,} bản ghi từ clipboard...",
                    "Clipboard",
                )
            return "ADAPTIVE", adaptive_recs

    return fmt, recs



