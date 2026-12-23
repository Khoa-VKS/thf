#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import json
import os
import queue
import re
import sys
import threading
import time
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

from qlahs_app.config import CURRENT_CONFIG, PROVINCE_RULES

def parse_date_safely(val):
    """Chuyển đổi chuỗi ngày tháng hoặc đối tượng datetime sang date chuẩn an toàn."""
    if not val:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    val_s = str(val).replace("T", " ").strip()
    if not val_s:
        return None

    for fmt in (
        '%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M',
        '%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M',
        '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d.%m.%Y',
        '%d/%m/%y', '%Y/%m/%d'
    ):
        try:
            return datetime.strptime(val_s, fmt).date()
        except ValueError:
            pass

    m_dmy = re.search(r'\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\b', val_s)
    if m_dmy:
        d, m, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        try:
            return date(y, m, d)
        except ValueError:
            pass

    m_ymd = re.search(r'\b(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})\b', val_s)
    if m_ymd:
        y, m, d = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        try:
            return date(y, m, d)
        except ValueError:
            pass

    return None



def format_date_str(val):
    """Định dạng chuỗi ngày tháng sang chuẩn Việt Nam DD/MM/YYYY."""
    if not val:
        return ""
    d = parse_date_safely(val)
    if d:
        return d.strftime("%d/%m/%Y")
    return str(val).strip()

CQDT_PREFIXES = (
    "công an",
    "cơ quan",
    "cqcsđt",
    "cqđt",
    "cục điều tra",
    "viện kiểm sát",
    "bộ tư lệnh",
    "chi cục",
    "đồn biên phòng",
    "hải quan",
    "kiểm lâm",
)

COLUMNS_12 = [
    ("stt", "STT", 50),
    ("ma_vu_an", "Mã vụ án", 160),
    ("ten_vu_an", "Tên vụ án", 220),
    ("cqdt", "Cơ quan cảnh sát điều tra", 180),
    ("tinh_thanh", "Tỉnh/Thành", 130),
    ("giai_doan", "Giai đoạn", 95),
    ("ma_bi_can", "Mã bị can", 165),
    ("ten_bi_can", "Tên bị can", 145),
    ("ngay_sinh", "Ngày sinh", 95),
    ("so_cccd", "Số CCCD", 115),
    ("dieu_luat", "Điều luật", 220),
    ("trang_thai", "Trạng thái hồ sơ", 120),
]

# 26 Cột chuẩn hóa cho định dạng Sổ Vụ án / Sổ Thụ lý / Thời hiệu truy cứu TNHS
# Được phân nhóm khoa học: Vụ án -> Khởi tố -> Thụ lý VKS -> Tiến độ & Thời hiệu -> Bị can & Tội danh -> Phân công & Kết quả

# Danh sách lãnh đạo Viện và lãnh đạo Phòng theo phân công của VKSND TP.HCM
LANH_DAO_VIEN = [
    "Bùi Xuân Thái",
    "Võ Quang Huy",
]

LANH_DAO_PHONG_2 = [
    "Nguyễn Quỳnh Lan",
    "Đỗ Tất Minh Tuấn",
    "Đào Thị Hồng Vân",
    "Nguyễn Duy Thạch",
    "Trần Tấn Lập",
    "Nguyễn Quang Duyệt",
    "Cao Xuân Cường",
]



def is_procedural_status_text(text):
    """
    Kiểm tra xem một đoạn văn bản có phải là trạng thái tố tụng / trạng thái vụ án thay vì tên cán bộ.
    Giúp ngăn chặn tuyệt đối tình trạng hiểu lầm trạng thái vụ án thành Kiểm sát viên giải quyết.
    """
    if not text:
        return False
    t = str(text).lower().strip()
    
    # 1. Các tiền tố giai đoạn tố tụng
    if re.search(r'^(?:điều tra|truy tố|sơ thẩm|phúc thẩm|thi hành án|thụ lý|tiếp nhận)[\s.:\-_/]+', t):
        return True
        
    # 2. Các cụm từ nghiệp vụ về tiến độ, trạng thái giải quyết đặc trưng
    status_keywords = (
        "thqct", "thực hành quyền công tố", "kiểm sát điều tra", "kiểm sát xét xử",
        "chuyển để nhập", "nhập vụ án", "tách vụ án", "chuyển vụ án", "chuyển cơ quan khác",
        "chuyển giải quyết", "chờ giải quyết", "chờ nhập vahs", "chờ cấp trên", "chờ chuyển",
        "tạm đình chỉ", "đình chỉ vụ án", "đình chỉ điều tra", "phục hồi giải quyết",
        "lưu hành nội bộ", "phát hành văn bản", "chờ phát hành", "chưa phát hành", "đã phát hành",
        "biểu mẫu", "hồ sơ vụ án", "thời hạn giải quyết", "hết thời hiệu", "thụ lý mới",
        "đang giải quyết", "sau xét xử", "đã xét xử"
    )
    if any(kw in t for kw in status_keywords):
        return True
        
    # 3. Dạng gán số văn bản biểu mẫu (như ': 2', ': 10')
    if re.search(r':\s*\d+', t):
        return True

    return False



def is_form_status_text(text):
    """Kiểm tra văn bản trạng thái biểu mẫu (như 'Lưu hành nội bộ: 2', 'Đã phát hành văn bản: 1')."""
    if not text:
        return False
    t = str(text).lower().strip()
    return any(x in t for x in ("lưu hành nội bộ", "phát hành văn bản", "chờ phát hành", "chưa phát hành", "đã phát hành", "biểu mẫu"))



def clean_person_name(name):
    """
    Chuẩn hóa tên cán bộ/lãnh đạo:
    - Loại bỏ hoàn toàn các tiền tố chức danh: PVT, Phó Viện trưởng, LĐ Viện, TP, PTP, KSV, CV, Đ/c, Đc...
    - Loại bỏ các ký tự thừa (chấm, hai chấm, gạch ngang...).
    - Xử lý lặp từ ở cuối (ví dụ 'Bùi Xuân Thái Thái' -> 'Bùi Xuân Thái').
    - Chuẩn hóa về đúng họ tên đích danh chính thức nếu thuộc danh sách Lãnh đạo Viện / Lãnh đạo Phòng.
    - Tuyệt đối loại bỏ các chuỗi trạng thái tố tụng / biểu mẫu nếu bị lọt vào.
    """
    if not name:
        return ""
    if is_procedural_status_text(name) or is_form_status_text(name):
        return ""
    s = str(name).replace("\xa0", " ").strip()
    
    # Bóc tách triệt để các tiền tố chức danh (lặp lại xử lý tiền tố kép như 'Đ/c PVT.')
    pattern_prefix = r'^(?:đ\/c|đc|lđ\s*viện|lãnh\s*đạo\s*viện|pvt|phó\s*viện\s*trưởng|viện\s*trưởng|trưởng\s*phòng|phó\s*trưởng\s*phòng|lđ\s*phòng|tp|ptp|ksv|kiểm\s*sát\s*viên|cv|chuyên\s*viên)[\s.:\-_/]*'
    while re.search(pattern_prefix, s, re.I):
        s = re.sub(pattern_prefix, '', s, flags=re.I).strip()
    
    s = re.sub(r'^[.\-:\s,;]+', '', s)
    s = re.sub(r'[.\-:\s,;]+$', '', s)
    s = re.sub(r'\s+', ' ', s).strip()
    
    if not s or is_procedural_status_text(s) or is_form_status_text(s):
        return ""

    # Xử lý lặp từ cuối (ví dụ 'Bùi Xuân Thái Thái' -> 'Bùi Xuân Thái')
    words = s.split()
    if len(words) >= 3 and words[-1].lower() == words[-2].lower():
        words.pop()
        s = " ".join(words)

    # Khớp đích danh Lãnh đạo Viện (trả về tên chuẩn không kèm chức vụ)
    s_low = s.lower()
    for ldv in LANH_DAO_VIEN:
        if ldv.lower() in s_low or s_low in ldv.lower():
            return ldv

    # Khớp đích danh Lãnh đạo Phòng 2 (trả về tên chuẩn không kèm chức vụ)
    for ldp in LANH_DAO_PHONG_2:
        if ldp.lower() in s_low or s_low in ldp.lower():
            return ldp

    return s



def split_officers(raw_text, can_bo_thu_ly=""):
    """
    Phan tách chính xác cán bộ thành 4 cột nghiệp vụ độc lập:
    1. lanh_dao_vien: Lãnh đạo Viện phụ trách (chỉ họ và tên, đã xóa mọi tiền tố PVT...)
    2. lanh_dao_phong: Lãnh đạo Phòng phụ trách (chỉ họ và tên, đã xóa mọi tiền tố TP/PTP...)
    3. can_bo_giai_quyet: Kiểm sát viên giải quyết (đã loại bỏ tên LĐ Viện và LĐ Phòng)
    4. can_bo_thu_ly: Cán bộ thụ lý / Chuyên viên giúp việc
    """
    if not raw_text and not can_bo_thu_ly:
        return "", "", "", ""

    text = str(raw_text or "").replace("\xa0", " ").strip()
    clean_text = re.sub(r'[\(\)]', ' ', text)
    raw_parts = [p.strip() for p in re.split(r'[,;|\n]+', clean_text) if p.strip()]

    ld_vien_found = []
    ld_phong_found = []
    ksv_found = []
    cv_found = []

    for item in raw_parts:
        if not item or len(item) < 2:
            continue
        if is_procedural_status_text(item) or is_form_status_text(item):
            continue
        
        item_lower = item.lower()

        # 1. Nhận diện chức danh viết tắt rõ ràng cho Lãnh đạo Viện
        if re.search(r'^(?:pvt|phó\s*viện\s*trưởng|lđ\s*viện)[\s.:\-_/]*', item_lower):
            c_name = clean_person_name(item)
            if c_name and c_name not in ld_vien_found:
                ld_vien_found.append(c_name)
            continue

        # 2. Nhận diện chức danh viết tắt cho Lãnh đạo Phòng
        if re.search(r'^(?:tp|ptp|trưởng\s*phòng|phó\s*trưởng\s*phòng)[\s.:\-_/]*', item_lower):
            c_name = clean_person_name(item)
            if c_name and c_name not in ld_phong_found:
                ld_phong_found.append(c_name)
            continue

        # 3. Nhận diện Chuyên viên / Cán bộ thụ lý
        if re.search(r'^(?:cv|chuyên\s*viên)[\s.:\-_/]*', item_lower):
            c_name = clean_person_name(item)
            if c_name and c_name not in cv_found:
                cv_found.append(c_name)
            continue

        # 4. Nhận diện Kiểm sát viên có chức danh KSV
        if re.search(r'^(?:ksv|kiểm\s*sát\s*viên)[\s.:\-_/]*', item_lower):
            c_name = clean_person_name(item)
            if c_name and c_name not in ksv_found:
                ksv_found.append(c_name)
            continue

        # 5. So khớp đích danh theo danh sách Lãnh đạo Viện
        matched_ldv = False
        for ldv in LANH_DAO_VIEN:
            if ldv.lower() in item_lower:
                if ldv not in ld_vien_found:
                    ld_vien_found.append(ldv)
                matched_ldv = True
                break
        if matched_ldv:
            continue

        # 6. So khớp đích danh theo danh sách Lãnh đạo Phòng
        matched_ldp = False
        for ldp in LANH_DAO_PHONG_2:
            if ldp.lower() in item_lower:
                if ldp not in ld_phong_found:
                    ld_phong_found.append(ldp)
                matched_ldp = True
                break
        if matched_ldp:
            continue

        # 7. Còn lại là Kiểm sát viên / Cán bộ giải quyết (Chỉ lấy khi là tên người hợp lệ)
        clean_name = clean_person_name(item)
        if clean_name and clean_name not in ksv_found:
            ksv_found.append(clean_name)

    cb_tl_clean = []
    if can_bo_thu_ly:
        for p in re.split(r'[,;|\n]+', str(can_bo_thu_ly).replace("\xa0", " ")):
            if is_procedural_status_text(p) or is_form_status_text(p):
                continue
            c_tl = clean_person_name(p)
            if c_tl and c_tl not in cb_tl_clean:
                cb_tl_clean.append(c_tl)
    for cv in cv_found:
        if cv not in cb_tl_clean:
            cb_tl_clean.append(cv)

    return (
        "; ".join(ld_vien_found),
        "; ".join(ld_phong_found),
        "; ".join(ksv_found),
        "; ".join(cb_tl_clean)
    )



COLUMNS_CASE_29 = [
    # Nhóm 1: Vụ án & Đơn vị địa bàn
    ("stt", "STT", 50),
    ("nguon_du_lieu", "Nguồn dữ liệu đối chiếu", 170),
    ("ma_vu_an", "Mã vụ án", 190),
    ("ten_vu_an", "Tên vụ án / Nội dung / QĐ TĐC", 260),
    ("tinh_thanh", "Tỉnh / Thành phố", 135),

    # Nhóm 2: Quyết định Khởi tố
    ("so_qd_khoi_to", "Số QĐ khởi tố", 105),
    ("ngay_qd_khoi_to", "Ngày ra QĐ khởi tố", 120),
    ("don_vi_khoi_to", "Đơn vị ra QĐ khởi tố", 210),

    # Nhóm 3: Thụ lý Kiểm sát
    ("so_thu_ly", "Số thụ lý", 95),
    ("ngay_thu_ly", "Ngày thụ lý", 110),
    ("loai_thu_ly", "Loại thụ lý", 130),
    ("vks_thu_ly", "Đơn vị VKS thụ lý", 240),

    # Nhóm 4: Tiến độ & Thời hiệu TNHS
    ("ngay_tiep_nhan", "Ngày tiếp nhận hồ sơ", 125),
    ("thoi_han_giai_quyet", "Thời hạn giải quyết", 125),
    ("ngay_het_thoi_hieu", "Ngày hết thời hiệu TNHS", 145),
    ("so_ngay_con_lai", "Số ngày còn lại", 115),
    ("muc_do_khan_cap", "Mức độ khẩn cấp", 175),
    ("canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 180),

    # Nhóm 5: Bị can & Tội danh
    ("bi_can_dau_vu", "Bị can đầu vụ & CCCD", 200),
    ("tong_bi_can", "Tổng số bị can", 95),
    ("dieu_luat", "Thông tin tội danh / Điều luật", 250),
    ("loai_toi", "Phân loại tội", 130),

    # Nhóm 6: Phân công Lãnh đạo & Cán bộ nghiệp vụ (Tách riêng biệt)
    ("lanh_dao_vien", "Lãnh đạo Viện phụ trách", 180),
    ("lanh_dao_phong", "Lãnh đạo Phòng phụ trách", 210),
    ("can_bo_giai_quyet", "Kiểm sát viên giải quyết", 210),
    ("can_bo_thu_ly", "Cán bộ thụ lý / Chuyên viên", 170),

    # Nhóm 7: Tiến độ & Trạng thái tố tụng
    ("giai_doan", "Giai đoạn tố tụng", 115),
    ("trang_thai_vu_an", "Trạng thái vụ án", 150),
    ("trang_thai_bieu_mau", "Trạng thái biểu mẫu", 180),

    # Nhóm 8: Đơn vị VKS cập nhật mới nhất (Kế thừa từ rà soát thực tế)
    ("ten_don_vi_moi_nhat", "Tên đơn vị cập nhật mới nhất", 220),

    # Nhóm 9: Quyết định Tạm đình chỉ / Đình chỉ & Thời điểm xảy ra vụ án
    ("so_qd_tdc_dc", "Số QĐ TĐC / ĐC", 150),
    ("ngay_qd_tdc_dc", "Ngày QĐ TĐC / ĐC", 120),
    ("co_quan_qd_tdc_dc", "Cơ quan ra QĐ TĐC / ĐC", 220),
    ("thoi_diem_xay_ra", "Thời điểm xảy ra vụ án", 130),

    # Nhóm 10: Thông tin Cáo trạng & Chuyển Tòa
    ("so_cao_trang", "Số cáo trạng", 140),
    ("ngay_cao_trang", "Ngày ban hành cáo trạng", 130),
    ("don_vi_cao_trang", "Đơn vị ban hành cáo trạng", 210),
    ("ngay_chuyen_toa", "Ngày chuyển hồ sơ sang Tòa", 130),

    # Nhóm 11: Thống kê chi tiết bị can / bị cáo
    ("so_bi_can_da_phe_chuan", "Số bị can đã phê chuẩn", 115),
    ("so_bi_can_tam_dinh_chi", "Số bị can tạm đình chỉ", 115),
    ("so_bi_can_dinh_chi", "Số bị can đình chỉ", 110),
    ("so_bi_can_tam_giam", "Số bị can đang tạm giam", 115),
    ("so_bi_can_duoi_18", "Số bị can dưới 18 tuổi", 110),
    ("so_bi_can_phap_nhan", "Số bị can là pháp nhân", 110),
]
COLUMNS_CASE_30 = COLUMNS_CASE_29
COLUMNS_CASE_27 = COLUMNS_CASE_29
COLUMNS_CASE_26 = COLUMNS_CASE_29
COLUMNS_CASE_24 = COLUMNS_CASE_29

# 30 Cột chuẩn hóa toàn diện cho Danh sách Tin báo về tội phạm (QLAHS)
COLUMNS_TIN_BAO_35 = [
    # Nhóm 1: Nhận diện & Nguồn tin
    ("stt", "STT", 50),
    ("ma_tin_bao", "Mã tin báo", 160),
    ("loai_tin", "Loại tin", 100),
    ("nguon_tin", "Phân loại nguồn tin", 120),
    ("tinh_tiet_phuc_tap", "Phức tạp", 80),

    # Nhóm 2: Người báo tin & Đối tượng bị tố giác
    ("nguoi_bao_tin", "Người / CQ báo tin", 180),
    ("nguoi_bi_to_giac", "Người / Đối tượng bị tố giác", 180),
    ("cccd_nguoi_bao", "CCCD / Định danh", 130),
    ("sdt_nguoi_bao", "Số điện thoại", 110),
    ("dia_chi_nguoi_bao", "Địa chỉ người báo", 200),

    # Nhóm 3: Nội dung tin báo & Tội danh
    ("thoi_gian_dia_diem", "Thời gian & Địa điểm", 180),
    ("noi_dung_tin_bao", "Nội dung tóm tắt nguồn tin", 300),
    ("dieu_luat", "Thông tin điều luật / Tội danh", 240),
    ("chuong_toi", "Chương BLHS", 180),
    ("muc_do_nghiem_trong", "Mức độ tội", 140),

    # Nhóm 4: Tiếp nhận & Thụ lý Kiểm sát
    ("don_vi_tiep_nhan", "Đơn vị tiếp nhận ban đầu", 220),
    ("ngay_tiep_nhan_tin", "Ngày tiếp nhận tin", 120),
    ("ngay_cqdt_nhan", "Ngày CQĐT thụ lý", 120),
    ("dieu_tra_vien", "Điều tra viên (ĐTV)", 150),
    ("ngay_vks_nhan", "Ngày VKS tiếp nhận", 120),
    ("so_thu_ly", "Số thụ lý (Số TL)", 100),
    ("ngay_vks_thu_ly", "Ngày VKS thụ lý", 120),
    ("vks_thu_ly", "Đơn vị VKS thụ lý", 200),

    # Nhóm 5: Cán bộ Kiểm sát thụ lý
    ("ksv_chinh", "Kiểm sát viên thụ lý chính", 180),
    ("ksv_phoi_hop", "KSV phối hợp / giúp việc", 160),
    ("don_vi_giai_quyet", "Đơn vị giải quyết", 180),

    # Nhóm 6: Thời hạn & Tiến độ giải quyết
    ("thoi_han_tu_ngay", "Thời hạn từ ngày", 110),
    ("thoi_han_den_ngay", "Thời hạn đến ngày", 110),
    ("so_ngay_con_lai", "Số ngày còn lại", 110),
    ("muc_do_khan_cap", "Cảnh báo tiến độ / Thời hạn", 180),
    ("ket_qua_giai_quyet", "Tình trạng / Kết quả giải quyết", 150),

    # Nhóm 7: Tạm đình chỉ & Thời hiệu truy cứu TNHS (Đặc biệt chú ý)
    ("ngay_tam_dinh_chi", "Ngày tạm đình chỉ", 110),
    ("ly_do_tam_dinh_chi", "Lý do tạm đình chỉ", 180),
    ("ngay_het_thoi_hieu", "Ngày hết thời hiệu truy cứu", 130),
    ("so_ngay_con_lai_thoi_hieu", "Số ngày còn lại thời hiệu", 130),
    ("canh_bao_thoi_hieu", "Cảnh báo thời hiệu / Khẩn cấp", 180),
    ("canh_bao_chi_tiet_thoi_hieu", "Cảnh báo chi tiết thời hiệu", 180),
    ("ghi_chu", "Ghi chú", 160),
]
COLUMNS_TIN_BAO_30 = COLUMNS_TIN_BAO_35
COLUMNS_TIN_BAO_RECONCILE_36 = [
    ("stt", "STT", 50),
    ("nguon_du_lieu", "Nguồn dữ liệu đối chiếu", 240),
] + [col for col in COLUMNS_TIN_BAO_35 if col[0] != "stt"]



# Pre-compile các mẫu nhận dạng 63 Tỉnh/Thành phố để tối ưu tốc độ x100 lần khi xử lý dữ liệu nặng
COMPILED_PROVINCE_RULES = []
for _pname, _patterns in PROVINCE_RULES:
    _escaped = [r"(?:\b|[\s,.\-_/])" + re.escape(p) + r"(?:\b|[\s,.\-_/]|$)" for p in _patterns]
    COMPILED_PROVINCE_RULES.append((_pname, re.compile("|".join(_escaped), flags=re.IGNORECASE)))

RE_FALLBACK_PROV = re.compile(r"(?:tỉnh|thành\s*phố|tp\.?|tx\.?)\s+([A-ZÀ-Ỹa-zà-ỹ\s]+?)(?:,|-|\.|$)", flags=re.IGNORECASE)
RE_GIAI_DOAN_START = re.compile(r"^giai\s*đoạn\s*:", flags=re.IGNORECASE)
RE_GIAI_DOAN_VAL = re.compile(r"^giai\s*đoạn\s*:\s*(.*)$", flags=re.IGNORECASE)
RE_NGAY_SINH = re.compile(r"^(?:ngày\s*sinh|năm\s*sinh|ns)\s*:\s*(.*)$", flags=re.IGNORECASE)
RE_CCCD = re.compile(r"^(?:cccd|số\s*cccd|cmnd|số\s*cmnd|đdcn|căn\s*cước[^:]*)\s*:\s*(.*)$", flags=re.IGNORECASE)



def detect_province(cqdt_text, fallback_text=""):
    """Đọc và nhận dạng Tỉnh/Thành phố từ chuỗi Cơ quan cảnh sát điều tra (Tối ưu tiền biên dịch)."""
    if not cqdt_text and not fallback_text:
        return "Chưa xác định"

    target = (str(cqdt_text or "") + " " + str(fallback_text or "")).lower()

    for prov_name, pattern_re in COMPILED_PROVINCE_RULES:
        if pattern_re.search(target):
            return prov_name

    # Dự phòng: Bắt các cụm từ "tỉnh X", "thành phố Y", "tp Z"
    m_tinh = RE_FALLBACK_PROV.search(target)
    if m_tinh:
        cand = m_tinh.group(1).strip().title()
        if len(cand) >= 2 and cand.lower() not in ("công an", "cảnh sát", "điều tra", "hồ sơ"):
            return cand

    return "Khác / Chưa rõ"



def clean_lines(cell_values):
    lines = []
    for val in cell_values:
        if val is None:
            continue
        for sub in str(val).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
            s = sub.strip()
            if s and not s.startswith('="'):
                lines.append(s)
            elif s.startswith('="') and s.endswith('"'):
                lines.append(s[2:-1].strip())
    return lines



def extract_officers_from_text(text):
    """Trích xuất KSV, PVT, CV từ chuỗi văn bản tên vụ án (vd: (PVT Tùng, KSV Đông))."""
    if not text:
        return ""
    m = re.search(r'\(([^)]*(?:ksv|pvt|cv|tp|ptp)[^)]*)\)', text, re.IGNORECASE)
    if m:
        parts = re.split(r'[,;|\-]', m.group(1).strip())
        return "; ".join(p.strip() for p in parts if p.strip())
    return ""


def clean_vks_unit_name(u):
    """Rút gọn và chuẩn hóa tên đơn vị VKS cho báo cáo và bảng tổng hợp:
    - Phòng THQCT, KSĐT, KSXXST án trật tự xã hội (P2) -> Phòng 2 - VKSND TP.HCM
    - Phòng Công tố và Kiểm sát điều tra, Kiểm sát xét xử sơ thẩm án trật tự xã hội (Phòng 2) -> Phòng 2 - VKSND TP.HCM
    - Viện Kiểm sát nhân dân Khu vực 4 - Hồ Chí Minh -> VKSND Khu vực 4
    """
    if not u:
        return "Chưa rõ đơn vị VKS"
    u_str = str(u).replace("\\", "/").strip()
    parts = [p.strip() for p in u_str.split("/") if p.strip()]
    first = parts[0] if parts else u_str
    u_low = u_str.lower()

    # 0. Kiểm tra từ điển viết tắt tùy biến theo cấu hình người dùng (Settings)
    custom_map = CURRENT_CONFIG.get("unit_aliases", {}) if "CURRENT_CONFIG" in globals() else {}
    for alias_key, target_name in custom_map.items():
        if alias_key.lower() == first.lower() or alias_key.lower() == u_low:
            return target_name
        if f"({alias_key.lower()})" in u_low:
            return target_name
        if re.search(r'\b' + re.escape(alias_key.lower()) + r'\b', u_low):
            return target_name

    # 1. Nhận diện các Phòng nghiệp vụ VKSND TP.HCM
    # 1.1. Có ký hiệu viết tắt trong ngoặc: (P2), (P.2), (P 2), (Phòng 2), (Phòng. 2)
    m_p_paren = re.search(r'\((?:phòng|p)\.?\s*(\d+)\)', u_str, re.IGNORECASE)
    if m_p_paren:
        return f"Phòng {int(m_p_paren.group(1))} - VKSND TP.HCM"

    # 1.2. Nhận diện theo tên chuyên môn đặc thù của các Phòng VKSND TP.HCM
    if "trật tự xã hội" in u_low and any(k in u_low for k in ["phòng", "thqct", "công tố", "ksđt", "ksxxst", "p2", "vks"]):
        return "Phòng 2 - VKSND TP.HCM"
    if ("an ninh" in u_low or "ma túy" in u_low) and any(k in u_low for k in ["phòng", "thqct", "công tố", "ksđt", "ksxxst", "p1", "vks"]):
        return "Phòng 1 - VKSND TP.HCM"
    if ("kinh tế" in u_low or "tham nhũng" in u_low or "chức vụ" in u_low) and any(k in u_low for k in ["phòng", "thqct", "công tố", "ksđt", "ksxxst", "p3", "vks"]):
        return "Phòng 3 - VKSND TP.HCM"

    # 1.3. Nhận diện dạng Phòng X hoặc PX khi có thông tin VKS / TP.HCM
    m_phong_chu = re.search(r'\b(?:phòng|p)\.?\s*(\d+)\b', first, re.IGNORECASE)
    if m_phong_chu and any(k in u_low for k in ["hồ chí minh", "thành phố", "vks", "kiểm sát", "thqct"]):
        return f"Phòng {int(m_phong_chu.group(1))} - VKSND TP.HCM"

    # 1.4. Đã là Phòng X - VKSND TP.HCM chuẩn
    m_std = re.search(r'phòng\s*(\d+)\s*-\s*vksnd\s*(?:tp\.?\s*hcm|thành\s*phố\s*hồ\s*chí\s*minh)', u_low)
    if m_std:
        return f"Phòng {int(m_std.group(1))} - VKSND TP.HCM"

    # 1.5. Nhận diện dạng Phòng X hoặc PX đơn lẻ (ví dụ: PHÒNG 2, PHÒNG 7, PHÒNG 3)
    m_p_solo = re.search(r'^(?:phòng|p)\.?\s*([1-9]|1[0-5])$', u_str.strip(), re.IGNORECASE)
    if m_p_solo:
        return f"Phòng {int(m_p_solo.group(1))} - VKSND TP.HCM"

    # 2. Rút gọn tên VKS Khu vực
    m_kv = re.search(r'Khu\s*vực\s*0*([1-9]|1[0-9])\b', u_str, re.IGNORECASE)
    if m_kv:
        return f"VKSND Khu vực {int(m_kv.group(1))}"

    # 3. Rút gọn tên VKS cấp Quận/Huyện cũ
    m_qh = re.search(r'VKSND\s+(Quận|Huyện|Thành phố|TX)\s+([^/-]+)', first, re.IGNORECASE)
    if m_qh:
        return f"VKSND {m_qh.group(1)} {m_qh.group(2).strip()}"

    if "viện kiểm sát nhân dân thành phố hồ chí minh" in u_low or "vksnd thành phố hồ chí minh" in u_low or "vksnd tp.hcm" in u_low:
        return "VKSND Thành phố Hồ Chí Minh"

    if any(first.lower().endswith(ext) for ext in [".xlsx", ".xls", ".csv"]):
        return "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)"

    return first



def extract_unit_from_source(source_text):
    """
    Trích xuất chính xác tên đơn vị VKS thụ lý từ tên file hoặc nguồn dữ liệu đối chiếu.
    Ví dụ:
    - 'KHU VỰC 6.ĐT.xlsx' -> 'VKSND Khu vực 6'
    - 'KHU VỰC 16.TT.xlsx' -> 'VKSND Khu vực 16'
    - 'Khu vực 1.ST.xlsx' -> 'VKSND Khu vực 1'
    - 'KV04_DT.xlsx' -> 'VKSND Khu vực 4'
    - 'Phòng 2.xlsx', 'P2.xlsx' -> 'Phòng 2 - VKSND TP.HCM'
    """
    if not source_text:
        return None
    s = str(source_text).strip()
    s_low = s.lower()

    # 0. Kiểm tra cấu hình unit_aliases từ người dùng (Settings)
    custom_map = CURRENT_CONFIG.get("unit_aliases", {}) if "CURRENT_CONFIG" in globals() else {}
    for alias_key, target_name in custom_map.items():
        if alias_key.lower() in s_low:
            return target_name

    # 1. Tìm mẫu Khu vực (1 đến 19)
    # Hỗ trợ: 'khu vực 6', 'khu vuc 6', 'khuvuc 6', 'kv6', 'kv 6', 'kv06', 'k.v 6', 'k.vực 6'
    m_kv = re.search(r'(?:khu[_\s\-]*(?:v[ưựuứừửữ]c|vuc)?|kv|k\.v)[_\s\-]*0*([1-9]|1[0-9])(?!\d)', s_low, re.IGNORECASE)
    if m_kv:
        kv_num = int(m_kv.group(1))
        if 1 <= kv_num <= 19:
            return f"VKSND Khu vực {kv_num}"

    # 2. Tìm mẫu Phòng ban VKSND TP.HCM
    if any(k in s_low for k in ["phòng 2", "phong_2", "phong 2", "p2", "p.2", "trật tự xã hội", "trat_tu_xa_hoi", "ttxh"]):
        return "Phòng 2 - VKSND TP.HCM"
    if any(k in s_low for k in ["phòng 1", "phong_1", "phong 1", "p1", "p.1", "an ninh", "ma túy", "an_ninh", "ma_tuy"]):
        return "Phòng 1 - VKSND TP.HCM"
    if any(k in s_low for k in ["phòng 3", "phong_3", "phong 3", "p3", "p.3", "kinh tế", "tham nhũng", "kinh_te", "tham_nhung"]):
        return "Phòng 3 - VKSND TP.HCM"
    m_p = re.search(r'(?:phòng|phong|p)[_\s\-]*0*([1-9]|1[0-9])(?!\d)', s_low, re.IGNORECASE)
    if m_p:
        p_num = int(m_p.group(1))
        return f"Phòng {p_num} - VKSND TP.HCM"

    # 3. Tìm các quận huyện cũ TP.HCM nếu có trong tên file
    for q_num in range(1, 13):
        if re.search(rf'\bqu[ậa]n[_\s\-]*0*{q_num}\b', s_low, re.I):
            return f"VKSND Quận {q_num}"

    return None



def detect_file_unit(filename, raw_rows):
    """Xác định đơn vị VKS phụ trách tệp dữ liệu dựa vào tên file và các mã mới trong file."""
    if filename:
        u_src = extract_unit_from_source(filename)
        if u_src:
            return u_src

    # Quét các mã mới có trong file để tìm đơn vị chủ đạo (chỉ khi 100% đồng nhất từ một đơn vị)
    kv_counts = {}
    tp_count = 0
    for row in raw_rows:
        row_str = " ".join(str(c or "") for c in row)
        for m in re.finditer(r'VA_E01\.59[._]0*([1-9]|1[0-9])_(\d{4})_(\d+)', row_str, re.I):
            kv = int(m.group(1))
            kv_counts[kv] = kv_counts.get(kv, 0) + 1
        for m in re.finditer(r'VA_E01\.59_(\d{4})_(\d+)', row_str, re.I):
            tp_count += 1

    if kv_counts and len(kv_counts) == 1 and tp_count == 0 and list(kv_counts.values())[0] >= 3:
        top_kv = list(kv_counts.keys())[0]
        return f"VKSND Khu vực {top_kv}"
    if tp_count >= 3 and not kv_counts:
        return "VKSND Thành phố Hồ Chí Minh"
    return None



def parse_case_code_unit(case_code, file_context_unit=None):
    """
    Phân tích mã vụ án theo cấu trúc chuẩn QLAHS:
    1. Mã mới có dấu gạch dưới _:
       - Cấp Thành phố (các phòng nghiệp vụ):
         VA_E01.59_YYMM_STT (ví dụ VA_E01.59_2610_0158) -> Không có cụm mã khu vực 3 chữ số
         -> Trả về ("TP. Hồ Chí Minh", "VKSND Thành phố Hồ Chí Minh")
       - Cấp Khu vực (Khu vực 1 -> 19):
         VA_E01.59_XXX_YYMM_STT hoặc VA_E01.59.XXX_YYMM_STT (XXX: 001 -> 019)
         -> Trả về ("TP. Hồ Chí Minh", f"VKSND Khu vực {int(XXX)}")
    2. Mã cũ (dùng dấu chấm ., hoặc không có định dạng mã mới):
       - Tuyệt đối không suy đoán số lung tung từ trong mã cũ!
       - Ưu tiên số 1: Lấy trực tiếp theo file_context_unit (tên file hoặc nguồn đối chiếu) nếu có.
       - Nếu không có file_context_unit, mới để 'Chưa xác định đơn vị (Mã cũ QLAHS)'.
    """
    if not case_code:
        return "TP. Hồ Chí Minh", clean_vks_unit_name(file_context_unit) if file_context_unit else "Chưa xác định đơn vị"

    code = str(case_code).strip()

    # 1.1. Mã mới VKS Khu vực
    m_kv = re.search(r'VA_E01\.59[._]0*([1-9]|1[0-9])_(\d{4})_(\d+)', code, re.I)
    if m_kv:
        kv_num = int(m_kv.group(1))
        if 1 <= kv_num <= 19:
            return "TP. Hồ Chí Minh", f"VKSND Khu vực {kv_num}"

    # 1.2. Mã mới VKS Thành phố (các phòng nghiệp vụ)
    # Cấp Thành phố chia theo từng Phòng nghiệp vụ (Phòng 2, 3, 7...); nếu chưa rõ Phòng thì đánh dấu chưa xác định để tra cứu/bù đắp
    m_tp = re.search(r'VA_E01\.59_(\d{4})_(\d+)', code, re.I)
    if m_tp:
        if file_context_unit and ("phòng" in file_context_unit.lower() or re.search(r'\bp\d+\b', file_context_unit.lower())):
            return "TP. Hồ Chí Minh", clean_vks_unit_name(file_context_unit)
        return "TP. Hồ Chí Minh", "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)"

    # 2. Mã cũ (tất cả các mã khác: VA_010..., VA_E01.59.XX...):
    # Lấy luôn tên đơn vị từ nguồn đối chiếu / tên file nếu có!
    if file_context_unit:
        return "TP. Hồ Chí Minh", clean_vks_unit_name(file_context_unit)
    return "TP. Hồ Chí Minh", "Chưa xác định đơn vị (Mã cũ QLAHS)"



def parse_tin_bao_code_unit(tb_code, file_context_unit=None):
    """
    Tự động giải mã đơn vị VKS thụ lý trực tiếp từ mã Tin báo tội phạm:
    1. Mã mới (có tiền tố TB_ hoặc TB- phía trước):
       - TB_E01.59.015_... -> VKSND Khu vực 15
       - TB_E01.59_... -> VKSND Thành phố Hồ Chí Minh (hoặc file_context_unit)
    2. Mã cũ (KHÔNG có TB_ phía trước, ví dụ: E01.59.32 - ..., 010203 - ...):
       - Do không có quy luật cố định, nếu không có nguồn đối chiếu / file_context_unit
         thì để 'Chưa xác định đơn vị (Mã cũ QLAHS)'.
    """
    valid_context = None
    if file_context_unit:
        u_cand = clean_vks_unit_name(file_context_unit)
        u_cand_low = u_cand.lower() if u_cand else ""
        is_generic_tp = u_cand_low in (
            "vksnd thành phố hồ chí minh",
            "viện kiểm sát nhân dân thành phố hồ chí minh",
            "vksnd tp.hcm",
            "vksnd tphcm",
            "tp. hồ chí minh",
            "tp.hcm",
        )
        if (
            u_cand
            and not is_generic_tp
            and "chưa" not in u_cand_low
            and not any(u_cand_low.endswith(ext) for ext in [".xlsx", ".xls", ".csv"])
        ):
            valid_context = u_cand

    if not tb_code:
        return valid_context or "Chưa xác định đơn vị (Mã cũ QLAHS)"

    code = str(tb_code).strip()
    is_new_tb_code = code.upper().startswith("TB_") or code.upper().startswith("TB-")

    if is_new_tb_code:
        # 1. Mã mới: Có quy luật xác định đơn vị chuẩn
        m_kv = re.search(r'TB[_\-]E01\.59[._]0*([1-9]|1[0-9])(?=[._\s\-]|\b)', code, re.I)
        if m_kv:
            kv_num = int(m_kv.group(1))
            if 1 <= kv_num <= 19:
                return f"VKSND Khu vực {kv_num}"
        # Cấp Thành phố (chỉ nhận nếu có tên Phòng/Khu vực cụ thể; chưa rõ Phòng thì đánh dấu chưa xác định)
        if re.search(r'TB[_\-]E01\.59', code, re.I):
            return valid_context or "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)"
        return valid_context or "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)"

    # 2. Mã cũ (KHÔNG có TB_ phía trước):
    # Không có quy luật suy đoán -> Nếu có nguồn đơn vị từ file thì lấy, ngược lại để Chưa xác định đơn vị (Mã cũ QLAHS)
    return valid_context or "Chưa xác định đơn vị (Mã cũ QLAHS)"



def detect_district_from_case_code(case_code, default_unit=None):
    """Alias tương thích ngược."""
    return parse_case_code_unit(case_code, default_unit)



def detect_procedural_stage(status_text="", filename="", loai_thu_ly="", current_stage=""):
    """
    Tự động nhận diện và phân loại chính xác tuyệt đối Giai đoạn tố tụng của vụ án hình sự:
    - Sơ thẩm (Xét xử sơ thẩm)
    - Truy tố
    - Điều tra (Khởi tố - Điều tra)
    - Phúc thẩm (Xét xử phúc thẩm)
    - Thi hành án
    - GĐT/TT (Giám đốc thẩm / Tái thẩm)
    - Tin báo (Giai đoạn tiền khởi tố)

    Quy tắc xét theo thứ tự ưu tiên chặt chẽ:
    1. Tiền tố có dấu hai chấm ':' trong Trạng thái vụ án (Chuẩn tuyệt đối từ QLAHS)
    2. Từ khóa đặc thù trong Trạng thái vụ án
    3. Từ khóa trong Loại thụ lý
    4. Ký hiệu phân loại giai đoạn trong Tên file (ví dụ: .ĐT., .TT., .ST., .PT., .THA.)
    5. Giữ lại giá trị giai đoạn hiện tại nếu đã hợp lệ
    6. Mặc định 'Điều tra' cho hồ sơ vụ án nếu chưa đủ thông tin
    """
    st_low = str(status_text or "").strip().lower()
    fn_low = str(filename or "").strip().lower()
    lt_low = str(loai_thu_ly or "").strip().lower()
    cur_low = str(current_stage or "").strip().lower()

    # 1. Kiểm tra tiền tố có dấu hai chấm ':' trong Trạng thái vụ án (Chuẩn tuyệt đối QLAHS)
    if ":" in st_low:
        prefix = st_low.split(":", 1)[0].strip()
        if any(k in prefix for k in ("sơ thẩm", "st", "xét xử sơ thẩm", "toà án sơ thẩm")):
            return "Sơ thẩm"
        if any(k in prefix for k in ("truy tố", "tt", "giai đoạn truy tố")):
            return "Truy tố"
        if any(k in prefix for k in ("điều tra", "đt", "dt", "ksđt", "kiểm sát điều tra")):
            return "Điều tra"
        if any(k in prefix for k in ("phúc thẩm", "pt", "xét xử phúc thẩm")):
            return "Phúc thẩm"
        if any(k in prefix for k in ("thi hành án", "tha")):
            return "Thi hành án"
        if any(k in prefix for k in ("giám đốc thẩm", "tái thẩm", "gđt", "tt")):
            return "GĐT/TT"
        if any(k in prefix for k in ("tin báo", "tố giác", "tiền khởi tố")):
            return "Tin báo"

    # 2. Kiểm tra từ khóa trong Trạng thái vụ án (khi không có dấu hai chấm)
    if any(k in st_low for k in ("sơ thẩm", "sau xét xử", "tuyên án", "hội đồng xét xử", "chuẩn bị xét xử sơ thẩm")):
        return "Sơ thẩm"
    if any(k in st_low for k in ("truy tố", "cáo trạng", "qđ truy tố", "quyết định truy tố")):
        return "Truy tố"
    if any(k in st_low for k in ("điều tra", "ksđt", "kiểm sát điều tra", "kết luận điều tra", "thqct và kiểm sát điều tra", "phục hồi điều tra")):
        return "Điều tra"
    if any(k in st_low for k in ("phúc thẩm", "kháng cáo", "kháng nghị", "y án", "hủy án", "sửa án")):
        return "Phúc thẩm"
    if any(k in st_low for k in ("thi hành án", "ủy thác thi hành án")):
        return "Thi hành án"

    # 3. Kiểm tra từ Loại thụ lý
    if "sơ thẩm" in lt_low or "xét xử sơ thẩm" in lt_low:
        return "Sơ thẩm"
    if "truy tố" in lt_low:
        return "Truy tố"
    if "điều tra" in lt_low or "ksđt" in lt_low:
        return "Điều tra"
    if "phúc thẩm" in lt_low or "xét xử phúc thẩm" in lt_low:
        return "Phúc thẩm"

    # 4. Kiểm tra ký hiệu giai đoạn từ Tên file (Đặc thù phân khu vực của VKS: KHU VỰC 6.ĐT.xlsx, KHU VỰC 7.TT.xlsx, KHU VỰC 19.ST.xlsx...)
    if re.search(r'[\._\-\s](st|so[\s_]*tham)[\._\-\s]', fn_low) or fn_low.endswith('.st.xlsx') or fn_low.endswith('.st.xls'):
        return "Sơ thẩm"
    if re.search(r'[\._\-\s](tt|truy[\s_]*to)[\._\-\s]', fn_low) or fn_low.endswith('.tt.xlsx') or fn_low.endswith('.tt.xls'):
        return "Truy tố"
    if re.search(r'[\._\-\s](đt|dt|dieu[\s_]*tra)[\._\-\s]', fn_low) or fn_low.endswith('.dt.xlsx') or fn_low.endswith('.đt.xlsx'):
        return "Điều tra"
    if re.search(r'[\._\-\s](pt|phuc[\s_]*tham)[\._\-\s]', fn_low):
        return "Phúc thẩm"
    if re.search(r'[\._\-\s](tha|thi[\s_]*hanh[\s_]*an)[\._\-\s]', fn_low):
        return "Thi hành án"

    # 5. Giữ lại giá trị giai đoạn hiện tại nếu đã hợp lệ
    for valid_s in ("Sơ thẩm", "Truy tố", "Điều tra", "Phúc thẩm", "Thi hành án", "GĐT/TT", "Tin báo"):
        if valid_s.lower() == cur_low:
            return valid_s

    return "Điều tra"



def _get_warning_thresholds():
    """Return configured (urgent_days, very_urgent_days, warning_days) thresholds."""
    thresholds = CURRENT_CONFIG.get("warning_thresholds", {}) or {}
    return (
        int(thresholds["urgent_days"]) if thresholds.get("urgent_days") is not None else 30,
        int(thresholds["very_urgent_days"]) if thresholds.get("very_urgent_days") is not None else 60,
        int(thresholds["warning_days"]) if thresholds.get("warning_days") is not None else 90,
    )


def update_case_urgency_and_statute(rec, filename="", today_date=None):
    """
    Tính toán và đồng bộ Số ngày còn lại (so_ngay_con_lai), Cảnh báo tiến độ / Khẩn cấp (muc_do_khan_cap),
    và Cảnh báo chi tiết (canh_bao_thoi_hieu) dựa trên Ngày hết thời hiệu và các cảnh báo nguồn.
    Quy tắc nghiệp vụ:
    - Nếu có ngày hết thời hiệu truy cứu TNHS: tính số ngày còn lại so với ngày hiện tại (today).
      + days_left < 0: 'Đã quá X ngày' -> '⚠️ Đã hết thời hiệu truy cứu TNHS (Quá X ngày)'
      + days_left == 0: 'Hôm nay hết hạn' -> '🔴 Hết thời hiệu hôm nay (0 ngày)'
      + 1 <= days_left <= 7: 'Còn X ngày' -> '🔴 Sắp hết thời hiệu truy cứu TNHS (Còn X ngày)'
      + 8 <= days_left <= 15: 'Còn X ngày' -> '🟠 Sắp hết thời hiệu truy cứu TNHS (Còn X ngày)'
      + 16 <= days_left <= 30: 'Còn X ngày' -> '🟡 Sắp hết thời hiệu truy cứu TNHS (Còn X ngày)'
      + days_left > 30: 'Còn X ngày' -> '🟢 Trong thời hiệu truy cứu TNHS (Còn X ngày)'
    - Nếu không có ngày cụ thể nhưng văn bản có cảnh báo:
      + 'hết thời hiệu' / 'đã hết': '⚠️ Đã hết thời hiệu truy cứu TNHS'
      + 'sắp hết': '🔴 Sắp hết thời hiệu truy cứu TNHS'
      + 'quá hạn': '⚠️ Quá hạn giải quyết'
    Trả về True nếu vụ án thuộc diện cảnh báo thời hiệu / quá hạn (để không bị trạng thái tạm đình chỉ ghi đè).
    """
    if today_date is None:
        today_date = date.today()

    th_val = str(rec.get("ngay_het_thoi_hieu") or "").strip()
    d_het_thoi_hieu = parse_date_safely(th_val)

    cb_raw = str(rec.get("canh_bao_thoi_hieu") or rec.get("canh_bao_qua_han") or "").strip()
    fn_low = str(filename or rec.get("nguon_du_lieu") or "").lower()

    # 1. Trường hợp có Ngày hết thời hiệu truy cứu TNHS cụ thể -> Tính toán số ngày còn lại
    if d_het_thoi_hieu:
        urgent_days, very_urgent_days, warning_days = _get_warning_thresholds()
        days_left = (d_het_thoi_hieu - today_date).days
        if days_left < 0:
            qua_ngay = -days_left
            rec["so_ngay_con_lai"] = f"Đã quá {qua_ngay} ngày"
            rec["muc_do_khan_cap"] = f"⚠️ Đã hết thời hiệu truy cứu TNHS (Quá {qua_ngay} ngày)"
            rec["canh_bao_thoi_hieu"] = f"Đã hết thời hiệu truy cứu TNHS (Quá {qua_ngay} ngày)"
        elif days_left == 0:
            rec["so_ngay_con_lai"] = "Hôm nay hết hạn"
            rec["muc_do_khan_cap"] = "🔴 Hết thời hiệu hôm nay (0 ngày)"
            rec["canh_bao_thoi_hieu"] = "Hết thời hiệu hôm nay (0 ngày)"
        elif days_left <= urgent_days:
            rec["so_ngay_con_lai"] = f"Còn {days_left} ngày"
            rec["muc_do_khan_cap"] = f"🔴 Sắp hết thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
            rec["canh_bao_thoi_hieu"] = f"Sắp hết thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
        elif days_left <= very_urgent_days:
            rec["so_ngay_con_lai"] = f"Còn {days_left} ngày"
            rec["muc_do_khan_cap"] = f"🟠 Sắp hết thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
            rec["canh_bao_thoi_hieu"] = f"Sắp hết thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
        elif days_left <= warning_days:
            rec["so_ngay_con_lai"] = f"Còn {days_left} ngày"
            rec["muc_do_khan_cap"] = f"🟡 Sắp hết thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
            rec["canh_bao_thoi_hieu"] = f"Sắp hết thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
        else:
            rec["so_ngay_con_lai"] = f"Còn {days_left} ngày"
            rec["muc_do_khan_cap"] = f"🟢 Trong thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
            rec["canh_bao_thoi_hieu"] = f"Trong thời hiệu truy cứu TNHS (Còn {days_left} ngày)"
        return True

    # 2. Không có ngày cụ thể, nhưng có văn bản cảnh báo thời hiệu / quá hạn từ nội dung vụ án hoặc tên file
    cb_low = cb_raw.lower()
    has_cb = any(x in cb_low for x in ("hết thời hiệu", "đã hết", "sắp hết", "quá hạn", "quá thời hiệu"))
    has_fn_cb = ("sắp hết thời hiệu" in fn_low or "hết thời hiệu" in fn_low)

    if has_cb or has_fn_cb:
        if "đã hết" in cb_low or ("hết thời hiệu" in cb_low and "sắp" not in cb_low) or ("hết thời hiệu" in fn_low and "sắp" not in fn_low):
            rec["so_ngay_con_lai"] = rec.get("so_ngay_con_lai") or "Đã hết thời hiệu"
            rec["muc_do_khan_cap"] = "⚠️ Đã hết thời hiệu truy cứu TNHS"
            rec["canh_bao_thoi_hieu"] = cb_raw if cb_raw and "tạm đình chỉ" not in cb_low else "Đã hết thời hiệu truy cứu TNHS"
            return True
        elif "sắp hết" in cb_low or "sắp hết" in fn_low:
            rec["so_ngay_con_lai"] = rec.get("so_ngay_con_lai") or "Sắp hết thời hiệu"
            rec["muc_do_khan_cap"] = "🔴 Sắp hết thời hiệu truy cứu TNHS"
            rec["canh_bao_thoi_hieu"] = cb_raw if cb_raw and "tạm đình chỉ" not in cb_low else "Sắp hết thời hiệu truy cứu TNHS"
            return True
        elif "quá hạn" in cb_low:
            rec["so_ngay_con_lai"] = rec.get("so_ngay_con_lai") or "Quá hạn"
            rec["muc_do_khan_cap"] = cb_raw if cb_raw.startswith("⚠️") else f"⚠️ {cb_raw}"
            rec["canh_bao_thoi_hieu"] = cb_raw
            return True

    return False



def normalize_tin_bao_status(rec):
    """
    Chuẩn hóa trạng thái và cảnh báo tiến độ cho nguồn tin báo, tố giác tội phạm:
    Theo Điều 148 BLTTHS 2015, giai đoạn này là tiền khởi tố, do đó:
    - Khi tạm đình chỉ -> '⏸️ Tạm đình chỉ giải quyết' (hoặc 'Tạm đình chỉ giải quyết nguồn tin'),
      TUYỆT ĐỐI KHÔNG dùng 'Tạm đình chỉ vụ án' vì chưa hề có quyết định khởi tố vụ án.
    - Cảnh báo thời hiệu truy cứu TNHS theo Đ.230 BLTTHS & Đ.27 BLHS.
    """
    if not rec:
        return

    today_date = date.today()
    kq_raw = str(rec.get("ket_qua_giai_quyet") or "").strip()
    th_raw = rec.get("ngay_het_thoi_hieu")
    d_th = parse_date_safely(th_raw)

    # Loại bỏ triệt để từ 'vụ án' nếu lọt vào trạng thái tin báo
    if "tạm đình chỉ vụ án" in kq_raw.lower():
        kq_raw = re.sub(r'tạm\s*đình\s*chỉ\s*vụ\s*án', 'Tạm đình chỉ', kq_raw, flags=re.I).strip()
        rec["ket_qua_giai_quyet"] = kq_raw
    elif "đình chỉ vụ án" in kq_raw.lower():
        kq_raw = re.sub(r'đình\s*chỉ\s*vụ\s*án', 'Đình chỉ giải quyết', kq_raw, flags=re.I).strip()
        rec["ket_qua_giai_quyet"] = kq_raw

    is_tam_dc = ("tạm đình chỉ" in kq_raw.lower() or bool(rec.get("ngay_tam_dinh_chi")))

    # 1. Nếu có ngày hết thời hiệu truy cứu TNHS
    if d_th:
        urgent_days, very_urgent_days, warning_days = _get_warning_thresholds()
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
            if is_tam_dc:
                rec["so_ngay_con_lai"] = f"Còn {days_th} ngày"
                rec["muc_do_khan_cap"] = f"⏸️ Tạm đình chỉ giải quyết (Còn {days_th} ngày TH)"
    elif is_tam_dc:
        rec["so_ngay_con_lai"] = "Tạm đình chỉ"
        rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ giải quyết"
        if not rec.get("canh_bao_thoi_hieu"):
            rec["canh_bao_thoi_hieu"] = "⚠️ Tạm đình chỉ (Chưa rõ thời hiệu)"
        if not rec.get("canh_bao_chi_tiet_thoi_hieu"):
            rec["canh_bao_chi_tiet_thoi_hieu"] = "Cần rà soát bổ sung ngày hết thời hiệu"
    else:
        curr_urg = str(rec.get("muc_do_khan_cap") or "")
        if "tạm đình chỉ vụ án" in curr_urg.lower():
            rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ giải quyết"
        elif "đình chỉ vụ án" in curr_urg.lower():
            rec["muc_do_khan_cap"] = "⏹️ Đình chỉ giải quyết"



def normalize_case_stage_and_status(rec, filename=""):
    """
    Đảm bảo tính nhất quán và chính xác triệt để 100% giữa:
    1. Giai đoạn tố tụng (giai_doan)
    2. Trạng thái vụ án (trang_thai_vu_an / trang_thai)
    3. Cảnh báo tiến độ / Khẩn cấp (muc_do_khan_cap)
    4. Cảnh báo thời hiệu (canh_bao_thoi_hieu)
    5. Số ngày còn lại (so_ngay_con_lai)

    Quy tắc đồng bộ nghiệp vụ:
    - Nếu có cảnh báo thời hiệu / ngày hết thời hiệu truy cứu TNHS -> Cột cảnh báo tiến độ và số ngày còn lại ưu tiên hiển thị thời hiệu TNHS.
    - Khi trạng thái là 'Tạm đình chỉ' (chưa có thời hiệu) -> Cảnh báo tiến độ: '⏸️ Tạm đình chỉ vụ án'
    - Khi trạng thái là 'Đình chỉ' -> Cảnh báo tiến độ: '⏹️ Đình chỉ vụ án'
    - Khi trạng thái là 'Đã xét xử' -> Cảnh báo tiến độ: '⚖️ Đã xét xử'
    - Khi trạng thái là 'Hoàn thành' / 'Đã giải quyết' / 'Đã kết thúc' -> Cảnh báo tiến độ: '✔ Hoàn thành / Đã giải quyết'
    - Khi trạng thái là 'Phục hồi' -> Cảnh báo tiến độ: '▶️ Phục hồi giải quyết'
    - Khi đang giải quyết bình thường trong hạn -> Cảnh báo tiến độ khớp đúng giai đoạn (Điều tra / Truy tố / Sơ thẩm).
    """
    if not rec:
        return

    # NẾU LÀ TIN BÁO TỘI PHẠM (Tiền khởi tố) -> Chuyển sang chuẩn hóa tin báo (Đ.148 BLTTHS)
    if "ma_tin_bao" in rec or "loai_tin" in rec or "TB_" in str(rec.get("ma_vu_an") or ""):
        normalize_tin_bao_status(rec)
        return
    st_val = str(rec.get("trang_thai_vu_an") or rec.get("trang_thai") or "").strip()
    gd_curr = str(rec.get("giai_doan") or "").strip()
    lt_val = str(rec.get("loai_thu_ly") or "").strip()
    fn_val = filename or str(rec.get("nguon_du_lieu") or "").strip()

    gd_correct = detect_procedural_stage(
        status_text=st_val,
        filename=fn_val,
        loai_thu_ly=lt_val,
        current_stage=gd_curr
    )

    rec["giai_doan"] = gd_correct

    # Quy tắc nghiệp vụ TP.HCM: Giai đoạn Phúc thẩm chỉ do Phòng 7 thụ lý
    if gd_correct == "Phúc thẩm":
        rec["vks_thu_ly"] = "Phòng 7 - VKSND TP.HCM"

    # 1. Chuẩn hóa tiền tố Trạng thái vụ án nếu chưa có
    if st_val and ":" not in st_val and gd_correct in ("Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm", "Thi hành án"):
        st_low = st_val.lower()
        if not any(st_low.startswith(x) for x in ("điều tra", "truy tố", "sơ thẩm", "phúc thẩm", "thi hành án")):
            st_val = f"{gd_correct}: {st_val}"
            rec["trang_thai_vu_an"] = st_val

    st_low = st_val.lower()
    lt_low = lt_val.lower()

    has_tam_dinh_chi = (
        "tạm đình chỉ" in st_low 
        or bool(rec.get("ngay_tam_dinh_chi"))
        or bool(rec.get("ly_do_tam_dinh_chi"))
        or "tạm đình chỉ" in lt_low
    )
    has_dinh_chi = (
        "đình chỉ" in st_low and not has_tam_dinh_chi
    )
    has_xet_xu = any(x in st_low for x in ("đã xét xử", "xét xử xong", "bản án", "tuyên án", "chuyển thi hành án"))
    has_hoan_thanh = any(x in st_low for x in (
        "hoàn thành", "đã giải quyết", "kết thúc điều tra", "đã ra cáo trạng", "đã ra bản cáo trạng", 
        "kết luận điều tra", "đã truy tố", "chuyển hồ sơ", "chuyển tòa án",
        "chuyển cơ quan khác", "không khởi tố", "nhập vụ án"
    ))
    has_phuc_hoi = ("phục hồi" in st_low or "phục hồi" in lt_low)

    # 2. ĐỒNG BỘ CẢNH BÁO TIẾN ĐỘ / KHẨN CẤP (muc_do_khan_cap) VÀ SỐ NGÀY CÒN LẠI
    has_statute_warning = update_case_urgency_and_statute(rec, filename=fn_val)

    if not has_statute_warning:
        if has_tam_dinh_chi:
            if "vụ án" in st_low:
                rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ vụ án"
            elif "điều tra" in st_low:
                rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ điều tra"
            elif "bị can" in st_low:
                rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ với bị can"
            else:
                rec["muc_do_khan_cap"] = "⏸️ Tạm đình chỉ vụ án"

            if not rec.get("so_ngay_con_lai") or rec.get("so_ngay_con_lai") == "Đang kiểm sát điều tra":
                rec["so_ngay_con_lai"] = "Tạm đình chỉ"
            if not rec.get("canh_bao_thoi_hieu"):
                rec["canh_bao_thoi_hieu"] = "Tạm đình chỉ (Chưa rõ thời hiệu)"

    elif has_dinh_chi:
        if "vụ án" in st_low:
            rec["muc_do_khan_cap"] = "⏹️ Đình chỉ vụ án"
        elif "điều tra" in st_low:
            rec["muc_do_khan_cap"] = "⏹️ Đình chỉ điều tra"
        elif "bị can" in st_low:
            rec["muc_do_khan_cap"] = "⏹️ Đình chỉ với bị can"
        else:
            rec["muc_do_khan_cap"] = "⏹️ Đình chỉ vụ án"
        rec["so_ngay_con_lai"] = rec.get("so_ngay_con_lai") or "Đã đình chỉ"
        if not rec.get("canh_bao_thoi_hieu"):
            rec["canh_bao_thoi_hieu"] = "Đã đình chỉ giải quyết"

    elif has_xet_xu:
        if "sơ thẩm" in st_low:
            rec["muc_do_khan_cap"] = "⚖️ Đã xét xử sơ thẩm"
        elif "phúc thẩm" in st_low:
            rec["muc_do_khan_cap"] = "⚖️ Đã xét xử phúc thẩm"
        else:
            rec["muc_do_khan_cap"] = "⚖️ Đã xét xử"
        rec["so_ngay_con_lai"] = rec.get("so_ngay_con_lai") or "Đã xét xử"
        if not rec.get("canh_bao_thoi_hieu"):
            rec["canh_bao_thoi_hieu"] = "Đã hoàn thành xét xử"

    elif has_hoan_thanh:
        if "kết thúc điều tra" in st_low:
            rec["muc_do_khan_cap"] = "✔ Đã kết thúc điều tra"
        elif "cáo trạng" in st_low or "đã truy tố" in st_low:
            rec["muc_do_khan_cap"] = "✔ Đã ban hành cáo trạng / Truy tố"
        elif "chuyển tòa" in st_low:
            rec["muc_do_khan_cap"] = "✔ Đã chuyển Tòa án"
        elif "chuyển cơ quan" in st_low:
            rec["muc_do_khan_cap"] = "✔ Đã chuyển cơ quan khác"
        elif "không khởi tố" in st_low:
            rec["muc_do_khan_cap"] = "✔ Không khởi tố vụ án"
        elif "nhập" in st_low:
            rec["muc_do_khan_cap"] = "✔ Đã nhập vụ án"
        else:
            rec["muc_do_khan_cap"] = "✔ Hoàn thành / Đã giải quyết"
        rec["so_ngay_con_lai"] = rec.get("so_ngay_con_lai") or "Hoàn thành"
        if not rec.get("canh_bao_thoi_hieu"):
            rec["canh_bao_thoi_hieu"] = "Đã hoàn thành tố tụng"

    elif has_phuc_hoi:
        if "điều tra" in st_low:
            rec["muc_do_khan_cap"] = "▶️ Phục hồi điều tra"
        else:
            rec["muc_do_khan_cap"] = "▶️ Phục hồi giải quyết"

    else:
        # Trường hợp đang giải quyết bình thường trong hạn
        curr_urg = str(rec.get("muc_do_khan_cap") or "")
        has_symbol_urg = any(sym in curr_urg for sym in ("🔴", "🟠", "🟡", "⚠️", "🟢"))

        if not has_symbol_urg:
            if gd_correct == "Điều tra":
                rec["muc_do_khan_cap"] = "Đang kiểm sát điều tra"
            elif gd_correct == "Truy tố":
                rec["muc_do_khan_cap"] = "Đang THQCT & kiểm sát truy tố"
            elif gd_correct == "Sơ thẩm":
                rec["muc_do_khan_cap"] = "Đang kiểm sát xét xử sơ thẩm"
            elif gd_correct == "Phúc thẩm":
                rec["muc_do_khan_cap"] = "Đang kiểm sát xét xử phúc thẩm"
            elif gd_correct == "Thi hành án":
                rec["muc_do_khan_cap"] = "Đang kiểm sát thi hành án"
            else:
                rec["muc_do_khan_cap"] = f"Đang thụ lý {gd_correct}"

    # 3. Làm sạch triệt để: Ngăn chặn tuyệt đối trạng thái tố tụng / biểu mẫu lọt vào cột Cán bộ / KSV
    for fld in ("can_bo_giai_quyet", "can_bo_thu_ly", "lanh_dao_vien", "lanh_dao_phong"):
        val = str(rec.get(fld) or "").strip()
        if val and (is_procedural_status_text(val) or is_form_status_text(val)):
            curr_tt = str(rec.get("trang_thai_vu_an") or "").strip()
            if not curr_tt or is_form_status_text(curr_tt) or "đang giải quyết" in curr_tt.lower():
                if is_form_status_text(curr_tt) and not rec.get("trang_thai_bieu_mau"):
                    rec["trang_thai_bieu_mau"] = curr_tt
                if is_procedural_status_text(val):
                    rec["trang_thai_vu_an"] = val
            elif is_form_status_text(val) and not rec.get("trang_thai_bieu_mau"):
                rec["trang_thai_bieu_mau"] = val
            rec[fld] = ""

    # 4. Ngăn chặn tuyệt đối tình trạng cột Trạng thái vụ án bị gán nhầm tên cán bộ,
    # trong khi cột Biểu mẫu lại đang giữ Trạng thái tố tụng thực sự do dữ liệu bị lệch cột:
    tt_val = str(rec.get("trang_thai_vu_an") or "").strip()
    bm_val = str(rec.get("trang_thai_bieu_mau") or "").strip()
    if is_procedural_status_text(bm_val) and not is_procedural_status_text(tt_val):
        if tt_val and not is_form_status_text(tt_val):
            ld_v, ld_p, ksv, cb_tl = split_officers(tt_val, "")
            if ld_v and not rec.get("lanh_dao_vien"):
                rec["lanh_dao_vien"] = ld_v
            if ld_p and not rec.get("lanh_dao_phong"):
                rec["lanh_dao_phong"] = ld_p
            if ksv and not rec.get("can_bo_giai_quyet"):
                rec["can_bo_giai_quyet"] = ksv
            if cb_tl and not rec.get("can_bo_thu_ly"):
                rec["can_bo_thu_ly"] = cb_tl
        rec["trang_thai_vu_an"] = bm_val
        rec["trang_thai_bieu_mau"] = ""

    return rec



