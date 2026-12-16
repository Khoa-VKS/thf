#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import copy
import json
import os
import queue
import re
import sys
import threading
import time
from datetime import datetime, date
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext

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

def get_resource_path(relative_path):
    """Lấy đường dẫn tài nguyên tĩnh tương thích cả khi chạy script và khi đóng gói PyInstaller OneFile."""
    try:
        base_path = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    except Exception:
        base_path = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    p = os.path.join(base_path, relative_path)
    if os.path.exists(p):
        return p
    try:
        exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        p2 = os.path.join(exe_dir, relative_path)
        if os.path.exists(p2):
            return p2
    except Exception:
        pass
    return p


# ==============================================================================
# HỆ THỐNG CẤU HÌNH TÙY BIẾN ĐA NĂNG (SETTINGS & PREFERENCES)
# ==============================================================================
DEFAULT_APP_CONFIG = {
    "agency_name": "VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH",
    "author_title": "Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM",
    "warning_thresholds": {
        "urgent_days": 30,
        "very_urgent_days": 60,
        "warning_days": 90
    },
    "unit_aliases": {
        "P2": "Phòng 2 - VKSND TP.HCM",
        "P.2": "Phòng 2 - VKSND TP.HCM",
        "Phòng 2": "Phòng 2 - VKSND TP.HCM",
        "P1": "Phòng 1 - VKSND TP.HCM",
        "P.1": "Phòng 1 - VKSND TP.HCM",
        "Phòng 1": "Phòng 1 - VKSND TP.HCM",
        "P3": "Phòng 3 - VKSND TP.HCM",
        "P.3": "Phòng 3 - VKSND TP.HCM",
        "Phòng 3": "Phòng 3 - VKSND TP.HCM"
    },
    "custom_list_presets": [],
    "require_selection_after_load": True
}


def get_config_filepath():
    """Lấy đường dẫn tệp cấu hình JSON luôn nằm cạnh tệp .exe hoặc script."""
    try:
        if getattr(sys, 'frozen', False):
            base = os.path.dirname(sys.executable)
        else:
            base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        return os.path.join(base, "config_qlahs.json")
    except Exception:
        return "config_qlahs.json"


def load_app_config():
    """Tải cấu hình người dùng từ tệp config_qlahs.json, tự động hợp nhất với cấu hình mặc định."""
    p = get_config_filepath()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                cfg = json.load(f)
                res = dict(DEFAULT_APP_CONFIG)
                res.update(cfg)
                if "warning_thresholds" in cfg:
                    res["warning_thresholds"] = dict(DEFAULT_APP_CONFIG["warning_thresholds"])
                    res["warning_thresholds"].update(cfg["warning_thresholds"])
                if "unit_aliases" in cfg:
                    res["unit_aliases"] = dict(DEFAULT_APP_CONFIG["unit_aliases"])
                    res["unit_aliases"].update(cfg["unit_aliases"])
                return res
        except Exception:
            pass
    return dict(DEFAULT_APP_CONFIG)


def save_app_config(cfg):
    """Lưu cấu hình người dùng vào tệp config_qlahs.json."""
    p = get_config_filepath()
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False


def get_unit_lookup_cache_filepath():
    """Lấy đường dẫn tệp bộ nhớ tra cứu Mã vụ án -> Đơn vị VKS (unit_lookup_cache.json)."""
    cfg_path = get_config_filepath()
    base_dir = os.path.dirname(os.path.abspath(cfg_path))
    return os.path.join(base_dir, "unit_lookup_cache.json")


def load_unit_lookup_cache() -> dict[str, str]:
    """Đọc từ điển tra cứu Mã vụ án -> Đơn vị VKS từ unit_lookup_cache.json."""
    p = get_unit_lookup_cache_filepath()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return {str(k).strip().upper(): str(v).strip() for k, v in data.items() if k and v}
        except Exception:
            pass
    return {}


def save_unit_lookup_cache(cache: dict[str, str]) -> bool:
    """Lưu từ điển tra cứu Mã vụ án -> Đơn vị VKS xuống unit_lookup_cache.json."""
    p = get_unit_lookup_cache_filepath()
    try:
        clean = {str(k).strip().upper(): str(v).strip() for k, v in (cache or {}).items() if k and v}
        with open(p, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

CURRENT_CONFIG = load_app_config()


def update_current_config(new_cfg: dict) -> dict:
    """Update CURRENT_CONFIG in-place so all importing modules see live changes."""
    CURRENT_CONFIG.clear()
    CURRENT_CONFIG.update(new_cfg)
    return CURRENT_CONFIG


BUILTIN_CUSTOM_LIST_PRESETS = [
    {
        "id": "qua_han",
        "name": "1. Danh sách Quá hạn",
        "filter_type": "qua_han",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_vu_an", "Mã vụ án", 180],
            ["so_thu_ly", "Số thụ lý", 100],
            ["ten_vu_an", "Tên vụ án", 250],
            ["toi_danh", "Tội danh / Điều luật", 220],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["ngay_thu_ly", "Ngày thụ lý", 110],
            ["han_giai_quyet", "Hạn giải quyết", 120],
            ["so_ngay_con_lai", "Số ngày còn lại", 115],
            ["muc_do_khan_cap", "Mức độ khẩn cấp", 175],
            ["trang_thai", "Trạng thái", 150],
            ["ghi_chu", "Ghi chú", 180],
        ],
    },
    {
        "id": "vu_an_het_thoi_hieu",
        "name": "2. DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS",
        "filter_type": "vu_an_het_thoi_hieu",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_vu_an", "Mã vụ án", 180],
            ["ten_vu_an", "Tên vụ án", 250],
            ["toi_danh", "Tội danh / Điều luật", 220],
            ["bi_can_dau_vu", "Bị can đầu vụ", 190],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["ngay_thu_ly", "Ngày thụ lý", 110],
            ["ngay_het_thoi_hieu", "Ngày hết thời hiệu", 135],
            ["so_ngay_thoi_hieu_con_lai", "Số ngày thời hiệu còn lại", 145],
            ["canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 180],
            ["trang_thai", "Trạng thái", 150],
        ],
    },
    {
        "id": "vu_an_sap_het_thoi_hieu",
        "name": "3. DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS",
        "filter_type": "vu_an_sap_het_thoi_hieu",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_vu_an", "Mã vụ án", 180],
            ["ten_vu_an", "Tên vụ án", 250],
            ["toi_danh", "Tội danh / Điều luật", 220],
            ["bi_can_dau_vu", "Bị can đầu vụ", 190],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["ngay_thu_ly", "Ngày thụ lý", 110],
            ["ngay_het_thoi_hieu", "Ngày hết thời hiệu", 135],
            ["so_ngay_thoi_hieu_con_lai", "Số ngày thời hiệu còn lại", 145],
            ["canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 180],
            ["trang_thai", "Trạng thái", 150],
        ],
    },
    {
        "id": "canh_bao_thoi_hieu",
        "name": "4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
        "filter_type": "canh_bao_thoi_hieu",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_vu_an", "Mã vụ án", 180],
            ["ma_tin_bao", "Mã tin báo", 160],
            ["ten_vu_an", "Tên vụ án", 250],
            ["noi_dung_tom_tat", "Nội dung tóm tắt", 260],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["han_giai_quyet", "Hạn giải quyết", 120],
            ["so_ngay_con_lai", "Số ngày còn lại", 115],
            ["ngay_het_thoi_hieu", "Ngày hết thời hiệu", 135],
            ["canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 180],
            ["muc_do_khan_cap", "Mức độ khẩn cấp", 175],
            ["trang_thai", "Trạng thái", 150],
        ],
    },
    {
        "id": "an_tdc",
        "name": "5. Danh sách Án TĐC (Tạm đình chỉ)",
        "filter_type": "an_tdc",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_vu_an", "Mã vụ án", 180],
            ["so_qd_khoi_to", "Số QĐ khởi tố", 110],
            ["ten_vu_an", "Tên vụ án", 250],
            ["toi_danh", "Tội danh / Điều luật", 220],
            ["bi_can_dau_vu", "Bị can đầu vụ", 190],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["giai_doan", "Giai đoạn", 120],
            ["trang_thai", "Trạng thái", 150],
            ["ngay_het_thoi_hieu", "Ngày hết thời hiệu", 135],
            ["canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 180],
            ["ghi_chu", "Ghi chú", 180],
        ],
    },
    {
        "id": "tin_bao_tdc",
        "name": "6. Danh sách Tin báo TĐC (Tạm đình chỉ)",
        "filter_type": "tin_bao_tdc",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_tin_bao", "Mã tin báo", 160],
            ["so_thu_ly", "Số thụ lý", 100],
            ["ngay_thu_ly", "Ngày thụ lý", 110],
            ["noi_dung_tom_tat", "Nội dung tóm tắt", 260],
            ["toi_danh", "Tội danh / Điều luật", 220],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["trang_thai", "Trạng thái", 150],
            ["ket_qua_giai_quyet", "Kết quả giải quyết", 160],
            ["ngay_ket_thuc", "Ngày kết thúc", 115],
            ["ghi_chu", "Ghi chú", 180],
        ],
    },
    {
        "id": "can_bo_sung_ngay",
        "name": "7. Danh sách Cần rà soát bổ sung ngày hết thời hiệu",
        "filter_type": "can_bo_sung_ngay",
        "builtin": True,
        "columns": [
            ["vks_thu_ly", "Đơn vị VKS thụ lý", 220],
            ["ma_tin_bao", "Mã tin báo", 160],
            ["ma_vu_an", "Mã vụ án", 180],
            ["so_thu_ly", "Số thụ lý", 100],
            ["ngay_thu_ly", "Ngày thụ lý", 110],
            ["toi_danh", "Tội danh / Điều luật", 220],
            ["can_bo_thu_ly", "Cán bộ thụ lý", 170],
            ["trang_thai", "Trạng thái", 150],
            ["ngay_het_thoi_hieu", "Ngày hết thời hiệu", 135],
            ["canh_bao_thoi_hieu", "Cảnh báo thời hiệu", 180],
            ["ghi_chu", "Ghi chú", 180],
        ],
    },
]


def get_all_custom_list_presets() -> list[dict]:
    """Trả về danh sách đầy đủ gồm 6 preset cài sẵn và các preset tùy biến của người dùng."""
    builtins = copy.deepcopy(BUILTIN_CUSTOM_LIST_PRESETS)
    raw_user = CURRENT_CONFIG.get("custom_list_presets", [])
    user_presets = copy.deepcopy(raw_user) if isinstance(raw_user, list) else []
    for item in user_presets:
        if isinstance(item, dict):
            item["builtin"] = False
    return builtins + [item for item in user_presets if isinstance(item, dict)]


def save_custom_list_preset(preset: dict) -> list[dict]:
    """Lưu hoặc cập nhật một preset danh sách tùy biến (builtin=False) vào cấu hình."""
    item = copy.deepcopy(preset)
    item["builtin"] = False
    if not item.get("id"):
        item["id"] = f"custom_{int(time.time() * 1000)}"

    raw_user = CURRENT_CONFIG.get("custom_list_presets", [])
    user_presets = [copy.deepcopy(p) for p in raw_user if isinstance(p, dict)] if isinstance(raw_user, list) else []

    updated = False
    for idx, existing in enumerate(user_presets):
        if existing.get("id") == item["id"]:
            user_presets[idx] = item
            updated = True
            break
    if not updated:
        user_presets.append(item)

    CURRENT_CONFIG["custom_list_presets"] = user_presets
    save_app_config(CURRENT_CONFIG)
    return get_all_custom_list_presets()


def delete_custom_list_preset(preset_id: str) -> list[dict]:
    """Xóa preset người dùng theo id (không xóa preset cài sẵn) và lưu cấu hình."""
    raw_user = CURRENT_CONFIG.get("custom_list_presets", [])
    user_presets = [
        copy.deepcopy(p)
        for p in raw_user
        if isinstance(p, dict) and p.get("id") != preset_id
    ] if isinstance(raw_user, list) else []

    CURRENT_CONFIG["custom_list_presets"] = user_presets
    save_app_config(CURRENT_CONFIG)
    return get_all_custom_list_presets()

# Danh mục nhận dạng 63 Tỉnh/Thành phố & Cơ quan Trung ương
PROVINCE_RULES = [
    # 5 Thành phố trực thuộc Trung ương
    ("TP. Hồ Chí Minh", ["hồ chí minh", "ho chi minh", "tphcm", "tp.hcm", "tp hcm", "sài gòn", "thủ đức", "quận 1", "quận 3", "quận 4", "quận 5", "quận 6", "quận 7", "quận 8", "quận 10", "quận 11", "quận 12", "bình thạnh", "gò vấp", "tân bình", "tân phú", "phú nhuận", "bình tân", "củ chi", "hóc môn", "bình chánh", "nhà bè", "cần giờ"]),
    ("Hà Nội", ["hà nội", "ha noi", "thủ đô hà nội", "hn", "ba đình", "hoàn kiếm", "đống đa", "hai bà trưng", "cầu giấy", "thanh xuân", "hoàng mai", "long biên", "nam từ liêm", "bắc từ liêm", "tây hồ", "hà đông", "sơn tây", "ba vì", "chương mỹ", "đan phượng", "đông anh", "gia lâm", "hoài đức", "mê linh", "mỹ đức", "phú xuyên", "phúc thọ", "quốc oai", "sóc sơn", "thạch thất", "thanh oai", "thanh trì", "thường tín", "ứng hòa"]),
    ("Hải Phòng", ["hải phòng", "hai phong", "hp", "ngô quyền", "hồng bàng", "lê chân", "hải an", "kiến an", "đồ sơn", "dương kinh", "thủy nguyên", "an dương", "an lão", "kiến thụy", "tiên lãng", "vĩnh bảo", "cát hải", "bạch long vĩ"]),
    ("Đà Nẵng", ["đà nẵng", "da nang", "hải châu", "thanh khê", "sơn trà", "ngũ hành sơn", "liên chiểu", "cẩm lệ", "hòa vang", "hoàng sa"]),
    ("Cần Thơ", ["cần thơ", "can tho", "ninh kiều", "bình thủy", "cái răng", "ô môn", "thốt nốt", "phong điền", "cờ đỏ", "thới lai", "vĩnh thạnh"]),

    # Miền Bắc
    ("Bắc Giang", ["bắc giang", "bac giang", "việt yên", "hiệp hòa", "lạng giang", "lục nam", "lục ngạn", "sơn động", "tân yên", "yên dũng", "yên thế"]),
    ("Bắc Kạn", ["bắc kạn", "bắc cạn", "bac kan", "bac can", "ba bể", "bạch thông", "chợ đồn", "chợ mới", "na rì", "ngân sơn", "pác nặm"]),
    ("Bắc Ninh", ["bắc ninh", "bac ninh", "từ sơn", "thuận thành", "quế võ", "yên phong", "tiên du", "gia bình", "lương tài"]),
    ("Cao Bằng", ["cao bằng", "cao bang", "bảo lạc", "bảo lâm", "hạ lang", "hà quảng", "hòa an", "nguyên bình", "thạch an", "trùng khánh"]),
    ("Điện Biên", ["điện biên", "dien bien", "mường lay", "mường nhé", "mường chà", "tủa chùa", "tuần giáo", "điện biên đông", "nậm pồ"]),
    ("Hà Giang", ["hà giang", "ha giang", "đồng văn", "mèo vạc", "yên minh", "quản bạ", "vị xuyên", "bắc mê", "hoàng su phì", "xín mần", "bắc quang", "quang bình"]),
    ("Hà Nam", ["hà nam", "ha nam", "phủ lý", "duy tiên", "kim bảng", "thanh liêm", "bình lục", "lý nhân"]),
    ("Hải Dương", ["hải dương", "hai duong", "chí linh", "kinh môn", "bình giang", "cẩm giàng", "gia lộc", "kim thành", "nam sách", "ninh giang", "thanh hà", "thanh miện", "tứ kỳ"]),
    ("Hòa Bình", ["hòa bình", "hoa binh", "lương sơn", "cao phong", "đà bắc", "kim bôi", "lạc sơn", "lạc thủy", "mai châu", "tân lạc", "yên thủy"]),
    ("Hưng Yên", ["hưng yên", "hung yen", "mỹ hào", "ân thi", "khoái châu", "kim động", "phù cừ", "tiên lữ", "văn giang", "văn lâm", "yên mỹ"]),
    ("Lai Châu", ["lai châu", "lai chau", "mường tè", "sìn hồ", "nậm nhùn", "tam đường", "tân uyên", "than uyên", "phong thổ"]),
    ("Lạng Sơn", ["lạng sơn", "lang son", "bắc sơn", "bình gia", "cao lộc", "chi lăng", "đình lập", "hữu lũng", "lộc bình", "tràng định", "văn lãng", "văn quan"]),
    ("Lào Cai", ["lào cai", "lao cai", "sa pa", "bát xát", "bảo thắng", "bảo yên", "bắc hà", "mường khương", "si ma cai", "văn bàn"]),
    ("Nam Định", ["nam định", "nam dinh", "giao thủy", "hải hậu", "mỹ lộc", "nam trực", "nghĩa hưng", "trực ninh", "vụ bản", "xuân trường", "ý yên"]),
    ("Ninh Bình", ["ninh bình", "ninh binh", "tam điệp", "gia viễn", "hoa lư", "kim sơn", "nho quan", "yên khánh", "yên mô"]),
    ("Phú Thọ", ["phú thọ", "phu tho", "việt trì", "cẩm khê", "đoan hùng", "hạ hòa", "lâm thao", "phù ninh", "tam nông", "tân sơn", "thanh ba", "thanh sơn", "thanh thủy", "yên lập"]),
    ("Quảng Ninh", ["quảng ninh", "quang ninh", "hạ long", "cẩm phả", "uông bí", "móng cái", "đông triều", "quảng yên", "vân đồn", "tiên yên", "ba chẽ", "bình liêu", "đầm hà", "hải hà", "cô tô"]),
    ("Sơn La", ["sơn la", "son la", "mộc châu", "quỳnh nhai", "mường la", "thuận châu", "phù yên", "bắc yên", "mai sơn", "sông mã", "sốp cộp", "vân hồ"]),
    ("Thái Bình", ["thái bình", "thai binh", "đông hưng", "hưng hà", "kiến xương", "quỳnh phụ", "thái thụy", "tiền hải", "vũ thư"]),
    ("Thái Nguyên", ["thái nguyên", "thai nguyen", "sông công", "phổ yên", "đại từ", "định hóa", "đồng hỷ", "phú bình", "phú lương", "võ nhai"]),
    ("Tuyên Quang", ["tuyên quang", "tuyen quang", "chiêm hóa", "hàm yên", "lâm bình", "na hang", "sơn dương", "yên sơn"]),
    ("Vĩnh Phúc", ["vĩnh phúc", "vinh phuc", "vĩnh yên", "phúc yên", "bình xuyên", "lập thạch", "sông lô", "tam đảo", "tam dương", "vĩnh tường", "yên lạc"]),
    ("Yên Bái", ["yên bái", "yen bai", "nghĩa lộ", "lục yên", "mù cang chải", "trạm tấu", "trấn yên", "văn chấn", "văn yên", "yên bình"]),

    # Miền Trung & Tây Nguyên
    ("Hà Tĩnh", ["hà tĩnh", "ha tinh", "hồng lĩnh", "kỳ anh", "hương sơn", "cẩm xuyên", "nghi xuân", "đức thọ", "hương khê", "lộc hà", "thạch hà", "can lộc", "vũ quang"]),
    ("Nghệ An", ["nghệ an", "nghe an", "vinh", "thái hòa", "cửa lò", "hoàng mai", "diễn châu", "quỳnh lưu", "yên thành", "đô lương", "nghi lộc", "nam đàn", "hưng nguyên", "thanh chương", "anh sơn", "con cuông", "tương dương", "kỳ sơn", "quỳ hợp", "quỳ châu", "quế phong", "tân kỳ"]),
    ("Thanh Hóa", ["thanh hóa", "thanh hoa", "sầm sơn", "bỉm sơn", "nghi sơn", "bá thước", "cẩm thủy", "đông sơn", "hà trung", "hậu lộc", "hoằng hóa", "lang chánh", "mường lát", "nga sơn", "ngọc lặc", "như thanh", "như xuân", "nông cống", "quan hóa", "quan sơn", "quảng xương", "thạch thành", "thiệu hóa", "thọ xuân", "thường xuân", "triệu sơn", "vĩnh lộc", "yên định"]),
    ("Quảng Bình", ["quảng bình", "quang binh", "đồng hới", "ba đồn", "bố trạch", "lệ thủy", "minh hóa", "quảng ninh", "quảng trạch", "tuyên hóa"]),
    ("Quảng Trị", ["quảng trị", "quang tri", "đông hà", "quảng trị", "cam lộ", "cồn cỏ", "đa krông", "gio linh", "hướng hóa", "hải lăng", "triệu phong", "vĩnh linh"]),
    ("Thừa Thiên Huế", ["thừa thiên huế", "thừa thiên - huế", "thừa thiên", "thua thien hue", "huế", "hương thủy", "hương trà", "a lưới", "nam đông", "phong điền", "phú lộc", "phú vang", "quảng điền"]),
    ("Quảng Nam", ["quảng nam", "quang nam", "tam kỳ", "hội an", "điện bàn", "bắc trà my", "nam trà my", "đại lộc", "đông giang", "duy xuyên", "hiệp đức", "nam giang", "nông sơn", "núi thành", "phú ninh", "phước sơn", "quế sơn", "tây giang", "thăng bình", "tiên phước"]),
    ("Quảng Ngãi", ["quảng ngãi", "quang ngai", "đức phổ", "ba tơ", "bình sơn", "lý sơn", "minh long", "mộ đức", "nghĩa hành", "sơn hà", "sơn tây", "sơn tịnh", "trà bồng", "tư nghĩa"]),
    ("Bình Định", ["bình định", "binh dinh", "quy nhơn", "an nhơn", "hoài nhơn", "an lão", "hoài ân", "phù cát", "phù mỹ", "tây sơn", "tuy phước", "vân canh", "vĩnh thạnh"]),
    ("Phú Yên", ["phú yên", "phu yen", "tuy hòa", "sông cầu", "đông hòa", "đồng xuân", "phú hòa", "sơn hòa", "sông hinh", "tây hòa", "tuy an"]),
    ("Khánh Hòa", ["khánh hòa", "khanh hoa", "nha trang", "cam ranh", "ninh hòa", "cam lâm", "diên khánh", "khánh sơn", "khánh vĩnh", "trường sa", "vạn ninh"]),
    ("Ninh Thuận", ["ninh thuận", "ninh thuan", "phan rang", "tháp chàm", "bác ái", "ninh hải", "ninh phước", "ninh sơn", "thuận bắc", "thuận nam"]),
    ("Bình Thuận", ["bình thuận", "binh thuan", "phan thiết", "la gi", "bắc bình", "đức linh", "hàm tân", "hàm thuận bắc", "hàm thuận nam", "phú quý", "tánh linh", "tuy phong"]),
    ("Kon Tum", ["kon tum", "kontum", "đăk hà", "đăk tô", "ia h'drai", "kon plông", "kon rẫy", "ngọc hồi", "sa thầy", "tu mơ rông"]),
    ("Gia Lai", ["gia lai", "pleiku", "an khê", "ayar pa", "chư păh", "chư prông", "chư pưh", "chư sê", "đăk đoa", "đăk pơ", "đức cơ", "ia grai", "ia pa", "k'bang", "kông chro", "krông pa", "mang yang", "phú thiện"]),
    ("Đắk Lắk", ["đắk lắk", "đắc lắc", "đăk lăk", "dak lak", "daklak", "buôn ma thuột", "buôn hồ", "buôn đôn", "cư kuin", "cư m'gar", "ea h'leo", "ea kar", "ea súp", "krông ana", "krông bông", "krông bắk", "krông năng", "krông pắc", "lắk", "m'đrắk"]),
    ("Đắk Nông", ["đắk nông", "đắc nông", "đăk nông", "dak nong", "gia nghĩa", "cư jút", "đắk glong", "đắk mil", "đắk r'lấp", "đắk song", "krông nô", "tuy đức"]),
    ("Lâm Đồng", ["lâm đồng", "lam dong", "đà lạt", "bảo lộc", "bảo lâm", "cát tiên", "di linh", "đạ hoai", "đạ tẻh", "đam rông", "đơn dương", "đức trọng", "lạc dương", "lâm hà"]),

    # Miền Đông & Tây Nam Bộ
    ("Bình Dương", ["bình dương", "binh duong", "thủ dầu một", "dĩ an", "thuận an", "bến cát", "tân uyên", "bàu bàng", "dầu tiếng", "phú giáo", "bắc tân uyên"]),
    ("Bình Phước", ["bình phước", "binh phuoc", "đồng xoài", "bình long", "phước long", "bù đăng", "bù đốp", "bù gia mập", "chơn thành", "đồng phú", "hớn quản", "lộc ninh", "phú riêng"]),
    ("Đồng Nai", ["đồng nai", "dong nai", "biên hòa", "long khánh", "cẩm mỹ", "định quán", "long thành", "nhơn trạch", "tân phú", "thống nhất", "trảng bom", "vĩnh cửu", "xuân lộc"]),
    ("Tây Ninh", ["tây ninh", "tay ninh", "trảng bàng", "hòa thành", "bến cầu", "châu thành", "dương minh châu", "gò dầu", "tân biên", "tân châu"]),
    ("Bà Rịa - Vũng Tàu", ["bà rịa", "vũng tàu", "ba ria", "vung tau", "brvt", "br-vt", "phú mỹ", "châu đức", "côn đảo", "đất đỏ", "long điền", "xuyên mộc"]),
    ("Long An", ["long an", "tân an", "kiến tường", "bến lức", "cần đước", "cần giuộc", "châu thành", "đức hòa", "đức huệ", "mộc hóa", "tân hưng", "tân thạnh", "tân trụ", "thạnh hóa", "thủ thừa", "vĩnh hưng"]),
    ("Tiền Giang", ["tiền giang", "tien giang", "mỹ tho", "gò công", "cai lậy", "cái bè", "châu thành", "chợ gạo", "tân phước", "tân phú đông"]),
    ("Bến Tre", ["bến tre", "ben tre", "ba tri", "bình đại", "châu thành", "chợ lách", "giồng trôm", "mỏ cày bắc", "mỏ cày nam", "thạnh phú"]),
    ("Trà Vinh", ["trà vinh", "tra vinh", "duyên hải", "càng long", "cầu kè", "cầu ngang", "châu thành", "tiểu cần", "trà cú"]),
    ("Vĩnh Long", ["vĩnh long", "vinh long", "bình minh", "bình tân", "long hồ", "mang thít", "tam bình", "trà ôn", "vũng liêm"]),
    ("Đồng Tháp", ["đồng tháp", "dong thap", "cao lãnh", "sa đéc", "hồng ngự", "châu thành", "lai vung", "lấp vò", "tam nông", "tân hồng", "thanh bình", "tháp mười"]),
    ("An Giang", ["an giang", "long xuyên", "châu đốc", "tân châu", "tịnh biên", "an phú", "châu phú", "châu thành", "chợ mới", "phú tân", "thoại sơn", "tri tôn"]),
    ("Kiên Giang", ["kiên giang", "kien giang", "rạch giá", "hà tiên", "phú quốc", "an biên", "an minh", "châu thành", "giang thành", "giồng riêng", "gò quao", "hòn đất", "kiên hải", "kiên lương", "tân hiệp", "u minh thượng", "vĩnh thuận"]),
    ("Hậu Giang", ["hậu giang", "hau giang", "vị thanh", "ngã bảy", "châu thành", "châu thành a", "long mỹ", "phụng hiệp", "vị thủy"]),
    ("Sóc Trăng", ["sóc trăng", "soc trang", "ngã năm", "vĩnh châu", "châu thành", "cù lao dung", "kế sách", "mỹ tú", "mỹ xuyên", "thạnh trị", "trần đề"]),
    ("Bạc Liêu", ["bạc liêu", "bac lieu", "giá rai", "đông hải", "hòa bình", "hồng dân", "phước long", "vĩnh lợi"]),
    ("Cà Mau", ["cà mau", "ca mau", "cái nước", "đầm dơi", "năm căn", "ngọc hiển", "phú tân", "thới bình", "trần văn thời", "u minh"]),

    # Cơ quan Trung ương / Bộ ngành
    ("Bộ Công an", ["bộ công an", "cục c01", "cục c02", "cục c03", "cục c04", "cục c05", "cục a09", "cục cảnh sát điều tra", "cơ quan an ninh điều tra bộ công an", "cục an ninh", "bca"]),
    ("VKSND tối cao", ["vksnd tối cao", "vksndtc", "viện kiểm sát nhân dân tối cao", "cơ quan điều tra vksnd", "cục 1 vksnd"]),
    ("Bộ Quốc phòng", ["bộ quốc phòng", "cục điều tra hình sự bộ quốc phòng", "quân khu", "bộ tư lệnh"]),
]


CASE_UNIT_DISPATCH_COLS = [
    ("stt", "STT", 7, "center"),
    ("ma_vu_an", "Mã vụ án", 28, "center"),
    ("so_qd_khoi_to", "Số QĐ khởi tố", 16, "center"),
    ("ngay_qd_khoi_to", "Ngày ra QĐ khởi tố", 18, "center"),
    ("loai_thu_ly", "Loại thụ lý", 16, "center"),
    ("vks_thu_ly", "Đơn vị VKS thụ lý", 32, "left"),
    ("giai_doan", "Giai đoạn tố tụng", 18, "center"),
    ("trang_thai_vu_an", "Trạng thái vụ án", 28, "left"),
]

TIN_BAO_UNIT_DISPATCH_COLS = [
    ("stt", "STT", 7, "center"),
    ("ma_tin_bao", "Mã tin báo", 26, "center"),
    ("loai_tin", "Loại tin", 14, "center"),
    ("ngay_vks_thu_ly", "Ngày VKS thụ lý", 16, "center"),
    ("vks_thu_ly", "Đơn vị VKS thụ lý", 32, "left"),
    ("ngay_het_thoi_hieu", "Ngày hết thời hiệu truy cứu", 22, "center"),
    ("ket_qua_giai_quyet", "Tình trạng / Kết quả giải quyết", 24, "center"),
    ("canh_bao_chi_tiet_thoi_hieu", "Cảnh báo chi tiết", 34, "left"),
]



