"""
Module tổng hợp danh sách quá hạn (Vụ án, Tạm giữ, Tạm giam, Nguồn tin),
đối chiếu File Giải trình, xuất DATA TỔNG.xlsx và 4 ảnh PNG Poster.

Thiết kế cô lập hoàn toàn để không ảnh hưởng tới các luồng xử lý hiện có.
"""

from __future__ import annotations

import io
import json
import os
import re
import sys
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from qlahs_app.normalizers import (
    LANH_DAO_PHONG_2,
    LANH_DAO_VIEN,
    clean_vks_unit_name,
    detect_file_unit,
    extract_unit_from_source,
    parse_case_code_unit,
    parse_tin_bao_code_unit,
)

STAGE_MAP = {
    "DT": "Điều tra",
    "TT": "Truy tố",
    "ST": "Sơ thẩm",
    "PT": "Phúc thẩm",
}

STAGES_ORDER = ["Điều tra", "Phúc thẩm", "Sơ thẩm", "Truy tố"]

SUBHEADER_MARKERS = {
    "mã vụ án",
    "mã người bị giam giữ",
    "mã tin báo",
    "mã số vụ án",
    "mã số vụ án/ vụ việc",
    "mã thông tin",
    "stt",
}


@dataclass
class ExplanationEntry:
    code: str
    unit: str = ""
    description: str = ""
    updated_date: str = ""


@dataclass
class OverdueDataset:
    vu_an_rows: list[dict[str, Any]] = field(default_factory=list)
    vu_an_raw_headers: list[str] = field(default_factory=list)
    tam_giu_rows: list[dict[str, Any]] = field(default_factory=list)
    tam_giu_headers: list[str] = field(default_factory=list)
    tam_giam_rows: list[dict[str, Any]] = field(default_factory=list)
    tam_giam_headers: list[str] = field(default_factory=list)
    nguon_tin_rows: list[dict[str, Any]] = field(default_factory=list)
    nguon_tin_headers: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)
    discrepancy_rows: list[dict[str, Any]] = field(default_factory=list)


def _clean_code_token(raw: str) -> str:
    """Chuẩn hóa một mã thông tin (VA_, NC_, TB_, hoặc mã ngắn)."""
    if not raw:
        return ""
    s = str(raw).strip()
    if not s:
        return ""
    # Thay thế dấu gạch ngang dài bằng '-'
    s = s.replace("\u2013", "-").replace("\u2014", "-")
    # Sửa lỗi khoảng trắng sau VA_ / NC_ / TB_
    s = re.sub(r"^(VA|NC|TB)_\s+", r"\1_", s, flags=re.IGNORECASE)
    # Sửa lỗi thiếu dấu '_' sau VA / NC / TB (ví dụ: 'VA E01.59...' -> 'VA_E01.59...')
    s = re.sub(r"^(VA|NC|TB)\s+(?=(?:E\d|0\d))", r"\1_", s, flags=re.IGNORECASE)
    # Sửa lỗi dấu phẩy thay dấu chấm trong tiền tố E01,59 -> E01.59
    s = re.sub(r"(E\d{2}),(\d{2})", r"\1.\2", s, flags=re.IGNORECASE)
    s = re.sub(r"(E\d{2}\.\d{2}),(\d{3})", r"\1.\2", s, flags=re.IGNORECASE)
    # Chuẩn hóa khoảng trắng quanh dấu '-' trong mã ngắn (010214 - 331)
    s = re.sub(r"\s*-\s*", " - ", s) if re.match(r"^[A-Z0-9.]+\s*-\s*\d+$", s, re.IGNORECASE) else s
    # Loại bỏ khoảng trắng thừa giữa các đoạn trong mã VA/NC/TB
    if re.match(r"^(VA|NC|TB)_", s, re.IGNORECASE):
        s = re.sub(r"\s+", "_", s)
    return s.strip()


def _canonical_code_key(raw: str) -> str:
    """Chuẩn hóa khóa mã vụ án/tin báo không phân biệt hoa thường."""
    return _clean_code_token(raw).upper()


def _code_lookup_keys(code: str) -> list[str]:
    """Tạo các khóa tra cứu chuẩn hóa (có và không có khoảng trắng)."""
    upper = _canonical_code_key(code)
    if not upper:
        return []
    compact = re.sub(r"\s+", "", upper)
    keys = [upper]
    if compact != upper:
        keys.append(compact)
    return keys


def _split_explanation_codes(cell_val: Any) -> list[str]:
    """Tách ô chứa một hoặc nhiều mã trong File giải trình."""
    if cell_val is None:
        return []
    text = str(cell_val).strip()
    if not text:
        return []
    low = text.lower()
    if low in SUBHEADER_MARKERS or re.match(r"^column\d+$", low):
        return []

    tokens: list[str] = []
    # Tách theo xuống dòng hoặc dấu chấm phẩy trước
    for line in re.split(r"[\r\n;]+", text):
        line = line.strip()
        if not line:
            continue
        # Nếu một dòng có nhiều mã VA_/NC_/TB_ nối nhau bằng khoảng trắng
        parts = re.split(r"\s+(?=(?:VA|NC|TB)[_\s])", line, flags=re.IGNORECASE)
        for p in parts:
            cleaned = _clean_code_token(p)
            if cleaned and cleaned.lower() not in SUBHEADER_MARKERS:
                tokens.append(cleaned)
    return tokens


def _normalize_date_text(val: Any) -> str:
    """Chuẩn hóa ngày cập nhật về chuỗi DD/MM/YYYY nếu có thể."""
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%d/%m/%Y")
    s = str(val).strip()
    if not s:
        return ""
    # Quy đổi số serial ngày Excel (vd: 46326) trước khi sửa lỗi gõ năm 5 chữ số
    if isinstance(val, (int, float)) or re.fullmatch(r"\d{5}(?:\.0+)?", s):
        try:
            num = float(val) if isinstance(val, (int, float)) else float(s)
            if 40000 <= num <= 60000:
                dt = datetime(1899, 12, 30) + timedelta(days=int(num))
                return dt.strftime("%d/%m/%Y")
        except (ValueError, OverflowError):
            pass
    # Sửa lỗi gõ phổ biến: 20266 -> 2026, // -> /
    s = s.replace("//", "/")
    s = re.sub(r"\b(\d{4})\d\b", r"\1", s)
    s = re.sub(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", r"\1/\2/\3", s)
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        # Nếu d <= 12 và mo > 12 (định dạng M/D/YYYY) -> đảo lại
        if d <= 12 and mo > 12:
            d, mo = mo, d
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{d:02d}/{mo:02d}/{y}"
    return s


def parse_explanation_file(filepath: str) -> dict[str, ExplanationEntry]:
    """Đọc và làm sạch File Giải trình (.xlsx), trả về từ điển tra cứu theo mã."""
    if not filepath or not os.path.isfile(filepath):
        raise FileNotFoundError(f"Không tìm thấy File giải trình: {filepath}")

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    try:
        ws = wb.active
        header_row_idx = 1
        col_map = {"code": 0, "unit": 1, "desc": 2, "date": 3}

        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), 1):
            if not row:
                continue
            row_low = [str(c).strip().lower() if c is not None else "" for c in row]
            if any("mã" in c for c in row_low) and any("đơn vị" in c or "mô tả" in c for c in row_low):
                header_row_idx = r_idx
                for c_idx, h in enumerate(row_low):
                    if "mã" in h:
                        col_map["code"] = c_idx
                    elif "đơn vị" in h:
                        col_map["unit"] = c_idx
                    elif "mô tả" in h or "lỗi" in h or "giải trình" in h:
                        col_map["desc"] = c_idx
                    elif "ngày" in h:
                        col_map["date"] = c_idx
                break

        lookup: dict[str, ExplanationEntry] = {}
        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row or len(row) <= col_map["code"]:
                continue
            codes = _split_explanation_codes(row[col_map["code"]])
            if not codes:
                continue

            raw_unit = row[col_map["unit"]] if col_map["unit"] < len(row) else ""
            raw_desc = row[col_map["desc"]] if col_map["desc"] < len(row) else ""
            raw_date = row[col_map["date"]] if col_map["date"] < len(row) else ""

            unit_clean = (
                _to_short_unit(extract_unit_from_source(str(raw_unit or "").strip()) or clean_vks_unit_name(str(raw_unit or "").strip()))
                if raw_unit
                else ""
            )
            desc_clean = str(raw_desc or "").strip()
            date_clean = _normalize_date_text(raw_date)

            for code in codes:
                entry = ExplanationEntry(
                    code=code,
                    unit=unit_clean,
                    description=desc_clean,
                    updated_date=date_clean,
                )
                for key in _code_lookup_keys(code):
                    existing = lookup.get(key)
                    if existing is None:
                        lookup[key] = entry
                    else:
                        # Ưu tiên bản ghi có mô tả lỗi đầy đủ hơn hoặc mới hơn
                        if desc_clean and (not existing.description or date_clean >= existing.updated_date):
                            lookup[key] = entry
                        elif not existing.unit and unit_clean:
                            existing.unit = unit_clean
        return lookup
    finally:
        wb.close()


def _to_short_unit(raw_unit: Any) -> str:
    """Chuyển tên đơn vị VKS (kể cả tuple từ parse_*_code_unit) về dạng ngắn 'KHU VỰC X' / 'PHÒNG Y'."""
    if raw_unit is None:
        return ""
    if isinstance(raw_unit, (tuple, list)):
        raw_unit = raw_unit[1] if len(raw_unit) > 1 else (raw_unit[0] if raw_unit else "")
    s = str(raw_unit or "").strip()
    if not s:
        return ""
    m_kv = re.search(r"(?:khu\s*v[ựu]c|kv)\s*0*([1-9]|1[0-9])(?!\d)", s, re.IGNORECASE)
    if m_kv:
        return f"KHU VỰC {int(m_kv.group(1))}"
    m_p = re.search(r"(?:ph[òo]ng|p)\s*0*([1-9]|1[0-9])(?!\d)", s, re.IGNORECASE)
    if m_p:
        return f"PHÒNG {int(m_p.group(1))}"
    return s.upper()


def _is_valid_vks_unit_name(unit_name: str) -> bool:
    """Kiểm tra tên đơn vị sau chuẩn hóa có phải là Khu vực / Phòng hợp lệ không."""
    if not unit_name:
        return False
    u = unit_name.strip().upper()
    return bool(re.match(r"^(KHU VỰC \d+|PHÒNG \d+|VKSND TP\.HCM)$", u))


def _resolve_unit_from_filename_or_fallback(
    filename: str,
    raw_rows: list[list[Any]],
    code_list: list[str],
    source_unit_texts: list[str],
) -> tuple[str, str]:
    """
    Xác định ĐƠN VỊ theo nguyên tắc 2 tầng:
    - Tầng 1: Ưu tiên lấy từ tên file.
    - Tầng 2: Nếu tên file không hợp lệ (lưu lộn), dùng nguyên tắc chuẩn hóa cũ.
    Trả về (unit_name, warning_if_any).
    """
    base = os.path.splitext(os.path.basename(filename))[0]
    # Bỏ hậu tố giai đoạn (.DT, .TT, .ST, .PT, .TG)
    stem = re.sub(r"\.(DT|TT|ST|PT|TG)$", "", base, flags=re.IGNORECASE).strip()
    candidate = _to_short_unit(clean_vks_unit_name(stem) or stem)
    if _is_valid_vks_unit_name(candidate):
        return candidate, ""

    # Fallback Tầng 2: dùng nguyên tắc cũ trong normalizers.py
    for src_u in source_unit_texts:
        if src_u:
            u = _to_short_unit(extract_unit_from_source(src_u))
            if _is_valid_vks_unit_name(u):
                return u, f"Tên file '{os.path.basename(filename)}' không chuẩn, đã suy luận đơn vị '{u}' từ cột Đơn vị thụ lý."

    detected = _to_short_unit(detect_file_unit(filename, raw_rows))
    if _is_valid_vks_unit_name(detected):
        return detected, f"Tên file '{os.path.basename(filename)}' không chuẩn, đã suy luận đơn vị '{detected}' theo quy tắc cũ."

    for code in code_list:
        u = _to_short_unit(parse_case_code_unit(code)) or _to_short_unit(parse_tin_bao_code_unit(code))
        if _is_valid_vks_unit_name(u):
            return u, f"Tên file '{os.path.basename(filename)}' không chuẩn, đã suy luận đơn vị '{u}' từ mã '{code}'."

    return candidate or stem or "KHÔNG RÕ", f"Không nhận diện được đơn vị chuẩn từ file '{os.path.basename(filename)}'."


def _split_case_info_cell(text: Any) -> dict[str, str]:
    """Tách cột 'Thông tin vụ án' thành các trường chi tiết."""
    result = {
        "MÃ VỤ ÁN": "",
        "TÊN VỤ ÁN": "",
        "Mã số QĐ khởi tố": "",
        "Ngày ra QĐ khởi tố": "",
        "Ngày tiếp nhận hồ sơ": "",
        "Thời hạn xử lý": "",
        "Số ngày quá hạn": "",
    }
    if text is None:
        return result
    lines = [ln.strip() for ln in str(text).splitlines() if ln.strip()]
    if not lines:
        return result

    result["MÃ VỤ ÁN"] = _clean_code_token(lines[0])
    extra_title_parts: list[str] = []
    for ln in lines[1:]:
        low = ln.lower()
        if low.startswith("mã số qđ khởi tố"):
            result["Mã số QĐ khởi tố"] = ln.split(":", 1)[-1].strip() if ":" in ln else ln
        elif low.startswith("ngày ra qđ khởi tố"):
            result["Ngày ra QĐ khởi tố"] = ln.split(":", 1)[-1].strip() if ":" in ln else ln
        elif low.startswith("ngày tiếp nhận"):
            result["Ngày tiếp nhận hồ sơ"] = ln.split(":", 1)[-1].strip() if ":" in ln else ln
        elif low.startswith("thời hạn xử lý"):
            result["Thời hạn xử lý"] = ln.split(":", 1)[-1].strip() if ":" in ln else ln
        elif "quá:" in low or "quá hạn" in low:
            m = re.search(r"quá:\s*([^)]+)", ln, flags=re.IGNORECASE)
            result["Số ngày quá hạn"] = m.group(1).strip() if m else ln
        else:
            extra_title_parts.append(ln)

    result["TÊN VỤ ÁN"] = " ".join(extra_title_parts).strip()
    return result


def _parse_overdue_days(val: Any) -> int:
    """Trích xuất số ngày quá hạn dạng số nguyên từ chuỗi như '27 ngày'."""
    if val is None:
        return 0
    if isinstance(val, (int, float)):
        return int(val)
    m = re.search(r"(\d+)\s*ngày", str(val), flags=re.IGNORECASE)
    if m:
        return int(m.group(1))
    m2 = re.search(r"^\s*(\d+)\s*$", str(val))
    return int(m2.group(1)) if m2 else 0


def _iter_source_xlsx(source_path: str):
    """Duyệt tất cả file .xlsx trong thư mục hoặc file .zip, bỏ qua ~$*.xlsx và DATA TỔNG.xlsx."""
    if os.path.isfile(source_path) and source_path.lower().endswith(".zip"):
        with zipfile.ZipFile(source_path, "r") as zf:
            for info in zf.infolist():
                try:
                    decoded = info.filename.encode("cp437").decode("utf-8")
                except Exception:
                    decoded = info.filename
                base = os.path.basename(decoded)
                if not base or base.startswith("~$") or not base.lower().endswith(".xlsx"):
                    continue
                if "DATA TỔNG" in base.upper() or "DATA TONG" in base.upper():
                    continue
                yield decoded.replace("\\", "/"), zf.read(info.filename)
    elif os.path.isdir(source_path):
        for root, _, files in os.walk(source_path):
            for fn in sorted(files):
                if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                    continue
                if "DATA TỔNG" in fn.upper() or "DATA TONG" in fn.upper():
                    continue
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, source_path).replace("\\", "/")
                with open(full, "rb") as f:
                    yield rel, f.read()
    else:
        raise FileNotFoundError(f"Nguồn dữ liệu không hợp lệ: {source_path}")


def _find_header_and_rows(ws, expected_cols: tuple[str, ...]) -> tuple[list[str], list[list[Any]]]:
    """Tự động tìm dòng tiêu đề và trả về (headers, data_rows)."""
    all_rows = list(ws.iter_rows(values_only=True))
    header_idx = 0
    for idx, row in enumerate(all_rows[:10]):
        if not row:
            continue
        low_cells = [str(c).strip().lower() if c is not None else "" for c in row]
        if any(any(exp in c for c in low_cells) for exp in expected_cols) and any("stt" in c for c in low_cells):
            header_idx = idx
            break
    headers = [str(c).strip() if c is not None else f"Cột_{i+1}" for i, c in enumerate(all_rows[header_idx])]
    data = [list(r) for r in all_rows[header_idx + 1 :] if r and any(v not in (None, "") for v in r)]
    return headers, data


def scan_overdue_source(source_path: str, min_tin_bao_days: int = 15) -> OverdueDataset:
    """Quét toàn bộ thư mục hoặc file .zip chứa 4 nhóm dữ liệu quá hạn."""
    ds = OverdueDataset()
    seen_tam_giam_nc: set[str] = set()
    tg_raw_total = 0
    nt_raw_total = 0

    for rel_path, raw_bytes in _iter_source_xlsx(source_path):
        rel_upper = rel_path.upper()
        base_name = os.path.basename(rel_path)
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        try:
            ws = wb.active
            # 1. NGUỒN TIN
            if "NGUỒN TIN" in rel_upper or "NGUON TIN" in rel_upper or "TIN BÁO" in rel_upper:
                headers, rows = _find_header_and_rows(ws, ("mã tin báo",))
                if not ds.nguon_tin_headers:
                    ds.nguon_tin_headers = headers
                nt_raw_total += len(rows)
                qh_idx = next((i for i, h in enumerate(headers) if "quá hạn" in h.lower()), 6)
                dv_idx = next((i for i, h in enumerate(headers) if "đơn vị" in h.lower()), 11)
                ma_idx = next((i for i, h in enumerate(headers) if "mã tin báo" in h.lower()), 1)

                for r in rows:
                    days = _parse_overdue_days(r[qh_idx] if qh_idx < len(r) else None)
                    if days < min_tin_bao_days:
                        continue
                    code = _clean_code_token(r[ma_idx] if ma_idx < len(r) else "")
                    raw_dv = str(r[dv_idx] or "") if dv_idx < len(r) else ""
                    unit = (
                        _to_short_unit(extract_unit_from_source(raw_dv))
                        or _to_short_unit(parse_tin_bao_code_unit(code))
                        or _to_short_unit(clean_vks_unit_name(raw_dv))
                    )
                    rec = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
                    rec["__UNIT__"] = unit
                    rec["__CODE__"] = code
                    rec["__SOURCE_FILE__"] = rel_path
                    ds.nguon_tin_rows.append(rec)

            # 2. TẠM GIỮ
            elif "TẠM GIỮ" in rel_upper or "TAM GIU" in rel_upper:
                headers, rows = _find_header_and_rows(ws, ("họ tên", "thời gian giam giữ"))
                if not ds.tam_giu_headers:
                    ds.tam_giu_headers = headers
                dv_idx = next((i for i, h in enumerate(headers) if "đơn vị" in h.lower()), -1)
                va_idx = next((i for i, h in enumerate(headers) if "mã vụ án" in h.lower()), -1)
                bc_idx = next((i for i, h in enumerate(headers) if "mã bị can" in h.lower()), -1)
                nc_idx = next((i for i, h in enumerate(headers) if "người bị giam giữ" in h.lower()), -1)

                src_units = [str(r[dv_idx] or "") for r in rows if 0 <= dv_idx < len(r)]
                codes = [str(r[va_idx] or "") for r in rows if 0 <= va_idx < len(r)]
                unit, warn = _resolve_unit_from_filename_or_fallback(base_name, rows, codes, src_units)
                if warn:
                    ds.warnings.append(warn)

                for r in rows:
                    rec = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
                    rec["__UNIT__"] = unit
                    rec["__LOAI__"] = "Tạm giữ"
                    rec["__CODES__"] = [
                        _clean_code_token(r[idx] if 0 <= idx < len(r) else "")
                        for idx in (nc_idx, bc_idx, va_idx)
                    ]
                    rec["__SOURCE_FILE__"] = rel_path
                    ds.tam_giu_rows.append(rec)

            # 3. TẠM GIAM
            elif "TẠM GIAM" in rel_upper or "TAM GIAM" in rel_upper or base_name.upper().endswith(".TG.XLSX"):
                headers, rows = _find_header_and_rows(ws, ("họ tên", "bpnc"))
                if not ds.tam_giam_headers:
                    ds.tam_giam_headers = headers
                tg_raw_total += len(rows)
                dv_idx = next((i for i, h in enumerate(headers) if "đơn vị" in h.lower()), -1)
                gd_idx = next((i for i, h in enumerate(headers) if "giai đoạn" in h.lower()), 4)
                va_idx = next((i for i, h in enumerate(headers) if "mã vụ án" in h.lower()), -1)
                bc_idx = next((i for i, h in enumerate(headers) if "mã bị can" in h.lower()), -1)
                nc_idx = next((i for i, h in enumerate(headers) if "người bị giam giữ" in h.lower()), -1)

                src_units = [str(r[dv_idx] or "") for r in rows if 0 <= dv_idx < len(r)]
                codes = [str(r[va_idx] or "") for r in rows if 0 <= va_idx < len(r)]
                unit, warn = _resolve_unit_from_filename_or_fallback(base_name, rows, codes, src_units)
                if warn:
                    ds.warnings.append(warn)

                for r in rows:
                    nc_code = _clean_code_token(r[nc_idx] if 0 <= nc_idx < len(r) else "")
                    if nc_code in seen_tam_giam_nc:
                        continue
                    seen_tam_giam_nc.add(nc_code)
                    rec = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
                    rec["__UNIT__"] = unit
                    rec["__STAGE__"] = str(r[gd_idx] or "").strip() if 0 <= gd_idx < len(r) else ""
                    rec["__LOAI__"] = "Tạm giam"
                    rec["__CODES__"] = [
                        _clean_code_token(r[idx] if 0 <= idx < len(r) else "")
                        for idx in (nc_idx, bc_idx, va_idx)
                    ]
                    rec["__SOURCE_FILE__"] = rel_path
                    ds.tam_giam_rows.append(rec)

            # 4. DATA VỤ ÁN
            elif "DATA VA" in rel_upper or re.search(r"\.(DT|TT|ST|PT)\.XLSX$", base_name, re.IGNORECASE):
                headers, rows = _find_header_and_rows(ws, ("thông tin vụ án",))
                if not ds.vu_an_raw_headers:
                    ds.vu_an_raw_headers = headers
                info_idx = next((i for i, h in enumerate(headers) if "thông tin vụ án" in h.lower()), 1)
                status_idx = next((i for i, h in enumerate(headers) if "trạng thái vụ án" in h.lower()), 6)

                m_stage = re.search(r"\.(DT|TT|ST|PT)\.XLSX$", base_name, re.IGNORECASE)
                stage_from_file = STAGE_MAP.get(m_stage.group(1).upper(), "") if m_stage else ""

                codes = [
                    _split_case_info_cell(r[info_idx] if info_idx < len(r) else "")["MÃ VỤ ÁN"]
                    for r in rows
                ]
                unit, warn = _resolve_unit_from_filename_or_fallback(base_name, rows, codes, [])
                if warn:
                    ds.warnings.append(warn)

                for r in rows:
                    split_info = _split_case_info_cell(r[info_idx] if info_idx < len(r) else "")
                    stage = stage_from_file
                    if not stage and 0 <= status_idx < len(r) and r[status_idx]:
                        stage = str(r[status_idx]).split(":", 1)[0].strip()
                    rec = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
                    rec.update(split_info)
                    rec["__UNIT__"] = unit
                    rec["__STAGE__"] = stage
                    rec["__CODE__"] = split_info["MÃ VỤ ÁN"]
                    rec["__SOURCE_FILE__"] = rel_path
                    ds.vu_an_rows.append(rec)
        finally:
            wb.close()

    ds.stats = {
        "vu_an_count": len(ds.vu_an_rows),
        "tam_giu_count": len(ds.tam_giu_rows),
        "tam_giam_raw": tg_raw_total,
        "tam_giam_count": len(ds.tam_giam_rows),
        "nguon_tin_raw": nt_raw_total,
        "nguon_tin_count": len(ds.nguon_tin_rows),
    }
    return ds


def _match_explanation(codes: list[str], explanation_map: dict[str, ExplanationEntry]) -> ExplanationEntry | None:
    """Tìm bản ghi giải trình khớp với danh sách mã ưu tiên."""
    for c in codes:
        for k in _code_lookup_keys(c):
            if k in explanation_map:
                return explanation_map[k]
    return None


def reconcile_overdue_dataset(dataset: OverdueDataset, explanation_map: dict[str, ExplanationEntry]) -> OverdueDataset:
    """Đối chiếu cả 4 nhóm dữ liệu với File giải trình và gắn NOTE GIẢI TRÌNH."""
    for rec in dataset.vu_an_rows:
        matched = _match_explanation([rec.get("__CODE__", "")], explanation_map)
        rec["NOTE GIẢI TRÌNH"] = "ĐÃ GIẢI TRÌNH" if matched else "QUÁ HẠN"
        rec["MÔ TẢ LỖI"] = matched.description if matched else ""
        rec["NGÀY CẬP NHẬT"] = matched.updated_date if matched else ""

    for rec in dataset.tam_giu_rows:
        matched = _match_explanation(rec.get("__CODES__", []), explanation_map)
        rec["NOTE GIẢI TRÌNH"] = "ĐÃ GIẢI TRÌNH" if matched else "QUÁ HẠN"
        rec["MÔ TẢ LỖI"] = matched.description if matched else ""
        rec["NGÀY CẬP NHẬT"] = matched.updated_date if matched else ""

    for rec in dataset.tam_giam_rows:
        matched = _match_explanation(rec.get("__CODES__", []), explanation_map)
        rec["NOTE GIẢI TRÌNH"] = "ĐÃ GIẢI TRÌNH" if matched else "QUÁ HẠN"
        rec["MÔ TẢ LỖI"] = matched.description if matched else ""
        rec["NGÀY CẬP NHẬT"] = matched.updated_date if matched else ""

    for rec in dataset.nguon_tin_rows:
        matched = _match_explanation([rec.get("__CODE__", "")], explanation_map)
        rec["NOTE GIẢI TRÌNH"] = "ĐÃ GIẢI TRÌNH" if matched else "QUÁ HẠN"
        rec["MÔ TẢ LỖI"] = matched.description if matched else ""
        rec["NGÀY CẬP NHẬT"] = matched.updated_date if matched else ""

    return dataset


ROLE_COLUMNS = [
    "Lãnh đạo Viện (PVT)",
    "Trưởng phòng (TP)",
    "Phó Trưởng phòng (PTP)",
    "Kiểm sát viên (KSV)",
    "Chuyên viên (CV)",
]

_ROLE_ALIASES: dict[str, str] = {
    "lãnh đạo viện": "Lãnh đạo Viện (PVT)",
    "lanh dao vien": "Lãnh đạo Viện (PVT)",
    "phó viện trưởng": "Lãnh đạo Viện (PVT)",
    "pho vien truong": "Lãnh đạo Viện (PVT)",
    "viện trưởng": "Lãnh đạo Viện (PVT)",
    "vien truong": "Lãnh đạo Viện (PVT)",
    "pvt": "Lãnh đạo Viện (PVT)",
    "lđv": "Lãnh đạo Viện (PVT)",
    "ldv": "Lãnh đạo Viện (PVT)",
    "trưởng phòng": "Trưởng phòng (TP)",
    "truong phong": "Trưởng phòng (TP)",
    "tp": "Trưởng phòng (TP)",
    "phó trưởng phòng": "Phó Trưởng phòng (PTP)",
    "pho truong phong": "Phó Trưởng phòng (PTP)",
    "ptp": "Phó Trưởng phòng (PTP)",
    "kiểm sát viên": "Kiểm sát viên (KSV)",
    "kiem sat vien": "Kiểm sát viên (KSV)",
    "ksv": "Kiểm sát viên (KSV)",
    "chuyên viên": "Chuyên viên (CV)",
    "chuyen vien": "Chuyên viên (CV)",
    "cv": "Chuyên viên (CV)",
}


def _strip_accents(text: str) -> str:
    s = unicodedata.normalize("NFD", str(text or ""))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D")


def _clean_officer_name(raw: str) -> str:
    s = unicodedata.normalize("NFC", str(raw or "")).strip()
    s = re.sub(r"\s*\(\s*\d+\s*\)\s*$", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def normalize_role_column(raw_role: str) -> str:
    """Chuẩn hóa tên chức vụ sang đúng 1 trong 5 cột vai trò."""
    s = unicodedata.normalize("NFC", str(raw_role or "")).strip()
    if s in ROLE_COLUMNS:
        return s
    key = re.sub(r"\s+", " ", s.lower())
    if key in _ROLE_ALIASES:
        return _ROLE_ALIASES[key]
    key_no_acc = _strip_accents(key)
    if key_no_acc in _ROLE_ALIASES:
        return _ROLE_ALIASES[key_no_acc]
    if "trưởng phòng" in key or "truong phong" in key_no_acc:
        if "phó" in key or "pho" in key_no_acc:
            return "Phó Trưởng phòng (PTP)"
        return "Trưởng phòng (TP)"
    if "lãnh đạo" in key or "lanh dao" in key_no_acc or "viện trưởng" in key or "vien truong" in key_no_acc:
        return "Lãnh đạo Viện (PVT)"
    if "kiểm sát" in key or "kiem sat" in key_no_acc:
        return "Kiểm sát viên (KSV)"
    if "chuyên viên" in key or "chuyen vien" in key_no_acc:
        return "Chuyên viên (CV)"
    return ""


DEFAULT_STAFF_ROSTER: dict[str, str] = {
    "Nguyễn Quỳnh Lan": "Trưởng phòng (TP)",
    "Nguyễn Quang Duyệt": "Phó Trưởng phòng (PTP)",
    "Đỗ Tất Minh Tuấn": "Phó Trưởng phòng (PTP)",
    "Nguyễn Duy Thạch": "Phó Trưởng phòng (PTP)",
    "Đào Thị Hồng Vân": "Phó Trưởng phòng (PTP)",
    "Trần Tấn Lập": "Phó Trưởng phòng (PTP)",
    "Lê Thị Yến Như": "Kiểm sát viên (KSV)",
    "Nguyễn Thanh Thuận": "Kiểm sát viên (KSV)",
    "Bùi Thị Hương Liễu": "Kiểm sát viên (KSV)",
    "Trần Thị Cẩm Anh": "Kiểm sát viên (KSV)",
    "Huỳnh Thị Lệ Thanh": "Kiểm sát viên (KSV)",
    "Lê Minh Xuân": "Chuyên viên (CV)",
    "Lại Thế Mạnh": "Kiểm sát viên (KSV)",
    "Nguyễn Thị Thanh Hải": "Kiểm sát viên (KSV)",
    "Hoàng Thị Thảo": "Kiểm sát viên (KSV)",
    "Hoàng Thị Hải": "Kiểm sát viên (KSV)",
    "Tạ Duy Biên": "Kiểm sát viên (KSV)",
    "Hoàng Thị Thanh Hà": "Kiểm sát viên (KSV)",
    "Lê Ngọc Ấn": "Kiểm sát viên (KSV)",
    "Nguyễn Thị Thương": "Kiểm sát viên (KSV)",
    "Nguyễn Thị Anh Thơ": "Kiểm sát viên (KSV)",
    "Trần Quang Trung": "Kiểm sát viên (KSV)",
    "Quang Trương Khánh Ly": "Chuyên viên (CV)",
    "Nguyễn Thị Huệ": "Kiểm sát viên (KSV)",
    "Nguyễn Kim Kỳ Anh": "Kiểm sát viên (KSV)",
    "Hồ Thị Ngọc Thu": "Chuyên viên (CV)",
    "Lê Hoàng Di Linh": "Kiểm sát viên (KSV)",
    "Lương Thị Ngọc Bích": "Kiểm sát viên (KSV)",
    "Đỗ Trần Hồng Ánh": "Chuyên viên (CV)",
    "Phan Trung Hải": "Kiểm sát viên (KSV)",
    "Từ Ngọc Khánh Linh": "Chuyên viên (CV)",
    "Phạm Văn Toán": "Chuyên viên (CV)",
    "Phạm Văn Út": "Kiểm sát viên (KSV)",
    "Trần Thị Hương Lan": "Kiểm sát viên (KSV)",
    "Cao Đoàn Lê": "Kiểm sát viên (KSV)",
    "Nguyễn Phúc Hoàng Hiệp": "Chuyên viên (CV)",
    "Phạm Đăng Huy Phúc": "Chuyên viên (CV)",
    "Nguyễn Thị Phượng": "Chuyên viên (CV)",
    "Trần Thanh Hải": "Chuyên viên (CV)",
    "Bùi Ngọc Long": "Kiểm sát viên (KSV)",
    "Nguyễn Đinh Vĩnh Kỳ": "Chuyên viên (CV)",
    "Lê Phúc Phương Thảo": "Chuyên viên (CV)",
    "Lê Nguyễn Trang Thy": "Chuyên viên (CV)",
    "Võ Kế Út": "Kiểm sát viên (KSV)",
    "Đào Vĩnh Thanh Thảo": "Chuyên viên (CV)",
    "Khuất Thị Thu Hà": "Kiểm sát viên (KSV)",
    "Trần Quang Minh Bình": "Kiểm sát viên (KSV)",
    "Vũ Lộc Linh": "Chuyên viên (CV)",
    "Nguyễn Hữu Đạt": "Kiểm sát viên (KSV)",
    "Trương Thị Lan Anh": "Kiểm sát viên (KSV)",
    "Nguyễn Võ Tới": "Kiểm sát viên (KSV)",
    "Nguyễn Xuân Hoàng": "Chuyên viên (CV)",
    "Lê Trung Tuấn": "Kiểm sát viên (KSV)",
    "Võ Thành Đủ": "Kiểm sát viên (KSV)",
    "Dương Mai Ngọc": "Chuyên viên (CV)",
    "Bùi Xuân Thái": "Lãnh đạo Viện (PVT)",
    "Võ Quang Huy": "Lãnh đạo Viện (PVT)",
}


def get_app_data_dir() -> str:
    """Thư mục lưu file cấu hình/cache (cạnh file .exe hoặc thư mục gốc dự án)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_default_ksv_cache_path() -> str:
    return os.path.join(get_app_data_dir(), "ksv_lookup_cache.json")


def get_default_staff_roster_path() -> str:
    return os.path.join(get_app_data_dir(), "staff_roster.json")


def load_staff_roster(roster_path: str | None = None) -> dict[str, str]:
    """Đọc danh sách cán bộ từ staff_roster.json (nếu chưa có thì dùng DEFAULT_STAFF_ROSTER)."""
    path = roster_path or get_default_staff_roster_path()
    if os.path.isfile(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and data:
                cleaned: dict[str, str] = {}
                for k, v in data.items():
                    name = _clean_officer_name(k)
                    role = normalize_role_column(v)
                    if name and role:
                        cleaned[name.title() if name.isupper() else name] = role
                if cleaned:
                    return cleaned
        except Exception:
            pass
    return dict(DEFAULT_STAFF_ROSTER)


def save_staff_roster(roster: dict[str, str], roster_path: str | None = None) -> str:
    path = roster_path or get_default_staff_roster_path()
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(roster, f, ensure_ascii=False, indent=2)
    return path


def import_staff_roster_from_xlsx(filepath: str, roster_path: str | None = None) -> dict[str, str]:
    """Nạp danh sách 57 cán bộ (Họ và tên | Chức vụ) từ file Excel và lưu staff_roster.json."""
    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    roster: dict[str, str] = {}
    try:
        for ws in wb.worksheets:
            name_col = None
            role_col = None
            for row in ws.iter_rows(values_only=True):
                vals = [str(c).strip() if c is not None else "" for c in row]
                if not any(vals):
                    continue
                lows = [v.lower() for v in vals]
                if name_col is None or role_col is None:
                    for idx, lv in enumerate(lows):
                        if any(k in lv for k in ("họ và tên", "họ tên", "tên cán bộ", "cán bộ", "họ_tên")):
                            name_col = idx
                        elif any(k in lv for k in ("chức vụ", "vai trò", "chức danh")):
                            role_col = idx
                    if name_col is not None and role_col is not None:
                        continue
                    # Nếu sheet không có header rõ ràng nhưng có 2 cột (tên, chức vụ)
                    if len(vals) >= 2 and normalize_role_column(vals[1]):
                        name_col, role_col = 0, 1
                    else:
                        continue
                if max(name_col, role_col) >= len(vals):
                    continue
                raw_name = _clean_officer_name(vals[name_col])
                raw_role = normalize_role_column(vals[role_col])
                if raw_name and raw_role and raw_name.lower() not in ("họ và tên", "họ tên"):
                    canon = raw_name.title() if raw_name.isupper() else raw_name
                    roster[canon] = raw_role
            if roster:
                break
    finally:
        wb.close()

    if roster:
        save_staff_roster(roster, roster_path=roster_path)
    return roster


def _load_json_cache_file(path: str) -> dict[str, list[str]]:
    if not path or not os.path.isfile(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return {}
        out: dict[str, list[str]] = {}
        for k, v in data.items():
            ck = _canonical_code_key(k)
            if ck and isinstance(v, list):
                names = [_clean_officer_name(x) for x in v if _clean_officer_name(x)]
                if names:
                    out[ck] = names
        return out
    except Exception:
        return {}


def load_ksv_cache(cache_path: str | None = None) -> dict[str, list[str]]:
    if cache_path is not None:
        return _load_json_cache_file(cache_path)
    bundled_path = ""
    try:
        from qlahs_app.config import get_resource_path

        candidate = get_resource_path(os.path.join("qlahs_app", "default_ksv_cache.json"))
        if candidate and os.path.isfile(candidate):
            bundled_path = candidate
    except Exception:
        bundled_path = ""
    if not bundled_path:
        bundled_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "default_ksv_cache.json")
    out = _load_json_cache_file(bundled_path)
    user_cache = _load_json_cache_file(get_default_ksv_cache_path())
    out.update(user_cache)
    return out


def save_ksv_cache(cache: dict[str, list[str]], cache_path: str | None = None) -> str:
    path = cache_path or get_default_ksv_cache_path()
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    normalized_cache = {(_canonical_code_key(k) or k): v for k, v in cache.items()}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(normalized_cache, f, ensure_ascii=False, indent=2)
    return path


_CASE_CODE_IN_TEXT_RE = re.compile(r"\b((?:VA|NC|TB)_[A-Z0-9._-]+)\b", re.IGNORECASE)
_OFFICER_SPLIT_RE = re.compile(r"(?://|[\r\n,;])+")
_PREFIX_OFFICER_RE = re.compile(
    r"(?<!\w)(PVT|LĐV|LDV|TP|PTP|KSV|CV)\s*[:\-]?\s*([^\s,;()\[\]/]+)",
    re.IGNORECASE,
)


def _split_officer_tokens(raw_text: Any) -> list[str]:
    """Tách danh sách tên cán bộ theo '//', xuống dòng (Alt+Enter), dấu phẩy hoặc chấm phẩy."""
    if raw_text is None:
        return []
    text = str(raw_text).strip()
    if not text:
        return []
    tokens: list[str] = []
    for part in _OFFICER_SPLIT_RE.split(text):
        nm = _clean_officer_name(part)
        if nm:
            tokens.append(nm)
    return tokens


def _build_roster_index(
    roster: dict[str, str],
) -> tuple[dict[str, tuple[str, str]], dict[str, list[tuple[str, str]]]]:
    """Tạo chỉ mục tra cứu nhanh theo họ tên thường và theo tên ngắn cuối."""
    roster_by_lower: dict[str, tuple[str, str]] = {}
    last_name_map: dict[str, list[tuple[str, str]]] = {}
    for raw_name, raw_role in roster.items():
        canon = _clean_officer_name(raw_name)
        role_col = normalize_role_column(raw_role)
        if not canon or not role_col:
            continue
        roster_by_lower[canon.lower()] = (canon, role_col)
        last_tok = canon.split()[-1].lower()
        last_name_map.setdefault(last_tok, []).append((canon, role_col))
    return roster_by_lower, last_name_map


def parse_copy_tay_file(filepath: str, staff_roster: dict[str, str] | None = None) -> dict[str, list[str]]:
    """
    Đọc File Copy Tay lấy tên KSV (.xlsx):
    Hỗ trợ 3 định dạng:
      1. Bảng QLAHS copy tay nhiều dòng gộp (STT, Thông tin vụ án, ..., Cán bộ, ...)
      2. Bảng đơn giản có cột MÃ VỤ ÁN + Kiểm sát viên/Cán bộ
      3. Sheet 'Tổng' (STT | Mã vụ án | Thụ lý | KSV | ... | Tên vụ án):
         khác vai trò (CV + KSV) giữ cả 2; cùng vai trò KSV ưu tiên lấy cột KSV.
    Trả về dict: {MÃ_VỤ_ÁN_CHUẨN: [danh sách tên cán bộ theo thứ tự]}.
    """
    roster = staff_roster if staff_roster is not None else load_staff_roster()
    roster_role_by_lower, _ = _build_roster_index(roster)

    def _extract_roster_names(raw_text: str) -> list[tuple[str, str]]:
        found: list[tuple[str, str]] = []
        for nm in _split_officer_tokens(raw_text):
            hit = roster_role_by_lower.get(nm.lower())
            if hit and hit not in found:
                found.append(hit)
        return found

    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    qlahs_result: dict[str, list[str]] = {}
    tong_result: dict[str, list[str]] = {}
    try:
        for ws in wb.worksheets:
            info_col: int | None = None
            code_col: int | None = None
            officer_col: int | None = None
            thu_ly_col: int | None = None
            ksv_col: int | None = None
            is_tong_layout = False
            current_code = ""

            for row in ws.iter_rows(values_only=True):
                vals = [unicodedata.normalize("NFC", str(c)).strip() if c is not None else "" for c in row]
                if not any(vals):
                    current_code = ""
                    continue

                lows = [v.lower() for v in vals]
                has_info_hdr = any("thông tin vụ án" in lv for lv in lows)
                has_code_hdr = any(lv in ("mã vụ án", "mã số vụ án", "mã vụ việc") for lv in lows)
                has_thu_ly_hdr = any(lv in ("thụ lý", "cán bộ thụ lý") for lv in lows)
                has_ksv_hdr = any(lv in ("ksv", "kiểm sát viên") for lv in lows)

                if has_code_hdr and has_thu_ly_hdr and has_ksv_hdr:
                    is_tong_layout = True
                    for idx, lv in enumerate(lows):
                        if lv in ("mã vụ án", "mã số vụ án", "mã vụ việc"):
                            code_col = idx
                        elif lv in ("thụ lý", "cán bộ thụ lý"):
                            thu_ly_col = idx
                        elif lv in ("ksv", "kiểm sát viên"):
                            ksv_col = idx
                    current_code = ""
                    continue

                has_off_hdr = any(
                    lv in ("cán bộ", "kiểm sát viên", "cán bộ giải quyết", "ksv")
                    or "cán bộ" in lv
                    or "kiểm sát viên" in lv
                    for lv in lows
                )
                if (has_info_hdr or has_code_hdr) and has_off_hdr:
                    is_tong_layout = False
                    for idx, lv in enumerate(lows):
                        if "thông tin vụ án" in lv:
                            info_col = idx
                        elif lv in ("mã vụ án", "mã số vụ án", "mã vụ việc"):
                            code_col = idx
                        elif (
                            lv in ("cán bộ", "kiểm sát viên", "cán bộ giải quyết", "ksv")
                            or "cán bộ" in lv
                            or "kiểm sát viên" in lv
                        ):
                            officer_col = idx
                    current_code = ""
                    continue

                if is_tong_layout:
                    if code_col is None or code_col >= len(vals):
                        continue
                    cell_code = vals[code_col]
                    m_code = _CASE_CODE_IN_TEXT_RE.search(cell_code)
                    ck = _canonical_code_key(m_code.group(1) if m_code else cell_code)
                    if not ck:
                        continue

                    ksv_hits = _extract_roster_names(vals[ksv_col] if ksv_col is not None and ksv_col < len(vals) else "")
                    tl_hits = _extract_roster_names(vals[thu_ly_col] if thu_ly_col is not None and thu_ly_col < len(vals) else "")
                    has_ksv_role_in_ksv_col = any(role == "Kiểm sát viên (KSV)" for _, role in ksv_hits)

                    merged_names: list[str] = []
                    seen_lower: set[str] = set()
                    # Giữ toàn bộ cán bộ ở cột KSV trước
                    for canon, _ in ksv_hits:
                        if canon.lower() not in seen_lower:
                            merged_names.append(canon)
                            seen_lower.add(canon.lower())
                    # Cột Thụ lý: khác vai trò KSV thì giữ; cùng vai trò KSV thì chỉ lấy nếu cột KSV chưa có KSV
                    for canon, role in tl_hits:
                        if role == "Kiểm sát viên (KSV)" and has_ksv_role_in_ksv_col:
                            continue
                        if canon.lower() not in seen_lower:
                            merged_names.append(canon)
                            seen_lower.add(canon.lower())

                    if merged_names and ck not in tong_result:
                        tong_result[ck] = merged_names
                    continue

                if officer_col is None or (info_col is None and code_col is None):
                    continue

                target_col = code_col if code_col is not None else info_col
                cell_code_text = vals[target_col] if target_col is not None and target_col < len(vals) else ""
                m_code = _CASE_CODE_IN_TEXT_RE.search(cell_code_text)
                if m_code:
                    current_code = _canonical_code_key(m_code.group(1))
                    if current_code not in qlahs_result:
                        qlahs_result[current_code] = []

                if not current_code or officer_col >= len(vals):
                    continue

                off_text = vals[officer_col]
                if not off_text:
                    continue

                extracted_names: list[str] = []
                m_label = re.match(r"^(?:cán bộ giải quyết|cán bộ thụ lý|cán bộ kiểm sát|kiểm sát viên)\s*:\s*(.+)$", off_text, re.IGNORECASE)
                if m_label:
                    extracted_names.extend(_split_officer_tokens(m_label.group(1)))
                elif code_col is not None and not off_text.lower().startswith("cán bộ"):
                    extracted_names.extend(_split_officer_tokens(off_text))

                if extracted_names:
                    existing = qlahs_result.setdefault(current_code, [])
                    seen_lower = {x.lower() for x in existing}
                    for nm in extracted_names:
                        if nm.lower() not in seen_lower:
                            existing.append(nm)
                            seen_lower.add(nm.lower())
    finally:
        wb.close()

    # Hợp nhất: QLAHS chuẩn ưu tiên cao hơn Sheet Tổng
    merged: dict[str, list[str]] = {k: v for k, v in tong_result.items() if v}
    for k, v in qlahs_result.items():
        if v:
            merged[k] = v
    return merged


def _extract_officers_from_case_text(
    text: str,
    roster_by_lower: dict[str, tuple[str, str]],
    last_name_map: dict[str, list[tuple[str, str]]],
) -> list[tuple[str, str]]:
    """
    Tầng 3 fallback: trích xuất tên cán bộ từ TÊN VỤ ÁN khi khớp với staff_roster.
    Tránh bắt nhầm tên ngắn mơ hồ (vd: 'CV Linh' khi có nhiều người tên Linh).
    """
    clean_text = unicodedata.normalize("NFC", str(text or "")).strip()
    if not clean_text:
        return []

    found: list[tuple[str, str]] = []
    seen: set[str] = set()
    low_text = clean_text.lower()

    # 1. Khớp đầy đủ họ tên trong staff_roster (ưu tiên tên dài trước)
    for norm_name, (canon_name, role_col) in sorted(roster_by_lower.items(), key=lambda x: len(x[0]), reverse=True):
        pattern = r"(?<!\w)" + re.escape(norm_name) + r"(?!\w)"
        if re.search(pattern, low_text):
            if canon_name.lower() not in seen:
                found.append((canon_name, role_col))
                seen.add(canon_name.lower())

    # 2. Khớp dạng tiền tố vai trò + tên ngắn duy nhất (vd: 'KSV Thương', 'CV Linh')
    for m in _PREFIX_OFFICER_RE.finditer(clean_text):
        raw_prefix = m.group(1)
        token = _clean_officer_name(m.group(2).rstrip(".:;")).lower()
        if not token or token not in last_name_map:
            continue
        candidates = last_name_map[token]
        pref_role = normalize_role_column(raw_prefix)
        if pref_role:
            role_filtered = [c for c in candidates if c[1] == pref_role]
            if not role_filtered:
                continue
            candidates = role_filtered
        # Chỉ nhận nếu tên ngắn là duy nhất (không mơ hồ)
        if len(candidates) == 1:
            canon_name, role_col = candidates[0]
            if canon_name.lower() not in seen:
                found.append((canon_name, role_col))
                seen.add(canon_name.lower())

    return found


def _is_phong_2_unit(unit: str) -> bool:
    """Kiểm tra đơn vị có phải Phòng 2 hay không."""
    u = str(unit or "").strip()
    if not u:
        return False
    if clean_vks_unit_name(u) == "Phòng 2 - VKSND TP.HCM":
        return True
    low = u.lower()
    return bool(re.search(r"(?:phòng\s*2|p\.?\s*2)\b", low))


def enrich_vu_an_officers(
    dataset: OverdueDataset,
    staff_roster: dict[str, str] | None = None,
    copy_tay_map: dict[str, list[str]] | None = None,
    cache_path: str | None = None,
) -> OverdueDataset:
    """
    Bổ sung 5 cột vai trò cán bộ vào dataset.vu_an_rows theo 3 tầng:
      Tầng 1: File Copy Tay lấy tên KSV (cập nhật cache)
      Tầng 2: ksv_lookup_cache.json
      Tầng 3: Tách từ TÊN VỤ ÁN
    Chỉ áp dụng cho các vụ án thuộc Phòng 2 (Phòng 2 - VKSND TP.HCM) và
    chỉ điền những người có mặt trong staff_roster (ngoài danh sách thì để trống).
    """
    roster = staff_roster if staff_roster is not None else load_staff_roster()
    roster_by_lower, last_name_map = _build_roster_index(roster)

    cache = load_ksv_cache(cache_path)
    cache_dirty = False
    discrepancies: list[dict[str, Any]] = []
    seen_disc: set[tuple[str, str, str]] = set()

    def _add_discrepancy(
        code_val: str,
        unit_val: str,
        chosen_src: str,
        chosen_names: list[str],
        other_src: str,
        other_names: list[str],
        case_title: str,
    ) -> None:
        ident = code_val.strip() if code_val and code_val.strip() else f"__ROW__:{unit_val}:{case_title}"
        key = (ident, chosen_src, other_src)
        if key in seen_disc:
            return
        seen_disc.add(key)
        discrepancies.append({
            "MÃ VỤ ÁN": code_val,
            "ĐƠN VỊ": unit_val,
            "NGUỒN ĐÃ CHỌN": chosen_src,
            "CÁN BỘ ĐÃ CHỌN": ", ".join(chosen_names),
            "NGUỒN SAI LỆCH": other_src,
            "CÁN BỘ SAI LỆCH": ", ".join(other_names),
            "TÊN VỤ ÁN": case_title,
        })

    # Lưu bản sao cache trước khi ghi đè từ Copy Tay để phát hiện sai lệch
    prev_cache_snapshot = {k: list(v) for k, v in cache.items()}

    # Chuẩn hóa khóa Copy Tay không phân biệt hoa thường và lưu vào cache
    norm_copy_tay: dict[str, list[str]] | None = None
    if copy_tay_map:
        norm_copy_tay = {}
        for raw_code, raw_names in copy_tay_map.items():
            ck = _canonical_code_key(raw_code)
            if not ck or not raw_names:
                continue
            norm_copy_tay[ck] = raw_names
            canon_list: list[str] = []
            seen_canon: set[str] = set()
            for nm in raw_names:
                hit = roster_by_lower.get(_clean_officer_name(nm).lower())
                if hit and hit[0] not in seen_canon:
                    canon_list.append(hit[0])
                    seen_canon.add(hit[0])
            if canon_list and cache.get(ck) != canon_list:
                cache[ck] = canon_list
                cache_dirty = True

    def _lookup_map(mapping: dict[str, list[str]] | None, code: str) -> list[str] | None:
        if not mapping or not code:
            return None
        for k in _code_lookup_keys(code):
            if k in mapping:
                return mapping[k]
        return None

    matched_cases = 0
    p2_total = 0
    for rec in dataset.vu_an_rows:
        for col in ROLE_COLUMNS:
            rec[col] = ""

        if not _is_phong_2_unit(rec.get("__UNIT__", "")):
            continue
        p2_total += 1

        code = _canonical_code_key(rec.get("__CODE__", "") or rec.get("MÃ VỤ ÁN", ""))
        unit_name = rec.get("__UNIT__", "")
        case_text = rec.get("TÊN VỤ ÁN", "") or rec.get("Thông tin vụ án", "")
        resolved: list[tuple[str, str]] = []
        chosen_source = ""

        # Tầng 1: Copy Tay
        ct_names = _lookup_map(norm_copy_tay, code)
        if ct_names:
            chosen_source = "File Copy Tay"
            for nm in ct_names:
                hit = roster_by_lower.get(_clean_officer_name(nm).lower())
                if hit:
                    resolved.append(hit)
            prev_cached = _lookup_map(prev_cache_snapshot, code)
            if prev_cached and resolved:
                prev_ksv = {
                    hit[0]
                    for x in prev_cached
                    for hit in [roster_by_lower.get(_clean_officer_name(x).lower())]
                    if hit and hit[1] == "Kiểm sát viên (KSV)"
                }
                chosen_ksv = {c for c, r in resolved if r == "Kiểm sát viên (KSV)"}
                if prev_ksv and chosen_ksv and chosen_ksv != prev_ksv:
                    _add_discrepancy(
                        code, unit_name, "File Copy Tay", sorted(chosen_ksv),
                        "Kho Cache KSV", sorted(prev_ksv), case_text,
                    )
            if code:
                canon_list = [c for c, _ in resolved]
                if canon_list and cache.get(code) != canon_list:
                    cache[code] = canon_list
                    cache_dirty = True
        else:
            # Tầng 2: Cache
            cached_names = _lookup_map(cache, code)
            if cached_names:
                chosen_source = "Kho Cache KSV"
                for nm in cached_names:
                    hit = roster_by_lower.get(_clean_officer_name(nm).lower())
                    if hit:
                        resolved.append(hit)
            else:
                # Tầng 3: Fallback từ TÊN VỤ ÁN
                chosen_source = "TÊN VỤ ÁN"
                resolved = _extract_officers_from_case_text(case_text, roster_by_lower, last_name_map)

        # Kiểm tra sai lệch giữa nguồn đã chọn (Tầng 1/2) với tên trong TÊN VỤ ÁN
        if resolved and chosen_source in ("File Copy Tay", "Kho Cache KSV") and case_text:
            text_resolved = _extract_officers_from_case_text(case_text, roster_by_lower, last_name_map)
            if text_resolved:
                chosen_ksv = {c for c, r in resolved if r == "Kiểm sát viên (KSV)"}
                text_ksv = {c for c, r in text_resolved if r == "Kiểm sát viên (KSV)"}
                if chosen_ksv and text_ksv and chosen_ksv != text_ksv:
                    _add_discrepancy(
                        code, unit_name, chosen_source, sorted(chosen_ksv),
                        "TÊN VỤ ÁN", sorted(text_ksv), case_text,
                    )

        if resolved:
            by_role: dict[str, list[str]] = {c: [] for c in ROLE_COLUMNS}
            for canon_name, role_col in resolved:
                if canon_name not in by_role[role_col]:
                    by_role[role_col].append(canon_name)
            has_any = False
            for role_col, names in by_role.items():
                if names:
                    rec[role_col] = ", ".join(names)
                    has_any = True
            if has_any:
                matched_cases += 1

    if cache_dirty:
        save_ksv_cache(cache, cache_path)

    dataset.discrepancy_rows = discrepancies
    dataset.stats["vu_an_officer_matched"] = matched_cases
    dataset.stats["vu_an_officer_total"] = len(dataset.vu_an_rows)
    dataset.stats["vu_an_p2_matched"] = matched_cases
    dataset.stats["vu_an_p2_total"] = p2_total
    dataset.stats["ksv_cache_total"] = len(cache)
    dataset.stats["discrepancy_count"] = len(discrepancies)
    return dataset


def export_ksv_cache_xlsx(
    output_path: str,
    staff_roster: dict[str, str] | None = None,
    cache_path: str | None = None,
) -> int:
    """
    Xuất toàn bộ kho tra cứu KSV (default_ksv_cache.json + ksv_lookup_cache.json)
    ra file Excel (.xlsx) gồm STT, MÃ VỤ ÁN và 5 cột vai trò cán bộ Phòng 2.
    Trả về số vụ án đã xuất.
    """
    roster = staff_roster if staff_roster is not None else load_staff_roster()
    roster_by_lower, _ = _build_roster_index(roster)

    cache = load_ksv_cache(cache_path)
    headers = ["STT", "MÃ VỤ ÁN", *ROLE_COLUMNS]
    rows_data: list[list[Any]] = []

    for idx, code in enumerate(sorted(cache.keys()), start=1):
        names = cache[code]
        by_role: dict[str, list[str]] = {c: [] for c in ROLE_COLUMNS}
        for nm in names:
            hit = roster_by_lower.get(_clean_officer_name(nm).lower())
            if hit:
                canon_name, role_col = hit
                if canon_name not in by_role[role_col]:
                    by_role[role_col].append(canon_name)
        rows_data.append([
            idx,
            code,
            *(", ".join(by_role[c]) for c in ROLE_COLUMNS),
        ])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "KHO TRA CỨU KSV"
    _style_data_sheet(ws, headers, rows_data, note_col_idx=None)
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return len(rows_data)


def compute_pivot_summary(
    rows: list[dict[str, Any]],
    with_stages: bool = False,
    excluded_stages: set[str] | tuple[str, ...] | None = None,
) -> list[dict[str, Any]]:
    """
    Tính bảng Pivot theo ĐƠN VỊ và sắp xếp giảm dần theo QUÁ HẠN.
    """
    excluded = {s.strip() for s in excluded_stages} if excluded_stages else set()
    agg: dict[str, dict[str, int]] = {}
    for r in rows:
        stage = str(r.get("__STAGE__", "")).strip()
        if excluded and stage in excluded:
            continue
        u = r.get("__UNIT__", "KHÔNG RÕ")
        note = r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN")
        if u not in agg:
            agg[u] = {"ĐÃ GIẢI TRÌNH": 0, "QUÁ HẠN": 0, **{st: 0 for st in STAGES_ORDER}}
        if note == "ĐÃ GIẢI TRÌNH":
            agg[u]["ĐÃ GIẢI TRÌNH"] += 1
        else:
            agg[u]["QUÁ HẠN"] += 1
            if with_stages and stage in agg[u]:
                agg[u][stage] += 1

    result = []
    for u, counts in agg.items():
        grand = counts["ĐÃ GIẢI TRÌNH"] + counts["QUÁ HẠN"]
        result.append({"unit": u, **counts, "Grand Total": grand})

    result.sort(key=lambda x: (-x["QUÁ HẠN"], -x["Grand Total"], x["unit"]))
    return result


def _build_poster_grid(
    summary_rows: list[dict[str, Any]],
    with_stages: bool = False,
    row_label: str = "ĐƠN VỊ",
) -> list[list[str]]:
    """Chuyển dữ liệu Pivot đã sắp xếp sang mảng 2D tương thích poster_template.html."""
    if with_stages:
        grid: list[list[str]] = [
            ["", "ĐÃ GIẢI TRÌNH", "QUÁ HẠN", "", "", "", "QUÁ HẠN Total", "Grand Total"],
            [row_label, "", *STAGES_ORDER, "", ""],
        ]
        tot = {"ĐÃ GIẢI TRÌNH": 0, "QUÁ HẠN": 0, "Grand Total": 0, **{st: 0 for st in STAGES_ORDER}}
        for r in summary_rows:
            name_val = r.get("ksv") or r.get("unit", "")
            grid.append([
                name_val,
                str(r["ĐÃ GIẢI TRÌNH"] or ""),
                *(str(r[st] or "") for st in STAGES_ORDER),
                str(r["QUÁ HẠN"] or ""),
                str(r["Grand Total"]),
            ])
            tot["ĐÃ GIẢI TRÌNH"] += r["ĐÃ GIẢI TRÌNH"]
            tot["QUÁ HẠN"] += r["QUÁ HẠN"]
            tot["Grand Total"] += r["Grand Total"]
            for st in STAGES_ORDER:
                tot[st] += r[st]
        grid.append([
            "Grand Total",
            str(tot["ĐÃ GIẢI TRÌNH"] or ""),
            *(str(tot[st] or "") for st in STAGES_ORDER),
            str(tot["QUÁ HẠN"]),
            str(tot["Grand Total"]),
        ])
        return grid

    grid = [[row_label, "ĐÃ GIẢI TRÌNH", "QUÁ HẠN", "Grand Total"]]
    tot_exp = tot_qh = tot_all = 0
    for r in summary_rows:
        name_val = r.get("ksv") or r.get("unit", "")
        grid.append([
            name_val,
            str(r["ĐÃ GIẢI TRÌNH"] or ""),
            str(r["QUÁ HẠN"] or ""),
            str(r["Grand Total"]),
        ])
        tot_exp += r["ĐÃ GIẢI TRÌNH"]
        tot_qh += r["QUÁ HẠN"]
        tot_all += r["Grand Total"]
    grid.append(["Grand Total", str(tot_exp), str(tot_qh), str(tot_all)])
    return grid


def _style_data_sheet(
    ws,
    headers: list[str],
    rows_data: list[list[Any]],
    note_col_idx: int | None,
    header_color: str = "1E3A8A",
    zebra_color: str | None = None,
    tab_color: str | None = None,
    table_style: str | None = None,
    table_name: str | None = None,
) -> None:
    """Định dạng sheet DATA chuẩn bảng Excel chuyên nghiệp (hỗ trợ Excel Table xen kẽ động khi lọc)."""
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    use_excel_table = bool(table_style and rows_data)
    header_fill = PatternFill("solid", fgColor=header_color)
    zebra_fill = PatternFill("solid", fgColor=zebra_color) if (zebra_color and not use_excel_table) else None
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    qh_fill = PatternFill("solid", fgColor="FEE2E2")
    qh_font = Font(name="Calibri", size=10, bold=True, color="991B1B")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    ok_font = Font(name="Calibri", size=10, bold=True, color="166534")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(headers)
    for col_i in range(1, len(headers) + 1):
        cell = ws.cell(1, col_i)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 28

    for r_i, row_vals in enumerate(rows_data, start=2):
        ws.append(row_vals)
        for c_i in range(1, len(headers) + 1):
            cell = ws.cell(r_i, c_i)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if zebra_fill is not None and r_i % 2 == 0:
                cell.fill = zebra_fill
            if c_i == note_col_idx:
                val = str(cell.value or "")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if val == "ĐÃ GIẢI TRÌNH":
                    cell.fill = ok_fill
                    cell.font = ok_font
                elif val == "QUÁ HẠN":
                    cell.fill = qh_fill
                    cell.font = qh_font

    for c_i, h in enumerate(headers, start=1):
        col_letter = get_column_letter(c_i)
        max_len = max([len(str(h))] + [min(45, len(str(r[c_i - 1] or ""))) for r in rows_data[:50]])
        ws.column_dimensions[col_letter].width = max(12, min(48, max_len + 4))

    ws.freeze_panes = "A2"
    last_ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows_data) + 1)}"
    if use_excel_table:
        from openpyxl.worksheet.table import Table, TableStyleInfo
        safe_tbl_name = re.sub(r"[^A-Za-z0-9_]", "_", table_name or f"Tbl_{ws.title}")
        if not safe_tbl_name or not safe_tbl_name[0].isalpha():
            safe_tbl_name = f"Tbl_{safe_tbl_name}"
        tab = Table(displayName=safe_tbl_name, ref=last_ref)
        tab.tableStyleInfo = TableStyleInfo(
            name=table_style,
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tab)
    else:
        ws.auto_filter.ref = last_ref


def _write_pivot_sheet(
    ws,
    title: str,
    summary_rows: list[dict[str, Any]],
    data_sheet_name: str,
    data_row_count: int,
    unit_col_letter: str,
    note_col_letter: str,
    stage_col_letter: str | None = None,
    with_stages: bool = False,
    excluded_stages: set[str] | tuple[str, ...] | None = None,
) -> None:
    """Tạo sheet Pivot Table giữ nguyên bố cục & định dạng DATA TỔNG.xlsx (Arial 11pt, không merge C4:F4), dùng COUNTIFS động."""
    title_font = Font(name="Arial", size=13, bold=True, color="000000")
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    hdr_font = Font(name="Arial", size=11, bold=True, color="000000")
    total_fill = PatternFill("solid", fgColor="D9E1F2")
    total_font = Font(name="Arial", size=11, bold=True, color="000000")
    body_font = Font(name="Arial", size=11, color="000000")
    thin_line = Side(style="thin", color="8EA9DB")
    hdr_border = Border(top=thin_line, bottom=thin_line)
    total_border = Border(top=thin_line, bottom=Side(style="double", color="8EA9DB"))

    ws["A1"] = title
    ws["A1"].font = title_font
    ws.row_dimensions[1].height = 18.0
    last_data_row = max(2, data_row_count + 1)
    u_rng = f"'{data_sheet_name}'!${unit_col_letter}$2:${unit_col_letter}${last_data_row}"
    n_rng = f"'{data_sheet_name}'!${note_col_letter}$2:${note_col_letter}${last_data_row}"

    if with_stages and stage_col_letter:
        s_rng = f"'{data_sheet_name}'!${stage_col_letter}$2:${stage_col_letter}${last_data_row}"
        ws["A3"] = "Count of Name.1"
        ws["A3"].font = body_font
        ws["B3"] = "Column Labels"
        ws["B3"].font = body_font
        ws["B4"] = "ĐÃ GIẢI TRÌNH"
        ws["C4"] = "QUÁ HẠN"
        ws["G4"] = "QUÁ HẠN Total"
        ws["H4"] = "Grand Total"
        ws["A5"] = "Row Labels"
        for idx, st in enumerate(STAGES_ORDER, start=3):
            ws.cell(5, idx, st)

        for r_i in (4, 5):
            for c_i in range(1, 9):
                cell = ws.cell(r_i, c_i)
                cell.fill = hdr_fill
                cell.font = hdr_font
                if r_i == 4:
                    cell.border = Border(top=thin_line)
                else:
                    cell.border = Border(bottom=thin_line)
                cell.alignment = Alignment(horizontal="left" if c_i == 1 else "center", vertical="center")

        excluded = {s.strip() for s in excluded_stages if s and str(s).strip()} if excluded_stages else set()
        start_r = 6
        for idx, item in enumerate(summary_rows):
            r = start_r + idx
            c1 = ws.cell(r, 1, item["unit"])
            c1.font = body_font
            c1.alignment = Alignment(horizontal="left")
            if excluded:
                excl_args = ",".join(f'{s_rng},"<>{st}"' for st in sorted(excluded))
                ws.cell(r, 2, f'=COUNTIFS({u_rng},$A{r},{n_rng},"ĐÃ GIẢI TRÌNH",{excl_args})')
            else:
                ws.cell(r, 2, f'=COUNTIFS({u_rng},$A{r},{n_rng},"ĐÃ GIẢI TRÌNH")')
            for s_idx, st in enumerate(STAGES_ORDER, start=3):
                if st in excluded:
                    ws.cell(r, s_idx, 0)
                else:
                    ws.cell(r, s_idx, f'=COUNTIFS({u_rng},$A{r},{n_rng},"QUÁ HẠN",{s_rng},"{st}")')
            ws.cell(r, 7, f"=SUM(C{r}:F{r})")
            ws.cell(r, 8, f"=B{r}+G{r}")
            for c_i in range(2, 9):
                c = ws.cell(r, c_i)
                c.font = body_font
                c.number_format = '#,##0;;""'
                c.alignment = Alignment(horizontal="right")

        tot_r = start_r + len(summary_rows)
        ws.cell(tot_r, 1, "Grand Total").alignment = Alignment(horizontal="left")
        for c_i in range(2, 9):
            col_l = get_column_letter(c_i)
            ws.cell(tot_r, c_i, f"=SUM({col_l}{start_r}:{col_l}{tot_r - 1})" if summary_rows else 0)
        for c_i in range(1, 9):
            c = ws.cell(tot_r, c_i)
            c.fill = total_fill
            c.font = total_font
            c.border = total_border
            if c_i > 1:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right")

        widths = [18.5, 16.5, 11.5, 11.5, 11.5, 11.5, 15.0, 12.5]
        for c_i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c_i)].width = w
    else:
        ws["A3"] = "Count of Mã tin báo" if "NGUỒN TIN" in title else "Count of Name.1"
        ws["A3"].font = body_font
        ws["B3"] = "Column Labels"
        ws["B3"].font = body_font
        headers = ["Row Labels", "ĐÃ GIẢI TRÌNH", "QUÁ HẠN", "Grand Total"]
        for c_i, h in enumerate(headers, start=1):
            cell = ws.cell(4, c_i, h)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.border = hdr_border
            cell.alignment = Alignment(horizontal="left" if c_i == 1 else "center", vertical="center")

        start_r = 5
        for idx, item in enumerate(summary_rows):
            r = start_r + idx
            c1 = ws.cell(r, 1, item["unit"])
            c1.font = body_font
            c1.alignment = Alignment(horizontal="left")
            ws.cell(r, 2, f'=COUNTIFS({u_rng},$A{r},{n_rng},"ĐÃ GIẢI TRÌNH")')
            ws.cell(r, 3, f'=COUNTIFS({u_rng},$A{r},{n_rng},"QUÁ HẠN")')
            ws.cell(r, 4, f"=SUM(B{r}:C{r})")
            for c_i in range(2, 5):
                c = ws.cell(r, c_i)
                c.font = body_font
                c.number_format = '#,##0;;""'
                c.alignment = Alignment(horizontal="right")

        tot_r = start_r + len(summary_rows)
        ws.cell(tot_r, 1, "Grand Total").alignment = Alignment(horizontal="left")
        for c_i in range(2, 5):
            col_l = get_column_letter(c_i)
            ws.cell(tot_r, c_i, f"=SUM({col_l}{start_r}:{col_l}{tot_r - 1})" if summary_rows else 0)
        for c_i in range(1, 5):
            c = ws.cell(tot_r, c_i)
            c.fill = total_fill
            c.font = total_font
            c.border = total_border
            if c_i > 1:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right")

        for c_i, w in enumerate([18.5, 16.5, 12.0, 13.0], start=1):
            ws.column_dimensions[get_column_letter(c_i)].width = w


def _write_four_data_sheets(
    dataset: OverdueDataset,
    ws_va,
    ws_tgiu,
    ws_tgiam,
    ws_nt,
    va_rows: list[dict[str, Any]],
    tgiu_rows: list[dict[str, Any]],
    tgiam_rows: list[dict[str, Any]],
    nt_rows: list[dict[str, Any]],
    tab_colors: tuple[str, str, str, str] = ("1D4ED8", "D97706", "DC2626", "0D9488"),
) -> dict[str, dict[str, Any]]:
    """Ghi 4 sheet DATA (Vụ án, Tạm giữ, Tạm giam, Nguồn tin) và trả về metadata cột/số dòng."""
    va_split_cols = [
        "MÃ VỤ ÁN",
        "TÊN VỤ ÁN",
        "Mã số QĐ khởi tố",
        "Ngày ra QĐ khởi tố",
        "Ngày tiếp nhận hồ sơ",
        "Thời hạn xử lý",
        "Số ngày quá hạn",
    ]
    va_headers = ["ĐƠN VỊ", "Giai đoạn", *va_split_cols, *ROLE_COLUMNS, *dataset.vu_an_raw_headers, "NOTE GIẢI TRÌNH", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"]
    va_note_col = va_headers.index("NOTE GIẢI TRÌNH") + 1
    va_data = [
        [
            r.get("__UNIT__", ""),
            r.get("__STAGE__", ""),
            *(r.get(c, "") for c in va_split_cols),
            *(r.get(c, "") for c in ROLE_COLUMNS),
            *(r.get(h, "") for h in dataset.vu_an_raw_headers),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
            r.get("MÔ TẢ LỖI", ""),
            r.get("NGÀY CẬP NHẬT", ""),
        ]
        for r in va_rows
    ]
    _style_data_sheet(
        ws_va, va_headers, va_data, va_note_col,
        header_color="1E3A8A", zebra_color="EFF6FF", tab_color=tab_colors[0],
    )

    tgiu_headers = ["ĐƠN VỊ", "Loại", *dataset.tam_giu_headers, "NOTE GIẢI TRÌNH", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"]
    tgiu_note_col = tgiu_headers.index("NOTE GIẢI TRÌNH") + 1
    tgiu_data = [
        [
            r.get("__UNIT__", ""),
            r.get("__LOAI__", "Tạm giữ"),
            *(r.get(h, "") for h in dataset.tam_giu_headers),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
            r.get("MÔ TẢ LỖI", ""),
            r.get("NGÀY CẬP NHẬT", ""),
        ]
        for r in tgiu_rows
    ]
    _style_data_sheet(
        ws_tgiu, tgiu_headers, tgiu_data, tgiu_note_col,
        header_color="B45309", zebra_color="FFFBEB", tab_color=tab_colors[1],
    )

    tgiam_headers = ["ĐƠN VỊ", "Loại", *dataset.tam_giam_headers, "NOTE GIẢI TRÌNH", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"]
    tgiam_note_col = tgiam_headers.index("NOTE GIẢI TRÌNH") + 1
    tgiam_stage_idx = next((i + 3 for i, h in enumerate(dataset.tam_giam_headers) if "giai đoạn" in h.lower()), 7)
    tgiam_data = [
        [
            r.get("__UNIT__", ""),
            r.get("__LOAI__", "Tạm giam"),
            *(r.get(h, "") for h in dataset.tam_giam_headers),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
            r.get("MÔ TẢ LỖI", ""),
            r.get("NGÀY CẬP NHẬT", ""),
        ]
        for r in tgiam_rows
    ]
    _style_data_sheet(
        ws_tgiam, tgiam_headers, tgiam_data, tgiam_note_col,
        header_color="991B1B", zebra_color="FEF2F2", tab_color=tab_colors[2],
    )

    nt_headers = ["ĐƠN VỊ", *dataset.nguon_tin_headers, "NOTE GIẢI TRÌNH", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"]
    nt_note_col = nt_headers.index("NOTE GIẢI TRÌNH") + 1
    nt_data = [
        [
            r.get("__UNIT__", ""),
            *(r.get(h, "") for h in dataset.nguon_tin_headers),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
            r.get("MÔ TẢ LỖI", ""),
            r.get("NGÀY CẬP NHẬT", ""),
        ]
        for r in nt_rows
    ]
    _style_data_sheet(
        ws_nt, nt_headers, nt_data, nt_note_col,
        header_color="115E59", zebra_color="F0FDFA", tab_color=tab_colors[3],
    )

    return {
        "va": {"headers": va_headers, "row_count": len(va_data), "note_col": va_note_col},
        "tgiu": {"headers": tgiu_headers, "row_count": len(tgiu_data), "note_col": tgiu_note_col},
        "tgiam": {
            "headers": tgiam_headers,
            "row_count": len(tgiam_data),
            "note_col": tgiam_note_col,
            "stage_col": tgiam_stage_idx,
        },
        "nt": {"headers": nt_headers, "row_count": len(nt_data), "note_col": nt_note_col},
    }


def export_data_tong_xlsx(dataset: OverdueDataset, out_xlsx_path: str) -> dict[str, list[dict[str, Any]]]:
    """Xuất file DATA TỔNG.xlsx gồm 8 sheet (4 PV + 4 DATA) và trả về dữ liệu Pivot."""
    wb = openpyxl.Workbook()
    # Xóa sheet mặc định
    wb.remove(wb.active)

    # 1. Chuẩn bị 4 Pivot summary (đều sắp xếp giảm dần theo QUÁ HẠN)
    pv_va = compute_pivot_summary(dataset.vu_an_rows, with_stages=True)
    pv_tgiu = compute_pivot_summary(dataset.tam_giu_rows, with_stages=False)
    pv_tgiam = compute_pivot_summary(
        dataset.tam_giam_rows,
        with_stages=True,
        excluded_stages={"Sơ thẩm"},
    )
    pv_nt = compute_pivot_summary(dataset.nguon_tin_rows, with_stages=False)

    # Tạo 8 sheet theo đúng thứ tự DATA TỔNG.xlsx
    ws_pv_va = wb.create_sheet("PV VỤ ÁN")
    ws_va = wb.create_sheet("DATA VỤ ÁN")
    ws_pv_tgiu = wb.create_sheet("PV TẠM GIỮ")
    ws_tgiu = wb.create_sheet("DATA TẠM GIỮ")
    ws_pv_tgiam = wb.create_sheet("PV TẠM GIAM")
    ws_tgiam = wb.create_sheet("DATA TẠM GIAM")
    ws_pv_nt = wb.create_sheet("PV NGUỒN TIN")
    ws_nt = wb.create_sheet("DATA NGUỒN TIN")

    # 2. Ghi 4 sheet DATA
    meta = _write_four_data_sheets(
        dataset,
        ws_va, ws_tgiu, ws_tgiam, ws_nt,
        dataset.vu_an_rows, dataset.tam_giu_rows, dataset.tam_giam_rows, dataset.nguon_tin_rows,
    )
    tgiu_headers = meta["tgiu"]["headers"]
    tgiam_headers = meta["tgiam"]["headers"]
    nt_headers = meta["nt"]["headers"]

    # 3. Ghi 4 sheet Pivot
    ws_pv_va.sheet_properties.tabColor = "1D4ED8"
    _write_pivot_sheet(
        ws_pv_va,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA VỤ ÁN",
        pv_va,
        "DATA VỤ ÁN",
        meta["va"]["row_count"],
        unit_col_letter="A",
        note_col_letter=get_column_letter(meta["va"]["note_col"]),
        stage_col_letter="B",
        with_stages=True,
    )

    ws_pv_tgiu.sheet_properties.tabColor = "D97706"
    _write_pivot_sheet(
        ws_pv_tgiu,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA TẠM GIỮ",
        pv_tgiu,
        "DATA TẠM GIỮ",
        meta["tgiu"]["row_count"],
        unit_col_letter="A",
        note_col_letter=get_column_letter(meta["tgiu"]["note_col"]),
        with_stages=False,
    )

    ws_pv_tgiam.sheet_properties.tabColor = "DC2626"
    _write_pivot_sheet(
        ws_pv_tgiam,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA TẠM GIAM",
        pv_tgiam,
        "DATA TẠM GIAM",
        meta["tgiam"]["row_count"],
        unit_col_letter="A",
        note_col_letter=get_column_letter(meta["tgiam"]["note_col"]),
        stage_col_letter=get_column_letter(meta["tgiam"]["stage_col"]),
        with_stages=True,
        excluded_stages={"Sơ thẩm"},
    )

    ws_pv_nt.sheet_properties.tabColor = "0D9488"
    _write_pivot_sheet(
        ws_pv_nt,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA NGUỒN TIN",
        pv_nt,
        "DATA NGUỒN TIN",
        meta["nt"]["row_count"],
        unit_col_letter="A",
        note_col_letter=get_column_letter(meta["nt"]["note_col"]),
        with_stages=False,
    )

    if dataset.discrepancy_rows:
        _write_discrepancy_sheet(wb, dataset.discrepancy_rows)

    out_dir = os.path.dirname(os.path.abspath(out_xlsx_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(out_xlsx_path)

    # Nâng cấp 4 sheet PV * thành PivotTable gốc của Microsoft Excel (có PivotTable Fields)
    com_specs = [
        {
            "pivot_sheet": "PV VỤ ÁN",
            "data_sheet": "DATA VỤ ÁN",
            "title": "BẢNG PIVOT TABLE THỐNG KÊ DATA VỤ ÁN",
            "table_name": "PT_VuAn",
            "row_field": "ĐƠN VỊ",
            "col_fields": ["NOTE GIẢI TRÌNH", "Giai đoạn"],
            "val_field": "MÃ VỤ ÁN",
            "val_caption": "Count of MÃ VỤ ÁN",
            "collapse_note": True,
            "unit_order": [r["unit"] for r in pv_va],
        },
        {
            "pivot_sheet": "PV TẠM GIỮ",
            "data_sheet": "DATA TẠM GIỮ",
            "title": "BẢNG PIVOT TABLE THỐNG KÊ DATA TẠM GIỮ",
            "table_name": "PT_TamGiu",
            "row_field": "ĐƠN VỊ",
            "col_fields": ["NOTE GIẢI TRÌNH"],
            "val_field": "Họ tên" if "Họ tên" in tgiu_headers else "Loại",
            "val_caption": "Count of Họ tên",
            "collapse_note": False,
            "unit_order": [r["unit"] for r in pv_tgiu],
        },
        {
            "pivot_sheet": "PV TẠM GIAM",
            "data_sheet": "DATA TẠM GIAM",
            "title": "BẢNG PIVOT TABLE THỐNG KÊ DATA TẠM GIAM",
            "table_name": "PT_TamGiam",
            "row_field": "ĐƠN VỊ",
            "col_fields": ["NOTE GIẢI TRÌNH", "Giai đoạn"],
            "val_field": "Mã người bị giam giữ" if "Mã người bị giam giữ" in tgiam_headers else "Loại",
            "val_caption": "Count of Mã người bị giam giữ",
            "collapse_note": True,
            "hide_stages": ["Sơ thẩm"],
            "unit_order": [r["unit"] for r in pv_tgiam],
        },
        {
            "pivot_sheet": "PV NGUỒN TIN",
            "data_sheet": "DATA NGUỒN TIN",
            "title": "BẢNG PIVOT TABLE THỐNG KÊ DATA NGUỒN TIN",
            "table_name": "PT_NguonTin",
            "row_field": "ĐƠN VỊ",
            "col_fields": ["NOTE GIẢI TRÌNH"],
            "val_field": "Mã tin báo" if "Mã tin báo" in nt_headers else "ĐƠN VỊ",
            "val_caption": "Count of Mã tin báo",
            "collapse_note": False,
            "unit_order": [r["unit"] for r in pv_nt],
        },
    ]
    _upgrade_all_data_tong_pivots_via_com(out_xlsx_path, com_specs)

    return {
        "vuan": pv_va,
        "tamgiu": pv_tgiu,
        "tamgiam": pv_tgiam,
        "tinbao": pv_nt,
    }


def _upgrade_all_data_tong_pivots_via_com(out_xlsx_path: str, specs: list[dict[str, Any]]) -> bool:
    """
    Mở file DATA_TONG bằng Excel COM 1 lần duy nhất để chuyển 4 sheet PV *
    thành Native Excel PivotTable (hiện PivotTable Fields, +/-, double-click).
    Nếu máy không có Excel/pywin32 thì tự động giữ nguyên bảng COUNTIFS tĩnh.
    """
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False

    excel = None
    wb_com = None
    co_inited = False
    try:
        pythoncom.CoInitialize()
        co_inited = True
        abs_path = os.path.abspath(out_xlsx_path)
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb_com = excel.Workbooks.Open(abs_path)
        for sp in specs:
            ws_data = wb_com.Sheets(sp["data_sheet"])
            last_row = ws_data.UsedRange.Row + ws_data.UsedRange.Rows.Count - 1
            last_col = ws_data.Cells(1, ws_data.Columns.Count).End(-4159).Column  # xlToLeft
            if last_row <= 1 or last_col <= 1:
                continue

            src_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
            ws_pv = wb_com.Sheets(sp["pivot_sheet"])
            # Xóa nội dung bảng tĩnh trên sheet PV * (giữ nguyên vị trí tab)
            ws_pv.Cells.Clear()
            ws_pv.Range("A1").Value = sp["title"]
            ws_pv.Range("A1").Font.Name = "Arial"
            ws_pv.Range("A1").Font.Size = 13
            ws_pv.Range("A1").Font.Bold = True

            pc = wb_com.PivotCaches().Create(SourceType=1, SourceData=src_range)
            pt = pc.CreatePivotTable(TableDestination=ws_pv.Range("A3"), TableName=sp["table_name"])

            pf_row = pt.PivotFields(sp["row_field"])
            pf_row.Orientation = 1  # xlRowField

            for cf in sp["col_fields"]:
                try:
                    pf_c = pt.PivotFields(cf)
                    pf_c.Orientation = 2  # xlColumnField
                except Exception:
                    pass

            df = pt.AddDataField(pt.PivotFields(sp["val_field"]), sp["val_caption"], -4112)  # xlCount

            if sp.get("hide_stages"):
                try:
                    pf_stage = pt.PivotFields("Giai đoạn")
                    hide_set = {x.strip() for x in sp["hide_stages"]}
                    for pi in pf_stage.PivotItems():
                        if str(pi.Name).strip() in hide_set:
                            pi.Visible = False
                except Exception:
                    pass

            if sp.get("collapse_note"):
                try:
                    pf_note = pt.PivotFields("NOTE GIẢI TRÌNH")
                    for pi in pf_note.PivotItems():
                        nm = str(pi.Name).strip()
                        if nm == "ĐÃ GIẢI TRÌNH":
                            pi.ShowDetail = False
                        elif nm == "QUÁ HẠN":
                            pi.ShowDetail = True
                except Exception:
                    pass

            try:
                pt.TableStyle2 = "PivotStyleLight16"
            except Exception:
                try:
                    pt.TableStyle2 = "PivotStyleMedium2"
                except Exception:
                    pass

            try:
                pt.RefreshTable()
                unit_order = sp.get("unit_order") or []
                if unit_order:
                    # Chuyển sang sắp xếp thủ công (xlManual = -4135) và đặt thứ tự giảm dần theo QUÁ HẠN
                    try:
                        pf_row.AutoSort(-4135, sp["row_field"])
                    except Exception:
                        pass
                    pt.ManualUpdate = True
                    existing_items = {str(pi.Name).strip(): pi for pi in pf_row.PivotItems()}
                    pos = 1
                    for u_name in unit_order:
                        pi = existing_items.get(u_name)
                        if pi is not None:
                            try:
                                pi.Position = pos
                                pos += 1
                            except Exception:
                                pass
                    pt.ManualUpdate = False
                else:
                    pf_row.AutoSort(2, sp["val_caption"])  # xlDescending = 2
            except Exception:
                pass

            try:
                ws_pv.Columns.AutoFit()
            except Exception:
                pass

        wb_com.Save()
        wb_com.Close(SaveChanges=False)
        wb_com = None
        return True
    except Exception:
        return False
    finally:
        try:
            if wb_com is not None:
                wb_com.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        if co_inited:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def export_overdue_posters(
    pivots: dict[str, list[dict[str, Any]]],
    out_dir: str,
    subtitle: str = "",
    template_id: int = 1,
) -> list[str]:
    """Xuất 4 ảnh PNG Poster từ poster_template.html cho Vụ án, Tạm giam, Tạm giữ, Nguồn tin."""
    from qlahs_app.exporters import _render_poster_via_html

    os.makedirs(out_dir, exist_ok=True)
    if not subtitle:
        now = datetime.now()
        subtitle = f"CẬP NHẬT LÚC {now.hour}h{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"

    specs = [
        ("vuan", "DANH SÁCH QUÁ HẠN VỤ ÁN", True, "Poster_QuaHan_VuAn.png"),
        ("tamgiam", "DANH SÁCH QUÁ HẠN TẠM GIAM", False, "Poster_QuaHan_TamGiam.png"),
        ("tamgiu", "DANH SÁCH QUÁ HẠN TẠM GIỮ", False, "Poster_QuaHan_TamGiu.png"),
        ("tinbao", "DANH SÁCH QUÁ HẠN TIN BÁO", False, "Poster_QuaHan_TinBao.png"),
    ]
    created_paths: list[str] = []
    for key, title, with_stages, filename in specs:
        summary = pivots.get(key, [])
        if not summary:
            continue
        grid = _build_poster_grid(summary, with_stages=with_stages)
        out_png = os.path.join(out_dir, filename)
        ok = _render_poster_via_html(
            rows=[],
            out_png_path=out_png,
            title=title,
            subtitle=subtitle,
            grid=grid,
            template_id=template_id,
        )
        if ok:
            created_paths.append(out_png)
    return created_paths


def _write_discrepancy_sheet(wb: openpyxl.Workbook, discrepancy_rows: list[dict[str, Any]]) -> None:
    """Ghi sheet ĐỐI CHIẾU SAI LỆCH liệt kê các mã vụ án có sự khác nhau giữa các nguồn."""
    ws = wb.create_sheet("ĐỐI CHIẾU SAI LỆCH")
    headers = [
        "MÃ VỤ ÁN",
        "ĐƠN VỊ",
        "NGUỒN ĐÃ CHỌN",
        "CÁN BỘ ĐÃ CHỌN",
        "NGUỒN SAI LỆCH",
        "CÁN BỘ SAI LỆCH",
        "TÊN VỤ ÁN",
    ]
    data = [[r.get(h, "") for h in headers] for r in discrepancy_rows]
    _style_data_sheet(
        ws,
        headers,
        data,
        note_col_idx=None,
        header_color="92400E",
        tab_color="CA8A04",
        table_style="TableStyleMedium12",
        table_name="Tbl_DoiChieuSaiLech",
    )


def get_dataset_units(dataset: OverdueDataset) -> list[str]:
    """Trả về danh sách các ĐƠN VỊ có trong dataset (ưu tiên Phòng 2 lên đầu)."""
    units: set[str] = set()
    for rows in (dataset.vu_an_rows, dataset.tam_giu_rows, dataset.tam_giam_rows, dataset.nguon_tin_rows):
        for r in rows:
            u = str(r.get("__UNIT__", "")).strip()
            if u:
                units.add(u)
    return sorted(units, key=lambda u: (0 if _is_phong_2_unit(u) else 1, u.lower()))


def _extract_row_ksv_list(
    row: dict[str, Any],
    cache: dict[str, list[str]],
    roster_by_lower: dict[str, tuple[str, str]],
    last_name_map: dict[str, list[tuple[str, str]]],
) -> list[str]:
    """
    Trích danh sách tên KSV cho 1 dòng hồ sơ (Vụ án, Tạm giam, Tạm giữ, Nguồn tin).
    Ưu tiên cột Kiểm sát viên (KSV) -> cột KSV/Thụ lý gốc -> tra mã trong Kho KSV -> tách từ TÊN VỤ ÁN.
    """
    # 1. Đã có sẵn cột Kiểm sát viên (KSV) (trên DATA VỤ ÁN)
    raw_ksv_col = str(row.get("Kiểm sát viên (KSV)", "")).strip()
    if raw_ksv_col:
        names = _split_officer_tokens(raw_ksv_col)
        if names:
            return names

    # 2. Dò các cột gốc có tên chứa kiểm sát viên / ksv / thụ lý
    for key, val in row.items():
        if key.startswith("__") or key in ("NOTE GIẢI TRÌNH", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"):
            continue
        lk = str(key).lower()
        if any(x in lk for x in ("ngày", "mã", "thời hạn", "số ngày")):
            continue
        if any(x in lk for x in ("kiểm sát viên", "ksv", "thụ lý", "cán bộ")):
            raw_val = str(val or "").strip()
            if not raw_val:
                continue
            found: list[str] = []
            for nm in _split_officer_tokens(raw_val):
                hit = roster_by_lower.get(nm.lower())
                if hit:
                    if hit[1] == "Kiểm sát viên (KSV)" and hit[0] not in found:
                        found.append(hit[0])
                elif not _is_phong_2_unit(row.get("__UNIT__", "")) and nm not in found:
                    found.append(nm)
            if found:
                return found

    # 3. Tra mã vụ án / tin báo vào Kho KSV (ksv_lookup_cache + default_ksv_cache)
    candidate_codes: list[str] = []
    for c in row.get("__CODES__", []) or []:
        ck = _canonical_code_key(c)
        if ck and ck not in candidate_codes:
            candidate_codes.append(ck)
    for k_field in ("__CODE__", "MÃ VỤ ÁN", "Mã vụ án", "Mã tin báo", "TÊN VỤ ÁN", "Thông tin vụ án"):
        v = str(row.get(k_field, "") or "").strip()
        if not v:
            continue
        for m in _CASE_CODE_IN_TEXT_RE.finditer(v):
            ck = _canonical_code_key(m.group(1))
            if ck and ck not in candidate_codes:
                candidate_codes.append(ck)
    if not candidate_codes:
        for val in row.values():
            v = str(val or "").strip()
            if "_" in v:
                for m in _CASE_CODE_IN_TEXT_RE.finditer(v):
                    ck = _canonical_code_key(m.group(1))
                    if ck and ck not in candidate_codes:
                        candidate_codes.append(ck)

    for code in candidate_codes:
        for lk in _code_lookup_keys(code):
            if lk in cache:
                cached = cache[lk]
                ksv_only: list[str] = []
                any_roster: list[str] = []
                for nm in cached:
                    hit = roster_by_lower.get(_clean_officer_name(nm).lower())
                    if hit:
                        if hit[0] not in any_roster:
                            any_roster.append(hit[0])
                        if hit[1] == "Kiểm sát viên (KSV)" and hit[0] not in ksv_only:
                            ksv_only.append(hit[0])
                if ksv_only:
                    return ksv_only
                if any_roster:
                    return any_roster

    # 4. Fallback từ TÊN VỤ ÁN / Thông tin vụ án cho Phòng 2
    if _is_phong_2_unit(row.get("__UNIT__", "")):
        text_val = str(row.get("TÊN VỤ ÁN", "") or row.get("Thông tin vụ án", "") or "").strip()
        if text_val:
            extracted = _extract_officers_from_case_text(text_val, roster_by_lower, last_name_map)
            ksv_only = [c for c, r in extracted if r == "Kiểm sát viên (KSV)"]
            if ksv_only:
                return ksv_only

    return ["(Chưa rõ KSV)"]


def compute_ksv_pivot_summary(
    rows: list[dict[str, Any]],
    cache: dict[str, list[str]] | None = None,
    roster: dict[str, str] | None = None,
    with_stages: bool = False,
    excluded_stages: set[str] | None = None,
) -> list[dict[str, Any]]:
    """
    Tổng hợp số liệu ĐÃ GIẢI TRÌNH / QUÁ HẠN theo Kiểm sát viên chính.
    Mỗi hồ sơ chỉ tính 1 lần cho KSV chính đầu tiên để tổng dọc các dòng KSV
    và Grand Total trên Poster khớp 100% với danh sách tổng (DATA TỔNG / RÚT GỌN).
    """
    active_cache = cache if cache is not None else load_ksv_cache()
    active_roster = roster if roster is not None else load_staff_roster()
    roster_by_lower, last_name_map = _build_roster_index(active_roster)

    excluded = {s.strip() for s in excluded_stages if s and str(s).strip()} if excluded_stages else set()
    agg: dict[str, dict[str, int]] = {}
    for r in rows:
        stage = str(r.get("__STAGE__", "")).strip()
        if stage in excluded:
            continue
        note = str(r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN")).strip().upper()
        ksv_names = _extract_row_ksv_list(r, active_cache, roster_by_lower, last_name_map)
        primary_ksv = ksv_names[0] if ksv_names else "(Chưa rõ KSV)"
        if primary_ksv not in agg:
            agg[primary_ksv] = {"ĐÃ GIẢI TRÌNH": 0, "QUÁ HẠN": 0, **{st: 0 for st in STAGES_ORDER}}
        if note == "ĐÃ GIẢI TRÌNH":
            agg[primary_ksv]["ĐÃ GIẢI TRÌNH"] += 1
        else:
            agg[primary_ksv]["QUÁ HẠN"] += 1
            if with_stages and stage in agg[primary_ksv]:
                agg[primary_ksv][stage] += 1

    result = []
    for ksv, counts in agg.items():
        grand = counts["ĐÃ GIẢI TRÌNH"] + counts["QUÁ HẠN"]
        result.append({"ksv": ksv, **counts, "Grand Total": grand})

    result.sort(key=lambda x: (1 if x["ksv"] == "(Chưa rõ KSV)" else 0, -x["QUÁ HẠN"], -x["Grand Total"], x["ksv"]))
    return result


def _pick_row_field_by_keywords(
    row: dict[str, Any],
    keywords: tuple[str, ...],
    exclude_keywords: tuple[str, ...] = (
        "mã",
        "ngày ra",
        "ngày tiếp nhận",
        "note giải trình",
        "mô tả lỗi",
        "ngày cập nhật",
    ),
) -> str:
    """Tìm giá trị chuỗi đầu tiên trong row có tên cột khớp từ khóa."""
    for kw in keywords:
        for k, v in row.items():
            if str(k).startswith("__"):
                continue
            lk = str(k).lower()
            if any(ex in lk for ex in exclude_keywords):
                continue
            if kw in lk:
                if v is not None and str(v).strip() != "":
                    return str(v).strip()
    return ""


def _sort_compact_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Giữ nguyên toàn bộ dòng, ưu tiên xếp QUÁ HẠN lên trước ĐÃ GIẢI TRÌNH."""
    return sorted(
        rows,
        key=lambda r: 1 if str(r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN")).strip().upper() == "ĐÃ GIẢI TRÌNH" else 0,
    )


def export_unit_data_xlsx(
    dataset: OverdueDataset,
    unit_name: str,
    out_xlsx_path: str,
    cache_path: str | None = None,
) -> dict[str, Any]:
    """
    Xuất file Excel riêng cho 1 Đơn vị:
      - 4 sheet RÚT GỌN thông tin cơ bản đặt đầu file (RÚT GỌN VỤ ÁN, TẠM GIỮ, TẠM GIAM, NGUỒN TIN)
      - 4 sheet DATA đầy đủ song song phía sau (DATA VỤ ÁN, TẠM GIỮ, TẠM GIAM, NGUỒN TIN)
      - Sheet ĐỐI CHIẾU SAI LỆCH (nếu có). Không tạo PivotTable.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    va_rows = [r for r in dataset.vu_an_rows if r.get("__UNIT__", "") == unit_name]
    tgiu_rows = [r for r in dataset.tam_giu_rows if r.get("__UNIT__", "") == unit_name]
    tgiam_rows = [r for r in dataset.tam_giam_rows if r.get("__UNIT__", "") == unit_name]
    nt_rows = [r for r in dataset.nguon_tin_rows if r.get("__UNIT__", "") == unit_name]

    cache = load_ksv_cache(cache_path)
    roster = load_staff_roster()
    roster_by_lower, last_name_map = _build_roster_index(roster)

    # Map mã vụ án -> TÊN VỤ ÁN để điền bổ sung cho Tạm giữ / Tạm giam
    case_name_by_code: dict[str, str] = {}
    for r in dataset.vu_an_rows:
        code = _canonical_code_key(r.get("__CODE__", "") or r.get("MÃ VỤ ÁN", ""))
        title = str(r.get("TÊN VỤ ÁN", "") or "").strip()
        if code and title:
            for lk in _code_lookup_keys(code):
                case_name_by_code.setdefault(lk, title)

    def _resolve_case_code(r: dict[str, Any]) -> str:
        for k_field in ("MÃ VỤ ÁN", "Mã vụ án", "__CODE__"):
            val = str(r.get(k_field, "") or "").strip()
            if val:
                return val
        for c in r.get("__CODES__", []) or []:
            val = str(c or "").strip()
            if val:
                return val
        return _pick_row_field_by_keywords(r, ("mã vụ án", "mã hồ sơ"))

    def _resolve_case_title(r: dict[str, Any]) -> str:
        direct = _pick_row_field_by_keywords(r, ("tên vụ án", "tên tin báo", "nội dung", "thông tin vụ án"))
        if direct:
            return direct
        codes_to_try: list[str] = []
        if r.get("__CODE__"):
            codes_to_try.append(str(r["__CODE__"]))
        for c in r.get("__CODES__", []) or []:
            if c:
                codes_to_try.append(str(c))
        for k_field in ("MÃ VỤ ÁN", "Mã vụ án"):
            if r.get(k_field):
                codes_to_try.append(str(r[k_field]))
        for c in codes_to_try:
            for lk in _code_lookup_keys(_clean_code_token(c)):
                if lk in case_name_by_code:
                    return case_name_by_code[lk]
        return ""

    def _resolve_ksv_text(r: dict[str, Any]) -> str:
        names = _extract_row_ksv_list(r, cache, roster_by_lower, last_name_map)
        clean_names = [n for n in names if n and n != "(Chưa rõ KSV)"]
        return ", ".join(clean_names)

    # --- 4 SHEET RÚT GỌN ĐẶT ĐẦU FILE ---
    ws_rg_va = wb.create_sheet("RÚT GỌN VỤ ÁN")
    rg_va_headers = ["STT", "MÃ VỤ ÁN", "TÊN VỤ ÁN", "Giai đoạn", "Số ngày, giờ trễ hạn", "KSV thụ lý chính", "NOTE GIẢI TRÌNH"]
    rg_va_data = [
        [
            idx,
            r.get("MÃ VỤ ÁN", "") or r.get("__CODE__", ""),
            str(r.get("TÊN VỤ ÁN", "") or "").strip(),
            r.get("__STAGE__", ""),
            str(r.get("Số ngày quá hạn", "") or _pick_row_field_by_keywords(r, ("số ngày quá hạn", "quá hạn", "trễ hạn"))).strip(),
            _resolve_ksv_text(r),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
        ]
        for idx, r in enumerate(_sort_compact_rows(va_rows), start=1)
    ]
    _style_data_sheet(
        ws_rg_va,
        rg_va_headers,
        rg_va_data,
        note_col_idx=len(rg_va_headers),
        header_color="1E3A8A",
        tab_color="1D4ED8",
        table_style="TableStyleMedium2",
        table_name="Tbl_RG_VuAn",
    )

    ws_rg_tgiu = wb.create_sheet("RÚT GỌN TẠM GIỮ")
    rg_tgiu_headers = ["STT", "HỌ TÊN BỊ CAN / NGƯỜI BỊ GIỮ", "TÊN VỤ ÁN", "Số ngày, giờ trễ hạn", "KSV thụ lý chính", "NOTE GIẢI TRÌNH"]
    rg_tgiu_data = [
        [
            idx,
            _pick_row_field_by_keywords(r, ("họ tên", "tên bị can", "người bị giam giữ", "bị can")),
            _resolve_case_title(r),
            _pick_row_field_by_keywords(r, ("quá hạn", "trễ hạn", "thời gian giam giữ", "số ngày")),
            _resolve_ksv_text(r),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
        ]
        for idx, r in enumerate(_sort_compact_rows(tgiu_rows), start=1)
    ]
    _style_data_sheet(
        ws_rg_tgiu,
        rg_tgiu_headers,
        rg_tgiu_data,
        note_col_idx=len(rg_tgiu_headers),
        header_color="B45309",
        tab_color="D97706",
        table_style="TableStyleMedium12",
        table_name="Tbl_RG_TamGiu",
    )

    ws_rg_tgiam = wb.create_sheet("RÚT GỌN TẠM GIAM")
    rg_tgiam_headers = ["STT", "MÃ VỤ ÁN", "HỌ TÊN BỊ CAN", "TÊN VỤ ÁN", "Giai đoạn", "Số ngày, giờ trễ hạn", "KSV thụ lý chính", "NOTE GIẢI TRÌNH"]
    rg_tgiam_data = [
        [
            idx,
            _resolve_case_code(r),
            _pick_row_field_by_keywords(r, ("họ tên", "tên bị can", "người bị giam giữ", "bị can")),
            _resolve_case_title(r),
            r.get("__STAGE__", ""),
            _pick_row_field_by_keywords(r, ("quá hạn", "trễ hạn", "thời gian giam giữ", "số ngày")),
            _resolve_ksv_text(r),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
        ]
        for idx, r in enumerate(_sort_compact_rows(tgiam_rows), start=1)
    ]
    _style_data_sheet(
        ws_rg_tgiam,
        rg_tgiam_headers,
        rg_tgiam_data,
        note_col_idx=len(rg_tgiam_headers),
        header_color="991B1B",
        tab_color="DC2626",
        table_style="TableStyleMedium10",
        table_name="Tbl_RG_TamGiam",
    )

    ws_rg_nt = wb.create_sheet("RÚT GỌN NGUỒN TIN")
    rg_nt_headers = ["STT", "MÃ TIN BÁO", "TÊN / NỘI DUNG TIN BÁO", "Số ngày, giờ trễ hạn", "KSV thụ lý chính", "NOTE GIẢI TRÌNH"]
    rg_nt_data = [
        [
            idx,
            r.get("__CODE__", "") or str(r.get("Mã tin báo", "") or "").strip(),
            _pick_row_field_by_keywords(r, ("tên tin báo", "nội dung", "tên vụ việc", "thông tin")),
            _pick_row_field_by_keywords(r, ("quá hạn", "trễ hạn", "số ngày")),
            _resolve_ksv_text(r),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
        ]
        for idx, r in enumerate(_sort_compact_rows(nt_rows), start=1)
    ]
    _style_data_sheet(
        ws_rg_nt,
        rg_nt_headers,
        rg_nt_data,
        note_col_idx=len(rg_nt_headers),
        header_color="115E59",
        tab_color="0D9488",
        table_style="TableStyleMedium11",
        table_name="Tbl_RG_NguonTin",
    )

    # --- 4 SHEET DATA ĐẦY ĐỦ SONG SONG ---
    ws_va = wb.create_sheet("DATA VỤ ÁN")
    ws_tgiu = wb.create_sheet("DATA TẠM GIỮ")
    ws_tgiam = wb.create_sheet("DATA TẠM GIAM")
    ws_nt = wb.create_sheet("DATA NGUỒN TIN")
    _write_four_data_sheets(
        dataset,
        ws_va, ws_tgiu, ws_tgiam, ws_nt,
        va_rows, tgiu_rows, tgiam_rows, nt_rows,
        tab_colors=("64748B", "64748B", "64748B", "64748B"),
    )

    unit_disc = [r for r in dataset.discrepancy_rows if not unit_name or r.get("ĐƠN VỊ", "") == unit_name]
    if unit_disc:
        _write_discrepancy_sheet(wb, unit_disc)

    out_dir = os.path.dirname(os.path.abspath(out_xlsx_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(out_xlsx_path)

    return {
        "vu_an_rows": va_rows,
        "tam_giu_rows": tgiu_rows,
        "tam_giam_rows": tgiam_rows,
        "nguon_tin_rows": nt_rows,
        "discrepancy_count": len(unit_disc),
    }


def _slugify_unit_filename(unit_name: str) -> str:
    """Chuyển tên đơn vị thành mã ngắn không dấu an toàn cho tên file."""
    nfkd = unicodedata.normalize("NFKD", unit_name or "DonVi")
    ascii_str = "".join(ch for ch in nfkd if not unicodedata.combining(ch)).replace("Đ", "D").replace("đ", "d")
    short = ascii_str.split("-")[0].strip()
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", short).strip("_")
    return cleaned or "DonVi"


def export_unit_ksv_posters(
    dataset: OverdueDataset,
    unit_name: str,
    out_dir: str,
    subtitle: str = "",
    template_id: int = 1,
    cache_path: str | None = None,
) -> list[str]:
    """
    Xuất 4 ảnh Poster PNG riêng cho Đơn vị theo tên KIỂM SÁT VIÊN xổ xuống
    (Vụ án, Tạm giam, Tạm giữ, Nguồn tin). Tự động link Kho KSV nếu thiếu tên KSV.
    """
    from qlahs_app.exporters import _render_poster_via_html

    os.makedirs(out_dir, exist_ok=True)
    if not subtitle:
        now = datetime.now()
        subtitle = f"CẬP NHẬT LÚC {now.hour}h{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"

    cache = load_ksv_cache(cache_path)
    roster = load_staff_roster()
    unit_short = unit_name.split("-")[0].strip().upper() if unit_name else "ĐƠN VỊ"
    unit_slug = _slugify_unit_filename(unit_name)

    specs = [
        (
            [r for r in dataset.vu_an_rows if r.get("__UNIT__", "") == unit_name],
            "DANH SÁCH QUÁ HẠN VỤ ÁN",
            True,
            None,
            f"Poster_{unit_slug}_QuaHan_VuAn_KSV.png",
        ),
        (
            [r for r in dataset.tam_giam_rows if r.get("__UNIT__", "") == unit_name],
            "DANH SÁCH QUÁ HẠN TẠM GIAM",
            False,
            {"Sơ thẩm"},
            f"Poster_{unit_slug}_QuaHan_TamGiam_KSV.png",
        ),
        (
            [r for r in dataset.tam_giu_rows if r.get("__UNIT__", "") == unit_name],
            "DANH SÁCH QUÁ HẠN TẠM GIỮ",
            False,
            None,
            f"Poster_{unit_slug}_QuaHan_TamGiu_KSV.png",
        ),
        (
            [r for r in dataset.nguon_tin_rows if r.get("__UNIT__", "") == unit_name],
            "DANH SÁCH QUÁ HẠN TIN BÁO",
            False,
            None,
            f"Poster_{unit_slug}_QuaHan_TinBao_KSV.png",
        ),
    ]

    created_paths: list[str] = []
    for rows, title, with_stages, excl_stages, filename in specs:
        summary = compute_ksv_pivot_summary(
            rows,
            cache=cache,
            roster=roster,
            with_stages=with_stages,
            excluded_stages=excl_stages,
        )
        if not summary:
            continue
        grid = _build_poster_grid(summary, with_stages=with_stages, row_label="KIỂM SÁT VIÊN")
        out_png = os.path.join(out_dir, filename)
        ok = _render_poster_via_html(
            rows=[],
            out_png_path=out_png,
            title=title,
            subtitle=subtitle,
            grid=grid,
            template_id=template_id,
            dept1="BP. TỔNG HỢP",
            dept2=unit_short,
        )
        if ok:
            created_paths.append(out_png)
    return created_paths
