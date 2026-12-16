"""
Module tổng hợp danh sách quá hạn (Vụ án, Tạm giữ, Tạm giam, Nguồn tin),
đối chiếu File Giải trình, xuất DATA TỔNG.xlsx và 4 ảnh PNG Poster.

Thiết kế cô lập hoàn toàn để không ảnh hưởng tới các luồng xử lý hiện có.
"""

from __future__ import annotations

import io
import os
import re
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from qlahs_app.normalizers import (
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


def _code_lookup_keys(code: str) -> list[str]:
    """Tạo các khóa tra cứu chuẩn hóa (có và không có khoảng trắng)."""
    c = _clean_code_token(code)
    if not c:
        return []
    upper = c.upper()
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


def _build_poster_grid(summary_rows: list[dict[str, Any]], with_stages: bool = False) -> list[list[str]]:
    """Chuyển dữ liệu Pivot đã sắp xếp sang mảng 2D tương thích poster_template.html."""
    if with_stages:
        grid: list[list[str]] = [
            ["", "ĐÃ GIẢI TRÌNH", "QUÁ HẠN", "", "", "", "QUÁ HẠN Total", "Grand Total"],
            ["ĐƠN VỊ", "", *STAGES_ORDER, "", ""],
        ]
        tot = {"ĐÃ GIẢI TRÌNH": 0, "QUÁ HẠN": 0, "Grand Total": 0, **{st: 0 for st in STAGES_ORDER}}
        for r in summary_rows:
            grid.append([
                r["unit"],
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

    grid = [["ĐƠN VỊ", "ĐÃ GIẢI TRÌNH", "QUÁ HẠN", "Grand Total"]]
    tot_exp = tot_qh = tot_all = 0
    for r in summary_rows:
        grid.append([
            r["unit"],
            str(r["ĐÃ GIẢI TRÌNH"] or ""),
            str(r["QUÁ HẠN"] or ""),
            str(r["Grand Total"]),
        ])
        tot_exp += r["ĐÃ GIẢI TRÌNH"]
        tot_qh += r["QUÁ HẠN"]
        tot_all += r["Grand Total"]
    grid.append(["Grand Total", str(tot_exp), str(tot_qh), str(tot_all)])
    return grid


def _style_data_sheet(ws, headers: list[str], rows_data: list[list[Any]], note_col_idx: int) -> None:
    """Định dạng sheet DATA chuẩn bảng Excel chuyên nghiệp."""
    header_fill = PatternFill("solid", fgColor="1E3A8A")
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
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows_data) + 1)}"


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

        start_r = 6
        for idx, item in enumerate(summary_rows):
            r = start_r + idx
            c1 = ws.cell(r, 1, item["unit"])
            c1.font = body_font
            c1.alignment = Alignment(horizontal="left")
            ws.cell(r, 2, f'=COUNTIFS({u_rng},$A{r},{n_rng},"ĐÃ GIẢI TRÌNH")')
            for s_idx, st in enumerate(STAGES_ORDER, start=3):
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

    # 2. Ghi DATA VỤ ÁN (giữ nguyên toàn bộ cột gốc + tách Thông tin vụ án + giải trình)
    va_split_cols = [
        "MÃ VỤ ÁN",
        "TÊN VỤ ÁN",
        "Mã số QĐ khởi tố",
        "Ngày ra QĐ khởi tố",
        "Ngày tiếp nhận hồ sơ",
        "Thời hạn xử lý",
        "Số ngày quá hạn",
    ]
    va_headers = ["ĐƠN VỊ", "Giai đoạn", *va_split_cols, *dataset.vu_an_raw_headers, "NOTE GIẢI TRÌNH", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"]
    va_note_col = va_headers.index("NOTE GIẢI TRÌNH") + 1
    va_data = [
        [
            r.get("__UNIT__", ""),
            r.get("__STAGE__", ""),
            *(r.get(c, "") for c in va_split_cols),
            *(r.get(h, "") for h in dataset.vu_an_raw_headers),
            r.get("NOTE GIẢI TRÌNH", "QUÁ HẠN"),
            r.get("MÔ TẢ LỖI", ""),
            r.get("NGÀY CẬP NHẬT", ""),
        ]
        for r in dataset.vu_an_rows
    ]
    _style_data_sheet(ws_va, va_headers, va_data, va_note_col)
    _write_pivot_sheet(
        ws_pv_va,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA VỤ ÁN",
        pv_va,
        "DATA VỤ ÁN",
        len(va_data),
        unit_col_letter="A",
        note_col_letter=get_column_letter(va_note_col),
        stage_col_letter="B",
        with_stages=True,
    )

    # 3. Ghi DATA TẠM GIỮ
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
        for r in dataset.tam_giu_rows
    ]
    _style_data_sheet(ws_tgiu, tgiu_headers, tgiu_data, tgiu_note_col)
    _write_pivot_sheet(
        ws_pv_tgiu,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA TẠM GIỮ",
        pv_tgiu,
        "DATA TẠM GIỮ",
        len(tgiu_data),
        unit_col_letter="A",
        note_col_letter=get_column_letter(tgiu_note_col),
        with_stages=False,
    )

    # 4. Ghi DATA TẠM GIAM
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
        for r in dataset.tam_giam_rows
    ]
    _style_data_sheet(ws_tgiam, tgiam_headers, tgiam_data, tgiam_note_col)
    _write_pivot_sheet(
        ws_pv_tgiam,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA TẠM GIAM",
        pv_tgiam,
        "DATA TẠM GIAM",
        len(tgiam_data),
        unit_col_letter="A",
        note_col_letter=get_column_letter(tgiam_note_col),
        stage_col_letter=get_column_letter(tgiam_stage_idx),
        with_stages=True,
    )

    # 5. Ghi DATA NGUỒN TIN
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
        for r in dataset.nguon_tin_rows
    ]
    _style_data_sheet(ws_nt, nt_headers, nt_data, nt_note_col)
    _write_pivot_sheet(
        ws_pv_nt,
        "BẢNG PIVOT TABLE THỐNG KÊ DATA NGUỒN TIN",
        pv_nt,
        "DATA NGUỒN TIN",
        len(nt_data),
        unit_col_letter="A",
        note_col_letter=get_column_letter(nt_note_col),
        with_stages=False,
    )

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
