"""Streaming lookup helper to enrich missing TĐC/ĐC decision info from legacy Tong_hop_Vu_an.xlsx."""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any, Callable

import openpyxl

from qlahs_app.parsers import format_date_str, parse_date_safely


def _norm_case_code(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip().replace("\xa0", " ").upper()
    s = re.sub(r"\s+", "", s)
    # Strip optional 'VA_' / 'VA-' prefix so legacy Tong_hop codes match QLAHS codes
    s = re.sub(r"^VA[_\-\.]?", "", s)
    return s


def _norm_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip().replace("\xa0", " ")
    return "" if s.lower() in ("none", "nan") else s


def _extract_sort_date(ngay_str: str) -> datetime:
    dt = parse_date_safely(ngay_str)
    return dt if dt is not None else datetime(1900, 1, 1)


def _split_combined_qd_cell(val: Any) -> tuple[str, str]:
    """
    Split combined decision text like '1234 05/06/2024', '123/QĐ ngày 05/06/2024',
    or Excel datetime objects into (so_qd, ngay_qd).
    """
    if val is None:
        return "", ""
    if isinstance(val, datetime):
        return "", val.strftime("%d/%m/%Y")
    s = _norm_text(val)
    if not s:
        return "", ""
    # Pure ISO datetime string e.g. '2024-06-05 00:00:00'
    if re.match(r"^\d{4}-\d{2}-\d{2}(?:\s+\d{2}:\d{2}:\d{2})?$", s):
        return "", format_date_str(s)
    # Match date DD/MM/YYYY or D/M/YYYY (with optional preceding 'ngày')
    m = re.search(r"(?:ngày\s+)?(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})", s, flags=re.IGNORECASE)
    if m:
        ngay_raw = m.group(1)
        ngay = format_date_str(ngay_raw)
        so_part = s[: m.start()].strip(" \t\r\n,;:-\"'\\")
        so_part = re.sub(r"^(?:số|so)\s*[:\-]?\s*", "", so_part, flags=re.IGNORECASE).strip()
        return so_part, ngay
    # Only decision number without date
    so_only = re.sub(r"^(?:số|so)\s*[:\-]?\s*", "", s, flags=re.IGNORECASE).strip(" \t\r\n,;:-\"'\\")
    return so_only, ""


def _find_tong_hop_col_indices(header_row: tuple[Any, ...]) -> dict[str, Any]:
    """Identify case-code and TĐC/ĐC decision column indices from header row."""
    code_cols: list[int] = []
    idx: dict[str, Any] = {
        "code_cols": code_cols,
        "cqdt_so": None,
        "cqdt_ngay": None,
        "cqdt_qd_va": None,
        "cqdt_qd_bc": None,
        "vks_so": None,
        "vks_ngay": None,
        "vks_qd_va": None,
        "vks_qd_bc": None,
    }
    for ci, raw in enumerate(header_row):
        h = _norm_text(raw).lower()
        if not h:
            continue
        if h in ("mã vụ án pm", "mã vụ án file qla", "mã va pm") or h.endswith("> mã va pm"):
            if ci not in code_cols:
                code_cols.append(ci)
        elif "cqđt" in h and ("tđc" in h or "đc" in h or "tạm đình chỉ" in h or "đình chỉ" in h):
            if "qđ vụ án" in h:
                idx["cqdt_qd_va"] = ci
            elif "qđ bị can" in h:
                idx["cqdt_qd_bc"] = ci
            elif h.endswith("> số") or h.endswith(" số"):
                idx["cqdt_so"] = ci
            elif "ngày" in h:
                idx["cqdt_ngay"] = ci
        elif "vks" in h and ("tđc" in h or "đc" in h or "tạm đình chỉ" in h or "đình chỉ" in h):
            if "qđ vụ án" in h:
                idx["vks_qd_va"] = ci
            elif "qđ bị can" in h:
                idx["vks_qd_bc"] = ci
            elif h.endswith("> số") or h.endswith(" số"):
                idx["vks_so"] = ci
            elif "ngày" in h:
                idx["vks_ngay"] = ci
    return idx


def load_tdc_lookup_from_tong_hop(
    filepath: str,
    prefer_source: str = "CQĐT",
    sheet_name: str | None = None,
    progress_cb: Callable[[str, str], None] | None = None,
) -> dict[str, dict[str, str]]:
    """
    Stream legacy Tong_hop_Vu_an.xlsx using openpyxl read_only mode and build a lightweight
    lookup dict keyed by normalized case code.

    Priority: prefer_source ("CQĐT" by default, falling back to "VKS" when CQĐT is empty).
    If a case code appears on multiple rows, the row with the newest decision date wins.
    No case content is printed or logged.
    """
    prefer_cqdt = str(prefer_source or "CQĐT").strip().upper() != "VKS"
    lookup: dict[str, dict[str, str]] = {}

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    try:
        target_sheet = sheet_name
        if not target_sheet:
            if "Tong_hop" in wb.sheetnames:
                target_sheet = "Tong_hop"
            else:
                target_sheet = wb.sheetnames[0]
        ws = wb[target_sheet]

        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        col_idx = _find_tong_hop_col_indices(header_row)
        code_cols: list[int] = col_idx["code_cols"]
        if not code_cols:
            return lookup

        i_cq_so = col_idx["cqdt_so"]
        i_cq_ngay = col_idx["cqdt_ngay"]
        i_cq_va = col_idx["cqdt_qd_va"]
        i_cq_bc = col_idx["cqdt_qd_bc"]
        i_vks_so = col_idx["vks_so"]
        i_vks_ngay = col_idx["vks_ngay"]
        i_vks_va = col_idx["vks_qd_va"]
        i_vks_bc = col_idx["vks_qd_bc"]

        total_rows = ws.max_row or 0
        for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
            if progress_cb and row_num % 10000 == 0:
                if total_rows:
                    progress_cb(
                        f"Đang quét sổ tổng hợp cũ: {row_num:,}/{total_rows:,} dòng...",
                        f"Đã lập chỉ mục {len(lookup):,} mã vụ án có thông tin TĐC/ĐC",
                    )
                else:
                    progress_cb(
                        f"Đang quét sổ tổng hợp cũ: {row_num:,} dòng...",
                        f"Đã lập chỉ mục {len(lookup):,} mã vụ án có thông tin TĐC/ĐC",
                    )

            codes: list[str] = []
            for ci in code_cols:
                if ci < len(row):
                    c = _norm_case_code(row[ci])
                    if c and c not in codes:
                        codes.append(c)
            if not codes:
                continue

            cq_va_so, cq_va_ng = _split_combined_qd_cell(row[i_cq_va]) if (i_cq_va is not None and i_cq_va < len(row)) else ("", "")
            cq_bc_so, cq_bc_ng = _split_combined_qd_cell(row[i_cq_bc]) if (i_cq_bc is not None and i_cq_bc < len(row)) else ("", "")
            vks_va_so, vks_va_ng = _split_combined_qd_cell(row[i_vks_va]) if (i_vks_va is not None and i_vks_va < len(row)) else ("", "")
            vks_bc_so, vks_bc_ng = _split_combined_qd_cell(row[i_vks_bc]) if (i_vks_bc is not None and i_vks_bc < len(row)) else ("", "")

            cq_so_sep = _norm_text(row[i_cq_so]) if (i_cq_so is not None and i_cq_so < len(row)) else ""
            cq_ng_sep = format_date_str(row[i_cq_ngay]) if (i_cq_ngay is not None and i_cq_ngay < len(row)) else ""
            vks_so_sep = _norm_text(row[i_vks_so]) if (i_vks_so is not None and i_vks_so < len(row)) else ""
            vks_ng_sep = format_date_str(row[i_vks_ngay]) if (i_vks_ngay is not None and i_vks_ngay < len(row)) else ""

            cq_so = cq_va_so or cq_bc_so or cq_so_sep
            cq_ngay = cq_va_ng or cq_bc_ng or cq_ng_sep
            vks_so = vks_va_so or vks_bc_so or vks_so_sep
            vks_ngay = vks_va_ng or vks_bc_ng or vks_ng_sep

            if not (cq_so or cq_ngay or vks_so or vks_ngay):
                continue

            if prefer_cqdt:
                so_qd = cq_so or vks_so
                ngay_qd = cq_ngay or vks_ngay
                if cq_so or cq_ngay:
                    co_quan = "Cơ quan điều tra"
                else:
                    co_quan = "Viện kiểm sát"
            else:
                so_qd = vks_so or cq_so
                ngay_qd = vks_ngay or cq_ngay
                if vks_so or vks_ngay:
                    co_quan = "Viện kiểm sát"
                else:
                    co_quan = "Cơ quan điều tra"

            entry = {
                "so_qd_tdc_dc": so_qd,
                "ngay_qd_tdc_dc": ngay_qd,
                "co_quan_qd_tdc_dc": co_quan,
            }
            new_dt = _extract_sort_date(ngay_qd)
            new_score = (new_dt, int(bool(so_qd)), int(bool(ngay_qd)))

            for code in codes:
                existing = lookup.get(code)
                if existing is None:
                    lookup[code] = entry
                else:
                    old_dt = _extract_sort_date(existing.get("ngay_qd_tdc_dc", ""))
                    old_score = (
                        old_dt,
                        int(bool(existing.get("so_qd_tdc_dc"))),
                        int(bool(existing.get("ngay_qd_tdc_dc"))),
                    )
                    if new_score > old_score:
                        lookup[code] = entry
    finally:
        wb.close()

    return lookup


def enrich_cases_tdc_from_lookup(
    records: list[dict[str, Any]],
    lookup: dict[str, dict[str, str]],
    overwrite: bool = False,
    overwrite_vks_with_cqdt: bool = True,
) -> dict[str, int]:
    """
    Enrich case records in-place with TĐC/ĐC decision info from lookup map.
    By default, empty fields are filled AND existing VKS decisions are overwritten
    when the lookup entry comes from CQĐT (overwrite_vks_with_cqdt=True).
    Returns aggregate counts only.
    """
    stats = {
        "total_records": len(records),
        "matched_cases": 0,
        "filled_so_qd": 0,
        "filled_ngay_qd": 0,
        "filled_co_quan": 0,
        "overwritten_vks": 0,
    }
    if not records or not lookup:
        return stats

    for rec in records:
        code = _norm_case_code(rec.get("ma_vu_an"))
        if not code:
            continue
        info = lookup.get(code)
        if not info:
            continue
        stats["matched_cases"] += 1

        so_new = _norm_text(info.get("so_qd_tdc_dc"))
        ngay_new = _norm_text(info.get("ngay_qd_tdc_dc"))
        cq_new = _norm_text(info.get("co_quan_qd_tdc_dc"))

        cq_old_low = _norm_text(rec.get("co_quan_qd_tdc_dc")).lower()
        is_old_vks = ("viện" in cq_old_low or "vks" in cq_old_low)
        is_new_cqdt = ("cơ quan điều tra" in cq_new.lower() or "cqđt" in cq_new.lower())
        should_override_vks = bool(overwrite_vks_with_cqdt and is_old_vks and is_new_cqdt)

        if should_override_vks:
            stats["overwritten_vks"] += 1

        allow_overwrite = overwrite or should_override_vks

        if so_new and (allow_overwrite or not _norm_text(rec.get("so_qd_tdc_dc"))):
            rec["so_qd_tdc_dc"] = so_new
            stats["filled_so_qd"] += 1
        if ngay_new and (allow_overwrite or not _norm_text(rec.get("ngay_qd_tdc_dc"))):
            rec["ngay_qd_tdc_dc"] = ngay_new
            stats["filled_ngay_qd"] += 1
        if cq_new and (allow_overwrite or not _norm_text(rec.get("co_quan_qd_tdc_dc"))):
            rec["co_quan_qd_tdc_dc"] = cq_new
            stats["filled_co_quan"] += 1

    return stats
