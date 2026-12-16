#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import re

from qlahs_app.normalizers import *

PLACEHOLDER_VALS = frozenset({
    "chưa xác định đơn vị", "chưa xác định đơn vị (mã cũ qlahs)",
    "khác / chưa rõ", "chưa xác định", "thụ lý mới",
    "đang kiểm sát điều tra", "none", "null", "",
    "tạm đình chỉ", "tạm đình chỉ (chưa rõ thời hiệu)", "chưa rõ thời hiệu",
    "chưa rõ", "chưa phân loại",
    "⏸️ tạm đình chỉ vụ án", "⏸️ tạm đình chỉ điều tra", "⏸️ tạm đình chỉ với bị can",
})

TIN_BAO_PLACEHOLDER_VALS = frozenset({
    "chưa xác định đơn vị", "chưa xác định đơn vị (mã cũ qlahs)",
    "khác / chưa rõ", "chưa xác định", "none", "null", "",
})

STAGE_PRECEDENCE = {
    "Tin báo": 1,
    "Điều tra": 2,
    "Truy tố": 3,
    "Sơ thẩm": 4,
    "Phúc thẩm": 5,
    "Thi hành án": 6,
    "GĐT/TT": 7,
}

def reconcile_and_merge_multiple_case_lists(parsed_files, progress_cb=None):
    """
    Rà soát, đối chiếu và hợp nhất nhiều file QLAHS (2, 3, 4, ... N files).
    Tự động so khớp theo Mã vụ án & Số QĐ khởi tố, bù đắp thông tin còn thiếu
    từ tất cả các file để tạo danh sách hợp nhất 27 cột đầy đủ 100%.
    
    parsed_files: danh sách các tuple (tên_file, định_dạng, danh_sách_bản_ghi)
    """
    def norm_key(s):
        return re.sub(r'[^a-zA-Z0-9]', '', str(s or '')).upper()

    master_records = []
    index_by_code = {}  # code_key -> index in master_records
    index_by_qd = {}    # qd_key -> index in master_records
    file_stats = []     # (fname, total, matched, new)
    total_matches = 0

    for file_idx, (fname, fmt, records) in enumerate(parsed_files):
        if progress_cb:
            progress_cb(
                f"Đang so khớp & bù đắp dữ liệu Tập tin {file_idx + 1}/{len(parsed_files)}...",
                f"{fname} ({len(records):,} vụ án)"
            )

        file_matched = 0
        file_new = 0

        for r in records:
            code_k = norm_key(r.get("ma_vu_an"))
            qd_raw = str(r.get("so_qd_khoi_to") or "").strip()
            dv_raw = str(r.get("don_vi_khoi_to") or r.get("vks_thu_ly") or "").strip()
            ngay_qd = str(r.get("ngay_qd_khoi_to") or "")
            m_yr = re.search(r'\b(20\d\d)\b', ngay_qd)
            nam_qd = m_yr.group(1) if m_yr else ""

            # Khóa phụ chỉ dùng khi số QĐ có độ dài hoặc đi kèm đơn vị & năm (tránh trùng số thứ tự nhỏ như 1, 2, 31, 101)
            qd_k = ""
            if qd_raw and len(qd_raw) >= 2:
                if nam_qd or dv_raw:
                    qd_k = norm_key(qd_raw + nam_qd + dv_raw)
                elif len(qd_raw) >= 5:  # Ví dụ C1121/QĐ-CSHS
                    qd_k = norm_key(qd_raw)

            target_idx = None
            # ƯU TIÊN SỐ 1 TUYỆT ĐỐI: Khớp theo Mã vụ án chính thức
            if code_k:
                if code_k in index_by_code:
                    target_idx = index_by_code[code_k]
                # Nếu có mã vụ án nhưng chưa có trong danh sách -> CHẮC CHẮN LÀ VỤ ÁN MỚI
                # Tuyệt đối không được gộp vào vụ khác chỉ vì trùng số QĐ khởi tố!
            elif qd_k and qd_k in index_by_qd:
                # Chỉ xét khớp số QĐ khởi tố khi bản ghi này KHÔNG CÓ mã vụ án
                target_idx = index_by_qd[qd_k]

            if target_idx is not None:
                # Đã có trong danh sách -> Tiến hành bù đắp dữ liệu
                target = master_records[target_idx]
                file_matched += 1
                total_matches += 1

                sources = target.get("_sources", [])
                if fname not in sources:
                    sources.append(fname)
                    target["_sources"] = sources
                if len(sources) > 1:
                    target["nguon_du_lieu"] = f"Khớp nối ({len(sources)} file): " + " + ".join(sources)
                else:
                    target["nguon_du_lieu"] = sources[0]

                # Bù đắp & làm giàu dữ liệu thông minh giữa các file
                for k, v in r.items():
                    if k.startswith("_") or k in ("stt", "nguon_du_lieu"):
                        continue
                    val_new = str(v or "").strip()
                    if not val_new:
                        continue
                    val_curr = str(target.get(k) or "").strip()

                    # Trường hiện tại rỗng hoặc chỉ là giá trị giữ chỗ -> Cập nhật ngay
                    if not val_curr or val_curr.lower() in PLACEHOLDER_VALS:
                        target[k] = v
                        continue

                    # Ngày hết thời hiệu: Luôn ưu tiên giá trị ngày hợp lệ nếu có
                    if k == "ngay_het_thoi_hieu":
                        if parse_date_safely(val_new) and not parse_date_safely(val_curr):
                            target[k] = val_new
                        continue

                    # Tên đơn vị cập nhật mới nhất: Ưu tiên TUYỆT ĐỐI số 1
                    elif k in ("ten_don_vi_moi_nhat", "don_vi_moi_nhat"):
                        if val_new and val_new.lower() not in PLACEHOLDER_VALS:
                            target["ten_don_vi_moi_nhat"] = val_new
                            u_std = clean_vks_unit_name(val_new)
                            if u_std and "chưa" not in u_std.lower():
                                target["vks_thu_ly"] = u_std
                        continue

                    # Cảnh báo thời hiệu / quá hạn: Luôn ưu tiên cảnh báo thực tế hơn giá trị mặc định
                    elif k in ("canh_bao_thoi_hieu", "canh_bao_qua_han"):
                        if any(x in val_new.lower() for x in ("sắp hết", "hết thời hiệu", "quá hạn")):
                            target[k] = val_new
                        continue

                    # Đơn vị VKS thụ lý: Ưu tiên đơn vị cụ thể (Khu vực X hoặc Phòng Y) hơn đơn vị chung chung
                    elif k == "vks_thu_ly":
                        # Nếu đã có đơn vị cập nhật mới nhất thì bảo lưu tuyệt đối
                        if target.get("ten_don_vi_moi_nhat"):
                            continue
                        is_new_specific = ("khu vực" in val_new.lower() or "phòng" in val_new.lower() or "p2" in val_new.lower())
                        is_curr_specific = ("khu vực" in val_curr.lower() or "phòng" in val_curr.lower() or "p2" in val_curr.lower())
                        if is_new_specific and not is_curr_specific:
                            target[k] = clean_vks_unit_name(v)
                        elif is_new_specific and is_curr_specific:
                            target[k] = clean_vks_unit_name(v)
                        else:
                            target[k] = clean_vks_unit_name(target.get(k))

                    # Tỉnh / Thành phố: Ưu tiên TP. Hồ Chí Minh nếu có
                    elif k == "tinh_thanh":
                        if "hồ chí minh" in val_new.lower() and "hồ chí minh" not in val_curr.lower():
                            target[k] = v

                    # Các trường mô tả chi tiết: Ưu tiên chuỗi dài hơn, chi tiết hơn
                    elif k in ("ten_vu_an", "dieu_luat", "bi_can_dau_vu", "don_vi_khoi_to"):
                        if len(val_new) > len(val_curr):
                            target[k] = v

                    # Phân loại tội: Ưu tiên thông tin rõ ràng
                    elif k == "loai_toi":
                        if val_curr.lower() in ("chưa rõ", "khác", "") and val_new.lower() not in ("chưa rõ", "khác", ""):
                            target[k] = v

                # Hợp nhất thông minh Giai đoạn tố tụng & Trạng thái vụ án theo tiến trình tố tụng hình sự
                new_gd = r.get("giai_doan") or detect_procedural_stage(r.get("trang_thai_vu_an"), fname, r.get("loai_thu_ly"))
                curr_gd = target.get("giai_doan") or detect_procedural_stage(target.get("trang_thai_vu_an"), target.get("nguon_du_lieu"), target.get("loai_thu_ly"))

                new_p = STAGE_PRECEDENCE.get(new_gd, 0)
                curr_p = STAGE_PRECEDENCE.get(curr_gd, 0)

                # Nếu file mới mang giai đoạn tố tụng tiến triển hơn (hoặc bản ghi hiện tại chưa rõ) -> Cập nhật giai đoạn & trạng thái mới nhất
                if new_p > curr_p or not curr_gd or curr_gd.lower() in ("chưa rõ", "khác", ""):
                    target["giai_doan"] = new_gd
                    if r.get("trang_thai_vu_an"):
                        target["trang_thai_vu_an"] = r["trang_thai_vu_an"]
                elif new_p == curr_p:
                    # Cùng giai đoạn: ưu tiên trạng thái chi tiết hơn hoặc có tiền tố chuẩn
                    new_st = str(r.get("trang_thai_vu_an") or "")
                    curr_st = str(target.get("trang_thai_vu_an") or "")
                    if len(new_st) > len(curr_st) or (":" in new_st and ":" not in curr_st):
                        target["trang_thai_vu_an"] = new_st

                normalize_case_stage_and_status(target, fname)

                for fld in ("lanh_dao_vien", "lanh_dao_phong", "can_bo_giai_quyet", "can_bo_thu_ly"):
                    val_fld_new = r.get(fld)
                    if val_fld_new:
                        val_fld_curr = target.get(fld)
                        if not val_fld_curr:
                            target[fld] = val_fld_new
                        else:
                            names_curr = [clean_person_name(x) for x in str(val_fld_curr).split(";") if clean_person_name(x)]
                            names_new = [clean_person_name(x) for x in str(val_fld_new).split(";") if clean_person_name(x)]
                            merged_names = list(dict.fromkeys(names_curr + names_new))
                            target[fld] = "; ".join(merged_names)

                # Ưu tiên ghi nhận cảnh báo nếu file mới có
                if r.get("canh_bao_qua_han"):
                    target["canh_bao_thoi_hieu"] = r["canh_bao_qua_han"]
                    target["muc_do_khan_cap"] = f"⚠️ {r['canh_bao_qua_han']}"
                elif r.get("canh_bao_thoi_hieu") and not target.get("canh_bao_thoi_hieu"):
                    target["canh_bao_thoi_hieu"] = r["canh_bao_thoi_hieu"]
                    target["muc_do_khan_cap"] = r.get("muc_do_khan_cap") or f"⚠️ {r['canh_bao_thoi_hieu']}"

                if code_k and code_k not in index_by_code:
                    index_by_code[code_k] = target_idx
                if qd_k and qd_k not in index_by_qd:
                    index_by_qd[qd_k] = target_idx
            else:
                # Vụ án mới -> Thêm vào master
                file_new += 1
                new_rec = dict(r)
                new_rec["_sources"] = [fname]
                new_rec["nguon_du_lieu"] = fname
                if new_rec.get("canh_bao_qua_han"):
                    new_rec["canh_bao_thoi_hieu"] = new_rec["canh_bao_qua_han"]
                    new_rec["muc_do_khan_cap"] = f"⚠️ {new_rec['canh_bao_qua_han']}"

                normalize_case_stage_and_status(new_rec, fname)
                new_idx = len(master_records)
                master_records.append(new_rec)

                if code_k:
                    index_by_code[code_k] = new_idx
                if qd_k:
                    index_by_qd[qd_k] = new_idx

        file_stats.append({
            "fname": fname,
            "total": len(records),
            "matched": file_matched,
            "new": file_new,
        })

    # Cập nhật số thứ tự STT chuẩn hóa, dọn dẹp biến nội bộ và gán đơn vị VKS thụ lý
    for idx, r in enumerate(master_records, 1):
        r["stt"] = idx
        r.pop("_sources", None)

        src = str(r.get("nguon_du_lieu") or "")
        unit_from_src = extract_unit_from_source(src)

        code = str(r.get("ma_vu_an") or "")
        is_new_code = bool(
            re.search(r'VA_E01\.59[._]\d{3}_\d{4}_\d+', code, re.I) or 
            re.search(r'VA_E01\.59_\d{4}_\d+', code, re.I)
        )

        curr_u = str(r.get("vks_thu_ly") or "").strip()
        is_unspecific = (
            not curr_u or 
            "chưa xác định" in curr_u.lower() or 
            "chưa rõ" in curr_u.lower() or 
            "mã cũ" in curr_u.lower() or
            curr_u.lower() in ("tp. hồ chí minh", "vksnd thành phố hồ chí minh", "vksnd tp.hcm")
        )

        # ƯU TIÊN SỐ 1 TUYỆT ĐỐI: Kế thừa đơn vị cập nhật mới nhất do người dùng rà soát bổ sung
        if r.get("ten_don_vi_moi_nhat") and str(r.get("ten_don_vi_moi_nhat")).strip():
            u_latest = clean_vks_unit_name(r["ten_don_vi_moi_nhat"])
            if u_latest and "chưa" not in u_latest.lower():
                r["vks_thu_ly"] = u_latest
        elif unit_from_src and (not is_new_code or is_unspecific):
            r["vks_thu_ly"] = unit_from_src
        elif r.get("vks_thu_ly"):
            r["vks_thu_ly"] = clean_vks_unit_name(r["vks_thu_ly"])
        elif unit_from_src:
            r["vks_thu_ly"] = unit_from_src
        else:
            r["vks_thu_ly"] = "Chưa rõ đơn vị VKS"

        # Chuẩn hóa triệt để giai đoạn tố tụng đồng bộ với trạng thái vụ án
        normalize_case_stage_and_status(r)

    return master_records, total_matches, file_stats



def reconcile_and_merge_case_lists(list_a, list_b):
    """Tương thích ngược đối chiếu 2 file"""
    merged, match_n, _ = reconcile_and_merge_multiple_case_lists([
        ("File 1", "CASE", list_a),
        ("File 2", "CASE", list_b)
    ])
    return merged, match_n



def reconcile_and_merge_multiple_tin_bao_lists(parsed_files, progress_cb=None):
    """
    Rà soát, đối chiếu và hợp nhất nhiều file Tin báo tội phạm QLAHS (2, 3, ... N files).
    Tự động so khớp theo Mã tin báo & Số thụ lý (Số TL) + Đơn vị VKS, bù đắp thông tin còn thiếu
    từ tất cả các file để tạo danh sách hợp nhất 36 cột đầy đủ nhất.
    """
    def norm_key(s):
        return re.sub(r'[^a-zA-Z0-9]', '', str(s or '')).upper()

    master_records = []
    index_by_code = {}   # norm_key(ma_tin_bao) -> idx in master_records
    index_by_stl = {}    # norm_key(so_thu_ly + vks_thu_ly) -> idx in master_records
    file_stats = []      # {"fname": fname, "total": ..., "matched": ..., "new": ...}
    total_matches = 0

    for file_idx, (fname, fmt, records) in enumerate(parsed_files):
        if progress_cb:
            progress_cb(
                f"Đang so khớp & bù đắp dữ liệu Tin báo Tập tin {file_idx + 1}/{len(parsed_files)}...",
                f"{fname} ({len(records):,} tin báo)"
            )

        file_matched = 0
        file_new = 0

        for r in records:
            code_k = norm_key(r.get("ma_tin_bao"))
            so_tl = str(r.get("so_thu_ly", "") or "").strip()
            vks_tl = str(r.get("vks_thu_ly", "") or "").strip()
            stl_k = norm_key(so_tl + vks_tl) if so_tl else ""

            target_idx = None
            # ƯU TIÊN SỐ 1 TUYỆT ĐỐI: Khớp theo Mã tin báo
            if code_k:
                if code_k in index_by_code:
                    target_idx = index_by_code[code_k]
                # Có mã tin báo riêng biệt -> Tuyệt đối không gộp nhầm
            elif stl_k and stl_k in index_by_stl:
                # Chỉ xét số thụ lý + đơn vị khi bản ghi này KHÔNG CÓ mã tin báo
                target_idx = index_by_stl[stl_k]

            if target_idx is not None:
                # Đã có trong danh sách -> Tiến hành bù đắp & làm giàu dữ liệu
                target = master_records[target_idx]
                file_matched += 1
                total_matches += 1

                sources = target.get("_sources", [])
                if fname not in sources:
                    sources.append(fname)
                    target["_sources"] = sources
                if len(sources) > 1:
                    target["nguon_du_lieu"] = f"Khớp nối ({len(sources)} file): " + " + ".join(sources)
                else:
                    target["nguon_du_lieu"] = f"Tệp: {sources[0]}"

                # Bù đắp & làm giàu dữ liệu tin báo thông minh
                for k, v in r.items():
                    if k.startswith("_") or k in ("stt", "nguon_du_lieu"):
                        continue
                    val_new = str(v or "").strip()
                    if not val_new:
                        continue
                    val_curr = str(target.get(k) or "").strip()

                    if not val_curr or val_curr.lower() in TIN_BAO_PLACEHOLDER_VALS:
                        target[k] = v
                        continue

                    if k == "ten_don_vi_moi_nhat":
                        target["vks_thu_ly"] = clean_vks_unit_name(val_new)
                    elif k == "vks_thu_ly":
                        is_new_specific = ("khu vực" in val_new.lower() or "phòng" in val_new.lower() or "p2" in val_new.lower())
                        is_curr_specific = ("khu vực" in val_curr.lower() or "phòng" in val_curr.lower() or "p2" in val_curr.lower())
                        if is_new_specific and not is_curr_specific:
                            target[k] = clean_vks_unit_name(v)
                        elif is_new_specific and is_curr_specific:
                            target[k] = clean_vks_unit_name(v)
                        else:
                            target[k] = clean_vks_unit_name(target.get(k))
                    elif k == "noi_dung_tin_bao" and len(val_new) > len(val_curr):
                        target["noi_dung_tin_bao"] = v
                    elif k in ("ksv_chinh", "ksv_phoi_hop", "dieu_tra_vien", "ld_vien_phu_trach", "ld_phong_phu_trach"):
                        if val_new and (not val_curr or val_curr.startswith("=")):
                            target[k] = v
                        elif val_new and val_curr:
                            names_curr = [clean_person_name(x) for x in val_curr.split(";") if clean_person_name(x)]
                            names_new = [clean_person_name(x) for x in val_new.split(";") if clean_person_name(x)]
                            target[k] = "; ".join(dict.fromkeys(names_curr + names_new))
                    elif k in ("thoi_han_den_ngay", "muc_do_khan_cap", "ngay_tam_dinh_chi", "ly_do_tam_dinh_chi",
                               "ngay_het_thoi_hieu", "so_ngay_con_lai_thoi_hieu", "canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu") and val_new and not val_curr:
                        target[k] = v
                    elif k == "canh_bao_thoi_hieu" and "🔴" in val_new and "🔴" not in val_curr:
                        target[k] = v
                        if r.get("canh_bao_chi_tiet_thoi_hieu"):
                            target["canh_bao_chi_tiet_thoi_hieu"] = r["canh_bao_chi_tiet_thoi_hieu"]
                        if r.get("so_ngay_con_lai_thoi_hieu"):
                            target["so_ngay_con_lai_thoi_hieu"] = r["so_ngay_con_lai_thoi_hieu"]

                if code_k and code_k not in index_by_code:
                    index_by_code[code_k] = target_idx
                if stl_k and stl_k not in index_by_stl:
                    index_by_stl[stl_k] = target_idx
            else:
                # Tin báo mới -> Thêm vào master
                file_new += 1
                new_rec = dict(r)
                new_rec["_sources"] = [fname]
                new_rec["nguon_du_lieu"] = f"Tệp: {fname}"

                new_idx = len(master_records)
                master_records.append(new_rec)

                if code_k:
                    index_by_code[code_k] = new_idx
                if stl_k:
                    index_by_stl[stl_k] = new_idx

        file_stats.append({
            "fname": fname,
            "total": len(records),
            "matched": file_matched,
            "new": file_new,
        })

    # Cập nhật STT, dọn biến tạm và gán đơn vị VKS thụ lý từ nguồn đối chiếu
    for idx, r in enumerate(master_records, 1):
        r["stt"] = idx
        r.pop("_sources", None)

        # Kế thừa đơn vị nếu có nguồn cập nhật
        dv_moi = str(r.get("ten_don_vi_moi_nhat") or "").strip()
        if dv_moi:
            u_std = clean_vks_unit_name(dv_moi)
            if u_std and "chưa" not in u_std.lower():
                r["vks_thu_ly"] = u_std
            r.pop("ten_don_vi_moi_nhat", None)
            continue
        r.pop("ten_don_vi_moi_nhat", None)

        src = str(r.get("nguon_du_lieu") or "")
        unit_from_src = extract_unit_from_source(src)

        code = str(r.get("ma_tin_bao") or "")
        is_new_code = bool(
            re.search(r'TB_E01\.59[._]\d{3}_\d{4}_\d+', code, re.I) or 
            re.search(r'TB_E01\.59_\d{4}_\d+', code, re.I)
        )

        curr_u = str(r.get("vks_thu_ly") or "").strip()
        is_unspecific = (
            not curr_u or 
            "chưa xác định" in curr_u.lower() or 
            "chưa rõ" in curr_u.lower() or 
            "mã cũ" in curr_u.lower() or
            curr_u.lower() in ("tp. hồ chí minh", "vksnd thành phố hồ chí minh", "vksnd tp.hcm")
        )

        if unit_from_src and (not is_new_code or is_unspecific):
            r["vks_thu_ly"] = unit_from_src
        elif r.get("vks_thu_ly") and "chưa" not in str(r.get("vks_thu_ly")).lower():
            r["vks_thu_ly"] = clean_vks_unit_name(r["vks_thu_ly"])
        elif unit_from_src:
            r["vks_thu_ly"] = unit_from_src
        else:
            u_code = parse_tin_bao_code_unit(code, unit_from_src)
            r["vks_thu_ly"] = u_code or "Chưa xác định đơn vị (Mã cũ QLAHS)"

        # Chuẩn hóa tiến độ & cảnh báo thời hiệu tin báo tội phạm (Đ.148 BLTTHS)
        normalize_tin_bao_status(r)

    return master_records, total_matches, file_stats



def reconcile_and_link_cases_defendants(case_files, defendant_files, progress_cb=None):
    """
    Rà soát, đối chiếu và LIÊN THÔNG DỮ LIỆU SỔ VỤ ÁN ⟷ DANH SÁCH BỊ CAN QLAHS.
    - Hợp nhất dữ liệu các tệp Vụ án (nếu có nhiều hơn 1 file).
    - Gom nhóm các bị can thành từng cụm/khối đồng phạm vụ án (theo header block hoặc mã vụ án).
    - Tự động liên thông 2 chiều:
      1. Khớp theo Mã vụ án mới (VD: VA_E01.59_2606_1297_001 -> VA_E01.59_2606_1297).
      2. Khớp theo Số CCCD/CMND bị can hoặc tên Bị can đầu vụ trong hồ sơ vụ án.
      3. Khớp đồng phạm: Khi 1 bị can trong khối khớp vụ án, toàn bộ đồng phạm trong khối cùng thuộc vụ án đó.
    - Làm giàu Sổ vụ án:
      * Bổ sung 'tong_bi_can' chuẩn xác.
      * Bổ sung 'bi_can_dau_vu' kèm CCCD.
      * Bổ sung cột 'danh_sach_bi_can_chi_tiet' đánh số thứ tự từng bị can trong vụ.
    - Phân tách bị can:
      * linked_defs: Bị can đã được liên thông chính xác sang Vụ án.
      * unlinked_defs: Bị can (đặc biệt là Mã cũ hoặc mã vụ án ngoài danh sách) chưa xác định được vụ án,
        được đánh dấu 'Xác minh sau' để kiểm tra lại trên phần mềm cũ theo yêu cầu người dùng.
    """
    def norm_s(s):
        return re.sub(r'[^a-zA-Z0-9]', '', str(s or '')).upper()
    def norm_txt(s):
        return re.sub(r'\s+', ' ', str(s or '')).strip().lower()

    if progress_cb:
        progress_cb("Đang tổng hợp danh sách vụ án...", "Khởi tạo dữ liệu...")

    if len(case_files) == 1:
        cases = [dict(c) for c in case_files[0][2]]
        case_stats = [{"fname": case_files[0][0], "total": len(cases), "matched": 0, "new": len(cases), "type": "Hồ sơ vụ án"}]
    else:
        cases, _, case_stats = reconcile_and_merge_multiple_case_lists(case_files, progress_cb)
        cases = [dict(c) for c in cases]
        for s in case_stats:
            s["type"] = "Hồ sơ vụ án"

    for c in cases:
        normalize_case_stage_and_status(c)

    case_by_code = {}
    case_by_cccd = {}
    case_by_word = {}
    for c in cases:
        cd = c.get("ma_vu_an")
        if cd:
            case_by_code[norm_s(cd)] = c
        c_bc = norm_txt(c.get("bi_can_dau_vu") or "")
        c_va = norm_txt(c.get("ten_vu_an") or "")
        combined = f"{c_bc} {c_va}".strip()
        if combined:
            for cccd_tok in re.findall(r'\d{9,}', combined):
                case_by_cccd.setdefault(cccd_tok, c)
            entry = (c, c_bc, c_va)
            for word in set(re.findall(r'\w+', combined)):
                case_by_word.setdefault(word, []).append(entry)

    def_records_all = []
    for fname, fmt, recs in defendant_files:
        for r in recs:
            r_copy = dict(r)
            r_copy["_fname"] = fname
            def_records_all.append(r_copy)

    has_blocks = any(r.get("block_idx") is not None for r in def_records_all)
    if has_blocks:
        grouped = {}
        for r in def_records_all:
            key = (r.get("_fname"), r.get("block_idx", 0))
            grouped.setdefault(key, []).append(r)
        blocks = list(grouped.values())
    else:
        grouped = {}
        blocks = []
        for r in def_records_all:
            mva = r.get("ma_vu_an")
            if mva:
                grouped.setdefault(norm_s(mva), []).append(r)
            else:
                blocks.append([r])
        blocks.extend(grouped.values())

    enriched_cases_map = {}
    linked_defs_all = []
    unlinked_defs_all = []

    for b_idx, blk in enumerate(blocks):
        if progress_cb:
            progress_cb(
                f"Đang đối chiếu & liên thông khối bị can {b_idx + 1}/{len(blocks)}...",
                f"Khối gồm {len(blk)} bị can ({blk[0].get('ten_bi_can', '')})"
            )

        target_case = None

        # 3.1 Khớp theo mã vụ án (ưu tiên)
        for d in blk:
            m_va = d.get("ma_vu_an")
            if m_va and norm_s(m_va) in case_by_code:
                target_case = case_by_code[norm_s(m_va)]
                break
            m_bc = d.get("ma_bi_can", "")
            m_match = re.match(r"^(VA_[A-Za-z0-9_\.]+?)_\d{2,3}$", m_bc)
            if m_match and norm_s(m_match.group(1)) in case_by_code:
                target_case = case_by_code[norm_s(m_match.group(1))]
                break

        # 3.2 Khớp theo CCCD hoặc Tên bị can (đặc biệt bị can đầu vụ hoặc trong tên vụ án)
        if not target_case:
            for d in blk:
                cccd_bc = str(d.get("so_cccd") or "").strip()
                if cccd_bc and len(cccd_bc) >= 9 and cccd_bc in case_by_cccd:
                    target_case = case_by_cccd[cccd_bc]
                    break
                name_bc = norm_txt(d.get("ten_bi_can"))
                if name_bc and len(name_bc) >= 4:
                    words = re.findall(r'\w+', name_bc)
                    if words:
                        candidates = None
                        for w in words:
                            w_list = case_by_word.get(w)
                            if not w_list:
                                candidates = None
                                break
                            if candidates is None or len(w_list) < len(candidates):
                                candidates = w_list
                        if candidates:
                            for c, c_bc, c_va in candidates:
                                if name_bc in c_bc or name_bc in c_va:
                                    target_case = c
                                    break
                if target_case:
                    break

        if target_case:
            c_code = norm_s(target_case.get("ma_vu_an", ""))
            enriched_cases_map[c_code or id(target_case)] = target_case

            c_defs = []
            for idx, d in enumerate(blk, 1):
                cccd_str = f" (CCCD: {d['so_cccd']})" if d.get("so_cccd") else ""
                tt_str = f" - {d['trang_thai']}" if d.get("trang_thai") else ""
                c_defs.append(f"{idx}. {d.get('ten_bi_can', '')}{cccd_str}{tt_str}")

            existing_details = target_case.get("danh_sach_bi_can_chi_tiet", "")
            if existing_details:
                target_case["danh_sach_bi_can_chi_tiet"] = existing_details + "\n" + "\n".join(c_defs)
            else:
                target_case["danh_sach_bi_can_chi_tiet"] = "\n".join(c_defs)

            curr_total = 0
            try:
                curr_total = int(str(target_case.get("tong_bi_can") or 0).strip() or 0)
            except Exception:
                pass
            unique_defs = {
                re.sub(r'^\d+\.\s*', '', line).strip().lower()
                for line in target_case["danh_sach_bi_can_chi_tiet"].splitlines()
                if line.strip()
            }
            unique_count = len(unique_defs)
            if curr_total < unique_count:
                target_case["tong_bi_can"] = unique_count

            if blk:
                d0 = blk[0]
                lead_curr = str(target_case.get("bi_can_dau_vu") or "").lower()
                if not lead_curr or "chưa" in lead_curr:
                    cc_lead = f" - {d0.get('so_cccd')}" if d0.get("so_cccd") else ""
                    target_case["bi_can_dau_vu"] = f"{d0.get('ten_bi_can')}{cc_lead}"

            for d in blk:
                d["ma_vu_an_linked"] = target_case.get("ma_vu_an", "")
                d["ten_vu_an_linked"] = target_case.get("ten_vu_an", "")
                d["giai_doan_linked"] = target_case.get("giai_doan", "")
                d["trang_thai_va_linked"] = target_case.get("trang_thai_vu_an", "")
                d["vks_thu_ly_linked"] = target_case.get("vks_thu_ly", "")
                linked_defs_all.append(d)
        else:
            for d in blk:
                d["ma_vu_an_linked"] = "Xác minh sau"
                d["ten_vu_an_linked"] = "Chờ đối soát từ PM cũ / Bổ sung hồ sơ vụ án"
                unlinked_defs_all.append(d)

    def_stats = []
    for fname, fmt, recs in defendant_files:
        linked_in_file = sum(1 for d in linked_defs_all if d.get("_fname") == fname)
        unlinked_in_file = sum(1 for d in unlinked_defs_all if d.get("_fname") == fname)
        def_stats.append({
            "fname": fname,
            "total": len(recs),
            "matched": linked_in_file,
            "new": unlinked_in_file,
            "type": "Danh sách bị can"
        })

    all_file_stats = case_stats + def_stats
    total_enriched = len(enriched_cases_map)
    return cases, total_enriched, all_file_stats, linked_defs_all, unlinked_defs_all







def compare_two_qlahs_periods(records_old, records_new, data_format=None):
    """
    So sánh biến động dữ liệu giữa 2 kỳ báo cáo QLAHS:
    - added: Danh sách hồ sơ mới phát sinh trong kỳ
    - resolved: Danh sách hồ sơ đã được giải quyết / kết thúc
    - worsened: Danh sách hồ sơ chuyển mức khẩn cấp về thời hạn / thời hiệu TNHS
    - continued: Danh sách hồ sơ tiếp tục tồn đọng / đang giải quyết
    """
    def norm_k(s):
        return re.sub(r'[^a-zA-Z0-9]', '', str(s or '')).upper()

    def get_urgency_level(r):
        u1 = str(r.get("muc_do_khan_cap") or "").lower()
        u2 = str(r.get("canh_bao_thoi_hieu") or "").lower()
        cb = u1 + " " + u2
        if "quá hạn" in cb:
            return 5
        if "🔴" in cb:
            return 4
        if "🟠" in cb:
            return 3
        if "🟡" in cb:
            return 2
        if "🟢" in cb:
            return 1
        return 0

    def make_sub_key(r):
        so_val = str(r.get("so_qd_khoi_to") or "").strip() or str(r.get("so_thu_ly") or "").strip()
        if not norm_k(so_val):
            return ""
        return norm_k(so_val + str(r.get("vks_thu_ly") or ""))

    old_by_code = {}
    old_by_sub = {}
    for r in records_old:
        code = norm_k(r.get("ma_tin_bao") or r.get("ma_vu_an"))
        if code:
            old_by_code[code] = r
        sub = make_sub_key(r)
        if sub:
            old_by_sub[sub] = r

    matched_old_keys = set()
    added = []
    worsened = []
    continued = []

    for r_new in records_new:
        c_k = norm_k(r_new.get("ma_tin_bao") or r_new.get("ma_vu_an"))
        s_k = make_sub_key(r_new)

        r_old = None
        if c_k and c_k in old_by_code:
            r_old = old_by_code[c_k]
            matched_old_keys.add(("code", c_k))
        elif s_k and s_k in old_by_sub:
            r_old = old_by_sub[s_k]
            matched_old_keys.add(("sub", s_k))

        if r_old is None:
            added.append(r_new)
        else:
            lvl_old = get_urgency_level(r_old)
            lvl_new = get_urgency_level(r_new)
            if lvl_new > lvl_old and lvl_new >= 2:
                rec_w = dict(r_new)
                rec_w["_old_urgency"] = r_old.get("muc_do_khan_cap") or r_old.get("canh_bao_thoi_hieu") or "Bình thường"
                rec_w["_new_urgency"] = r_new.get("muc_do_khan_cap") or r_new.get("canh_bao_thoi_hieu") or "Khẩn cấp"
                worsened.append(rec_w)
            else:
                continued.append(r_new)

    resolved = []
    for r_old in records_old:
        c_k = norm_k(r_old.get("ma_tin_bao") or r_old.get("ma_vu_an"))
        s_k = make_sub_key(r_old)
        is_m = False
        if c_k and ("code", c_k) in matched_old_keys:
            is_m = True
        elif s_k and ("sub", s_k) in matched_old_keys:
            is_m = True
        if not is_m:
            resolved.append(r_old)

    stats = {
        "total_old": len(records_old),
        "total_new": len(records_new),
        "n_added": len(added),
        "n_resolved": len(resolved),
        "n_worsened": len(worsened),
        "n_continued": len(continued),
        "net_change": len(records_new) - len(records_old)
    }

    return {
        "stats": stats,
        "added": added,
        "resolved": resolved,
        "worsened": worsened,
        "continued": continued,
        "data_format": data_format or "CASE"
    }


def is_missing_unit_label(val) -> bool:
    """Kiểm tra tên đơn vị VKS có đang bị trống, mang nhãn 'chưa rõ' hoặc chỉ ghi chung cấp TP.HCM."""
    s = str(val or "").strip().lower()
    if not s:
        return True
    if s in (
        "vksnd thành phố hồ chí minh",
        "viện kiểm sát nhân dân thành phố hồ chí minh",
        "vksnd tp.hcm",
        "vksnd tphcm",
        "tp. hồ chí minh",
        "tp.hcm",
    ):
        return True
    return any(
        kw in s
        for kw in (
            "chưa rõ",
            "chưa xác định",
            "chưa phân loại",
            "khác /",
            "none",
            "null",
        )
    )


def count_missing_unit_records(records: list[dict]) -> int:
    """Đếm số lượng bản ghi đang thiếu / chưa rõ Đơn vị VKS thụ lý."""
    return sum(1 for r in (records or []) if is_missing_unit_label(r.get("vks_thu_ly")))


def _norm_lookup_text(val) -> str:
    s = str(val or "").strip().lower()
    return re.sub(r"[\s\-_./,;:|()\[\]]+", "", s)


def _norm_lookup_code(val) -> str:
    return str(val or "").strip().upper()


def enrich_units_from_reference_records(
    target_records: list[dict],
    reference_records: list[dict] | None = None,
    unit_cache: dict[str, str] | None = None,
) -> dict:
    """Tra cứu chéo (Left-Join) để bù đắp Đơn vị VKS thụ lý cho các bản ghi chưa rõ đơn vị.

    Giữ nguyên 100% số lượng bản ghi của target_records (không thêm, không xóa dòng).
    """
    if not target_records:
        return {
            "total_missing_before": 0,
            "enriched_count": 0,
            "remaining_missing": 0,
            "learned_count": 0,
        }

    cache = unit_cache if isinstance(unit_cache, dict) else {}
    # Dọn dẹp các entry cache cũ mang nhãn chung/chưa xác định (ví dụ VKSND Thành phố Hồ Chí Minh)
    for _k_bad in [k for k, v in cache.items() if is_missing_unit_label(v)]:
        cache.pop(_k_bad, None)
    by_code: dict[str, str] = {}
    by_stl_date: dict[str, str] = {}
    by_name_def: dict[str, str] = {}
    by_name_units: dict[str, set[str]] = {}

    def _learn_from_record(rec: dict, allow_learn_cache: bool = True):
        raw_u = rec.get("vks_thu_ly")
        if is_missing_unit_label(raw_u):
            return
        u_clean = clean_vks_unit_name(str(raw_u).strip())
        if is_missing_unit_label(u_clean):
            return

        code = _norm_lookup_code(rec.get("ma_vu_an") or rec.get("ma_tin_bao"))
        if code:
            by_code.setdefault(code, u_clean)
            if allow_learn_cache:
                cache[code] = u_clean

        stl = _norm_lookup_text(rec.get("so_thu_ly"))
        ngay = _norm_lookup_text(rec.get("ngay_thu_ly") or rec.get("ngay_vks_thu_ly"))
        if stl and ngay:
            by_stl_date.setdefault(f"{stl}|{ngay}", u_clean)

        ten = _norm_lookup_text(rec.get("ten_vu_an") or rec.get("noi_dung_tin_bao"))
        bican = _norm_lookup_text(rec.get("bi_can_dau_vu") or rec.get("nguoi_bi_to_giac"))
        if ten and bican:
            by_name_def.setdefault(f"{ten}|{bican}", u_clean)
        if ten:
            by_name_units.setdefault(ten, set()).add(u_clean)

    for rec in (reference_records or []):
        _learn_from_record(rec, allow_learn_cache=True)

    # Cũng học các bản ghi đã có sẵn đơn vị ngay trong target_records
    for rec in target_records:
        _learn_from_record(rec, allow_learn_cache=True)

    total_missing_before = 0
    enriched_count = 0

    for rec in target_records:
        if not is_missing_unit_label(rec.get("vks_thu_ly")):
            continue
        total_missing_before += 1

        matched_unit = ""
        code = _norm_lookup_code(rec.get("ma_vu_an") or rec.get("ma_tin_bao"))
        if code:
            cand = by_code.get(code) or cache.get(code, "")
            if cand and not is_missing_unit_label(cand):
                matched_unit = cand

        if not matched_unit:
            stl = _norm_lookup_text(rec.get("so_thu_ly"))
            ngay = _norm_lookup_text(rec.get("ngay_thu_ly") or rec.get("ngay_vks_thu_ly"))
            if stl and ngay:
                matched_unit = by_stl_date.get(f"{stl}|{ngay}", "")

        if not matched_unit:
            ten = _norm_lookup_text(rec.get("ten_vu_an") or rec.get("noi_dung_tin_bao"))
            bican = _norm_lookup_text(rec.get("bi_can_dau_vu") or rec.get("nguoi_bi_to_giac"))
            if ten and bican:
                matched_unit = by_name_def.get(f"{ten}|{bican}", "")
            if not matched_unit and ten:
                cands = by_name_units.get(ten, set())
                if len(cands) == 1:
                    matched_unit = next(iter(cands))

        if matched_unit and not is_missing_unit_label(matched_unit):
            u_final = clean_vks_unit_name(matched_unit)
            rec["vks_thu_ly"] = u_final
            if code:
                cache[code] = u_final
            enriched_count += 1

    remaining_missing = count_missing_unit_records(target_records)
    return {
        "total_missing_before": total_missing_before,
        "enriched_count": enriched_count,
        "remaining_missing": remaining_missing,
        "learned_count": len(cache),
    }




