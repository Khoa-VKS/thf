#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Bộ kiểm thử tự động toàn diện (Automated Test Suite) cho Hệ thống Chuẩn hóa & Đối chiếu QLAHS.
Chạy bằng lệnh: python -m unittest discover -s tests -v
"""

import ast
import copy
import os
import sys
import tempfile
import unittest
from datetime import date, datetime, timedelta

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

import openpyxl

from qlahs_app.config import (
    get_all_custom_list_presets,
    get_resource_path,
    load_app_config,
    update_current_config,
)
from qlahs_app.normalizers import (
    clean_person_name,
    clean_vks_unit_name,
    extract_officers_from_text,
    extract_unit_from_source,
    format_date_str,
    normalize_case_stage_and_status,
    normalize_tin_bao_status,
    parse_case_code_unit,
    parse_date_safely,
    parse_tin_bao_code_unit,
    update_case_urgency_and_statute,
)
from qlahs_app.parsers import (
    detect_data_format,
    detect_header_row,
    infer_column_mapping,
    load_excel_and_parse,
    parse_adaptive_rows,
    parse_qlahs_case_rows,
    parse_qlahs_raw_tin_bao_copy_rows,
    read_template_headers,
)
from qlahs_app.reconcilers import (
    compare_two_qlahs_periods,
    reconcile_and_link_cases_defendants,
    reconcile_and_merge_multiple_case_lists,
    reconcile_and_merge_multiple_tin_bao_lists,
)
from qlahs_app.exporters import (
    POSTER_TEMPLATE_NAMES,
    build_executive_tin_bao_pivot_summary,
    create_tin_bao_thoi_hieu_pivot_sheet,
    export_case_enriched_to_excel,
    export_case_records_to_excel,
    export_custom_list_to_excel,
    export_diff_to_excel,
    export_reconciliation_excel,
    export_thoi_hieu_summary_png,
    export_tin_bao_to_excel,
    extract_pivot_table_grid,
    extract_pivot_table_rows,
    filter_records_by_preset,
    generate_executive_brief_text,
)


class TestUnitAndCodeNormalization(unittest.TestCase):
    def test_clean_vks_unit_name(self):
        self.assertEqual(
            clean_vks_unit_name("Phòng Công tố và Kiểm sát điều tra án trật tự xã hội (Phòng 2)/VKSND TP.HCM"),
            "Phòng 2 - VKSND TP.HCM",
        )
        self.assertEqual(
            clean_vks_unit_name("Viện Kiểm sát nhân dân Khu vực 6 - Hồ Chí Minh/VKSND TP.HCM"),
            "VKSND Khu vực 6",
        )
        self.assertEqual(
            clean_vks_unit_name("copy tay tin báo.xlsx"),
            "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)",
        )

    def test_parse_tin_bao_code_unit_new_vs_old(self):
        self.assertEqual(parse_tin_bao_code_unit("TB_E01.59.006_2609_0009"), "VKSND Khu vực 6")
        self.assertEqual(parse_tin_bao_code_unit("TB_E01.59.015_2610_0005"), "VKSND Khu vực 15")
        self.assertEqual(
            parse_tin_bao_code_unit("TB_E01.59_2608_0005"),
            "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)",
        )
        # Mã cũ không có TB_ -> không suy đoán
        self.assertEqual(parse_tin_bao_code_unit("E01.59.32 - 930"), "Chưa xác định đơn vị (Mã cũ QLAHS)")
        self.assertEqual(parse_tin_bao_code_unit("010203 - 719"), "Chưa xác định đơn vị (Mã cũ QLAHS)")

    def test_parse_case_code_unit(self):
        _, u_kv = parse_case_code_unit("VA_E01.59.004_2608_0012")
        self.assertEqual(u_kv, "VKSND Khu vực 4")
        _, u_tp = parse_case_code_unit("VA_E01.59_2608_0012")
        self.assertEqual(u_tp, "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)")
        _, u_old = parse_case_code_unit("010203 - 123")
        self.assertEqual(u_old, "Chưa xác định đơn vị (Mã cũ QLAHS)")

    def test_extract_unit_from_source(self):
        self.assertEqual(extract_unit_from_source("KHU VỰC 6.ĐT.xlsx"), "VKSND Khu vực 6")
        self.assertEqual(extract_unit_from_source("KV16_TT.xlsx"), "VKSND Khu vực 16")
        self.assertEqual(extract_unit_from_source("P2.xlsx"), "Phòng 2 - VKSND TP.HCM")


class TestDatePersonStatusNormalization(unittest.TestCase):
    def test_date_helpers(self):
        d = parse_date_safely("25/11/2026")
        self.assertIsNotNone(d)
        self.assertEqual((d.year, d.month, d.day), (2026, 11, 25))
        self.assertEqual(format_date_str("2026-11-25"), "25/11/2026")

    def test_extract_officers_and_clean_name(self):
        txt = 'Lừa đảo chiếm đoạt tài sản (PVT: Võ Quang Huy; KSV: Hoàng Thị Thanh Hà; Cv: Lê Nguyễn Trang Thy)'
        extracted = extract_officers_from_text(txt)
        self.assertIn("KSV: Hoàng Thị Thanh Hà", extracted)
        self.assertEqual(clean_person_name("  KSV: Nguyễn Văn A "), "Nguyễn Văn A")

    def test_tin_bao_tam_dinh_chi_label(self):
        rec = {
            "ma_tin_bao": "TB_E01.59.016_2608_0127",
            "ket_qua_giai_quyet": "Tạm đình chỉ",
            "muc_do_khan_cap": "⏸ Tạm đình chỉ vụ án",
        }
        normalize_tin_bao_status(rec)
        self.assertEqual(rec["muc_do_khan_cap"], "⏸️ Tạm đình chỉ giải quyết")
        self.assertNotIn("vụ án", rec["muc_do_khan_cap"].lower())

    def test_case_stage_and_status(self):
        rec = {
            "ma_vu_an": "VA_E01.59.002_2609_0001",
            "giai_doan": "Truy tố",
            "trang_thai_vu_an": "Đang giải quyết",
        }
        normalize_case_stage_and_status(rec)
        self.assertEqual(rec["giai_doan"], "Truy tố")


class TestFormatDetectionAndParsers(unittest.TestCase):
    def test_detect_data_format_variants(self):
        raw_tb_copy = [
            ["STT", "Thông tin tin báo", "Thông tin tội danh", "Trạng thái hồ sơ", "Trạng thái biểu mẫu"],
            ["1", "TB_E01.59.006_2609_0009", "Chương: ...", "Giai đoạn tin báo:", "Phát hành văn bản: 1"],
        ]
        self.assertEqual(detect_data_format(raw_tb_copy), "TIN_BAO_RAW")

        std_case = [
            ["STT", "Mã vụ án", "Đơn vị VKS thụ lý", "Giai đoạn tố tụng"],
            ["1", "VA_E01.59.002_2609_0001", "VKSND Khu vực 2", "Điều tra"],
        ]
        self.assertEqual(detect_data_format(std_case), "STANDARDIZED_CASE")

        std_tb = [
            ["STT", "Mã tin báo", "Đơn vị VKS thụ lý", "Cán bộ kiểm sát"],
            ["1", "TB_E01.59.006_2609_0009", "VKSND Khu vực 6", "Nguyễn Văn A"],
        ]
        self.assertEqual(detect_data_format(std_tb), "STANDARDIZED_TIN_BAO")

    def test_parse_raw_tin_bao_copy_rows(self):
        raw_rows = [
            ["STT", "Thông tin tin báo", "Thông tin tội danh", "Trạng thái hồ sơ", "Trạng thái biểu mẫu"],
            ["1", "TB_E01.59_2608_0005", "Chương: Các tội xâm phạm sở hữu", "Giai đoạn tin báo:", ""],
            ["", "Lừa đảo chiếm đoạt tài sản (PVT: Võ Quang Huy; KSV: Hoàng Thị Thanh Hà)", "Tội danh: Điều: 174 - Lừa đảo", "Đang giải quyết", ""],
            ["", "Ngày VKS thụ lý: 30/07/2026", "Thông tin người tố giác: Phạm Việt Đoàn", "", ""],
            ["", "Ngày hết hạn giải quyết: 30/01/2027", "", "", ""],
            ["", "Phân loại: Tố giác", "", "", ""],
            ["2", "E01.59.32 - 931", "Chương: Các tội xâm phạm trật tự quản lý hành chính", "Giai đoạn tin báo:", ""],
            ["", "Số Tđc 34/15.11.2016", "Tội danh: Điều: 341", "Tạm đình chỉ", ""],
            ["", "Ngày VKS thụ lý: 26/10/2016", "", "", ""],
            ["", "Không tính thời hiệu", "", "", ""],
        ]
        recs = parse_qlahs_raw_tin_bao_copy_rows(raw_rows, filename="copy tay tin báo.xlsx")
        self.assertEqual(len(recs), 2)

        r1, r2 = recs[0], recs[1]
        self.assertEqual(r1["ma_tin_bao"], "TB_E01.59_2608_0005")
        self.assertEqual(r1["ksv_chinh"], "Hoàng Thị Thanh Hà")
        self.assertEqual(r1["vks_thu_ly"], "Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)")

        self.assertEqual(r2["ma_tin_bao"], "E01.59.32 - 931")
        self.assertEqual(r2["so_thu_ly"], "34")
        self.assertEqual(r2["ngay_tam_dinh_chi"], "15/11/2016")
        self.assertEqual(r2["ngay_het_thoi_hieu"], "Không tính thời hiệu")
        self.assertEqual(r2["vks_thu_ly"], "Chưa xác định đơn vị (Mã cũ QLAHS)")
        self.assertNotIn("Không tính thời hiệu", r2["noi_dung_tin_bao"])

    def test_parse_case_rows(self):
        raw_rows = [
            ["STT", "Thông tin vụ án", "Thông tin thụ lý", "Thông tin điều tra", "Trạng thái hồ sơ"],
            ["1", "VA_E01.59.002_2609_0001", "Số thụ lý: 123/2026", "Cơ quan điều tra: CA TP.HCM", "Giai đoạn: Điều tra"],
            ["", "Trộm cắp tài sản", "Ngày thụ lý: 01/09/2026", "", "Đang điều tra"],
        ]
        recs = parse_qlahs_case_rows(raw_rows, filename="so_vu_an.xlsx")
        self.assertEqual(len(recs), 1)
        self.assertEqual(recs[0]["ma_vu_an"], "VA_E01.59.002_2609_0001")
        self.assertEqual(recs[0]["vks_thu_ly"], "VKSND Khu vực 2")


class TestReconcilers(unittest.TestCase):
    def test_reconcile_tin_bao_merge(self):
        f1 = ("f1.xlsx", "TIN_BAO", [
            {"ma_tin_bao": "TB_E01.59.006_2609_0009", "vks_thu_ly": "VKSND Khu vực 6", "ksv_chinh": ""},
        ])
        f2 = ("f2.xlsx", "TIN_BAO", [
            {"ma_tin_bao": "TB_E01.59.006_2609_0009", "vks_thu_ly": "VKSND Khu vực 6", "ksv_chinh": "Nguyễn Văn A"},
            {"ma_tin_bao": "TB_E01.59.003_2610_0008", "vks_thu_ly": "VKSND Khu vực 3", "ksv_chinh": "Trần Thị B"},
        ])
        merged, matches, _ = reconcile_and_merge_multiple_tin_bao_lists([f1, f2])
        self.assertEqual(len(merged), 2)
        self.assertEqual(matches, 1)
        self.assertEqual(merged[0]["ksv_chinh"], "Nguyễn Văn A")

    def test_reconcile_cases_and_defendants_link(self):
        case_files = [("cases.xlsx", "CASE", [
            {"ma_vu_an": "VA_E01.59.002_2609_0001", "ten_vu_an": "Trộm cắp", "vks_thu_ly": "VKSND Khu vực 2"},
        ])]
        def_files = [("defs.xlsx", "DEFENDANT", [
            {"ma_vu_an": "VA_E01.59.002_2609_0001", "ma_bi_can": "VA_E01.59.002_2609_0001_001", "ten_bi_can": "Lê Văn C", "so_cccd": "079090001234", "block_idx": 0},
        ])]
        enriched, total_enriched, _, linked, unlinked = reconcile_and_link_cases_defendants(case_files, def_files)
        self.assertEqual(len(enriched), 1)
        self.assertEqual(total_enriched, 1)
        self.assertEqual(len(linked), 1)
        self.assertEqual(len(unlinked), 0)
        self.assertIn("Lê Văn C", enriched[0]["bi_can_dau_vu"])


class TestExporters(unittest.TestCase):
    def test_export_tin_bao_with_dispatch_sorted_az(self):
        records = [
            {"ma_tin_bao": "TB_2", "vks_thu_ly": "VKSND Khu vực 9", "ngay_vks_thu_ly": "01/09/2026", "ket_qua_giai_quyet": "Tạm đình chỉ", "canh_bao_chi_tiet_thoi_hieu": "Đã hết thời hiệu truy cứu TNHS"},
            {"ma_tin_bao": "TB_1", "vks_thu_ly": "Phòng 2 - VKSND TP.HCM", "ngay_vks_thu_ly": "02/09/2026", "ket_qua_giai_quyet": "Đang giải quyết", "canh_bao_chi_tiet_thoi_hieu": "Sắp hết thời hiệu truy cứu TNHS"},
            {"ma_tin_bao": "TB_3", "vks_thu_ly": "VKSND Khu vực 1", "ngay_vks_thu_ly": "03/09/2026", "ket_qua_giai_quyet": "Đang giải quyết", "canh_bao_chi_tiet_thoi_hieu": "Trong thời hiệu truy cứu TNHS"},
        ]
        tmp = os.path.join(tempfile.gettempdir(), "unittest_tb_export.xlsx")
        try:
            export_tin_bao_to_excel(records, tmp)
            wb = openpyxl.load_workbook(tmp, data_only=True)
            self.assertIn("Pivot_Thoi_Hieu_Tin_Bao", wb.sheetnames)
            self.assertIn("Danh_Sach_Gui_Don_Vi", wb.sheetnames)
            ws_d = wb["Danh_Sach_Gui_Don_Vi"]
            # Chỉ giữ 2 vụ việc cảnh báo trên Pivot_Thoi_Hieu_Tin_Bao (loại TB_3 Trong thời hiệu) & xếp A-Z
            self.assertEqual(ws_d.max_row, 4)
            self.assertEqual(ws_d.cell(3, 5).value, "Phòng 2 - VKSND TP.HCM")
            self.assertEqual(ws_d.cell(4, 5).value, "VKSND Khu vực 9")
            wb.close()
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)

    def test_export_case_with_dispatch_sorted_az(self):
        cases = [
            {"ma_vu_an": "VA_2", "so_qd_khoi_to": "10", "ngay_qd_khoi_to": "05/05/2020", "loai_thu_ly": "Thụ lý mới", "vks_thu_ly": "VKSND Khu vực 5", "giai_doan": "Điều tra", "trang_thai_vu_an": "Tạm đình chỉ"},
            {"ma_vu_an": "VA_1", "so_qd_khoi_to": "02", "ngay_qd_khoi_to": "01/02/2020", "loai_thu_ly": "Thụ lý mới", "vks_thu_ly": "Phòng 2 - VKSND TP.HCM", "giai_doan": "Truy tố", "trang_thai_vu_an": "Tạm đình chỉ"},
        ]
        tmp = os.path.join(tempfile.gettempdir(), "unittest_case_export.xlsx")
        try:
            export_case_records_to_excel(cases, tmp)
            wb = openpyxl.load_workbook(tmp, data_only=True)
            self.assertIn("Pivot_Giai_Doan_VKS", wb.sheetnames)
            self.assertIn("Danh_Sach_Gui_Don_Vi", wb.sheetnames)
            ws_d = wb["Danh_Sach_Gui_Don_Vi"]
            self.assertEqual(ws_d.cell(2, 1).value, "STT")
            self.assertEqual(ws_d.cell(2, 6).value, "Đơn vị VKS thụ lý")
            self.assertEqual(ws_d.cell(3, 6).value, "Phòng 2 - VKSND TP.HCM")
            self.assertEqual(ws_d.cell(4, 6).value, "VKSND Khu vực 5")
            wb.close()
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)


class TestEntryPointAndResources(unittest.TestCase):
    def test_resource_paths_and_config(self):
        ico = get_resource_path("logo_vks.ico")
        self.assertTrue(os.path.exists(ico), f"Missing icon at {ico}")
        cfg = load_app_config()
        self.assertIn("agency_name", cfg)

    def test_main_entrypoint_reexports(self):
        import Phan_Mem_Chuan_Hoa_QLAHS_Desktop as entry
        for attr in ("QLAHSApp", "load_excel_and_parse", "export_tin_bao_to_excel", "export_case_records_to_excel"):
            self.assertTrue(hasattr(entry, attr), f"Missing re-export: {attr}")


class TestConfigAndThresholds(unittest.TestCase):
    def setUp(self):
        import qlahs_app.config as cfg_mod
        self._original_cfg = copy.deepcopy(cfg_mod.CURRENT_CONFIG)

    def tearDown(self):
        update_current_config(self._original_cfg)

    def test_update_current_config_preserves_identity_across_modules(self):
        import qlahs_app.config as cfg_mod
        import qlahs_app.normalizers as norm_mod
        import qlahs_app.parsers as parser_mod
        import qlahs_app.exporters as exp_mod

        initial_id = id(cfg_mod.CURRENT_CONFIG)
        self.assertIs(cfg_mod.CURRENT_CONFIG, norm_mod.CURRENT_CONFIG)
        self.assertIs(cfg_mod.CURRENT_CONFIG, parser_mod.CURRENT_CONFIG)
        self.assertIs(cfg_mod.CURRENT_CONFIG, exp_mod.CURRENT_CONFIG)

        updated = copy.deepcopy(self._original_cfg)
        updated["agency_name"] = "Test Agency Identity Check"
        updated["warning_thresholds"] = {
            "urgent_days": 5,
            "very_urgent_days": 10,
            "warning_days": 20,
        }

        ret = update_current_config(updated)
        self.assertEqual(id(ret), initial_id)
        self.assertIs(cfg_mod.CURRENT_CONFIG, norm_mod.CURRENT_CONFIG)
        self.assertIs(cfg_mod.CURRENT_CONFIG, parser_mod.CURRENT_CONFIG)
        self.assertIs(cfg_mod.CURRENT_CONFIG, exp_mod.CURRENT_CONFIG)
        self.assertEqual(norm_mod.CURRENT_CONFIG["agency_name"], "Test Agency Identity Check")
        self.assertEqual(parser_mod.CURRENT_CONFIG["warning_thresholds"]["urgent_days"], 5)
        self.assertEqual(exp_mod.CURRENT_CONFIG["warning_thresholds"]["warning_days"], 20)

    def test_custom_warning_thresholds_affect_normalizers(self):
        custom_cfg = copy.deepcopy(self._original_cfg)
        custom_cfg["warning_thresholds"] = {
            "urgent_days": 5,
            "very_urgent_days": 10,
            "warning_days": 20,
        }
        update_current_config(custom_cfg)

        today = date.today()
        d_4 = (today + timedelta(days=4)).strftime("%d/%m/%Y")
        d_8 = (today + timedelta(days=8)).strftime("%d/%m/%Y")
        d_12 = (today + timedelta(days=12)).strftime("%d/%m/%Y")
        d_25 = (today + timedelta(days=25)).strftime("%d/%m/%Y")

        # update_case_urgency_and_statute
        rec_case_4 = {"ngay_het_thoi_hieu": d_4}
        update_case_urgency_and_statute(rec_case_4, today_date=today)
        self.assertTrue(rec_case_4["muc_do_khan_cap"].startswith("🔴"))

        rec_case_8 = {"ngay_het_thoi_hieu": d_8}
        update_case_urgency_and_statute(rec_case_8, today_date=today)
        self.assertTrue(rec_case_8["muc_do_khan_cap"].startswith("🟠"))

        rec_case_12 = {"ngay_het_thoi_hieu": d_12}
        update_case_urgency_and_statute(rec_case_12, today_date=today)
        self.assertTrue(rec_case_12["muc_do_khan_cap"].startswith("🟡"))

        rec_case_25 = {"ngay_het_thoi_hieu": d_25}
        update_case_urgency_and_statute(rec_case_25, today_date=today)
        self.assertTrue(rec_case_25["muc_do_khan_cap"].startswith("🟢"))

        # normalize_tin_bao_status
        rec_tb_4 = {"ma_tin_bao": "TB_1", "ket_qua_giai_quyet": "Đang giải quyết", "ngay_het_thoi_hieu": d_4}
        normalize_tin_bao_status(rec_tb_4)
        self.assertTrue(rec_tb_4["muc_do_khan_cap"].startswith("🔴"))

        rec_tb_8 = {"ma_tin_bao": "TB_1B", "ket_qua_giai_quyet": "Đang giải quyết", "ngay_het_thoi_hieu": d_8}
        normalize_tin_bao_status(rec_tb_8)
        self.assertTrue(rec_tb_8["muc_do_khan_cap"].startswith("🟠"))

        rec_tb_12 = {"ma_tin_bao": "TB_2", "ket_qua_giai_quyet": "Đang giải quyết", "ngay_het_thoi_hieu": d_12}
        normalize_tin_bao_status(rec_tb_12)
        self.assertTrue(rec_tb_12["muc_do_khan_cap"].startswith("🟡"))

        rec_tb_25 = {"ma_tin_bao": "TB_3", "ket_qua_giai_quyet": "Đang giải quyết", "ngay_het_thoi_hieu": d_25}
        normalize_tin_bao_status(rec_tb_25)
        self.assertTrue(rec_tb_25["canh_bao_thoi_hieu"].startswith("🟢"))

    def test_config_py_has_single_top_level_definitions(self):
        config_path = os.path.join(PROJECT_ROOT, "qlahs_app", "config.py")
        with open(config_path, "r", encoding="utf-8") as f:
            tree = ast.parse(f.read(), filename=config_path)

        counts = {
            "DEFAULT_APP_CONFIG": 0,
            "CURRENT_CONFIG": 0,
            "PROVINCE_RULES": 0,
        }
        for node in tree.body:
            if isinstance(node, ast.Assign):
                for target in node.targets:
                    if isinstance(target, ast.Name) and target.id in counts:
                        counts[target.id] += 1
            elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
                if node.target.id in counts:
                    counts[node.target.id] += 1

        for name, count in counts.items():
            self.assertEqual(count, 1, f"Expected exactly 1 top-level definition of {name}, found {count}")


class TestPhase4Regressions(unittest.TestCase):
    def test_compare_two_qlahs_periods_categories_and_empty_subkeys(self):
        records_old = [
            {"ma_vu_an": "VA_1", "vks_thu_ly": "VKSND Khu vực 1", "muc_do_khan_cap": "🟢 Bình thường"},
            {"ma_vu_an": "VA_2", "vks_thu_ly": "VKSND Khu vực 2", "muc_do_khan_cap": "🟡 Cảnh báo"},
            {"ma_vu_an": "VA_3", "vks_thu_ly": "VKSND Khu vực 3", "muc_do_khan_cap": "🟢 Bình thường"},
        ]
        records_new = [
            {"ma_vu_an": "VA_1", "vks_thu_ly": "VKSND Khu vực 1", "muc_do_khan_cap": "🔴 Khẩn cấp"},
            {"ma_vu_an": "VA_2", "vks_thu_ly": "VKSND Khu vực 2", "muc_do_khan_cap": "🟡 Cảnh báo"},
            {"ma_vu_an": "VA_4", "vks_thu_ly": "VKSND Khu vực 4", "muc_do_khan_cap": "🟢 Bình thường"},
        ]
        diff = compare_two_qlahs_periods(records_old, records_new, data_format="CASE")
        self.assertEqual(diff["stats"]["n_added"], 1)
        self.assertEqual(diff["stats"]["n_resolved"], 1)
        self.assertEqual(diff["stats"]["n_worsened"], 1)
        self.assertEqual(diff["stats"]["n_continued"], 1)
        self.assertEqual(diff["added"][0]["ma_vu_an"], "VA_4")
        self.assertEqual(diff["resolved"][0]["ma_vu_an"], "VA_3")
        self.assertEqual(diff["worsened"][0]["ma_vu_an"], "VA_1")
        self.assertEqual(diff["continued"][0]["ma_vu_an"], "VA_2")

        # 2 hồ sơ thiếu so_qd_khoi_to & so_thu_ly cùng vks_thu_ly không được gộp nhầm
        old_missing = [
            {"vks_thu_ly": "VKSND Khu vực 1", "ten_vu_an": "Vụ án A", "so_qd_khoi_to": "", "so_thu_ly": ""},
            {"vks_thu_ly": "VKSND Khu vực 1", "ten_vu_an": "Vụ án B", "so_qd_khoi_to": "", "so_thu_ly": ""},
        ]
        new_missing = [
            {"vks_thu_ly": "VKSND Khu vực 1", "ten_vu_an": "Vụ án C", "so_qd_khoi_to": "", "so_thu_ly": ""},
        ]
        diff_missing = compare_two_qlahs_periods(old_missing, new_missing, data_format="CASE")
        self.assertEqual(len(diff_missing["added"]), 1)
        self.assertEqual(len(diff_missing["resolved"]), 2)
        self.assertEqual(len(diff_missing["continued"]), 0)
        self.assertEqual(len(diff_missing["worsened"]), 0)

    def test_reconcile_cases_defendants_accumulates_unique_and_cccd_name_lookup(self):
        case_files = [(
            "cases.xlsx",
            "CASE",
            [
                {
                    "ma_vu_an": "VA_E01.59.002_2609_0010",
                    "ten_vu_an": "Lừa đảo chiếm đoạt tài sản",
                    "bi_can_dau_vu": "Nguyễn Văn A (079090001111)",
                    "vks_thu_ly": "VKSND Khu vực 2",
                },
                {
                    "ma_vu_an": "VA_E01.59.003_2609_0020",
                    "ten_vu_an": "Cố ý gây thương tích",
                    "bi_can_dau_vu": "Hoàng Văn D",
                    "vks_thu_ly": "VKSND Khu vực 3",
                },
            ],
        )]
        def_files = [
            (
                "defs1.xlsx",
                "DEFENDANT",
                [
                    {"ma_vu_an": "VA_E01.59.002_2609_0010", "ten_bi_can": "Nguyễn Văn A", "so_cccd": "079090001111", "block_idx": 0},
                    {"ma_vu_an": "VA_E01.59.002_2609_0010", "ten_bi_can": "Trần Thị B", "so_cccd": "079090002222", "block_idx": 0},
                ],
            ),
            (
                "defs2.xlsx",
                "DEFENDANT",
                [
                    # Khớp qua CCCD (cùng vụ VA_..._0010), có 1 bị can trùng và 1 bị can mới
                    {"ma_vu_an": "", "ten_bi_can": "Nguyễn Văn A", "so_cccd": "079090001111", "block_idx": 1},
                    {"ma_vu_an": "", "ten_bi_can": "Lê Văn C", "so_cccd": "079090003333", "block_idx": 1},
                    # Khớp qua tên bị can (case_by_word)
                    {"ma_vu_an": "", "ten_bi_can": "Hoàng Văn D", "so_cccd": "", "block_idx": 2},
                    # Bị can không khớp vụ án nào -> unlinked_defs
                    {"ma_vu_an": "010203 - 999", "ten_bi_can": "Phạm Văn X", "so_cccd": "", "block_idx": 3},
                ],
            ),
        ]
        enriched, total_enriched, _, linked, unlinked = reconcile_and_link_cases_defendants(case_files, def_files)
        self.assertEqual(total_enriched, 2)
        by_code = {c["ma_vu_an"]: c for c in enriched}
        self.assertEqual(by_code["VA_E01.59.002_2609_0010"]["tong_bi_can"], 3)
        self.assertEqual(by_code["VA_E01.59.003_2609_0020"]["tong_bi_can"], 1)
        self.assertEqual(len(linked), 5)
        self.assertEqual(len(unlinked), 1)
        self.assertEqual(unlinked[0]["ten_bi_can"], "Phạm Văn X")

    def test_export_diff_to_excel_over_500_continued_no_truncation(self):
        continued_recs = [
            {
                "ma_vu_an": f"VA_CONT_{i:04d}",
                "ten_vu_an": f"Vụ án tiếp tục {i}",
                "vks_thu_ly": "VKSND Khu vực 1",
                "giai_doan": "Điều tra",
                "trang_thai_vu_an": "Tạm đình chỉ",
            }
            for i in range(1, 521)
        ]
        diff_data = {
            "stats": {
                "total_old": 520,
                "total_new": 520,
                "n_added": 0,
                "n_resolved": 0,
                "n_worsened": 0,
                "n_continued": 520,
                "net_change": 0,
            },
            "added": [],
            "resolved": [],
            "worsened": [],
            "continued": continued_recs,
            "data_format": "CASE",
        }
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = os.path.join(tmpdir, "diff_over_500.xlsx")
            export_diff_to_excel(diff_data, out_path, title_old="Kỳ 1", title_new="Kỳ 2")
            wb = openpyxl.load_workbook(out_path, data_only=True)
            self.assertIn("4.Tiep_Tuc_Ton_Dong", wb.sheetnames)
            ws = wb["4.Tiep_Tuc_Ton_Dong"]
            self.assertEqual(ws.cell(1, 1).value, "STT")
            self.assertEqual(ws.max_row, 521)
            self.assertEqual(ws.cell(2, 1).value, 1)
            self.assertEqual(ws.cell(521, 1).value, 520)
            wb.close()

    def test_export_case_enriched_to_excel_sheet_order(self):
        cases = [
            {
                "ma_vu_an": "VA_E01.59.002_2609_0001",
                "ten_vu_an": "Trộm cắp tài sản",
                "vks_thu_ly": "VKSND Khu vực 2",
                "giai_doan": "Điều tra",
                "trang_thai_vu_an": "Tạm đình chỉ",
                "tong_bi_can": 1,
                "bi_can_dau_vu": "Nguyễn Văn A",
            }
        ]
        linked_defs = [
            {
                "ma_vu_an": "VA_E01.59.002_2609_0001",
                "ten_bi_can": "Nguyễn Văn A",
                "so_cccd": "079090001111",
                "vks_thu_ly": "VKSND Khu vực 2",
            }
        ]
        unlinked_defs = []
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = os.path.join(tmpdir, "enriched_cases.xlsx")
            export_case_enriched_to_excel(cases, linked_defs, unlinked_defs, out_path)
            wb = openpyxl.load_workbook(out_path, data_only=True)
            self.assertEqual(
                wb.sheetnames,
                ["Pivot_Giai_Doan_VKS", "Danh_Sach_Gui_Don_Vi", "So_Vu_An_Da_Lam_Giau"],
            )
            wb.close()

    def test_generate_executive_brief_text_non_empty(self):
        empty_brief = generate_executive_brief_text([], data_format="CASE")
        self.assertIn("BÁO CÁO TRÍCH YẾU", empty_brief)

        sample_cases = [
            {
                "ma_vu_an": "VA_1",
                "ten_vu_an": "Lừa đảo",
                "vks_thu_ly": "VKSND Khu vực 1",
                "ksv_chinh": "Hoàng Thị Thanh Hà",
                "trang_thai_vu_an": "Đang giải quyết",
                "muc_do_khan_cap": "🔴 Khẩn cấp (<30 ngày)",
            }
        ]
        brief = generate_executive_brief_text(sample_cases, data_format="CASE")
        self.assertIsInstance(brief, str)
        self.assertIn("TỔNG QUAN", brief)
        self.assertIn("VKSND Khu vực 1", brief)

    def test_load_excel_and_parse_standardized_case(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, "std_case.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["STT", "Mã vụ án", "Đơn vị VKS thụ lý", "Giai đoạn tố tụng", "Trạng thái vụ án"])
            ws.append(["1", "VA_E01.59.002_2609_0001", "VKSND Khu vực 2", "Điều tra", "Đang giải quyết"])
            wb.save(xlsx_path)
            wb.close()

            fmt, recs = load_excel_and_parse(xlsx_path)
            self.assertEqual(fmt, "CASE")
            self.assertEqual(len(recs), 1)
            self.assertEqual(recs[0]["ma_vu_an"], "VA_E01.59.002_2609_0001")
            self.assertEqual(recs[0]["vks_thu_ly"], "VKSND Khu vực 2")


class TestCustomListAndAdaptiveReader(unittest.TestCase):
    def test_builtin_custom_list_presets_complete(self):
        presets = get_all_custom_list_presets()
        builtin_ids = {p["id"]: p for p in presets if p.get("builtin")}
        expected_ids = {
            "qua_han",
            "vu_an_het_thoi_hieu",
            "vu_an_sap_het_thoi_hieu",
            "canh_bao_thoi_hieu",
            "an_tdc",
            "tin_bao_tdc",
        }
        self.assertTrue(expected_ids.issubset(builtin_ids.keys()))
        for pid in expected_ids:
            preset = builtin_ids[pid]
            self.assertTrue(preset.get("name"))
            self.assertEqual(preset.get("filter_type"), pid)
            self.assertTrue(preset.get("columns"))

    def test_filter_records_by_preset_all_6_types_and_unit_filter(self):
        records = [
            {
                "ma_vu_an": "VA_01",
                "vks_thu_ly": "VKSND Khu vực 1",
                "so_ngay_con_lai": -5,
                "so_ngay_thoi_hieu_con_lai": 120,
                "trang_thai": "Quá hạn",
                "muc_do_khan_cap": "🔴 Quá hạn",
            },
            {
                "ma_vu_an": "VA_02",
                "vks_thu_ly": "VKSND Khu vực 1",
                "so_ngay_con_lai": 20,
                "so_ngay_thoi_hieu_con_lai": 0,
                "canh_bao_thoi_hieu": "🔴 Đã hết thời hiệu",
                "trang_thai": "Đang giải quyết",
            },
            {
                "ma_vu_an": "VA_03",
                "vks_thu_ly": "VKSND Khu vực 2",
                "so_ngay_con_lai": 25,
                "so_ngay_thoi_hieu_con_lai": 15,
                "canh_bao_thoi_hieu": "🟡 Sắp hết thời hiệu",
                "trang_thai": "Đang giải quyết",
            },
            {
                "ma_vu_an": "VA_04",
                "vks_thu_ly": "VKSND Khu vực 1",
                "giai_doan": "Điều tra",
                "trang_thai": "Tạm đình chỉ",
                "trang_thai_vu_an": "Tạm đình chỉ",
            },
            {
                "ma_tin_bao": "TB_05",
                "vks_thu_ly": "VKSND Khu vực 1",
                "trang_thai": "Tạm đình chỉ",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
            },
            {
                "ma_vu_an": "VA_06",
                "vks_thu_ly": "VKSND Khu vực 9",
                "so_ngay_con_lai": 365,
                "so_ngay_thoi_hieu_con_lai": 1000,
                "trang_thai": "Đang giải quyết",
            },
        ]

        qua_han = filter_records_by_preset(records, "qua_han")
        self.assertEqual([r.get("ma_vu_an") for r in qua_han], ["VA_01"])

        het_th = filter_records_by_preset(records, "vu_an_het_thoi_hieu")
        self.assertEqual([r.get("ma_vu_an") for r in het_th], ["VA_02"])

        sap_het_th = filter_records_by_preset(records, "vu_an_sap_het_thoi_hieu")
        self.assertEqual([r.get("ma_vu_an") for r in sap_het_th], ["VA_03"])

        cb_th = filter_records_by_preset(records, "canh_bao_thoi_hieu")
        self.assertEqual([r.get("ma_vu_an") for r in cb_th], ["VA_01", "VA_02", "VA_03"])

        an_tdc = filter_records_by_preset(records, "an_tdc")
        self.assertEqual([r.get("ma_vu_an") for r in an_tdc], ["VA_04"])

        tb_tdc = filter_records_by_preset(records, "tin_bao_tdc")
        self.assertEqual([r.get("ma_tin_bao") for r in tb_tdc], ["TB_05"])

        kv1_all = filter_records_by_preset(records, "", unit_filter="Khu vực 1")
        self.assertEqual(len(kv1_all), 4)
        kv1_cb = filter_records_by_preset(records, "canh_bao_thoi_hieu", unit_filter="Khu vực 1")
        self.assertEqual([r.get("ma_vu_an") for r in kv1_cb], ["VA_01", "VA_02"])

    def test_adaptive_header_detection_mapping_and_extra_fields(self):
        rows = [
            ["VIỆN KIỂM SÁT NHÂN DÂN TỐI CAO"],
            ["VIỆN KIỂM SÁT NHÂN DÂN TP.HCM"],
            ["DANH SÁCH THEO DÕI ÁN THÁNG 11/2026"],
            ["STT", "So TL", "KSV", "Don vi", "Ma vu an", "Ngan tu luu tru"],
            [1, "TL-2026/01", "Nguyễn Văn An", "VKSND Khu vực 3", "VA_E01.59.003_2609_0010", "Tủ A-03"],
        ]

        header_idx = detect_header_row(rows)
        self.assertEqual(header_idx, 3)

        mapping = infer_column_mapping(rows[header_idx])
        self.assertEqual(mapping[1][0], "so_thu_ly")
        self.assertEqual(mapping[2][0], "can_bo_thu_ly")
        self.assertEqual(mapping[3][0], "vks_thu_ly")
        self.assertEqual(mapping[4][0], "ma_vu_an")
        self.assertEqual(mapping[5][0], "")

        recs = parse_adaptive_rows(rows, source_name="adaptive_test.xlsx")
        self.assertEqual(len(recs), 1)
        rec = recs[0]
        self.assertEqual(rec["so_thu_ly"], "TL-2026/01")
        self.assertEqual(rec["can_bo_thu_ly"], "Nguyễn Văn An")
        self.assertEqual(rec["vks_thu_ly"], "VKSND Khu vực 3")
        self.assertEqual(rec["ma_vu_an"], "VA_E01.59.003_2609_0010")
        self.assertEqual(rec["extra_fields"], {"Ngan tu luu tru": "Tủ A-03"})

    def test_load_excel_and_parse_adaptive_fallback(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, "custom_layout.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["CƠ QUAN CHỦ QUẢN"])
            ws.append(["BẢNG TỔNG HỢP TÙY BIẾN"])
            ws.append(["So TL", "KSV", "Don vi", "Ten vu an", "Ke luu tru"])
            ws.append(["01/2026", "Trần Thị Bình", "VKSND Khu vực 5", "Lừa đảo chiếm đoạt tài sản", "NB-001"])
            ws.append(["02/2026", "Lê Văn Cường", "VKSND Khu vực 6", "Trộm cắp tài sản", "NB-002"])
            wb.save(xlsx_path)
            wb.close()

            fmt, recs = load_excel_and_parse(xlsx_path)
            self.assertEqual(fmt, "ADAPTIVE")
            self.assertEqual(len(recs), 2)
            self.assertEqual(recs[0]["so_thu_ly"], "01/2026")
            self.assertEqual(recs[0]["can_bo_thu_ly"], "Trần Thị Bình")
            self.assertEqual(recs[0]["vks_thu_ly"], "VKSND Khu vực 5")
            self.assertEqual(recs[0]["extra_fields"].get("Ke luu tru"), "NB-001")

    def test_read_template_headers_and_export_custom_list_with_extra_and_unit_group(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            template_path = os.path.join(tmpdir, "template.xlsx")
            wb_tpl = openpyxl.Workbook()
            ws_tpl = wb_tpl.active
            ws_tpl.append(["MẪU BÁO CÁO ĐƠN VỊ"])
            ws_tpl.append(["STT", "Don vi", "Ma vu an", "KSV", "Ma ho so giay"])
            wb_tpl.save(template_path)
            wb_tpl.close()

            tpl_headers = read_template_headers(template_path)
            suggested_keys = [item[0] for item in tpl_headers]
            self.assertIn("vks_thu_ly", suggested_keys)
            self.assertIn("ma_vu_an", suggested_keys)
            self.assertIn("can_bo_thu_ly", suggested_keys)
            self.assertIn("extra:Ma ho so giay", suggested_keys)

            records = [
                {
                    "vks_thu_ly": "VKSND Khu vực 1",
                    "ma_vu_an": "VA_E01.59.001_2610_0001",
                    "can_bo_thu_ly": "Nguyễn Văn An",
                    "extra_fields": {"Ma ho so giay": "HSG-01"},
                },
                {
                    "vks_thu_ly": "VKSND Khu vực 2",
                    "ma_vu_an": "VA_E01.59.002_2610_0002",
                    "can_bo_thu_ly": "Trần Thị Bình",
                    "extra_fields": {"Ma ho so giay": "HSG-02"},
                },
            ]
            columns = [
                ("vks_thu_ly", "Đơn vị VKS thụ lý", 220),
                ("ma_vu_an", "Mã vụ án", 180),
                ("can_bo_thu_ly", "Cán bộ thụ lý", 170),
                ("extra:Ma ho so giay", "Mã hồ sơ giấy", 140),
            ]
            out_path = os.path.join(tmpdir, "custom_export.xlsx")
            export_custom_list_to_excel(
                records,
                out_path,
                columns,
                title="DANH SÁCH KIỂM TRA TÙY BIẾN",
                group_by_unit=True,
            )

            wb_out = openpyxl.load_workbook(out_path, data_only=True)
            self.assertIn("Danh_Sach_Theo_Yeu_Cau", wb_out.sheetnames)
            self.assertIn("Thong_Ke_Theo_Don_Vi", wb_out.sheetnames)

            ws_main = wb_out["Danh_Sach_Theo_Yeu_Cau"]
            headers = [ws_main.cell(row=3, column=c).value for c in range(1, 6)]
            self.assertEqual(
                headers,
                ["STT", "Đơn vị VKS thụ lý", "Mã vụ án", "Cán bộ thụ lý", "Mã hồ sơ giấy"],
            )
            self.assertEqual(ws_main.cell(row=4, column=1).value, 1)
            self.assertEqual(ws_main.cell(row=4, column=5).value, "HSG-01")
            self.assertEqual(ws_main.cell(row=5, column=5).value, "HSG-02")

            ws_unit = wb_out["Thong_Ke_Theo_Don_Vi"]
            self.assertEqual(ws_unit.cell(row=3, column=2).value, "VKSND Khu vực 1")
            self.assertEqual(ws_unit.cell(row=3, column=3).value, 1)
            self.assertEqual(ws_unit.cell(row=5, column=2).value, "TỔNG CỘNG")
            self.assertEqual(ws_unit.cell(row=5, column=3).value, 2)
            wb_out.close()


class TestThoiHieuStandardization(unittest.TestCase):
    def test_get_all_custom_list_presets_includes_7_builtins_and_can_bo_sung_ngay(self):
        presets = get_all_custom_list_presets()
        builtin_presets = [p for p in presets if p.get("builtin")]
        self.assertEqual(len(builtin_presets), 7)
        preset_ids = [p.get("id") for p in builtin_presets]
        self.assertIn("can_bo_sung_ngay", preset_ids)
        target = next(p for p in builtin_presets if p.get("id") == "can_bo_sung_ngay")
        self.assertEqual(target.get("filter_type"), "can_bo_sung_ngay")

    def test_build_executive_tin_bao_pivot_summary_separates_thieu_ngay_from_qua_han(self):
        records = [
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
                "canh_bao_thoi_hieu": "⚠️ Đã hết thời hiệu truy cứu TNHS",
                "muc_do_khan_cap": "🔴 Đã hết thời hiệu",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
                "canh_bao_thoi_hieu": "Hết thời hiệu hôm nay",
                "muc_do_khan_cap": "🔴 Hết thời hiệu hôm nay",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
                "canh_bao_thoi_hieu": "Cần rà soát bổ sung ngày hết thời hiệu",
                "muc_do_khan_cap": "Thiếu ngày hết thời hiệu",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu (còn 15 ngày)",
                "muc_do_khan_cap": "🔴 Khẩn cấp",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Đang giải quyết",
                "canh_bao_thoi_hieu": "Trong thời hiệu",
                "muc_do_khan_cap": "🟢 Bình thường",
            },
        ]
        unit_stats, _, sorted_units, tot_all = build_executive_tin_bao_pivot_summary(records)
        self.assertEqual(tot_all, 5)
        self.assertEqual(sorted_units, ["VKSND Khu vực 1"])
        st = unit_stats["VKSND Khu vực 1"]
        self.assertEqual(st["qua_han"], 2)
        self.assertEqual(st["thieu_ngay"], 1)
        self.assertEqual(st["khan_cap"], 1)

    def test_create_tin_bao_thoi_hieu_pivot_sheet_4cols_sorted_and_excludes_zero(self):
        records = [
            # VKSND Khu vực 1: 2 đã hết (1 đã hết + 1 hôm nay) + 1 sắp hết = 3
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "canh_bao_thoi_hieu": "⚠️ Đã hết thời hiệu",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "canh_bao_thoi_hieu": "Hết thời hiệu hôm nay",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 1",
                "canh_bao_thoi_hieu": "🟡 Sắp hết thời hiệu (còn 60 ngày)",
            },
            # VKSND Khu vực 2: 2 đã hết + 2 sắp hết = 4 (phải xếp trên Khu vực 1)
            {
                "vks_thu_ly": "VKSND Khu vực 2",
                "canh_bao_thoi_hieu": "Đã hết thời hiệu",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 2",
                "canh_bao_thoi_hieu": "Quá thời hiệu",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 2",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu (còn 20 ngày)",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 2",
                "muc_do_khan_cap": "🟠 Rất gấp",
            },
            # VKSND Khu vực 3: Chỉ có thiếu ngày và an toàn -> tổng = 0 -> bị loại
            {
                "vks_thu_ly": "VKSND Khu vực 3",
                "canh_bao_thoi_hieu": "Cần rà soát bổ sung ngày hết thời hiệu",
            },
            {
                "vks_thu_ly": "VKSND Khu vực 3",
                "canh_bao_thoi_hieu": "Trong thời hiệu",
            },
        ]

        wb = openpyxl.Workbook()
        ws = create_tin_bao_thoi_hieu_pivot_sheet(wb, records, title="Pivot_Thoi_Hieu_Tin_Bao", index=0)
        self.assertIsNotNone(ws)

        headers = [ws.cell(row=4, column=c).value for c in range(1, 5)]
        self.assertEqual(
            headers,
            [
                "ĐƠN VỊ",
                "Đã hết thời hiệu truy cứu TNHS",
                "Sắp hết thời hiệu truy cứu TNHS",
                "TỔNG CỘNG",
            ],
        )
        self.assertIsNone(ws.cell(row=4, column=5).value)

        # Row 5 phải là VKSND Khu vực 2 (4), Row 6 là VKSND Khu vực 1 (2), không có Khu vực 3
        # Lưu ý: "Hết thời hiệu hôm nay" không gộp vào "Đã hết thời hiệu truy cứu TNHS"
        self.assertEqual(ws.cell(row=5, column=1).value, "VKSND Khu vực 2")
        self.assertEqual(ws.cell(row=5, column=2).value, 2)
        self.assertEqual(ws.cell(row=5, column=3).value, 2)
        self.assertEqual(ws.cell(row=5, column=4).value, 4)

        self.assertEqual(ws.cell(row=6, column=1).value, "VKSND Khu vực 1")
        self.assertEqual(ws.cell(row=6, column=2).value, 1)
        self.assertEqual(ws.cell(row=6, column=3).value, 1)
        self.assertEqual(ws.cell(row=6, column=4).value, 2)

        # Row 7 là TỔNG CỘNG
        self.assertEqual(ws.cell(row=7, column=1).value, "TỔNG CỘNG")
        self.assertEqual(ws.cell(row=7, column=2).value, 3)
        self.assertEqual(ws.cell(row=7, column=3).value, 3)
        self.assertEqual(ws.cell(row=7, column=4).value, 6)
        wb.close()

    def test_filter_records_by_preset_canh_bao_and_can_bo_sung_ngay(self):
        records = [
            {
                "ma_tin_bao": "TB_01",
                "canh_bao_thoi_hieu": "Đã hết thời hiệu",
            },
            {
                "ma_tin_bao": "TB_02",
                "canh_bao_thoi_hieu": "Hết thời hiệu hôm nay",
            },
            {
                "ma_tin_bao": "TB_03",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu (còn 10 ngày)",
            },
            {
                "ma_tin_bao": "TB_04",
                "canh_bao_thoi_hieu": "Cần rà soát bổ sung ngày hết thời hiệu",
            },
            {
                "ma_tin_bao": "TB_05",
                "canh_bao_thoi_hieu": "Thiếu ngày hết thời hiệu",
            },
            {
                "ma_tin_bao": "TB_06",
                "canh_bao_thoi_hieu": "Trong thời hiệu",
            },
        ]

        warn_res = filter_records_by_preset(records, "canh_bao_thoi_hieu")
        self.assertEqual([r["ma_tin_bao"] for r in warn_res], ["TB_01", "TB_02", "TB_03"])

        missing_res = filter_records_by_preset(records, "can_bo_sung_ngay")
        self.assertEqual([r["ma_tin_bao"] for r in missing_res], ["TB_04", "TB_05"])

    def test_export_thoi_hieu_summary_png_creates_valid_png(self):
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("Pillow (PIL) chưa được cài đặt")

        records = [
            {"vks_thu_ly": "VKSND Khu vực 1", "canh_bao_thoi_hieu": "Đã hết thời hiệu"},
            {"vks_thu_ly": "VKSND Khu vực 1", "canh_bao_thoi_hieu": "Sắp hết thời hiệu"},
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_png = os.path.join(tmpdir, "thoi_hieu_summary.png")
            returned_path = export_thoi_hieu_summary_png(records, out_png)
            self.assertEqual(returned_path, out_png)
            self.assertTrue(os.path.exists(out_png))
            self.assertGreater(os.path.getsize(out_png), 0)
            with open(out_png, "rb") as f:
                self.assertTrue(f.read(8).startswith(b"\x89PNG\r\n\x1a\n"))
            with Image.open(out_png) as img:
                self.assertEqual(img.format, "PNG")
                self.assertGreater(img.width, 0)
                self.assertGreater(img.height, 0)

    def test_canh_bao_thoi_hieu_preset_name(self):
        presets = get_all_custom_list_presets()
        target = next((p for p in presets if p.get("id") == "canh_bao_thoi_hieu"), None)
        self.assertIsNotNone(target)
        self.assertEqual(
            target.get("name"),
            "4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
        )

    def test_extract_pivot_table_rows_preserves_original_and_sorts_desc(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            excel_path = os.path.join(tmpdir, "pivot_sample.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Pivot_Thoi_Hieu_Tin_Bao"
            ws.append(["BÁO CÁO PIVOT THỜI HIỆU"])
            ws.append([
                "Row Labels",
                "Đã hết thời hiệu truy cứu TNHS",
                "Hết thời hiệu hôm nay",
                "Sắp hết thời hiệu truy cứu TNHS",
                "Trong thời hiệu truy cứu TNHS",
                "Grand Total",
            ])
            ws.append(["VKSND Khu vực 1", 1, 2, 1, 10, 14])
            ws.append(["VKSND Khu vực 2", 3, 1, 2, 5, 11])
            ws.append(["VKSND Khu vực 3", 0, 0, 0, 8, 8])
            ws.append(["VKSND Khu vực 4", 0, 5, 0, 2, 7])
            ws.append(["Grand Total", 4, 8, 3, 25, 40])
            wb.save(excel_path)
            wb.close()

            rows = extract_pivot_table_rows(excel_path, sheet_name="Pivot_Thoi_Hieu_Tin_Bao")
            self.assertEqual(
                rows,
                [
                    ("VKSND Khu vực 2", 3, 2, 5),
                    ("VKSND Khu vực 1", 1, 1, 2),
                ],
            )

    def test_export_thoi_hieu_summary_png_from_pivot_excel_with_empty_records(self):
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("Pillow (PIL) chưa được cài đặt")

        with tempfile.TemporaryDirectory() as tmpdir:
            excel_path = os.path.join(tmpdir, "pivot_for_png.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Pivot_Thoi_Hieu_Tin_Bao"
            ws.append([
                "ĐƠN VỊ",
                "Đã hết thời hiệu truy cứu TNHS",
                "Hết thời hiệu hôm nay",
                "Sắp hết thời hiệu truy cứu TNHS",
                "TỔNG CỘNG",
            ])
            ws.append(["VKSND Khu vực 5", 2, 1, 3, 6])
            ws.append(["VKSND Khu vực 4", 1, 0, 1, 2])
            ws.append(["TỔNG CỘNG", 3, 1, 4, 8])
            wb.save(excel_path)
            wb.close()

            out_png = os.path.join(tmpdir, "from_pivot.png")
            returned_path = export_thoi_hieu_summary_png(
                records=[],
                out_png_path=out_png,
                pivot_excel_path=excel_path,
            )
            self.assertEqual(returned_path, out_png)
            self.assertTrue(os.path.exists(out_png))
            self.assertGreater(os.path.getsize(out_png), 0)
            with open(out_png, "rb") as f:
                self.assertTrue(f.read(8).startswith(b"\x89PNG\r\n\x1a\n"))
            with Image.open(out_png) as img:
                self.assertEqual(img.format, "PNG")
                self.assertIn(img.size[0], (2580, 1720))
                self.assertGreater(img.height, 0)

    def test_extract_pivot_table_grid_preserves_5_cols_and_het_hom_nay(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            excel_path = os.path.join(tmpdir, "pivot_5cols.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Pivot_Thoi_Hieu_Tin_Bao"
            ws.append([
                "ĐƠN VỊ",
                "Đã hết thời hiệu truy cứu TNHS",
                "Hết thời hiệu hôm nay",
                "Sắp hết thời hiệu truy cứu TNHS",
                "TỔNG CỘNG",
            ])
            ws.append(["VKSND Khu vực 1", 287, 0, 143, 430])
            ws.append(["VKSND Khu vực 7", 0, 1, 0, 1])
            ws.append(["Grand Total", 287, 1, 143, 431])
            wb.save(excel_path)
            wb.close()

            grid = extract_pivot_table_grid(excel_path, sheet_name="Pivot_Thoi_Hieu_Tin_Bao")
            self.assertEqual(
                grid[0],
                [
                    "ĐƠN VỊ",
                    "Đã hết thời hiệu truy cứu TNHS",
                    "Hết thời hiệu hôm nay",
                    "Sắp hết thời hiệu truy cứu TNHS",
                    "TỔNG CỘNG",
                ],
            )
            self.assertEqual(len(grid[0]), 5)
            self.assertIn(["VKSND Khu vực 7", "", "1", "", "1"], grid)
            self.assertEqual(grid[-1], ["TỔNG CỘNG", "287", "1", "143", "431"])

    def test_one_click_canh_bao_preset_creates_pivot_and_matching_png(self):
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("Pillow (PIL) chưa được cài đặt")

        presets = get_all_custom_list_presets()
        preset = next((p for p in presets if p.get("id") == "canh_bao_thoi_hieu"), None)
        self.assertIsNotNone(preset)

        records = [
            {
                "ma_tin_bao": "TB_01",
                "vks_thu_ly": "VKSND Khu vực 1",
                "canh_bao_thoi_hieu": "Đã hết thời hiệu truy cứu TNHS",
            },
            {
                "ma_tin_bao": "TB_02",
                "vks_thu_ly": "VKSND Khu vực 2",
                "canh_bao_thoi_hieu": "Hết thời hiệu hôm nay",
            },
            {
                "ma_tin_bao": "TB_03",
                "vks_thu_ly": "VKSND Khu vực 1",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu truy cứu TNHS",
            },
            {
                "ma_tin_bao": "TB_04",
                "vks_thu_ly": "VKSND Khu vực 3",
                "canh_bao_thoi_hieu": "⚠️ Tạm đình chỉ (Chưa rõ thời hiệu)",
            },
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = os.path.join(tmpdir, "canh_bao_thoi_hieu.xlsx")
            png_path = os.path.join(tmpdir, "canh_bao_thoi_hieu.png")

            returned_xlsx = export_custom_list_to_excel(records, out_xlsx, preset)
            self.assertEqual(returned_xlsx, out_xlsx)
            self.assertTrue(os.path.exists(out_xlsx))

            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            try:
                self.assertIn("Pivot_Thoi_Hieu_Tin_Bao", wb.sheetnames)
                self.assertIn("Danh_Sach_Theo_Yeu_Cau", wb.sheetnames)
            finally:
                wb.close()

            grid = extract_pivot_table_grid(out_xlsx, sheet_name="Pivot_Thoi_Hieu_Tin_Bao")
            self.assertEqual(
                grid[0],
                [
                    "ĐƠN VỊ",
                    "Đã hết thời hiệu truy cứu TNHS",
                    "Hết thời hiệu hôm nay",
                    "Sắp hết thời hiệu truy cứu TNHS",
                    "TỔNG CỘNG",
                ],
            )
            self.assertEqual(len(grid[0]), 5)
            self.assertIn(["VKSND Khu vực 1", "1", "", "1", "2"], grid)
            self.assertIn(["VKSND Khu vực 2", "", "1", "", "1"], grid)
            self.assertFalse(any(row[0] == "VKSND Khu vực 3" for row in grid))
            self.assertEqual(grid[-1], ["TỔNG CỘNG", "1", "1", "1", "3"])

            returned_png = export_thoi_hieu_summary_png(
                records, png_path, pivot_excel_path=out_xlsx
            )
            self.assertEqual(returned_png, png_path)
            self.assertTrue(os.path.exists(png_path))
            self.assertGreater(os.path.getsize(png_path), 0)
            with open(png_path, "rb") as f:
                self.assertTrue(f.read(8).startswith(b"\x89PNG\r\n\x1a\n"))
            with Image.open(png_path) as img:
                self.assertEqual(img.format, "PNG")
                self.assertIn(img.width, (2580, 1720))
                self.assertGreater(img.height, 0)

    def test_poster_templates_1_to_8_and_other_presets_export_png(self):
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("Pillow (PIL) chưa được cài đặt")

        self.assertEqual(set(POSTER_TEMPLATE_NAMES.keys()), set(range(1, 9)))

        records = [
            {
                "ma_tin_bao": "TB_01",
                "vks_thu_ly": "VKSND Khu vực 1",
                "canh_bao_thoi_hieu": "Đã hết thời hiệu",
                "trang_thai": "Tạm đình chỉ",
                "so_ngay_con_lai": -5,
                "muc_do_khan_cap": "Quá hạn",
            },
            {
                "ma_tin_bao": "TB_02",
                "vks_thu_ly": "VKSND Khu vực 2",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu",
                "trang_thai": "Đang giải quyết",
                "so_ngay_con_lai": -2,
                "muc_do_khan_cap": "Quá hạn",
            },
            {
                "ma_vu_an": "VA_03",
                "vks_thu_ly": "VKSND Khu vực 1",
                "trang_thai": "Tạm đình chỉ",
                "giai_doan": "Điều tra",
                "so_ngay_con_lai": -10,
                "muc_do_khan_cap": "Quá hạn",
            },
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            cases = [
                (
                    "poster_m2.png",
                    {"template_id": 2, "filter_type": "canh_bao_thoi_hieu"},
                ),
                (
                    "poster_m6.png",
                    {"template_id": 6, "filter_type": "canh_bao_thoi_hieu"},
                ),
                (
                    "poster_tdc_m4.png",
                    {
                        "template_id": 4,
                        "title": "DANH SÁCH ÁN TĐC",
                        "filter_type": "an_tdc",
                    },
                ),
                (
                    "poster_quahan_m8.png",
                    {
                        "template_id": 8,
                        "title": "DANH SÁCH QUÁ HẠN",
                        "filter_type": "qua_han",
                    },
                ),
            ]
            for fname, kwargs in cases:
                out_png = os.path.join(tmpdir, fname)
                returned = export_thoi_hieu_summary_png(records, out_png, **kwargs)
                self.assertEqual(returned, out_png)
                self.assertTrue(os.path.exists(out_png))
                self.assertGreater(os.path.getsize(out_png), 0)
                with open(out_png, "rb") as f:
                    self.assertTrue(f.read(8).startswith(b"\x89PNG\r\n\x1a\n"))
                with Image.open(out_png) as img:
                    self.assertEqual(img.format, "PNG")
                    self.assertIn(img.width, (2580, 1720))
                    self.assertGreater(img.height, 0)

    def test_vu_an_sap_het_thoi_hieu_pivot_desc_and_dynamic_headers(self):
        """Pivot_Giai_Doan_VKS và Thong_Ke_Theo_Don_Vi phải xếp giảm dần từ nhiều đến ít, tiêu đề đúng."""
        import openpyxl
        from qlahs_app.exporters import (
            _infer_case_banner_prefix,
            export_case_records_to_excel,
            export_custom_list_to_excel,
            extract_pivot_table_grid,
        )

        upcoming_records = [
            {
                "ma_vu_an": "VA1",
                "ten_vu_an": "Vụ A",
                "vks_thu_ly": "Khu vực 2",
                "giai_doan": "Điều tra",
                "so_ngay_thoi_hieu_con_lai": 12,
                "canh_bao_thoi_hieu": "🔴 Sắp hết thời hiệu (còn 12 ngày)",
            },
            {
                "ma_vu_an": "VA2",
                "ten_vu_an": "Vụ B",
                "vks_thu_ly": "Khu vực 8",
                "giai_doan": "Điều tra",
                "so_ngay_thoi_hieu_con_lai": 20,
                "canh_bao_thoi_hieu": "🔴 Sắp hết thời hiệu (còn 20 ngày)",
            },
            {
                "ma_vu_an": "VA3",
                "ten_vu_an": "Vụ C",
                "vks_thu_ly": "Khu vực 8",
                "giai_doan": "Sơ thẩm",
                "so_ngay_thoi_hieu_con_lai": 25,
                "canh_bao_thoi_hieu": "🔴 Sắp hết thời hiệu (còn 25 ngày)",
            },
        ]
        self.assertEqual(
            _infer_case_banner_prefix(upcoming_records),
            "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS",
        )
        expired_records = [
            {"ma_vu_an": "VA9", "so_ngay_thoi_hieu_con_lai": -5, "canh_bao_thoi_hieu": "🔴 Đã hết thời hiệu"}
        ]
        self.assertEqual(
            _infer_case_banner_prefix(expired_records),
            "DANH SÁCH VỤ ÁN HẾT THỜI HIỆU TRUY CỨU TNHS",
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            out_custom = os.path.join(tmpdir, "sap_het.xlsx")
            cols = [["vks_thu_ly", "Đơn vị VKS thụ lý", 220], ["ma_vu_an", "Mã vụ án", 180]]
            export_custom_list_to_excel(
                upcoming_records,
                out_custom,
                cols,
                title="DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS",
                group_by_unit=True,
                filter_type="vu_an_sap_het_thoi_hieu",
            )
            wb = openpyxl.load_workbook(out_custom, data_only=True)
            self.assertIn("Pivot_Giai_Doan_VKS", wb.sheetnames)
            self.assertIn("Thong_Ke_Theo_Don_Vi", wb.sheetnames)
            ws_u = wb["Thong_Ke_Theo_Don_Vi"]
            self.assertEqual(ws_u["B3"].value, "Khu vực 8")
            self.assertEqual(ws_u["C3"].value, 2)
            self.assertEqual(ws_u["B4"].value, "Khu vực 2")
            self.assertEqual(ws_u["C4"].value, 1)

            grid = extract_pivot_table_grid(out_custom)
            self.assertGreaterEqual(len(grid), 4)
            self.assertEqual(grid[1][0], "Khu vực 8")
            self.assertEqual(grid[1][-1], "2")
            self.assertEqual(grid[2][0], "Khu vực 2")
            self.assertEqual(grid[2][-1], "1")
            self.assertEqual(grid[-1][-1], "3")

            out_case = os.path.join(tmpdir, "case_all.xlsx")
            export_case_records_to_excel(upcoming_records, out_case)
            wb_case = openpyxl.load_workbook(out_case, data_only=True)
            self.assertEqual(
                wb_case.sheetnames,
                ["Pivot_Giai_Doan_VKS", "Danh_Sach_Gui_Don_Vi", "Danh_Sach_Vu_An_Chuan_Hoa"],
            )
            ws_detail = wb_case["Danh_Sach_Vu_An_Chuan_Hoa"]
            detail_codes = [ws_detail.cell(row=r, column=2).value for r in range(6, ws_detail.max_row + 1)]
            self.assertEqual(len(detail_codes), len(upcoming_records))
            self.assertTrue(all(c for c in detail_codes))
            wb_case.close()

    def test_require_selection_after_load_and_shared_pivot_png_templates(self):
        """Xác nhận config require_selection_after_load=True và xuất thêm mẫu ảnh dùng chung Pivot Excel."""
        from qlahs_app.config import DEFAULT_APP_CONFIG
        from qlahs_app.exporters import export_custom_list_to_excel, export_thoi_hieu_summary_png
        from qlahs_app.ui import PostLoadSelectionDialog

        self.assertTrue(DEFAULT_APP_CONFIG.get("require_selection_after_load"))
        self.assertIsNotNone(PostLoadSelectionDialog)

        records = [
            {
                "ma_vu_an": "VA_T1",
                "vks_thu_ly": "Khu vực 8",
                "giai_doan": "Điều tra",
                "so_ngay_thoi_hieu_con_lai": 15,
                "canh_bao_thoi_hieu": "🔴 Sắp hết thời hiệu (còn 15 ngày)",
            },
            {
                "ma_vu_an": "VA_T2",
                "vks_thu_ly": "Khu vực 2",
                "giai_doan": "Sơ thẩm",
                "so_ngay_thoi_hieu_con_lai": 20,
                "canh_bao_thoi_hieu": "🔴 Sắp hết thời hiệu (còn 20 ngày)",
            },
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = os.path.join(tmpdir, "sap_het.xlsx")
            export_custom_list_to_excel(
                records,
                out_xlsx,
                [["vks_thu_ly", "Đơn vị", 200], ["ma_vu_an", "Mã vụ án", 180]],
                title="DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS",
                filter_type="vu_an_sap_het_thoi_hieu",
            )
            for tpl_id in (1, 3):
                out_png = os.path.join(tmpdir, f"poster_m{tpl_id}.png")
                res = export_thoi_hieu_summary_png(
                    records,
                    out_png,
                    pivot_excel_path=out_xlsx,
                    template_id=tpl_id,
                    title="DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS",
                    filter_type="vu_an_sap_het_thoi_hieu",
                )
                self.assertEqual(res, out_png)
                self.assertTrue(os.path.exists(out_png))
                self.assertGreater(os.path.getsize(out_png), 0)

    def test_full_case_reconcile_preserves_all_records_with_banner_prefix(self):
        """Xuất file gốc với banner_prefix không được lọc rơi bản ghi trống ngày hoặc >90 ngày."""
        import openpyxl
        from qlahs_app.exporters import export_reconciliation_excel

        records = [
            {
                "ma_vu_an": "VA_1",
                "vks_thu_ly": "Khu vực 8",
                "giai_doan": "Điều tra",
                "so_ngay_thoi_hieu_con_lai": 28,
                "canh_bao_thoi_hieu": "🔴 Sắp hết thời hiệu (còn 28 ngày)",
                "nguon_du_lieu": "file1.xlsx",
            },
            {
                "ma_vu_an": "VA_2",
                "vks_thu_ly": "Khu vực 3",
                "giai_doan": "Sơ thẩm",
                "so_ngay_thoi_hieu_con_lai": 120,
                "canh_bao_thoi_hieu": "🟢 Trong hạn (còn 120 ngày)",
                "nguon_du_lieu": "file1.xlsx",
            },
            {
                "ma_vu_an": "VA_3",
                "vks_thu_ly": "Khu vực 9",
                "giai_doan": "Điều tra",
                "so_ngay_thoi_hieu_con_lai": None,
                "canh_bao_thoi_hieu": "Chưa có ngày hết thời hiệu",
                "nguon_du_lieu": "file2.xlsx",
            },
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = os.path.join(tmpdir, "reconcile_full.xlsx")
            export_reconciliation_excel(
                records,
                out_xlsx,
                banner_prefix="DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS",
            )
            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            self.assertIn("Danh_Sach_Hop_Nhat_Chuan_Hoa", wb.sheetnames)
            ws_data = wb["Danh_Sach_Hop_Nhat_Chuan_Hoa"]
            # Header at row 5, 3 records at rows 6..8
            non_empty_codes = [
                ws_data.cell(row=r, column=2).value
                for r in range(6, 12)
                if ws_data.cell(row=r, column=2).value
            ]
            self.assertEqual(len(non_empty_codes), 3)

    def test_all_pivot_tables_sorted_descending_by_total(self):
        """Kiểm tra Tong_Hop_Pivot_Table, Pivot_Giai_Doan_VKS và extract_pivot_table_grid đều xếp giảm dần."""
        import openpyxl
        from qlahs_app.exporters import export_case_records_to_excel, extract_pivot_table_grid

        records = [
            {"ma_vu_an": "A1", "vks_thu_ly": "An Giang", "giai_doan": "Điều tra", "so_ngay_thoi_hieu_con_lai": 50},
            {"ma_vu_an": "Z1", "vks_thu_ly": "Zeta", "giai_doan": "Điều tra", "so_ngay_thoi_hieu_con_lai": 50},
            {"ma_vu_an": "Z2", "vks_thu_ly": "Zeta", "giai_doan": "Điều tra", "so_ngay_thoi_hieu_con_lai": 50},
            {"ma_vu_an": "Z3", "vks_thu_ly": "Zeta", "giai_doan": "Sơ thẩm", "so_ngay_thoi_hieu_con_lai": 50},
            {"ma_vu_an": "M1", "vks_thu_ly": "Miền Tây", "giai_doan": "Điều tra", "so_ngay_thoi_hieu_con_lai": 50},
            {"ma_vu_an": "M2", "vks_thu_ly": "Miền Tây", "giai_doan": "Điều tra", "so_ngay_thoi_hieu_con_lai": 50},
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = os.path.join(tmpdir, "case_sorted.xlsx")
            export_case_records_to_excel(records, out_xlsx)
            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            self.assertEqual(
                wb.sheetnames,
                ["Pivot_Giai_Doan_VKS", "Danh_Sach_Gui_Don_Vi", "Danh_Sach_Vu_An_Chuan_Hoa"],
            )
            wb.close()

            grid = extract_pivot_table_grid(out_xlsx)
            self.assertEqual(grid[1][0], "Zeta")
            self.assertEqual(grid[1][-1], "3")
            self.assertEqual(grid[2][0], "Miền Tây")
            self.assertEqual(grid[2][-1], "2")
            self.assertEqual(grid[3][0], "An Giang")
            self.assertEqual(grid[3][-1], "1")

    def test_poster_timestamp_locked_to_pivot_banner_or_updated_at(self):
        """Thời gian CẬP NHẬT LÚC trên Poster phải bám theo banner Pivot Excel hoặc updated_at."""
        from datetime import datetime
        import openpyxl
        from qlahs_app.exporters import _extract_pivot_banner_subtitle, export_thoi_hieu_summary_png

        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, "pivot_ts.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Pivot_Giai_Doan_VKS"
            ws["A1"] = "DANH SÁCH VỤ ÁN SẮP HẾT THỜI HIỆU TRUY CỨU TNHS CẬP NHẬT LÚC 14H54 NGÀY 13/12/2026"
            ws["A3"] = "ĐƠN VỊ"
            ws["B3"] = "Điều tra"
            ws["C3"] = "TỔNG CỘNG"
            ws["A4"] = "Khu vực 8"
            ws["B4"] = 30
            ws["C4"] = 30
            ws["A5"] = "TỔNG CỘNG"
            ws["B5"] = 30
            ws["C5"] = 30
            wb.save(xlsx_path)

            sub = _extract_pivot_banner_subtitle(xlsx_path)
            self.assertEqual(sub, "CẬP NHẬT LÚC 14h54 NGÀY 13/12/2026")

            out_png = os.path.join(tmpdir, "poster_locked_ts.png")
            fixed_dt = datetime(2026, 12, 13, 9, 15)
            res = export_thoi_hieu_summary_png(
                [],
                out_png,
                pivot_excel_path=xlsx_path,
                template_id=1,
                updated_at=fixed_dt,
            )
            self.assertEqual(res, out_png)
            self.assertTrue(os.path.exists(out_png))
            self.assertGreater(os.path.getsize(out_png), 0)

    def test_enrich_units_from_reference_left_join_preserves_count_and_learns_cache(self):
        """Bù đắp đơn vị từ file tham chiếu phải giữ nguyên số lượng bản ghi và học vào cache."""
        from qlahs_app.normalizers import clean_vks_unit_name
        from qlahs_app.reconcilers import (
            count_missing_unit_records,
            enrich_units_from_reference_records,
        )

        target = [
            {
                "ma_vu_an": "OLD_001",
                "ten_vu_an": "Trộm cắp tài sản tại Q1",
                "bi_can_dau_vu": "Nguyễn Văn A",
                "vks_thu_ly": "Chưa rõ đơn vị VKS",
            },
            {
                "ma_vu_an": "OLD_002_RENAMED",
                "ten_vu_an": "Lừa đảo chiếm đoạt tài sản",
                "bi_can_dau_vu": "Trần Thị B",
                "vks_thu_ly": "",
            },
            {
                "ma_vu_an": "VA_KNOWN",
                "ten_vu_an": "Cố ý gây thương tích",
                "bi_can_dau_vu": "Lê Văn C",
                "vks_thu_ly": "Khu vực 8",
            },
        ]
        reference = [
            {"ma_vu_an": "OLD_001", "vks_thu_ly": "Khu vực 2"},
            {
                "ma_vu_an": "NEW_999",
                "ten_vu_an": "Lừa đảo chiếm đoạt tài sản",
                "bi_can_dau_vu": "Trần Thị B",
                "vks_thu_ly": "Phòng 2",
            },
            {"ma_vu_an": "EXTRA_1", "vks_thu_ly": "Khu vực 10"},
            {"ma_vu_an": "EXTRA_2", "vks_thu_ly": "Khu vực 11"},
        ]

        self.assertEqual(count_missing_unit_records(target), 2)
        cache = {}
        stats = enrich_units_from_reference_records(target, reference, unit_cache=cache)
        self.assertEqual(len(target), 3)  # Không gộp thêm EXTRA_1, EXTRA_2
        self.assertEqual(stats["total_missing_before"], 2)
        self.assertEqual(stats["enriched_count"], 2)
        self.assertEqual(stats["remaining_missing"], 0)
        expected_kv2 = clean_vks_unit_name("Khu vực 2")
        expected_p2 = clean_vks_unit_name("Phòng 2")
        self.assertEqual(target[0]["vks_thu_ly"], expected_kv2)
        self.assertEqual(target[1]["vks_thu_ly"], expected_p2)
        self.assertEqual(cache.get("OLD_001"), expected_kv2)
        self.assertEqual(cache.get("OLD_002_RENAMED"), expected_p2)

        # Lần sau chỉ có target mới (không cần truyền reference) vẫn tự tra từ cache
        target_next = [{"ma_vu_an": "OLD_001", "vks_thu_ly": "Chưa rõ đơn vị VKS"}]
        stats_next = enrich_units_from_reference_records(target_next, [], unit_cache=cache)
        self.assertEqual(stats_next["enriched_count"], 1)
        self.assertEqual(target_next[0]["vks_thu_ly"], expected_kv2)


class TestTpHcmDepartmentAndPhucThamRules(unittest.TestCase):
    def test_city_level_code_requires_department_and_cleans_cache(self):
        from qlahs_app.reconcilers import is_missing_unit_label, enrich_units_from_reference_records
        from qlahs_app.normalizers import clean_vks_unit_name

        _, u_tp = parse_case_code_unit("VA_E01.59_2606_0323")
        self.assertIn("chưa xác định", u_tp.lower())
        self.assertNotEqual(u_tp, "VKSND Thành phố Hồ Chí Minh")

        self.assertTrue(is_missing_unit_label("VKSND Thành phố Hồ Chí Minh"))
        self.assertTrue(is_missing_unit_label("Chưa xác định đơn vị (Cấp TP chưa rõ Phòng)"))

        target = [
            {"ma_vu_an": "VA_E01.59_2606_0323", "vks_thu_ly": u_tp},
            {"ma_vu_an": "VA_E01.59.34.122011.136.05658", "vks_thu_ly": "Chưa xác định đơn vị (Mã cũ QLAHS)"},
            {"ma_vu_an": "VA_E01.59.02.122021.174.03426", "vks_thu_ly": "Chưa xác định đơn vị (Mã cũ QLAHS)"},
        ]
        reference = [
            {"ma_vu_an": "VA_E01.59_2606_0323", "vks_thu_ly": "PHÒNG 3 - TP.HCM"},
            {"ma_vu_an": "VA_E01.59.34.122011.136.05658", "vks_thu_ly": "KHU VỰC 2"},
            {"ma_vu_an": "VA_E01.59.02.122021.174.03426", "vks_thu_ly": "PHÒNG 2 - TP.HCM"},
        ]
        stale_cache = {"VA_E01.59_2606_0323": "VKSND Thành phố Hồ Chí Minh"}
        stats = enrich_units_from_reference_records(target, reference, unit_cache=stale_cache)

        self.assertEqual(stats["enriched_count"], 3)
        self.assertEqual(stats["remaining_missing"], 0)
        self.assertEqual(target[0]["vks_thu_ly"], clean_vks_unit_name("PHÒNG 3 - TP.HCM"))
        self.assertEqual(target[1]["vks_thu_ly"], "VKSND Khu vực 2")
        self.assertEqual(target[2]["vks_thu_ly"], clean_vks_unit_name("PHÒNG 2 - TP.HCM"))
        self.assertEqual(stale_cache["VA_E01.59_2606_0323"], clean_vks_unit_name("PHÒNG 3 - TP.HCM"))

    def test_phuc_tham_stage_always_assigns_phong_7(self):
        rec_kv = {
            "ma_vu_an": "VA_E01.59.005_2608_0122",
            "vks_thu_ly": "VKSND Khu vực 5",
            "giai_doan": "Phúc thẩm",
            "trang_thai_vu_an": "Phúc thẩm: Đang giải quyết",
        }
        normalize_case_stage_and_status(rec_kv)
        self.assertEqual(rec_kv["giai_doan"], "Phúc thẩm")
        self.assertEqual(rec_kv["vks_thu_ly"], "Phòng 7 - VKSND TP.HCM")

        rec_old = {
            "ma_vu_an": "VA_010203.052016.104.00713",
            "vks_thu_ly": "Chưa xác định đơn vị (Mã cũ QLAHS)",
            "giai_doan": "Phúc thẩm",
            "trang_thai_vu_an": "Đang xét xử phúc thẩm",
        }
        normalize_case_stage_and_status(rec_old)
        self.assertEqual(rec_old["giai_doan"], "Phúc thẩm")
        self.assertEqual(rec_old["vks_thu_ly"], "Phòng 7 - VKSND TP.HCM")

    def test_master_file_don_vi_2_and_phong_1_mapping(self):
        from qlahs_app.parsers import parse_case_header_to_col_map, parse_qlahs_case_report_rows

        self.assertEqual(clean_vks_unit_name("PHÒNG 1"), "Phòng 1 - VKSND TP.HCM")

        header = (
            "ĐƠN VỊ", "Hồ sơ vụ án", "STT", "Thông tin vụ án", "Loại tội", "Tội",
            "Thông tin bị can", "Loại thụ lý", "Trạng thái vụ án", "Trạng thái biểu mẫu",
            "ĐƠN VỊ2", "MÃ VỤ ÁN", "Trạng thái vụ án2", "tên ksv", "tên pp2", "giai đoạn", "ĐƠN VỊ3",
        )
        col_map = parse_case_header_to_col_map(header)
        self.assertEqual(col_map["va"], 3)
        self.assertEqual(col_map["ma_va"], 11)
        self.assertEqual(col_map["dv"], 10)
        self.assertEqual(col_map["tt"], 8)

        row_p1 = (
            "PHÒNG 1.VA.xlsx", "", 1, "VA_E01.59_2606_0001\nVụ án kiểm tra",
            "Rất nghiêm trọng", "Điều 174", "Nguyễn Văn A", "Thụ lý mới",
            "Điều tra: Đang giải quyết", "Đủ", "PHÒNG 1", "VA_E01.59_2606_0001",
            "Đang giải quyết", "KSV B", "", "Điều tra", "PHÒNG 1",
        )
        cases = parse_qlahs_case_report_rows([header, row_p1], filename="toogrn_án.xlsx")
        self.assertEqual(len(cases), 1)
        self.assertEqual(cases[0]["ma_vu_an"], "VA_E01.59_2606_0001")
        self.assertEqual(cases[0]["vks_thu_ly"], "Phòng 1 - VKSND TP.HCM")

    def test_extract_pivot_table_grid_with_pct_col_and_all_exported_pivots_desc(self):
        from qlahs_app.exporters import export_case_records_to_excel, extract_pivot_table_grid

        with tempfile.TemporaryDirectory() as tmpdir:
            # 1. Sheet Pivot_Giai_Doan_VKS chưa sắp xếp có cột 'Tỷ lệ %' ở cuối
            unsorted_xlsx = os.path.join(tmpdir, "pivot_with_pct.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Pivot_Giai_Doan_VKS"
            ws.append(["ĐƠN VỊ", "Điều tra", "Sơ thẩm", "TỔNG SỐ VỤ", "Tỷ lệ %"])
            ws.append(["VKSND Khu vực 1", 2, 0, 2, "20.0%"])
            ws.append(["VKSND Khu vực 3", 5, 1, 6, "60.0%"])
            ws.append(["VKSND Khu vực 2", 2, 0, 2, "20.0%"])
            ws.append(["TỔNG CỘNG", 9, 1, 10, "100.0%"])
            wb.save(unsorted_xlsx)
            wb.close()

            grid = extract_pivot_table_grid(unsorted_xlsx, sheet_name="Pivot_Giai_Doan_VKS")
            self.assertEqual([r[0] for r in grid[1:-1]], ["VKSND Khu vực 3", "VKSND Khu vực 1", "VKSND Khu vực 2"])
            self.assertEqual([r[3] for r in grid[1:-1]], ["6", "2", "2"])

            # 2. Toàn bộ các sheet Pivot xuất ra từ export_case_records_to_excel phải giảm dần
            records = (
                [{"ma_vu_an": f"VA_KV1_{i}", "vks_thu_ly": "VKSND Khu vực 1", "giai_doan": "Điều tra", "loai_toi": "Ít nghiêm trọng"} for i in range(2)]
                + [{"ma_vu_an": f"VA_KV3_{i}", "vks_thu_ly": "VKSND Khu vực 3", "giai_doan": "Điều tra", "loai_toi": "Ít nghiêm trọng"} for i in range(5)]
                + [{"ma_vu_an": f"VA_KV2_{i}", "vks_thu_ly": "VKSND Khu vực 2", "giai_doan": "Điều tra", "loai_toi": "Ít nghiêm trọng"} for i in range(3)]
            )
            out_xlsx = os.path.join(tmpdir, "all_pivots_desc.xlsx")
            export_case_records_to_excel(records, out_xlsx)

            wb_out = openpyxl.load_workbook(out_xlsx, data_only=True, read_only=True)
            try:
                self.assertEqual(
                    wb_out.sheetnames,
                    ["Pivot_Giai_Doan_VKS", "Danh_Sach_Gui_Don_Vi", "Danh_Sach_Vu_An_Chuan_Hoa"],
                )
                # Pivot_Giai_Doan_VKS: col 1 = ĐƠN VỊ, col 3 = TỔNG SỐ VỤ
                ws_pgd = wb_out["Pivot_Giai_Doan_VKS"]
                pgd_rows = list(ws_pgd.iter_rows(values_only=True))
                pgd_units = [r[0] for r in pgd_rows[4:7]]
                self.assertEqual(pgd_units, ["VKSND Khu vực 3", "VKSND Khu vực 2", "VKSND Khu vực 1"])
            finally:
                wb_out.close()

    def test_powerquery_tdc_case_report_not_misclassified_as_defendant(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, "tdc_tong_sample.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "VA TĐC (2)"
            ws.append([
                "Name", "Name.1", "Column1", "Column2", "Column3",
                "Column4", "Column5", "Column6", "Column7", "Column8",
                "Column22", "Column23",
            ])
            ws.append([
                "Danh sách hồ sơ vụ án hình sự_07122026 (1).xlsx",
                "Hồ sơ vụ án",
                "1",
                "VA_E01.59.02.012012.202.01724\nVụ điều 202 năm 2012 - đang truy nã",
                "Ít nghiêm trọng",
                "1.Điều 202: Tội vi phạm quy định về điều khiển phương tiện",
                "Tổng số bị can: 1\nBị can đầu vụ: Nguyễn Văn A",
                "Thụ lý mới",
                "Điều tra: Tạm đình chỉ vụ án",
                "Đã phát hành văn bản: 2",
                "VA_E01.59.02.012012.202.01724",
                "PHÒNG 2",
            ])
            ws.append([
                "Danh sách hồ sơ vụ án hình sự_07122026 (1).xlsx",
                "Hồ sơ vụ án",
                "2",
                "VA_E01.59.30.012012.138.00192\nSố quyết định TDC 31 - đình nã",
                "Ít nghiêm trọng",
                "1.Điều 138: Tội trộm cắp tài sản",
                "",
                "Thụ lý mới",
                "Điều tra: Tạm đình chỉ vụ án",
                "Đã phát hành văn bản: 2",
                "VA_E01.59.30.012012.138.00192",
                "KHU VỰC 6",
            ])
            wb.save(xlsx_path)
            wb.close()

            fmt, recs = load_excel_and_parse(xlsx_path)
            self.assertEqual(fmt, "CASE_REPORT")
            self.assertEqual(len(recs), 2)
            self.assertEqual(recs[0]["ma_vu_an"], "VA_E01.59.02.012012.202.01724")
            self.assertEqual(recs[0]["vks_thu_ly"], "Phòng 2 - VKSND TP.HCM")
            self.assertEqual(recs[0]["bi_can_dau_vu"], "Nguyễn Văn A")
            self.assertEqual(recs[1]["ma_vu_an"], "VA_E01.59.30.012012.138.00192")
            self.assertEqual(recs[1]["vks_thu_ly"], "VKSND Khu vực 6")

    def test_tin_bao_export_includes_status_pivot_and_png(self):
        from qlahs_app.exporters import export_thoi_hieu_summary_png, export_tin_bao_to_excel, extract_pivot_table_grid

        records = [
            {
                "ma_tin_bao": "TB_1",
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Đang giải quyết",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu",
                "canh_bao_chi_tiet_thoi_hieu": "Sắp hết thời hiệu truy cứu TNHS",
            },
            {
                "ma_tin_bao": "TB_2",
                "vks_thu_ly": "VKSND Khu vực 1",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
                "canh_bao_thoi_hieu": "Đã hết thời hiệu",
                "canh_bao_chi_tiet_thoi_hieu": "Đã hết thời hiệu truy cứu TNHS",
            },
            {
                "ma_tin_bao": "TB_3",
                "vks_thu_ly": "VKSND Khu vực 2",
                "ket_qua_giai_quyet": "Tạm đình chỉ",
                "canh_bao_thoi_hieu": "Sắp hết thời hiệu",
                "canh_bao_chi_tiet_thoi_hieu": "Sắp hết thời hiệu truy cứu TNHS",
            },
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = os.path.join(tmpdir, "tin_bao_status_pivot.xlsx")
            export_tin_bao_to_excel(records, out_xlsx)
            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            self.assertEqual(
                wb.sheetnames,
                [
                    "Pivot_Thoi_Hieu_Tin_Bao",
                    "Pivot_Tinh_Trang_Vu_Viec",
                    "Danh_Sach_Gui_Don_Vi",
                    "Danh_Sach_Tin_Bao_Chuan_Hoa",
                ],
            )
            wb.close()

            grid = extract_pivot_table_grid(out_xlsx, sheet_name="Pivot_Tinh_Trang_Vu_Viec")
            self.assertGreaterEqual(len(grid), 4)
            self.assertEqual(grid[1][0], "VKSND Khu vực 1")
            self.assertEqual(grid[1][-1], "2")

            out_png = os.path.join(tmpdir, "status_poster.png")
            export_thoi_hieu_summary_png(
                records,
                out_png,
                pivot_excel_path=out_xlsx,
                title="THỐNG KÊ TÌNH TRẠNG GIẢI QUYẾT VỤ VIỆC THEO ĐƠN VỊ",
                pivot_sheet_name="Pivot_Tinh_Trang_Vu_Viec",
            )
            self.assertTrue(os.path.exists(out_png))
            self.assertGreater(os.path.getsize(out_png), 0)

    def test_detect_multiline_copy_tay_with_form_status_and_repeated_headers(self):
        from qlahs_app.parsers import detect_data_format, parse_qlahs_case_rows

        rows = [
            ["STT", "Thông tin vụ án", "Thông tin thụ lý", "Thông tin bị can", "Thông tin tội danh", "Loại tội", "Trạng thái vụ án", "Quyết định tạm đình chỉ", "Thời điểm xảy ra vụ án", "Trạng thái biểu mẫu"],
            [1, "VA_E01.59_2611_0026", "Số thụ lý: 270321676", "", "1.Điều 290, khoản 4", "Đặc biệt nghiêm trọng", "Điều tra: Tạm đình chỉ vụ án", "Số: 1219/BC", "7/11/2025", "Đã phát hành văn bản: 10"],
            ["", "Tên vụ TĐC", "Ngày thụ lý: 05/11/2026", "", "", "", "", "Ngày: 05/11/2026", "", "Lưu hành nội bộ: 7"],
            ["", "Ngày hết thời hiệu truy cứu TNHS: 11/07/2045", "Đơn vị VKS thụ lý: Phòng 2", "", "", "", "", "Cơ quan: VKSND TP.HCM", "", ""],
            # Header lặp đổi từ 10 cột (TĐC) sang 9 cột (ĐC), không có dòng trống ngăn cách
            ["STT", "Thông tin vụ án", "Thông tin thụ lý", "Thông tin bị can/bị cáo", "Thông tin tội danh", "Loại tội", "Trạng thái vụ án", "Quyết định đình chỉ", "Trạng thái biểu mẫu"],
            [1, "VA_E01.59_2601_0057", "Số thụ lý: 789", "Bị can/bị cáo đầu vụ: Đinh Quốc Hùng", "1.Điều 123, khoản 1", "Đặc biệt nghiêm trọng", "Điều tra: Đình chỉ vụ án", "Số: 983/BC", "Đã phát hành văn bản: 8"],
            ["", "Đinh Quốc Hùng - Giết người", "Ngày thụ lý: 29/01/2026", "Tổng bị can/bị cáo khởi tố: 1", "", "", "", "Ngày: 29/09/2026", "Lưu hành nội bộ: 4"],
            ["", "Số cáo trạng: 12/CT-VKS", "Đơn vị VKS thụ lý: Phòng 2", "Số bị can đình chỉ: 1", "", "", "", "Cơ quan: VKSND TP.HCM", ""],
            ["", "Ngày ban hành cáo trạng: 10/02/2026", "", "Số bị can dưới 18 tuổi: 0", "", "", "", "", ""],
            ["", "Đơn vị ban hành cáo trạng: VKSND TP.HCM", "", "Số bị can là pháp nhân: 0", "", "", "", "", ""],
            ["", "Ngày chuyển hồ sơ sang Tòa: 12/02/2026", "", "Số bị can đã phê chuẩn: 0", "", "", "", "", ""],
            ["", "Đã hoàn thành", "", "", "", "", "", "", ""],
        ]

        self.assertEqual(detect_data_format(rows), "CASE")
        records = parse_qlahs_case_rows(rows)
        self.assertEqual(len(records), 2)
        self.assertEqual(records[0]["ma_vu_an"], "VA_E01.59_2611_0026")
        self.assertEqual(records[0]["ngay_het_thoi_hieu"], "11/07/2045")
        self.assertEqual(records[0]["so_qd_tdc_dc"], "1219/BC")
        self.assertEqual(records[0]["ngay_qd_tdc_dc"], "05/11/2026")
        self.assertEqual(records[0]["co_quan_qd_tdc_dc"], "VKSND TP.HCM")
        self.assertEqual(records[0]["thoi_diem_xay_ra"], "7/11/2025")
        self.assertIn("Lưu hành nội bộ: 7", records[0]["trang_thai_bieu_mau"])
        self.assertEqual(records[1]["ma_vu_an"], "VA_E01.59_2601_0057")
        self.assertEqual(records[1]["so_thu_ly"], "789")
        self.assertEqual(records[1]["bi_can_dau_vu"], "Đinh Quốc Hùng")
        self.assertEqual(records[1]["tong_bi_can"], "1")
        self.assertEqual(records[1]["so_bi_can_dinh_chi"], "1")
        self.assertEqual(records[1]["so_bi_can_da_phe_chuan"], "0")
        self.assertEqual(records[1]["so_bi_can_duoi_18"], "0")
        self.assertEqual(records[1]["so_bi_can_phap_nhan"], "0")
        self.assertEqual(records[1]["so_cao_trang"], "12/CT-VKS")
        self.assertEqual(records[1]["ngay_cao_trang"], "10/02/2026")
        self.assertEqual(records[1]["don_vi_cao_trang"], "VKSND TP.HCM")
        self.assertEqual(records[1]["ngay_chuyen_toa"], "12/02/2026")
        self.assertEqual(records[1]["so_qd_tdc_dc"], "983/BC")
        self.assertEqual(records[1]["ngay_qd_tdc_dc"], "29/09/2026")
        self.assertIn("Lưu hành nội bộ: 4", records[1]["trang_thai_bieu_mau"])

    def test_detect_flat_case_report_not_hijacked_by_qd_khoi_to_label(self):
        from qlahs_app.parsers import detect_data_format

        flat_rows = [
            ["DANH SÁCH HỒ SƠ VỤ ÁN", "", "", "", "", "", "", ""],
            ["STT", "Thông tin vụ án", "Loại tội", "Tội", "Thông tin bị can", "Loại thụ lý", "Trạng thái vụ án", "Trạng thái biểu mẫu"],
            [1, "VA_E01.59_2612_0083\nNgày ra QĐ khởi tố: 10/12/2026", "Nghiêm trọng", "Điều 174", "", "Thụ lý mới", "Điều tra: Đang giải quyết", "Đã phát hành văn bản: 4\nLưu hành nội bộ: 1"],
        ]
        self.assertEqual(detect_data_format(flat_rows), "CASE_REPORT")

    def test_round_trip_standardized_44_col_case_rows(self):
        from qlahs_app.parsers import parse_standardized_case_rows

        rows = [
            [
                "STT", "Mã vụ án", "Đơn vị VKS thụ lý",
                "Số QĐ TĐC / ĐC", "Ngày QĐ TĐC / ĐC", "Cơ quan ra QĐ TĐC / ĐC", "Thời điểm xảy ra vụ án",
                "Số cáo trạng", "Ngày ban hành cáo trạng", "Đơn vị ban hành cáo trạng", "Ngày chuyển hồ sơ sang Tòa",
                "Số bị can đã phê chuẩn", "Số bị can tạm đình chỉ", "Số bị can đình chỉ",
                "Số bị can đang tạm giam", "Số bị can dưới 18 tuổi", "Số bị can là pháp nhân",
            ],
            [
                1, "VA_E01.59_2611_0026", "Phòng 2 - VKSND TP.HCM",
                "1219/BC-VKSHCM-P2", "05/11/2026", "VKSND TP.HCM", "07/11/2025",
                "12/CT-VKS", "10/02/2026", "VKSND TP.HCM", "12/02/2026",
                "2", "1", "0", "1", "0", "0",
            ],
        ]
        records = parse_standardized_case_rows(rows)
        self.assertEqual(len(records), 1)
        r = records[0]
        self.assertEqual(r["so_qd_tdc_dc"], "1219/BC-VKSHCM-P2")
        self.assertEqual(r["ngay_qd_tdc_dc"], "05/11/2026")
        self.assertEqual(r["co_quan_qd_tdc_dc"], "VKSND TP.HCM")
        self.assertEqual(r["thoi_diem_xay_ra"], "07/11/2025")
        self.assertEqual(r["so_cao_trang"], "12/CT-VKS")
        self.assertEqual(r["ngay_cao_trang"], "10/02/2026")
        self.assertEqual(r["don_vi_cao_trang"], "VKSND TP.HCM")
        self.assertEqual(r["ngay_chuyen_toa"], "12/02/2026")
        self.assertEqual(r["so_bi_can_da_phe_chuan"], "2")
        self.assertEqual(r["so_bi_can_tam_dinh_chi"], "1")
        self.assertEqual(r["so_bi_can_dinh_chi"], "0")
        self.assertEqual(r["so_bi_can_tam_giam"], "1")
        self.assertEqual(r["so_bi_can_duoi_18"], "0")
        self.assertEqual(r["so_bi_can_phap_nhan"], "0")


if __name__ == "__main__":
    unittest.main()
