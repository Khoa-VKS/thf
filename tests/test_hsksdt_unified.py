# -*- coding: utf-8 -*-
import os
import tempfile
import unittest
from unittest.mock import patch

import openpyxl
import pandas as pd
from PIL import Image

from qlahs_app.hsksdt import audit_logger, core, excel_enhancer, poster_generator


class TestHsksdtUnified(unittest.TestCase):
    def test_unit_helpers(self):
        self.assertTrue(core.is_excluded_case("ĐÃ ĐĂNG KÝ XÓA"))
        self.assertTrue(core.is_excluded_case("KHÔNG TÍNH VÀO TÌNH HÌNH"))
        self.assertFalse(core.is_excluded_case(""))

        self.assertEqual(
            core.classify_error_group("CHƯA ĐÍNH KÈM TLCC"),
            "Thiếu TLCC / DM tài liệu",
        )
        self.assertEqual(
            core.classify_error_group('LƯU TÊN FILE "DOCUMENT"'),
            "Lưu tên file chung chung",
        )

        self.assertFalse(core.is_case_error("ĐÃ ĐÍNH KÈM"))
        self.assertFalse(core.is_case_error("TẠM ỔN"))
        self.assertTrue(core.is_case_error("CHƯA ĐÍNH KÈM TLCC"))

    def test_poster_template_exists(self):
        self.assertTrue(
            os.path.isfile(poster_generator.POSTER_TEMPLATE_PATH),
            f"Missing poster template at {poster_generator.POSTER_TEMPLATE_PATH}",
        )

    def test_buoc_2_cap_nhat_va_bao_cao_end_to_end(self):
        master_rows = [
            {
                "STT": 1,
                "Thông tin vụ án": "VA_TEST_01",
                "Loại tội": "Ít nghiêm trọng",
                "Tội": "Điều 134",
                "Thông tin bị can": "",
                "Loại thụ lý": "Thụ lý mới",
                "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "",
                "MÃ VỤ ÁN": "VA_E01.59.001_2607_0124",
                "TÊN VỤ ÁN": "Test 1",
                "SỐ KTVA": "01/QĐ",
                "NGÀY KTVA": "28/07/2026",
                "NGÀY TIẾP NHẬN HỐ SƠ": "31/07/2026",
                "THỜI HẠN XỬ LÝ": "28/09/2026",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 140,
                "ĐƠN VỊ": "KHU VỰC 1",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE": "",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "",
                "NGÀY BÁO TÌNH HÌNH": "",
            },
            {
                "STT": 2,
                "Thông tin vụ án": "VA_TEST_02",
                "Loại tội": "Nghiêm trọng",
                "Tội": "Điều 251",
                "Thông tin bị can": "",
                "Loại thụ lý": "Thụ lý mới",
                "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "",
                "MÃ VỤ ÁN": "VA_OK_0002",
                "TÊN VỤ ÁN": "Test 2",
                "SỐ KTVA": "02/QĐ",
                "NGÀY KTVA": "01/11/2026",
                "NGÀY TIẾP NHẬN HỐ SƠ": "02/11/2026",
                "THỜI HẠN XỬ LÝ": "01/03/2027",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 44,
                "ĐƠN VỊ": "PHÒNG 1",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE": "",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "",
                "NGÀY BÁO TÌNH HÌNH": "",
            },
        ]

        kt_rows = [
            {
                **master_rows[0],
                "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM TLCC",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "Thiếu TLCC",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
                "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
            },
            {
                **master_rows[1],
                "NOTE LÀM GIÀU DỮ LIỆU": "ĐÃ ĐÍNH KÈM",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
                "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
            },
            {
                "STT": 3,
                "Thông tin vụ án": "VA_TEST_NEW",
                "Loại tội": "Nghiêm trọng",
                "Tội": "Điều 251",
                "Thông tin bị can": "",
                "Loại thụ lý": "Thụ lý mới",
                "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "",
                "MÃ VỤ ÁN": "VA_NEW_9999",
                "TÊN VỤ ÁN": "Vụ mới phát sinh",
                "SỐ KTVA": "99/QĐ",
                "NGÀY KTVA": "01/11/2026",
                "NGÀY TIẾP NHẬN HỐ SƠ": "02/11/2026",
                "THỜI HẠN XỬ LÝ": "01/03/2027",
                "NOTE LÀM GIÀU DỮ LIỆU": 'LƯU TÊN FILE "DOCUMENT"',
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 44,
                "ĐƠN VỊ": "PHÒNG 1",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "NOTE": "",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
                "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
            },
            {
                "STT": 4,
                "Thông tin vụ án": "VA_TEST_DEL",
                "Loại tội": "Ít nghiêm trọng",
                "Tội": "Điều 173",
                "Thông tin bị can": "",
                "Loại thụ lý": "Thụ lý mới",
                "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "",
                "MÃ VỤ ÁN": "VA_DEL_001",
                "TÊN VỤ ÁN": "Vụ xóa",
                "SỐ KTVA": "03/QĐ",
                "NGÀY KTVA": "01/11/2026",
                "NGÀY TIẾP NHẬN HỐ SƠ": "02/11/2026",
                "THỜI HẠN XỬ LÝ": "01/03/2027",
                "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 44,
                "ĐƠN VỊ": "PHÒNG 2",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "NOTE": "ĐÃ ĐĂNG KÝ XÓA",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
                "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
            },
        ]

        with tempfile.TemporaryDirectory() as tmp:
            file_tong_path = os.path.join(tmp, "1_FILE_TONG.xlsx")
            kt_path = os.path.join(tmp, "2_DANH_SACH_KIEM_TRA.xlsx")
            out_dir = os.path.join(tmp, "output")
            os.makedirs(out_dir, exist_ok=True)

            with pd.ExcelWriter(file_tong_path, engine="openpyxl") as writer:
                pd.DataFrame(master_rows).to_excel(writer, sheet_name="DATA", index=False)
            pd.DataFrame(kt_rows).to_excel(kt_path, index=False)

            ok, res = core.buoc_2_cap_nhat_va_bao_cao(
                file_tong_path,
                kt_path,
                output_dir=out_dir,
                fixed_master_path=None,
                template_id=1,
            )
            self.assertTrue(ok, f"buoc_2_cap_nhat_va_bao_cao failed: {res}")

            file_master = res.get("file_master")
            self.assertTrue(file_master and os.path.isfile(file_master))
            self.assertIn("FILE_TONG_HOAN_THIEN.xlsx", os.path.basename(file_master))

            wb = openpyxl.load_workbook(file_master, data_only=False)
            self.assertIn("DATA", wb.sheetnames)
            self.assertIn("BẢNG THEO DÕI", wb.sheetnames)
            self.assertIn("PV LẤY TT PT", wb.sheetnames)
            self.assertIn("PHÂN TÍCH", wb.sheetnames)
            self.assertIn("TableDATA", wb["DATA"].tables)
            self.assertGreaterEqual(len(wb["BẢNG THEO DÕI"]._pivots), 1)
            self.assertGreaterEqual(len(wb["PV LẤY TT PT"]._pivots), 1)
            self.assertIn("COUNTIFS", str(wb["PHÂN TÍCH"]["C5"].value))
            wb.close()

            poster_path = res.get("poster_path")
            self.assertTrue(poster_path and os.path.isfile(poster_path))
            self.assertEqual(os.path.basename(poster_path), "Poster_Kiem_Tra_Ho_So.png")
            with Image.open(poster_path) as im:
                self.assertGreaterEqual(im.size[0], 1200)
                self.assertGreater(im.size[1], 400)

    def test_buoc_1_tong_hop_va_loc_preview_kt_rows(self):
        rows = [
            {
                "STT": 1,
                "Thông tin vụ án": "VA_B1_01",
                "Loại tội": "Ít nghiêm trọng",
                "Tội": "Điều 134",
                "Thông tin bị can": "",
                "Loại thụ lý": "Thụ lý mới",
                "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "",
                "MÃ VỤ ÁN": "VA_B1_OVERDUE",
                "TÊN VỤ ÁN": "Vụ quá 16 ngày",
                "SỐ KTVA": "10/QĐ",
                "NGÀY KTVA": "01/11/2026",
                "NGÀY TIẾP NHẬN HỐ SƠ": "02/11/2026",
                "THỜI HẠN XỬ LÝ": "01/01/2027",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 30,
                "ĐƠN VỊ": "KHU VỰC 1",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE": "",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "",
                "NGÀY BÁO TÌNH HÌNH": "",
            },
            {
                "STT": 2,
                "Thông tin vụ án": "VA_B1_02",
                "Loại tội": "Ít nghiêm trọng",
                "Tội": "Điều 173",
                "Thông tin bị can": "",
                "Loại thụ lý": "Thụ lý mới",
                "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "",
                "MÃ VỤ ÁN": "VA_B1_RECENT",
                "TÊN VỤ ÁN": "Vụ mới 5 ngày",
                "SỐ KTVA": "11/QĐ",
                "NGÀY KTVA": "10/12/2026",
                "NGÀY TIẾP NHẬN HỐ SƠ": "11/12/2026",
                "THỜI HẠN XỬ LÝ": "10/02/2027",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 5,
                "ĐƠN VỊ": "PHÒNG 1",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE": "",
                "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "",
                "NGÀY BÁO TÌNH HÌNH": "",
            },
        ]

        with tempfile.TemporaryDirectory() as tmp:
            in_dir = os.path.join(tmp, "input")
            out_dir = os.path.join(tmp, "output")
            os.makedirs(in_dir, exist_ok=True)
            os.makedirs(out_dir, exist_ok=True)

            in_file = os.path.join(in_dir, "khu_vuc_1.xlsx")
            pd.DataFrame(rows).to_excel(in_file, index=False)

            ok, res = core.buoc_1_tong_hop_va_loc(in_dir, output_dir=out_dir, check_days=16)
            self.assertTrue(ok, f"buoc_1_tong_hop_va_loc failed: {res}")
            self.assertIn("preview_kt_rows", res)
            preview_rows = res["preview_kt_rows"]
            self.assertEqual(len(preview_rows), 1)
            row0 = preview_rows[0]
            self.assertEqual(row0["ma_va"], "VA_B1_OVERDUE")
            self.assertEqual(row0["ten_va"], "Vụ quá 16 ngày")
            self.assertEqual(row0["don_vi"], "KHU VỰC 1")
            self.assertEqual(row0["so_ngay"], 30)
            for key in ("stt", "don_vi", "ma_va", "ten_va", "ngay_ktva", "so_ngay"):
                self.assertIn(key, row0)

    def test_preview_hsksdt_file(self):
        rows = [
            {
                "STT": 1,
                "MÃ VỤ ÁN": "VA_P_01",
                "TÊN VỤ ÁN": "Preview Error Case",
                "ĐƠN VỊ": "KHU VỰC 1",
                "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM TLCC",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "NOTE": "",
            },
            {
                "STT": 2,
                "MÃ VỤ ÁN": "VA_P_02",
                "TÊN VỤ ÁN": "Preview OK Case",
                "ĐƠN VỊ": "PHÒNG 1",
                "NOTE LÀM GIÀU DỮ LIỆU": "ĐÃ ĐÍNH KÈM",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "NOTE": "",
            },
            {
                "STT": 3,
                "MÃ VỤ ÁN": "VA_P_03",
                "TÊN VỤ ÁN": "Preview Excluded Case",
                "ĐƠN VỊ": "PHÒNG 2",
                "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM",
                "NOTE NGÀY KIỂM TRA": "15/12/2026",
                "NOTE": "ĐÃ ĐĂNG KÝ XÓA",
            },
        ]

        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "preview_master.xlsx")
            with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
                pd.DataFrame(rows).to_excel(writer, sheet_name="DATA", index=False)

            ok, res = core.preview_hsksdt_file(excel_path)
            self.assertTrue(ok, f"preview_hsksdt_file failed: {res}")
            self.assertEqual(res["total_cases"], 2)
            self.assertEqual(res["total_checked"], 2)
            self.assertEqual(res["total_dat"], 1)
            self.assertEqual(res["total_errors"], 1)
            self.assertEqual(res["error_rate"], "50.0%")
            self.assertEqual(res["target_date"], "15/12/2026")
            self.assertEqual(len(res["bang_theo_doi_rows"]), 1)
            self.assertEqual(res["bang_theo_doi_rows"][0]["unit"], "KHU VỰC 1")
            self.assertEqual(len(res["phan_tich_rows"]), len(core.FIXED_22_UNITS))

            ok_missing, err_missing = core.preview_hsksdt_file(os.path.join(tmp, "missing.xlsx"))
            self.assertFalse(ok_missing)
            self.assertIn("error", err_missing)

    def test_audit_logger_and_step2_appends_new_checked_case(self):
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(audit_logger, "_get_writable_app_root", return_value=tmp):
                entry = audit_logger.log_audit_event(
                    step="TEST_STEP",
                    status="SUCCESS",
                    summary="Unit test audit event",
                    details={"count": 3},
                )
                self.assertEqual(entry["step"], "TEST_STEP")
                self.assertEqual(entry["status"], "SUCCESS")
                log_path = audit_logger.get_current_audit_log_path()
                self.assertTrue(os.path.isfile(log_path))

                events = audit_logger.read_recent_audit_events(limit=10)
                self.assertEqual(len(events), 1)
                self.assertEqual(events[0]["summary"], "Unit test audit event")
                self.assertEqual(events[0]["details"], {"count": 3})

                master_rows = [
                    {
                        "STT": 1,
                        "MÃ VỤ ÁN": "VA_EXISTING_01",
                        "TÊN VỤ ÁN": "Vụ có sẵn",
                        "ĐƠN VỊ": "KHU VỰC 1",
                        "NGÀY KTVA": "01/11/2026",
                        "NOTE LÀM GIÀU DỮ LIỆU": "",
                        "NOTE NGÀY KIỂM TRA": "",
                        "NOTE": "",
                        "NOTE KIỂM TRA": "",
                    }
                ]
                kt_rows = [
                    {
                        **master_rows[0],
                        "NOTE LÀM GIÀU DỮ LIỆU": "ĐÃ ĐÍNH KÈM",
                        "NOTE NGÀY KIỂM TRA": "15/12/2026",
                        "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
                    },
                    {
                        "STT": 2,
                        "MÃ VỤ ÁN": "VA_BRAND_NEW_02",
                        "TÊN VỤ ÁN": "Vụ mới chưa có trong File Tổng",
                        "ĐƠN VỊ": "PHÒNG 1",
                        "NGÀY KTVA": "02/11/2026",
                        "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM TLCC",
                        "NOTE NGÀY KIỂM TRA": "15/12/2026",
                        "NOTE": "",
                        "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
                    },
                ]

                file_tong_path = os.path.join(tmp, "1_FILE_TONG.xlsx")
                kt_path = os.path.join(tmp, "2_DANH_SACH_KIEM_TRA.xlsx")
                out_dir = os.path.join(tmp, "output")
                os.makedirs(out_dir, exist_ok=True)

                with pd.ExcelWriter(file_tong_path, engine="openpyxl") as writer:
                    pd.DataFrame(master_rows).to_excel(writer, sheet_name="DATA", index=False)
                pd.DataFrame(kt_rows).to_excel(kt_path, index=False)

                ok, res = core.buoc_2_cap_nhat_va_bao_cao(
                    file_tong_path,
                    kt_path,
                    output_dir=out_dir,
                    fixed_master_path=None,
                    template_id=1,
                )
                self.assertTrue(ok, f"buoc_2_cap_nhat_va_bao_cao failed: {res}")
                self.assertGreaterEqual(res.get("new_appended_to_master", 0), 1)
                self.assertGreaterEqual(res.get("matched_updated", 0), 1)
                self.assertTrue(res.get("audit_log_path") and os.path.isfile(res["audit_log_path"]))

                df_master_out = pd.read_excel(res["file_master"], sheet_name="DATA")
                self.assertIn("VA_BRAND_NEW_02", df_master_out["MÃ VỤ ÁN"].astype(str).tolist())

                recent = audit_logger.read_recent_audit_events(limit=5)
                self.assertTrue(any(ev.get("step") == "BUOC_2" for ev in recent))

    def test_step2_preserves_note_kiem_tra_and_conditional_date_fill(self):
        from datetime import datetime

        today_str = datetime.now().strftime("%d/%m/%Y")

        def _norm_date(val):
            if hasattr(val, "strftime"):
                return val.strftime("%d/%m/%Y")
            s = str(val if pd.notna(val) else "").strip()
            return s

        master_rows = [
            {
                "STT": 1,
                "MÃ VỤ ÁN": "VA_PRESERVE_01",
                "TÊN VỤ ÁN": "Vụ giữ nguyên NOTE KIỂM TRA + tự điền ngày",
                "ĐƠN VỊ": "KHU VỰC 1",
                "NGÀY KTVA": "01/11/2026",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE": "",
                "NOTE KIỂM TRA": "GIỮ NGUYÊN CỘT NÀY",
            },
            {
                "STT": 2,
                "MÃ VỤ ÁN": "VA_EXPLICIT_02",
                "TÊN VỤ ÁN": "Vụ giữ ngày kiểm tra có sẵn",
                "ĐƠN VỊ": "PHÒNG 1",
                "NGÀY KTVA": "02/11/2026",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE": "",
                "NOTE KIỂM TRA": "GHI CHÚ CŨ",
            },
        ]
        kt_rows = [
            {
                **master_rows[0],
                "NOTE LÀM GIÀU DỮ LIỆU": "ĐÃ ĐÍNH KÈM",
                "NOTE NGÀY KIỂM TRA": "",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
            },
            {
                **master_rows[1],
                "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM TLCC",
                "NOTE NGÀY KIỂM TRA": "10/12/2026",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA",
            },
        ]

        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(audit_logger, "_get_writable_app_root", return_value=tmp):
                file_tong_path = os.path.join(tmp, "1_FILE_TONG.xlsx")
                kt_path = os.path.join(tmp, "2_DANH_SACH_KIEM_TRA.xlsx")
                out_dir = os.path.join(tmp, "output")
                os.makedirs(out_dir, exist_ok=True)

                with pd.ExcelWriter(file_tong_path, engine="openpyxl") as writer:
                    pd.DataFrame(master_rows).to_excel(writer, sheet_name="DATA", index=False)
                pd.DataFrame(kt_rows).to_excel(kt_path, index=False)

                ok, res = core.buoc_2_cap_nhat_va_bao_cao(
                    file_tong_path,
                    kt_path,
                    output_dir=out_dir,
                    fixed_master_path=None,
                    template_id=1,
                )
                self.assertTrue(ok, f"buoc_2_cap_nhat_va_bao_cao failed: {res}")

                df_master_out = pd.read_excel(res["file_master"], sheet_name="DATA")
                row1 = df_master_out[df_master_out["MÃ VỤ ÁN"] == "VA_PRESERVE_01"].iloc[0]
                row2 = df_master_out[df_master_out["MÃ VỤ ÁN"] == "VA_EXPLICIT_02"].iloc[0]

                self.assertEqual(str(row1["NOTE KIỂM TRA"]).strip(), "GIỮ NGUYÊN CỘT NÀY")
                self.assertEqual(_norm_date(row1["NOTE NGÀY KIỂM TRA"]), today_str)

                self.assertEqual(str(row2["NOTE KIỂM TRA"]).strip(), "GHI CHÚ CŨ")
                self.assertEqual(_norm_date(row2["NOTE NGÀY KIỂM TRA"]), "10/12/2026")

    def test_buoc_1_returns_and_logs_added_mava_list(self):
        rows = [
            {
                "STT": 1,
                "MÃ VỤ ÁN": "VA_B1_ADD_01",
                "TÊN VỤ ÁN": "Vụ thêm mới 1",
                "NGÀY KTVA": "01/11/2026",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 30,
                "ĐƠN VỊ": "KHU VỰC 1",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
            },
            {
                "STT": 2,
                "MÃ VỤ ÁN": "VA_B1_ADD_02",
                "TÊN VỤ ÁN": "Vụ thêm mới 2",
                "NGÀY KTVA": "10/12/2026",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 5,
                "ĐƠN VỊ": "PHÒNG 1",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
            },
        ]

        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(audit_logger, "_get_writable_app_root", return_value=tmp):
                in_dir = os.path.join(tmp, "input")
                out_dir = os.path.join(tmp, "output")
                os.makedirs(in_dir, exist_ok=True)
                os.makedirs(out_dir, exist_ok=True)

                in_file_1 = os.path.join(in_dir, "khu_vuc_1.xlsx")
                in_file_2 = os.path.join(in_dir, "phong_1.xlsx")
                pd.DataFrame([rows[0]]).to_excel(in_file_1, index=False)
                pd.DataFrame([rows[1]]).to_excel(in_file_2, index=False)

                ok, res = core.buoc_1_tong_hop_va_loc(in_dir, output_dir=out_dir, check_days=16)
                self.assertTrue(ok, f"buoc_1_tong_hop_va_loc failed: {res}")
                self.assertEqual(res.get("added_mava_list"), ["VA_B1_ADD_01", "VA_B1_ADD_02"])

                recent = audit_logger.read_recent_audit_events(limit=5)
                b1_events = [ev for ev in recent if ev.get("step") == "BUOC_1"]
                self.assertTrue(b1_events, "Expected BUOC_1 audit event")
                self.assertEqual(
                    b1_events[0].get("details", {}).get("added_mava_list"),
                    ["VA_B1_ADD_01", "VA_B1_ADD_02"],
                )

    def test_com_update_changes_preview_and_lock_safety(self):
        master_rows = [
            {
                "STT": 1,
                "ĐƠN VỊ": "KHU VỰC 1",
                "MÃ VỤ ÁN": "VA_COM_01",
                "TÊN VỤ ÁN": "Vụ cũ COM",
                "NOTE LÀM GIÀU DỮ LIỆU": "",
                "NOTE NGÀY KIỂM TRA": "",
            }
        ]
        df_updates = pd.DataFrame(
            [
                {
                    "STT": 1,
                    "ĐƠN VỊ": "KHU VỰC 1",
                    "MÃ VỤ ÁN": "VA_COM_01",
                    "TÊN VỤ ÁN": "Vụ cũ COM",
                    "NOTE LÀM GIÀU DỮ LIỆU": "ĐÃ ĐÍNH KÈM",
                    "NOTE NGÀY KIỂM TRA": "15/12/2026",
                },
                {
                    "STT": 2,
                    "ĐƠN VỊ": "PHÒNG 1",
                    "MÃ VỤ ÁN": "VA_COM_02",
                    "TÊN VỤ ÁN": "Vụ mới COM",
                    "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM TLCC",
                    "NOTE NGÀY KIỂM TRA": "15/12/2026",
                },
            ]
        )

        with tempfile.TemporaryDirectory() as tmp:
            copy_path = os.path.join(tmp, "FIXED_MASTER_COPY.xlsx")
            with pd.ExcelWriter(copy_path, engine="openpyxl") as writer:
                pd.DataFrame(master_rows).to_excel(writer, sheet_name="DATA", index=False)

            ok, res = excel_enhancer.update_fixed_master_via_com(
                copy_path, df_updates, mode="step2"
            )
            self.assertTrue(ok, f"update_fixed_master_via_com failed: {res}")
            self.assertFalse(
                excel_enhancer._is_file_locked(copy_path),
                "File should not remain locked after update_fixed_master_via_com returns",
            )
            preview = res.get("changes_preview", [])
            self.assertEqual(len(preview), 2)
            self.assertEqual(preview[0]["action"], "CẬP NHẬT")
            self.assertEqual(preview[0]["excel_row"], 2)
            self.assertEqual(preview[0]["ma_va"], "VA_COM_01")
            self.assertEqual(preview[1]["action"], "THÊM MỚI")
            self.assertEqual(preview[1]["excel_row"], 3)
            self.assertEqual(preview[1]["ma_va"], "VA_COM_02")

            with patch("builtins.open", side_effect=PermissionError("File locked")):
                self.assertTrue(excel_enhancer._is_file_locked(copy_path))

            with patch.object(excel_enhancer, "_is_file_locked", return_value=True):
                with patch("win32com.client.DispatchEx") as mock_dispatch:
                    ok_locked, res_locked = excel_enhancer.update_fixed_master_via_com(
                        copy_path, df_updates, mode="step2"
                    )
                    self.assertFalse(ok_locked)
                    self.assertIn("error", res_locked)
                    self.assertTrue(res_locked["error"])
                    mock_dispatch.assert_not_called()


if __name__ == "__main__":
    unittest.main()
