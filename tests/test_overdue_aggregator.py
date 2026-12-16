"""Bộ kiểm thử tự động cho module tổng hợp quá hạn & đối chiếu giải trình."""

import os
import tempfile
import unittest

import openpyxl

from qlahs_app.overdue_aggregator import (
    _clean_code_token,
    _normalize_date_text,
    _resolve_unit_from_filename_or_fallback,
    _split_case_info_cell,
    compute_pivot_summary,
    export_data_tong_xlsx,
    parse_explanation_file,
    reconcile_overdue_dataset,
    scan_overdue_source,
)

SAMPLE_ZIP = (
    r"C:\Users\VKS\.gemini\antigravity\brain\4bddddb6-3ea8-4bf9-ae4b-4b69996859d0"
    r"\.user_uploaded\media_1797238821981_b2da5eaa.zip"
)


class TestOverdueAggregator(unittest.TestCase):
    def test_clean_code_token_normalizes_typos(self):
        self.assertEqual(_clean_code_token("VA_ E01.59.002_2605_0195"), "VA_E01.59.002_2605_0195")
        self.assertEqual(_clean_code_token("VA E01.59.007_2609_0028"), "VA_E01.59.007_2609_0028")
        self.assertEqual(_clean_code_token("VA_E01,59.01.122024.203.01135"), "VA_E01.59.01.122024.203.01135")
        self.assertEqual(_clean_code_token("010217 \u2013 178"), "010217 - 178")

    def test_split_case_info_cell(self):
        raw = (
            "VA_E01.59.001_2606_0117\n"
            "Buôn bán hàng cấm\n"
            "Mã số QĐ khởi tố vụ án: C769/QĐ-CSKT\n"
            "Ngày ra QĐ khởi tố: 12/06/2026\n"
            "Ngày tiếp nhận hồ sơ: 16/06/2026\n"
            "Thời hạn xử lý: 12/12/2026\n"
            "Đã quá hạn  thời hạn điều tra (Quá: 2 ngày)"
        )
        parsed = _split_case_info_cell(raw)
        self.assertEqual(parsed["MÃ VỤ ÁN"], "VA_E01.59.001_2606_0117")
        self.assertEqual(parsed["TÊN VỤ ÁN"], "Buôn bán hàng cấm")
        self.assertEqual(parsed["Mã số QĐ khởi tố"], "C769/QĐ-CSKT")
        self.assertEqual(parsed["Ngày ra QĐ khởi tố"], "12/06/2026")
        self.assertEqual(parsed["Ngày tiếp nhận hồ sơ"], "16/06/2026")
        self.assertEqual(parsed["Thời hạn xử lý"], "12/12/2026")
        self.assertEqual(parsed["Số ngày quá hạn"], "2 ngày")

    def test_unit_resolution_priority_and_fallback(self):
        u1, w1 = _resolve_unit_from_filename_or_fallback("KHU VỰC 1.DT.xlsx", [], [], [])
        self.assertEqual(u1, "KHU VỰC 1")
        self.assertEqual(w1, "")

        u2, w2 = _resolve_unit_from_filename_or_fallback("PHÒNG 2.tT.xlsx", [], [], [])
        self.assertEqual(u2, "PHÒNG 2")
        self.assertEqual(w2, "")

        # Tên file lưu nhầm -> fallback từ mã vụ án
        u3, w3 = _resolve_unit_from_filename_or_fallback(
            "file_luu_nham.xlsx", [], ["VA_E01.59.014_2606_0020"], []
        )
        self.assertEqual(u3, "KHU VỰC 14")
        self.assertTrue(bool(w3))

    def test_parse_explanation_file_handles_dirty_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "giai_trinh.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["MÃ THÔNG TIN", "ĐƠN VỊ", "MÔ TẢ LỖI", "NGÀY CẬP NHẬT"])
            ws.append(["Mã vụ án", None, None, None])
            ws.append(["Column19", None, None, None])
            ws.append(["VA_ E01.59.002_2605_0195", "KV2", "Lỗi tách vụ", "01/11/20266"])
            ws.append(["010203.112025.255.02190\n010203.112025.255.02191", "Khu vực 16", "Chờ xóa", "14/12/2026"])
            wb.save(path)
            wb.close()

            exp = parse_explanation_file(path)
            self.assertNotIn("MÃ VỤ ÁN", exp)
            self.assertNotIn("COLUMN19", exp)
            self.assertIn("VA_E01.59.002_2605_0195", exp)
            self.assertEqual(exp["VA_E01.59.002_2605_0195"].unit, "KHU VỰC 2")
            self.assertEqual(exp["VA_E01.59.002_2605_0195"].updated_date, "01/11/2026")
            self.assertIn("010203.112025.255.02190", exp)
            self.assertIn("010203.112025.255.02191", exp)

    def test_normalize_date_text_handles_excel_serial_and_typo(self):
        self.assertEqual(_normalize_date_text(46326), "31/10/2026")
        self.assertEqual(_normalize_date_text("46326"), "31/10/2026")
        self.assertEqual(_normalize_date_text(46326.0), "31/10/2026")
        self.assertEqual(_normalize_date_text("01/11/20266"), "01/11/2026")
        self.assertEqual(_normalize_date_text("14/12/2026"), "14/12/2026")

    def test_compute_pivot_summary_sorts_by_qua_han_desc_and_excludes_stages(self):
        rows = [
            {"__UNIT__": "PHÒNG 3", "NOTE GIẢI TRÌNH": "ĐÃ GIẢI TRÌNH", "__STAGE__": "Điều tra"},
            {"__UNIT__": "PHÒNG 3", "NOTE GIẢI TRÌNH": "ĐÃ GIẢI TRÌNH", "__STAGE__": "Điều tra"},
            {"__UNIT__": "PHÒNG 3", "NOTE GIẢI TRÌNH": "ĐÃ GIẢI TRÌNH", "__STAGE__": "Điều tra"},
            {"__UNIT__": "PHÒNG 2", "NOTE GIẢI TRÌNH": "QUÁ HẠN", "__STAGE__": "Điều tra"},
            {"__UNIT__": "PHÒNG 2", "NOTE GIẢI TRÌNH": "QUÁ HẠN", "__STAGE__": "Sơ thẩm"},
            {"__UNIT__": "KHU VỰC 1", "NOTE GIẢI TRÌNH": "QUÁ HẠN", "__STAGE__": "Truy tố"},
            {"__UNIT__": "KHU VỰC 1", "NOTE GIẢI TRÌNH": "QUÁ HẠN", "__STAGE__": "Điều tra"},
        ]
        # Không loại Sơ thẩm: PHÒNG 2 (2 QH) = KHU VỰC 1 (2 QH) > PHÒNG 3 (0 QH, dù 3 ĐÃ GIẢI TRÌNH)
        pv_all = compute_pivot_summary(rows, with_stages=True)
        self.assertEqual([r["unit"] for r in pv_all], ["KHU VỰC 1", "PHÒNG 2", "PHÒNG 3"])
        self.assertEqual(pv_all[-1]["QUÁ HẠN"], 0)

        # Loại Sơ thẩm: KHU VỰC 1 (2 QH) > PHÒNG 2 (1 QH) > PHÒNG 3 (0 QH)
        pv_filtered = compute_pivot_summary(rows, with_stages=True, excluded_stages={"Sơ thẩm"})
        self.assertEqual([r["unit"] for r in pv_filtered], ["KHU VỰC 1", "PHÒNG 2", "PHÒNG 3"])
        self.assertEqual(pv_filtered[1]["QUÁ HẠN"], 1)

    @unittest.skipUnless(os.path.isfile(SAMPLE_ZIP), "Không có file zip mẫu DATA_14122026_8H45.zip")
    def test_full_pipeline_on_sample_zip(self):
        ds = scan_overdue_source(SAMPLE_ZIP, min_tin_bao_days=15)
        self.assertEqual(ds.stats["vu_an_count"], 223)
        self.assertEqual(ds.stats["tam_giu_count"], 1)
        self.assertEqual(ds.stats["tam_giam_raw"], 1753)
        self.assertEqual(ds.stats["tam_giam_count"], 1612)
        self.assertEqual(ds.stats["nguon_tin_raw"], 118)
        self.assertEqual(ds.stats["nguon_tin_count"], 44)

        reconcile_overdue_dataset(ds, {})
        pv_va = compute_pivot_summary(ds.vu_an_rows, with_stages=True)
        # Kiểm tra sắp xếp giảm dần theo QUÁ HẠN
        qh_list = [r["QUÁ HẠN"] for r in pv_va]
        self.assertEqual(qh_list, sorted(qh_list, reverse=True))

        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = os.path.join(tmp, "DATA_TONG.xlsx")
            export_data_tong_xlsx(ds, out_xlsx)
            self.assertTrue(os.path.isfile(out_xlsx))
            wb = openpyxl.load_workbook(out_xlsx, read_only=True, data_only=False)
            self.assertEqual(
                wb.sheetnames,
                [
                    "PV VỤ ÁN",
                    "DATA VỤ ÁN",
                    "PV TẠM GIỮ",
                    "DATA TẠM GIỮ",
                    "PV TẠM GIAM",
                    "DATA TẠM GIAM",
                    "PV NGUỒN TIN",
                    "DATA NGUỒN TIN",
                ],
            )
            wb.close()


if __name__ == "__main__":
    unittest.main()
