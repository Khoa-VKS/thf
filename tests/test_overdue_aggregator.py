"""Bộ kiểm thử tự động cho module tổng hợp quá hạn & đối chiếu giải trình."""

import os
import tempfile
import unittest

import openpyxl
from openpyxl.utils import get_column_letter

from qlahs_app.overdue_aggregator import (
    DEFAULT_STAFF_ROSTER,
    ROLE_COLUMNS,
    OverdueDataset,
    _clean_code_token,
    _normalize_date_text,
    _resolve_unit_from_filename_or_fallback,
    _split_case_info_cell,
    compute_pivot_summary,
    enrich_vu_an_officers,
    export_data_tong_xlsx,
    export_ksv_cache_xlsx,
    parse_copy_tay_file,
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

    def test_default_staff_roster_has_57_people(self):
        self.assertEqual(len(DEFAULT_STAFF_ROSTER), 57)
        self.assertEqual(DEFAULT_STAFF_ROSTER["Võ Quang Huy"], "Lãnh đạo Viện (PVT)")
        self.assertEqual(DEFAULT_STAFF_ROSTER["Nguyễn Quỳnh Lan"], "Trưởng phòng (TP)")
        self.assertEqual(DEFAULT_STAFF_ROSTER["Trần Tấn Lập"], "Phó Trưởng phòng (PTP)")
        self.assertEqual(DEFAULT_STAFF_ROSTER["Nguyễn Hữu Đạt"], "Kiểm sát viên (KSV)")
        self.assertEqual(DEFAULT_STAFF_ROSTER["Lê Minh Xuân"], "Chuyên viên (CV)")

    def test_parse_copy_tay_merged_blocks_and_suffix(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = os.path.join(tmp, "copy_tay.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["STT", "Thông tin vụ án", "Ghi chú", "Cán bộ"])
            ws.append([1, "VA_E01.59_2606_0323\nVụ án mẫu", "", "Cán bộ thụ lý: Đỗ Hữu Tân"])
            ws.append([
                None,
                None,
                "",
                "Cán bộ giải quyết: Võ Quang Huy, Nguyễn Hữu Đạt, Nguyễn Quỳnh Lan, Nguyễn Văn Chiến (82)",
            ])
            # Tiêu đề lặp lại và một vụ án khác
            ws.append(["STT", "Thông tin vụ án", "Ghi chú", "Cán bộ"])
            ws.append([2, "VA_E01.59_2607_0999\nVụ án 2", "", "Cán bộ thụ lý: Trần Tấn Lập (12)"])
            ws.append([None, None, "", "Cán bộ giải quyết: Lê Minh Xuân"])
            wb.save(xlsx_path)
            wb.close()

            parsed = parse_copy_tay_file(xlsx_path)
            self.assertIn("VA_E01.59_2606_0323", parsed)
            self.assertEqual(
                parsed["VA_E01.59_2606_0323"],
                ["Đỗ Hữu Tân", "Võ Quang Huy", "Nguyễn Hữu Đạt", "Nguyễn Quỳnh Lan", "Nguyễn Văn Chiến"],
            )
            self.assertEqual(parsed["VA_E01.59_2607_0999"], ["Trần Tấn Lập", "Lê Minh Xuân"])

    def test_enrich_3_tiers_cache_and_out_of_roster_blank(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache_path = os.path.join(tmp, "ksv_lookup_cache.json")
            copy_tay_map = {
                "VA_E01.59_2606_0323": [
                    "Đỗ Hữu Tân",
                    "Võ Quang Huy",
                    "Nguyễn Hữu Đạt",
                    "Nguyễn Quỳnh Lan",
                    "Nguyễn Văn Chiến",
                ],
                "VA_E01.59_2609_9999": ["Võ Quang Huy", "Nguyễn Hữu Đạt"],
            }

            # Tầng 1: Copy Tay + tạo cache + người ngoài danh sách 57 người bị bỏ qua
            ds1 = OverdueDataset(
                vu_an_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2606_0323",
                        "MÃ VỤ ÁN": "VA_E01.59_2606_0323",
                        "TÊN VỤ ÁN": "Vụ án tầng 1",
                    },
                    {
                        "__UNIT__": "Phòng 7 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2606_0323",
                        "MÃ VỤ ÁN": "VA_E01.59_2606_0323",
                        "TÊN VỤ ÁN": "Vụ án Phòng 7 trùng mã/tên Võ Quang Huy",
                    },
                ]
            )
            enrich_vu_an_officers(ds1, copy_tay_map=copy_tay_map, cache_path=cache_path)
            row1 = ds1.vu_an_rows[0]
            self.assertEqual(row1["Lãnh đạo Viện (PVT)"], "Võ Quang Huy")
            self.assertEqual(row1["Trưởng phòng (TP)"], "Nguyễn Quỳnh Lan")
            self.assertEqual(row1["Phó Trưởng phòng (PTP)"], "")
            self.assertEqual(row1["Kiểm sát viên (KSV)"], "Nguyễn Hữu Đạt")
            self.assertEqual(row1["Chuyên viên (CV)"], "")
            all_filled_1 = " ".join(row1[c] for c in ROLE_COLUMNS)
            self.assertNotIn("Đỗ Hữu Tân", all_filled_1)
            self.assertNotIn("Nguyễn Văn Chiến", all_filled_1)
            self.assertTrue(os.path.isfile(cache_path))

            # Án Phòng 7 phải để trống cả 5 cột
            row_p7 = ds1.vu_an_rows[1]
            for col in ROLE_COLUMNS:
                self.assertEqual(row_p7[col], "")

            # Tầng 2: Không có copy_tay_map nhưng đọc lại được từ cache (gồm cả vụ chưa quá hạn trước đó)
            ds2 = OverdueDataset(
                vu_an_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2606_0323",
                        "MÃ VỤ ÁN": "VA_E01.59_2606_0323",
                        "TÊN VỤ ÁN": "Vụ án tầng 2",
                    },
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2609_9999",
                        "MÃ VỤ ÁN": "VA_E01.59_2609_9999",
                        "TÊN VỤ ÁN": "Vụ án mới phát sinh sau này",
                    },
                ]
            )
            enrich_vu_an_officers(ds2, copy_tay_map=None, cache_path=cache_path)
            row2 = ds2.vu_an_rows[0]
            self.assertEqual(row2["Lãnh đạo Viện (PVT)"], "Võ Quang Huy")
            self.assertEqual(row2["Trưởng phòng (TP)"], "Nguyễn Quỳnh Lan")
            self.assertEqual(row2["Kiểm sát viên (KSV)"], "Nguyễn Hữu Đạt")
            row2_new = ds2.vu_an_rows[1]
            self.assertEqual(row2_new["Lãnh đạo Viện (PVT)"], "Võ Quang Huy")
            self.assertEqual(row2_new["Kiểm sát viên (KSV)"], "Nguyễn Hữu Đạt")

            # Tầng 3: Tách từ TÊN VỤ ÁN + không ghép nhầm tên trùng ("CV Linh") + bỏ qua Khu vực 1
            ds3 = OverdueDataset(
                vu_an_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2608_0001",
                        "MÃ VỤ ÁN": "VA_E01.59_2608_0001",
                        "TÊN VỤ ÁN": (
                            "Vụ A (PVT: Võ Quang Huy; TP: Nguyễn Quỳnh Lan; "
                            "PTP: Trần Tấn Lập; KSV: Nguyễn Hữu Đạt)"
                        ),
                    },
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2608_0002",
                        "MÃ VỤ ÁN": "VA_E01.59_2608_0002",
                        "TÊN VỤ ÁN": "Vụ B - KSV Phan Trung Hải, KSV Thương, CV Linh",
                    },
                    {
                        "__UNIT__": "Khu vực 1 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2608_0003",
                        "MÃ VỤ ÁN": "VA_E01.59_2608_0003",
                        "TÊN VỤ ÁN": "Vụ C - KSV Nguyễn Hữu Đạt",
                    },
                ]
            )
            enrich_vu_an_officers(ds3, copy_tay_map=None, cache_path=cache_path)
            r3_a, r3_b, r3_kv1 = ds3.vu_an_rows
            self.assertEqual(r3_a["Lãnh đạo Viện (PVT)"], "Võ Quang Huy")
            self.assertEqual(r3_a["Trưởng phòng (TP)"], "Nguyễn Quỳnh Lan")
            self.assertEqual(r3_a["Phó Trưởng phòng (PTP)"], "Trần Tấn Lập")
            self.assertEqual(r3_a["Kiểm sát viên (KSV)"], "Nguyễn Hữu Đạt")

            self.assertIn("Phan Trung Hải", r3_b["Kiểm sát viên (KSV)"])
            self.assertIn("Nguyễn Thị Thương", r3_b["Kiểm sát viên (KSV)"])
            self.assertEqual(r3_b["Chuyên viên (CV)"], "")

            for col in ROLE_COLUMNS:
                self.assertEqual(r3_kv1[col], "")
            self.assertEqual(ds3.stats["vu_an_p2_total"], 2)
            self.assertEqual(ds3.stats["vu_an_p2_matched"], 2)

    def test_export_data_tong_has_5_role_columns_and_valid_pivot(self):
        ds = OverdueDataset(
            vu_an_raw_headers=["STT", "Thông tin vụ án"],
            vu_an_rows=[
                {
                    "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                    "__STAGE__": "Điều tra",
                    "__CODE__": "VA_E01.59_2606_0323",
                    "MÃ VỤ ÁN": "VA_E01.59_2606_0323",
                    "TÊN VỤ ÁN": "Vụ án kiểm thử xuất Excel",
                    "Mã số QĐ khởi tố": "123",
                    "Ngày ra QĐ khởi tố": "01/10/2026",
                    "Ngày tiếp nhận hồ sơ": "02/10/2026",
                    "Thời hạn xử lý": "31/10/2026",
                    "Số ngày quá hạn": 5,
                    "STT": 1,
                    "Thông tin vụ án": "VA_E01.59_2606_0323",
                    "NOTE GIẢI TRÌNH": "QUÁ HẠN",
                    "MÔ TẢ LỖI": "",
                    "NGÀY CẬP NHẬT": "14/12/2026",
                }
            ],
        )
        with tempfile.TemporaryDirectory() as tmp:
            cache_path = os.path.join(tmp, "ksv_lookup_cache.json")
            enrich_vu_an_officers(
                ds,
                copy_tay_map={
                    "VA_E01.59_2606_0323": [
                        "Võ Quang Huy",
                        "Nguyễn Quỳnh Lan",
                        "Trần Tấn Lập",
                        "Nguyễn Hữu Đạt",
                        "Lê Minh Xuân",
                    ]
                },
                cache_path=cache_path,
            )
            out_xlsx = os.path.join(tmp, "DATA_TONG.xlsx")
            export_data_tong_xlsx(ds, out_xlsx)

            wb = openpyxl.load_workbook(out_xlsx, data_only=False)
            ws_va = wb["DATA VỤ ÁN"]
            headers = [ws_va.cell(1, c).value for c in range(1, ws_va.max_column + 1)]
            for role_col in ROLE_COLUMNS:
                self.assertIn(role_col, headers)

            self.assertEqual(ws_va.cell(2, headers.index("Lãnh đạo Viện (PVT)") + 1).value, "Võ Quang Huy")
            self.assertEqual(ws_va.cell(2, headers.index("Trưởng phòng (TP)") + 1).value, "Nguyễn Quỳnh Lan")
            self.assertEqual(ws_va.cell(2, headers.index("Phó Trưởng phòng (PTP)") + 1).value, "Trần Tấn Lập")
            self.assertEqual(ws_va.cell(2, headers.index("Kiểm sát viên (KSV)") + 1).value, "Nguyễn Hữu Đạt")
            self.assertEqual(ws_va.cell(2, headers.index("Chuyên viên (CV)") + 1).value, "Lê Minh Xuân")

            note_col_letter = get_column_letter(headers.index("NOTE GIẢI TRÌNH") + 1)
            unit_col_letter = get_column_letter(headers.index("ĐƠN VỊ") + 1)
            self.assertEqual(unit_col_letter, "A")

            ws_pv = wb["PV VỤ ÁN"]
            # Kiểm tra PV VỤ ÁN: nếu có Excel COM -> Native PivotTable, nếu không -> công thức COUNTIFS
            if getattr(ws_pv, "_pivots", None):
                self.assertEqual(ws_pv["A6"].value, "Phòng 2 - VKSND TP.HCM")
                self.assertEqual(ws_pv["B6"].value, 1)
                pivot = ws_pv._pivots[0]
                self.assertEqual(pivot.cache.cacheSource.worksheetSource.sheet, "DATA VỤ ÁN")
            else:
                formula_b6 = str(ws_pv["B6"].value)
                self.assertIn(f"'DATA VỤ ÁN'!${unit_col_letter}$2:${unit_col_letter}$2", formula_b6)
                self.assertIn(f"'DATA VỤ ÁN'!${note_col_letter}$2:${note_col_letter}$2", formula_b6)
            wb.close()

    def test_export_ksv_cache_xlsx(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache_path = os.path.join(tmp, "ksv_lookup_cache.json")
            out_xlsx = os.path.join(tmp, "KHO_KSV.xlsx")
            ds = OverdueDataset(
                vu_an_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "VA_E01.59_2606_0323",
                        "MÃ VỤ ÁN": "VA_E01.59_2606_0323",
                        "TÊN VỤ ÁN": "Vụ test",
                    }
                ]
            )
            enrich_vu_an_officers(
                ds,
                copy_tay_map={"VA_E01.59_2606_0323": ["Võ Quang Huy", "Nguyễn Hữu Đạt"]},
                cache_path=cache_path,
            )
            count = export_ksv_cache_xlsx(out_xlsx, cache_path=cache_path)
            self.assertEqual(count, 1)
            wb = openpyxl.load_workbook(out_xlsx)
            ws = wb["KHO TRA CỨU KSV"]
            headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            self.assertEqual(headers, ["STT", "MÃ VỤ ÁN", *ROLE_COLUMNS])
            self.assertEqual(ws.cell(2, 2).value, "VA_E01.59_2606_0323")
            self.assertEqual(ws.cell(2, 3).value, "Võ Quang Huy")
            self.assertEqual(ws.cell(2, 6).value, "Nguyễn Hữu Đạt")
            wb.close()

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

    def test_parse_sheet_tong_rules(self):
        from qlahs_app.overdue_aggregator import parse_copy_tay_file

        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "DS_KSV.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Tổng"
            ws.append(["STT", "Mã vụ án", "Thụ lý", "KSV", "", "Tên vụ án"])
            # 1. Khác vai trò: Thụ lý (CV) + KSV (KSV) -> giữ cả 2
            ws.append([1, "VA_E01.59.02.112023.174.04110", "Lê Minh Xuân", "Lê Thị Yến Như", "", "Vụ 1"])
            # 2. Cùng vai trò KSV: Thụ lý (Tạ Duy Biên - KSV) vs KSV (Lê Thị Yến Như - KSV) -> lấy cột KSV
            ws.append([2, "VA_E01.59_2605_0209", "Tạ Duy Biên", "Lê Thị Yến Như", "", "Vụ 2"])
            # 3. Ghi chú rác trong Thụ lý -> bỏ qua, chỉ giữ KSV
            ws.append([3, "VA_E01.59.02.082023.139.00157", "z Đã nhập Tháng 10/2024", "Phan Trung Hải", "", "Vụ 3"])
            wb.save(p)
            wb.close()

            parsed = parse_copy_tay_file(p)
            self.assertEqual(parsed["VA_E01.59.02.112023.174.04110"], ["Lê Thị Yến Như", "Lê Minh Xuân"])
            self.assertEqual(parsed["VA_E01.59_2605_0209"], ["Lê Thị Yến Như"])
            self.assertEqual(parsed["VA_E01.59.02.082023.139.00157"], ["Phan Trung Hải"])

    def test_discrepancy_and_unit_export_no_pivot_and_ksv_poster_summary(self):
        import json
        from qlahs_app.overdue_aggregator import (
            _build_poster_grid,
            compute_ksv_pivot_summary,
            export_unit_data_xlsx,
            get_dataset_units,
        )

        with tempfile.TemporaryDirectory() as tmp:
            cache_path = os.path.join(tmp, "ksv_lookup_cache.json")
            with open(cache_path, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "VA_E01.59_2605_0100": ["Tạ Duy Biên"],
                        "VA_E01.59_2605_0200": ["Phan Trung Hải", "Nguyễn Võ Tới"],
                    },
                    f,
                    ensure_ascii=False,
                )

            ds = OverdueDataset(
                vu_an_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__STAGE__": "Điều tra",
                        "__CODE__": "VA_E01.59_2605_0100",
                        "MÃ VỤ ÁN": "VA_E01.59_2605_0100",
                        "TÊN VỤ ÁN": "Vụ A - KSV Phan Trung Hải",
                        "NOTE GIẢI TRÌNH": "QUÁ HẠN",
                    },
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__STAGE__": "Truy tố",
                        "__CODE__": "VA_E01.59_2605_0200",
                        "MÃ VỤ ÁN": "VA_E01.59_2605_0200",
                        "TÊN VỤ ÁN": "Vụ B - 2 KSV",
                        "NOTE GIẢI TRÌNH": "ĐÃ GIẢI TRÌNH",
                    },
                    {
                        "__UNIT__": "Khu vực 1 - VKSND TP.HCM",
                        "__STAGE__": "Điều tra",
                        "__CODE__": "VA_E01.59_2605_0300",
                        "MÃ VỤ ÁN": "VA_E01.59_2605_0300",
                        "TÊN VỤ ÁN": "Vụ KV1",
                        "NOTE GIẢI TRÌNH": "QUÁ HẠN",
                    },
                ],
                vu_an_raw_headers=["Thông tin vụ án"],
                tam_giam_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__STAGE__": "Điều tra",
                        "__LOAI__": "Tạm giam",
                        "Mã vụ án": "VA_E01.59_2605_0200",
                        "NOTE GIẢI TRÌNH": "QUÁ HẠN",
                    }
                ],
                tam_giam_headers=["Mã vụ án"],
            )

            # Copy Tay ghi Lê Thị Yến Như khác Cache (Tạ Duy Biên) -> phải phát sinh sai lệch
            enrich_vu_an_officers(
                ds,
                copy_tay_map={"VA_E01.59_2605_0100": ["Lê Thị Yến Như"]},
                cache_path=cache_path,
            )
            self.assertGreaterEqual(len(ds.discrepancy_rows), 1)
            self.assertEqual(ds.discrepancy_rows[0]["MÃ VỤ ÁN"], "VA_E01.59_2605_0100")
            self.assertEqual(ds.discrepancy_rows[0]["NGUỒN ĐÃ CHỌN"], "File Copy Tay")

            units = get_dataset_units(ds)
            self.assertEqual(units[0], "Phòng 2 - VKSND TP.HCM")

            unit_xlsx = os.path.join(tmp, "DATA_PHONG2.xlsx")
            res = export_unit_data_xlsx(ds, "Phòng 2 - VKSND TP.HCM", unit_xlsx, cache_path=cache_path)
            self.assertEqual(len(res["vu_an_rows"]), 2)

            wb = openpyxl.load_workbook(unit_xlsx)
            self.assertEqual(
                wb.sheetnames,
                [
                    "RÚT GỌN VỤ ÁN",
                    "RÚT GỌN TẠM GIỮ",
                    "RÚT GỌN TẠM GIAM",
                    "RÚT GỌN NGUỒN TIN",
                    "DATA VỤ ÁN",
                    "DATA TẠM GIỮ",
                    "DATA TẠM GIAM",
                    "DATA NGUỒN TIN",
                    "ĐỐI CHIẾU SAI LỆCH",
                ],
            )
            ws_rg_va = wb["RÚT GỌN VỤ ÁN"]
            # Giữ nguyên cả QUÁ HẠN và ĐÃ GIẢI TRÌNH, xếp QUÁ HẠN lên trên
            self.assertEqual(ws_rg_va.cell(2, 2).value, "VA_E01.59_2605_0100")
            self.assertEqual(ws_rg_va.cell(2, 7).value, "QUÁ HẠN")
            self.assertEqual(ws_rg_va.cell(3, 2).value, "VA_E01.59_2605_0200")
            self.assertEqual(ws_rg_va.cell(3, 6).value, "Phan Trung Hải, Nguyễn Võ Tới")
            self.assertEqual(ws_rg_va.cell(3, 7).value, "ĐÃ GIẢI TRÌNH")

            ws_rg_tgiam = wb["RÚT GỌN TẠM GIAM"]
            self.assertEqual(ws_rg_tgiam.cell(1, 2).value, "MÃ VỤ ÁN")
            self.assertEqual(ws_rg_tgiam.cell(2, 2).value, "VA_E01.59_2605_0200")
            self.assertEqual(ws_rg_tgiam.cell(2, 4).value, "Vụ B - 2 KSV")
            self.assertEqual(ws_rg_tgiam.cell(2, 7).value, "Phan Trung Hải, Nguyễn Võ Tới")
            self.assertEqual(ws_rg_va.sheet_properties.tabColor.rgb[-6:], "1D4ED8")
            self.assertEqual(wb["RÚT GỌN TẠM GIỮ"].sheet_properties.tabColor.rgb[-6:], "D97706")
            self.assertEqual(ws_rg_tgiam.sheet_properties.tabColor.rgb[-6:], "DC2626")
            self.assertEqual(wb["RÚT GỌN NGUỒN TIN"].sheet_properties.tabColor.rgb[-6:], "0D9488")
            self.assertIn("Tbl_RG_VuAn", ws_rg_va.tables)
            self.assertTrue(ws_rg_va.tables["Tbl_RG_VuAn"].tableStyleInfo.showRowStripes)
            self.assertEqual(ws_rg_va.tables["Tbl_RG_VuAn"].tableStyleInfo.name, "TableStyleMedium2")
            self.assertIn("Tbl_RG_TamGiam", ws_rg_tgiam.tables)
            self.assertEqual(ws_rg_tgiam.tables["Tbl_RG_TamGiam"].tableStyleInfo.name, "TableStyleMedium10")
            wb.close()

            # Kiểm tra thống kê KSV cho Tạm giam (Phương án B: mỗi hồ sơ chỉ tính 1 lần cho KSV chính đầu tiên)
            with open(cache_path, "r", encoding="utf-8") as f:
                saved_cache = json.load(f)
            tg_summary = compute_ksv_pivot_summary(
                res["tam_giam_rows"],
                cache=saved_cache,
                with_stages=False,
                excluded_stages={"Sơ thẩm"},
            )
            ksv_names = [x["ksv"] for x in tg_summary]
            self.assertIn("Phan Trung Hải", ksv_names)
            self.assertNotIn("Nguyễn Võ Tới", ksv_names)
            expected_tg = sum(1 for r in res["tam_giam_rows"] if r.get("__STAGE__", "") != "Sơ thẩm")
            self.assertEqual(sum(x["Grand Total"] for x in tg_summary), expected_tg)
            grid = _build_poster_grid(tg_summary, with_stages=False, row_label="KIỂM SÁT VIÊN")
            self.assertEqual(grid[0][0], "KIỂM SÁT VIÊN")
            self.assertEqual(grid[-1][-1], str(expected_tg))

    def test_export_overdue_posters_and_unit_ksv_posters_args(self):
        from unittest.mock import patch
        from qlahs_app.overdue_aggregator import export_overdue_posters, export_unit_ksv_posters

        ds = OverdueDataset(
            vu_an_rows=[
                {
                    "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                    "__STAGE__": "Điều tra",
                    "Kiểm sát viên (KSV)": "Tạ Duy Biên",
                    "NOTE GIẢI TRÌNH": "QUÁ HẠN",
                }
            ]
        )
        pivots = {
            "vuan": [
                {
                    "unit": "Phòng 2 - VKSND TP.HCM",
                    "ĐÃ GIẢI TRÌNH": 0,
                    "QUÁ HẠN": 1,
                    "Điều tra": 1,
                    "Phúc thẩm": 0,
                    "Sơ thẩm": 0,
                    "Truy tố": 0,
                    "Grand Total": 1,
                }
            ]
        }
        with tempfile.TemporaryDirectory() as tmp:
            with patch("qlahs_app.exporters._render_poster_via_html", return_value=True) as mock_render:
                out_global = export_overdue_posters(pivots, tmp, subtitle="CẬP NHẬT TEST", template_id=2)
                self.assertEqual(len(out_global), 1)
                kw_global = mock_render.call_args.kwargs
                self.assertEqual(kw_global["title"], "DANH SÁCH QUÁ HẠN VỤ ÁN")
                self.assertEqual(kw_global["subtitle"], "CẬP NHẬT TEST")
                self.assertNotIn("dept1", kw_global)

                mock_render.reset_mock()
                out_unit = export_unit_ksv_posters(ds, "Phòng 2 - VKSND TP.HCM", tmp, subtitle="CẬP NHẬT TEST", template_id=2)
                self.assertEqual(len(out_unit), 1)
                kw_unit = mock_render.call_args.kwargs
                self.assertEqual(kw_unit["title"], "DANH SÁCH QUÁ HẠN VỤ ÁN")
                self.assertEqual(kw_unit["dept1"], "BP. TỔNG HỢP")
                self.assertEqual(kw_unit["dept2"], "PHÒNG 2")
                self.assertEqual(kw_unit["subtitle"], "CẬP NHẬT TEST")

    def test_pick_row_field_by_keywords_excludes_note_and_preserves_zero(self):
        from qlahs_app.overdue_aggregator import _pick_row_field_by_keywords

        row_with_zero = {
            "NOTE GIẢI TRÌNH": "QUÁ HẠN",
            "Số ngày quá hạn": 0,
        }
        self.assertEqual(_pick_row_field_by_keywords(row_with_zero, ("quá hạn",)), "0")

        row_note_only = {
            "NOTE GIẢI TRÌNH": "QUÁ HẠN",
            "Ghi chú": "Không có số ngày",
        }
        self.assertEqual(_pick_row_field_by_keywords(row_note_only, ("quá hạn",)), "")

    def test_parse_copy_tay_multiline_mixed_case_and_cv_thuong_no_ksv_fallback(self):
        from qlahs_app.overdue_aggregator import (
            _build_roster_index,
            _extract_officers_from_case_text,
        )

        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "copy_tay_multiline.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Tổng"
            ws.append(["STT", "Mã vụ án", "Thụ lý", "KSV", "Tên vụ án"])
            ws.append([1, "va_e01.59.002_2605_0195", "", "Phan Trung Hải\nNguyễn Thị Thương", "Vụ nhiều KSV"])
            wb.save(p)
            wb.close()

            parsed = parse_copy_tay_file(p)
            self.assertIn("VA_E01.59.002_2605_0195", parsed)
            self.assertEqual(parsed["VA_E01.59.002_2605_0195"], ["Phan Trung Hải", "Nguyễn Thị Thương"])

            cache_path = os.path.join(tmp, "ksv_lookup_cache.json")
            ds = OverdueDataset(
                vu_an_rows=[
                    {
                        "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                        "__CODE__": "Va_E01.59.002_2605_0195",
                        "MÃ VỤ ÁN": "Va_E01.59.002_2605_0195",
                        "TÊN VỤ ÁN": "Vụ nhiều KSV",
                    }
                ]
            )
            enrich_vu_an_officers(ds, copy_tay_map=parsed, cache_path=cache_path)
            self.assertEqual(
                ds.vu_an_rows[0]["Kiểm sát viên (KSV)"],
                "Phan Trung Hải, Nguyễn Thị Thương",
            )

        roster_by_lower, last_name_map = _build_roster_index(DEFAULT_STAFF_ROSTER)
        extracted = _extract_officers_from_case_text("Vụ án mẫu - CV Thương", roster_by_lower, last_name_map)
        self.assertEqual(extracted, [])

    def test_export_unit_data_xlsx_empty_sheets_no_table_no_discrepancy_sheet(self):
        from qlahs_app.overdue_aggregator import export_unit_data_xlsx

        ds = OverdueDataset(
            vu_an_raw_headers=["Thông tin vụ án"],
            vu_an_rows=[
                {
                    "__UNIT__": "Phòng 2 - VKSND TP.HCM",
                    "__STAGE__": "Điều tra",
                    "__CODE__": "VA_E01.59_2605_0100",
                    "MÃ VỤ ÁN": "VA_E01.59_2605_0100",
                    "TÊN VỤ ÁN": "Vụ A",
                    "NOTE GIẢI TRÌNH": "QUÁ HẠN",
                }
            ],
            tam_giu_rows=[],
            nguon_tin_rows=[],
            discrepancy_rows=[],
        )
        with tempfile.TemporaryDirectory() as tmp:
            cache_path = os.path.join(tmp, "ksv_lookup_cache.json")
            unit_xlsx = os.path.join(tmp, "DATA_PHONG2_EMPTY.xlsx")
            export_unit_data_xlsx(ds, "Phòng 2 - VKSND TP.HCM", unit_xlsx, cache_path=cache_path)

            wb = openpyxl.load_workbook(unit_xlsx)
            self.assertNotIn("ĐỐI CHIẾU SAI LỆCH", wb.sheetnames)
            for sheet_name in ("RÚT GỌN TẠM GIỮ", "RÚT GỌN NGUỒN TIN"):
                ws = wb[sheet_name]
                self.assertEqual(len(ws.tables), 0)
                self.assertTrue(bool(ws.auto_filter.ref))
            wb.close()

    def test_frozen_app_data_dir_and_prefs_path_resolve_next_to_executable(self):
        import sys
        from unittest.mock import patch
        from qlahs_app.overdue_aggregator import get_app_data_dir
        from qlahs_app.ui import OverdueSummaryDialog

        with tempfile.TemporaryDirectory() as tmp:
            fake_exe = os.path.join(tmp, "dist", "QLAHS_ChuanHoa.exe")
            fake_meipass = os.path.join(tmp, "temp_meipass")
            with (
                patch.object(sys, "frozen", True, create=True),
                patch.object(sys, "executable", fake_exe),
                patch.object(sys, "_MEIPASS", fake_meipass, create=True),
            ):
                expected_dir = os.path.dirname(os.path.abspath(fake_exe))
                self.assertEqual(get_app_data_dir(), expected_dir)
                self.assertEqual(
                    OverdueSummaryDialog._prefs_path(),
                    os.path.join(expected_dir, "overdue_prefs.json"),
                )

    def test_overdue_summary_dialog_smoke_and_corrupted_prefs_fallback(self):
        import tkinter as tk
        from unittest.mock import patch
        from qlahs_app.exporters import POSTER_TEMPLATE_NAMES
        from qlahs_app.ui import OverdueSummaryDialog

        with tempfile.TemporaryDirectory() as tmp:
            prefs_file = os.path.join(tmp, "overdue_prefs.json")
            with open(prefs_file, "w", encoding="utf-8") as f:
                f.write("{corrupted json!!!")

            root = tk.Tk()
            root.withdraw()
            dlg = None
            try:
                with patch.object(OverdueSummaryDialog, "_prefs_path", return_value=prefs_file):
                    dlg = OverdueSummaryDialog(root)
                    self.assertEqual(dlg.tpl_var.get(), POSTER_TEMPLATE_NAMES[1])
            finally:
                if dlg is not None:
                    dlg.destroy()
                root.destroy()


if __name__ == "__main__":
    unittest.main()
