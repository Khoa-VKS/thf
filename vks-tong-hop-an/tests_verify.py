# -*- coding: utf-8 -*-
import os
import shutil
import sys
import tempfile
import openpyxl
import pandas as pd
from PIL import Image

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "backend"))
import config_store
import core
import excel_enhancer
import poster_generator
import server


def run_tests():
    # 1. Unit tests
    assert core.is_excluded_case("ĐÃ ĐĂNG KÝ XÓA") is True
    assert core.is_excluded_case("KHÔNG TÍNH VÀO TÌNH HÌNH") is True
    assert core.is_excluded_case("") is False
    assert core.classify_error_group("CHƯA ĐÍNH KÈM TLCC") == "Thiếu TLCC / DM tài liệu"
    assert core.classify_error_group('LƯU TÊN FILE "DOCUMENT"') == "Lưu tên file chung chung"
    assert core.is_case_error("ĐÃ ĐÍNH KÈM") is False
    assert core.is_case_error("TẠM ỔN") is False
    assert core.is_case_error("CHƯA ĐÍNH KÈM TLCC") is True
    print("[UNIT TESTS] PASS")

    sample_xlsx = r"C:\Users\VKS\.gemini\antigravity\brain\4bddddb6-3ea8-4bf9-ae4b-4b69996859d0\.user_uploaded\media_1797317502697_4ea9cd27.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        fixed_copy = os.path.join(tmp, "Fixed_Master_Test.xlsx")
        shutil.copy2(sample_xlsx, fixed_copy)

        rows = [
            {
                "STT": 1, "Thông tin vụ án": "VA_TEST_01", "Loại tội": "Ít nghiêm trọng", "Tội": "Điều 134",
                "Thông tin bị can": "", "Loại thụ lý": "Thụ lý mới", "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "", "MÃ VỤ ÁN": "VA_E01.59.001_2607_0124", "TÊN VỤ ÁN": "Test 1",
                "SỐ KTVA": "01/QĐ", "NGÀY KTVA": "28/07/2026", "NGÀY TIẾP NHẬN HỐ SƠ": "31/07/2026",
                "THỜI HẠN XỬ LÝ": "28/09/2026", "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM TLCC",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 140, "ĐƠN VỊ": "KHU VỰC 1",
                "NOTE NGÀY KIỂM TRA": "15/12/2026", "NOTE": "", "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "Thiếu TLCC",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA", "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
                "NOTE KIỂM TRA LÀM GIÀU LẦN 2": "CHƯA KHẮC PHỤC",
            },
            {
                "STT": 2, "Thông tin vụ án": "VA_TEST_NEW", "Loại tội": "Nghiêm trọng", "Tội": "Điều 251",
                "Thông tin bị can": "", "Loại thụ lý": "Thụ lý mới", "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "", "MÃ VỤ ÁN": "VA_NEW_9999", "TÊN VỤ ÁN": "Vụ mới phát sinh",
                "SỐ KTVA": "99/QĐ", "NGÀY KTVA": "01/11/2026", "NGÀY TIẾP NHẬN HỐ SƠ": "02/11/2026",
                "THỜI HẠN XỬ LÝ": "01/03/2027", "NOTE LÀM GIÀU DỮ LIỆU": 'LƯU TÊN FILE "DOCUMENT"',
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 44, "ĐƠN VỊ": "PHÒNG 1",
                "NOTE NGÀY KIỂM TRA": "15/12/2026", "NOTE": "", "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA", "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
                "NOTE KIỂM TRA LÀM GIÀU LẦN 2": "ĐÃ KHẮC PHỤC",
            },
            {
                "STT": 3, "Thông tin vụ án": "VA_TEST_DEL", "Loại tội": "Ít nghiêm trọng", "Tội": "Điều 173",
                "Thông tin bị can": "", "Loại thụ lý": "Thụ lý mới", "Trạng thái vụ án": "Điều tra",
                "Trạng thái biểu mẫu": "", "MÃ VỤ ÁN": "VA_DEL_001", "TÊN VỤ ÁN": "Vụ xóa",
                "SỐ KTVA": "02/QĐ", "NGÀY KTVA": "01/11/2026", "NGÀY TIẾP NHẬN HỐ SƠ": "02/11/2026",
                "THỜI HẠN XỬ LÝ": "01/03/2027", "NOTE LÀM GIÀU DỮ LIỆU": "CHƯA ĐÍNH KÈM",
                "NGÀY HIỆN TẠI SO VỚI NGÀY KTVA": 44, "ĐƠN VỊ": "PHÒNG 2",
                "NOTE NGÀY KIỂM TRA": "15/12/2026", "NOTE": "ĐÃ ĐĂNG KÝ XÓA", "GHI CHÚ ĐỂ BÁO TÌNH HÌNH": "",
                "NOTE KIỂM TRA": "ĐÃ KIỂM TRA", "NGÀY BÁO TÌNH HÌNH": "15/12/2026",
                "NOTE KIỂM TRA LÀM GIÀU LẦN 2": "",
            },
        ]
        kt_path = os.path.join(tmp, "DANH_SACH_KIEM_TRA.xlsx")
        pd.DataFrame(rows).to_excel(kt_path, index=False)

        # Case A: Fixed Master active -> clean 2-output mode
        out_dir = os.path.join(tmp, "out_fixed")
        os.makedirs(out_dir, exist_ok=True)
        ok, res = core.buoc_2_cap_nhat_va_bao_cao(
            fixed_copy, kt_path, output_dir=out_dir, fixed_master_path=fixed_copy, template_id=1
        )
        assert ok, f"buoc_2 fixed failed: {res}"
        print("Root files (Fixed Master mode):", sorted(os.listdir(out_dir)))
        assert "3_FILE_TONG_HOAN_THIEN.xlsx" not in os.listdir(out_dir)
        assert "4_BAO_CAO_VU_LOI_INFOGRAPHIC.xlsx" not in os.listdir(out_dir)
        assert "Poster_Kiem_Tra_Ho_So.png" in os.listdir(out_dir)
        assert os.path.isdir(os.path.join(out_dir, "Gui_Don_Vi"))
        assert len(res["phan_tich_rows"]) == 22
        assert len(res["bang_theo_doi_rows"]) == 2
        with Image.open(res["poster_path"]) as im:
            print("Poster PNG size (HTML template):", im.size)
            assert im.size[0] >= 1200 and im.size[1] > 400
        assert res["backlog_l2_path"] and os.path.exists(res["backlog_l2_path"])
        assert res["fixed_sync"] and not res["fixed_sync"].get("error")

        # Case B: No Fixed Master -> single FILE_TONG_HOAN_THIEN.xlsx with Table + Pivot + PHÂN TÍCH
        out_dir_b = os.path.join(tmp, "out_standalone")
        os.makedirs(out_dir_b, exist_ok=True)
        ok_b, res_b = core.buoc_2_cap_nhat_va_bao_cao(
            fixed_copy, kt_path, output_dir=out_dir_b, fixed_master_path=None, template_id=2
        )
        assert ok_b, f"buoc_2 standalone failed: {res_b}"
        wb_out = openpyxl.load_workbook(res_b["file_master"], data_only=False)
        assert "DATA" in wb_out.sheetnames
        assert "BẢNG THEO DÕI" in wb_out.sheetnames
        assert "PV LẤY TT PT" in wb_out.sheetnames
        assert "PHÂN TÍCH" in wb_out.sheetnames
        assert len(wb_out["DATA"].tables) >= 1
        assert len(wb_out["BẢNG THEO DÕI"]._pivots) >= 1
        assert len(wb_out["PV LẤY TT PT"]._pivots) >= 1
        assert "COUNTIFS" in str(wb_out["PHÂN TÍCH"]["C5"].value)
        print("[INTEGRATION TEST] ALL PASS")


if __name__ == "__main__":
    run_tests()
