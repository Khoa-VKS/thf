"""Unit tests for streaming TDC/DC lookup enrichment using synthetic data only."""

import os
import tempfile
import unittest

import openpyxl

from qlahs_app.tdc_lookup import (
    enrich_cases_tdc_from_lookup,
    load_tdc_lookup_from_tong_hop,
)


def _create_mock_tong_hop(filepath: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tong_hop"
    ws.append(
        [
            "STT",
            "Mã vụ án PM",
            "Mã vụ án file QLA",
            "CQĐT TĐC - ĐC - HỦY KT > Số",
            "CQĐT TĐC - ĐC - HỦY KT > Ngày tháng",
            "VKS TĐC - ĐC - HỦY KT > Số",
            "VKS TĐC - ĐC - HỦY KT > Ngày tháng",
            "MÃ LÀM BÁO CÁO > MÃ VA PM",
        ]
    )
    # Row 1: Both CQDT and VKS present -> CQDT takes priority by default
    ws.append([1, "VA_FAKE_001", "", "100/QĐ-CQĐT", "01/05/2024", "200/QĐ-VKS", "02/05/2024", ""])
    # Row 2: Only VKS present, matched via C162 (Mã vụ án file QLA) -> fallback to VKS
    ws.append([2, "", "VA_FAKE_002", "", "", "300/QĐ-VKS", "15/06/2024", ""])
    # Row 3: Older entry for VA_FAKE_003
    ws.append([3, "", "", "10/QĐ-CQĐT", "01/01/2023", "", "", "VA_FAKE_003"])
    # Row 4: Newer entry for VA_FAKE_003 -> should win
    ws.append([4, "", "", "99/QĐ-CQĐT", "20/10/2025", "", "", "VA_FAKE_003"])
    wb.save(filepath)
    wb.close()


class TestTdcLookupEnrichment(unittest.TestCase):
    def test_load_and_enrich_prefer_cqdt_fill_empty_only(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            mock_xlsx = os.path.join(tmpdir, "mock_tong_hop.xlsx")
            _create_mock_tong_hop(mock_xlsx)

            lookup = load_tdc_lookup_from_tong_hop(mock_xlsx, prefer_source="CQĐT")
            self.assertEqual(len(lookup), 3)
            self.assertEqual(lookup["FAKE_001"]["so_qd_tdc_dc"], "100/QĐ-CQĐT")
            self.assertEqual(lookup["FAKE_001"]["co_quan_qd_tdc_dc"], "Cơ quan điều tra")
            self.assertEqual(lookup["FAKE_002"]["so_qd_tdc_dc"], "300/QĐ-VKS")
            self.assertEqual(lookup["FAKE_002"]["co_quan_qd_tdc_dc"], "Viện kiểm sát")
            self.assertEqual(lookup["FAKE_003"]["so_qd_tdc_dc"], "99/QĐ-CQĐT")
            self.assertEqual(lookup["FAKE_003"]["ngay_qd_tdc_dc"], "20/10/2025")

            records = [
                # Existing so_qd should NOT be overwritten; missing ngay & co_quan filled
                {
                    "ma_vu_an": "VA_FAKE_001",
                    "so_qd_tdc_dc": "EXISTING/SO",
                    "ngay_qd_tdc_dc": "",
                    "co_quan_qd_tdc_dc": "",
                },
                # All empty -> filled from VKS fallback
                {
                    "ma_vu_an": "va_fake_002",
                    "so_qd_tdc_dc": "",
                    "ngay_qd_tdc_dc": "",
                    "co_quan_qd_tdc_dc": "",
                },
                # Unmatched record -> untouched
                {
                    "ma_vu_an": "VA_FAKE_999",
                    "so_qd_tdc_dc": "",
                    "ngay_qd_tdc_dc": "",
                    "co_quan_qd_tdc_dc": "",
                },
            ]
            stats = enrich_cases_tdc_from_lookup(records, lookup, overwrite=False)
            self.assertEqual(stats["matched_cases"], 2)
            self.assertEqual(stats["filled_so_qd"], 1)
            self.assertEqual(stats["filled_ngay_qd"], 2)
            self.assertEqual(stats["filled_co_quan"], 2)
            self.assertEqual(records[0]["so_qd_tdc_dc"], "EXISTING/SO")
            self.assertEqual(records[0]["ngay_qd_tdc_dc"], "01/05/2024")
            self.assertEqual(records[1]["so_qd_tdc_dc"], "300/QĐ-VKS")
            self.assertEqual(records[1]["co_quan_qd_tdc_dc"], "Viện kiểm sát")
            self.assertEqual(records[2]["so_qd_tdc_dc"], "")

    def test_combined_qd_vu_an_and_bi_can_columns(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            mock_xlsx = os.path.join(tmpdir, "mock_combined_qd.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Tong_hop"
            ws.append(
                [
                    "STT",
                    "CQĐT TĐC - ĐC - HỦY KT > QĐ VỤ ÁN",
                    "CQĐT TĐC - ĐC - HỦY KT > QĐ BỊ CAN",
                    "VKS TĐC - ĐC - HuỶ KT > QĐ VỤ ÁN",
                    "VKS TĐC - ĐC - HuỶ KT > QĐ BỊ CAN",
                    "Mã vụ án PM",
                ]
            )
            ws.append([1, "1234 05/06/2024", "", "9999 07/06/2024", "", "VA_COMB_001"])
            ws.append([2, "", "Số: 55/QĐ ngày 12/08/2025", "", "", "COMB_002"])
            ws.append([3, "", "", "777 01/02/2023", "", "VA_COMB_003"])
            wb.save(mock_xlsx)
            wb.close()

            lookup = load_tdc_lookup_from_tong_hop(mock_xlsx, prefer_source="CQĐT")
            self.assertEqual(lookup["COMB_001"]["so_qd_tdc_dc"], "1234")
            self.assertEqual(lookup["COMB_001"]["ngay_qd_tdc_dc"], "05/06/2024")
            self.assertEqual(lookup["COMB_001"]["co_quan_qd_tdc_dc"], "Cơ quan điều tra")
            self.assertEqual(lookup["COMB_002"]["so_qd_tdc_dc"], "55/QĐ")
            self.assertEqual(lookup["COMB_002"]["ngay_qd_tdc_dc"], "12/08/2025")
            self.assertEqual(lookup["COMB_003"]["so_qd_tdc_dc"], "777")
            self.assertEqual(lookup["COMB_003"]["ngay_qd_tdc_dc"], "01/02/2023")
            self.assertEqual(lookup["COMB_003"]["co_quan_qd_tdc_dc"], "Viện kiểm sát")
            # Cross-match legacy code without VA_ prefix against QLAHS code with VA_ prefix
            recs = [{"ma_vu_an": "VA_COMB_002", "so_qd_tdc_dc": "", "ngay_qd_tdc_dc": "", "co_quan_qd_tdc_dc": ""}]
            stats = enrich_cases_tdc_from_lookup(recs, lookup, overwrite=False)
            self.assertEqual(stats["matched_cases"], 1)
            self.assertEqual(recs[0]["so_qd_tdc_dc"], "55/QĐ")
            self.assertEqual(recs[0]["ngay_qd_tdc_dc"], "12/08/2025")

    def test_cqdt_overwrites_existing_vks_decision(self):
        lookup = {
            "CASE_001": {
                "so_qd_tdc_dc": "88/QĐ-CQĐT",
                "ngay_qd_tdc_dc": "10/09/2025",
                "co_quan_qd_tdc_dc": "Cơ quan điều tra",
            }
        }
        records = [
            {
                "ma_vu_an": "VA_CASE_001",
                "so_qd_tdc_dc": "12/BC-VKSHCM-P2",
                "ngay_qd_tdc_dc": "01/09/2025",
                "co_quan_qd_tdc_dc": "Viện Kiểm sát nhân dân Thành phố Hồ Chí Minh",
            }
        ]
        stats = enrich_cases_tdc_from_lookup(records, lookup, overwrite=False, overwrite_vks_with_cqdt=True)
        self.assertEqual(stats["overwritten_vks"], 1)
        self.assertEqual(records[0]["so_qd_tdc_dc"], "88/QĐ-CQĐT")
        self.assertEqual(records[0]["ngay_qd_tdc_dc"], "10/09/2025")
        self.assertEqual(records[0]["co_quan_qd_tdc_dc"], "Cơ quan điều tra")


if __name__ == "__main__":
    unittest.main()
