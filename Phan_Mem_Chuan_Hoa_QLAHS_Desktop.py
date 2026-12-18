#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH
HỆ THỐNG TỔNG HỢP VÀ XỬ LÝ DỮ LIỆU NTQLAHS (VERSION 2.1 OFFLINE)
------------------------------------------------------------------------------
Tệp khởi chạy chính (Entry Point) kết nối các module chuyên biệt trong gói `qlahs_app`:
- `qlahs_app.config`      : Cấu hình, đường dẫn tài nguyên & danh mục cột chuẩn
- `qlahs_app.normalizers` : Chuẩn hóa ngày tháng, tên cán bộ, đơn vị VKS & thời hiệu
- `qlahs_app.parsers`     : Nhận diện định dạng & bóc tách Sổ vụ án, Tin báo, Bị can
- `qlahs_app.reconcilers` : Đối chiếu, hợp nhất đa nguồn & liên thông Vụ án <-> Bị can
- `qlahs_app.exporters`   : Tạo báo cáo Excel đa sheet, biểu đồ & PivotTable gốc
- `qlahs_app.ui`          : Giao diện Desktop Tkinter & các hộp thoại nghiệp vụ
"""

from qlahs_app.config import *
from qlahs_app.normalizers import *
from qlahs_app.parsers import *
from qlahs_app.reconcilers import *
from qlahs_app.exporters import *
from qlahs_app.ui import *


if __name__ == "__main__":
    import time

    def _init_qlahs(set_status):
        set_status("Đang nạp cấu hình & quy tắc chuẩn hóa...")
        time.sleep(0.9)
        set_status("Đang khởi tạo bộ bóc tách dữ liệu QLAHS...")
        time.sleep(0.9)
        set_status("Hoàn tất khởi động!")
        time.sleep(0.5)

    splash = WinXP2026Splash(app_title="QLAHS VKSND TP.HCM", badge="2026 EDITION", play_sound=True)
    splash.run_with_task(_init_qlahs)

    app = QLAHSApp()
    app.mainloop()
