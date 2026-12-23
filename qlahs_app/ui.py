#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
import unicodedata
from datetime import datetime, date
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, PieChart, Reference
except ImportError:
    openpyxl = None
    BarChart = None
    PieChart = None
    Reference = None

from qlahs_app.config import *
from qlahs_app.config import (
    update_current_config,
    get_all_custom_list_presets,
    save_custom_list_preset,
    delete_custom_list_preset,
    load_unit_lookup_cache,
    save_unit_lookup_cache,
)
from qlahs_app.normalizers import *
from qlahs_app.parsers import *
from qlahs_app.parsers import read_template_headers
from qlahs_app.reconcilers import *
from qlahs_app.reconcilers import (
    count_missing_unit_records,
    enrich_units_from_reference_records,
)
from qlahs_app.exporters import *
from qlahs_app.exporters import (
    filter_records_by_preset,
    export_custom_list_to_excel,
    export_thoi_hieu_summary_png,
    _infer_case_banner_prefix,
    POSTER_TEMPLATE_NAMES,
)
from qlahs_app.hsksdt.dialog import HsksdtDialog
from qlahs_app.sound_fx import play_startup_sound


def _slugify_vi_filename(text: str, default: str = "Danh_Sach_Bao_Cao") -> str:
    """Chuyển tiêu đề tiếng Việt thành slug an toàn cho tên file."""
    raw = str(text or "").strip()
    if not raw:
        return default
    raw = raw.replace("đ", "d").replace("Đ", "D")
    normalized = unicodedata.normalize("NFD", raw)
    no_marks = "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")
    slug = re.sub(r"[^A-Za-z0-9]+", "_", no_marks).strip("_")
    return slug or default


def _template_id_from_label(label: str) -> int:
    """Tra cứu mã mẫu ảnh (1-8) từ nhãn hiển thị trong POSTER_TEMPLATE_NAMES."""
    lbl = str(label or "").strip()
    for tid, name in POSTER_TEMPLATE_NAMES.items():
        if name == lbl:
            return int(tid)
    return 1


def _wave_pane(canvas, x, y, w, h, curve, skew, color):
    """Vẽ 1 ô cờ Windows XP có đường cong sóng sắc nét ở 4 góc."""
    steps = 12
    pts = []
    for i in range(steps + 1):
        t = i / steps
        px = x + w * t
        py = y + curve * (4 * t * (1 - t))
        pts.extend([px, py])
    for i in range(steps, -1, -1):
        t = i / steps
        px = x - skew + w * t
        py = y + h + curve * (4 * t * (1 - t))
        pts.extend([px, py])
    canvas.create_polygon(pts, fill=color, outline="")


_play_xp_startup_sound = play_startup_sound


class WinXP2026Splash:
    """Màn hình chờ khởi động phong cách Windows XP 2026 Edition kèm âm thanh khởi động."""

    def __init__(self, app_title="QLAHS VKSND TP.HCM", badge="2026 EDITION", play_sound=True):
        self.root = tk.Tk()
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        self.root.configure(bg="#000000")
        self.w, self.h = 560, 360
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{self.w}x{self.h}+{(sw - self.w)//2}+{(sh - self.h)//2}")
        self.canvas = tk.Canvas(
            self.root, width=self.w, height=self.h,
            bg="#000000", highlightthickness=1, highlightbackground="#1e293b"
        )
        self.canvas.pack(fill="both", expand=True)
        self._draw_ui(app_title, badge)
        self._bar_x = -56
        self._running = True
        self._animate_bar()
        if play_sound:
            _play_xp_startup_sound()

    def _draw_ui(self, app_title, badge):
        c = self.canvas
        cx = self.w // 2
        _wave_pane(c, cx - 54, 48, 48, 38, -9, 8, "#F25022")
        _wave_pane(c, cx + 2, 52, 48, 38, 9, 8, "#7FBA00")
        _wave_pane(c, cx - 64, 94, 48, 38, -9, 8, "#00A4EF")
        _wave_pane(c, cx - 8, 98, 48, 38, 9, 8, "#FFB900")

        c.create_text(cx - 115, 156, text="VIỆN KIỂM SÁT NHÂN DÂN TP. HỒ CHÍ MINH", fill="#cbd5e1",
                      font=("Segoe UI", 9, "bold"), anchor="w")
        c.create_text(cx - 115, 188, text="NTQLAHS", fill="#ffffff",
                      font=("Segoe UI", 30, "bold"), anchor="w")
        c.create_text(cx + 82, 174, text="v2.1", fill="#ff6b2b",
                      font=("Segoe UI", 18, "bold"), anchor="w")
        c.create_text(cx, 218, text=f"{app_title}  •  {badge}",
                      fill="#94a3b8", font=("Segoe UI", 9, "bold"), anchor="center")

        self.track_x1, self.track_y1 = cx - 105, 246
        self.track_x2, self.track_y2 = cx + 105, 264
        c.create_rectangle(
            self.track_x1, self.track_y1, self.track_x2, self.track_y2,
            outline="#334155", fill="#090d16", width=1.5
        )
        self.status_id = c.create_text(
            cx, 284, text="Đang khởi tạo hệ thống...",
            fill="#64748b", font=("Segoe UI", 9)
        )
        c.create_text(22, self.h - 20, text="Bản quyền © 2026 • VKSND TP. Hồ Chí Minh",
                      fill="#475569", font=("Segoe UI", 8), anchor="w")
        c.create_text(self.w - 22, self.h - 20, text="Version 2.1 Offline • Build 2026",
                      fill="#475569", font=("Consolas", 8), anchor="e")

    def _animate_bar(self):
        if not self._running:
            return
        self.canvas.delete("bar_block")
        colors = ["#1d4ed8", "#38bdf8", "#93c5fd"]
        for i, col in enumerate(colors):
            bx1 = self.track_x1 + 3 + self._bar_x + i * 16
            bx2 = bx1 + 11
            cx1 = max(bx1, self.track_x1 + 3)
            cx2 = min(bx2, self.track_x2 - 3)
            if cx2 > cx1:
                self.canvas.create_rectangle(
                    cx1, self.track_y1 + 3, cx2, self.track_y2 - 3,
                    fill=col, outline="", tags="bar_block"
                )
        self._bar_x += 4
        if self._bar_x > (self.track_x2 - self.track_x1) + 12:
            self._bar_x = -56
        self.root.after(20, self._animate_bar)

    def update_status(self, text):
        if self._running:
            try:
                self.root.after(0, lambda: self.canvas.itemconfig(self.status_id, text=text))
            except Exception:
                pass

    def close(self):
        self._running = False
        try:
            self.root.after(0, self.root.destroy)
        except Exception:
            pass
    def run_with_task(self, init_task):
        def _worker():
            try:
                init_task(self.update_status)
            finally:
                self.close()
        threading.Thread(target=_worker, daemon=True).start()
        self.root.mainloop()

class LoadingDialog(tk.Toplevel):
    """Hộp thoại loading phong cách WinXP2026Splash dùng Canvas tối ưu mượt mà."""

    def __init__(self, parent, title="Đang xử lý dữ liệu", message="Hệ thống đang xử lý dữ liệu hồ sơ QLAHS..."):
        super().__init__(parent)
        self.title(title)
        self.transient(parent)
        self.resizable(False, False)
        self.configure(bg="#000000")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.w, self.h = 500, 250
        try:
            parent.update_idletasks()
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            x = px + max(0, (pw - self.w) // 2)
            y = py + max(0, (ph - self.h) // 2)
            self.geometry(f"{self.w}x{self.h}+{x}+{y}")
        except Exception:
            self.geometry(f"{self.w}x{self.h}")

        self.canvas = tk.Canvas(
            self,
            width=self.w,
            height=self.h,
            bg="#000000",
            highlightthickness=1,
            highlightbackground="#1e293b",
        )
        self.canvas.pack(fill="both", expand=True)

        cx = self.w // 2
        # Logo 4 ô sóng Windows XP thu gọn góc trên trái
        _wave_pane(self.canvas, 24, 16, 16, 12, -3, 3, "#F25022")
        _wave_pane(self.canvas, 43, 18, 16, 12, 3, 3, "#7FBA00")
        _wave_pane(self.canvas, 20, 31, 16, 12, -3, 3, "#00A4EF")
        _wave_pane(self.canvas, 39, 33, 16, 12, 3, 3, "#FFB900")

        self.canvas.create_text(
            66, 22,
            text="VIỆN KIỂM SÁT NHÂN DÂN TP. HỒ CHÍ MINH",
            fill="#cbd5e1",
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.canvas.create_text(
            66, 40,
            text=f"NTQLAHS v2.1  •  {title}",
            fill="#ff6b2b",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        )
        self.canvas.create_line(18, 56, self.w - 18, 56, fill="#1e293b")

        self.msg_id = self.canvas.create_text(
            cx, 92,
            text=message,
            fill="#ffffff",
            font=("Segoe UI", 10, "bold"),
            width=440,
            justify="center",
            anchor="center",
        )

        self.track_x1, self.track_y1 = cx - 125, 134
        self.track_x2, self.track_y2 = cx + 125, 152
        self.canvas.create_rectangle(
            self.track_x1, self.track_y1, self.track_x2, self.track_y2,
            outline="#334155",
            fill="#090d16",
            width=1.5,
        )
        # Tạo sẵn 3 khối trượt để chỉ cập nhật coords() (không tạo/xóa object mỗi frame)
        self._bar_items = [
            self.canvas.create_rectangle(0, 0, 0, 0, fill=col, outline="")
            for col in ("#1d4ed8", "#38bdf8", "#93c5fd")
        ]
        self._bar_x = -56

        self.sub_id = self.canvas.create_text(
            cx, 184,
            text="Đang khởi tạo tiến trình... Vui lòng không đóng phần mềm.",
            fill="#94a3b8",
            font=("Segoe UI", 8, "italic"),
            width=450,
            justify="center",
            anchor="center",
        )

        self.canvas.create_line(18, self.h - 32, self.w - 18, self.h - 32, fill="#1e293b")
        self.canvas.create_text(
            20, self.h - 16,
            text="Hệ thống Chuẩn hóa QLAHS Offline",
            fill="#475569",
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.timer_id = self.canvas.create_text(
            self.w - 20, self.h - 16,
            text="Đang chạy: 00:00",
            fill="#64748b",
            font=("Consolas", 8),
            anchor="e",
        )

        self.start_time = time.time()
        self.protocol("WM_DELETE_WINDOW", lambda: None)
        try:
            self.grab_set()
        except Exception:
            pass
        self.focus_set()

        self._running = True
        self._animate_bar()
        self._tick()

    def _animate_bar(self):
        if not self._running:
            return
        try:
            for i, item_id in enumerate(self._bar_items):
                bx1 = self.track_x1 + 3 + self._bar_x + i * 16
                bx2 = bx1 + 11
                cx1 = max(bx1, self.track_x1 + 3)
                cx2 = min(bx2, self.track_x2 - 3)
                if cx2 > cx1:
                    self.canvas.coords(item_id, cx1, self.track_y1 + 3, cx2, self.track_y2 - 3)
                else:
                    self.canvas.coords(item_id, 0, 0, 0, 0)
            self._bar_x += 5
            if self._bar_x > (self.track_x2 - self.track_x1) + 12:
                self._bar_x = -56
            self.after(33, self._animate_bar)
        except Exception:
            pass
    def _tick(self):
        if not self._running:
            return
        try:
            elapsed = int(time.time() - self.start_time)
            mins, secs = divmod(elapsed, 60)
            self.canvas.itemconfig(self.timer_id, text=f"Đang chạy: {mins:02d}:{secs:02d}")
            self.after(1000, self._tick)
        except Exception:
            pass
    def update_message(self, text, subtext=None):
        if not self._running:
            return
        try:
            self.canvas.itemconfig(self.msg_id, text=text)
            if subtext:
                sub_s = str(subtext).strip()
                if len(sub_s) > 78:
                    sub_s = f"...{sub_s[-75:]}"
                self.canvas.itemconfig(self.sub_id, text=sub_s)
        except Exception:
            pass
    def close(self):
        self._running = False
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass


class ReconciliationDashboardDialog(tk.Toplevel):
    """
    Dashboard trực quan hiển thị kết quả tổng hợp & đối chiếu đa tập tin QLAHS.
    Thay thế hoàn toàn thông báo text messagebox đơn giản trước đây.
    """
    def __init__(self, parent, mode, records, match_n, file_stats, on_export_cb=None, on_view_table_cb=None, on_view_pivot_cb=None):
        super().__init__(parent)
        self.parent = parent
        self.mode = mode  # 'TIN_BAO' hoặc 'CASE'
        self.records = records or []
        self.match_n = match_n or 0
        self.file_stats = file_stats or []
        self.on_export_cb = on_export_cb
        self.on_view_table_cb = on_view_table_cb
        self.on_view_pivot_cb = on_view_pivot_cb

        self.title("⚡ DASHBOARD TỔNG HỢP & ĐỐI CHIẾU ĐA NGUỒN QLAHS")
        self.transient(parent)
        self.configure(bg="#0B2545")

        # Kích thước chuẩn Dashboard
        width, height = 980, 680
        self.minsize(860, 580)
        try:
            parent.update_idletasks()
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            x = px + max(0, (pw - width) // 2)
            y = py + max(0, (ph - height) // 2)
            self.geometry(f"{width}x{height}+{x}+{y}")
        except Exception:
            self.geometry(f"{width}x{height}")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self._build_ui()
        self.grab_set()
        self.focus_set()

    def _build_ui(self):
        border_frame = tk.Frame(self, bg="#C29B38", bd=2)
        border_frame.pack(fill="both", expand=True)

        inner_frame = tk.Frame(border_frame, bg="#F8FAFC")
        inner_frame.pack(fill="both", expand=True, padx=2, pady=2)

        # 1. Header Banner
        banner = tk.Frame(inner_frame, bg="#07172C", padx=16, pady=10)
        banner.pack(fill="x")

        b_left = tk.Frame(banner, bg="#07172C")
        b_left.pack(side="left", fill="both", expand=True)

        tk.Label(
            b_left,
            text="🏛️  VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH",
            font=("Segoe UI", 9, "bold"),
            fg="#FBBF24",
            bg="#07172C"
        ).pack(anchor="w")

        is_multi = (len(self.file_stats) > 1)
        dash_title = (
            "⚡ DASHBOARD BÁO CÁO TỔNG KẾT RÀ SOÁT, ĐỐI CHIẾU & HỢP NHẤT ĐA NGUỒN QLAHS"
            if is_multi else
            "⚡ DASHBOARD BÁO CÁO KẾT QUẢ CHUẨN HÓA & ĐỐI CHIẾU DỮ LIỆU QLAHS"
        )
        tk.Label(
            b_left,
            text=dash_title,
            font=("Segoe UI", 12 if is_multi else 13, "bold"),
            fg="#FFFFFF",
            bg="#07172C"
        ).pack(anchor="w", pady=(2, 0))

        # Mode Badge bên phải
        if self.mode == "CASE_ENRICHED":
            badge_text = "🔗 LIÊN THÔNG VỤ ÁN ⟷ BỊ CAN (6 SHEET CHUYÊN NGHIỆP)"
            badge_bg = "#1E3A8A"
            badge_fg = "#FBBF24"
            unit_name = "Vụ án"
        elif self.mode == "TIN_BAO":
            badge_text = "🏷️ NGUỒN TIN VỀ TỘI PHẠM (38/39 CỘT CHUẨN)"
            badge_bg = "#0C4A6E"
            badge_fg = "#38BDF8"
            unit_name = "Tin báo"
        elif self.mode == "DEFENDANT":
            badge_text = "🏷️ DANH SÁCH BỊ CAN / TRUY NÃ / ĐÌNH NÃ (12 CỘT CHUẨN)"
            badge_bg = "#581C87"
            badge_fg = "#E9D5FF"
            unit_name = "Bị can"
        else:
            badge_text = "🏷️ HỒ SƠ VỤ ÁN HÌNH SỰ (30 CỘT CHUẨN)"
            badge_bg = "#064E3B"
            badge_fg = "#34D399"
            unit_name = "Vụ án"

        badge_frame = tk.Frame(banner, bg=badge_bg, padx=10, pady=6, bd=1, relief="solid")
        badge_frame.pack(side="right", padx=(10, 0))
        tk.Label(
            badge_frame,
            text=badge_text,
            font=("Segoe UI", 9, "bold"),
            fg=badge_fg,
            bg=badge_bg
        ).pack()

        # 2. Main Content
        content = tk.Frame(inner_frame, bg="#F8FAFC", padx=16, pady=12)
        content.pack(fill="both", expand=True)

        # Chỉ số tính toán
        total_merged = len(self.records)
        total_input_rows = sum(s.get("total", 0) for s in self.file_stats)
        match_count = self.match_n
        pure_new = max(0, total_merged - match_count)
        cross_rate = (match_count / total_input_rows * 100) if total_input_rows > 0 else 0.0

        # KPI CARDS FRAME
        cards_frame = tk.Frame(content, bg="#F8FAFC")
        cards_frame.pack(fill="x", pady=(0, 12))
        cards_frame.columnconfigure((0, 1, 2, 3), weight=1, uniform="cards")

        def make_card(parent, col, title, value, subtext, text_c, bg_c, border_c):
            cf = tk.Frame(parent, bg=bg_c, highlightthickness=1, highlightbackground=border_c, padx=12, pady=8)
            cf.grid(row=0, column=col, sticky="nsew", padx=4)
            tk.Label(cf, text=title, font=("Segoe UI", 8, "bold"), fg=text_c, bg=bg_c).pack(anchor="w")
            tk.Label(cf, text=value, font=("Segoe UI", 18, "bold"), fg=text_c, bg=bg_c).pack(anchor="w", pady=(2, 1))
            tk.Label(cf, text=subtext, font=("Segoe UI", 8), fg="#64748B", bg=bg_c).pack(anchor="w")

        if self.mode == "CASE_ENRICHED":
            linked_cnt = getattr(self.parent, "linked_defs_count", 0)
            unlinked_cnt = getattr(self.parent, "unlinked_defs_count", 0)
            make_card(cards_frame, 0, "TỔNG SỐ VỤ ÁN", f"{total_merged:,}", "Hồ sơ vụ án thụ lý", "#1E3A8A", "#EFF6FF", "#93C5FD")
            make_card(cards_frame, 1, "VỤ ÁN ĐÃ BỔ SUNG BỊ CAN", f"{match_count:,}", f"Khớp nối {linked_cnt:,} bị can", "#166534", "#F0FDF4", "#86EFAC")
            make_card(cards_frame, 2, "BỊ CAN ĐÃ LIÊN THÔNG", f"{linked_cnt:,}", "100% chính xác hồ sơ", "#0E7490", "#ECFEFF", "#A5F3FC")
            make_card(cards_frame, 3, "BỊ CAN CHỜ XÁC MINH (PM CŨ)", f"{unlinked_cnt:,}", "Mã cũ chờ đối soát", "#991B1B", "#FEF2F2", "#FECACA")
        else:
            card0_title = f"TỔNG {unit_name.upper()} HỢP NHẤT" if is_multi else f"TỔNG {unit_name.upper()} CHUẨN HÓA"
            make_card(cards_frame, 0, card0_title, f"{total_merged:,}", "100% dữ liệu thống nhất", "#1E3A8A", "#EFF6FF", "#93C5FD")

            sub_card1 = "Bổ sung thông tin còn thiếu" if match_count > 0 else "Chuẩn hóa & làm sạch 100%"
            make_card(cards_frame, 1, "KHỚP NỐI & BÙ ĐẮP DỮ LIỆU" if is_multi else "DỮ LIỆU ĐÃ LÀM SẠCH", f"{match_count:,}" if is_multi else f"{total_merged:,}", sub_card1, "#166534", "#F0FDF4", "#86EFAC")

            sub_card2 = f"Khớp chéo {cross_rate:.1f}%" if is_multi else "100% bản ghi hợp lệ"
            make_card(cards_frame, 2, "BẢN GHI ĐỘC LẬP / MỚI" if is_multi else "BẢN GHI HỢP LỆ", f"{pure_new:,}" if is_multi else f"{total_merged:,}", sub_card2, "#B45309", "#FFFBEB", "#FDE68A")

            sub_card3 = f"Tổng {total_input_rows:,} dòng nạp vào" if is_multi else "1 Tập tin dữ liệu gốc"
            make_card(cards_frame, 3, "TỆP TIN QLAHS ĐÃ RÀ SOÁT", f"{len(self.file_stats):,} Tệp", sub_card3, "#6B21A8", "#FAF5FF", "#D8B4FE")

        # SECTION BẢNG TẬP TIN NGUỒN
        tbl_lbl_frame = tk.Frame(content, bg="#F8FAFC")
        tbl_lbl_frame.pack(fill="x", pady=(0, 4))
        tk.Label(
            tbl_lbl_frame,
            text="📋 CHI TIẾT TỪNG TẬP TIN NGUỒN VÀ KẾT QUẢ ĐỐI CHIẾU CHÉO:",
            font=("Segoe UI", 10, "bold"),
            fg="#0F172A",
            bg="#F8FAFC"
        ).pack(side="left")

        # Treeview
        tree_frame = tk.Frame(content, bg="#FFFFFF", bd=1, relief="solid")
        tree_frame.pack(fill="both", expand=True, pady=(0, 10))

        v_scroll = ttk.Scrollbar(tree_frame, orient="vertical")
        v_scroll.pack(side="right", fill="y")

        cols = ("stt", "fname", "total", "new", "matched", "contrib", "status")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", yscrollcommand=v_scroll.set, height=7)
        v_scroll.config(command=self.tree.yview)
        self.tree.pack(fill="both", expand=True)

        self.tree.heading("stt", text="STT")
        self.tree.heading("fname", text="Tên tập tin nguồn QLAHS")
        self.tree.heading("total", text="Tổng dòng nạp")
        self.tree.heading("new", text="Bản ghi mới")
        self.tree.heading("matched", text="Khớp nối bù đắp")
        self.tree.heading("contrib", text="Tỷ lệ đóng góp")
        self.tree.heading("status", text="Trạng thái xử lý")

        self.tree.column("stt", width=45, anchor="center")
        self.tree.column("fname", width=320, anchor="w")
        self.tree.column("total", width=100, anchor="center")
        self.tree.column("new", width=100, anchor="center")
        self.tree.column("matched", width=110, anchor="center")
        self.tree.column("contrib", width=105, anchor="center")
        self.tree.column("status", width=130, anchor="center")

        self.tree.tag_configure("odd", background="#F8FAFC")
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.tag_configure("summary", background="#FEF3C7", font=("Segoe UI", 9, "bold"))

        for idx, s in enumerate(self.file_stats, 1):
            fn = s.get("fname", "")
            tot = s.get("total", 0)
            nw = s.get("new", 0)
            mt = s.get("matched", 0)
            pct = (nw / total_merged * 100) if total_merged > 0 else 0.0
            tag = "even" if idx % 2 == 0 else "odd"
            self.tree.insert("", "end", values=(
                idx, fn, f"{tot:,}", f"{nw:,}", f"{mt:,}", f"{pct:.1f}%", "✔ Đã đối chiếu & bù đắp"
            ), tags=(tag,))

        # Footer tổng kết
        self.tree.insert("", "end", values=(
            "Σ", f"TỔNG CỘNG CHUNG ({len(self.file_stats)} TẬP TIN)", f"{total_input_rows:,}", f"{total_merged:,}", f"{match_count:,}", "100.0%", "✔ Hoàn tất 100%"
        ), tags=("summary",))

        # NOTICE BOX
        notice_frame = tk.Frame(content, bg="#ECFDF5", highlightthickness=1, highlightbackground="#A7F3D0", padx=12, pady=8)
        notice_frame.pack(fill="x", pady=(0, 4))

        tk.Label(
            notice_frame,
            text="★ KẾT QUẢ CHUẨN HÓA DỮ LIỆU ĐÃ THỰC HIỆN TỰ ĐỘNG:",
            font=("Segoe UI", 9, "bold"),
            fg="#047857",
            bg="#ECFDF5"
        ).pack(anchor="w")

        if self.mode == "CASE_ENRICHED":
            notes = [
                "• Đã tự động đối chiếu và liên thông dữ liệu giữa Sổ quản lý vụ án và Danh sách bị can QLAHS.",
                "• Bổ sung chính xác danh sách chi tiết bị can, số lượng bị can và bị can đầu vụ vào từng vụ án tương ứng.",
                "• Bị can mang mã cũ hoặc vụ án ngoài danh sách được gán 'Xác minh sau' và xuất sang Sheet riêng để đối soát tiếp từ PM cũ."
            ]
        else:
            notes = [
                "• Đã phân tách độc lập các cột nghiệp vụ: Lãnh đạo Viện, Lãnh đạo Phòng, Kiểm sát viên, Cán bộ thụ lý; xóa sạch tiền tố PVT, Đ/c...",
                "• Toàn bộ ngày tháng đã chuẩn hóa định dạng DD/MM/YYYY; tự động tính toán số ngày còn lại và cảnh báo quá hạn thời hạn điều tra.",
                "• Đã bù đắp chéo dữ liệu còn thiếu giữa các tệp tin để tạo ra bộ dữ liệu sạch, hoàn chỉnh và có giá trị sử dụng cao nhất."
            ]
        for note in notes:
            tk.Label(notice_frame, text=note, font=("Segoe UI", 8), fg="#065F46", bg="#ECFDF5").pack(anchor="w", padx=(10, 0))

        # 3. ACTION BUTTON BAR (BOTTOM)
        act_bar = tk.Frame(inner_frame, bg="#07172C", padx=16, pady=10)
        act_bar.pack(fill="x", side="bottom")

        btn_export_text = "📥 Xuất File Excel Liên Thông 6 Sheet (.xlsx)" if self.mode == "CASE_ENRICHED" else "📥 Xuất File Excel Đầy Đủ & Pivot (.xlsx)"
        btn_export = tk.Button(
            act_bar,
            text=btn_export_text,
            font=("Segoe UI", 10, "bold"),
            bg="#15803D",
            fg="#FFFFFF",
            activebackground="#166534",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=14,
            pady=6,
            command=self._on_export_click
        )
        btn_export.pack(side="left", padx=(0, 8))

        btn_table = tk.Button(
            act_bar,
            text="📋 Xem Trên Bảng Dữ Liệu",
            font=("Segoe UI", 10, "bold"),
            bg="#1D4ED8",
            fg="#FFFFFF",
            activebackground="#1E40AF",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=14,
            pady=6,
            command=self._on_view_table_click
        )
        btn_table.pack(side="left", padx=(0, 8))

        btn_pivot = tk.Button(
            act_bar,
            text="📈 Xem Bảng Ma Trận Pivot Table",
            font=("Segoe UI", 10, "bold"),
            bg="#D97706",
            fg="#FFFFFF",
            activebackground="#B45309",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=14,
            pady=6,
            command=self._on_view_pivot_click
        )
        btn_pivot.pack(side="left", padx=(0, 8))

        btn_close = tk.Button(
            act_bar,
            text="❌ Đóng Dashboard",
            font=("Segoe UI", 10),
            bg="#475569",
            fg="#FFFFFF",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=14,
            pady=6,
            command=self.destroy
        )
        btn_close.pack(side="right")

        tk.Label(
            self,
            text="⚡ Phát triển bởi: Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM",
            font=("Segoe UI", 8, "italic"),
            fg="#94A3B8",
            bg="#0B2545"
        ).pack(side="bottom", pady=(2, 6))

    def _on_export_click(self):
        if self.on_export_cb:
            self.on_export_cb()

    def _on_view_table_click(self):
        if self.on_view_table_cb:
            self.on_view_table_cb()
        self.destroy()

    def _on_view_pivot_click(self):
        if self.on_view_pivot_cb:
            self.on_view_pivot_cb()
        self.destroy()


# ==============================================================================
# HÀM VẼ BIỂU ĐỒ TIẾN ĐỘ TRỰC QUAN (VISUAL PROGRESS & DISTRIBUTION CANVAS)
# ==============================================================================

def draw_visual_distribution_chart(canvas, width, height, segments):
    """
    Vẽ thanh phân bổ tỷ lệ trực quan (Stacked Horizontal Distribution Bar)
    segments: danh sách các tuple (nhãn, số_lượng, mã_màu)
    """
    try:
        canvas.delete("all")
        total = sum(c for _, c, _ in segments)
        if total <= 0:
            canvas.create_text(width // 2, height // 2, text="Chưa có dữ liệu thống kê tiến độ", fill="#64748B", font=("Segoe UI", 9, "italic"))
            return

        pad_x = 8
        bar_y1 = 6
        bar_y2 = 22
        usable_w = max(10, width - (2 * pad_x))

        cur_x = pad_x
        for lbl, count, color in segments:
            if count <= 0:
                continue
            seg_w = max(3, int((count / total) * usable_w))
            canvas.create_rectangle(cur_x, bar_y1, cur_x + seg_w, bar_y2, fill=color, outline="#FFFFFF", width=1)
            cur_x += seg_w

        # Vẽ Chú thích (Legend)
        leg_x = pad_x
        leg_y = bar_y2 + 8
        for lbl, count, color in segments:
            pct = (count / total * 100) if total else 0.0
            txt = f"{lbl}: {count:,} ({pct:.1f}%)"
            canvas.create_oval(leg_x, leg_y + 2, leg_x + 9, leg_y + 11, fill=color, outline="")
            t_id = canvas.create_text(leg_x + 13, leg_y + 6, text=txt, anchor="w", font=("Segoe UI", 8), fill="#1E293B")
            bbox = canvas.bbox(t_id)
            leg_x = (bbox[2] + 16) if bbox else (leg_x + 110)
    except Exception:
        pass


# ==============================================================================
# BÁO CÁO TRÍCH YẾU NGHIỆP VỤ (EXECUTIVE BRIEF GENERATOR)
# ==============================================================================

class SettingsDialog(tk.Toplevel):
    """
    Cửa sổ Cài đặt cấu hình tùy biến:
    - Tên cơ quan chủ quản
    - Chức danh tác giả
    - Ngưỡng cảnh báo thời hiệu (30, 60, 90 ngày)
    - Danh mục từ điển viết tắt đơn vị (Custom Aliases)
    """
    def __init__(self, parent, config=None, on_save_cb=None):
        super().__init__(parent)
        self.parent = parent
        self.config = dict(config or CURRENT_CONFIG)
        self.on_save_cb = on_save_cb

        self.title("⚙️ CÀI ĐẶT QUY TẮC CHUẨN HÓA & NGƯỠNG CẢNH BÁO QLAHS")
        self.geometry("780x560")
        self.minsize(700, 500)
        self.transient(parent)
        self.configure(bg="#FFFDF7")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self._build_ui()
        self.grab_set()
        self.focus_set()

    def _build_ui(self):
        # Header (Red-Gold theme)
        header = tk.Frame(self, bg="#8B0000", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(header, text="⚙️ CÀI ĐẶT HỆ THỐNG & TÙY BIẾN QUY TẮC NGHIỆP VỤ", font=("Segoe UI", 12, "bold"), fg="#FEF08A", bg="#8B0000").pack(anchor="w")
        tk.Label(header, text="Tùy chỉnh tên cơ quan, ngưỡng cảnh báo thời hiệu và danh mục viết tắt đơn vị linh hoạt theo từng địa phương.", font=("Segoe UI", 8, "italic"), fg="#FDE68A", bg="#8B0000").pack(anchor="w")
        tk.Frame(self, bg="#F59E0B", height=3).pack(fill=tk.X)

        # Notebook Tabs
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)

        # Tab 1: Cơ quan & Tác giả
        tab1 = tk.Frame(nb, bg="#FFFFFF", padx=16, pady=16)
        nb.add(tab1, text="🏢 Cơ Quan & Tác Giả")

        tk.Label(tab1, text="Tên Cơ quan chủ quản (Xuất hiện trên tiêu đề & báo cáo):", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#1E293B").pack(anchor="w", pady=(0, 4))
        self.ent_agency = ttk.Entry(tab1, font=("Segoe UI", 10), width=65)
        self.ent_agency.insert(0, self.config.get("agency_name", DEFAULT_APP_CONFIG["agency_name"]))
        self.ent_agency.pack(anchor="w", pady=(0, 16))

        tk.Label(tab1, text="Thông tin tác giả / Chức danh người lập báo cáo:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#1E293B").pack(anchor="w", pady=(0, 4))
        self.ent_author = ttk.Entry(tab1, font=("Segoe UI", 10), width=65)
        self.ent_author.insert(0, self.config.get("author_title", DEFAULT_APP_CONFIG["author_title"]))
        self.ent_author.pack(anchor="w", pady=(0, 12))

        self.var_require_select = tk.BooleanVar(
            value=bool(self.config.get("require_selection_after_load", True))
        )
        tk.Checkbutton(
            tab1,
            text="⏸️ Chờ chọn Danh sách & Mẫu hình ảnh sau khi nạp dữ liệu (không tự xử lý xuất ngay)",
            variable=self.var_require_select,
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#0F172A",
            activebackground="#FFFFFF",
        ).pack(anchor="w", pady=(0, 10))

        info_box = tk.Frame(tab1, bg="#EFF6FF", padx=12, pady=10, relief=tk.SOLID, bd=1)
        info_box.pack(fill=tk.X, pady=(10, 0))
        tk.Label(info_box, text="💡 Ghi chú:", font=("Segoe UI", 9, "bold"), fg="#1D4ED8", bg="#EFF6FF").pack(anchor="w")
        tk.Label(info_box, text="Các thông tin này sẽ được tự động điền vào tiêu đề phần mềm, các bảng báo cáo Word/Text và tiêu đề các file Excel xuất ra.", font=("Segoe UI", 8), fg="#1E40AF", bg="#EFF6FF").pack(anchor="w")

        # Tab 2: Ngưỡng cảnh báo thời hiệu
        tab2 = tk.Frame(nb, bg="#FFFFFF", padx=16, pady=16)
        nb.add(tab2, text="⚠️ Ngưỡng Cảnh Báo Thời Hiệu")

        th = self.config.get("warning_thresholds", DEFAULT_APP_CONFIG["warning_thresholds"])
        tk.Label(tab2, text="THIẾT LẬP MỐC ĐẾM NGƯỢC THỜI HẠN & THỜI HIỆU TRUY CỨU TNHS:", font=("Segoe UI", 10, "bold"), bg="#FFFFFF", fg="#1E293B").pack(anchor="w", pady=(0, 12))

        # Urgent (Red)
        f_u = tk.Frame(tab2, bg="#FFFFFF")
        f_u.pack(anchor="w", pady=6)
        tk.Label(f_u, text="🔴 Mức KHẨN CẤP / CẤP BÁCH (Đỏ): Thời hạn còn ≤", font=("Segoe UI", 9, "bold"), fg="#991B1B", bg="#FFFFFF").pack(side=tk.LEFT)
        self.sp_urgent = ttk.Spinbox(f_u, from_=1, to=365, width=6, font=("Segoe UI", 9, "bold"))
        self.sp_urgent.set(th.get("urgent_days", 30))
        self.sp_urgent.pack(side=tk.LEFT, padx=6)
        tk.Label(f_u, text="ngày", font=("Segoe UI", 9), bg="#FFFFFF").pack(side=tk.LEFT)

        # Very Urgent (Orange)
        f_vu = tk.Frame(tab2, bg="#FFFFFF")
        f_vu.pack(anchor="w", pady=6)
        tk.Label(f_vu, text="🟠 Mức RẤT GẤP (Cam): Thời hạn còn ≤", font=("Segoe UI", 9, "bold"), fg="#C2410C", bg="#FFFFFF").pack(side=tk.LEFT)
        self.sp_vurgent = ttk.Spinbox(f_vu, from_=1, to=365, width=6, font=("Segoe UI", 9, "bold"))
        self.sp_vurgent.set(th.get("very_urgent_days", 60))
        self.sp_vurgent.pack(side=tk.LEFT, padx=6)
        tk.Label(f_vu, text="ngày", font=("Segoe UI", 9), bg="#FFFFFF").pack(side=tk.LEFT)

        # Warning (Yellow)
        f_w = tk.Frame(tab2, bg="#FFFFFF")
        f_w.pack(anchor="w", pady=6)
        tk.Label(f_w, text="🟡 Mức SẮP ĐẾN HẠN (Vàng): Thời hạn còn ≤", font=("Segoe UI", 9, "bold"), fg="#B45309", bg="#FFFFFF").pack(side=tk.LEFT)
        self.sp_warning = ttk.Spinbox(f_w, from_=1, to=365, width=6, font=("Segoe UI", 9, "bold"))
        self.sp_warning.set(th.get("warning_days", 90))
        self.sp_warning.pack(side=tk.LEFT, padx=6)
        tk.Label(f_w, text="ngày (Trên mốc này là 🟢 Bình thường)", font=("Segoe UI", 9), bg="#FFFFFF").pack(side=tk.LEFT)

        # Tab 3: Danh mục viết tắt đơn vị
        tab3 = tk.Frame(nb, bg="#FFFFFF", padx=12, pady=12)
        nb.add(tab3, text="🏷️ Viết Tắt Đơn Vị (Aliases)")

        tk.Label(tab3, text="DANH MỤC QUY TẮC NHẬN DIỆN VIẾT TẮT ĐƠN VỊ:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#1E293B").pack(anchor="w", pady=(0, 6))

        tree_frame = tk.Frame(tab3, bg="#FFFFFF")
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.tree_alias = ttk.Treeview(tree_frame, columns=("alias", "target"), show="headings", height=8)
        self.tree_alias.heading("alias", text="Từ khóa viết tắt (Ví dụ: P2, KV4)")
        self.tree_alias.heading("target", text="Tên đơn vị chuẩn hóa thay thế (Ví dụ: Phòng 2 - VKSND TP.HCM)")
        self.tree_alias.column("alias", width=220, anchor=tk.CENTER)
        self.tree_alias.column("target", width=460, anchor=tk.W)

        sb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree_alias.yview)
        self.tree_alias.configure(yscrollcommand=sb.set)
        self.tree_alias.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        curr_aliases = self.config.get("unit_aliases", DEFAULT_APP_CONFIG["unit_aliases"])
        for a_k, a_v in curr_aliases.items():
            self.tree_alias.insert("", "end", values=(a_k, a_v))

        btn_box = tk.Frame(tab3, bg="#FFFFFF", pady=6)
        btn_box.pack(fill=tk.X)

        tk.Button(btn_box, text="➕ Thêm Từ Khóa", font=("Segoe UI", 8, "bold"), bg="#0284C7", fg="white", padx=10, pady=3, command=self._on_add_alias).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_box, text="🗑️ Xóa Đã Chọn", font=("Segoe UI", 8), bg="#EF4444", fg="white", padx=10, pady=3, command=self._on_del_alias).pack(side=tk.LEFT)

        # Footer Buttons
        footer = tk.Frame(self, bg="#450A0A", padx=16, pady=10)
        footer.pack(fill=tk.X, side=tk.BOTTOM)

        btn_save = tk.Button(footer, text="💾 Lưu Cài Đặt (Áp dụng ngay)", font=("Segoe UI", 9, "bold"), bg="#15803D", fg="white", padx=16, pady=6, cursor="hand2", command=self._on_save)
        btn_save.pack(side=tk.LEFT, padx=(0, 8))

        btn_reset = tk.Button(footer, text="🔄 Khôi Phục Mặc Định", font=("Segoe UI", 9), bg="#475569", fg="white", padx=12, pady=6, cursor="hand2", command=self._on_reset)
        btn_reset.pack(side=tk.LEFT, padx=(0, 8))

        btn_close = tk.Button(footer, text="Đóng", font=("Segoe UI", 9), bg="#334155", fg="white", padx=14, pady=6, cursor="hand2", command=self.destroy)
        btn_close.pack(side=tk.RIGHT)

    def _on_add_alias(self):
        dlg = tk.Toplevel(self)
        dlg.title("Thêm Quy Tắc Viết Tắt")
        dlg.geometry("450x180")
        dlg.resizable(False, False)
        dlg.configure(bg="#F8FAFC")
        dlg.transient(self)

        tk.Label(dlg, text="Từ khóa viết tắt (Ví dụ: P2, KV4, P10):", font=("Segoe UI", 9, "bold"), bg="#F8FAFC").pack(anchor="w", padx=14, pady=(12, 2))
        ent_k = ttk.Entry(dlg, width=45)
        ent_k.pack(anchor="w", padx=14, pady=(0, 8))

        tk.Label(dlg, text="Tên đơn vị chuẩn hóa đầy đủ:", font=("Segoe UI", 9, "bold"), bg="#F8FAFC").pack(anchor="w", padx=14, pady=(2, 2))
        ent_v = ttk.Entry(dlg, width=45)
        ent_v.pack(anchor="w", padx=14, pady=(0, 10))

        def _do_add():
            k = ent_k.get().strip()
            v = ent_v.get().strip()
            if not k or not v:
                messagebox.showwarning("Thiếu dữ liệu", "Vui lòng nhập đầy đủ từ khóa và tên đơn vị.", parent=dlg)
                return
            self.tree_alias.insert("", "end", values=(k, v))
            dlg.destroy()

        btn_f = tk.Frame(dlg, bg="#F8FAFC")
        btn_f.pack(fill=tk.X, padx=14)
        tk.Button(btn_f, text="Lưu Quy Tắc", font=("Segoe UI", 9, "bold"), bg="#15803D", fg="white", padx=10, pady=4, command=_do_add).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_f, text="Hủy", font=("Segoe UI", 9), bg="#64748B", fg="white", padx=10, pady=4, command=dlg.destroy).pack(side=tk.LEFT)

    def _on_del_alias(self):
        sel = self.tree_alias.selection()
        if not sel:
            messagebox.showinfo("Chọn dòng", "Vui lòng chọn dòng quy tắc cần xóa.", parent=self)
            return
        for s in sel:
            self.tree_alias.delete(s)

    def _on_reset(self):
        if messagebox.askyesno("Khôi phục mặc định", "Anh có chắc chắn muốn khôi phục lại toàn bộ cài đặt gốc ban đầu?", parent=self):
            self.ent_agency.delete(0, tk.END)
            self.ent_agency.insert(0, DEFAULT_APP_CONFIG["agency_name"])
            self.ent_author.delete(0, tk.END)
            self.ent_author.insert(0, DEFAULT_APP_CONFIG["author_title"])
            self.sp_urgent.set(30)
            self.sp_vurgent.set(60)
            self.sp_warning.set(90)
            if hasattr(self, "var_require_select"):
                self.var_require_select.set(bool(DEFAULT_APP_CONFIG.get("require_selection_after_load", True)))
            for item in self.tree_alias.get_children():
                self.tree_alias.delete(item)
            for k, v in DEFAULT_APP_CONFIG["unit_aliases"].items():
                self.tree_alias.insert("", "end", values=(k, v))

    def _on_save(self):
        try:
            urg = int(self.sp_urgent.get().strip() or 30)
            vurg = int(self.sp_vurgent.get().strip() or 60)
            war = int(self.sp_warning.get().strip() or 90)
        except ValueError:
            messagebox.showerror("Lỗi dữ liệu", "Ngưỡng ngày cảnh báo phải là số nguyên dương.", parent=self)
            return

        aliases = {}
        for item in self.tree_alias.get_children():
            vals = self.tree_alias.item(item, "values")
            if vals and len(vals) >= 2:
                aliases[str(vals[0]).strip()] = str(vals[1]).strip()

        new_cfg = {
            "agency_name": self.ent_agency.get().strip() or DEFAULT_APP_CONFIG["agency_name"],
            "author_title": self.ent_author.get().strip() or DEFAULT_APP_CONFIG["author_title"],
            "warning_thresholds": {
                "urgent_days": urg,
                "very_urgent_days": vurg,
                "warning_days": war
            },
            "unit_aliases": aliases,
            "require_selection_after_load": bool(self.var_require_select.get()) if hasattr(self, "var_require_select") else True,
        }

        if save_app_config(new_cfg):
            update_current_config(new_cfg)
            if self.on_save_cb:
                self.on_save_cb(new_cfg)
            messagebox.showinfo("Thành công", "Đã lưu cài đặt cấu hình thành công!\nCác quy tắc mới đã được áp dụng ngay lập tức.", parent=self)
            self.destroy()
        else:
            messagebox.showerror("Lỗi", "Không thể lưu tệp cấu hình config_qlahs.json.", parent=self)



class ReportSummaryDialog(tk.Toplevel):
    """
    Cửa sổ Báo cáo trích yếu số liệu nghiệp vụ:
    - Hiển thị văn bản trích yếu chuẩn phong cách ngành Kiểm sát
    - 1-Click Copy toàn bộ nội dung vào Clipboard
    - Lưu tệp văn bản Word (.doc) hoặc Text (.txt)
    """
    def __init__(self, parent, records, data_format="CASE", config=None):
        super().__init__(parent)
        self.parent = parent
        self.records = records or []
        self.data_format = data_format
        self.config = config or CURRENT_CONFIG

        self.title("📝 BÁO CÁO TRÍCH YẾU TỔNG HỢP NGHIỆP VỤ & THỜI HIỆU TRUY CỨU TNHS")
        self.geometry("920x680")
        self.minsize(800, 550)
        self.transient(parent)
        self.configure(bg="#FFFDF7")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self._build_ui()
        self.grab_set()
        self.focus_set()

    def _build_ui(self):
        # Header
        header = tk.Frame(self, bg="#07172C", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(header, text="📝 BÁO CÁO TRÍCH YẾU NGHIỆP VỤ & TIẾN ĐỘ THỜI HIỆU TRUY CỨU TNHS", font=("Segoe UI", 12, "bold"), fg="#FBBF24", bg="#07172C").pack(anchor="w")
        tk.Label(header, text="Đoạn văn bản trích yếu số liệu chuẩn hóa, sẵn sàng sao chép nhanh (Ctrl+C) hoặc xuất tệp gửi Lãnh đạo Viện / Lãnh đạo Phòng.", font=("Segoe UI", 8, "italic"), fg="#93C5FD", bg="#07172C").pack(anchor="w")

        # Toolbar
        tb = tk.Frame(self, bg="#FFFFFF", padx=14, pady=8, relief=tk.RIDGE, bd=1)
        tb.pack(fill=tk.X, padx=12, pady=(8, 4))

        btn_copy = tk.Button(tb, text="📋 Sao Chép Toàn Bộ Trích Yếu (Copy)", font=("Segoe UI", 9, "bold"), bg="#0284C7", fg="white", padx=14, pady=5, cursor="hand2", command=self._on_copy)
        btn_copy.pack(side=tk.LEFT, padx=(0, 8))

        btn_txt = tk.Button(tb, text="💾 Lưu File Text (.txt)", font=("Segoe UI", 9), bg="#15803D", fg="white", padx=12, pady=5, cursor="hand2", command=self._on_save_txt)
        btn_txt.pack(side=tk.LEFT, padx=(0, 8))

        btn_doc = tk.Button(tb, text="📄 Lưu File Word (.doc)", font=("Segoe UI", 9), bg="#4338CA", fg="white", padx=12, pady=5, cursor="hand2", command=self._on_save_doc)
        btn_doc.pack(side=tk.LEFT, padx=(0, 8))

        self.lbl_copy_toast = tk.Label(tb, text="", font=("Segoe UI", 9, "bold"), fg="#16A34A", bg="#FFFFFF")
        self.lbl_copy_toast.pack(side=tk.LEFT, padx=10)

        # Main Text Widget
        text_frame = tk.Frame(self, bg="#F8FAFC", padx=12, pady=4)
        text_frame.pack(fill=tk.BOTH, expand=True)

        self.txt_content = scrolledtext.ScrolledText(text_frame, font=("Segoe UI", 10), bg="#FFFFFF", fg="#0F172A", wrap=tk.WORD, relief=tk.SOLID, bd=1, padx=12, pady=12)
        self.txt_content.pack(fill=tk.BOTH, expand=True)

        report_text = generate_executive_brief_text(self.records, self.data_format, self.config)
        self.txt_content.insert(tk.END, report_text)

        # Footer
        footer = tk.Frame(self, bg="#07172C", padx=16, pady=8)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        tk.Label(footer, text="⚡ Phát triển bởi: Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM", font=("Segoe UI", 8, "italic"), fg="#94A3B8", bg="#07172C").pack(side=tk.LEFT)
        tk.Button(footer, text="Đóng", font=("Segoe UI", 9), bg="#475569", fg="white", padx=14, pady=4, cursor="hand2", command=self.destroy).pack(side=tk.RIGHT)

    def _on_copy(self):
        text = self.txt_content.get("1.0", tk.END).strip()
        self.clipboard_clear()
        self.clipboard_append(text)
        self.lbl_copy_toast.config(text="✔ Đã sao chép vào bộ nhớ đệm (Clipboard)!")
        self.after(3500, lambda: self.lbl_copy_toast.config(text=""))

    def _on_save_txt(self):
        f = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Trích Yếu",
            defaultextension=".txt",
            filetypes=[("Text File", "*.txt"), ("All Files", "*.*")],
            initialfile=f"Trich_Yeu_Bao_Cao_QLAHS_{datetime.now().strftime('%d%m%Y_%Hh%M')}.txt"
        )
        if f:
            try:
                with open(f, "w", encoding="utf-8") as fp:
                    fp.write(self.txt_content.get("1.0", tk.END))
                messagebox.showinfo("Thành công", f"Đã lưu tệp báo cáo trích yếu tại:\n{f}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể lưu tệp: {e}", parent=self)

    def _on_save_doc(self):
        f = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Trích Yếu Word",
            defaultextension=".doc",
            filetypes=[("Word Document", "*.doc"), ("All Files", "*.*")],
            initialfile=f"Trich_Yeu_Bao_Cao_QLAHS_{datetime.now().strftime('%d%m%Y_%Hh%M')}.doc"
        )
        if f:
            try:
                body = self.txt_content.get("1.0", tk.END).replace("\n", "<br/>\n")
                doc_html = f"""<html>
<head><meta charset="utf-8"><title>Trích yếu Báo cáo</title>
<style>body {{ font-family: 'Times New Roman', serif; font-size: 13pt; line-height: 1.4; margin: 2cm; }}</style>
</head>
<body>{body}</body></html>"""
                with open(f, "w", encoding="utf-8") as fp:
                    fp.write(doc_html)
                messagebox.showinfo("Thành công", f"Đã lưu tệp văn bản Word tại:\n{f}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể lưu tệp: {e}", parent=self)



class DiffAnalysisDialog(tk.Toplevel):
    """
    Cửa sổ Phân tích so sánh biến động giữa 2 kỳ báo cáo QLAHS:
    - Cho phép chọn File Kỳ Trước và File Kỳ Này
    - Tự động so khớp theo Mã vụ án/tin báo và Số QĐ/Số thụ lý
    - Phân tích 4 nhóm: Mới thụ lý, Đã giải quyết, Chuyển cấp khẩn cấp, Tiếp tục tồn đọng
    - Bảng trực quan + Xuất Excel phân tích đa Sheet có biểu đồ BarChart
    """
    def __init__(self, parent, current_records=None, current_format="CASE"):
        super().__init__(parent)
        self.parent = parent
        self.current_records = current_records or []
        self.current_format = current_format

        self.records_old = []
        self.records_new = list(self.current_records)
        self.name_old = ""
        self.name_new = "Dữ liệu hiện tại trên màn hình" if self.current_records else ""
        self.diff_res = None

        self.title("🔄 SO SÁNH BIẾN ĐỘNG DỮ LIỆU GIỮA 2 KỲ BÁO CÁO QLAHS")
        self.geometry("1100x720")
        self.minsize(950, 600)
        self.transient(parent)
        self.configure(bg="#FFFDF7")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self._build_ui()
        self.grab_set()
        self.focus_set()

    def _build_ui(self):
        # 1. Header Banner
        header = tk.Frame(self, bg="#07172C", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(header, text="🏛️  VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH", font=("Segoe UI", 9, "bold"), fg="#FBBF24", bg="#07172C").pack(anchor="w")
        tk.Label(header, text="🔄 PHÂN TÍCH SO SÁNH BIẾN ĐỘNG DỮ LIỆU GIỮA 2 KỲ BÁO CÁO QLAHS", font=("Segoe UI", 13, "bold"), fg="#FFFFFF", bg="#07172C").pack(anchor="w", pady=(2, 0))

        # 2. File Selection Bar
        sel_box = tk.Frame(self, bg="#FFFFFF", padx=16, pady=12, relief=tk.RIDGE, bd=1)
        sel_box.pack(fill=tk.X, padx=12, pady=(8, 4))

        # Row 1: File Kỳ 1 (Cũ)
        r1 = tk.Frame(sel_box, bg="#FFFFFF")
        r1.pack(fill=tk.X, pady=(0, 6))
        tk.Button(r1, text="📂 1. Chọn File Kỳ Trước (Cũ)", font=("Segoe UI", 9, "bold"), bg="#1D4ED8", fg="white", padx=12, pady=4, cursor="hand2", command=self._on_choose_old).pack(side=tk.LEFT, padx=(0, 10))
        self.lbl_old = tk.Label(r1, text="Chưa chọn tệp dữ liệu kỳ trước...", font=("Segoe UI", 9, "italic"), fg="#64748B", bg="#FFFFFF")
        self.lbl_old.pack(side=tk.LEFT)

        # Row 2: File Kỳ 2 (Mới)
        r2 = tk.Frame(sel_box, bg="#FFFFFF")
        r2.pack(fill=tk.X, pady=(0, 8))
        tk.Button(r2, text="📂 2. Chọn File Kỳ Này (Mới)", font=("Segoe UI", 9, "bold"), bg="#0D9488", fg="white", padx=12, pady=4, cursor="hand2", command=self._on_choose_new).pack(side=tk.LEFT, padx=(0, 10))
        txt_new = f"{self.name_new} ({len(self.records_new):,} hồ sơ)" if self.records_new else "Chưa chọn tệp dữ liệu kỳ này..."
        self.lbl_new = tk.Label(r2, text=txt_new, font=("Segoe UI", 9, "bold" if self.records_new else "italic"), fg="#047857" if self.records_new else "#64748B", bg="#FFFFFF")
        self.lbl_new.pack(side=tk.LEFT)

        # Row 3: Nút Chạy đối chiếu
        r3 = tk.Frame(sel_box, bg="#FFFFFF")
        r3.pack(fill=tk.X)
        btn_run = tk.Button(r3, text="⚡ TIẾN HÀNH PHÂN TÍCH SO SÁNH BIẾN ĐỘNG", font=("Segoe UI", 10, "bold"), bg="#7C3AED", fg="white", activebackground="#6D28D9", activeforeground="white", padx=16, pady=6, cursor="hand2", command=self._on_run_diff)
        btn_run.pack(side=tk.LEFT, padx=(0, 10))
        self.lbl_diff_status = tk.Label(r3, text="Sẵn sàng nạp 2 tệp để so sánh biến động.", font=("Segoe UI", 9, "italic"), fg="#64748B", bg="#FFFFFF")
        self.lbl_diff_status.pack(side=tk.LEFT)

        # 3. KPI Cards Frame
        self.kpi_frame = tk.Frame(self, bg="#F8FAFC", padx=12, pady=4)
        self.kpi_frame.pack(fill=tk.X)

        self.kpi_labels = {}
        cards_cfg = [
            ("added", "✨ MỚI THỤ LÝ TRONG KỲ", "0", "Phát sinh mới", "#047857", "#ECFDF5", "#A7F3D0"),
            ("resolved", "✅ ĐÃ GIẢI QUYẾT XONG", "0", "Đạt kết quả trong kỳ", "#1D4ED8", "#EFF6FF", "#BFDBFE"),
            ("worsened", "⚠️ NGUY CƠ THỜI HIỆU MỚI", "0", "Chuyển cấp khẩn cấp", "#B91C1C", "#FEF2F2", "#FECACA"),
            ("continued", "⏸ TỒN ĐỌNG TIẾP TỤC", "0", "Đang tiếp tục thụ lý", "#475569", "#F8FAFC", "#E2E8F0"),
        ]

        for idx, (cid, title, val, sub, fg_c, bg_c, bd_c) in enumerate(cards_cfg):
            card = tk.Frame(self.kpi_frame, bg=bg_c, highlightthickness=1, highlightbackground=bd_c, padx=10, pady=6)
            card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4)
            tk.Label(card, text=title, font=("Segoe UI", 8, "bold"), fg=fg_c, bg=bg_c).pack(anchor="w")
            lbl_v = tk.Label(card, text=val, font=("Segoe UI", 16, "bold"), fg=fg_c, bg=bg_c)
            lbl_v.pack(anchor="w")
            tk.Label(card, text=sub, font=("Segoe UI", 7, "italic"), fg="#64748B", bg=bg_c).pack(anchor="w")
            self.kpi_labels[cid] = lbl_v

        # 4. Canvas Thanh Biểu đồ trực quan
        self.chart_canvas = tk.Canvas(self, bg="#FFFFFF", height=38, highlightthickness=1, highlightbackground="#CBD5E1")
        self.chart_canvas.pack(fill=tk.X, padx=16, pady=(4, 6))

        # 5. Notebook Tabs hiển thị chi tiết
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)

        self.tree_added = self._create_tab_tree("tab_added", "🟢 Mới Thụ Lý (0)")
        self.tree_resolved = self._create_tab_tree("tab_resolved", "🔵 Đã Giải Quyết Xong (0)")
        self.tree_worsened = self._create_tab_tree("tab_worsened", "🔴 Chuyển Cấp Khẩn Cấp (0)")
        self.tree_continued = self._create_tab_tree("tab_continued", "⚪ Tồn Đọng Tiếp Tục (0)")

        # 6. Action Bar (Bottom)
        act_bar = tk.Frame(self, bg="#07172C", padx=16, pady=8)
        act_bar.pack(fill=tk.X, side=tk.BOTTOM)

        self.btn_export_diff = tk.Button(act_bar, text="📥 Xuất Báo Cáo Biến Động Ra Excel (.xlsx)", font=("Segoe UI", 9, "bold"), bg="#15803D", fg="white", padx=14, pady=5, cursor="hand2", command=self._on_export_diff)
        self.btn_export_diff.pack(side=tk.LEFT, padx=(0, 8))

        btn_brief = tk.Button(act_bar, text="📝 Trích Yếu Số Liệu", font=("Segoe UI", 9), bg="#0284C7", fg="white", padx=12, pady=5, cursor="hand2", command=self._on_show_brief)
        btn_brief.pack(side=tk.LEFT, padx=(0, 8))

        btn_close = tk.Button(act_bar, text="Đóng", font=("Segoe UI", 9), bg="#475569", fg="white", padx=14, pady=5, cursor="hand2", command=self.destroy)
        btn_close.pack(side=tk.RIGHT)

    def _create_tab_tree(self, tab_id, tab_title):
        tab_frame = tk.Frame(self.nb, bg="#FFFFFF")
        self.nb.add(tab_frame, text=tab_title)

        cols = ("stt", "code", "title", "unit", "ksv", "due", "status")
        tree = ttk.Treeview(tab_frame, columns=cols, show="headings")
        tree.heading("stt", text="STT")
        tree.heading("code", text="Mã số hồ sơ")
        tree.heading("title", text="Tên vụ án / Nội dung tin báo")
        tree.heading("unit", text="Đơn vị VKS thụ lý")
        tree.heading("ksv", text="Kiểm sát viên")
        tree.heading("due", text="Hạn / Thời hiệu")
        tree.heading("status", text="Trạng thái / Đánh giá")

        tree.column("stt", width=45, anchor=tk.CENTER)
        tree.column("code", width=140, anchor=tk.CENTER)
        tree.column("title", width=340, anchor=tk.W)
        tree.column("unit", width=180, anchor=tk.W)
        tree.column("ksv", width=140, anchor=tk.W)
        tree.column("due", width=110, anchor=tk.CENTER)
        tree.column("status", width=160, anchor=tk.W)

        tree.tag_configure("odd", background="#F8FAFC")
        tree.tag_configure("even", background="#FFFFFF")

        sb = ttk.Scrollbar(tab_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        return tree

    def _load_period_file(self, is_old: bool):
        """Nạp file Excel kỳ trước hoặc kỳ này trên luồng nền bằng load_excel_and_parse."""
        title = "Chọn File QLAHS Kỳ Trước (Cũ)" if is_old else "Chọn File QLAHS Kỳ Này (Mới)"
        f = filedialog.askopenfilename(
            parent=self,
            title=title,
            filetypes=[("Excel Files", "*.xlsx;*.xls"), ("All Files", "*.*")]
        )
        if not f:
            return

        fname = os.path.basename(f)
        target_lbl = self.lbl_old if is_old else self.lbl_new
        target_lbl.config(text=f"⏳ Đang đọc và chuẩn hóa {fname}...", fg="#D97706", font=("Segoe UI", 9, "italic"))

        def _worker():
            try:
                fmt, recs = load_excel_and_parse(f)
                if fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
                    for r in recs:
                        normalize_case_stage_and_status(r, filename=fname)

                def _apply_ok():
                    if not self.winfo_exists():
                        return
                    if is_old:
                        self.records_old = recs
                        self.name_old = fname
                        self.lbl_old.config(text=f"{self.name_old} ({len(recs):,} hồ sơ)", fg="#1D4ED8", font=("Segoe UI", 9, "bold"))
                    else:
                        self.records_new = recs
                        self.name_new = fname
                        self.current_format = fmt
                        self.lbl_new.config(text=f"{self.name_new} ({len(recs):,} hồ sơ)", fg="#047857", font=("Segoe UI", 9, "bold"))

                self.after(0, _apply_ok)
            except Exception as e:
                err_msg = str(e)

                def _apply_err():
                    if not self.winfo_exists():
                        return
                    if is_old:
                        prev_txt = f"{self.name_old} ({len(self.records_old):,} hồ sơ)" if self.records_old else "Chưa chọn tệp dữ liệu kỳ trước..."
                        self.lbl_old.config(text=prev_txt, fg="#1D4ED8" if self.records_old else "#64748B", font=("Segoe UI", 9, "bold" if self.records_old else "italic"))
                        messagebox.showerror("Lỗi đọc file", f"Không thể đọc file kỳ trước: {err_msg}", parent=self)
                    else:
                        prev_txt = f"{self.name_new} ({len(self.records_new):,} hồ sơ)" if self.records_new else "Chưa chọn tệp dữ liệu kỳ này..."
                        self.lbl_new.config(text=prev_txt, fg="#047857" if self.records_new else "#64748B", font=("Segoe UI", 9, "bold" if self.records_new else "italic"))
                        messagebox.showerror("Lỗi đọc file", f"Không thể đọc file kỳ này: {err_msg}", parent=self)

                self.after(0, _apply_err)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_choose_old(self):
        self._load_period_file(is_old=True)

    def _on_choose_new(self):
        self._load_period_file(is_old=False)

    def _on_run_diff(self):
        if not self.records_old:
            messagebox.showwarning("Thiếu dữ liệu", "Vui lòng chọn File Kỳ Trước (Cũ) trước khi tiến hành phân tích.", parent=self)
            return
        if not self.records_new:
            messagebox.showwarning("Thiếu dữ liệu", "Vui lòng chọn File Kỳ Này (Mới) trước khi tiến hành phân tích.", parent=self)
            return

        self.diff_res = compare_two_qlahs_periods(self.records_old, self.records_new, self.current_format)
        st = self.diff_res["stats"]

        # Cập nhật KPI
        self.kpi_labels["added"].config(text=f"+{st['n_added']:,}")
        self.kpi_labels["resolved"].config(text=f"-{st['n_resolved']:,}")
        self.kpi_labels["worsened"].config(text=f"{st['n_worsened']:,}")
        self.kpi_labels["continued"].config(text=f"{st['n_continued']:,}")

        # Vẽ thanh biểu đồ trực quan
        w = self.chart_canvas.winfo_width() or 800
        draw_visual_distribution_chart(self.chart_canvas, w, 38, [
            ("Mới thụ lý", st["n_added"], "#10B981"),
            ("Đã giải quyết", st["n_resolved"], "#3B82F6"),
            ("Khẩn cấp mới", st["n_worsened"], "#EF4444"),
            ("Tồn đọng", st["n_continued"], "#94A3B8"),
        ])

        # Điền dữ liệu vào các Treeview
        def populate_tree(tree, items, is_worsened=False):
            for itm in tree.get_children():
                tree.delete(itm)
            for idx, r in enumerate(items, start=1):
                code = r.get("ma_tin_bao") or r.get("ma_vu_an") or ""
                title = r.get("noi_dung_tin_bao") or r.get("ten_vu_an") or ""
                unit = r.get("vks_thu_ly") or ""
                ksv = r.get("ksv_chinh") or r.get("can_bo_giai_quyet") or ""
                due = r.get("thoi_han_den_ngay") or r.get("ngay_het_thoi_hieu") or ""
                if is_worsened:
                    status = f"Từ {r.get('_old_urgency')} -> {r.get('_new_urgency')}"
                else:
                    status = r.get("ket_qua_giai_quyet") or r.get("muc_do_khan_cap") or r.get("canh_bao_thoi_hieu") or "Đang thụ lý"
                tag = "even" if idx % 2 == 0 else "odd"
                tree.insert("", "end", values=(idx, code, title, unit, ksv, due, status), tags=(tag,))

        populate_tree(self.tree_added, self.diff_res["added"])
        populate_tree(self.tree_resolved, self.diff_res["resolved"])
        populate_tree(self.tree_worsened, self.diff_res["worsened"], is_worsened=True)
        populate_tree(self.tree_continued, self.diff_res["continued"])

        self.nb.tab(0, text=f"🟢 Mới Thụ Lý ({st['n_added']:,})")
        self.nb.tab(1, text=f"🔵 Đã Giải Quyết ({st['n_resolved']:,})")
        self.nb.tab(2, text=f"🔴 Chuyển Cấp Khẩn Cấp ({st['n_worsened']:,})")
        self.nb.tab(3, text=f"⚪ Tồn Đọng ({st['n_continued']:,})")

        self.lbl_diff_status.config(
            text=f"✔ Hoàn tất phân tích! Chênh lệch ròng: {'+' if st['net_change'] >= 0 else ''}{st['net_change']} hồ sơ.",
            fg="#16A34A",
            font=("Segoe UI", 9, "bold")
        )

    def _on_export_diff(self):
        if not self.diff_res:
            messagebox.showwarning("Chưa có kết quả", "Vui lòng bấm 'Tiến Hành Phân Tích' trước khi xuất file.", parent=self)
            return

        now_str = datetime.now().strftime("%d%m%Y_%Hh%M")
        default_fn = f"Bao_Cao_Bien_Dong_QLAHS_{now_str}.xlsx"
        out_f = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Biến Động Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")],
            initialfile=default_fn
        )
        if out_f:
            try:
                export_diff_to_excel(self.diff_res, out_f, self.name_old or "Kỳ Trước", self.name_new or "Kỳ Này")
                messagebox.showinfo("Thành công", f"Đã xuất file báo cáo so sánh biến động Excel thành công tại:\n{out_f}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi xuất file", f"Không thể lưu file Excel: {e}", parent=self)

    def _on_show_brief(self):
        if not self.diff_res:
            messagebox.showwarning("Chưa có kết quả", "Vui lòng bấm 'Tiến Hành Phân Tích' trước.", parent=self)
            return
        st = self.diff_res["stats"]
        txt = f"""VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH
TRÍCH YẾU SO SÁNH BIẾN ĐỘNG GIỮA 2 KỲ BÁO CÁO QLAHS
--------------------------------------------------------------------------------
• Kỳ trước: {self.name_old} ({st['total_old']:,} hồ sơ)
• Kỳ này:   {self.name_new} ({st['total_new']:,} hồ sơ)
• Biến động ròng: {'+' if st['net_change'] >= 0 else ''}{st['net_change']:,} hồ sơ

1. HỒ SƠ PHÁT SINH MỚI: +{st['n_added']:,} hồ sơ mới thụ lý trong kỳ.
2. HỒ SƠ ĐÃ GIẢI QUYẾT: -{st['n_resolved']:,} hồ sơ đã giải quyết / kết thúc.
3. CẢNH BÁO NGUY CƠ:    {st['n_worsened']:,} hồ sơ chuyển mức khẩn cấp thời hiệu TNHS.
4. TỒN ĐỌNG TIẾP TỤC:   {st['n_continued']:,} hồ sơ tiếp tục theo dõi giải quyết.
--------------------------------------------------------------------------------
Tác giả: {CURRENT_CONFIG.get('author_title')}"""
        dlg_b = tk.Toplevel(self)
        dlg_b.title("Trích Yếu Biến Động")
        dlg_b.geometry("600x380")
        dlg_b.configure(bg="#F8FAFC")
        dlg_b.transient(self)

        t_area = scrolledtext.ScrolledText(dlg_b, font=("Segoe UI", 10), wrap=tk.WORD, padx=10, pady=10)
        t_area.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        t_area.insert(tk.END, txt)

        def _cp():
            self.clipboard_clear()
            self.clipboard_append(txt)
            messagebox.showinfo("Đã sao chép", "Đã chép trích yếu vào Clipboard!", parent=dlg_b)

        tk.Button(dlg_b, text="📋 Sao Chép (Copy)", font=("Segoe UI", 9, "bold"), bg="#0284C7", fg="white", padx=12, pady=4, command=_cp).pack(pady=(0, 10))


class AnalysisAndSummaryDialog(tk.Toplevel):
    """
    Unified Red-Gold 3-Tab Analysis Hub for Stream A (QLAHSApp):
    - Tab 1: Executive Report Summary (Trích Yếu Báo Cáo)
    - Tab 2: Two-Period Diff Analysis (Biến Động 2 Kỳ)
    - Tab 3: Unit Enrichment & Reconciliation Dashboard (Bù Đắp Đơn Vị & Đối Chiếu)
    """
    def __init__(self, parent, app=None):
        super().__init__(parent)
        self.parent = parent
        self.app = app or parent
        self.records = getattr(self.app, "records", []) or []
        self.data_format = getattr(self.app, "data_format", "CASE")
        self.config = CURRENT_CONFIG

        # Diff tab state
        self.records_old = []
        self.records_new = list(self.records)
        self.name_old = ""
        self.name_new = "Dữ liệu hiện tại trên màn hình" if self.records else ""
        self.diff_res = None

        self.title("📊 PHÂN TÍCH, TRÍCH YẾU & BÙ ĐẮP DỮ LIỆU QLAHS")
        self.geometry("1120x740")
        self.minsize(960, 620)
        self.transient(parent)
        self.configure(bg="#FFFBEB")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self._build_ui()
        self.grab_set()
        self.focus_set()

    def _build_ui(self):
        # Header Red-Gold
        header = tk.Frame(self, bg="#8B0000", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text="📊 TRUNG TÂM PHÂN TÍCH, TRÍCH YẾU & BÙ ĐẮP ĐƠN VỊ QLAHS",
            font=("Segoe UI", 12, "bold"),
            fg="#FEF08A",
            bg="#8B0000",
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Tích hợp 3 công cụ nghiệp vụ trên cùng tập dữ liệu đang nạp: Trích yếu báo cáo • Biến động 2 kỳ (Diff) • Bù đắp đơn vị & Đối chiếu",
            font=("Segoe UI", 8, "italic"),
            fg="#FDE68A",
            bg="#8B0000",
        ).pack(anchor="w")
        tk.Frame(self, bg="#F59E0B", height=3).pack(fill=tk.X)

        # Notebook 3 Tabs
        self.hub_nb = ttk.Notebook(self)
        self.hub_nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)

        self.tab_brief = tk.Frame(self.hub_nb, bg="#FFFDF7")
        self.tab_diff = tk.Frame(self.hub_nb, bg="#FFFDF7")
        self.tab_enrich = tk.Frame(self.hub_nb, bg="#FFFDF7")

        self.hub_nb.add(self.tab_brief, text="📝 Trích Yếu Báo Cáo")
        self.hub_nb.add(self.tab_diff, text="🔄 Biến Động 2 Kỳ (Diff)")
        self.hub_nb.add(self.tab_enrich, text="🔗 Bù Đắp Đơn Vị & Đối Chiếu")

        self._build_brief_tab(self.tab_brief)
        self._build_diff_tab(self.tab_diff)
        self._build_enrich_tab(self.tab_enrich)

        # Footer
        footer = tk.Frame(self, bg="#450A0A", padx=16, pady=8)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        tk.Label(
            footer,
            text=f"⚡ Phát triển bởi: {CURRENT_CONFIG.get('author_title', 'Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM')}",
            font=("Segoe UI", 8, "italic"),
            fg="#FDE68A",
            bg="#450A0A",
        ).pack(side=tk.LEFT)
        tk.Button(
            footer,
            text="Đóng",
            font=("Segoe UI", 9, "bold"),
            bg="#7F1D1D",
            fg="white",
            padx=14,
            pady=4,
            cursor="hand2",
            command=self.destroy,
        ).pack(side=tk.RIGHT)

    # ---- TAB 1: TRÍCH YẾU BÁO CÁO ----
    def _build_brief_tab(self, parent):
        tb = tk.Frame(parent, bg="#FFFDF7", padx=14, pady=8, relief=tk.RIDGE, bd=1)
        tb.pack(fill=tk.X, padx=10, pady=(10, 4))

        tk.Button(
            tb,
            text="📋 Sao Chép Toàn Bộ Trích Yếu",
            font=("Segoe UI", 9, "bold"),
            bg="#991B1B",
            fg="white",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self._on_copy_brief,
        ).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(
            tb,
            text="💾 Lưu File Text (.txt)",
            font=("Segoe UI", 9),
            bg="#B45309",
            fg="white",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self._on_save_brief_txt,
        ).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(
            tb,
            text="📄 Lưu File Word (.doc)",
            font=("Segoe UI", 9),
            bg="#7F1D1D",
            fg="white",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self._on_save_brief_doc,
        ).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(
            tb,
            text="🔄 Làm Mới",
            font=("Segoe UI", 9),
            bg="#D97706",
            fg="white",
            padx=10,
            pady=5,
            cursor="hand2",
            command=self._refresh_brief_text,
        ).pack(side=tk.LEFT, padx=(0, 8))

        self.lbl_brief_toast = tk.Label(tb, text="", font=("Segoe UI", 9, "bold"), fg="#15803D", bg="#FFFDF7")
        self.lbl_brief_toast.pack(side=tk.LEFT, padx=8)

        text_frame = tk.Frame(parent, bg="#FFFDF7", padx=10, pady=6)
        text_frame.pack(fill=tk.BOTH, expand=True)

        self.txt_brief = scrolledtext.ScrolledText(
            text_frame,
            font=("Segoe UI", 10),
            bg="#FFFFFF",
            fg="#1E293B",
            wrap=tk.WORD,
            relief=tk.SOLID,
            bd=1,
            padx=12,
            pady=12,
        )
        self.txt_brief.pack(fill=tk.BOTH, expand=True)
        self._refresh_brief_text()

    def _refresh_brief_text(self):
        self.records = getattr(self.app, "records", []) or []
        self.data_format = getattr(self.app, "data_format", "CASE")
        self.txt_brief.delete("1.0", tk.END)
        if not self.records:
            self.txt_brief.insert(
                tk.END,
                "⚠️ Chưa có dữ liệu QLAHS được nạp vào phần mềm.\n\n"
                "Vui lòng đóng cửa sổ này và nhấn '📂 Nạp & Hợp Nhất Dữ Liệu' để nạp file Excel hoặc dán Clipboard trước khi tạo báo cáo trích yếu."
            )
            return
        report_text = generate_executive_brief_text(self.records, self.data_format, CURRENT_CONFIG)
        self.txt_brief.insert(tk.END, report_text)

    def _on_copy_brief(self):
        if not getattr(self.app, "records", []):
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp dữ liệu QLAHS trước khi sao chép trích yếu.", parent=self)
            return
        text = self.txt_brief.get("1.0", tk.END).strip()
        self.clipboard_clear()
        self.clipboard_append(text)
        self.lbl_brief_toast.config(text="✔ Đã sao chép vào Clipboard!")
        self.after(3500, lambda: self.lbl_brief_toast.config(text=""))

    def _on_save_brief_txt(self):
        if not getattr(self.app, "records", []):
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp dữ liệu QLAHS trước khi lưu.", parent=self)
            return
        f = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Trích Yếu",
            defaultextension=".txt",
            filetypes=[("Text File", "*.txt"), ("All Files", "*.*")],
            initialfile=f"Trich_Yeu_Bao_Cao_QLAHS_{datetime.now().strftime('%d%m%Y_%Hh%M')}.txt",
        )
        if f:
            try:
                with open(f, "w", encoding="utf-8") as fp:
                    fp.write(self.txt_brief.get("1.0", tk.END))
                messagebox.showinfo("Thành công", f"Đã lưu tệp báo cáo trích yếu tại:\n{f}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể lưu tệp: {e}", parent=self)

    def _on_save_brief_doc(self):
        if not getattr(self.app, "records", []):
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp dữ liệu QLAHS trước khi lưu.", parent=self)
            return
        f = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Trích Yếu Word",
            defaultextension=".doc",
            filetypes=[("Word Document", "*.doc"), ("All Files", "*.*")],
            initialfile=f"Trich_Yeu_Bao_Cao_QLAHS_{datetime.now().strftime('%d%m%Y_%Hh%M')}.doc",
        )
        if f:
            try:
                body = self.txt_brief.get("1.0", tk.END).replace("\n", "<br/>\n")
                doc_html = (
                    "<html><head><meta charset='utf-8'><title>Trích yếu Báo cáo</title>"
                    "<style>body { font-family: 'Times New Roman', serif; font-size: 13pt; line-height: 1.4; margin: 2cm; }</style>"
                    f"</head><body>{body}</body></html>"
                )
                with open(f, "w", encoding="utf-8") as fp:
                    fp.write(doc_html)
                messagebox.showinfo("Thành công", f"Đã lưu tệp văn bản Word tại:\n{f}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể lưu tệp: {e}", parent=self)

    # ---- TAB 2: BIẾN ĐỘNG 2 KỲ (DIFF) ----
    def _build_diff_tab(self, parent):
        sel_box = tk.Frame(parent, bg="#FFFFFF", padx=14, pady=10, relief=tk.RIDGE, bd=1)
        sel_box.pack(fill=tk.X, padx=10, pady=(10, 4))

        r1 = tk.Frame(sel_box, bg="#FFFFFF")
        r1.pack(fill=tk.X, pady=(0, 5))
        tk.Button(
            r1,
            text="📂 1. Chọn File Kỳ Trước (Cũ)",
            font=("Segoe UI", 9, "bold"),
            bg="#991B1B",
            fg="white",
            padx=12,
            pady=4,
            cursor="hand2",
            command=lambda: self._load_diff_file(is_old=True),
        ).pack(side=tk.LEFT, padx=(0, 10))
        self.lbl_diff_old = tk.Label(r1, text="Chưa chọn tệp dữ liệu kỳ trước...", font=("Segoe UI", 9, "italic"), fg="#64748B", bg="#FFFFFF")
        self.lbl_diff_old.pack(side=tk.LEFT)

        r2 = tk.Frame(sel_box, bg="#FFFFFF")
        r2.pack(fill=tk.X, pady=(0, 6))
        tk.Button(
            r2,
            text="📂 2. Chọn File Kỳ Này (Mới)",
            font=("Segoe UI", 9, "bold"),
            bg="#B45309",
            fg="white",
            padx=12,
            pady=4,
            cursor="hand2",
            command=lambda: self._load_diff_file(is_old=False),
        ).pack(side=tk.LEFT, padx=(0, 10))
        txt_new = f"{self.name_new} ({len(self.records_new):,} hồ sơ)" if self.records_new else "Chưa chọn tệp dữ liệu kỳ này..."
        self.lbl_diff_new = tk.Label(
            r2,
            text=txt_new,
            font=("Segoe UI", 9, "bold" if self.records_new else "italic"),
            fg="#15803D" if self.records_new else "#64748B",
            bg="#FFFFFF",
        )
        self.lbl_diff_new.pack(side=tk.LEFT)

        r3 = tk.Frame(sel_box, bg="#FFFFFF")
        r3.pack(fill=tk.X)
        tk.Button(
            r3,
            text="⚡ TIẾN HÀNH PHÂN TÍCH SO SÁNH BIẾN ĐỘNG",
            font=("Segoe UI", 9, "bold"),
            bg="#8B0000",
            fg="#FEF08A",
            padx=14,
            pady=5,
            cursor="hand2",
            command=self._on_run_diff,
        ).pack(side=tk.LEFT, padx=(0, 10))
        tk.Button(
            r3,
            text="📥 Xuất Excel Biến Động",
            font=("Segoe UI", 9, "bold"),
            bg="#15803D",
            fg="white",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self._on_export_diff,
        ).pack(side=tk.LEFT, padx=(0, 8))
        self.lbl_diff_status = tk.Label(r3, text="Sẵn sàng nạp 2 tệp để so sánh biến động.", font=("Segoe UI", 9, "italic"), fg="#64748B", bg="#FFFFFF")
        self.lbl_diff_status.pack(side=tk.LEFT)

        # KPI Cards
        kpi_frame = tk.Frame(parent, bg="#FFFDF7", padx=10, pady=4)
        kpi_frame.pack(fill=tk.X)
        self.diff_kpi_labels = {}
        cards_cfg = [
            ("added", "✨ MỚI THỤ LÝ TRONG KỲ", "0", "#047857", "#ECFDF5", "#A7F3D0"),
            ("resolved", "✅ ĐÃ GIẢI QUYẾT XONG", "0", "#1D4ED8", "#EFF6FF", "#BFDBFE"),
            ("worsened", "⚠️ NGUY CƠ THỜI HIỆU MỚI", "0", "#B91C1C", "#FEF2F2", "#FECACA"),
            ("continued", "⏸ TỒN ĐỌNG TIẾP TỤC", "0", "#78350F", "#FFFBEB", "#FDE68A"),
        ]
        for cid, title, val, fg_c, bg_c, bd_c in cards_cfg:
            card = tk.Frame(kpi_frame, bg=bg_c, highlightthickness=1, highlightbackground=bd_c, padx=10, pady=4)
            card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4)
            tk.Label(card, text=title, font=("Segoe UI", 8, "bold"), fg=fg_c, bg=bg_c).pack(anchor="w")
            lbl_v = tk.Label(card, text=val, font=("Segoe UI", 14, "bold"), fg=fg_c, bg=bg_c)
            lbl_v.pack(anchor="w")
            self.diff_kpi_labels[cid] = lbl_v

        self.diff_chart_canvas = tk.Canvas(parent, bg="#FFFFFF", height=32, highlightthickness=1, highlightbackground="#F59E0B")
        self.diff_chart_canvas.pack(fill=tk.X, padx=14, pady=(4, 4))

        self.diff_nb = ttk.Notebook(parent)
        self.diff_nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=(2, 6))

        self.diff_tree_added = self._create_diff_tree("🟢 Mới Thụ Lý (0)")
        self.diff_tree_resolved = self._create_diff_tree("🔵 Đã Giải Quyết (0)")
        self.diff_tree_worsened = self._create_diff_tree("🔴 Chuyển Cấp Khẩn Cấp (0)")
        self.diff_tree_continued = self._create_diff_tree("⚪ Tồn Đọng (0)")

    def _create_diff_tree(self, tab_title):
        tab_frame = tk.Frame(self.diff_nb, bg="#FFFFFF")
        self.diff_nb.add(tab_frame, text=tab_title)
        cols = ("stt", "code", "title", "unit", "ksv", "due", "status")
        tree = ttk.Treeview(tab_frame, columns=cols, show="headings")
        for cid, text, w, anc in [
            ("stt", "STT", 45, tk.CENTER),
            ("code", "Mã số hồ sơ", 140, tk.CENTER),
            ("title", "Tên vụ án / Nội dung tin báo", 340, tk.W),
            ("unit", "Đơn vị VKS thụ lý", 180, tk.W),
            ("ksv", "Kiểm sát viên", 140, tk.W),
            ("due", "Hạn / Thời hiệu", 110, tk.CENTER),
            ("status", "Trạng thái / Đánh giá", 160, tk.W),
        ]:
            tree.heading(cid, text=text)
            tree.column(cid, width=w, anchor=anc)
        tree.tag_configure("odd", background="#FFFDF7")
        tree.tag_configure("even", background="#FFFFFF")
        sb = ttk.Scrollbar(tab_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        return tree

    def _load_diff_file(self, is_old: bool):
        title = "Chọn File QLAHS Kỳ Trước (Cũ)" if is_old else "Chọn File QLAHS Kỳ Này (Mới)"
        f = filedialog.askopenfilename(parent=self, title=title, filetypes=[("Excel Files", "*.xlsx;*.xls"), ("All Files", "*.*")])
        if not f:
            return
        fname = os.path.basename(f)
        target_lbl = self.lbl_diff_old if is_old else self.lbl_diff_new
        target_lbl.config(text=f"⏳ Đang đọc {fname}...", fg="#D97706", font=("Segoe UI", 9, "italic"))

        def _worker():
            try:
                fmt, recs = load_excel_and_parse(f)
                if fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
                    for r in recs:
                        normalize_case_stage_and_status(r, filename=fname)

                def _ok():
                    if not self.winfo_exists():
                        return
                    if is_old:
                        self.records_old = recs
                        self.name_old = fname
                        self.lbl_diff_old.config(text=f"{self.name_old} ({len(recs):,} hồ sơ)", fg="#991B1B", font=("Segoe UI", 9, "bold"))
                    else:
                        self.records_new = recs
                        self.name_new = fname
                        self.data_format = fmt
                        self.lbl_diff_new.config(text=f"{self.name_new} ({len(recs):,} hồ sơ)", fg="#15803D", font=("Segoe UI", 9, "bold"))

                self.after(0, _ok)
            except Exception as e:
                err_msg = str(e)

                def _err():
                    if not self.winfo_exists():
                        return
                    messagebox.showerror("Lỗi đọc file", f"Không thể đọc file: {err_msg}", parent=self)

                self.after(0, _err)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_run_diff(self):
        if not self.records_old:
            messagebox.showwarning("Thiếu dữ liệu", "Vui lòng chọn File Kỳ Trước (Cũ) trước khi tiến hành phân tích.", parent=self)
            return
        if not self.records_new:
            messagebox.showwarning("Thiếu dữ liệu", "Vui lòng chọn File Kỳ Này (Mới) trước khi tiến hành phân tích.", parent=self)
            return
        self.diff_res = compare_two_qlahs_periods(self.records_old, self.records_new, self.data_format)
        st = self.diff_res["stats"]
        self.diff_kpi_labels["added"].config(text=f"+{st['n_added']:,}")
        self.diff_kpi_labels["resolved"].config(text=f"-{st['n_resolved']:,}")
        self.diff_kpi_labels["worsened"].config(text=f"{st['n_worsened']:,}")
        self.diff_kpi_labels["continued"].config(text=f"{st['n_continued']:,}")

        w = self.diff_chart_canvas.winfo_width() or 800
        draw_visual_distribution_chart(self.diff_chart_canvas, w, 32, [
            ("Mới thụ lý", st["n_added"], "#10B981"),
            ("Đã giải quyết", st["n_resolved"], "#3B82F6"),
            ("Khẩn cấp mới", st["n_worsened"], "#EF4444"),
            ("Tồn đọng", st["n_continued"], "#94A3B8"),
        ])

        def _populate(tree, items, is_worsened=False):
            for itm in tree.get_children():
                tree.delete(itm)
            for idx, r in enumerate(items, start=1):
                code = r.get("ma_tin_bao") or r.get("ma_vu_an") or ""
                title = r.get("noi_dung_tin_bao") or r.get("ten_vu_an") or ""
                unit = r.get("vks_thu_ly") or ""
                ksv = r.get("ksv_chinh") or r.get("can_bo_giai_quyet") or ""
                due = r.get("thoi_han_den_ngay") or r.get("ngay_het_thoi_hieu") or ""
                status = f"Từ {r.get('_old_urgency')} -> {r.get('_new_urgency')}" if is_worsened else (
                    r.get("ket_qua_giai_quyet") or r.get("muc_do_khan_cap") or r.get("canh_bao_thoi_hieu") or "Đang thụ lý"
                )
                tree.insert("", "end", values=(idx, code, title, unit, ksv, due, status), tags=("even" if idx % 2 == 0 else "odd",))

        _populate(self.diff_tree_added, self.diff_res["added"])
        _populate(self.diff_tree_resolved, self.diff_res["resolved"])
        _populate(self.diff_tree_worsened, self.diff_res["worsened"], is_worsened=True)
        _populate(self.diff_tree_continued, self.diff_res["continued"])

        self.diff_nb.tab(0, text=f"🟢 Mới Thụ Lý ({st['n_added']:,})")
        self.diff_nb.tab(1, text=f"🔵 Đã Giải Quyết ({st['n_resolved']:,})")
        self.diff_nb.tab(2, text=f"🔴 Chuyển Cấp Khẩn Cấp ({st['n_worsened']:,})")
        self.diff_nb.tab(3, text=f"⚪ Tồn Đọng ({st['n_continued']:,})")

        self.lbl_diff_status.config(
            text=f"✔ Hoàn tất phân tích! Chênh lệch ròng: {'+' if st['net_change'] >= 0 else ''}{st['net_change']} hồ sơ.",
            fg="#15803D",
            font=("Segoe UI", 9, "bold"),
        )

    def _on_export_diff(self):
        if not self.diff_res:
            messagebox.showwarning("Chưa có kết quả", "Vui lòng bấm 'Tiến Hành Phân Tích' trước khi xuất file.", parent=self)
            return
        out_f = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu Báo Cáo Biến Động Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")],
            initialfile=f"Bao_Cao_Bien_Dong_QLAHS_{datetime.now().strftime('%d%m%Y_%Hh%M')}.xlsx",
        )
        if out_f:
            try:
                export_diff_to_excel(self.diff_res, out_f, self.name_old or "Kỳ Trước", self.name_new or "Kỳ Này")
                messagebox.showinfo("Thành công", f"Đã xuất file báo cáo biến động Excel tại:\n{out_f}", parent=self)
            except Exception as e:
                messagebox.showerror("Lỗi xuất file", f"Không thể lưu file Excel: {e}", parent=self)

    # ---- TAB 3: BÙ ĐẮP ĐƠN VỊ & ĐỐI CHIẾU ----
    def _build_enrich_tab(self, parent):
        wrap = tk.Frame(parent, bg="#FFFDF7", padx=18, pady=16)
        wrap.pack(fill=tk.BOTH, expand=True)

        # Card 1: Status
        status_card = tk.Frame(wrap, bg="#FFFBEB", padx=16, pady=12, relief=tk.SOLID, bd=1, highlightbackground="#F59E0B", highlightthickness=1)
        status_card.pack(fill=tk.X, pady=(0, 14))
        tk.Label(status_card, text="📌 TRẠNG THÁI TẬP DỮ LIỆU ĐANG NẠP", font=("Segoe UI", 10, "bold"), fg="#8B0000", bg="#FFFBEB").pack(anchor="w")
        self.lbl_enrich_status = tk.Label(status_card, text="", font=("Segoe UI", 9), fg="#1E293B", bg="#FFFBEB", justify=tk.LEFT)
        self.lbl_enrich_status.pack(anchor="w", pady=(6, 0))

        # Card 2: Bù đắp đơn vị
        enrich_card = tk.Frame(wrap, bg="#FFFFFF", padx=16, pady=14, relief=tk.SOLID, bd=1, highlightbackground="#CBD5E1", highlightthickness=1)
        enrich_card.pack(fill=tk.X, pady=(0, 14))
        tk.Label(enrich_card, text="🔗 BÙ ĐẮP ĐƠN VỊ VKS THỤ LÝ TỪ FILE THAM CHIẾU", font=("Segoe UI", 10, "bold"), fg="#991B1B", bg="#FFFFFF").pack(anchor="w")
        tk.Label(
            enrich_card,
            text="Đối chiếu các hồ sơ đang thiếu hoặc chưa xác định 'Đơn vị VKS thụ lý' với một hoặc nhiều file Excel tham chiếu (theo Mã vụ án/tin báo, Tên vụ án, KSV).",
            font=("Segoe UI", 9),
            fg="#475569",
            bg="#FFFFFF",
            wraplength=920,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(4, 10))
        tk.Button(
            enrich_card,
            text="🔗 Chọn File Tham Chiếu & Bù Đắp Đơn Vị Ngay",
            font=("Segoe UI", 9, "bold"),
            bg="#991B1B",
            fg="white",
            padx=14,
            pady=6,
            cursor="hand2",
            command=lambda: self.app.on_enrich_units_from_reference(parent_dlg=self, on_done_cb=self._refresh_enrich_status),
        ).pack(anchor="w")

        # Card 3: Dashboard Đối Chiếu Hợp Nhất
        dash_card = tk.Frame(wrap, bg="#FFFFFF", padx=16, pady=14, relief=tk.SOLID, bd=1, highlightbackground="#CBD5E1", highlightthickness=1)
        dash_card.pack(fill=tk.X)
        tk.Label(dash_card, text="📈 ĐỐI CHIẾU HỢP NHẤT & DASHBOARD KẾT QUẢ", font=("Segoe UI", 10, "bold"), fg="#B45309", bg="#FFFFFF").pack(anchor="w")
        tk.Label(
            dash_card,
            text="Xem thống kê chi tiết tỷ lệ trùng khớp theo từng file nguồn khi hợp nhất nhiều danh sách QLAHS, hoặc chạy đối chiếu hợp nhất mới.",
            font=("Segoe UI", 9),
            fg="#475569",
            bg="#FFFFFF",
            wraplength=920,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(4, 10))
        btn_row = tk.Frame(dash_card, bg="#FFFFFF")
        btn_row.pack(anchor="w")
        tk.Button(
            btn_row,
            text="📈 Mở Dashboard Đối Chiếu",
            font=("Segoe UI", 9, "bold"),
            bg="#B45309",
            fg="white",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.app.show_reconciliation_dashboard,
        ).pack(side=tk.LEFT, padx=(0, 10))
        tk.Button(
            btn_row,
            text="⚡ Đối Chiếu & Hợp Nhất Nhiều File",
            font=("Segoe UI", 9, "bold"),
            bg="#7F1D1D",
            fg="#FEF08A",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self._run_reconcile_from_hub,
        ).pack(side=tk.LEFT)

        self._refresh_enrich_status()

    def _run_reconcile_from_hub(self):
        self.app.on_reconcile_multiple_files()
        self._refresh_enrich_status()
        self._refresh_brief_text()

    def _refresh_enrich_status(self):
        recs = getattr(self.app, "records", []) or []
        fmt = getattr(self.app, "data_format", "CASE")
        missing_unit = sum(1 for r in recs if not (r.get("vks_thu_ly") or "").strip() or (r.get("vks_thu_ly") or "").strip() == "Chưa xác định")
        has_reconcile = bool(getattr(self.app, "last_reconcile_result", None))
        status_txt = (
            f"• Số hồ sơ đang nạp: {len(recs):,} hồ sơ  (Định dạng: {fmt})\n"
            f"• Hồ sơ chưa có Đơn vị VKS thụ lý: {missing_unit:,} hồ sơ\n"
            f"• Kết quả đối chiếu hợp nhất: {'Đã có dữ liệu đối chiếu gần nhất' if has_reconcile else 'Chưa chạy đối chiếu nhiều file (có thể xem thống kê nguồn hiện hành)'}"
        )
        self.lbl_enrich_status.config(text=status_txt)



class CustomListExportDialog(tk.Toplevel):
    """
    Hộp thoại Xuất Danh Sách Theo Yêu Cầu (Custom List Exporter):
    - Cột trái: Danh sách mẫu chuyên đề có sẵn + mẫu tự tạo, Lưu/Xóa mẫu, Nạp từ Excel mẫu (.xlsx)
    - Cột phải: Bộ lọc nhanh, lọc đơn vị VKS, cấu hình cột (bật/tắt, đổi tên, lên/xuống, thêm cột chuẩn & extra_fields)
    - Xem trước số lượng bản ghi khớp bộ lọc & xuất Excel theo cấu hình
    """

    FILTER_OPTIONS = [
        ("Tất cả", "ALL"),
        ("Quá hạn", "QUA_HAN"),
        ("Vụ án hết thời hiệu", "HET_THOI_HIEU"),
        ("Vụ án sắp hết thời hiệu", "SAP_HET_THOI_HIEU"),
        ("4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU", "canh_bao_thoi_hieu"),
        ("Án TĐC", "AN_TDC"),
        ("Tin báo TĐC", "TIN_BAO_TDC"),
        ("7. Cần rà soát bổ sung ngày hết thời hiệu", "can_bo_sung_ngay"),
    ]

    _FILTER_ALIASES = {
        "all": "Tất cả",
        "tat_ca": "Tất cả",
        "tất cả": "Tất cả",
        "": "Tất cả",
        "qua_han": "Quá hạn",
        "overdue": "Quá hạn",
        "quá hạn": "Quá hạn",
        "het_thoi_hieu": "Vụ án hết thời hiệu",
        "expired": "Vụ án hết thời hiệu",
        "vu_an_het_thoi_hieu": "Vụ án hết thời hiệu",
        "vụ án hết thời hiệu": "Vụ án hết thời hiệu",
        "sap_het_thoi_hieu": "Vụ án sắp hết thời hiệu",
        "near_expired": "Vụ án sắp hết thời hiệu",
        "vu_an_sap_het_thoi_hieu": "Vụ án sắp hết thời hiệu",
        "vụ án sắp hết thời hiệu": "Vụ án sắp hết thời hiệu",
        "canh_bao_thoi_hieu": "4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
        "statute_warning": "4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
        "cảnh báo thời hiệu": "4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
        "4. danh sách vụ việc cảnh báo hết thời hiệu": "4. DANH SÁCH VỤ VIỆC CẢNH BÁO HẾT THỜI HIỆU",
        "an_tdc": "Án TĐC",
        "suspended_case": "Án TĐC",
        "tam_dinh_chi_vu_an": "Án TĐC",
        "án tđc": "Án TĐC",
        "tin_bao_tdc": "Tin báo TĐC",
        "suspended_tin_bao": "Tin báo TĐC",
        "tam_dinh_chi_tin_bao": "Tin báo TĐC",
        "tin báo tđc": "Tin báo TĐC",
        "can_bo_sung_ngay": "7. Cần rà soát bổ sung ngày hết thời hiệu",
        "7. cần rà soát bổ sung ngày hết thời hiệu": "7. Cần rà soát bổ sung ngày hết thời hiệu",
        "cần rà soát bổ sung ngày hết thời hiệu": "7. Cần rà soát bổ sung ngày hết thời hiệu",
    }

    def __init__(
        self,
        parent,
        records,
        data_format="CASE",
        source_dir: str = "",
        initial_preset_id: str = "",
        initial_template_id: int = 1,
    ):
        super().__init__(parent)
        self.parent = parent
        self.records = list(records or [])
        self.data_format = data_format
        self.source_dir = source_dir or ""
        self.initial_preset_id = (initial_preset_id or "").strip()
        try:
            tid = int(initial_template_id)
        except Exception:
            tid = 1
        self.initial_template_id = tid if tid in POSTER_TEMPLATE_NAMES else 1

        self.title("📋 XUẤT DANH SÁCH THEO YÊU CẦU & MẪU CHUYÊN ĐỀ")
        self.geometry("1120x690")
        self.minsize(960, 580)
        self.transient(parent)
        self.configure(bg="#FFFDF7")

        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.presets = []
        self.columns_state = []  # list of {"key": str, "label": str, "width": int, "included": bool}
        self._label_to_filter_code = {lbl: code for lbl, code in self.FILTER_OPTIONS}

        self._build_ui()
        self._load_presets(select_id=self.initial_preset_id or None)
        self._update_preview_count()

        self.grab_set()
        self.focus_set()

    def _build_ui(self):
        # Header đồng bộ phong cách WinXP/VKS
        header = tk.Frame(self, bg="#07172C", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text="📋 XUẤT DANH SÁCH THEO YÊU CẦU (CUSTOM LIST EXPORTER)",
            font=("Segoe UI", 12, "bold"),
            fg="#FBBF24",
            bg="#07172C",
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Chọn Danh sách Chuyên đề có sẵn, nạp cấu trúc từ file Excel mẫu (.xlsx) hoặc tùy biến bộ lọc & cột hiển thị.",
            font=("Segoe UI", 8, "italic"),
            fg="#93C5FD",
            bg="#07172C",
        ).pack(anchor="w")

        # Body 2 cột
        body = tk.Frame(self, bg="#F8FAFC", padx=12, pady=10)
        body.pack(fill=tk.BOTH, expand=True)
        body.columnconfigure(0, weight=0, minsize=315)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        # --- CỘT TRÁI: MẪU CÓ SẴN ---
        left_card = tk.Frame(body, bg="#FFFFFF", relief=tk.SOLID, bd=1, highlightbackground="#CBD5E1", highlightthickness=1)
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        left_hdr = tk.Frame(left_card, bg="#EFF6FF", padx=10, pady=8)
        left_hdr.pack(fill=tk.X)
        tk.Label(
            left_hdr,
            text="📁 MẪU DANH SÁCH CÓ SẴN",
            font=("Segoe UI", 9, "bold"),
            fg="#1E40AF",
            bg="#EFF6FF",
        ).pack(anchor="w")

        list_wrap = tk.Frame(left_card, bg="#FFFFFF", padx=10, pady=8)
        list_wrap.pack(fill=tk.BOTH, expand=True)

        sb_presets = ttk.Scrollbar(list_wrap, orient=tk.VERTICAL)
        self.lst_presets = tk.Listbox(
            list_wrap,
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#0F172A",
            selectbackground="#1D4ED8",
            selectforeground="#FFFFFF",
            activestyle="none",
            relief=tk.SOLID,
            bd=1,
            yscrollcommand=sb_presets.set,
            exportselection=False,
        )
        sb_presets.config(command=self.lst_presets.yview)
        self.lst_presets.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_presets.pack(side=tk.RIGHT, fill=tk.Y)
        self.lst_presets.bind("<<ListboxSelect>>", self._on_preset_select)

        self.lbl_preset_desc = tk.Label(
            left_card,
            text="Chọn một mẫu để xem chi tiết cấu hình cột và bộ lọc.",
            font=("Segoe UI", 8, "italic"),
            fg="#475569",
            bg="#F8FAFC",
            wraplength=285,
            justify=tk.LEFT,
            padx=10,
            pady=6,
            relief=tk.GROOVE,
            bd=1,
        )
        self.lbl_preset_desc.pack(fill=tk.X, padx=10, pady=(0, 8))

        left_btns = tk.Frame(left_card, bg="#FFFFFF", padx=10, pady=(0, 10))
        left_btns.pack(fill=tk.X)

        row_btn1 = tk.Frame(left_btns, bg="#FFFFFF")
        row_btn1.pack(fill=tk.X, pady=(0, 6))

        tk.Button(
            row_btn1,
            text="💾 Lưu Mẫu Mới",
            font=("Segoe UI", 8, "bold"),
            bg="#059669",
            fg="white",
            activebackground="#047857",
            activeforeground="white",
            relief=tk.FLAT,
            padx=8,
            pady=5,
            cursor="hand2",
            command=self._on_save_new_preset,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))

        tk.Button(
            row_btn1,
            text="🗑️ Xóa Mẫu",
            font=("Segoe UI", 8, "bold"),
            bg="#DC2626",
            fg="white",
            activebackground="#B91C1C",
            activeforeground="white",
            relief=tk.FLAT,
            padx=8,
            pady=5,
            cursor="hand2",
            command=self._on_delete_preset,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0))

        tk.Button(
            left_btns,
            text="📂 Nạp từ File Excel Mẫu (.xlsx)",
            font=("Segoe UI", 9, "bold"),
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief=tk.FLAT,
            padx=10,
            pady=6,
            cursor="hand2",
            command=self._on_load_template_excel,
        ).pack(fill=tk.X)

        # --- CỘT PHẢI: BỘ LỌC & CẤU HÌNH CỘT ---
        right_card = tk.Frame(body, bg="#FFFFFF", relief=tk.SOLID, bd=1, highlightbackground="#CBD5E1", highlightthickness=1)
        right_card.grid(row=0, column=1, sticky="nsew")

        # Khối 1: Bộ lọc nhanh & Tiêu đề
        filter_box = tk.LabelFrame(
            right_card,
            text=" 🔍 BỘ LỌC DỮ LIỆU & TÙY CHỌN XUẤT ",
            font=("Segoe UI", 9, "bold"),
            fg="#1E40AF",
            bg="#FFFFFF",
            padx=10,
            pady=8,
        )
        filter_box.pack(fill=tk.X, padx=10, pady=(8, 6))

        f_row1 = tk.Frame(filter_box, bg="#FFFFFF")
        f_row1.pack(fill=tk.X, pady=(0, 6))

        tk.Label(f_row1, text="Bộ lọc nhanh:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#1E293B").pack(side=tk.LEFT)
        self.var_filter_label = tk.StringVar(value=self.FILTER_OPTIONS[0][0])
        self.cbo_filter = ttk.Combobox(
            f_row1,
            textvariable=self.var_filter_label,
            values=[lbl for lbl, _ in self.FILTER_OPTIONS],
            state="readonly",
            width=34,
            font=("Segoe UI", 9),
        )
        self.cbo_filter.pack(side=tk.LEFT, padx=(6, 14))
        self.cbo_filter.bind("<<ComboboxSelected>>", lambda e: self._update_preview_count())

        tk.Label(f_row1, text="Đơn vị VKS:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#1E293B").pack(side=tk.LEFT)
        unit_values = self._collect_unit_options()
        self.var_unit_filter = tk.StringVar(value="Tất cả")
        self.cbo_unit = ttk.Combobox(
            f_row1,
            textvariable=self.var_unit_filter,
            values=unit_values,
            state="readonly",
            width=30,
            font=("Segoe UI", 9),
        )
        self.cbo_unit.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)
        self.cbo_unit.bind("<<ComboboxSelected>>", lambda e: self._update_preview_count())

        f_row2 = tk.Frame(filter_box, bg="#FFFFFF")
        f_row2.pack(fill=tk.X, pady=(0, 6))

        tk.Label(f_row2, text="Tiêu đề danh sách:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#1E293B").pack(side=tk.LEFT)
        self.ent_title = ttk.Entry(f_row2, font=("Segoe UI", 9))
        self.ent_title.insert(0, "DANH SÁCH HỒ SƠ THEO YÊU CẦU")
        self.ent_title.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(6, 0))

        f_row3 = tk.Frame(filter_box, bg="#FFFFFF")
        f_row3.pack(fill=tk.X)

        self.var_group_by_unit = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f_row3,
            text="Kèm sheet Thống kê theo đơn vị",
            variable=self.var_group_by_unit,
        ).pack(side=tk.LEFT)

        self.lbl_preview_count = tk.Label(
            f_row3,
            text="🔎 Khớp bộ lọc: 0 / 0 bản ghi",
            font=("Segoe UI", 9, "bold"),
            fg="#1D4ED8",
            bg="#EFF6FF",
            padx=10,
            pady=3,
            relief=tk.SOLID,
            bd=1,
        )
        self.lbl_preview_count.pack(side=tk.RIGHT)

        # Khối 2: Bảng cấu hình cột
        cols_box = tk.LabelFrame(
            right_card,
            text=" 🧩 CẤU HÌNH CỘT XUẤT EXCEL ",
            font=("Segoe UI", 9, "bold"),
            fg="#1E40AF",
            bg="#FFFFFF",
            padx=10,
            pady=8,
        )
        cols_box.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        col_table_wrap = tk.Frame(cols_box, bg="#FFFFFF")
        col_table_wrap.pack(fill=tk.BOTH, expand=True)

        sb_cols = ttk.Scrollbar(col_table_wrap, orient=tk.VERTICAL)
        self.tree_cols = ttk.Treeview(
            col_table_wrap,
            columns=("include", "order", "field_key", "header_label", "width"),
            show="headings",
            selectmode="browse",
            yscrollcommand=sb_cols.set,
        )
        sb_cols.config(command=self.tree_cols.yview)

        self.tree_cols.heading("include", text="Chọn")
        self.tree_cols.heading("order", text="STT")
        self.tree_cols.heading("field_key", text="Mã trường dữ liệu")
        self.tree_cols.heading("header_label", text="Tiêu đề cột hiển thị")
        self.tree_cols.heading("width", text="Độ rộng")

        self.tree_cols.column("include", width=55, anchor=tk.CENTER, stretch=False)
        self.tree_cols.column("order", width=48, anchor=tk.CENTER, stretch=False)
        self.tree_cols.column("field_key", width=180, anchor=tk.W)
        self.tree_cols.column("header_label", width=280, anchor=tk.W)
        self.tree_cols.column("width", width=75, anchor=tk.CENTER, stretch=False)

        self.tree_cols.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_cols.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_cols.bind("<Double-1>", self._on_tree_double_click)
        self.tree_cols.bind("<space>", lambda e: self._on_toggle_column())

        # Thanh nút thao tác cột
        col_actions = tk.Frame(cols_box, bg="#FFFFFF", pady=6)
        col_actions.pack(fill=tk.X)

        tk.Button(
            col_actions,
            text="☑ Chọn / Bỏ chọn",
            font=("Segoe UI", 8, "bold"),
            bg="#E0F2FE",
            fg="#0369A1",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
            command=self._on_toggle_column,
        ).pack(side=tk.LEFT, padx=(0, 4))

        tk.Button(
            col_actions,
            text="✏️ Đổi tên cột",
            font=("Segoe UI", 8, "bold"),
            bg="#FEF3C7",
            fg="#B45309",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
            command=self._on_rename_column,
        ).pack(side=tk.LEFT, padx=(0, 4))

        tk.Button(
            col_actions,
            text="⬆️ Lên",
            font=("Segoe UI", 8, "bold"),
            bg="#F1F5F9",
            fg="#334155",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
            command=lambda: self._on_move_column(-1),
        ).pack(side=tk.LEFT, padx=(0, 4))

        tk.Button(
            col_actions,
            text="⬇️ Xuống",
            font=("Segoe UI", 8, "bold"),
            bg="#F1F5F9",
            fg="#334155",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
            command=lambda: self._on_move_column(1),
        ).pack(side=tk.LEFT, padx=(0, 4))

        tk.Button(
            col_actions,
            text="➕ Thêm cột",
            font=("Segoe UI", 8, "bold"),
            bg="#DCFCE7",
            fg="#166534",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
            command=self._on_add_column,
        ).pack(side=tk.LEFT, padx=(0, 4))

        tk.Button(
            col_actions,
            text="➖ Xóa cột",
            font=("Segoe UI", 8, "bold"),
            bg="#FEE2E2",
            fg="#991B1B",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
            command=self._on_remove_column,
        ).pack(side=tk.LEFT)

        tk.Button(
            col_actions,
            text="Chọn tất cả",
            font=("Segoe UI", 8),
            bg="#F8FAFC",
            fg="#475569",
            relief=tk.GROOVE,
            padx=6,
            pady=3,
            cursor="hand2",
            command=lambda: self._set_all_columns(True),
        ).pack(side=tk.RIGHT, padx=(4, 0))

        tk.Button(
            col_actions,
            text="Bỏ chọn hết",
            font=("Segoe UI", 8),
            bg="#F8FAFC",
            fg="#475569",
            relief=tk.GROOVE,
            padx=6,
            pady=3,
            cursor="hand2",
            command=lambda: self._set_all_columns(False),
        ).pack(side=tk.RIGHT)

        # Footer nút hành động chính
        footer = tk.Frame(self, bg="#E2E8F0", padx=14, pady=10)
        footer.pack(fill=tk.X)

        tk.Label(
            footer,
            text="💡 Nhấp đúp vào dòng cột để đổi tên tiêu đề hiển thị; nhấn Space để bật/tắt nhanh.",
            font=("Segoe UI", 8, "italic"),
            fg="#475569",
            bg="#E2E8F0",
            wraplength=270,
            justify=tk.LEFT,
        ).pack(side=tk.LEFT)

        tk.Button(
            footer,
            text="Đóng",
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#334155",
            relief=tk.GROOVE,
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.destroy,
        ).pack(side=tk.RIGHT, padx=(8, 0))

        tk.Button(
            footer,
            text="📥 Xuất Excel Theo Danh Sách Này",
            font=("Segoe UI", 10, "bold"),
            bg="#B91C1C",
            fg="white",
            activebackground="#991B1B",
            activeforeground="white",
            relief=tk.FLAT,
            padx=16,
            pady=6,
            cursor="hand2",
            command=self._on_export_click,
        ).pack(side=tk.RIGHT)

        tk.Button(
            footer,
            text="🖼️ Xuất Ảnh Báo Cáo (PNG)",
            font=("Segoe UI", 10, "bold"),
            bg="#1D4ED8",
            fg="white",
            activebackground="#1E40AF",
            activeforeground="white",
            relief=tk.FLAT,
            padx=14,
            pady=6,
            cursor="hand2",
            command=self._on_export_png_click,
        ).pack(side=tk.RIGHT, padx=(0, 8))

        template_labels = [lbl for _, lbl in sorted(POSTER_TEMPLATE_NAMES.items())]
        init_tpl_lbl = POSTER_TEMPLATE_NAMES.get(
            self.initial_template_id,
            template_labels[0] if template_labels else "",
        )
        self.var_template_label = tk.StringVar(value=init_tpl_lbl)
        self.cbo_template = ttk.Combobox(
            footer,
            textvariable=self.var_template_label,
            values=template_labels,
            state="readonly",
            width=26,
            font=("Segoe UI", 9),
        )
        self.cbo_template.pack(side=tk.RIGHT, padx=(4, 8))

        tk.Label(
            footer,
            text="🎨 Mẫu ảnh:",
            font=("Segoe UI", 9, "bold"),
            fg="#1E293B",
            bg="#E2E8F0",
        ).pack(side=tk.RIGHT)

    def _collect_unit_options(self):
        units = set()
        for r in self.records:
            u = (r.get("vks_thu_ly") or r.get("don_vi_phu_trach") or r.get("tinh_thanh") or "").strip()
            if u:
                units.add(u)
        return ["Tất cả"] + sorted(units)

    def _normalize_filter_to_label(self, raw_filter):
        key = str(raw_filter or "").strip().lower()
        return self._FILTER_ALIASES.get(key, "Tất cả")

    def _get_active_filter_code(self):
        lbl = self.var_filter_label.get()
        return self._label_to_filter_code.get(lbl, "ALL")

    def _get_active_unit_filter(self):
        u = self.var_unit_filter.get().strip()
        return "" if u in ("", "Tất cả") else u

    def _load_presets(self, select_id=None):
        try:
            self.presets = list(get_all_custom_list_presets() or [])
        except Exception as err:
            self.presets = []
            messagebox.showwarning("Lỗi tải mẫu", f"Không thể tải danh sách mẫu có sẵn:\n{err}", parent=self)

        # Học mã filter_type chuẩn từ các mẫu cài sẵn
        for p in self.presets:
            raw_ft = p.get("filter_type", "")
            lbl = self._normalize_filter_to_label(raw_ft)
            if raw_ft:
                self._label_to_filter_code[lbl] = raw_ft

        self.lst_presets.delete(0, tk.END)
        select_idx = 0 if self.presets else None
        for idx, p in enumerate(self.presets):
            is_builtin = bool(p.get("is_builtin", p.get("builtin", False)))
            prefix = "★ " if is_builtin else "📝 "
            self.lst_presets.insert(tk.END, f"{prefix}{p.get('name', 'Mẫu không tên')}")
            if select_id and p.get("id") == select_id:
                select_idx = idx

        if select_idx is not None:
            self.lst_presets.selection_clear(0, tk.END)
            self.lst_presets.selection_set(select_idx)
            self.lst_presets.activate(select_idx)
            self.lst_presets.see(select_idx)
            self._apply_preset(self.presets[select_idx])
        else:
            self._load_default_columns()

    def _load_default_columns(self):
        if self.data_format in ("TIN_BAO", "STANDARDIZED_TIN_BAO"):
            base_cols = COLUMNS_TIN_BAO_35
        elif self.data_format in ("CASE", "CASE_REPORT", "CASE_ENRICHED", "STANDARDIZED_CASE"):
            base_cols = COLUMNS_CASE_24
        else:
            base_cols = COLUMNS_12
        self.columns_state = [
            {"key": k, "label": lbl, "width": int(w or 18), "included": True}
            for k, lbl, w in base_cols
        ]
        self._refresh_columns_tree()

    def _parse_preset_columns(self, raw_cols):
        parsed = []
        for col in (raw_cols or []):
            if isinstance(col, dict):
                k = col.get("key") or col.get("field_key") or ""
                lbl = col.get("label") or col.get("header") or k
                w = int(col.get("width", 18) or 18)
                inc = bool(col.get("included", True))
            elif isinstance(col, (list, tuple)) and len(col) >= 2:
                k = str(col[0])
                lbl = str(col[1])
                w = int(col[2]) if len(col) >= 3 and col[2] else 18
                inc = True
            else:
                continue
            if k:
                parsed.append({"key": k, "label": lbl, "width": w, "included": inc})
        return parsed

    def _apply_preset(self, preset):
        is_builtin = bool(preset.get("is_builtin", preset.get("builtin", False)))
        raw_ft = preset.get("filter_type", "ALL")
        lbl = self._normalize_filter_to_label(raw_ft)
        if raw_ft:
            self._label_to_filter_code[lbl] = raw_ft
        self.var_filter_label.set(lbl)

        if "group_by_unit" in preset:
            self.var_group_by_unit.set(bool(preset.get("group_by_unit")))

        self.ent_title.delete(0, tk.END)
        self.ent_title.insert(0, preset.get("name", "DANH SÁCH THEO YÊU CẦU").upper())

        cols = self._parse_preset_columns(preset.get("columns"))
        if cols:
            self.columns_state = cols
        else:
            self._load_default_columns()

        desc = preset.get("description", "")
        kind_txt = "Mẫu chuyên đề hệ thống" if is_builtin else "Mẫu tự tạo"
        self.lbl_preset_desc.config(
            text=f"{kind_txt} • {len(self.columns_state)} cột • Bộ lọc: {lbl}"
            + (f"\n{desc}" if desc else "")
        )
        self._refresh_columns_tree()
        self._update_preview_count()

    def _on_preset_select(self, event=None):
        sel = self.lst_presets.curselection()
        if not sel:
            return
        idx = sel[0]
        if 0 <= idx < len(self.presets):
            self._apply_preset(self.presets[idx])

    def _refresh_columns_tree(self, select_idx=None):
        self.tree_cols.delete(*self.tree_cols.get_children())
        for idx, col in enumerate(self.columns_state, start=1):
            chk = "☑" if col["included"] else "☐"
            iid = str(idx - 1)
            self.tree_cols.insert(
                "",
                tk.END,
                iid=iid,
                values=(chk, idx, col["key"], col["label"], col["width"]),
            )
        if select_idx is not None and 0 <= select_idx < len(self.columns_state):
            iid = str(select_idx)
            self.tree_cols.selection_set(iid)
            self.tree_cols.focus(iid)
            self.tree_cols.see(iid)

    def _get_selected_col_index(self):
        sel = self.tree_cols.selection()
        if not sel:
            return None
        try:
            idx = int(sel[0])
            return idx if 0 <= idx < len(self.columns_state) else None
        except Exception:
            return None

    def _on_toggle_column(self):
        idx = self._get_selected_col_index()
        if idx is None:
            return
        self.columns_state[idx]["included"] = not self.columns_state[idx]["included"]
        self._refresh_columns_tree(select_idx=idx)

    def _set_all_columns(self, state: bool):
        for col in self.columns_state:
            col["included"] = state
        self._refresh_columns_tree()

    def _on_tree_double_click(self, event):
        region = self.tree_cols.identify("region", event.x, event.y)
        if region != "cell":
            return
        col_id = self.tree_cols.identify_column(event.x)
        if col_id == "#1":
            self._on_toggle_column()
        else:
            self._on_rename_column()

    def _on_rename_column(self):
        idx = self._get_selected_col_index()
        if idx is None:
            messagebox.showinfo("Chưa chọn cột", "Vui lòng chọn một cột trong bảng để đổi tên.", parent=self)
            return
        col = self.columns_state[idx]

        dlg = tk.Toplevel(self)
        dlg.title("✏️ Đổi tên & Độ rộng cột")
        dlg.geometry("420x195")
        dlg.transient(self)
        dlg.configure(bg="#FFFFFF")
        dlg.grab_set()

        tk.Label(dlg, text=f"Mã trường: {col['key']}", font=("Segoe UI", 8, "italic"), fg="#64748B", bg="#FFFFFF").pack(anchor="w", padx=14, pady=(12, 4))
        tk.Label(dlg, text="Tiêu đề cột hiển thị:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF").pack(anchor="w", padx=14)
        ent_lbl = ttk.Entry(dlg, font=("Segoe UI", 9), width=48)
        ent_lbl.insert(0, col["label"])
        ent_lbl.pack(fill=tk.X, padx=14, pady=(2, 8))
        ent_lbl.focus_set()

        w_row = tk.Frame(dlg, bg="#FFFFFF")
        w_row.pack(fill=tk.X, padx=14)
        tk.Label(w_row, text="Độ rộng cột (ký tự):", font=("Segoe UI", 9, "bold"), bg="#FFFFFF").pack(side=tk.LEFT)
        sp_w = ttk.Spinbox(w_row, from_=5, to=100, width=8, font=("Segoe UI", 9))
        sp_w.set(col["width"])
        sp_w.pack(side=tk.LEFT, padx=8)

        def _apply():
            new_lbl = ent_lbl.get().strip()
            if not new_lbl:
                messagebox.showwarning("Thiếu thông tin", "Tiêu đề cột không được để trống.", parent=dlg)
                return
            try:
                new_w = max(5, min(100, int(sp_w.get())))
            except Exception:
                new_w = col["width"]
            col["label"] = new_lbl
            col["width"] = new_w
            dlg.destroy()
            self._refresh_columns_tree(select_idx=idx)

        btn_row = tk.Frame(dlg, bg="#FFFFFF", pady=12)
        btn_row.pack(fill=tk.X, padx=14)
        tk.Button(btn_row, text="Hủy", font=("Segoe UI", 9), command=dlg.destroy, padx=12).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(btn_row, text="Lưu thay đổi", font=("Segoe UI", 9, "bold"), bg="#1D4ED8", fg="white", relief=tk.FLAT, padx=12, command=_apply).pack(side=tk.RIGHT)
        dlg.bind("<Return>", lambda e: _apply())

    def _on_move_column(self, delta: int):
        idx = self._get_selected_col_index()
        if idx is None:
            return
        new_idx = idx + delta
        if not (0 <= new_idx < len(self.columns_state)):
            return
        self.columns_state[idx], self.columns_state[new_idx] = self.columns_state[new_idx], self.columns_state[idx]
        self._refresh_columns_tree(select_idx=new_idx)

    def _on_remove_column(self):
        idx = self._get_selected_col_index()
        if idx is None:
            return
        del self.columns_state[idx]
        next_idx = min(idx, len(self.columns_state) - 1) if self.columns_state else None
        self._refresh_columns_tree(select_idx=next_idx)

    def _collect_available_fields(self):
        seen = {}
        for col_group in (COLUMNS_CASE_24, COLUMNS_TIN_BAO_35, COLUMNS_12):
            for k, lbl, w in col_group:
                if k not in seen:
                    seen[k] = (k, lbl, int(w or 18), "Chuẩn")

        for r in self.records:
            ef = r.get("extra_fields")
            if isinstance(ef, dict):
                for ek in ef.keys():
                    ek_str = str(ek).strip()
                    if ek_str and ek_str not in seen:
                        seen[ek_str] = (ek_str, ek_str, 22, "extra_fields")
            for k in r.keys():
                if k in ("extra_fields",) or str(k).startswith("_"):
                    continue
                if k not in seen:
                    seen[k] = (k, str(k), 20, "Mở rộng")
        return list(seen.values())

    def _on_add_column(self):
        available = self._collect_available_fields()
        existing_keys = {c["key"] for c in self.columns_state}

        dlg = tk.Toplevel(self)
        dlg.title("➕ Thêm Cột Từ Trường Chuẩn & Extra Fields")
        dlg.geometry("560x480")
        dlg.transient(self)
        dlg.configure(bg="#F8FAFC")
        dlg.grab_set()

        tk.Label(
            dlg,
            text="Chọn một hoặc nhiều trường dữ liệu (bao gồm extra_fields trong dữ liệu hiện tại):",
            font=("Segoe UI", 9, "bold"),
            bg="#F8FAFC",
            fg="#1E293B",
        ).pack(anchor="w", padx=12, pady=(10, 6))

        search_row = tk.Frame(dlg, bg="#F8FAFC")
        search_row.pack(fill=tk.X, padx=12, pady=(0, 6))
        tk.Label(search_row, text="Tìm nhanh:", font=("Segoe UI", 9), bg="#F8FAFC").pack(side=tk.LEFT)
        var_q = tk.StringVar()
        ent_q = ttk.Entry(search_row, textvariable=var_q, font=("Segoe UI", 9))
        ent_q.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(6, 0))
        ent_q.focus_set()

        wrap = tk.Frame(dlg, bg="#FFFFFF")
        wrap.pack(fill=tk.BOTH, expand=True, padx=12)
        sb = ttk.Scrollbar(wrap, orient=tk.VERTICAL)
        tv = ttk.Treeview(
            wrap,
            columns=("key", "label", "source", "status"),
            show="headings",
            selectmode="extended",
            yscrollcommand=sb.set,
        )
        sb.config(command=tv.yview)
        tv.heading("key", text="Mã trường")
        tv.heading("label", text="Tên hiển thị mặc định")
        tv.heading("source", text="Nguồn")
        tv.heading("status", text="Trạng thái")
        tv.column("key", width=155, anchor=tk.W)
        tv.column("label", width=200, anchor=tk.W)
        tv.column("source", width=85, anchor=tk.CENTER)
        tv.column("status", width=80, anchor=tk.CENTER)
        tv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        item_map = {}

        def _populate(*_):
            q = var_q.get().strip().lower()
            tv.delete(*tv.get_children())
            item_map.clear()
            for idx, (k, lbl, w, src) in enumerate(available):
                if q and q not in k.lower() and q not in lbl.lower():
                    continue
                iid = str(idx)
                st = "Đã có" if k in existing_keys else "Chưa thêm"
                tv.insert("", tk.END, iid=iid, values=(k, lbl, src, st))
                item_map[iid] = (k, lbl, w)

        var_q.trace_add("write", _populate)
        _populate()

        def _add_selected():
            sel = tv.selection()
            if not sel:
                messagebox.showinfo("Chưa chọn", "Vui lòng chọn ít nhất một trường để thêm.", parent=dlg)
                return
            added = 0
            for iid in sel:
                k, lbl, w = item_map[iid]
                if k not in existing_keys:
                    self.columns_state.append({"key": k, "label": lbl, "width": w, "included": True})
                    existing_keys.add(k)
                    added += 1
            dlg.destroy()
            if added:
                self._refresh_columns_tree(select_idx=len(self.columns_state) - 1)

        btn_row = tk.Frame(dlg, bg="#F8FAFC", pady=10, padx=12)
        btn_row.pack(fill=tk.X)
        tk.Button(btn_row, text="Đóng", font=("Segoe UI", 9), command=dlg.destroy, padx=12).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(
            btn_row,
            text="➕ Thêm các cột đã chọn",
            font=("Segoe UI", 9, "bold"),
            bg="#059669",
            fg="white",
            relief=tk.FLAT,
            padx=12,
            pady=5,
            command=_add_selected,
        ).pack(side=tk.RIGHT)

    def _on_save_new_preset(self):
        selected_cols = [
            (c["key"], c["label"], c["width"])
            for c in self.columns_state
            if c["included"]
        ]
        if not selected_cols:
            messagebox.showwarning("Chưa có cột", "Vui lòng chọn ít nhất 1 cột trước khi lưu mẫu mới.", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("💾 Lưu Mẫu Danh Sách Mới")
        dlg.geometry("430x195")
        dlg.transient(self)
        dlg.configure(bg="#FFFFFF")
        dlg.grab_set()

        tk.Label(dlg, text="Tên mẫu danh sách mới:", font=("Segoe UI", 9, "bold"), bg="#FFFFFF").pack(anchor="w", padx=14, pady=(12, 2))
        ent_name = ttk.Entry(dlg, font=("Segoe UI", 9))
        ent_name.insert(0, self.ent_title.get().strip() or "Mẫu danh sách tùy biến")
        ent_name.pack(fill=tk.X, padx=14, pady=(0, 8))
        ent_name.focus_set()

        tk.Label(dlg, text="Mô tả ngắn (không bắt buộc):", font=("Segoe UI", 9), bg="#FFFFFF").pack(anchor="w", padx=14)
        ent_desc = ttk.Entry(dlg, font=("Segoe UI", 9))
        ent_desc.pack(fill=tk.X, padx=14, pady=(2, 8))

        def _do_save():
            name = ent_name.get().strip()
            if not name:
                messagebox.showwarning("Thiếu tên mẫu", "Vui lòng nhập tên cho mẫu mới.", parent=dlg)
                return
            preset = {
                "id": f"custom_{int(time.time())}",
                "name": name,
                "description": ent_desc.get().strip() or f"Mẫu tự tạo ({len(selected_cols)} cột)",
                "filter_type": self._get_active_filter_code(),
                "columns": selected_cols,
                "group_by_unit": bool(self.var_group_by_unit.get()),
                "is_builtin": False,
            }
            try:
                save_custom_list_preset(preset)
                dlg.destroy()
                self._load_presets(select_id=preset["id"])
                messagebox.showinfo("Đã lưu mẫu", f"Đã lưu mẫu \"{name}\" thành công.", parent=self)
            except Exception as err:
                messagebox.showerror("Lỗi lưu mẫu", f"Không thể lưu mẫu:\n{err}", parent=dlg)

        btn_row = tk.Frame(dlg, bg="#FFFFFF", pady=8, padx=14)
        btn_row.pack(fill=tk.X)
        tk.Button(btn_row, text="Hủy", font=("Segoe UI", 9), command=dlg.destroy, padx=12).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(btn_row, text="Lưu Mẫu", font=("Segoe UI", 9, "bold"), bg="#059669", fg="white", relief=tk.FLAT, padx=12, command=_do_save).pack(side=tk.RIGHT)
        dlg.bind("<Return>", lambda e: _do_save())

    def _on_delete_preset(self):
        sel = self.lst_presets.curselection()
        if not sel:
            messagebox.showinfo("Chưa chọn mẫu", "Vui lòng chọn một mẫu trong danh sách bên trái.", parent=self)
            return
        idx = sel[0]
        preset = self.presets[idx]
        if preset.get("is_builtin", preset.get("builtin", False)):
            messagebox.showinfo("Mẫu hệ thống", "Không thể xóa Danh sách Chuyên đề mặc định của hệ thống.", parent=self)
            return
        if not messagebox.askyesno("Xác nhận xóa", f"Bạn có chắc chắn muốn xóa mẫu \"{preset.get('name', '')}\"?", parent=self):
            return
        try:
            delete_custom_list_preset(preset.get("id"))
            self._load_presets()
        except Exception as err:
            messagebox.showerror("Lỗi xóa mẫu", f"Không thể xóa mẫu:\n{err}", parent=self)

    def _on_load_template_excel(self):
        fpath = filedialog.askopenfilename(
            title="Chọn file Excel mẫu (.xlsx) để nạp cấu trúc cột",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
            parent=self,
        )
        if not fpath:
            return
        try:
            headers = read_template_headers(fpath)
        except Exception as err:
            messagebox.showerror("Lỗi đọc file mẫu", f"Không thể đọc tiêu đề cột từ file mẫu:\n{err}", parent=self)
            return

        if not headers:
            messagebox.showwarning("Không tìm thấy cột", "Không đọc được dòng tiêu đề hợp lệ từ file Excel mẫu.", parent=self)
            return

        self.columns_state = [
            {"key": str(k), "label": str(lbl), "width": int(w or 18), "included": True}
            for k, lbl, w in headers
        ]
        base_name = os.path.splitext(os.path.basename(fpath))[0]
        self.ent_title.delete(0, tk.END)
        self.ent_title.insert(0, base_name.upper())
        self.lbl_preset_desc.config(
            text=f"Đã nạp {len(self.columns_state)} cột từ file mẫu: {os.path.basename(fpath)}"
        )
        self._refresh_columns_tree()

    def _get_filtered_records(self):
        ft = self._get_active_filter_code()
        uf = self._get_active_unit_filter()
        try:
            return list(filter_records_by_preset(self.records, ft, uf) or [])
        except Exception:
            return list(self.records)

    def _update_preview_count(self):
        matched = self._get_filtered_records()
        total = len(self.records)
        self.lbl_preview_count.config(
            text=f"🔎 Khớp bộ lọc: {len(matched):,} / {total:,} bản ghi",
            fg="#166534" if matched else "#991B1B",
            bg="#DCFCE7" if matched else "#FEE2E2",
        )

    def _on_export_click(self):
        selected_cols = [
            (c["key"], c["label"], c["width"])
            for c in self.columns_state
            if c["included"]
        ]
        if not selected_cols:
            messagebox.showwarning("Chưa chọn cột", "Vui lòng chọn ít nhất 1 cột để xuất Excel.", parent=self)
            return

        matched = self._get_filtered_records()
        if not matched:
            if not messagebox.askyesno(
                "Không có bản ghi khớp",
                "Bộ lọc hiện tại không khớp bản ghi nào (0 dòng). Bạn vẫn muốn xuất file Excel chỉ có tiêu đề cột?",
                parent=self,
            ):
                return

        time_str = datetime.now().strftime("%d%m%Y_%Hh%M")
        init_file = f"Danh_Sach_Theo_Yeu_Cau_{time_str}.xlsx"
        out_path = filedialog.asksaveasfilename(
            title="Lưu file Excel Danh sách theo yêu cầu",
            defaultextension=".xlsx",
            initialfile=init_file,
            filetypes=[("Excel Workbook", "*.xlsx")],
            parent=self,
        )
        if not out_path:
            return

        title = self.ent_title.get().strip() or "DANH SÁCH HỒ SƠ THEO YÊU CẦU"
        group_by_unit = bool(self.var_group_by_unit.get())
        unit_filter = self._get_active_unit_filter()

        filter_code = (self._get_active_filter_code() or "").strip().lower()
        preset_id = ""
        preset_filter = ""
        sel = self.lst_presets.curselection()
        if sel and 0 <= sel[0] < len(self.presets):
            p = self.presets[sel[0]]
            preset_id = str(p.get("id") or "").strip().lower()
            preset_filter = str(p.get("filter_type") or "").strip().lower()
        eff_ft = filter_code or preset_filter or preset_id
        is_canh_bao = (
            filter_code == "canh_bao_thoi_hieu"
            or preset_id == "canh_bao_thoi_hieu"
            or preset_filter == "canh_bao_thoi_hieu"
        )
        is_auto_pivot_png = is_canh_bao or eff_ft in ("vu_an_sap_het_thoi_hieu", "vu_an_het_thoi_hieu")
        png_path = ""
        png_err_msg = ""

        try:
            self.config(cursor="watch")
            self.update_idletasks()
            export_custom_list_to_excel(
                matched,
                out_path,
                selected_cols,
                title=title,
                group_by_unit=group_by_unit,
                unit_filter=unit_filter,
                filter_type=eff_ft,
            )
            if hasattr(self.master, "last_exported_excel_by_filter") and isinstance(self.master.last_exported_excel_by_filter, dict):
                self.master.last_exported_excel_by_filter[eff_ft or "__custom__"] = out_path
            if is_auto_pivot_png:
                try:
                    base_dir = self.source_dir or os.path.dirname(os.path.abspath(out_path)) or os.getcwd()
                    img_dir = os.path.join(base_dir, "Anh_Bao_Cao")
                    os.makedirs(img_dir, exist_ok=True)
                    template_id = _template_id_from_label(self.var_template_label.get())
                    slug = _slugify_vi_filename(title, default="Danh_Sach_Canh_Bao_Het_Thoi_Hieu")
                    png_target = os.path.join(
                        img_dir,
                        f"{slug}_M{template_id}_{time_str}.png",
                    )
                    png_records = matched if matched else list(self.records)
                    export_thoi_hieu_summary_png(
                        png_records,
                        png_target,
                        pivot_excel_path=out_path,
                        template_id=template_id,
                        title=title,
                        filter_type=eff_ft,
                        updated_at=getattr(self.master, "last_processed_at", None),
                    )
                    png_path = png_target
                except Exception as png_err:
                    png_err_msg = str(png_err)
        except Exception as err:
            messagebox.showerror("Lỗi xuất Excel", f"Không thể xuất file Excel:\n{err}", parent=self)
            return
        finally:
            try:
                self.config(cursor="")
            except Exception:
                pass

        msg = (
            f"Đã xuất thành công {len(matched):,} bản ghi ({len(selected_cols)} cột) ra file:\n"
            f"{out_path}"
        )
        if is_auto_pivot_png:
            pv_sheet_name = "Pivot_Thoi_Hieu_Tin_Bao" if is_canh_bao else "Pivot_Giai_Doan_VKS"
            msg += f"\n\nFile Excel đã bao gồm 2 sheet: {pv_sheet_name} + Danh_Sach_Theo_Yeu_Cau."
        if png_path:
            if is_auto_pivot_png:
                msg += (
                    "\n\nĐã tự động xuất kèm ảnh báo cáo PNG (lấy số liệu trực tiếp từ PivotTable) "
                    f"vào thư mục Anh_Bao_Cao:\n{png_path}"
                )
            else:
                msg += f"\n\nĐã tự động xuất kèm ảnh báo cáo PNG vào thư mục Anh_Bao_Cao:\n{png_path}"
        elif png_err_msg:
            msg += f"\n\nLưu ý: Không thể tự động xuất kèm ảnh PNG ({png_err_msg})."
        msg += "\n\nBạn có muốn mở file Excel vừa xuất ngay không?"

        open_now = messagebox.askyesno(
            "Xuất danh sách thành công",
            msg,
            parent=self,
        )
        if open_now:
            try:
                os.startfile(out_path)
            except Exception:
                pass

    def _on_export_png_click(self):
        if not self.records:
            messagebox.showwarning(
                "Không có dữ liệu",
                "Không có bản ghi nào để xuất ảnh báo cáo.",
                parent=self,
            )
            return

        template_id = _template_id_from_label(self.var_template_label.get())
        ft_code = self._get_active_filter_code()
        unit_filter = self._get_active_unit_filter()
        title_txt = self.ent_title.get().strip()

        list_name = title_txt
        if not list_name:
            sel = self.lst_presets.curselection()
            if sel and 0 <= sel[0] < len(self.presets):
                list_name = self.presets[sel[0]].get("name", "")
        slug = _slugify_vi_filename(list_name, default="Danh_Sach_Bao_Cao")

        ts = datetime.now().strftime("%d%m%Y_%Hh%M")
        img_dir = os.path.join(self.source_dir or os.getcwd(), "Anh_Bao_Cao")
        os.makedirs(img_dir, exist_ok=True)
        out_path = os.path.join(img_dir, f"{slug}_M{template_id}_{ts}.png")

        try:
            self.config(cursor="watch")
            self.update_idletasks()
            export_thoi_hieu_summary_png(
                self.records,
                out_path,
                template_id=template_id,
                title=title_txt,
                filter_type=ft_code,
                unit_filter=unit_filter,
                updated_at=getattr(self.master, "last_processed_at", None),
            )
        except Exception as err:
            messagebox.showerror("Lỗi xuất ảnh báo cáo", f"Không thể xuất ảnh báo cáo PNG:\n{err}", parent=self)
            return
        finally:
            try:
                self.config(cursor="")
            except Exception:
                pass

        open_now = messagebox.askyesno(
            "Xuất ảnh báo cáo thành công",
            f"Đã xuất ảnh báo cáo tổng hợp (Mẫu {template_id}) vào thư mục Anh_Bao_Cao:\n{out_path}\n\nBạn có muốn mở xem ảnh vừa xuất ngay không?",
            parent=self,
        )
        if open_now:
            try:
                os.startfile(out_path)
            except Exception:
                pass


class PostLoadSelectionDialog(tk.Toplevel):
    """Hộp thoại chờ người dùng chọn Danh sách & Mẫu ảnh sau khi nạp dữ liệu (2-Step Staging)."""

    ALL_OPTION_LABEL = "0. Chuẩn hóa & Đối chiếu toàn bộ dữ liệu (Xuất đầy đủ các sheet)"

    def __init__(
        self,
        parent,
        mode: str,
        records: list[dict],
        file_stats: list[dict],
        presets: list[dict],
        default_preset_id: str = "",
        default_template_id: int = 1,
        on_process_cb=None,
        on_view_only_cb=None,
        on_enrich_units_cb=None,
    ):
        super().__init__(parent)
        self.title("Đã Nạp Dữ Liệu — Chọn Danh Sách & Mẫu Hình Ảnh Để Xử Lý")
        self.geometry("780x530")
        self.minsize(680, 460)
        self.configure(bg="#F8FAFC")
        self.transient(parent)
        self.grab_set()

        self.presets = list(presets or [])
        self.records_ref = records
        self.on_process_cb = on_process_cb
        self.on_view_only_cb = on_view_only_cb
        self.on_enrich_units_cb = on_enrich_units_cb

        hdr = tk.Frame(self, bg="#07172C", padx=18, pady=14)
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr,
            text="⏸️ DỮ LIỆU ĐÃ NẠP VÀO BỘ NHỚ — CHỜ BẠN CHỌN TÁC VỤ",
            font=("Segoe UI", 12, "bold"),
            fg="#FBBF24",
            bg="#07172C",
        ).pack(anchor="w")

        n_files = len(file_stats or [])
        mode_lbl = (
            "Tin báo về tội phạm"
            if mode == "TIN_BAO"
            else ("Hồ sơ bị can" if mode == "DEFENDANT" else "Hồ sơ vụ án")
        )
        tk.Label(
            hdr,
            text=f"Đã nạp {len(records):,} dòng ({mode_lbl}) từ {max(n_files, 1)} nguồn. Phần mềm chưa tự xuất file cho đến khi bạn chọn bên dưới.",
            font=("Segoe UI", 9),
            fg="#E2E8F0",
            bg="#07172C",
        ).pack(anchor="w", pady=(4, 0))

        body = tk.Frame(self, bg="#F8FAFC", padx=20, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="1. Chọn Danh Sách cần xử lý & kết xuất:",
            font=("Segoe UI", 10, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
        ).pack(anchor="w", pady=(0, 6))

        preset_labels = [self.ALL_OPTION_LABEL] + [
            p.get("name", p.get("id", "Danh sách")) for p in self.presets
        ]
        default_lbl = self.ALL_OPTION_LABEL
        if default_preset_id:
            for p in self.presets:
                if str(p.get("id") or "").strip().lower() == default_preset_id.strip().lower():
                    default_lbl = p.get("name", default_lbl)
                    break
        self.var_preset = tk.StringVar(value=default_lbl)
        self.cbo_preset = ttk.Combobox(
            body,
            textvariable=self.var_preset,
            values=preset_labels,
            state="readonly",
            font=("Segoe UI", 10),
        )
        self.cbo_preset.pack(fill=tk.X, pady=(0, 14))

        tk.Label(
            body,
            text="2. Chọn Mẫu Hình Ảnh Báo Cáo (Mẫu 1–8):",
            font=("Segoe UI", 10, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
        ).pack(anchor="w", pady=(0, 6))

        tpl_labels = [lbl for _, lbl in sorted(POSTER_TEMPLATE_NAMES.items())]
        init_tpl_lbl = POSTER_TEMPLATE_NAMES.get(default_template_id, tpl_labels[0] if tpl_labels else "")
        self.var_template = tk.StringVar(value=init_tpl_lbl)
        self.cbo_template = ttk.Combobox(
            body,
            textvariable=self.var_template,
            values=tpl_labels,
            state="readonly",
            font=("Segoe UI", 10),
        )
        self.cbo_template.pack(fill=tk.X, pady=(0, 12))

        self.var_auto_png = tk.BooleanVar(value=True)
        tk.Checkbutton(
            body,
            text="🖼️ Tự động xuất kèm ảnh báo cáo PNG vào thư mục Anh_Bao_Cao\\ (lấy số liệu trực tiếp từ PivotTable)",
            variable=self.var_auto_png,
            font=("Segoe UI", 9, "bold"),
            bg="#F8FAFC",
            fg="#1E3A8A",
            activebackground="#F8FAFC",
        ).pack(anchor="w", pady=(0, 6))

        self.var_filter_subset = tk.BooleanVar(value=False)
        tk.Checkbutton(
            body,
            text="🔎 Chỉ trích lọc các hồ sơ khớp điều kiện chuyên đề (Xuất 2 sheet rút gọn — tắt để giữ nguyên 100% dữ liệu file gốc)",
            variable=self.var_filter_subset,
            font=("Segoe UI", 8),
            bg="#F8FAFC",
            fg="#475569",
            activebackground="#F8FAFC",
        ).pack(anchor="w", pady=(0, 8))

        self.unit_warn_frame = tk.Frame(body, bg="#FEF3C7", padx=10, pady=8, relief=tk.SOLID, bd=1)
        self.lbl_unit_warn = tk.Label(
            self.unit_warn_frame,
            text="",
            font=("Segoe UI", 9, "bold"),
            bg="#FEF3C7",
            fg="#92400E",
            wraplength=470,
            justify=tk.LEFT,
        )
        self.lbl_unit_warn.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.btn_enrich_units = tk.Button(
            self.unit_warn_frame,
            text="🔗 Bù Đắp Đơn Vị VKS",
            font=("Segoe UI", 8, "bold"),
            bg="#D97706",
            fg="white",
            activebackground="#B45309",
            activeforeground="white",
            padx=12,
            pady=5,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._on_enrich_units_click,
        )
        self.btn_enrich_units.pack(side=tk.RIGHT, padx=(8, 0))
        self._refresh_missing_unit_banner()

        # Dải Bồi Đắp Số/Ngày/Cơ Quan TĐC–ĐC từ Sổ Tổng Hợp cũ (đặt ngay trên Dashboard nạp dữ liệu)
        self.tdc_enrich_frame = tk.Frame(body, bg="#ECFDF5", padx=10, pady=8, relief=tk.SOLID, bd=1)
        self.lbl_tdc_info = tk.Label(
            self.tdc_enrich_frame,
            text="",
            font=("Segoe UI", 9, "bold"),
            bg="#ECFDF5",
            fg="#065F46",
            wraplength=470,
            justify=tk.LEFT,
        )
        self.lbl_tdc_info.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.btn_enrich_tdc_dlg = tk.Button(
            self.tdc_enrich_frame,
            text="📋 Bồi Đắp TĐC/ĐC",
            font=("Segoe UI", 8, "bold"),
            bg="#0F766E",
            fg="white",
            activebackground="#115E59",
            activeforeground="white",
            padx=12,
            pady=5,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._on_enrich_tdc_click,
        )
        self.btn_enrich_tdc_dlg.pack(side=tk.RIGHT, padx=(8, 0))
        self._refresh_missing_tdc_banner()

        note = tk.Label(
            body,
            text="💡 Sau khi xử lý xong, bạn vẫn có thể đổi sang Mẫu ảnh khác trên thanh 'Danh sách nhanh' để xuất thêm nhiều ảnh khác nhau từ cùng một số liệu Pivot.",
            font=("Segoe UI", 8, "italic"),
            bg="#EFF6FF",
            fg="#1E40AF",
            padx=10,
            pady=8,
            wraplength=690,
            justify=tk.LEFT,
            relief=tk.SOLID,
            bd=1,
        )
        note.pack(fill=tk.X, pady=(4, 0))

        act = tk.Frame(self, bg="#E2E8F0", padx=18, pady=12)
        act.pack(fill=tk.X, side=tk.BOTTOM)

        tk.Button(
            act,
            text="▶ Bắt Đầu Xử Lý & Xuất Kết Quả",
            font=("Segoe UI", 10, "bold"),
            bg="#15803D",
            fg="white",
            activebackground="#166534",
            activeforeground="white",
            padx=16,
            pady=7,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._on_confirm_process,
        ).pack(side=tk.LEFT, padx=(0, 10))

        tk.Button(
            act,
            text="👁️ Chỉ Nạp Lên Bảng (Chưa Xử Lý Xuất)",
            font=("Segoe UI", 9, "bold"),
            bg="#1E40AF",
            fg="white",
            activebackground="#1E3A8A",
            activeforeground="white",
            padx=12,
            pady=7,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._on_view_only,
        ).pack(side=tk.LEFT)

        tk.Button(
            act,
            text="Đóng",
            font=("Segoe UI", 9),
            bg="#64748B",
            fg="white",
            padx=12,
            pady=7,
            relief=tk.FLAT,
            cursor="hand2",
            command=self.destroy,
        ).pack(side=tk.RIGHT)

    def _refresh_missing_unit_banner(self):
        missing_n = count_missing_unit_records(self.records_ref)
        if missing_n > 0:
            self.lbl_unit_warn.config(
                text=f"⚠️ Có {missing_n:,} vụ chưa xác định Đơn vị VKS (mã cũ/thiếu mã) — Giữ nguyên số lượng vụ khi bù đắp.",
                fg="#92400E",
            )
            self.unit_warn_frame.config(bg="#FEF3C7")
            self.lbl_unit_warn.config(bg="#FEF3C7")
            self.unit_warn_frame.pack(fill=tk.X, pady=(0, 8))
        else:
            self.unit_warn_frame.pack_forget()

    def _on_enrich_units_click(self):
        if self.on_enrich_units_cb:
            self.on_enrich_units_cb(parent_dlg=self, on_done_cb=self._refresh_missing_unit_banner)

    def _refresh_missing_tdc_banner(self):
        is_case = any(
            isinstance(r, dict) and str(r.get("ma_vu_an") or "").strip()
            for r in (self.records_ref or [])
        )
        if not is_case:
            self.tdc_enrich_frame.pack_forget()
            return
        missing_so = sum(
            1 for r in (self.records_ref or [])
            if isinstance(r, dict) and not str(r.get("so_qd_tdc_dc") or "").strip()
        )
        missing_ng = sum(
            1 for r in (self.records_ref or [])
            if isinstance(r, dict) and not str(r.get("ngay_qd_tdc_dc") or "").strip()
        )
        self.lbl_tdc_info.config(
            text=(
                f"📋 Còn {missing_so:,} vụ thiếu Số QĐ TĐC/ĐC ({missing_ng:,} vụ thiếu Ngày) — "
                f"Bồi đắp từ Sổ Tổng Hợp cũ (ưu tiên CQĐT, chỉ điền ô trống)."
            )
        )
        self.tdc_enrich_frame.pack(fill=tk.X, pady=(0, 8))

    def _on_enrich_tdc_click(self):
        legacy_path = filedialog.askopenfilename(
            parent=self,
            title="Chọn file Sổ Tổng Hợp Vụ Án cũ (vd: Tong_hop_Vu_an.xlsx)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not legacy_path:
            return

        from qlahs_app.tdc_lookup import (
            enrich_cases_tdc_from_lookup,
            load_tdc_lookup_from_tong_hop,
        )

        prog = LoadingDialog(self, "Đang quét Sổ Tổng Hợp cũ", "Đang quét streaming Sổ Tổng Hợp cũ (~1 phút lần đầu)...")

        def _worker():
            try:
                lookup = load_tdc_lookup_from_tong_hop(
                    legacy_path,
                    prefer_source="CQĐT",
                    progress_cb=lambda t, s: self.after(
                        0,
                        lambda tt=t, ss=s: prog.update_message(tt, ss) if prog.winfo_exists() else None,
                    ),
                )
                stats = enrich_cases_tdc_from_lookup(
                    self.records_ref,
                    lookup,
                    overwrite=False,
                    overwrite_vks_with_cqdt=True,
                )

                def _done():
                    prog.close()
                    self._refresh_missing_tdc_banner()
                    play_startup_sound()
                    messagebox.showinfo(
                        "Hoàn tất bồi đắp TĐC/ĐC",
                        (
                            f"Đã tra cứu {len(lookup):,} mã vụ án từ sổ tổng hợp cũ.\n"
                            f"(Ưu tiên CQĐT — tự ghi đè QĐ VKS khi có CQĐT)\n\n"
                            f"• Số vụ khớp mã: {stats['matched_cases']:,}/{stats['total_records']:,}\n"
                            f"• Ghi đè QĐ VKS bằng CQĐT: {stats['overwritten_vks']:,}\n"
                            f"• Cập nhật Số QĐ TĐC/ĐC: {stats['filled_so_qd']:,}\n"
                            f"• Cập nhật Ngày QĐ TĐC/ĐC: {stats['filled_ngay_qd']:,}\n"
                            f"• Cập nhật Cơ quan ra QĐ: {stats['filled_co_quan']:,}"
                        ),
                        parent=self,
                    )

                self.after(0, _done)
            except Exception as exc:
                def _err(e=exc):
                    prog.close()
                    messagebox.showerror(
                        "Lỗi đọc file tổng hợp cũ",
                        f"Không thể đọc file đã chọn:\n{e}",
                        parent=self,
                    )

                self.after(0, _err)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_confirm_process(self):
        chosen = self.var_preset.get()
        selected_preset = None
        if chosen != self.ALL_OPTION_LABEL:
            for p in self.presets:
                if p.get("name", p.get("id", "")) == chosen:
                    selected_preset = p
                    break
        tpl_id = _template_id_from_label(self.var_template.get())
        auto_png = bool(self.var_auto_png.get())
        filter_subset = bool(self.var_filter_subset.get())
        self.destroy()
        if self.on_process_cb:
            self.on_process_cb(selected_preset, tpl_id, auto_png, filter_subset)

    def _on_view_only(self):
        self.destroy()
        if self.on_view_only_cb:
            self.on_view_only_cb()


class QLAHSApp(tk.Tk):
    def __init__(self):
        super().__init__()
        # Cập nhật tiêu đề theo yêu cầu
        self.title("VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH - Hệ thống Chuẩn hóa & Đối chiếu QLAHS (Version 2.1)")
        self.geometry("1400x820")
        self.minsize(1100, 680)
        self.configure(bg="#F8FAFC")

        # Cài đặt biểu tượng cửa sổ nếu có file logo_vks.ico
        icon_path = get_resource_path("logo_vks.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.data_format = "DEFENDANT"
        self.records = []
        self.last_input_dir = ""
        self.last_processed_at = None
        self.last_exported_excel_by_filter = {}
        self._search_job = None
        self.kpi_titles = {}
        self.kpi_cards = {}
        self._setup_styles()
        self._build_ui()

    def _log_async_error(self, context_title, err, tb_text=""):
        """Ghi nhận ngoại lệ vào debug_errors.log kèm timestamp và traceback (không ghi dữ liệu nhạy cảm)."""
        try:
            ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            log_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "debug_errors.log")
            with open(log_path, "a", encoding="utf-8") as fp:
                fp.write(f"[{ts}] [{context_title}] {type(err).__name__}: {err}\n")
                if tb_text:
                    fp.write(tb_text.rstrip() + "\n")
                fp.write("-" * 80 + "\n")
        except Exception:
            pass
    def run_async_task(self, title, loading_msg, worker_fn, on_success, on_error=None):
        """Chạy tác vụ nặng ở luồng phụ (Thread) an toàn tuyệt đối qua Queue với Loading Bar."""
        dlg = LoadingDialog(self, title=str(title), message=str(loading_msg))
        dlg.update()
        self.update()

        task_queue = queue.Queue()

        def _worker_thread():
            try:
                def progress_cb(msg, sub=None):
                    task_queue.put(("progress", msg, sub))

                result = worker_fn(progress_cb)
                task_queue.put(("done", result))
            except Exception as e:
                task_queue.put(("error", e, traceback.format_exc()))

        def _check_queue():
            try:
                while True:
                    item = task_queue.get_nowait()
                    msg_type = item[0]
                    if msg_type == "progress":
                        dlg.update_message(item[1], item[2])
                    elif msg_type == "done":
                        try:
                            dlg.close()
                        except Exception:
                            pass
                        self.update_idletasks()
                        try:
                            on_success(item[1])
                        except Exception as ex:
                            self._log_async_error(str(title), ex, traceback.format_exc())
                            messagebox.showerror("Lỗi hiển thị", f"Không thể cập nhật giao diện:\n{ex}")
                        return
                    elif msg_type == "error":
                        dlg.close()
                        err = item[1]
                        tb_text = item[2] if len(item) > 2 else ""
                        self._log_async_error(str(title), err, tb_text)
                        if on_error:
                            on_error(err)
                        else:
                            messagebox.showerror("Thông báo lỗi", f"Quá trình xử lý dữ liệu gặp lỗi:\n{err}")
                        return
            except queue.Empty:
                pass

            self.after(40, _check_queue)

        threading.Thread(target=_worker_thread, daemon=True).start()
        self.after(40, _check_queue)

    def _setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")

        # Style Treeview Headings: Deep Red với chữ vàng/trắng nổi bật
        style.configure(
            "Treeview.Heading",
            background="#8B0000",
            foreground="#FEF08A",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT,
            padding=[4, 6]
        )
        style.map(
            "Treeview.Heading",
            background=[("active", "#991B1B"), ("pressed", "#450A0A")]
        )

        # Style Notebook Tabs: Phong cách Đỏ - Vàng VKS
        style.configure("TNotebook", background="#FFFBEB", borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=("Segoe UI", 10, "bold"),
            padding=[20, 8],
            background="#FEF3C7",
            foreground="#7F1D1D"
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#8B0000"), ("active", "#F59E0B")],
            foreground=[("selected", "#FEF08A"), ("active", "#450A0A")]
        )

        # Style Treeview Rows
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=26, borderwidth=1, relief=tk.SOLID)
        style.map("Treeview", background=[("selected", "#FEE2E2")], foreground=[("selected", "#7F1D1D")])

    def _build_fallback_logo(self, parent):
        box = tk.Frame(parent, bg="#991B1B", width=48, height=48, relief=tk.RAISED, bd=2)
        box.pack(side=tk.LEFT, padx=(0, 12))
        box.pack_propagate(False)
        tk.Label(box, text="⚖", font=("Segoe UI", 20, "bold"), fg="#FEF08A", bg="#991B1B").pack(expand=True)

    def _build_ui(self):
        # 1. Header chủ đề VKSND TP. HỒ CHÍ MINH (Tone Đỏ Đô - Vàng Kim)
        header = tk.Frame(self, bg="#8B0000", height=76)
        header.pack(fill=tk.X)

        header_content = tk.Frame(header, bg="#8B0000")
        header_content.pack(fill=tk.BOTH, expand=True, padx=16, pady=6)

        # Đường viền nhấn Vàng Kim 3px ở đáy Header
        header_accent = tk.Frame(self, bg="#F59E0B", height=3)
        header_accent.pack(fill=tk.X)

        # Logo / Hình ảnh Trụ sở VKSND TP. Hồ Chí Minh
        logo_img_path = get_resource_path("logo_header_vksnd_tphcm.png")
        if os.path.exists(logo_img_path):
            try:
                self.header_logo_img = tk.PhotoImage(file=logo_img_path)
                logo_lbl = tk.Label(
                    header_content,
                    image=self.header_logo_img,
                    bg="#8B0000",
                    relief=tk.SOLID,
                    bd=1,
                    highlightbackground="#F59E0B",
                    highlightthickness=2
                )
                logo_lbl.pack(side=tk.LEFT, padx=(0, 12))
            except Exception:
                self._build_fallback_logo(header_content)
        else:
            self._build_fallback_logo(header_content)

        # Khối tiêu đề
        title_box = tk.Frame(header_content, bg="#8B0000")
        title_box.pack(side=tk.LEFT, fill=tk.Y)

        tk.Label(
            title_box,
            text="VIỆN KIỂM SÁT NHÂN DÂN THÀNH PHỐ HỒ CHÍ MINH",
            font=("Segoe UI", 11, "bold"),
            fg="#FDE68A",
            bg="#8B0000",
        ).pack(anchor=tk.W)

        tk.Label(
            title_box,
            text="HỆ THỐNG TỔNG HỢP & XỬ LÝ DỮ LIỆU QLAHS (VERSION 2.1)",
            font=("Segoe UI", 14, "bold"),
            fg="#FFFFFF",
            bg="#8B0000",
        ).pack(anchor=tk.W)

        tk.Label(
            title_box,
            text="Tác giả: Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM  •  Trợ lý: Trần Huỳnh Minh Trí  •  Phiên bản v2.1 Offline",
            font=("Segoe UI", 8, "italic"),
            fg="#FEF08A",
            bg="#8B0000",
        ).pack(anchor=tk.W, pady=(2, 0))

        # Khối huy hiệu & châm ngôn ngành bên phải
        right_box = tk.Frame(header_content, bg="#8B0000")
        right_box.pack(side=tk.RIGHT, fill=tk.Y)

        tk.Label(
            right_box,
            text="BẢO MẬT OFFLINE 100%",
            font=("Segoe UI", 8, "bold"),
            fg="#FEF08A",
            bg="#7F1D1D",
            padx=8,
            pady=2,
            relief=tk.FLAT
        ).pack(anchor=tk.E, pady=(0, 4))

        tk.Label(
            right_box,
            text="★ CÔNG MINH - CHÍNH TRỰC - KHÁCH QUAN - THẬN TRỌNG - KHIÊM TỐN ★",
            font=("Segoe UI", 9, "bold"),
            fg="#FEF08A",
            bg="#991B1B",
            padx=10,
            pady=3,
            relief=tk.GROOVE,
        ).pack(anchor=tk.E)

        # Đồng hồ hiển thị giờ & ngày tháng năm thời gian thực
        self.lbl_header_clock = tk.Label(
            right_box,
            text="",
            font=("Segoe UI", 9, "bold"),
            fg="#FEF08A",
            bg="#7F1D1D",
            padx=10,
            pady=2,
            relief=tk.FLAT,
        )
        self.lbl_header_clock.pack(anchor=tk.E, pady=(4, 0))
        self._update_header_clock()

        # 2. THANH BẢN QUYỀN CHÂN TRANG (Footer Bar) - Ghim cố định đáy ứng dụng trước khi chia Sidebar + Workspace
        footer_bar = tk.Frame(self, bg="#450A0A", padx=16, pady=4, relief=tk.RIDGE, bd=1)
        footer_bar.pack(side=tk.BOTTOM, fill=tk.X)

        tk.Label(
            footer_bar,
            text="© Bản quyền phần mềm Chuẩn hóa & Đối chiếu QLAHS Offline | VKSND TP.HCM",
            font=("Segoe UI", 8),
            fg="#FDE68A",
            bg="#450A0A",
        ).pack(side=tk.LEFT)

        self.lbl_footer_author = tk.Label(
            footer_bar,
            text=f"Phát triển bởi: {CURRENT_CONFIG.get('author_title', 'Trần Văn Khoa - Kiểm tra viên / VKSND TP.HCM')}  •  Trợ lý: Trần Huỳnh Minh Trí",
            font=("Segoe UI", 8, "italic"),
            fg="#FBBF24",
            bg="#450A0A",
        )
        self.lbl_footer_author.pack(side=tk.RIGHT)

        # 3. KHUNG THÂN CHÍNH: SIDEBAR TRÁI (ĐỎ SẪM) + VÙNG LÀM VIỆC PHẢI (KEM ẤM)
        body_container = tk.Frame(self, bg="#FFFBEB")
        body_container.pack(fill=tk.BOTH, expand=True)

        sidebar = tk.Frame(body_container, bg="#450A0A", width=236)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        def _add_sidebar_section(parent_sb, label_text, top_pad=10):
            tk.Label(
                parent_sb,
                text=label_text,
                font=("Segoe UI", 8, "bold"),
                fg="#FDE68A",
                bg="#450A0A",
                anchor="w",
                padx=14,
            ).pack(fill=tk.X, pady=(top_pad, 4))

        def _add_sidebar_btn(parent_sb, text, command, bg="#450A0A", fg="#FEF3C7", hover_bg="#7F1D1D", bold=False):
            btn = tk.Button(
                parent_sb,
                text=text,
                font=("Segoe UI", 9, "bold" if bold else "normal"),
                bg=bg,
                fg=fg,
                activebackground=hover_bg,
                activeforeground="#FFFFFF",
                anchor="w",
                padx=14,
                pady=8,
                relief=tk.FLAT,
                bd=0,
                cursor="hand2",
                command=command,
            )
            btn.pack(fill=tk.X, padx=8, pady=2)
            btn.bind("<Enter>", lambda _e, b=btn, hb=hover_bg: b.config(bg=hb))
            btn.bind("<Leave>", lambda _e, b=btn, ob=bg: b.config(bg=ob))
            return btn

        def _add_sidebar_divider(parent_sb):
            tk.Frame(parent_sb, bg="#7F1D1D", height=1).pack(fill=tk.X, padx=12, pady=8)

        # Group 1: HỒ SƠ QLAHS (3 nút gộp tinh gọn)
        _add_sidebar_section(sidebar, "HỒ SƠ QLAHS", top_pad=14)
        _add_sidebar_btn(sidebar, "📂  Nạp & Hợp Nhất Dữ Liệu", self._open_load_hub, bg="#991B1B", fg="#FFFFFF", hover_bg="#B91C1C", bold=True)
        _add_sidebar_btn(sidebar, "📊  Phân Tích & Trích Yếu", self._open_analysis_hub, bg="#450A0A", fg="#FEF08A", hover_bg="#7F1D1D", bold=True)
        _add_sidebar_btn(sidebar, "⚡  Xuất Báo Cáo & Poster", self._open_export_hub, bg="#B45309", fg="#FFFFFF", hover_bg="#D97706", bold=True)

        # Group 2: CHUYÊN ĐỀ ĐỘC LẬP (Luồng B - Giữ nguyên)
        _add_sidebar_divider(sidebar)
        _add_sidebar_section(sidebar, "CHUYÊN ĐỀ ĐỘC LẬP", top_pad=2)
        _add_sidebar_btn(sidebar, "⏱️  Tổng Hợp Quá Hạn", self.on_overdue_summary, bg="#991B1B", fg="#FEF08A", hover_bg="#B91C1C", bold=True)
        _add_sidebar_btn(sidebar, "📁  Hồ Sơ KS Điện Tử", self.on_hsksdt, bg="#7F1D1D", fg="#FDE68A", hover_bg="#991B1B", bold=True)
        self.btn_enrich_tdc = _add_sidebar_btn(sidebar, "📋  Bồi Đắp TĐC/ĐC", self.on_enrich_tdc_from_legacy, bg="#7F1D1D", fg="#FEF08A", hover_bg="#991B1B", bold=True)

        # Group 3: HỆ THỐNG (ghim ở đáy Sidebar)
        sidebar_bottom = tk.Frame(sidebar, bg="#450A0A")
        sidebar_bottom.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 10))
        _add_sidebar_divider(sidebar_bottom)
        _add_sidebar_section(sidebar_bottom, "HỆ THỐNG", top_pad=2)
        self.btn_dashboard = None
        sys_row = tk.Frame(sidebar_bottom, bg="#450A0A")
        sys_row.pack(fill=tk.X, padx=8, pady=2)

        btn_settings = tk.Button(
            sys_row,
            text="⚙️  Cài Đặt Quy Tắc",
            font=("Segoe UI", 9, "normal"),
            bg="#450A0A",
            fg="#FDE68A",
            activebackground="#7F1D1D",
            activeforeground="#FFFFFF",
            anchor="w",
            padx=14,
            pady=8,
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
            command=self.on_open_settings,
        )
        btn_settings.pack(side=tk.LEFT, fill=tk.X, expand=True)
        btn_settings.bind("<Enter>", lambda _e, b=btn_settings: b.config(bg="#7F1D1D"))
        btn_settings.bind("<Leave>", lambda _e, b=btn_settings: b.config(bg="#450A0A"))

        self.btn_sound_test = tk.Button(
            sys_row,
            text="🔊",
            font=("Segoe UI", 10, "normal"),
            bg="#450A0A",
            fg="#FDE68A",
            activebackground="#7F1D1D",
            activeforeground="#FFFFFF",
            padx=8,
            pady=8,
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
            command=lambda: play_startup_sound(force=True),
        )
        self.btn_sound_test.pack(side=tk.RIGHT, padx=(2, 0))
        self.btn_sound_test.bind("<Enter>", lambda _e, b=self.btn_sound_test: b.config(bg="#7F1D1D"))
        self.btn_sound_test.bind("<Leave>", lambda _e, b=self.btn_sound_test: b.config(bg="#450A0A"))

        # VÙNG LÀM VIỆC CHÍNH BÊN PHẢI (Warm Cream)
        workspace = tk.Frame(body_container, bg="#FFFBEB")
        workspace.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 4. THANH THẺ KPI TỔNG HỢP (5 Khối trực quan)
        kpi_bar = tk.Frame(workspace, bg="#FFFBEB", pady=8, padx=12)
        kpi_bar.pack(fill=tk.X)

        self.kpi_cards = {}
        cards_config = [
            ("total", "TỔNG SỐ ÁN QUẢN LÝ", "#EFF6FF", "#3B82F6", "#1E40AF", "0 vụ án"),
            ("cases", "⚠️ ĐÃ HẾT THỜI HIỆU (Đ.230)", "#FEF2F2", "#EF4444", "#991B1B", "0 vụ án"),
            ("provinces", "🔴 KHẨN CẤP (≤ 15 NGÀY)", "#FFFBEB", "#F59E0B", "#B45309", "0 vụ án"),
            ("stages", "⏸️ TẠM ĐÌNH CHỈ / ĐÌNH CHỈ", "#F5F3FF", "#8B5CF6", "#6B21A8", "0 vụ án"),
            ("status", "⚖️ PHÂN BỔ GIAI ĐOẠN", "#ECFDF5", "#10B981", "#047857", "Chưa có"),
        ]

        for key, title, bg_col, border_col, text_col, init_val in cards_config:
            c_frame = tk.Frame(kpi_bar, bg=bg_col, relief=tk.SOLID, bd=1, highlightbackground=border_col, highlightthickness=1)
            c_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4, ipady=3)

            title_lbl = tk.Label(
                c_frame,
                text=title,
                font=("Segoe UI", 8, "bold"),
                fg=text_col,
                bg=bg_col
            )
            title_lbl.pack(anchor=tk.W, padx=8, pady=(2, 0))
            self.kpi_titles[key] = title_lbl

            val_lbl = tk.Label(
                c_frame,
                text=init_val,
                font=("Segoe UI", 12 if key in ("total", "cases", "provinces") else 9, "bold"),
                fg=text_col,
                bg=bg_col
            )
            val_lbl.pack(anchor=tk.W, padx=8, pady=(0, 2))
            self.kpi_cards[key] = val_lbl

        # 5. Dải chọn nhanh Danh sách chuyên đề & Mẫu ảnh báo cáo (gọn 1 thanh sạch sẽ)
        toolbar_wrap = tk.Frame(workspace, bg="#FFFDF7", pady=6, padx=12, relief=tk.SOLID, bd=1, highlightbackground="#F59E0B", highlightthickness=1)
        toolbar_wrap.pack(fill=tk.X, padx=16, pady=(0, 6))

        quick_bar = tk.Frame(toolbar_wrap, bg="#FFFDF7")
        quick_bar.pack(fill=tk.X)

        tk.Label(
            quick_bar,
            text="📋 Danh sách nhanh:",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFDF7",
            fg="#7F1D1D",
        ).pack(side=tk.LEFT)

        try:
            self._quick_presets = list(get_all_custom_list_presets() or [])
        except Exception:
            self._quick_presets = []
        quick_preset_names = [p.get("name", p.get("id", "Mẫu")) for p in self._quick_presets]
        default_preset_name = quick_preset_names[0] if quick_preset_names else ""
        for p in self._quick_presets:
            if str(p.get("id", "")).strip().lower() == "canh_bao_thoi_hieu":
                default_preset_name = p.get("name", default_preset_name)
                break

        self.var_quick_preset = tk.StringVar(value=default_preset_name)
        self.cbo_quick_preset = ttk.Combobox(
            quick_bar,
            textvariable=self.var_quick_preset,
            values=quick_preset_names,
            state="readonly",
            width=36,
            font=("Segoe UI", 9),
        )
        self.cbo_quick_preset.pack(side=tk.LEFT, padx=(6, 10))

        tk.Label(
            quick_bar,
            text="🎨 Mẫu ảnh:",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFDF7",
            fg="#7F1D1D",
        ).pack(side=tk.LEFT)

        quick_tpl_labels = [lbl for _, lbl in sorted(POSTER_TEMPLATE_NAMES.items())]
        self.var_quick_template = tk.StringVar(value=quick_tpl_labels[0] if quick_tpl_labels else "")
        self.cbo_quick_template = ttk.Combobox(
            quick_bar,
            textvariable=self.var_quick_template,
            values=quick_tpl_labels,
            state="readonly",
            width=26,
            font=("Segoe UI", 9),
        )
        self.cbo_quick_template.pack(side=tk.LEFT, padx=(6, 10))

        tk.Button(
            quick_bar,
            text="📥 Mở / Xuất Danh Sách",
            font=("Segoe UI", 9, "bold"),
            bg="#EA580C",
            fg="white",
            activebackground="#C2410C",
            activeforeground="white",
            padx=10,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self.on_quick_export_list,
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            quick_bar,
            text="🖼️ Xuất Ảnh Theo Mẫu",
            font=("Segoe UI", 9, "bold"),
            bg="#1D4ED8",
            fg="white",
            activebackground="#1E40AF",
            activeforeground="white",
            padx=10,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self.on_quick_export_png,
        ).pack(side=tk.LEFT)

        status_row = tk.Frame(toolbar_wrap, bg="#FFFDF7")
        status_row.pack(fill=tk.X, pady=(4, 0))

        self.lbl_status = tk.Label(
            status_row,
            text="Hệ thống sẵn sàng xử lý dữ liệu hồ sơ vụ án - bị can.",
            font=("Segoe UI", 9, "italic"),
            bg="#FFFDF7",
            fg="#78350F",
        )
        self.lbl_status.pack(side=tk.LEFT)

        # 6. Notebook gồm 2 Tab chính: Tab Bảng dữ liệu chuẩn hóa và Tab Pivot Table
        self.notebook = ttk.Notebook(workspace)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 8))

        # Tab 1: Danh sách chuẩn hóa
        self.tab_table = tk.Frame(self.notebook, bg="#FFFDF7")
        self.notebook.add(self.tab_table, text="📋 Danh Sách Hồ Sơ Vụ Án Chuẩn Hóa")
        self._build_table_tab(self.tab_table)

        # Tab 2: Bảng Pivot Table Tổng hợp Điều hành
        self.tab_pivot = tk.Frame(self.notebook, bg="#FFFDF7")
        self.notebook.add(self.tab_pivot, text="📊 Bảng Pivot Table Ma Trận Điều Hành Lãnh Đạo")
        self._build_pivot_tab(self.tab_pivot)

    def _build_table_tab(self, parent):
        # Thanh tìm kiếm & lọc nhanh màu sắc sinh động
        filter_bar = tk.Frame(parent, bg="#F0FDF4", pady=6, padx=12, relief=tk.GROOVE, bd=1)
        filter_bar.pack(fill=tk.X)

        tk.Label(filter_bar, text="🔍 Tìm kiếm:", font=("Segoe UI", 9, "bold"), fg="#166534", bg="#F0FDF4").pack(side=tk.LEFT, padx=(0, 4))
        self.search_var = tk.StringVar()
        def _on_search_change(*args):
            if self._search_job is not None:
                self.after_cancel(self._search_job)
            self._search_job = self.after(200, self.refresh_views)
        self.search_var.trace_add("write", _on_search_change)
        entry_search = tk.Entry(filter_bar, textvariable=self.search_var, width=24, font=("Segoe UI", 9))
        entry_search.pack(side=tk.LEFT, padx=(0, 14))

        tk.Label(filter_bar, text="🏛️ Tỉnh/Thành:", font=("Segoe UI", 9, "bold"), fg="#075985", bg="#F0FDF4").pack(side=tk.LEFT, padx=(0, 4))
        self.prov_filter_var = tk.StringVar(value="Tất cả")
        self.cbo_prov = ttk.Combobox(filter_bar, textvariable=self.prov_filter_var, state="readonly", width=16)
        self.cbo_prov["values"] = ["Tất cả"]
        self.cbo_prov.bind("<<ComboboxSelected>>", lambda e: self.refresh_views())
        self.cbo_prov.pack(side=tk.LEFT, padx=(0, 14))

        tk.Label(filter_bar, text="⚖️ Giai đoạn:", font=("Segoe UI", 9, "bold"), fg="#0f766e", bg="#F0FDF4").pack(side=tk.LEFT, padx=(0, 4))
        self.stage_filter_var = tk.StringVar(value="Tất cả")
        self.cbo_stage = ttk.Combobox(filter_bar, textvariable=self.stage_filter_var, state="readonly", width=13)
        self.cbo_stage["values"] = ["Tất cả", "Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm"]
        self.cbo_stage.bind("<<ComboboxSelected>>", lambda e: self.refresh_views())
        self.cbo_stage.pack(side=tk.LEFT, padx=(0, 14))

        tk.Label(filter_bar, text="🏷️ Trạng thái:", font=("Segoe UI", 9, "bold"), fg="#9a3412", bg="#F0FDF4").pack(side=tk.LEFT, padx=(0, 4))
        self.status_filter_var = tk.StringVar(value="Tất cả")
        self.cbo_status = ttk.Combobox(filter_bar, textvariable=self.status_filter_var, state="readonly", width=13)
        self.cbo_status["values"] = ["Tất cả", "Đình nã", "Truy nã", "Tạm đình chỉ"]
        self.cbo_status.bind("<<ComboboxSelected>>", lambda e: self.refresh_views())
        self.cbo_status.pack(side=tk.LEFT)

        # Bảng Treeview 12 cột
        table_frame = tk.Frame(parent, bg="#FFFFFF")
        table_frame.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        cols = [k for k, _, _ in COLUMNS_12]
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=20)

        # Cấu hình màu sắc hàng (Dòng chẵn / lẻ và màu trạng thái)
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.tag_configure("odd", background="#F8FAFC")
        self.tree.tag_configure("dinh_na", foreground="#B45309")
        self.tree.tag_configure("truy_na", foreground="#DC2626")
        self.tree.tag_configure("sap_het_thoi_hieu", foreground="#DC2626", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("tag_khan_cap", background="#FEE2E2", foreground="#991B1B", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("tag_rat_gap", background="#FEF3C7", foreground="#92400E", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("tag_sap_het", background="#FEF9C3", foreground="#854D0E")

        for key, title, width in COLUMNS_12:
            self.tree.heading(key, text=title)
            anchor = tk.CENTER if key in ("stt", "tinh_thanh", "giai_doan", "ngay_sinh", "trang_thai") else tk.W
            self.tree.column(key, width=width, anchor=anchor)

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

    def _build_pivot_tab(self, parent):
        # Khung thanh điều khiển Pivot
        p_ctrl = tk.Frame(parent, bg="#EFF6FF", pady=8, padx=12, relief=tk.GROOVE, bd=1)
        p_ctrl.pack(fill=tk.X)

        tk.Label(
            p_ctrl,
            text="CHẾ ĐỘ XEM PIVOT:",
            font=("Segoe UI", 10, "bold"),
            fg="#1E40AF",
            bg="#EFF6FF"
        ).pack(side=tk.LEFT, padx=(0, 8))

        self.cbo_pivot_mode = ttk.Combobox(
            p_ctrl,
            state="readonly",
            values=[
                "🏛️ 1. MA TRẬN TIẾN ĐỘ: Đơn Vị VKS × Giai Đoạn Tố Tụng (Điều Tra, Truy Tố, Xét Xử)",
                "🚨 2. MA TRẬN RỦI RO: Đơn Vị VKS × Cảnh Báo Thời Hiệu TNHS & Quá Hạn (Đ.230)",
                "👑 3. BÁO CÁO TOÀN DIỆN 360°: Tổng Quan Điều Hành Lãnh Đạo Viện",
                "👤 4. PHÂN CÔNG NGHIỆP VỤ: Kiểm Sát Viên × Trạng Thái Vụ Án",
                "⚖️ 5. PHÂN LOẠI TỘI PHẠM: Đơn Vị VKS × Tính Chất Tội (Ít NT, NT, RNT, ĐBNT)"
            ],
            width=65,
            font=("Segoe UI", 9, "bold")
        )
        self.cbo_pivot_mode.current(0)
        self.cbo_pivot_mode.pack(side=tk.LEFT, padx=(0, 15))
        self.cbo_pivot_mode.bind("<<ComboboxSelected>>", lambda e: self.refresh_views())

        self.lbl_pivot_desc = tk.Label(
            p_ctrl,
            text="Tự động trích xuất và tổng hợp số liệu ma trận Pivot phục vụ báo cáo lãnh đạo Viện.",
            font=("Segoe UI", 9, "italic"),
            fg="#475569",
            bg="#EFF6FF"
        )
        self.lbl_pivot_desc.pack(side=tk.LEFT)

        # Bảng Treeview ma trận Pivot
        pivot_table_frame = tk.Frame(parent, bg="#FFFFFF")
        pivot_table_frame.pack(fill=tk.BOTH, expand=True, padx=4, pady=6)

        self.pivot_tree = ttk.Treeview(pivot_table_frame, show="headings", height=18)
        self.pivot_tree.tag_configure("p_even", background="#FFFFFF")
        self.pivot_tree.tag_configure("p_odd", background="#F0FDF4")
        self.pivot_tree.tag_configure("p_total", background="#FEF3C7", font=("Segoe UI", 9, "bold"))

        p_vsb = ttk.Scrollbar(pivot_table_frame, orient="vertical", command=self.pivot_tree.yview)
        p_hsb = ttk.Scrollbar(pivot_table_frame, orient="horizontal", command=self.pivot_tree.xview)
        self.pivot_tree.configure(yscrollcommand=p_vsb.set, xscrollcommand=p_hsb.set)

        self.pivot_tree.grid(row=0, column=0, sticky="nsew")
        p_vsb.grid(row=0, column=1, sticky="ns")
        p_hsb.grid(row=1, column=0, sticky="ew")
        pivot_table_frame.grid_rowconfigure(0, weight=1)
        pivot_table_frame.grid_columnconfigure(0, weight=1)

    def apply_columns_config(self):
        is_enriched = (self.data_format == "CASE_ENRICHED")
        is_tin_bao = (self.data_format in ("TIN_BAO", "STANDARDIZED_TIN_BAO"))
        is_reconcile = bool(self.records and any(r.get("nguon_du_lieu") for r in self.records)) and not is_enriched
        is_case = (self.data_format in ("CASE", "CASE_REPORT", "CASE_ENRICHED", "STANDARDIZED_CASE") or (is_reconcile and not is_tin_bao))

        if is_enriched:
            cols_def = COLUMNS_CASE_27
        elif is_tin_bao and is_reconcile:
            cols_def = COLUMNS_TIN_BAO_RECONCILE_36
        elif is_tin_bao:
            cols_def = COLUMNS_TIN_BAO_35
        elif is_reconcile:
            cols_def = COLUMNS_CASE_27
        elif is_case:
            cols_def = COLUMNS_CASE_24
        else:
            cols_def = COLUMNS_12

        cols = [k for k, _, _ in cols_def]
        self.tree["columns"] = cols
        for key, title, width in cols_def:
            self.tree.heading(key, text=title)
            anchor = tk.CENTER if key in (
                "stt", "nguon_du_lieu", "tinh_thanh", "giai_doan", "ngay_sinh", "so_cccd", "so_qd_khoi_to",
                "ngay_qd_khoi_to", "ngay_tiep_nhan", "thoi_han_giai_quyet", "ngay_het_thoi_hieu",
                "so_ngay_con_lai", "muc_do_khan_cap", "canh_bao_thoi_hieu", "canh_bao_chi_tiet_thoi_hieu",
                "so_ngay_con_lai_thoi_hieu", "so_thu_ly", "ngay_thu_ly",
                "loai_thu_ly", "tong_bi_can", "loai_toi", "trang_thai_vu_an", "trang_thai",
                "ma_tin_bao", "loai_tin", "nguon_tin", "tinh_tiet_phuc_tap", "cccd_nguoi_bao", "sdt_nguoi_bao",
                "ngay_tiep_nhan_tin", "ngay_cqdt_nhan", "ngay_vks_nhan", "ngay_vks_thu_ly",
                "thoi_han_tu_ngay", "thoi_han_den_ngay", "ket_qua_giai_quyet", "ngay_tam_dinh_chi"
            ) else tk.W
            self.tree.column(key, width=width, anchor=anchor)

        if is_enriched:
            tab1_txt = "📋 Danh Sách Vụ Án Đã Liên Thông & Làm Giàu Bị Can"
            tab2_txt = "📊 Bảng Pivot Table Ma Trận (VKS Thụ Lý × Giai Đoạn)"
        elif is_tin_bao and is_reconcile:
            tab1_txt = "📋 Danh Sách 39 Cột Hợp Nhất & Đối Chiếu Tin Báo Đa Nguồn QLAHS"
            tab2_txt = "📊 Bảng Pivot Table Ma Trận (VKS Thụ Lý × Kết Quả Giải Quyết)"
        elif is_tin_bao:
            tab1_txt = "📋 Danh Sách 38 Cột Chuẩn Hóa (Nguồn Tin Báo & Tố Giác Tội Phạm)"
            tab2_txt = "📊 Bảng Pivot Table Ma Trận (VKS Thụ Lý × Kết Quả Giải Quyết)"
        elif is_reconcile:
            tab1_txt = "📋 Danh Sách 30 Cột Hợp Nhất & Đối Chiếu Đa Nguồn QLAHS"
            tab2_txt = "📊 Bảng Pivot Table Ma Trận (VKS Thụ Lý × Giai Đoạn)"
        elif is_case:
            tab1_txt = "📋 Danh Sách 30 Cột Chuẩn Hóa (Sổ Vụ Án & Thụ Lý)"
            tab2_txt = "📊 Bảng Pivot Table Ma Trận (VKS Thụ Lý × Giai Đoạn)"
        else:
            tab1_txt = "📋 Danh Sách 12 Cột Chuẩn Hóa (Bao gồm Tỉnh/Thành)"
            tab2_txt = "📊 Bảng Pivot Table Ma Trận (Tỉnh/Thành × Giai Đoạn)"

        self.notebook.tab(self.tab_table, text=tab1_txt)
        self.notebook.tab(self.tab_pivot, text=tab2_txt)

        if hasattr(self, "cbo_pivot_mode"):
            if is_tin_bao:
                p_modes = [
                    "📊 1. MA TRẬN KẾT QUẢ: Đơn Vị VKS × Kết Quả Giải Quyết Tin Báo",
                    "🚨 2. MA TRẬN RỦI RO: Đơn Vị VKS × Cảnh Báo Thời Hiệu & Quá Hạn (Đ.230)",
                    "👑 3. BÁO CÁO TOÀN DIỆN 360°: Tổng Quan Điều Hành Tin Báo Gửi Lãnh Đạo",
                    "👤 4. PHÂN CÔNG NGHIỆP VỤ: Khối Lượng Thụ Lý & Tình Hình Giải Quyết Theo KSV"
                ]
            else:
                p_modes = [
                    "🏛️ 1. MA TRẬN TIẾN ĐỘ: Đơn Vị VKS × Giai Đoạn Tố Tụng (Điều Tra, Truy Tố, Xét Xử)",
                    "🚨 2. MA TRẬN RỦI RO: Đơn Vị VKS × Cảnh Báo Thời Hiệu TNHS & Quá Hạn (Đ.230)",
                    "👑 3. BÁO CÁO TOÀN DIỆN 360°: Tổng Quan Điều Hành Lãnh Đạo Viện",
                    "👤 4. PHÂN CÔNG NGHIỆP VỤ: Kiểm Sát Viên × Trạng Thái Vụ Án",
                    "⚖️ 5. PHÂN LOẠI TỘI PHẠM: Đơn Vị VKS × Tính Chất Tội (Ít NT, NT, RNT, ĐBNT)"
                ]
            curr_m = self.cbo_pivot_mode.get()
            self.cbo_pivot_mode["values"] = p_modes
            if curr_m not in p_modes:
                self.cbo_pivot_mode.current(0)

    def get_filtered_records(self):
        q = self.search_var.get().strip().lower()
        prov = self.prov_filter_var.get()
        stg = self.stage_filter_var.get()
        sts = self.status_filter_var.get()

        is_tin_bao = (self.data_format in ("TIN_BAO", "STANDARDIZED_TIN_BAO"))
        is_reconcile = bool(self.records and any(r.get("nguon_du_lieu") for r in self.records))
        is_case = (self.data_format in ("CASE", "CASE_REPORT", "CASE_ENRICHED", "STANDARDIZED_CASE") or is_reconcile)

        out = []
        for r in self.records:
            if is_tin_bao:
                if prov != "Tất cả" and r.get("vks_thu_ly", "") != prov:
                    continue
                if stg != "Tất cả" and r.get("ket_qua_giai_quyet", "") != stg:
                    continue
                if sts != "Tất cả":
                    urg_field = r.get("muc_do_khan_cap", "")
                    if sts == "Quá hạn" and "🔴" not in urg_field:
                        continue
                    elif sts == "Khẩn cấp" and "🟠" not in urg_field:
                        continue
                    elif sts == "Cảnh báo" and "🟡" not in urg_field:
                        continue
                    elif sts == "Trong thời hạn" and "🟢" not in urg_field:
                        continue
                    elif sts == "Tạm đình chỉ" and "⏸" not in urg_field:
                        continue
                    elif sts == "Đã giải quyết" and "✔" not in urg_field:
                        continue
                if q:
                    comb = " ".join(str(v or "") for v in r.values()).lower()
                    if q not in comb:
                        continue
                out.append(r)
            elif is_case:
                if prov != "Tất cả" and r.get("tinh_thanh", "") != prov:
                    continue
                if stg != "Tất cả" and r.get("giai_doan", "").lower() != stg.lower():
                    continue
                if sts != "Tất cả":
                    r_st = r.get("trang_thai_vu_an", "").lower()
                    if sts.lower() not in r_st:
                        continue
                if q:
                    line = " ".join(str(v) for v in r.values()).lower()
                    if q not in line:
                        continue
                out.append(r)
            else:
                if prov != "Tất cả" and r.get("tinh_thanh", "") != prov:
                    continue
                if stg != "Tất cả" and r.get("giai_doan", "").lower() != stg.lower():
                    continue
                if sts != "Tất cả":
                    r_st = r.get("trang_thai", "").lower()
                    if sts.lower() not in r_st:
                        continue
                if q:
                    line = " ".join(str(v) for v in r.values()).lower()
                    if q not in line:
                        continue
                out.append(r)
        return out

    def update_filter_options(self):
        is_tin_bao = (self.data_format in ("TIN_BAO", "STANDARDIZED_TIN_BAO"))
        is_case = (self.data_format in ("CASE", "CASE_REPORT", "CASE_ENRICHED", "STANDARDIZED_CASE"))

        if is_tin_bao:
            units = sorted(list(set(r.get("vks_thu_ly", "").strip() for r in self.records if r.get("vks_thu_ly", "").strip())))
            self.cbo_prov["values"] = ["Tất cả"] + units
            if self.prov_filter_var.get() not in self.cbo_prov["values"]:
                self.prov_filter_var.set("Tất cả")

            kqs = sorted(list(set(r.get("ket_qua_giai_quyet", "").strip() for r in self.records if r.get("ket_qua_giai_quyet", "").strip())))
            self.cbo_stage["values"] = ["Tất cả"] + kqs
            if self.stage_filter_var.get() not in self.cbo_stage["values"]:
                self.stage_filter_var.set("Tất cả")

            self.cbo_status["values"] = [
                "Tất cả",
                "Quá hạn",
                "Khẩn cấp",
                "Cảnh báo",
                "Trong thời hạn",
                "Tạm đình chỉ",
                "Đã giải quyết"
            ]
            if self.status_filter_var.get() not in self.cbo_status["values"]:
                self.status_filter_var.set("Tất cả")
        elif is_case:
            unique_provs = sorted(list(set(r.get("tinh_thanh", "").strip() for r in self.records if r.get("tinh_thanh", "").strip())))
            self.cbo_prov["values"] = ["Tất cả"] + unique_provs
            if self.prov_filter_var.get() not in self.cbo_prov["values"]:
                self.prov_filter_var.set("Tất cả")

            stages = sorted(list(set(r.get("giai_doan", "").strip() for r in self.records if r.get("giai_doan", "").strip())))
            self.cbo_stage["values"] = ["Tất cả"] + stages
            if self.stage_filter_var.get() not in self.cbo_stage["values"]:
                self.stage_filter_var.set("Tất cả")

            statuses = sorted(list(set(r.get("trang_thai_vu_an", "").strip() for r in self.records if r.get("trang_thai_vu_an", "").strip())))
            self.cbo_status["values"] = ["Tất cả"] + statuses
            if self.status_filter_var.get() not in self.cbo_status["values"]:
                self.status_filter_var.set("Tất cả")
        else:
            unique_provs = sorted(list(set(r.get("tinh_thanh", "").strip() for r in self.records if r.get("tinh_thanh", "").strip())))
            self.cbo_prov["values"] = ["Tất cả"] + unique_provs
            if self.prov_filter_var.get() not in self.cbo_prov["values"]:
                self.prov_filter_var.set("Tất cả")

            self.cbo_stage["values"] = ["Tất cả", "Điều tra", "Truy tố", "Sơ thẩm", "Phúc thẩm"]
            if self.stage_filter_var.get() not in self.cbo_stage["values"]:
                self.stage_filter_var.set("Tất cả")

            self.cbo_status["values"] = ["Tất cả", "Đình nã", "Truy nã", "Tạm đình chỉ"]
            if self.status_filter_var.get() not in self.cbo_status["values"]:
                self.status_filter_var.set("Tất cả")

    def refresh_views(self):
        self.apply_columns_config()
        filtered = self.get_filtered_records()
        self.update_filter_options()

        is_enriched = (self.data_format == "CASE_ENRICHED")
        is_tin_bao = (self.data_format in ("TIN_BAO", "STANDARDIZED_TIN_BAO"))
        is_reconcile = bool(self.records and any(r.get("nguon_du_lieu") for r in self.records)) and not is_enriched
        is_case = (self.data_format in ("CASE", "CASE_REPORT", "CASE_ENRICHED", "STANDARDIZED_CASE") or (is_reconcile and not is_tin_bao))

        if is_enriched:
            cols_def = COLUMNS_CASE_27
        elif is_tin_bao and is_reconcile:
            cols_def = COLUMNS_TIN_BAO_RECONCILE_36
        elif is_tin_bao:
            cols_def = COLUMNS_TIN_BAO_35
        elif is_reconcile:
            cols_def = COLUMNS_CASE_27
        elif is_case:
            cols_def = COLUMNS_CASE_24
        else:
            cols_def = COLUMNS_12

        # 1. Cập nhật bảng dữ liệu với màu xen kẽ
        for item in self.tree.get_children():
            self.tree.delete(item)

        for idx, r in enumerate(filtered):
            vals = [r.get(k, "") for k, _, _ in cols_def]
            row_tag = "even" if idx % 2 == 0 else "odd"
            tags = [row_tag]
            if is_tin_bao:
                urg_str = r.get("muc_do_khan_cap", "")
                if "🔴" in urg_str:
                    tags.append("tag_khan_cap")
                elif "🟠" in urg_str:
                    tags.append("tag_rat_gap")
                elif "🟡" in urg_str:
                    tags.append("tag_sap_het")
                elif "⏸" in urg_str:
                    tags.append("dinh_na")
            elif is_case:
                urg_str = r.get("muc_do_khan_cap", "")
                if "🔴" in urg_str:
                    tags.append("tag_khan_cap")
                elif "🟠" in urg_str:
                    tags.append("tag_rat_gap")
                elif "🟡" in urg_str:
                    tags.append("tag_sap_het")
                elif r.get("canh_bao_thoi_hieu"):
                    tags.append("sap_het_thoi_hieu")
                if "tạm đình chỉ" in str(r.get("trang_thai_vu_an", "")).lower():
                    tags.append("dinh_na")
            else:
                tt = str(r.get("trang_thai", "")).lower()
                if "đình nã" in tt:
                    tags.append("dinh_na")
                elif "truy nã" in tt:
                    tags.append("truy_na")

            self.tree.insert("", tk.END, values=vals, tags=tuple(tags))

        if is_tin_bao:
            unit_label = "nguồn tin báo & tố giác tội phạm"
        elif is_case:
            unit_label = "vụ án"
        else:
            unit_label = "hồ sơ bị can"

        self.lbl_status.config(
            text=f"Đã tự động nhận diện và chuẩn hóa {len(self.records):,} {unit_label} (Đang hiển thị {len(filtered):,} bản ghi theo bộ lọc)."
        )

        # 2. Cập nhật thẻ KPI Điều Hành Lãnh Đạo
        if is_tin_bao:
            total_tb = len(self.records)
            expired_tb = sum(1 for r in self.records if "⚠️" in str(r.get("muc_do_khan_cap") or "") or "hết thời hiệu" in str(r.get("muc_do_khan_cap") or "").lower())
            urgent_tb = sum(1 for r in self.records if "🔴" in str(r.get("muc_do_khan_cap") or "") or "quá hạn" in str(r.get("muc_do_khan_cap") or "").lower())
            suspended_tb = sum(1 for r in self.records if "tạm đình chỉ" in str(r.get("ket_qua_giai_quyet") or "").lower() or "⏸" in str(r.get("muc_do_khan_cap") or ""))
            solved_tb = sum(1 for r in self.records if any(k in str(r.get("ket_qua_giai_quyet") or "").lower() for k in ("khởi tố", "không khởi tố", "đã nhập", "chuyển nơi khác")))

            self.kpi_titles["total"].config(text="TỔNG SỐ TIN BÁO")
            self.kpi_cards["total"].config(text=f"{total_tb:,} tin báo")
            self.kpi_titles["cases"].config(text="⚠️ ĐÃ HẾT THỜI HIỆU (Đ.230)")
            self.kpi_cards["cases"].config(text=f"{expired_tb:,} tin báo")
            self.kpi_titles["provinces"].config(text="🔴 KHẨN CẤP (≤ 7 NGÀY)")
            self.kpi_cards["provinces"].config(text=f"{urgent_tb:,} tin báo")
            self.kpi_titles["stages"].config(text="⏸️ TẠM ĐÌNH CHỈ GIẢI QUYẾT")
            self.kpi_cards["stages"].config(text=f"{suspended_tb:,} tin báo")
            self.kpi_titles["status"].config(text="✔ ĐÃ HOÀN THÀNH TỐ TỤNG")
            pct_s = (solved_tb / total_tb * 100) if total_tb else 0
            self.kpi_cards["status"].config(text=f"{solved_tb:,} tin ({pct_s:.1f}%)")
        elif is_case:
            total_cases = len(self.records)
            expired_statute = sum(1 for r in self.records if "⚠️" in str(r.get("muc_do_khan_cap") or "") or "hết thời hiệu" in str(r.get("muc_do_khan_cap") or "").lower())
            urgent_cnt = sum(1 for r in self.records if "🔴" in str(r.get("muc_do_khan_cap") or "") or "🟠" in str(r.get("muc_do_khan_cap") or ""))
            suspended_cnt = sum(1 for r in self.records if "tạm đình chỉ" in str(r.get("trang_thai_vu_an") or "").lower() or "⏸" in str(r.get("muc_do_khan_cap") or ""))
            dt_cnt = sum(1 for r in self.records if str(r.get("giai_doan") or "").strip() == "Điều tra")
            tt_cnt = sum(1 for r in self.records if str(r.get("giai_doan") or "").strip() == "Truy tố")
            st_cnt = sum(1 for r in self.records if str(r.get("giai_doan") or "").strip() == "Sơ thẩm")

            self.kpi_titles["total"].config(text="TỔNG SỐ ÁN QUẢN LÝ")
            self.kpi_cards["total"].config(text=f"{total_cases:,} vụ án")
            self.kpi_titles["cases"].config(text="⚠️ ĐÃ HẾT THỜI HIỆU (Đ.230)")
            self.kpi_cards["cases"].config(text=f"{expired_statute:,} vụ án")
            self.kpi_titles["provinces"].config(text="🔴 KHẨN CẤP (≤ 15 NGÀY)")
            self.kpi_cards["provinces"].config(text=f"{urgent_cnt:,} vụ án")
            self.kpi_titles["stages"].config(text="⏸️ TẠM ĐÌNH CHỈ / ĐÌNH CHỈ")
            self.kpi_cards["stages"].config(text=f"{suspended_cnt:,} vụ án")
            self.kpi_titles["status"].config(text="⚖️ PHÂN BỔ GIAI ĐOẠN")
            self.kpi_cards["status"].config(text=f"ĐT: {dt_cnt:,} | TT: {tt_cnt:,} | ST: {st_cnt:,}")
        else:
            total_defs = len(self.records)
            unique_cases = len(set(r.get("ma_vu_an", "").strip() for r in self.records if r.get("ma_vu_an", "").strip()))
            unique_provs = len(set(r.get("tinh_thanh", "").strip() for r in self.records if r.get("tinh_thanh", "").strip()))
            stg_counts = {}
            sts_counts = {}
            for r in self.records:
                g = r.get("giai_doan", "").strip() or "Chưa rõ"
                stg_counts[g] = stg_counts.get(g, 0) + 1
                s = r.get("trang_thai", "").strip() or "Khác"
                sts_counts[s] = sts_counts.get(s, 0) + 1

            self.kpi_titles["total"].config(text="TỔNG SỐ BỊ CAN")
            self.kpi_cards["total"].config(text=f"{total_defs:,} bị can")
            self.kpi_titles["cases"].config(text="SỐ VỤ ÁN LIÊN QUAN")
            self.kpi_cards["cases"].config(text=f"{unique_cases:,} vụ án")
            self.kpi_titles["provinces"].config(text="ĐỊA BÀN / TỈNH THÀNH")
            self.kpi_cards["provinces"].config(text=f"{unique_provs} tỉnh/thành")
            self.kpi_titles["stages"].config(text="GIAI ĐOẠN TỐ TỤNG")
            self.kpi_cards["stages"].config(text=" | ".join(f"{k}: {v}" for k, v in stg_counts.items()) or "Chưa có")
            self.kpi_titles["status"].config(text="TRẠNG THÁI HỒ SƠ")
            self.kpi_cards["status"].config(text=" | ".join(f"{k}: {v}" for k, v in sts_counts.items()) or "Chưa có")

        # 3. Cập nhật bảng Pivot Table
        for item in self.pivot_tree.get_children():
            self.pivot_tree.delete(item)

        filter_defs = len(filtered)
        mode = self.cbo_pivot_mode.get() if hasattr(self, "cbo_pivot_mode") else ""
        mode_u = mode.upper()

        if is_tin_bao:
            if "RỦI RO" in mode_u or "THỜI HIỆU" in mode_u:
                # Chế độ 2: VKS Thụ Lý × Cảnh Báo Thời Hiệu & Quá Hạn (Đ.230 BLTTHS)
                unit_stats, _, sorted_units, tot_all = build_executive_tin_bao_pivot_summary(filtered)
                cols = ["stt", "vks_thu_ly", "so_vu", "qua_han", "khan_cap", "rat_gap", "sap_het", "trong_han", "tam_dinh_chi", "ty_le"]
                self.pivot_tree["columns"] = cols
                headers_urg = [
                    ("stt", "STT", 50, tk.CENTER),
                    ("vks_thu_ly", "Đơn vị VKS thụ lý", 260, tk.W),
                    ("so_vu", "Tổng số tin", 90, tk.CENTER),
                    ("qua_han", "Hết thời hiệu ⚠️ (Đ.230)", 160, tk.CENTER),
                    ("khan_cap", "🔴 Khẩn cấp (≤7 ngày)", 140, tk.CENTER),
                    ("rat_gap", "🟠 Rất gấp (8-15 ngày)", 140, tk.CENTER),
                    ("sap_het", "🟡 Sắp hết hạn (16-30 ngày)", 150, tk.CENTER),
                    ("trong_han", "🟢 Trong hạn (>30 ngày)", 140, tk.CENTER),
                    ("tam_dinh_chi", "⏸️ Tạm đình chỉ", 110, tk.CENTER),
                    ("ty_le", "Tỷ lệ %", 85, tk.CENTER),
                ]
                for cid, htxt, cw, c_align in headers_urg:
                    self.pivot_tree.heading(cid, text=htxt)
                    self.pivot_tree.column(cid, width=cw, anchor=c_align)

                for idx, u in enumerate(sorted_units, 1):
                    st = unit_stats[u]
                    pct = (st["total_tb"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [
                        idx, u, st["total_tb"],
                        st["qua_han"] or "",
                        st["khan_cap"] or "",
                        st["rat_gap"] or "",
                        st["sap_het"] or "",
                        st["binh_thuong"] or "",
                        st["tam_dinh_chi"] or "",
                        f"{pct:.1f}%",
                    ]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_row = [
                        "∑", "TỔNG CỘNG TOÀN VIỆN", tot_all,
                        sum(unit_stats[u]["qua_han"] for u in sorted_units),
                        sum(unit_stats[u]["khan_cap"] for u in sorted_units),
                        sum(unit_stats[u]["rat_gap"] for u in sorted_units),
                        sum(unit_stats[u]["sap_het"] for u in sorted_units),
                        sum(unit_stats[u]["binh_thuong"] for u in sorted_units),
                        sum(unit_stats[u]["tam_dinh_chi"] for u in sorted_units),
                        "100.0%",
                    ]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            elif "TOÀN DIỆN" in mode_u or "360" in mode:
                # Chế độ 3: Báo Cáo Điều Hành 360° Gửi Lãnh Đạo
                unit_stats, active_outcomes, sorted_units, tot_all = build_executive_tin_bao_pivot_summary(filtered)
                cols = ["stt", "vks_thu_ly"] + [f"oc_{i}" for i in range(len(active_outcomes))] + ["qua_han", "khan_cap", "so_vu", "ty_le"]
                self.pivot_tree["columns"] = cols
                self.pivot_tree.heading("stt", text="STT")
                self.pivot_tree.column("stt", width=50, anchor=tk.CENTER)
                self.pivot_tree.heading("vks_thu_ly", text="Đơn vị VKS thụ lý")
                self.pivot_tree.column("vks_thu_ly", width=250, anchor=tk.W)
                for i, oc in enumerate(active_outcomes):
                    cid = f"oc_{i}"
                    self.pivot_tree.heading(cid, text=oc)
                    self.pivot_tree.column(cid, width=110, anchor=tk.CENTER)
                self.pivot_tree.heading("qua_han", text="Hết thời hiệu ⚠️")
                self.pivot_tree.column("qua_han", width=110, anchor=tk.CENTER)
                self.pivot_tree.heading("khan_cap", text="Khẩn cấp 🔴")
                self.pivot_tree.column("khan_cap", width=100, anchor=tk.CENTER)
                self.pivot_tree.heading("so_vu", text="Tổng số tin")
                self.pivot_tree.column("so_vu", width=90, anchor=tk.CENTER)
                self.pivot_tree.heading("ty_le", text="Tỷ lệ %")
                self.pivot_tree.column("ty_le", width=80, anchor=tk.CENTER)

                for idx, u in enumerate(sorted_units, 1):
                    st = unit_stats[u]
                    pct = (st["total_tb"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [idx, u] + [st["outcomes"].get(k, 0) or "" for k in active_outcomes] + [st["qua_han"] or "", st["khan_cap"] or "", st["total_tb"], f"{pct:.1f}%"]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_row = ["∑", "TỔNG CỘNG TOÀN VIỆN"] + [sum(unit_stats[u]["outcomes"].get(k, 0) for u in sorted_units) for k in active_outcomes] + [
                        sum(unit_stats[u]["qua_han"] for u in sorted_units),
                        sum(unit_stats[u]["khan_cap"] for u in sorted_units),
                        tot_all, "100.0%"
                    ]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            elif "PHÂN CÔNG" in mode_u or "KIỂM SÁT VIÊN" in mode_u or "KSV" in mode_u:
                # Chế độ 4: Phân công nghiệp vụ theo KSV
                officer_stats, sorted_officers, tot_all = build_officer_assignment_pivot_summary(filtered, is_tin_bao=True)
                cols = ["stt", "officer", "so_vu", "qua_han", "khan_cap", "tam_dinh_chi", "hoan_thanh", "ty_le"]
                self.pivot_tree["columns"] = cols
                headers_ksv = [
                    ("stt", "STT", 50, tk.CENTER),
                    ("officer", "Kiểm Sát Viên thụ lý", 240, tk.W),
                    ("so_vu", "Tổng số tin thụ lý", 120, tk.CENTER),
                    ("qua_han", "Quá hạn / Hết TH ⚠️", 130, tk.CENTER),
                    ("khan_cap", "Khẩn cấp 🔴", 100, tk.CENTER),
                    ("tam_dinh_chi", "Tạm đình chỉ ⏸️", 110, tk.CENTER),
                    ("hoan_thanh", "Đã giải quyết ✔", 110, tk.CENTER),
                    ("ty_le", "Tỷ lệ %", 85, tk.CENTER),
                ]
                for cid, htxt, cw, c_align in headers_ksv:
                    self.pivot_tree.heading(cid, text=htxt)
                    self.pivot_tree.column(cid, width=cw, anchor=c_align)

                for idx, off in enumerate(sorted_officers, 1):
                    st = officer_stats[off]
                    pct = (st["total"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [idx, off, st["total"], st["qua_han"] or "", st["khan_cap"] or "", st["tam_dinh_chi"] or "", st["hoan_thanh"] or "", f"{pct:.1f}%"]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_officers:
                    tot_row = [
                        "∑", "TỔNG CỘNG TOÀN VIỆN", tot_all,
                        sum(officer_stats[o]["qua_han"] for o in sorted_officers),
                        sum(officer_stats[o]["khan_cap"] for o in sorted_officers),
                        sum(officer_stats[o]["tam_dinh_chi"] for o in sorted_officers),
                        sum(officer_stats[o]["hoan_thanh"] for o in sorted_officers),
                        "100.0%"
                    ]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            else:
                # Chế độ 1: VKS Thụ Lý × Kết Quả Giải Quyết
                matrix, sorted_results, sorted_units = build_pivot_tin_bao_summary(filtered)
                cols = ["stt", "vks_thu_ly", "so_vu"] + [f"kq_{i}" for i in range(len(sorted_results))] + ["ty_le"]
                self.pivot_tree["columns"] = cols
                self.pivot_tree.heading("stt", text="STT")
                self.pivot_tree.column("stt", width=50, anchor=tk.CENTER)
                self.pivot_tree.heading("vks_thu_ly", text="Đơn vị VKS thụ lý")
                self.pivot_tree.column("vks_thu_ly", width=250, anchor=tk.W)
                self.pivot_tree.heading("so_vu", text="Tổng số tin")
                self.pivot_tree.column("so_vu", width=90, anchor=tk.CENTER)
                for i, kq in enumerate(sorted_results):
                    cid = f"kq_{i}"
                    self.pivot_tree.heading(cid, text=kq)
                    self.pivot_tree.column(cid, width=120, anchor=tk.CENTER)
                self.pivot_tree.heading("ty_le", text="Tỷ lệ %")
                self.pivot_tree.column("ty_le", width=85, anchor=tk.CENTER)

                for idx, u in enumerate(sorted_units, 1):
                    data = matrix[u]
                    tot = data["_total"]
                    pct = (tot / filter_defs * 100) if filter_defs > 0 else 0
                    row_vals = [idx, u, tot] + [data.get(k, 0) for k in sorted_results] + [f"{pct:.1f}%"]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_row = ["∑", "TỔNG CỘNG CHUNG", filter_defs] + [sum(matrix[u].get(k, 0) for u in sorted_units) for k in sorted_results] + ["100.0%"]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))
        elif is_case:
            mode = self.cbo_pivot_mode.get() if hasattr(self, "cbo_pivot_mode") else ""
            mode_u = mode.upper()

            if "TOÀN DIỆN" in mode_u or "360" in mode or "ĐA CHIỀU" in mode_u:
                # Chế độ 3: Báo Cáo Tổng Quan Đa Chiều 360° Gửi Lãnh Đạo
                unit_stats, active_stages, sorted_units, tot_all = build_executive_master_pivot_summary(filtered)
                cols = [
                    "stt", "vks_thu_ly", "dieu_tra", "truy_to", "so_tham",
                    "qua_han", "khan_cap", "rat_gap", "sap_het", "trong_han", "tam_dinh_chi",
                    "it_nt", "nt", "rat_nt", "dbnt",
                    "tong_so_vu", "tong_bi_can", "ty_le"
                ]
                self.pivot_tree["columns"] = cols
                headers_info = [
                    ("stt", "STT", 45, tk.CENTER),
                    ("vks_thu_ly", "Đơn vị VKS thụ lý", 240, tk.W),
                    ("dieu_tra", "Điều tra", 75, tk.CENTER),
                    ("truy_to", "Truy tố", 75, tk.CENTER),
                    ("so_tham", "Sơ thẩm", 75, tk.CENTER),
                    ("qua_han", "Quá hạn ⚠️", 80, tk.CENTER),
                    ("khan_cap", "Khẩn cấp 🔴", 85, tk.CENTER),
                    ("rat_gap", "Rất gấp 🟠", 80, tk.CENTER),
                    ("sap_het", "Sắp hết 🟡", 80, tk.CENTER),
                    ("trong_han", "Trong hạn 🟢", 80, tk.CENTER),
                    ("tam_dinh_chi", "Tạm ĐC ⏸️", 85, tk.CENTER),
                    ("it_nt", "Ít NT", 70, tk.CENTER),
                    ("nt", "Nghiêm trọng", 85, tk.CENTER),
                    ("rat_nt", "Rất NT", 70, tk.CENTER),
                    ("dbnt", "Đặc biệt NT", 85, tk.CENTER),
                    ("tong_so_vu", "Tổng số vụ", 85, tk.CENTER),
                    ("tong_bi_can", "Tổng bị can", 85, tk.CENTER),
                    ("ty_le", "Tỷ lệ %", 75, tk.CENTER),
                ]
                for cid, htxt, cw, c_align in headers_info:
                    self.pivot_tree.heading(cid, text=htxt)
                    self.pivot_tree.column(cid, width=cw, anchor=c_align)

                for idx, u in enumerate(sorted_units, 1):
                    st = unit_stats[u]
                    pct = (st["total_cases"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [
                        idx, u,
                        st["stages"].get("Điều tra", 0) or "",
                        st["stages"].get("Truy tố", 0) or "",
                        st["stages"].get("Sơ thẩm", 0) or "",
                        st["qua_han"] or "",
                        st["khan_cap"] or "",
                        st["rat_gap"] or "",
                        st["sap_het"] or "",
                        st["binh_thuong"] or "",
                        st["tam_dinh_chi"] or "",
                        st["toi_it"] or "",
                        st["toi_nt"] or "",
                        st["toi_rnt"] or "",
                        st["toi_dbnt"] or "",
                        st["total_cases"],
                        st["total_defendants"],
                        f"{pct:.1f}%",
                    ]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_row = [
                        "∑", "Grand Total (TỔNG CỘNG TOÀN VIỆN)",
                        sum(unit_stats[u]["stages"].get("Điều tra", 0) for u in sorted_units),
                        sum(unit_stats[u]["stages"].get("Truy tố", 0) for u in sorted_units),
                        sum(unit_stats[u]["stages"].get("Sơ thẩm", 0) for u in sorted_units),
                        sum(unit_stats[u]["qua_han"] for u in sorted_units),
                        sum(unit_stats[u]["khan_cap"] for u in sorted_units),
                        sum(unit_stats[u]["rat_gap"] for u in sorted_units),
                        sum(unit_stats[u]["sap_het"] for u in sorted_units),
                        sum(unit_stats[u]["binh_thuong"] for u in sorted_units),
                        sum(unit_stats[u]["tam_dinh_chi"] for u in sorted_units),
                        sum(unit_stats[u]["toi_it"] for u in sorted_units),
                        sum(unit_stats[u]["toi_nt"] for u in sorted_units),
                        sum(unit_stats[u]["toi_rnt"] for u in sorted_units),
                        sum(unit_stats[u]["toi_dbnt"] for u in sorted_units),
                        tot_all,
                        sum(unit_stats[u]["total_defendants"] for u in sorted_units),
                        "100.0%",
                    ]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            elif "RỦI RO" in mode_u or "THỜI HIỆU" in mode_u:
                # Chế độ 2: VKS Thụ Lý × Cảnh Báo Thời Hiệu & Khẩn Cấp (Đ.230 BLTTHS)
                unit_stats, _, sorted_units, tot_all = build_executive_master_pivot_summary(filtered)
                cols = ["stt", "vks_thu_ly", "so_vu", "qua_han", "khan_cap", "rat_gap", "sap_het", "trong_han", "tam_dinh_chi", "ty_le"]
                self.pivot_tree["columns"] = cols
                headers_urg = [
                    ("stt", "STT", 50, tk.CENTER),
                    ("vks_thu_ly", "Đơn vị VKS thụ lý", 260, tk.W),
                    ("so_vu", "Tổng số vụ", 90, tk.CENTER),
                    ("qua_han", "Hết thời hiệu ⚠️ (Đ.230)", 160, tk.CENTER),
                    ("khan_cap", "🔴 Khẩn cấp (≤7 ngày)", 140, tk.CENTER),
                    ("rat_gap", "🟠 Rất gấp (8-15 ngày)", 140, tk.CENTER),
                    ("sap_het", "🟡 Sắp hết hạn (16-30 ngày)", 150, tk.CENTER),
                    ("trong_han", "🟢 Trong hạn (>30 ngày)", 140, tk.CENTER),
                    ("tam_dinh_chi", "⏸️ Tạm đình chỉ", 110, tk.CENTER),
                    ("ty_le", "Tỷ lệ %", 85, tk.CENTER),
                ]
                for cid, htxt, cw, c_align in headers_urg:
                    self.pivot_tree.heading(cid, text=htxt)
                    self.pivot_tree.column(cid, width=cw, anchor=c_align)

                for idx, u in enumerate(sorted_units, 1):
                    st = unit_stats[u]
                    pct = (st["total_cases"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [
                        idx, u, st["total_cases"],
                        st["qua_han"] or "",
                        st["khan_cap"] or "",
                        st["rat_gap"] or "",
                        st["sap_het"] or "",
                        st["binh_thuong"] or "",
                        st["tam_dinh_chi"] or "",
                        f"{pct:.1f}%",
                    ]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_row = [
                        "∑", "TỔNG CỘNG TOÀN VIỆN", tot_all,
                        sum(unit_stats[u]["qua_han"] for u in sorted_units),
                        sum(unit_stats[u]["khan_cap"] for u in sorted_units),
                        sum(unit_stats[u]["rat_gap"] for u in sorted_units),
                        sum(unit_stats[u]["sap_het"] for u in sorted_units),
                        sum(unit_stats[u]["binh_thuong"] for u in sorted_units),
                        sum(unit_stats[u]["tam_dinh_chi"] for u in sorted_units),
                        "100.0%",
                    ]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            elif "PHÂN CÔNG" in mode_u or "KIỂM SÁT VIÊN" in mode_u or "KSV" in mode_u:
                # Chế độ 4: Phân công nghiệp vụ theo KSV (Vụ án)
                officer_stats, sorted_officers, tot_all = build_officer_assignment_pivot_summary(filtered, is_tin_bao=False)
                cols = ["stt", "officer", "so_vu", "qua_han", "khan_cap", "tam_dinh_chi", "hoan_thanh", "ty_le"]
                self.pivot_tree["columns"] = cols
                headers_ksv = [
                    ("stt", "STT", 50, tk.CENTER),
                    ("officer", "Kiểm Sát Viên giải quyết", 240, tk.W),
                    ("so_vu", "Tổng số vụ thụ lý", 120, tk.CENTER),
                    ("qua_han", "Hết thời hiệu / Quá hạn ⚠️", 150, tk.CENTER),
                    ("khan_cap", "Khẩn cấp 🔴 (≤15 ngày)", 130, tk.CENTER),
                    ("tam_dinh_chi", "Tạm đình chỉ ⏸️", 110, tk.CENTER),
                    ("hoan_thanh", "Đã giải quyết / Xét xử ✔", 150, tk.CENTER),
                    ("ty_le", "Tỷ lệ %", 85, tk.CENTER),
                ]
                for cid, htxt, cw, c_align in headers_ksv:
                    self.pivot_tree.heading(cid, text=htxt)
                    self.pivot_tree.column(cid, width=cw, anchor=c_align)

                for idx, off in enumerate(sorted_officers, 1):
                    st = officer_stats[off]
                    pct = (st["total"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [idx, off, st["total"], st["qua_han"] or "", st["khan_cap"] or "", st["tam_dinh_chi"] or "", st["hoan_thanh"] or "", f"{pct:.1f}%"]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_officers:
                    tot_row = [
                        "∑", "TỔNG CỘNG TOÀN VIỆN", tot_all,
                        sum(officer_stats[o]["qua_han"] for o in sorted_officers),
                        sum(officer_stats[o]["khan_cap"] for o in sorted_officers),
                        sum(officer_stats[o]["tam_dinh_chi"] for o in sorted_officers),
                        sum(officer_stats[o]["hoan_thanh"] for o in sorted_officers),
                        "100.0%"
                    ]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            elif "TỘI PHẠM" in mode_u or "LOẠI TỘI" in mode_u:
                # Chế độ 5: VKS Thụ Lý × Phân Loại Tội Phạm
                matrix, crime_cols, sorted_units = build_pivot_case_summary(filtered)
                cols = ["stt", "vks_thu_ly", "so_vu"] + [f"crime_{i}" for i in range(len(crime_cols))] + ["ty_le"]
                self.pivot_tree["columns"] = cols
                self.pivot_tree.heading("stt", text="STT")
                self.pivot_tree.column("stt", width=50, anchor=tk.CENTER)
                self.pivot_tree.heading("vks_thu_ly", text="Đơn vị VKS thụ lý")
                self.pivot_tree.column("vks_thu_ly", width=260, anchor=tk.W)
                self.pivot_tree.heading("so_vu", text="Tổng số vụ")
                self.pivot_tree.column("so_vu", width=90, anchor=tk.CENTER)
                for i, c in enumerate(crime_cols):
                    cid = f"crime_{i}"
                    self.pivot_tree.heading(cid, text=c)
                    self.pivot_tree.column(cid, width=120, anchor=tk.CENTER)
                self.pivot_tree.heading("ty_le", text="Tỷ lệ %")
                self.pivot_tree.column("ty_le", width=85, anchor=tk.CENTER)

                tot_all = len(filtered)
                for idx, u in enumerate(sorted_units, 1):
                    data = matrix[u]
                    pct = (data["total_cases"] / tot_all * 100) if tot_all > 0 else 0
                    row_vals = [idx, u, data["total_cases"]] + [data["crimes"].get(c, 0) or "" for c in crime_cols] + [f"{pct:.1f}%"]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_row = ["∑", "TỔNG CỘNG CHUNG", tot_all] + [sum(matrix[u]["crimes"].get(c, 0) for u in sorted_units) for c in crime_cols] + ["100.0%"]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

            else:
                # Chế độ 1 (MẶC ĐỊNH): VKS Thụ Lý × Giai Đoạn Tố Tụng
                matrix, active_stages, sorted_units = build_pivot_stage_summary(filtered)
                cols = ["stt", "vks_thu_ly"] + [f"stg_{i}" for i in range(len(active_stages))] + ["grand_total", "ty_le"]
                self.pivot_tree["columns"] = cols
                self.pivot_tree.heading("stt", text="STT")
                self.pivot_tree.column("stt", width=50, anchor=tk.CENTER)
                self.pivot_tree.heading("vks_thu_ly", text="Đơn vị VKS thụ lý (Row Labels)")
                self.pivot_tree.column("vks_thu_ly", width=280, anchor=tk.W)
                for i, s in enumerate(active_stages):
                    cid = f"stg_{i}"
                    self.pivot_tree.heading(cid, text=s)
                    self.pivot_tree.column(cid, width=120, anchor=tk.CENTER)
                self.pivot_tree.heading("grand_total", text="Grand Total")
                self.pivot_tree.column("grand_total", width=100, anchor=tk.CENTER)
                self.pivot_tree.heading("ty_le", text="Tỷ lệ %")
                self.pivot_tree.column("ty_le", width=85, anchor=tk.CENTER)

                tot_all = len(filtered)
                for idx, u in enumerate(sorted_units, 1):
                    st = matrix[u]
                    pct = (st["total_cases"] / tot_all * 100) if tot_all > 0 else 0
                    stg_vals = [st["stages"].get(s, 0) or "" for s in active_stages]
                    row_vals = [idx, u] + stg_vals + [st["total_cases"], f"{pct:.1f}%"]
                    row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                    self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

                if sorted_units:
                    tot_stgs = [sum(matrix[u]["stages"].get(s, 0) for u in sorted_units) for s in active_stages]
                    tot_row = ["∑", "Grand Total (TỔNG CỘNG CHUNG)"] + tot_stgs + [tot_all, "100.0%"]
                    self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))
        else:
            matrix, stages, sorted_provinces = build_pivot_summary(filtered)
            pivot_cols = ["stt", "tinh_thanh", "so_vu", "tong_bi_can"] + [f"stg_{i}" for i in range(len(stages))] + ["ty_le"]
            self.pivot_tree["columns"] = pivot_cols
            self.pivot_tree.heading("stt", text="STT")
            self.pivot_tree.column("stt", width=50, anchor=tk.CENTER)
            self.pivot_tree.heading("tinh_thanh", text="Tỉnh / Thành phố")
            self.pivot_tree.column("tinh_thanh", width=190, anchor=tk.W)
            self.pivot_tree.heading("so_vu", text="Số vụ án")
            self.pivot_tree.column("so_vu", width=85, anchor=tk.CENTER)
            self.pivot_tree.heading("tong_bi_can", text="Tổng số bị can")
            self.pivot_tree.column("tong_bi_can", width=110, anchor=tk.CENTER)

            for i, s in enumerate(stages):
                col_id = f"stg_{i}"
                self.pivot_tree.heading(col_id, text=f"GĐ: {s}")
                self.pivot_tree.column(col_id, width=105, anchor=tk.CENTER)

            self.pivot_tree.heading("ty_le", text="Tỷ lệ %")
            self.pivot_tree.column("ty_le", width=85, anchor=tk.CENTER)

            for idx, prov in enumerate(sorted_provinces, start=1):
                data = matrix[prov]
                pct = (data["total_defendants"] / filter_defs * 100) if filter_defs > 0 else 0
                row_vals = [
                    idx,
                    prov,
                    len(data["cases"]),
                    data["total_defendants"],
                ] + [data["stages"].get(s, 0) for s in stages] + [f"{pct:.1f}%"]
                row_tag = "p_even" if idx % 2 == 0 else "p_odd"
                self.pivot_tree.insert("", tk.END, values=row_vals, tags=(row_tag,))

            if sorted_provinces:
                total_all_cases = len(set(r.get("ma_vu_an", "").strip() for r in filtered if r.get("ma_vu_an", "").strip()))
                tot_row = [
                    "∑",
                    "TỔNG CỘNG CHUNG",
                    total_all_cases,
                    filter_defs,
                ] + [sum(matrix[p]["stages"].get(s, 0) for p in sorted_provinces) for s in stages] + ["100.0%"]
                self.pivot_tree.insert("", tk.END, values=tot_row, tags=("p_total",))

        if hasattr(self, "lbl_pivot_desc") and hasattr(self, "cbo_pivot_mode"):
            mode_s = self.cbo_pivot_mode.get()
            mode_u = mode_s.upper()
            if "RỦI RO" in mode_u or "THỜI HIỆU" in mode_u:
                self.lbl_pivot_desc.config(text="Cảnh báo mức độ nguy cơ: Đỏ đậm = Hết thời hiệu (Đ.230 BLTTHS); Đỏ tươi = Còn ≤ 7 ngày; Cam = 8-15 ngày.", fg="#991B1B")
            elif "TIẾN ĐỘ" in mode_u or "GIAI ĐOẠN" in mode_u or "KẾT QUẢ" in mode_u:
                self.lbl_pivot_desc.config(text="Ma trận đối soát phân bổ khối lượng án theo từng Giai đoạn tố tụng (Điều tra, Truy tố, Sơ thẩm) giữa các đơn vị.", fg="#1E40AF")
            elif "PHÂN CÔNG" in mode_u or "KIỂM SÁT VIÊN" in mode_u or "KSV" in mode_u:
                self.lbl_pivot_desc.config(text="Giám sát trách nhiệm cá nhân, khối lượng công việc và tình hình xử lý án quá hạn của từng Kiểm sát viên.", fg="#047857")
            elif "TOÀN DIỆN" in mode_u or "360" in mode_s:
                self.lbl_pivot_desc.config(text="Báo cáo điều hành tổng quan 360° đa chiều gửi Lãnh đạo Viện (Giai đoạn, Thời hiệu, Tội danh, Bị can).", fg="#B45309")
            elif "TỘI PHẠM" in mode_u or "LOẠI TỘI" in mode_u:
                self.lbl_pivot_desc.config(text="Thống kê cơ cấu phân loại tính chất tội phạm (Ít nghiêm trọng, Nghiêm trọng, Rất NT, Đặc biệt NT).", fg="#166534")
            else:
                self.lbl_pivot_desc.config(text="Tự động trích xuất và tổng hợp số liệu ma trận Pivot phục vụ báo cáo lãnh đạo Viện.", fg="#475569")

    def on_open_excel(self):
        if openpyxl is None:
            messagebox.showerror("Thiếu thư viện", "Vui lòng cài đặt openpyxl: pip install openpyxl")
            return
        fpaths = filedialog.askopenfilenames(
            title="Chọn file Excel copy từ QLAHS (có thể chọn 1 hoặc nhiều file cùng lúc)",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
        )
        if not fpaths:
            return

        fpaths = list(fpaths)
        n_files = len(fpaths)
        if fpaths:
            self.last_input_dir = os.path.dirname(os.path.abspath(fpaths[0]))

        if n_files > 1:
            self._execute_reconcile_flow(fpaths)
            return

        fpath = fpaths[0]
        fname = os.path.basename(fpath)

        def _worker(update_cb):
            return load_excel_and_parse(fpath, update_cb)

        def _on_success(res):
            fmt, records = res
            self.data_format = fmt
            if fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
                for r in records:
                    normalize_case_stage_and_status(r, filename=fname)
            self.records = records
            self._auto_enrich_from_unit_cache(self.records)
            self.last_processed_at = datetime.now()
            self.last_exported_excel_by_filter.clear()
            self.refresh_views()

            mode = "TIN_BAO" if fmt in ("TIN_BAO", "STANDARDIZED_TIN_BAO") else ("DEFENDANT" if fmt == "DEFENDANT" else "CASE")
            file_stats = [{
                "fname": fname,
                "total": len(records),
                "new": len(records),
                "matched": 0,
            }]
            self.last_reconcile_result = (mode, records, 0, file_stats, [(fname, fmt, records)])

            if fmt == "ADAPTIVE":
                status_text = f"✓ Đã tự nhận diện dữ liệu đa định dạng (ADAPTIVE) — {len(records):,} bản ghi từ tập tin {fname}"
            else:
                if fmt in ("TIN_BAO", "STANDARDIZED_TIN_BAO"):
                    unit_label = "nguồn tin báo về tội phạm (38 cột chuẩn hóa)"
                elif fmt == "DEFENDANT":
                    unit_label = "hồ sơ bị can / đối tượng truy nã, đình nã (12 cột chuẩn hóa)"
                elif fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
                    unit_label = "vụ án (30 cột chuẩn hóa)"
                else:
                    unit_label = "hồ sơ bị can (12 cột chuẩn hóa)"
                status_text = f"✓ Đã chuẩn hóa thành công {len(records):,} {unit_label} từ tập tin {fname}"

            self.lbl_status.config(
                text=status_text,
                fg="#166534"
            )

            self._after_data_loaded(
                mode=mode,
                records=records,
                match_n=0,
                file_stats=file_stats,
            )

        self.run_async_task(
            title="Đang nạp file Excel QLAHS",
            loading_msg=f"Hệ thống đang mở và xử lý tập tin {fname}...",
            worker_fn=_worker,
            on_success=_on_success
        )

    def on_paste_clipboard(self):
        try:
            clip = self.clipboard_get()
        except Exception:
            messagebox.showwarning("Clipboard trống", "Không tìm thấy dữ liệu trong Clipboard.")
            return

        if not clip.strip():
            messagebox.showwarning("Clipboard trống", "Dữ liệu Clipboard rỗng.")
            return

        def _worker(update_cb):
            update_cb("Đang phân tích cấu trúc dữ liệu từ Clipboard...", "Tách dòng và cột...")
            return parse_clipboard_data(clip, update_cb)

        def _on_success(res):
            fmt, records = res
            self.data_format = fmt
            if fmt in ("CASE", "CASE_REPORT"):
                for r in records:
                    normalize_case_stage_and_status(r, filename="Clipboard")
            self.records = records
            self._auto_enrich_from_unit_cache(self.records)
            self.last_processed_at = datetime.now()
            self.last_exported_excel_by_filter.clear()
            self.refresh_views()
            mode = "TIN_BAO" if fmt == "TIN_BAO" else ("DEFENDANT" if fmt == "DEFENDANT" else "CASE")
            file_stats = [{
                "fname": "Dữ liệu Clipboard (Ctrl+V)",
                "total": len(records),
                "new": len(records),
                "matched": 0,
            }]
            self.last_reconcile_result = (mode, records, 0, file_stats, [("Clipboard", fmt, records)])

            if fmt == "ADAPTIVE":
                status_text = f"✓ Đã tự nhận diện dữ liệu đa định dạng (ADAPTIVE) — {len(records):,} bản ghi từ Clipboard"
            else:
                if fmt in ("TIN_BAO", "STANDARDIZED_TIN_BAO"):
                    unit_name = "nguồn tin báo & tố giác tội phạm (38 cột chuẩn hóa)"
                elif fmt == "DEFENDANT":
                    unit_name = "hồ sơ bị can / đối tượng truy nã, đình nã (12 cột chuẩn hóa)"
                elif fmt in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
                    unit_name = "vụ án (30 cột chuẩn hóa)"
                else:
                    unit_name = "hồ sơ bị can (12 cột chuẩn hóa)"
                status_text = f"✓ Đã chuẩn hóa thành công {len(records):,} {unit_name} từ Clipboard"

            self.lbl_status.config(
                text=status_text,
                fg="#166534"
            )

            self._after_data_loaded(
                mode=mode,
                records=records,
                match_n=0,
                file_stats=file_stats,
            )

        self.run_async_task(
            title="Đang xử lý dữ liệu Clipboard",
            loading_msg="Hệ thống đang phân tích dữ liệu dán từ Clipboard...",
            worker_fn=_worker,
            on_success=_on_success
        )

    def _auto_enrich_from_unit_cache(self, records: list[dict]):
        """Tự động tra cứu & cập nhật bộ nhớ Mã vụ án -> Đơn vị VKS (unit_lookup_cache.json)."""
        if not records:
            return
        try:
            cache = load_unit_lookup_cache()
            before_len = len(cache)
            res = enrich_units_from_reference_records(records, [], unit_cache=cache)
            if res.get("enriched_count", 0) > 0 or len(cache) > before_len:
                save_unit_lookup_cache(cache)
        except Exception:
            pass
    def on_enrich_units_from_reference(self, parent_dlg=None, on_done_cb=None):
        """Bù đắp Đơn vị VKS thụ lý cho các vụ chưa rõ đơn vị từ File đã xử lý lần trước hoặc File danh sách tổng (Left-Join)."""
        parent_win = parent_dlg or self
        if not self.records:
            messagebox.showwarning(
                "Chưa có dữ liệu",
                "Vui lòng nạp dữ liệu danh sách chính trước khi bù đắp đơn vị từ file tham chiếu.",
                parent=parent_win,
            )
            return
        if openpyxl is None:
            messagebox.showerror("Thiếu thư viện", "Vui lòng cài đặt openpyxl.", parent=parent_win)
            return

        ref_paths = filedialog.askopenfilenames(
            title="Chọn File đã xử lý lần trước hoặc File danh sách tổng (để tra cứu Đơn vị VKS)",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
            parent=parent_win,
        )
        if not ref_paths:
            return

        ref_records: list[dict] = []
        try:
            parent_win.config(cursor="watch")
            parent_win.update_idletasks()
            for rp in ref_paths:
                _, parsed_refs = load_excel_and_parse(rp)
                if parsed_refs:
                    ref_records.extend(parsed_refs)
            cache = load_unit_lookup_cache()
            stats = enrich_units_from_reference_records(self.records, ref_records, unit_cache=cache)
            save_unit_lookup_cache(cache)
            self.refresh_views()
        except Exception as err:
            messagebox.showerror("Lỗi bù đắp đơn vị", f"Không thể đọc file tham chiếu:\n{err}", parent=parent_win)
            return
        finally:
            try:
                parent_win.config(cursor="")
            except Exception:
                pass

        if on_done_cb:
            try:
                on_done_cb()
            except Exception:
                pass

        messagebox.showinfo(
            "Hoàn tất bù đắp đơn vị",
            f"Giữ nguyên {len(self.records):,} bản ghi của danh sách hiện tại.\n"
            f"• Số vụ chưa rõ đơn vị ban đầu: {stats['total_missing_before']:,}\n"
            f"• Đã bù đắp thành công: {stats['enriched_count']:,} vụ\n"
            f"• Còn lại chưa rõ đơn vị: {stats['remaining_missing']:,} vụ\n\n"
            f"(Đã tự động ghi nhớ {stats['learned_count']:,} mã vụ án vào bộ nhớ tra cứu cho các lần sau.)",
            parent=parent_win,
        )

    def _after_data_loaded(self, mode: str, records: list[dict], match_n: int, file_stats: list[dict]):
        """Sau khi nạp dữ liệu: nếu bật chế độ chờ chọn thì mở PostLoadSelectionDialog, ngược lại mở Dashboard."""
        if CURRENT_CONFIG.get("require_selection_after_load", True):
            presets = list(get_all_custom_list_presets() or [])
            if mode == "TIN_BAO":
                default_preset_id = "canh_bao_thoi_hieu"
            elif mode in ("CASE", "CASE_ENRICHED"):
                banner_hint = _infer_case_banner_prefix(records)
                if "HẾT THỜI HIỆU" in banner_hint and "SẮP HẾT" not in banner_hint:
                    default_preset_id = "vu_an_het_thoi_hieu"
                else:
                    default_preset_id = "vu_an_sap_het_thoi_hieu"
            else:
                default_preset_id = ""
            cur_tpl_id = _template_id_from_label(self.var_quick_template.get()) if hasattr(self, "var_quick_template") else 1
            PostLoadSelectionDialog(
                parent=self,
                mode=mode,
                records=records,
                file_stats=file_stats,
                presets=presets,
                default_preset_id=default_preset_id,
                default_template_id=cur_tpl_id,
                on_process_cb=self._process_after_load_selection,
                on_view_only_cb=lambda: self.notebook.select(0),
                on_enrich_units_cb=self.on_enrich_units_from_reference,
            )
            return

        ReconciliationDashboardDialog(
            parent=self,
            mode=mode,
            records=records,
            match_n=match_n,
            file_stats=file_stats,
            on_export_cb=self.on_export_excel,
            on_view_table_cb=lambda: self.notebook.select(0),
            on_view_pivot_cb=lambda: self.notebook.select(1),
        )

    def _process_after_load_selection(
        self,
        selected_preset,
        template_id: int,
        auto_export_png: bool,
        filter_subset: bool = False,
    ):
        """Thực thi xử lý & xuất kết quả theo đúng Danh sách và Mẫu ảnh người dùng vừa chọn."""
        if hasattr(self, "var_quick_template"):
            tpl_lbl = POSTER_TEMPLATE_NAMES.get(template_id)
            if tpl_lbl:
                self.var_quick_template.set(tpl_lbl)

        if selected_preset is not None:
            preset_name = str(selected_preset.get("name") or "DANH SÁCH HỒ SƠ").strip()
            if hasattr(self, "var_quick_preset"):
                self.var_quick_preset.set(preset_name)
            clean_title = re.sub(r"^\d+\.\s*", "", preset_name).strip().upper() or ""
        else:
            preset_name = ""
            clean_title = ""

        # Mặc định giữ nguyên 100% luồng xử lý file gốc (không tự ý lọc bỏ dòng nào)
        if not filter_subset or selected_preset is None:
            self.on_export_excel(
                override_title=clean_title,
                override_template_id=template_id,
                auto_export_png=auto_export_png,
            )
            return

        eff_ft = str(selected_preset.get("filter_type") or selected_preset.get("id") or "").strip().lower()
        clean_title = clean_title or "DANH SÁCH HỒ SƠ THEO YÊU CẦU"
        matched = filter_records_by_preset(self.records, eff_ft)

        if not matched:
            if not messagebox.askyesno(
                "Không có bản ghi khớp",
                f"Danh sách '{clean_title}' không khớp bản ghi nào (0 dòng).\nBạn vẫn muốn xuất file Excel chỉ có tiêu đề cột?",
                parent=self,
            ):
                return

        time_str = datetime.now().strftime("%d%m%Y_%Hh%M")
        slug = _slugify_vi_filename(clean_title, default="Danh_Sach_Theo_Yeu_Cau")
        out_path = filedialog.asksaveasfilename(
            title=f"Lưu file Excel — {clean_title}",
            defaultextension=".xlsx",
            initialfile=f"{slug}_{time_str}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            parent=self,
        )
        if not out_path:
            return

        selected_cols = list(selected_preset.get("columns") or [])
        png_path = ""
        png_err_msg = ""
        try:
            self.config(cursor="watch")
            self.update_idletasks()
            export_custom_list_to_excel(
                matched,
                out_path,
                selected_cols,
                title=clean_title,
                group_by_unit=True,
                filter_type=eff_ft,
            )
            self.last_exported_excel_by_filter[eff_ft] = out_path
            if auto_export_png:
                try:
                    base_dir = self.last_input_dir or os.path.dirname(os.path.abspath(out_path)) or os.getcwd()
                    img_dir = os.path.join(base_dir, "Anh_Bao_Cao")
                    os.makedirs(img_dir, exist_ok=True)
                    png_target = os.path.join(img_dir, f"{slug}_M{template_id}_{time_str}.png")
                    export_thoi_hieu_summary_png(
                        matched if matched else self.records,
                        png_target,
                        pivot_excel_path=out_path,
                        template_id=template_id,
                        title=clean_title,
                        filter_type=eff_ft,
                        updated_at=self.last_processed_at,
                    )
                    png_path = png_target
                except Exception as png_err:
                    png_err_msg = str(png_err)
        except Exception as err:
            messagebox.showerror("Lỗi xuất danh sách", f"Không thể xuất file Excel:\n{err}", parent=self)
            return
        finally:
            try:
                self.config(cursor="")
            except Exception:
                pass

        msg = f"Đã xử lý & xuất {len(matched):,} bản ghi theo '{clean_title}' sang file:\n{out_path}"
        if png_path:
            msg += (
                f"\n\nĐã xuất kèm ảnh báo cáo PNG (Mẫu {template_id}, lấy số liệu từ PivotTable) "
                f"vào thư mục Anh_Bao_Cao:\n{png_path}"
            )
        elif png_err_msg:
            msg += f"\n\nLưu ý: Không thể tự động xuất ảnh PNG ({png_err_msg})."
        messagebox.showinfo("Xử lý & Xuất thành công", msg, parent=self)

    def show_reconciliation_dashboard(self):
        """Mở lại Dashboard kết quả đối chiếu gần nhất."""
        if hasattr(self, "last_reconcile_result") and self.last_reconcile_result:
            mode, merged, match_n, file_stats, _ = self.last_reconcile_result
            ReconciliationDashboardDialog(
                parent=self,
                mode=mode,
                records=merged,
                match_n=match_n,
                file_stats=file_stats,
                on_export_cb=self.on_export_excel,
                on_view_table_cb=lambda: self.notebook.select(0),
                on_view_pivot_cb=lambda: self.notebook.select(1)
            )
            return

        if self.records:
            src_map = {}
            for r in self.records:
                s = r.get("nguon_du_lieu") or "Dữ liệu hiện hành"
                src_map[s] = src_map.get(s, 0) + 1
            file_stats = [
                {"fname": fn, "total": cnt, "new": cnt, "matched": 0}
                for fn, cnt in src_map.items()
            ]
            mode = "TIN_BAO" if self.data_format == "TIN_BAO" else "CASE"
            ReconciliationDashboardDialog(
                parent=self,
                mode=mode,
                records=self.records,
                match_n=0,
                file_stats=file_stats,
                on_export_cb=self.on_export_excel,
                on_view_table_cb=lambda: self.notebook.select(0),
                on_view_pivot_cb=lambda: self.notebook.select(1)
            )
            return

        messagebox.showinfo(
            "Dashboard Đối Chiếu",
            "Chưa có dữ liệu nào được nạp vào phần mềm.\n\n"
            "Vui lòng nhấn nút '📂 1. Chọn File' hoặc '⚡ 4. Đối chiếu & Hợp nhất Nhiều File' trước."
        )

    def on_export_excel(self, override_title: str = "", override_template_id: int | None = None, auto_export_png: bool = True):
        if not self.records:
            messagebox.showwarning("Chưa có dữ liệu", "Chưa có dữ liệu để xuất ra Excel!")
            return

        is_enriched = (self.data_format == "CASE_ENRICHED")
        is_tin_bao = (self.data_format in ("TIN_BAO", "STANDARDIZED_TIN_BAO"))
        is_reconcile = bool(self.records and any(r.get("nguon_du_lieu") for r in self.records)) and not is_enriched
        is_case = (self.data_format in ("CASE", "CASE_REPORT", "CASE_ENRICHED", "STANDARDIZED_CASE") or (is_reconcile and not is_tin_bao))

        time_str = datetime.now().strftime("%d%m%Y_%Hh%M")
        if is_enriched:
            init_file = f"Ket_Qua_Lien_Thong_Vu_An_Va_Bi_Can_{time_str}.xlsx"
        elif is_tin_bao and is_reconcile:
            init_file = f"Ket_Qua_Ra_Soat_Hop_Nhat_Tin_Bao_{time_str}.xlsx"
        elif is_tin_bao:
            init_file = f"Ket_Qua_Chuan_Hoa_Tin_Bao_{time_str}.xlsx"
        elif is_reconcile:
            init_file = f"Ket_Qua_Ra_Soat_Doi_Chieu_QLAHS_{time_str}.xlsx"
        elif is_case:
            init_file = f"Ket_Qua_Chuan_Hoa_So_Thu_Ly_Vu_An_{time_str}.xlsx"
        else:
            init_file = f"Ket_Qua_Chuan_Hoa_Bi_Can_Truy_Na_{time_str}.xlsx"

        out_path = filedialog.asksaveasfilename(
            title="Lưu file Excel chuẩn hóa và Pivot Table",
            defaultextension=".xlsx",
            initialfile=init_file,
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return

        png_result = {"path": "", "status_path": "", "error": ""}

        def _worker(update_cb):
            if is_enriched:
                l_cnt = len(getattr(self, "linked_defendants", []))
                u_cnt = len(getattr(self, "unlinked_defendants", []))
                update_cb(f"Đang xuất file liên thông làm giàu {len(self.records):,} vụ án...", f"Khớp nối {l_cnt:,} bị can, tạo 3 Sheet chuẩn (Pivot, Gửi đơn vị, Chi tiết)...")
                export_case_enriched_to_excel(self.records, getattr(self, "linked_defendants", []), getattr(self, "unlinked_defendants", []), out_path)
            elif is_tin_bao:
                sheet_msg = "Tạo 4 Sheet: Pivot Thời hiệu, Pivot Tình trạng, Gửi đơn vị & Dữ liệu Tin báo hợp nhất..." if is_reconcile else "Tạo 4 Sheet: Pivot Thời hiệu, Pivot Tình trạng, Gửi đơn vị & Dữ liệu Tin báo chuẩn..."
                update_cb(f"Đang xuất {len(self.records):,} tin báo tội phạm...", sheet_msg)
                export_tin_bao_to_excel(self.records, out_path)
                if auto_export_png:
                    try:
                        base_dir = self.last_input_dir or os.path.dirname(os.path.abspath(out_path))
                        img_dir = os.path.join(base_dir, "Anh_Bao_Cao")
                        os.makedirs(img_dir, exist_ok=True)
                        png_ts = datetime.now().strftime("%d%m%Y_%Hh%M")
                        tpl_id = override_template_id or (_template_id_from_label(self.var_quick_template.get()) if hasattr(self, "var_quick_template") else 1)
                        png_path = os.path.join(
                            img_dir,
                            f"Danh_Sach_Vu_Viec_Canh_Bao_Het_Thoi_Hieu_M{tpl_id}_{png_ts}.png",
                        )
                        update_cb("Đang xuất ảnh báo cáo tổng hợp từ PivotTable...", os.path.basename(png_path))
                        export_thoi_hieu_summary_png(
                            self.records,
                            png_path,
                            pivot_excel_path=out_path,
                            template_id=tpl_id,
                            title=override_title,
                            updated_at=self.last_processed_at,
                        )
                        png_result["path"] = png_path

                        status_png_path = os.path.join(
                            img_dir,
                            f"Thong_Ke_Tinh_Trang_Vu_Viec_M{tpl_id}_{png_ts}.png",
                        )
                        update_cb("Đang xuất ảnh thống kê Tình trạng vụ việc...", os.path.basename(status_png_path))
                        export_thoi_hieu_summary_png(
                            self.records,
                            status_png_path,
                            pivot_excel_path=out_path,
                            template_id=tpl_id,
                            title="THỐNG KÊ TÌNH TRẠNG GIẢI QUYẾT VỤ VIỆC THEO ĐƠN VỊ",
                            updated_at=self.last_processed_at,
                            pivot_sheet_name="Pivot_Tinh_Trang_Vu_Viec",
                        )
                        png_result["status_path"] = status_png_path
                    except Exception as png_err:
                        png_result["error"] = str(png_err)
            elif is_reconcile:
                update_cb(f"Đang xuất file hợp nhất đối chiếu {len(self.records):,} vụ án...", "Tạo 3 Sheet: Pivot Giai đoạn, Gửi đơn vị & Dữ liệu hợp nhất...")
                export_reconciliation_excel(self.records, out_path, banner_prefix=override_title or None)
                if auto_export_png:
                    try:
                        base_dir = self.last_input_dir or os.path.dirname(os.path.abspath(out_path))
                        img_dir = os.path.join(base_dir, "Anh_Bao_Cao")
                        os.makedirs(img_dir, exist_ok=True)
                        png_ts = datetime.now().strftime("%d%m%Y_%Hh%M")
                        tpl_id = override_template_id or (_template_id_from_label(self.var_quick_template.get()) if hasattr(self, "var_quick_template") else 1)
                        slug = _slugify_vi_filename(override_title or "Danh_Sach_Vu_An_Sap_Het_Thoi_Hieu", default="Danh_Sach_Vu_An_Sap_Het_Thoi_Hieu")
                        png_path = os.path.join(
                            img_dir,
                            f"{slug}_M{tpl_id}_{png_ts}.png",
                        )
                        update_cb("Đang xuất ảnh báo cáo tổng hợp từ PivotTable...", os.path.basename(png_path))
                        export_thoi_hieu_summary_png(
                            self.records,
                            png_path,
                            pivot_excel_path=out_path,
                            template_id=tpl_id,
                            title=override_title,
                            updated_at=self.last_processed_at,
                        )
                        png_result["path"] = png_path
                    except Exception as png_err:
                        png_result["error"] = str(png_err)
            elif is_case:
                update_cb(f"Đang định dạng {len(self.records):,} vụ án...", "Tạo 3 Sheet: Pivot Giai đoạn, Gửi đơn vị & Sổ vụ án...")
                export_case_records_to_excel(self.records, out_path, banner_prefix=override_title or None)
                if auto_export_png:
                    try:
                        base_dir = self.last_input_dir or os.path.dirname(os.path.abspath(out_path))
                        img_dir = os.path.join(base_dir, "Anh_Bao_Cao")
                        os.makedirs(img_dir, exist_ok=True)
                        png_ts = datetime.now().strftime("%d%m%Y_%Hh%M")
                        tpl_id = override_template_id or (_template_id_from_label(self.var_quick_template.get()) if hasattr(self, "var_quick_template") else 1)
                        slug = _slugify_vi_filename(override_title or "Danh_Sach_Vu_An_Sap_Het_Thoi_Hieu", default="Danh_Sach_Vu_An_Sap_Het_Thoi_Hieu")
                        png_path = os.path.join(
                            img_dir,
                            f"{slug}_M{tpl_id}_{png_ts}.png",
                        )
                        update_cb("Đang xuất ảnh báo cáo tổng hợp từ PivotTable...", os.path.basename(png_path))
                        export_thoi_hieu_summary_png(
                            self.records,
                            png_path,
                            pivot_excel_path=out_path,
                            template_id=tpl_id,
                            title=override_title,
                            updated_at=self.last_processed_at,
                        )
                        png_result["path"] = png_path
                    except Exception as png_err:
                        png_result["error"] = str(png_err)
            else:
                update_cb(f"Đang định dạng {len(self.records):,} dòng bị can...", "Đang tạo Sheet Danh sách & Pivot Table...")
                export_records_to_excel(self.records, out_path)
            return len(self.records)

        def _on_success(count):
            if is_enriched:
                l_cnt = len(getattr(self, "linked_defendants", []))
                u_cnt = len(getattr(self, "unlinked_defendants", []))
                unit_name = f"vụ án đã liên thông & làm giàu ({l_cnt:,} bị can đã liên thông, {u_cnt:,} bị can chờ xác minh PM cũ - 3 Sheet)"
            elif is_tin_bao:
                unit_name = "nguồn tin báo về tội phạm (39 cột hợp nhất, 4 Sheet)" if is_reconcile else "nguồn tin báo về tội phạm (38 cột, 4 Sheet)"
            elif is_case:
                unit_name = "vụ án (30 cột hợp nhất, 3 Sheet)" if is_reconcile else "vụ án (30 cột, 3 Sheet)"
            else:
                unit_name = "hồ sơ bị can / đối tượng truy nã & đình nã (12 cột chuẩn hóa, 2 Sheet)"
            msg = f"Đã kết xuất thành công {count:,} {unit_name} và Bảng Pivot Table sang file:\n{out_path}"
            self.last_exported_excel_by_filter["__all__"] = out_path
            if is_tin_bao:
                self.last_exported_excel_by_filter["canh_bao_thoi_hieu"] = out_path
            elif is_case:
                self.last_exported_excel_by_filter["vu_an_sap_het_thoi_hieu"] = out_path
            if is_tin_bao or is_case:
                if png_result["path"]:
                    msg += f"\n\nĐã đồng thời xuất ảnh báo cáo tổng hợp (lấy số liệu từ PivotTable) sang file:\n{png_result['path']}"
                if png_result.get("status_path"):
                    msg += f"\n\nẢnh thống kê Tình trạng vụ việc (Đang giải quyết / Tạm đình chỉ):\n{png_result['status_path']}"
                elif png_result["error"]:
                    msg += f"\n\nLưu ý: Không thể tự động xuất ảnh PNG báo cáo ({png_result['error']})."
            messagebox.showinfo("Xuất file Excel thành công", msg)

        self.run_async_task(
            title="Đang xuất file Excel",
            loading_msg="Đang định dạng các Sheet Báo cáo Tổng quan Pivot & Dữ liệu chuẩn...",
            worker_fn=_worker,
            on_success=_on_success
        )


    def on_clear(self):
        self.records = []
        self.refresh_views()

    def _execute_reconcile_flow(self, fpaths):
        """Thực thi luồng nạp, đối chiếu và hợp nhất nhiều file QLAHS."""
        n_files = len(fpaths)
        self.lbl_status.config(
            text=f"⏳ Đang đọc và đối chiếu {n_files} file QLAHS...",
            fg="#D97706"
        )
        self.update_idletasks()

        def _worker(update_cb):
            parsed_files = []
            for i, fp in enumerate(fpaths):
                fname = os.path.basename(fp)
                update_cb(
                    f"Đang đọc tập tin ({i+1}/{n_files}): {fname}...",
                    f"Phân tích cấu trúc dữ liệu..."
                )
                fmt, recs = load_excel_and_parse(fp, update_cb)
                parsed_files.append((fname, fmt, recs))

            # Tự động nhận diện loại dữ liệu đối chiếu: Tin Báo hay Vụ Án hay Liên thông Vụ án - Bị can
            case_files = [p for p in parsed_files if p[1] in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE")]
            def_files = [p for p in parsed_files if p[1] == "DEFENDANT"]
            tin_bao_files = [p for p in parsed_files if p[1] in ("TIN_BAO", "STANDARDIZED_TIN_BAO")]

            if case_files and def_files and not tin_bao_files:
                update_cb(
                    f"Đang liên thông & làm giàu dữ liệu Sổ vụ án ⟷ Danh sách bị can...",
                    f"{len(case_files)} file Vụ án ({sum(len(r) for _, _, r in case_files):,} vụ) & {len(def_files)} file Bị can ({sum(len(r) for _, _, r in def_files):,} bị can)"
                )
                cases, match_n, file_stats, linked_defs, unlinked_defs = reconcile_and_link_cases_defendants(
                    case_files, def_files, update_cb
                )
                update_cb(
                    f"Đang chuẩn bị hiển thị dữ liệu liên thông...",
                    f"Hoàn tất: {match_n} vụ án được làm giàu, {len(linked_defs)} bị can đã liên thông, {len(unlinked_defs)} bị can chờ xác minh"
                )
                return "CASE_ENRICHED", cases, match_n, file_stats, parsed_files, linked_defs, unlinked_defs

            tin_bao_count = sum(1 for _, fmt, _ in parsed_files if fmt == "TIN_BAO")
            is_tin_bao_mode = (tin_bao_count >= len(parsed_files) / 2)

            if is_tin_bao_mode:
                update_cb(
                    f"Đang so khớp chéo & bù đắp thông tin {n_files} tập tin Tin báo...",
                    f"Tổng cộng {sum(len(r) for _, _, r in parsed_files):,} tin báo đầu vào"
                )
                merged, match_n, file_stats = reconcile_and_merge_multiple_tin_bao_lists(parsed_files, update_cb)
                update_cb(
                    f"Đang chuẩn bị hiển thị danh sách 39 cột hợp nhất...",
                    f"Tổng hợp trọn vẹn {len(merged):,} tin báo"
                )
                return "TIN_BAO", merged, match_n, file_stats, parsed_files
            else:
                update_cb(
                    f"Đang so khớp chéo & bù đắp thông tin {n_files} tập tin Vụ án...",
                    f"Tổng cộng {sum(len(r) for _, _, r in parsed_files):,} vụ án đầu vào"
                )
                merged, match_n, file_stats = reconcile_and_merge_multiple_case_lists(parsed_files, update_cb)
                update_cb(
                    f"Đang chuẩn bị hiển thị danh sách 30 cột...",
                    f"Tổng hợp trọn vẹn {len(merged):,} vụ án"
                )
                return "CASE", merged, match_n, file_stats, parsed_files

        def _on_success(res):
            if len(res) == 7 and res[0] == "CASE_ENRICHED":
                mode, merged, match_n, file_stats, parsed_files, linked_defs, unlinked_defs = res
                self.linked_defendants = linked_defs
                self.unlinked_defendants = unlinked_defs
                self.linked_defs_count = len(linked_defs)
                self.unlinked_defs_count = len(unlinked_defs)
            else:
                mode, merged, match_n, file_stats, parsed_files = res
                self.linked_defendants = []
                self.unlinked_defendants = []
                self.linked_defs_count = 0
                self.unlinked_defs_count = 0

            self.data_format = mode
            if mode in ("CASE", "CASE_REPORT", "CASE_ENRICHED"):
                for r in merged:
                    normalize_case_stage_and_status(r)
            self.records = merged
            self.last_reconcile_result = res
            self._auto_enrich_from_unit_cache(self.records)
            self.last_processed_at = datetime.now()
            self.last_exported_excel_by_filter.clear()
            self.refresh_views()

            if mode == "CASE_ENRICHED":
                self.lbl_status.config(
                    text=f"✓ Đã liên thông thành công {len(merged):,} vụ án ({match_n} vụ được làm giàu bị can, {len(linked_defs):,} bị can đã khớp, {len(unlinked_defs):,} bị can chờ xác minh PM cũ)",
                    fg="#166534"
                )
            else:
                unit_label = "tin báo về tội phạm" if mode == "TIN_BAO" else "vụ án"
                self.lbl_status.config(
                    text=f"✓ Đã hợp nhất thành công {len(merged):,} {unit_label} từ {len(fpaths)} file QLAHS",
                    fg="#166534"
                )

            self._after_data_loaded(
                mode=mode,
                records=merged,
                match_n=match_n,
                file_stats=file_stats,
            )

        self.run_async_task(
            title=f"Đang đối chiếu & hợp nhất {n_files} File QLAHS",
            loading_msg=f"Hệ thống đang mở và so khớp {n_files} tập tin Excel...",
            worker_fn=_worker,
            on_success=_on_success,
            on_error=lambda err: messagebox.showerror("Lỗi đối chiếu", f"Không thể đối chiếu các file:\n{err}")
        )

    def on_reconcile_multiple_files(self):
        """Mở nhiều file Excel QLAHS cùng lúc (không giới hạn 2 file),
        tự động phân tích cấu trúc, nhận diện xem là Vụ án hay Tin báo,
        rà soát đối chiếu chéo, bù đắp làm giàu dữ liệu và hợp nhất theo đúng định dạng tương ứng."""
        if openpyxl is None:
            messagebox.showerror("Thiếu thư viện", "Vui lòng cài đặt openpyxl: pip install openpyxl")
            return

        fpaths = filedialog.askopenfilenames(
            title="Chọn các file Excel QLAHS cần đối chiếu & hợp nhất (Giữ Ctrl hoặc Shift để chọn nhiều file)",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
        )
        if not fpaths:
            return

        fpaths = list(fpaths)
        n_files = len(fpaths)

        if n_files == 1:
            ans = messagebox.askyesno(
                "Đang chọn 1 file",
                f"Bạn vừa chọn 1 file:\n{os.path.basename(fpaths[0])}\n\n"
                "Bạn có muốn chọn thêm các file khác để đối chiếu chéo không?\n"
                "(Bấm 'Yes' để chọn thêm file, bấm 'No' để nạp luôn file này)"
            )
            if ans:
                fpaths2 = filedialog.askopenfilenames(
                    title="Chọn thêm các file Excel QLAHS khác để đối chiếu",
                    filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
                )
                if fpaths2:
                    for fp in fpaths2:
                        if fp not in fpaths:
                            fpaths.append(fp)

        if fpaths:
            self.last_input_dir = os.path.dirname(os.path.abspath(fpaths[0]))

        self._execute_reconcile_flow(fpaths)

    # Alias tương thích ngược
    on_reconcile_two_files = on_reconcile_multiple_files

    def on_custom_list_export(self):
        """Mở hộp thoại Xuất Danh Sách Theo Yêu Cầu với dữ liệu hiện tại."""
        if not self.records:
            messagebox.showwarning(
                "Chưa có dữ liệu",
                "Vui lòng nạp dữ liệu QLAHS (mở file Excel hoặc dán Clipboard) trước khi xuất danh sách theo yêu cầu.",
                parent=self,
            )
            return
        CustomListExportDialog(self, records=self.records, data_format=self.data_format, source_dir=self.last_input_dir)

    def _get_quick_selected_preset(self) -> dict:
        """Lấy preset đang chọn trên thanh quick_bar."""
        idx = self.cbo_quick_preset.current()
        if 0 <= idx < len(self._quick_presets):
            return self._quick_presets[idx]
        selected_name = (self.var_quick_preset.get() or "").strip()
        for p in self._quick_presets:
            if p.get("name") == selected_name:
                return p
        return self._quick_presets[0] if self._quick_presets else {}

    def on_quick_export_list(self):
        """Mở hộp thoại Xuất Danh Sách với danh sách và mẫu ảnh đang chọn nhanh."""
        if not self.records:
            messagebox.showwarning(
                "Chưa có dữ liệu",
                "Vui lòng nạp dữ liệu QLAHS (mở file Excel hoặc dán Clipboard) trước khi mở xuất danh sách.",
                parent=self,
            )
            return
        preset = self._get_quick_selected_preset()
        preset_id = str(preset.get("id") or "").strip()
        template_id = _template_id_from_label(self.var_quick_template.get())
        CustomListExportDialog(
            self,
            records=self.records,
            data_format=self.data_format,
            source_dir=self.last_input_dir,
            initial_preset_id=preset_id,
            initial_template_id=template_id,
        )

    def on_quick_export_png(self):
        """Xuất nhanh ảnh PNG theo danh sách chuyên đề và mẫu ảnh đang chọn."""
        if not self.records:
            messagebox.showwarning(
                "Chưa có dữ liệu",
                "Vui lòng nạp dữ liệu QLAHS (mở file Excel hoặc dán Clipboard) trước khi xuất ảnh báo cáo.",
                parent=self,
            )
            return

        preset = self._get_quick_selected_preset()
        preset_name = str(preset.get("name") or "Danh_Sach_Bao_Cao").strip()
        filter_type = str(preset.get("filter_type") or preset.get("id") or "").strip()
        title_txt = re.sub(r"^\d+\.\s*", "", preset_name).strip().upper()
        template_id = _template_id_from_label(self.var_quick_template.get())

        ts = datetime.now().strftime("%d%m%Y_%Hh%M")
        slug = _slugify_vi_filename(preset_name, default="Danh_Sach_Bao_Cao")
        img_dir = os.path.join(self.last_input_dir or os.getcwd(), "Anh_Bao_Cao")
        os.makedirs(img_dir, exist_ok=True)
        out_path = os.path.join(img_dir, f"{slug}_M{template_id}_{ts}.png")

        try:
            self.config(cursor="watch")
            self.update_idletasks()
            ft_low = filter_type.strip().lower()
            pivot_excel_path = (
                self.last_exported_excel_by_filter.get(ft_low)
                or self.last_exported_excel_by_filter.get("__all__", "")
            )
            if pivot_excel_path and not os.path.exists(pivot_excel_path):
                pivot_excel_path = ""
            export_thoi_hieu_summary_png(
                self.records,
                out_path,
                pivot_excel_path=pivot_excel_path,
                template_id=template_id,
                title=title_txt,
                filter_type=filter_type,
                unit_filter="",
                updated_at=self.last_processed_at,
            )
        except Exception as err:
            messagebox.showerror("Lỗi xuất ảnh báo cáo", f"Không thể xuất ảnh báo cáo PNG:\n{err}", parent=self)
            return
        finally:
            try:
                self.config(cursor="")
            except Exception:
                pass

        open_now = messagebox.askyesno(
            "Xuất ảnh báo cáo thành công",
            f"Đã xuất ảnh báo cáo ({preset_name} • Mẫu {template_id}) vào thư mục Anh_Bao_Cao:\n{out_path}\n\nBạn có muốn mở xem ảnh vừa xuất ngay không?",
            parent=self,
        )
        if open_now:
            try:
                os.startfile(out_path)
            except Exception:
                pass

    def _open_load_hub(self):
        """Compact Red-Gold modal for Stream A data loading & merging."""
        dlg = tk.Toplevel(self)
        dlg.title("📂 Nạp & Hợp Nhất Dữ Liệu QLAHS")
        dlg.geometry("450x330")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.configure(bg="#FFFDF7")

        header = tk.Frame(dlg, bg="#8B0000", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(header, text="📂 NẠP & HỢP NHẤT DỮ LIỆU QLAHS", font=("Segoe UI", 11, "bold"), fg="#FEF08A", bg="#8B0000").pack(anchor="w")
        tk.Label(header, text="Chọn nguồn dữ liệu đầu vào cho bảng hồ sơ QLAHS hiện hành", font=("Segoe UI", 8, "italic"), fg="#FDE68A", bg="#8B0000").pack(anchor="w")
        tk.Frame(dlg, bg="#F59E0B", height=3).pack(fill=tk.X)

        body = tk.Frame(dlg, bg="#FFFDF7", padx=20, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        def _launch(fn):
            dlg.destroy()
            fn()

        actions = [
            ("📂  Chọn File Excel (.xlsx)", self.on_open_excel, "#991B1B", "#FFFFFF"),
            ("📋  Dán từ Clipboard", self.on_paste_clipboard, "#B45309", "#FFFFFF"),
            ("⚡  Đối Chiếu Hợp Nhất Nhiều File", self.on_reconcile_multiple_files, "#7F1D1D", "#FEF08A"),
            ("🗑️  Xóa danh sách đang nạp", self.on_clear, "#450A0A", "#FECACA"),
        ]
        for label, cb, bg_c, fg_c in actions:
            tk.Button(
                body,
                text=label,
                font=("Segoe UI", 10, "bold"),
                bg=bg_c,
                fg=fg_c,
                activebackground="#8B0000",
                activeforeground="#FFFFFF",
                anchor="w",
                padx=14,
                pady=8,
                relief=tk.FLAT,
                cursor="hand2",
                command=lambda f=cb: _launch(f),
            ).pack(fill=tk.X, pady=4)

        dlg.grab_set()
        dlg.focus_set()

    def _open_analysis_hub(self):
        """Open the unified 3-tab Red-Gold Analysis & Summary Hub."""
        AnalysisAndSummaryDialog(self, app=self)

    def _open_export_hub(self):
        """Compact Red-Gold modal for Stream A Excel & Poster export."""
        dlg = tk.Toplevel(self)
        dlg.title("⚡ Xuất Báo Cáo & Poster QLAHS")
        dlg.geometry("450x235")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.configure(bg="#FFFDF7")

        header = tk.Frame(dlg, bg="#8B0000", padx=16, pady=10)
        header.pack(fill=tk.X)
        tk.Label(header, text="⚡ XUẤT BÁO CÁO & POSTER QLAHS", font=("Segoe UI", 11, "bold"), fg="#FEF08A", bg="#8B0000").pack(anchor="w")
        tk.Label(header, text="Chọn hình thức xuất báo cáo tổng hợp hoặc danh sách chuyên đề", font=("Segoe UI", 8, "italic"), fg="#FDE68A", bg="#8B0000").pack(anchor="w")
        tk.Frame(dlg, bg="#F59E0B", height=3).pack(fill=tk.X)

        body = tk.Frame(dlg, bg="#FFFDF7", padx=20, pady=18)
        body.pack(fill=tk.BOTH, expand=True)

        def _launch(fn):
            dlg.destroy()
            fn()

        actions = [
            ("📥  Xuất Excel Tổng & Biểu Đồ", self.on_export_excel, "#991B1B", "#FFFFFF"),
            ("📑  Xuất Chuyên Đề / Poster Theo Yêu Cầu", self.on_custom_list_export, "#B45309", "#FFFFFF"),
        ]
        for label, cb, bg_c, fg_c in actions:
            tk.Button(
                body,
                text=label,
                font=("Segoe UI", 10, "bold"),
                bg=bg_c,
                fg=fg_c,
                activebackground="#8B0000",
                activeforeground="#FFFFFF",
                anchor="w",
                padx=14,
                pady=10,
                relief=tk.FLAT,
                cursor="hand2",
                command=lambda f=cb: _launch(f),
            ).pack(fill=tk.X, pady=5)

        dlg.grab_set()
        dlg.focus_set()

    def on_diff_analysis(self):
        """Mở hộp thoại so sánh biến động giữa 2 kỳ báo cáo (Diff Analysis)."""
        DiffAnalysisDialog(self, current_records=self.records, current_format=self.data_format)

    def on_report_summary(self):
        """Mở hộp thoại trích yếu báo cáo nghiệp vụ tự động."""
        if not self.records:
            messagebox.showwarning(
                "Chưa có dữ liệu",
                "Vui lòng nạp ít nhất một danh sách dữ liệu QLAHS (mở file hoặc dán clipboard) trước khi xuất báo cáo trích yếu.",
                parent=self
            )
            return
        ReportSummaryDialog(self, records=self.records, data_format=self.data_format, config=CURRENT_CONFIG)

    def on_overdue_summary(self):
        """Mở cửa sổ Tổng hợp Danh sách Quá hạn, Đối chiếu Giải trình & Xuất DATA TỔNG + 4 Ảnh Poster."""
        OverdueSummaryDialog(self)

    def on_hsksdt(self):
        """Mở cửa sổ Hồ sơ Kiểm sát Điện tử (HSKSDT) - Tổng hợp, Lọc án kiểm tra, Cập nhật & Xuất Poster."""
        HsksdtDialog(self)

    def on_enrich_tdc_from_legacy(self):
        """Đọc streaming Sổ Tổng Hợp Vụ Án cũ (Tong_hop_Vu_an.xlsx) để điền bổ sung ô trống Số/Ngày/Cơ quan TĐC–ĐC."""
        if not self.records or self.data_format not in ("CASE", "CASE_REPORT", "STANDARDIZED_CASE"):
            messagebox.showwarning(
                "Chưa có dữ liệu vụ án",
                "Vui lòng nạp danh sách vụ án (copy tay hoặc file đã chuẩn hóa) trước khi bồi đắp Số/Ngày TĐC–ĐC từ sổ tổng hợp cũ.",
                parent=self,
            )
            return

        legacy_path = filedialog.askopenfilename(
            parent=self,
            title="Chọn file Sổ Tổng Hợp Vụ Án cũ (vd: Tong_hop_Vu_an.xlsx)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not legacy_path:
            return

        from qlahs_app.tdc_lookup import (
            enrich_cases_tdc_from_lookup,
            load_tdc_lookup_from_tong_hop,
        )

        prog = LoadingDialog(self, "Đang quét Sổ Tổng Hợp cũ", "Đang quét streaming Sổ Tổng Hợp cũ (~1 phút lần đầu)...")

        def _worker():
            try:
                lookup = load_tdc_lookup_from_tong_hop(
                    legacy_path,
                    prefer_source="CQĐT",
                    progress_cb=lambda t, s: self.after(
                        0,
                        lambda tt=t, ss=s: prog.update_message(tt, ss) if prog.winfo_exists() else None,
                    ),
                )
                stats = enrich_cases_tdc_from_lookup(
                    self.records,
                    lookup,
                    overwrite=False,
                )

                def _done():
                    prog.close()
                    self.refresh_views()
                    play_startup_sound()
                    messagebox.showinfo(
                        "Hoàn tất bồi đắp TĐC/ĐC",
                        (
                            f"Đã tra cứu xong {len(lookup):,} mã vụ án từ sổ tổng hợp cũ.\n"
                            f"(Ưu tiên CQĐT, dự phòng VKS — chỉ điền ô đang trống)\n\n"
                            f"• Số vụ khớp mã: {stats['matched_cases']:,}/{stats['total_records']:,}\n"
                            f"• Điền bổ sung Số QĐ TĐC/ĐC: {stats['filled_so_qd']:,}\n"
                            f"• Điền bổ sung Ngày QĐ TĐC/ĐC: {stats['filled_ngay_qd']:,}\n"
                            f"• Điền bổ sung Cơ quan ra QĐ: {stats['filled_co_quan']:,}"
                        ),
                        parent=self,
                    )

                self.after(0, _done)
            except Exception as exc:
                def _err(e=exc):
                    prog.close()
                    messagebox.showerror(
                        "Lỗi đọc file tổng hợp cũ",
                        f"Không thể đọc file đã chọn:\n{e}",
                        parent=self,
                    )

                self.after(0, _err)

        threading.Thread(target=_worker, daemon=True).start()

    def on_open_settings(self):
        """Mở bảng cấu hình quy tắc mở (Settings)."""
        SettingsDialog(self, config=CURRENT_CONFIG, on_save_cb=self._on_settings_saved)

    def _on_settings_saved(self, new_cfg):
        """Áp dụng các cấu hình mới trực tiếp lên giao diện đang chạy."""
        agency = new_cfg.get("agency_name", DEFAULT_APP_CONFIG["agency_name"])
        author = new_cfg.get("author_title", DEFAULT_APP_CONFIG["author_title"])
        self.title(f"{agency} - Hệ thống Chuẩn hóa & Đối Chiếu QLAHS (Version 2.1 Offline)")
        if hasattr(self, "lbl_footer_author"):
            self.lbl_footer_author.config(text=f"Phát triển bởi: {author}")
        # Cập nhật lại views nếu đang có records
        if self.records:
            self.refresh_views()

    def _update_header_clock(self):
        """Cập nhật đồng hồ ngày giờ thực tế mỗi giây trên thanh tiêu đề."""
        try:
            if not self.winfo_exists():
                return
            now = datetime.now()
            thu_map = {
                0: "Thứ Hai",
                1: "Thứ Ba",
                2: "Thứ Tư",
                3: "Thứ Năm",
                4: "Thứ Sáu",
                5: "Thứ Bảy",
                6: "Chủ Nhật",
            }
            thu_str = thu_map.get(now.weekday(), "")
            clock_str = f"🕒 {now.strftime('%H:%M:%S')}  •  {thu_str}, {now.strftime('%d/%m/%Y')}"
            self.lbl_header_clock.config(text=clock_str)
            self.after(1000, self._update_header_clock)
        except Exception:
            pass


from qlahs_app.overdue_ui import OverdueSummaryDialog
