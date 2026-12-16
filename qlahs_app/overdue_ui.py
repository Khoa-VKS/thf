#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Standalone UI for Overdue Summary (Tong hop qua han)."""
import os
import threading
import time
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext

from qlahs_app.config import get_resource_path
from qlahs_app.exporters import POSTER_TEMPLATE_NAMES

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
            text=f"NTQLAHS v1.1  •  {title}",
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


class OverdueSummaryDialog(tk.Toplevel):
    """Cửa sổ độc lập để Tổng hợp Quá hạn (Vụ án, Tạm giữ, Tạm giam, Nguồn tin) và xuất DATA TỔNG + 4 Poster."""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("⏱️ Tổng Hợp Danh Sách Quá Hạn & Đối Chiếu Giải Trình (DATA TỔNG)")
        self.geometry("820x620")
        self.configure(bg="#F8FAFC")
        self.transient(parent)

        self._dataset = None
        self._pivots = None
        self._exp_map = {}
        self._loading_dlg = None
        self._last_out_dir = None

        self.source_var = tk.StringVar()
        self.explain_var = tk.StringVar()
        self.copy_tay_var = tk.StringVar()
        self.min_days_var = tk.StringVar(value="15")
        saved_tpl_id = self._load_saved_template_id()
        self.tpl_var = tk.StringVar(value=POSTER_TEMPLATE_NAMES.get(saved_tpl_id, POSTER_TEMPLATE_NAMES.get(1, "")))
        self.subtitle_var = tk.StringVar(value=self._format_now_subtitle())

        self._build_ui()

    @staticmethod
    def _format_now_subtitle() -> str:
        now = datetime.now()
        return f"CẬP NHẬT LÚC {now.hour}h{now.minute:02d} NGÀY {now.strftime('%d/%m/%Y')}"

    @staticmethod
    def _prefs_path() -> str:
        try:
            from qlahs_app.overdue_aggregator import get_app_data_dir
            base_dir = get_app_data_dir()
        except Exception:
            base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        return os.path.join(base_dir, "overdue_prefs.json")

    def _load_saved_template_id(self) -> int:
        try:
            import json
            p = self._prefs_path()
            if os.path.isfile(p):
                with open(p, "r", encoding="utf-8") as f:
                    data = json.load(f)
                tid = int(data.get("template_id", 1))
                if tid in POSTER_TEMPLATE_NAMES:
                    return tid
        except Exception:
            pass
        return 1

    def _on_template_changed(self, _event=None):
        try:
            import json
            tid = _template_id_from_label(self.tpl_var.get())
            with open(self._prefs_path(), "w", encoding="utf-8") as f:
                json.dump({"template_id": tid}, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _preview_poster_templates(self):
        try:
            import webbrowser
            from pathlib import Path
            tpl_path = get_resource_path(os.path.join("qlahs_app", "poster_template.html"))
            if tpl_path and os.path.isfile(tpl_path):
                webbrowser.open(Path(tpl_path).as_uri())
            else:
                messagebox.showwarning("Không tìm thấy mẫu", "Không tìm thấy tệp poster_template.html.", parent=self)
        except Exception as exc:
            messagebox.showerror("Lỗi mở xem mẫu", str(exc), parent=self)

    def _build_ui(self):
        hdr = tk.Frame(self, bg="#991B1B", pady=12, padx=16)
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr,
            text="⏱️ TỔNG HỢP DANH SÁCH QUÁ HẠN & ĐỐI CHIẾU GIẢI TRÌNH",
            font=("Segoe UI", 13, "bold"),
            bg="#991B1B",
            fg="white",
        ).pack(anchor="w")
        tk.Label(
            hdr,
            text="Gộp DATA VA + TẠM GIỮ + TẠM GIAM + NGUỒN TIN → Xuất DATA TỔNG.xlsx (8 sheet) & 4 Ảnh PNG Poster",
            font=("Segoe UI", 9),
            bg="#991B1B",
            fg="#FEE2E2",
        ).pack(anchor="w")

        frm = tk.Frame(self, bg="#F8FAFC", padx=16, pady=12)
        frm.pack(fill=tk.BOTH, expand=True)

        # 1. Chọn nguồn quá hạn (Thư mục hoặc .zip)
        r1 = tk.Frame(frm, bg="#F8FAFC")
        r1.pack(fill=tk.X, pady=4)
        tk.Label(r1, text="1. Nguồn dữ liệu quá hạn:", font=("Segoe UI", 9, "bold"), bg="#F8FAFC", width=22, anchor="w").pack(side=tk.LEFT)
        tk.Entry(r1, textvariable=self.source_var, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)
        tk.Button(r1, text="📁 Thư mục", command=self._pick_folder, bg="#E2E8F0", relief=tk.FLAT, padx=8, cursor="hand2").pack(side=tk.LEFT, padx=2)
        tk.Button(r1, text="🗜️ File .ZIP", command=self._pick_zip, bg="#E2E8F0", relief=tk.FLAT, padx=8, cursor="hand2").pack(side=tk.LEFT)

        # 2. Chọn file giải trình
        r2 = tk.Frame(frm, bg="#F8FAFC")
        r2.pack(fill=tk.X, pady=4)
        tk.Label(r2, text="2. File Giải trình (.xlsx):", font=("Segoe UI", 9, "bold"), bg="#F8FAFC", width=22, anchor="w").pack(side=tk.LEFT)
        tk.Entry(r2, textvariable=self.explain_var, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)
        tk.Button(r2, text="📄 Chọn File", command=self._pick_explain, bg="#E2E8F0", relief=tk.FLAT, padx=8, cursor="hand2").pack(side=tk.LEFT)

        # 3. File Copy Tay lấy tên KSV (tùy chọn)
        r2b = tk.Frame(frm, bg="#F8FAFC")
        r2b.pack(fill=tk.X, pady=4)
        tk.Label(r2b, text="3. File Copy Tay lấy tên KSV (.xlsx):", font=("Segoe UI", 9, "bold"), bg="#F8FAFC", width=28, anchor="w").pack(side=tk.LEFT)
        tk.Entry(r2b, textvariable=self.copy_tay_var, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)
        tk.Button(r2b, text="📄 Chọn File", command=self._pick_copy_tay, bg="#E2E8F0", relief=tk.FLAT, padx=8, cursor="hand2").pack(side=tk.LEFT)

        # 4. Tùy chọn
        r3 = tk.Frame(frm, bg="#F8FAFC")
        r3.pack(fill=tk.X, pady=6)
        tk.Label(r3, text="Lọc Nguồn tin quá hạn >=", font=("Segoe UI", 9), bg="#F8FAFC").pack(side=tk.LEFT)
        tk.Entry(r3, textvariable=self.min_days_var, width=5, font=("Segoe UI", 9), justify="center").pack(side=tk.LEFT, padx=4)
        tk.Label(r3, text="ngày   |   Mẫu Poster:", font=("Segoe UI", 9), bg="#F8FAFC").pack(side=tk.LEFT)
        tpl_combo = ttk.Combobox(r3, textvariable=self.tpl_var, values=list(POSTER_TEMPLATE_NAMES.values()), state="readonly", width=32)
        tpl_combo.pack(side=tk.LEFT, padx=6)
        tpl_combo.bind("<<ComboboxSelected>>", self._on_template_changed)
        tk.Button(
            r3, text="🎨 Xem 8 Mẫu", command=self._preview_poster_templates,
            bg="#DBEAFE", fg="#1E3A8A", font=("Segoe UI", 8, "bold"), relief=tk.FLAT, padx=8, pady=2, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 6))
        self.btn_import_roster = tk.Button(
            r3, text="👥 Nạp DS 57 Cán bộ (.xlsx)", command=self._import_staff_roster,
            bg="#E2E8F0", fg="#1E293B", font=("Segoe UI", 8), relief=tk.FLAT, padx=8, pady=2, cursor="hand2"
        )
        self.btn_import_roster.pack(side=tk.RIGHT)

        # 4b. Cố định giờ trên tiêu đề phụ Poster
        r3b = tk.Frame(frm, bg="#F8FAFC")
        r3b.pack(fill=tk.X, pady=(0, 4))
        tk.Label(r3b, text="Tiêu đề giờ Poster:", font=("Segoe UI", 9, "bold"), bg="#F8FAFC", width=22, anchor="w").pack(side=tk.LEFT)
        tk.Entry(r3b, textvariable=self.subtitle_var, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)
        tk.Button(
            r3b, text="🕒 Lấy giờ hiện tại",
            command=lambda: self.subtitle_var.set(self._format_now_subtitle()),
            bg="#E2E8F0", fg="#1E293B", font=("Segoe UI", 8), relief=tk.FLAT, padx=8, pady=2, cursor="hand2"
        ).pack(side=tk.LEFT)

        # Nút chạy
        act = tk.Frame(frm, bg="#F8FAFC", pady=8)
        act.pack(fill=tk.X)
        self.btn_run = tk.Button(
            act, text="🚀 Chạy Tổng Hợp & Đối Chiếu", font=("Segoe UI", 10, "bold"),
            bg="#1E3A8A", fg="white", padx=14, pady=6, relief=tk.FLAT, cursor="hand2", command=self._run_process
        )
        self.btn_run.pack(side=tk.LEFT)

        self.btn_export_all = tk.Button(
            act, text="⚡ Xuất DATA TỔNG.xlsx + 4 Ảnh Poster", font=("Segoe UI", 10, "bold"),
            bg="#059669", fg="white", padx=14, pady=6, relief=tk.FLAT, cursor="hand2", state=tk.DISABLED, command=self._export_all
        )
        self.btn_export_all.pack(side=tk.LEFT, padx=8)

        self.btn_export_ksv = tk.Button(
            act, text="📤 Xuất Kho KSV (.xlsx)", font=("Segoe UI", 9, "bold"),
            bg="#0F766E", fg="white", padx=12, pady=6, relief=tk.FLAT, cursor="hand2", command=self._export_ksv_cache
        )
        self.btn_export_ksv.pack(side=tk.LEFT)

        # Hàng xuất riêng theo Đơn vị (không Pivot + 4 ảnh KSV)
        act_unit = tk.Frame(frm, bg="#F8FAFC")
        act_unit.pack(fill=tk.X, pady=(0, 6))
        tk.Label(act_unit, text="Xuất riêng Đơn vị:", font=("Segoe UI", 9, "bold"), bg="#F8FAFC", fg="#334155").pack(side=tk.LEFT)
        self.unit_var = tk.StringVar(value="")
        self.cbo_unit = ttk.Combobox(act_unit, textvariable=self.unit_var, values=[], state="disabled", width=32)
        self.cbo_unit.pack(side=tk.LEFT, padx=8)
        self.btn_export_unit = tk.Button(
            act_unit, text="🏢 Xuất Riêng Đơn Vị (.xlsx + 4 Ảnh KSV)", font=("Segoe UI", 9, "bold"),
            bg="#7C3AED", fg="white", padx=12, pady=5, relief=tk.FLAT, cursor="hand2", state=tk.DISABLED, command=self._export_unit
        )
        self.btn_export_unit.pack(side=tk.LEFT)
        self.btn_open_out = tk.Button(
            act_unit, text="📂 Mở thư mục", font=("Segoe UI", 9),
            bg="#E2E8F0", fg="#1E293B", padx=10, pady=5, relief=tk.FLAT, cursor="hand2", state=tk.DISABLED, command=self._open_output_dir
        )
        self.btn_open_out.pack(side=tk.RIGHT)

        # Log / Kết quả
        self.txt_log = scrolledtext.ScrolledText(
            frm, font=("Consolas", 9), bg="#FFFFFF", fg="#0F172A", relief=tk.SOLID, borderwidth=1, height=18, state=tk.DISABLED
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True, pady=(6, 0))
        self._log("Chọn Thư mục/ZIP quá hạn và File Giải trình (.xlsx), sau đó bấm 'Chạy Tổng Hợp & Đối Chiếu'.")

    def _log(self, msg: str):
        if not self.winfo_exists():
            return
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.insert(tk.END, msg + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state=tk.DISABLED)

    def _clear_log(self):
        if not self.winfo_exists():
            return
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.config(state=tk.DISABLED)

    def _set_busy(self, is_busy: bool):
        if not self.winfo_exists():
            return
        if is_busy:
            self.btn_run.config(state=tk.DISABLED)
            self.btn_export_all.config(state=tk.DISABLED)
            self.btn_export_unit.config(state=tk.DISABLED)
            self.cbo_unit.config(state="disabled")
            self.btn_export_ksv.config(state=tk.DISABLED)
            self.btn_import_roster.config(state=tk.DISABLED)
        else:
            self.btn_run.config(state=tk.NORMAL)
            self.btn_export_ksv.config(state=tk.NORMAL)
            self.btn_import_roster.config(state=tk.NORMAL)
            has_ds = self._dataset is not None
            self.btn_export_all.config(state=tk.NORMAL if has_ds else tk.DISABLED)
            has_units = bool(has_ds and self.cbo_unit["values"])
            self.cbo_unit.config(state="readonly" if has_units else "disabled")
            self.btn_export_unit.config(state=tk.NORMAL if (has_units and self.unit_var.get().strip()) else tk.DISABLED)

    def _open_output_dir(self, path: str = None):
        target = path or self._last_out_dir
        if target and os.path.isdir(target):
            try:
                if hasattr(os, "startfile"):
                    os.startfile(target)
            except Exception as exc:
                messagebox.showerror("Lỗi mở thư mục", str(exc), parent=self)

    def _pick_folder(self):
        p = filedialog.askdirectory(title="Chọn thư mục chứa DATA VA, TẠM GIAM, TẠM GIỮ, NGUỒN TIN.xlsx", parent=self)
        if p:
            self.source_var.set(p)

    def _pick_zip(self):
        p = filedialog.askopenfilename(title="Chọn file .ZIP dữ liệu quá hạn", filetypes=[("Zip files", "*.zip")], parent=self)
        if p:
            self.source_var.set(p)

    def _pick_explain(self):
        p = filedialog.askopenfilename(title="Chọn File Giải trình (.xlsx)", filetypes=[("Excel files", "*.xlsx")], parent=self)
        if p:
            self.explain_var.set(p)

    def _pick_copy_tay(self):
        p = filedialog.askopenfilename(title="Chọn File Copy Tay lấy tên KSV (.xlsx)", filetypes=[("Excel files", "*.xlsx")], parent=self)
        if p:
            self.copy_tay_var.set(p)

    def _import_staff_roster(self):
        p = filedialog.askopenfilename(title="Chọn File Danh sách Cán bộ (.xlsx)", filetypes=[("Excel files", "*.xlsx")], parent=self)
        if not p:
            return
        try:
            from qlahs_app.overdue_aggregator import import_staff_roster_from_xlsx
            roster = import_staff_roster_from_xlsx(p)
            count = len(roster)
            if count == 0:
                self._log(f"⚠️ Không đọc được cán bộ nào từ file: {os.path.basename(p)}")
                messagebox.showwarning(
                    "Không có dữ liệu cán bộ",
                    "Không tìm thấy cán bộ hợp lệ nào (0 cán bộ) trong file đã chọn.\nVui lòng kiểm tra lại cấu trúc cột Họ tên / Chức vụ.",
                    parent=self,
                )
            else:
                self._log(f"👥 Đã nạp danh sách {count} cán bộ từ: {os.path.basename(p)}")
                messagebox.showinfo("Nạp danh sách cán bộ", f"Đã nạp thành công {count} cán bộ vào bộ nhớ tra cứu.", parent=self)
        except Exception as exc:
            messagebox.showerror("Lỗi nạp danh sách", f"Không thể nạp file danh sách cán bộ:\n{exc}", parent=self)

    def _export_ksv_cache(self):
        out = filedialog.asksaveasfilename(
            title="Lưu Danh sách Kho tra cứu KSV (.xlsx)",
            defaultextension=".xlsx",
            initialfile="DANH_SACH_TRA_CUU_KSV_PHONG_2.xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            parent=self,
        )
        if not out:
            return
        try:
            from qlahs_app.overdue_aggregator import export_ksv_cache_xlsx
            count = export_ksv_cache_xlsx(out)
            self._log(f"📤 Đã xuất Kho tra cứu KSV ({count:,} vụ án): {out}")
            messagebox.showinfo("Xuất thành công", f"Đã xuất {count:,} vụ án ra file:\n{out}", parent=self)
        except Exception as exc:
            messagebox.showerror("Lỗi xuất Kho KSV", str(exc), parent=self)

    def _show_loading(self, title: str, message: str, subtext: str = ""):
        self._close_loading()
        dlg = LoadingDialog(self, title=title, message=message)
        if subtext:
            dlg.update_message(message, subtext)
        self._loading_dlg = dlg
        return dlg

    def _update_loading(self, message: str, subtext: str = ""):
        if not self.winfo_exists():
            return
        dlg = self._loading_dlg
        if dlg is not None:
            dlg.update_message(message, subtext)

    def _close_loading(self):
        dlg = self._loading_dlg
        self._loading_dlg = None
        if dlg is not None:
            dlg.close()

    def _run_process(self):
        src = self.source_var.get().strip()
        exp = self.explain_var.get().strip()
        copy_tay = self.copy_tay_var.get().strip()
        if not src or not os.path.exists(src):
            messagebox.showwarning("Thiếu nguồn", "Vui lòng chọn Thư mục hoặc file .ZIP dữ liệu quá hạn.", parent=self)
            return
        raw_days = self.min_days_var.get().strip()
        warn_msgs = []
        try:
            min_days = int(raw_days or "15")
            if min_days < 0:
                raise ValueError("negative")
        except ValueError:
            min_days = 15
            self.min_days_var.set("15")
            warn_msgs.append(f"⚠️ Số ngày lọc Nguồn tin '{raw_days}' không hợp lệ, đã tự đặt lại về 15 ngày.")

        if exp and not os.path.isfile(exp):
            warn_msgs.append(f"⚠️ File Giải trình không tồn tại: {exp} (sẽ bỏ qua đối chiếu giải trình).")
        if copy_tay and not os.path.isfile(copy_tay):
            warn_msgs.append(f"⚠️ File Copy Tay không tồn tại: {copy_tay} (sẽ bỏ qua tra cứu từ Copy Tay).")

        self._dataset = None
        self._pivots = None
        self._exp_map = {}
        self.unit_var.set("")
        self.cbo_unit.config(values=[], state="disabled")
        self._set_busy(True)
        self._clear_log()
        for w in warn_msgs:
            self._log(w)
        self._log("⏳ Đang quét dữ liệu và đối chiếu...")
        self._show_loading(
            "Tổng hợp Danh sách Quá hạn",
            "Đang quét dữ liệu và đối chiếu giải trình...",
            "Bước 1/3: Đang nạp File Giải trình...",
        )

        def worker():
            try:
                from qlahs_app.overdue_aggregator import (
                    compute_pivot_summary,
                    enrich_vu_an_officers,
                    load_staff_roster,
                    parse_copy_tay_file,
                    parse_explanation_file,
                    reconcile_overdue_dataset,
                    scan_overdue_source,
                )
                exp_map = parse_explanation_file(exp) if exp and os.path.isfile(exp) else {}
                copy_tay_map = {}
                if copy_tay and os.path.isfile(copy_tay):
                    copy_tay_map = parse_copy_tay_file(copy_tay)
                    cnt_ct = len(copy_tay_map)
                    self.after(0, lambda c=cnt_ct: self._log(f"📋 Đã đọc File Copy Tay: {c:,} vụ án có thông tin cán bộ."))
                self.after(
                    0,
                    lambda: self._update_loading(
                        "Đang quét dữ liệu Vụ án, Tạm giữ, Tạm giam, Nguồn tin...",
                        "Bước 2/3: Đang đọc & chuẩn hóa dữ liệu nguồn...",
                    ),
                )
                ds = scan_overdue_source(src, min_tin_bao_days=min_days)
                self.after(
                    0,
                    lambda: self._update_loading(
                        "Đang đối chiếu giải trình & tính bảng Pivot...",
                        "Bước 3/3: Đang tổng hợp số liệu theo đơn vị...",
                    ),
                )
                reconcile_overdue_dataset(ds, exp_map)
                enrich_vu_an_officers(ds, staff_roster=load_staff_roster(), copy_tay_map=copy_tay_map)
                pivots = {
                    "vuan": compute_pivot_summary(ds.vu_an_rows, with_stages=True),
                    "tamgiu": compute_pivot_summary(ds.tam_giu_rows, with_stages=False),
                    "tamgiam": compute_pivot_summary(ds.tam_giam_rows, with_stages=True, excluded_stages={"Sơ thẩm"}),
                    "tinbao": compute_pivot_summary(ds.nguon_tin_rows, with_stages=False),
                }
                self.after(0, lambda: self._on_done(ds, pivots, exp_map))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_done(self, ds, pivots, exp_map):
        if not self.winfo_exists():
            return
        self._close_loading()
        self._dataset = ds
        self._pivots = pivots
        self._exp_map = exp_map
        from qlahs_app.overdue_aggregator import get_dataset_units
        units = get_dataset_units(ds)
        if units:
            self.cbo_unit.config(values=units, state="readonly")
            self.unit_var.set(units[0])
        else:
            self.cbo_unit.config(values=[], state="disabled")
            self.unit_var.set("")
        self._set_busy(False)

        st = ds.stats
        self._log(f"✅ Đã nạp File giải trình: {len(exp_map):,} khóa tra cứu.")
        self._log(f"✅ DATA VỤ ÁN: {st['vu_an_count']} dòng (ĐÃ GIẢI TRÌNH: {sum(r['ĐÃ GIẢI TRÌNH'] for r in pivots['vuan'])})")
        self._log(f"👤 Vụ án Phòng 2 đã điền cán bộ: {st.get('vu_an_p2_matched', 0)}/{st.get('vu_an_p2_total', 0)} (các đơn vị khác để trống)")
        if st.get("discrepancy_count", 0) > 0:
            self._log(f"⚠️ Phát hiện {st['discrepancy_count']} mã vụ án có sai lệch giữa các nguồn KSV (sẽ xuất kèm sheet ĐỐI CHIẾU SAI LỆCH).")
        self._log(f"✅ DATA TẠM GIỮ: {st['tam_giu_count']} dòng")
        self._log(f"✅ DATA TẠM GIAM: {st['tam_giam_count']} dòng (khử trùng từ {st['tam_giam_raw']} dòng gốc; ĐÃ GIẢI TRÌNH: {sum(r['ĐÃ GIẢI TRÌNH'] for r in pivots['tamgiam'])})")
        self._log(f"✅ DATA NGUỒN TIN: {st['nguon_tin_count']} dòng (lọc từ {st['nguon_tin_raw']} dòng gốc; ĐÃ GIẢI TRÌNH: {sum(r['ĐÃ GIẢI TRÌNH'] for r in pivots['tinbao'])})")
        if ds.warnings:
            self._log("\n⚠️ CẢNH BÁO NHẬN DIỆN ĐƠN VỊ:")
            for w in ds.warnings:
                self._log(f"  - {w}")
        self._log("\n👉 Hoàn tất đối chiếu! Bấm '⚡ Xuất DATA TỔNG.xlsx + 4 Ảnh Poster' hoặc chọn Đơn vị để '🏢 Xuất Riêng Đơn Vị'.")

    def _on_error(self, exc):
        if not self.winfo_exists():
            return
        self._close_loading()
        self._set_busy(False)
        self._log(f"❌ Lỗi: {exc}")
        messagebox.showerror("Lỗi xử lý", str(exc), parent=self)

    def _export_all(self):
        if not self._dataset:
            return
        out_dir = filedialog.askdirectory(title="Chọn thư mục lưu DATA TỔNG.xlsx và 4 Ảnh Poster", parent=self)
        if not out_dir:
            return
        tpl_id = _template_id_from_label(self.tpl_var.get())
        sub_text = self.subtitle_var.get().strip() or self._format_now_subtitle()
        self._set_busy(True)
        self._log(f"\n⏳ Đang xuất DATA TỔNG.xlsx và 4 ảnh PNG Poster vào: {out_dir}")
        self._show_loading(
            "Xuất DATA TỔNG & Poster",
            "Đang ghi file DATA TỔNG.xlsx và dựng PivotTable...",
            "Bước 1/2: Đang xuất 8 sheet dữ liệu & PivotTable gốc qua Excel...",
        )

        def worker():
            try:
                from qlahs_app.overdue_aggregator import export_data_tong_xlsx, export_overdue_posters
                stamp = datetime.now().strftime("%d%m%Y_%Hh%M")
                out_xlsx = os.path.join(out_dir, f"DATA_TONG_{stamp}.xlsx")
                pivots = export_data_tong_xlsx(self._dataset, out_xlsx)
                self.after(
                    0,
                    lambda: self._update_loading(
                        "Đang xuất 4 ảnh PNG Poster...",
                        "Bước 2/2: Đang kết xuất hình ảnh Poster Vụ án, Tạm giữ, Tạm giam, Nguồn tin...",
                    ),
                )
                pngs = export_overdue_posters(pivots, out_dir, subtitle=sub_text, template_id=tpl_id)
                self.after(0, lambda: self._on_exported(out_dir, out_xlsx, pngs))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_exported(self, out_dir, out_xlsx, pngs):
        if not self.winfo_exists():
            return
        self._close_loading()
        self._last_out_dir = out_dir
        self.btn_open_out.config(state=tk.NORMAL)
        self._set_busy(False)
        self._log(f"🎉 Đã xuất Excel: {out_xlsx}")
        for p in pngs:
            self._log(f"🖼️ Đã xuất Poster: {p}")
        if len(pngs) == 0:
            self._log("⚠️ Không xuất được ảnh PNG Poster nào (kiểm tra Microsoft Edge / Google Chrome).")
            if messagebox.askyesno(
                "Xuất Excel xong (Thiếu ảnh Poster)",
                f"Đã xuất file Excel:\n{out_xlsx}\n\nKhông tạo được ảnh PNG Poster nào (có thể thiếu Edge/Chrome).\nBạn có muốn mở thư mục kết quả không?",
                parent=self,
            ):
                self._open_output_dir(out_dir)
        else:
            if messagebox.askyesno(
                "Hoàn tất",
                f"Đã xuất xong DATA TỔNG.xlsx và {len(pngs)} ảnh PNG Poster!\n\nBạn có muốn mở thư mục kết quả không?",
                parent=self,
            ):
                self._open_output_dir(out_dir)

    def _export_unit(self):
        if not self._dataset:
            return
        unit_name = self.unit_var.get().strip()
        if not unit_name:
            messagebox.showwarning("Chưa chọn Đơn vị", "Vui lòng chọn Đơn vị cần xuất riêng.", parent=self)
            return
        out_dir = filedialog.askdirectory(title=f"Chọn thư mục lưu dữ liệu riêng cho {unit_name}", parent=self)
        if not out_dir:
            return
        tpl_id = _template_id_from_label(self.tpl_var.get())
        sub_text = self.subtitle_var.get().strip() or self._format_now_subtitle()
        self._set_busy(True)
        self._log(f"\n⏳ Đang xuất riêng cho [{unit_name}] (4 sheet thông tin + 4 ảnh KSV) vào: {out_dir}")
        self._show_loading(
            "Xuất Riêng Đơn Vị",
            f"Đang xuất dữ liệu riêng cho {unit_name}...",
            "Bước 1/2: Đang xuất 4 sheet DATA (không PivotTable)...",
        )

        def worker():
            try:
                from qlahs_app.overdue_aggregator import (
                    _slugify_unit_filename,
                    export_unit_data_xlsx,
                    export_unit_ksv_posters,
                )
                stamp = datetime.now().strftime("%d%m%Y_%Hh%M")
                slug = _slugify_unit_filename(unit_name)
                out_xlsx = os.path.join(out_dir, f"DATA_{slug}_{stamp}.xlsx")
                export_unit_data_xlsx(self._dataset, unit_name, out_xlsx)
                self.after(
                    0,
                    lambda: self._update_loading(
                        "Đang xuất 4 ảnh PNG theo tên KSV...",
                        "Bước 2/2: Đang kết xuất 4 Poster Vụ án, Tạm giam, Tạm giữ, Nguồn tin theo KSV...",
                    ),
                )
                pngs = export_unit_ksv_posters(self._dataset, unit_name, out_dir, subtitle=sub_text, template_id=tpl_id)
                self.after(0, lambda: self._on_unit_exported(unit_name, out_dir, out_xlsx, pngs))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_unit_exported(self, unit_name, out_dir, out_xlsx, pngs):
        if not self.winfo_exists():
            return
        self._close_loading()
        self._last_out_dir = out_dir
        self.btn_open_out.config(state=tk.NORMAL)
        self._set_busy(False)
        self._log(f"🎉 [{unit_name}] Đã xuất Excel (không Pivot): {out_xlsx}")
        for p in pngs:
            self._log(f"🖼️ [{unit_name}] Đã xuất Poster KSV: {p}")
        if len(pngs) == 0:
            self._log(f"⚠️ [{unit_name}] Không xuất được ảnh PNG KSV nào (kiểm tra Microsoft Edge / Google Chrome hoặc dữ liệu KSV).")
            if messagebox.askyesno(
                "Xuất Excel xong (Thiếu ảnh Poster)",
                f"Đã xuất dữ liệu riêng cho {unit_name}:\n{out_xlsx}\n\nKhông tạo được ảnh PNG KSV nào (có thể thiếu Edge/Chrome).\nBạn có muốn mở thư mục kết quả không?",
                parent=self,
            ):
                self._open_output_dir(out_dir)
        else:
            if messagebox.askyesno(
                "Hoàn tất",
                f"Đã xuất xong dữ liệu riêng cho {unit_name} và {len(pngs)} ảnh PNG theo KSV!\n\nBạn có muốn mở thư mục kết quả không?",
                parent=self,
            ):
                self._open_output_dir(out_dir)


