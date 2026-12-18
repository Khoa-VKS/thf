# -*- coding: utf-8 -*-
"""
Desktop UI dialog for Electronic Case Monitoring (Hồ sơ Kiểm sát Điện tử - HSKSDT).
Integrates Fixed Master File persistence, Step 1 aggregation/filtering, and
Step 2 result update, PivotTable refresh, and Poster PNG generation.
"""

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

from qlahs_app.hsksdt.audit_logger import log_audit_event
from qlahs_app.hsksdt.config_store import load_config, save_config
from qlahs_app.hsksdt.core import buoc_1_tong_hop_va_loc, buoc_2_cap_nhat_va_bao_cao, preview_hsksdt_file
from qlahs_app.hsksdt.poster_generator import POSTER_TEMPLATES, generate_bang_theo_doi_poster
from qlahs_app.sound_fx import play_startup_sound


class HsksdtDialog(tk.Toplevel):
    """Independent dialog for HSKSDT 2-step workflow (Step 1: Aggregate & Filter, Step 2: Update & Poster)."""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("📁 Hồ Sơ Kiểm Sát Điện Tử - Tổng Hợp, Kiểm Tra & Báo Cáo")
        self.geometry("1040x820")
        self.minsize(920, 720)
        self.configure(bg="#F8FAFC")
        self.transient(parent)

        self._cfg = load_config()
        self._b1_files = []
        self._is_running = False

        self._last_master_path = ""
        self._last_poster_path = ""
        self._last_output_dir = ""
        self._last_preview_data = None
        self._poster_photo = None

        self.fixed_master_var = tk.StringVar(value=self._cfg.get("fixed_master_path", ""))
        self.auto_open_var = tk.BooleanVar(value=bool(self._cfg.get("auto_open_results", True)))
        self.b1_input_var = tk.StringVar()
        self.b1_manual_master_var = tk.StringVar()
        self.b1_days_var = tk.StringVar(value=str(self._cfg.get("last_check_days", 16) or 16))

        self.b2_kt_var = tk.StringVar()
        self.b2_manual_master_var = tk.StringVar()
        self.b2_poster_date_var = tk.StringVar()

        self._tpl_options = [f"{k}. {v}" if not str(v).startswith(f"Mẫu {k}") else v for k, v in POSTER_TEMPLATES.items()]
        self._tpl_map = {opt: k for opt, k in zip(self._tpl_options, POSTER_TEMPLATES.keys())}
        self.b2_tpl_var = tk.StringVar(value=self._tpl_options[0] if self._tpl_options else "Mẫu 1")

        self.status_var = tk.StringVar(value="Sẵn sàng. Chọn dữ liệu đầu vào để bắt đầu.")

        self._build_ui()
        self._refresh_fixed_master_ui()
        self._refresh_pending_sync_button()
        fm_init = self.fixed_master_var.get().strip()
        if fm_init and os.path.isfile(fm_init):
            self.after(150, lambda p=fm_init: self._trigger_auto_preview(p))

    def _build_ui(self):
        # Header banner (Red-Gold VKSND theme)
        hdr = tk.Frame(self, bg="#7F1D1D", pady=10, padx=16)
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr,
            text="⚖️ HỒ SƠ KIỂM SÁT ĐIỆN TỬ (HSKSDT)",
            font=("Segoe UI", 13, "bold"),
            bg="#7F1D1D",
            fg="#FEF3C7",
        ).pack(anchor="w")
        tk.Label(
            hdr,
            text="Bước 1: Tổng hợp đơn vị & Lọc án KT  →  Bước 2: Cập nhật File Tổng & Xuất Poster",
            font=("Segoe UI", 9),
            bg="#7F1D1D",
            fg="#FDE68A",
        ).pack(anchor="w")
        tk.Frame(self, bg="#F59E0B", height=2).pack(fill=tk.X)

        # Main 2-column layout: Left Sidebar (Controls) + Right Workspace (KPI, Tabs, Log)
        main_wrap = tk.Frame(self, bg="#FFFDF9", padx=12, pady=10)
        main_wrap.pack(fill=tk.BOTH, expand=True)

        sidebar = tk.Frame(
            main_wrap,
            bg="#FFFBEB",
            width=355,
            padx=10,
            pady=10,
            highlightbackground="#FDE68A",
            highlightthickness=1,
        )
        sidebar.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        sidebar.pack_propagate(False)

        workspace = tk.Frame(main_wrap, bg="#FFFDF9")
        workspace.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # --- Left Sidebar: Fixed Master Card ---
        fm_frame = tk.LabelFrame(
            sidebar,
            text=" 📌 File Tổng Mặc Định ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#991B1B",
            padx=8,
            pady=6,
            relief=tk.GROOVE,
        )
        fm_frame.pack(fill=tk.X, pady=(0, 8))

        fm_top = tk.Frame(fm_frame, bg="#FFFFFF")
        fm_top.pack(fill=tk.X)
        self.lbl_fm_badge = tk.Label(
            fm_top,
            text="",
            font=("Segoe UI", 8, "bold"),
            padx=6,
            pady=3,
            anchor="w",
            wraplength=220,
            justify="left",
        )
        self.lbl_fm_badge.pack(side=tk.LEFT, fill=tk.X, expand=True)

        tk.Button(
            fm_top,
            text="Đổi",
            command=self._pick_fixed_master,
            font=("Segoe UI", 8, "bold"),
            bg="#B91C1C",
            fg="#FFFFFF",
            activebackground="#991B1B",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=8,
            pady=3,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(4, 2))

        self.btn_clear_fm = tk.Button(
            fm_top,
            text="✖",
            command=self._clear_fixed_master,
            font=("Segoe UI", 8, "bold"),
            bg="#FEE2E2",
            fg="#991B1B",
            relief=tk.FLAT,
            padx=6,
            pady=3,
            cursor="hand2",
        )
        self.btn_clear_fm.pack(side=tk.LEFT)

        # --- Left Sidebar: Step 1 Card ---
        b1_frame = tk.LabelFrame(
            sidebar,
            text=" BƯỚC 1: Tổng hợp & Lọc án KT ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#991B1B",
            padx=8,
            pady=8,
            relief=tk.GROOVE,
        )
        b1_frame.pack(fill=tk.X, pady=(0, 8))

        tk.Label(b1_frame, text="Nguồn đơn vị (Thư mục):", font=("Segoe UI", 8, "bold"), bg="#FFFFFF", fg="#451A03", anchor="w").pack(fill=tk.X)
        r1 = tk.Frame(b1_frame, bg="#FFFFFF")
        r1.pack(fill=tk.X, pady=(2, 5))
        tk.Entry(r1, textvariable=self.b1_input_var, font=("Segoe UI", 9), bg="#FFFDF9").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))
        tk.Button(
            r1,
            text="📁",
            command=self._pick_b1_folder,
            font=("Segoe UI", 9),
            bg="#FEF3C7",
            fg="#92400E",
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        self.r1_manual_master = tk.Frame(b1_frame, bg="#FFFFFF")
        tk.Label(
            self.r1_manual_master,
            text="File Tổng cũ:",
            font=("Segoe UI", 8),
            bg="#FFFFFF",
            width=11,
            anchor="w",
        ).pack(side=tk.LEFT)
        tk.Entry(self.r1_manual_master, textvariable=self.b1_manual_master_var, font=("Segoe UI", 8), bg="#FFFDF9").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=4
        )
        tk.Button(
            self.r1_manual_master,
            text="📄",
            command=self._pick_b1_manual_master,
            font=("Segoe UI", 8),
            bg="#FEF3C7",
            fg="#92400E",
            relief=tk.FLAT,
            padx=6,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        r1_opts = tk.Frame(b1_frame, bg="#FFFFFF")
        r1_opts.pack(fill=tk.X, pady=(0, 6))
        tk.Label(r1_opts, text="Số ngày KTVA (≥):", font=("Segoe UI", 8), bg="#FFFFFF", fg="#451A03").pack(side=tk.LEFT)
        tk.Spinbox(
            r1_opts,
            from_=0,
            to=3650,
            textvariable=self.b1_days_var,
            width=6,
            font=("Segoe UI", 9),
            justify="center",
        ).pack(side=tk.LEFT, padx=6)
        tk.Label(r1_opts, text="ngày", font=("Segoe UI", 8), bg="#FFFFFF", fg="#78350F").pack(side=tk.LEFT)

        self.btn_b1_run = tk.Button(
            b1_frame,
            text="▶ BƯỚC 1: TỔNG HỢP & LỌC ÁN",
            command=self._run_step1,
            font=("Segoe UI", 9, "bold"),
            bg="#B91C1C",
            fg="#FFFFFF",
            activebackground="#991B1B",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            pady=7,
            cursor="hand2",
        )
        self.btn_b1_run.pack(fill=tk.X)

        # --- Left Sidebar: Step 2 Card ---
        b2_frame = tk.LabelFrame(
            sidebar,
            text=" BƯỚC 2: Cập nhật & Xuất Poster ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#B45309",
            padx=8,
            pady=8,
            relief=tk.GROOVE,
        )
        b2_frame.pack(fill=tk.X, pady=(0, 8))

        tk.Label(b2_frame, text="File DS Kiểm tra:", font=("Segoe UI", 8, "bold"), bg="#FFFFFF", fg="#451A03", anchor="w").pack(fill=tk.X)
        r2_kt = tk.Frame(b2_frame, bg="#FFFFFF")
        r2_kt.pack(fill=tk.X, pady=(2, 5))
        tk.Entry(r2_kt, textvariable=self.b2_kt_var, font=("Segoe UI", 9), bg="#FFFDF9").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))
        tk.Button(
            r2_kt,
            text="📄",
            command=self._pick_b2_kt,
            font=("Segoe UI", 9),
            bg="#FEF3C7",
            fg="#92400E",
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        self.r2_manual_master = tk.Frame(b2_frame, bg="#FFFFFF")
        tk.Label(
            self.r2_manual_master,
            text="File Tổng:",
            font=("Segoe UI", 8),
            bg="#FFFFFF",
            width=11,
            anchor="w",
        ).pack(side=tk.LEFT)
        tk.Entry(self.r2_manual_master, textvariable=self.b2_manual_master_var, font=("Segoe UI", 8), bg="#FFFDF9").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=4
        )
        tk.Button(
            self.r2_manual_master,
            text="📄",
            command=self._pick_b2_manual_master,
            font=("Segoe UI", 8),
            bg="#FEF3C7",
            fg="#92400E",
            relief=tk.FLAT,
            padx=6,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        r2_opts = tk.Frame(b2_frame, bg="#FFFFFF")
        r2_opts.pack(fill=tk.X, pady=(0, 4))
        tk.Label(r2_opts, text="Mẫu Poster:", font=("Segoe UI", 8), bg="#FFFFFF", fg="#451A03", width=11, anchor="w").pack(side=tk.LEFT)
        ttk.Combobox(
            r2_opts,
            textvariable=self.b2_tpl_var,
            values=self._tpl_options,
            state="readonly",
            width=22,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        r2_date = tk.Frame(b2_frame, bg="#FFFFFF")
        r2_date.pack(fill=tk.X, pady=(0, 6))
        tk.Label(r2_date, text="Ngày lọc:", font=("Segoe UI", 8), bg="#FFFFFF", fg="#451A03", width=11, anchor="w").pack(side=tk.LEFT)
        tk.Entry(r2_date, textvariable=self.b2_poster_date_var, width=12, font=("Segoe UI", 8), justify="center").pack(side=tk.LEFT)
        tk.Label(r2_date, text="(trống = mới nhất)", font=("Segoe UI", 8), bg="#FFFFFF", fg="#92400E").pack(side=tk.LEFT, padx=(4, 0))

        self.btn_b2_run = tk.Button(
            b2_frame,
            text="⚡ BƯỚC 2: CẬP NHẬT & POSTER",
            command=self._run_step2,
            font=("Segoe UI", 9, "bold"),
            bg="#B45309",
            fg="#FFFFFF",
            activebackground="#92400E",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            pady=7,
            cursor="hand2",
        )
        self.btn_b2_run.pack(fill=tk.X)

        # --- Left Sidebar: Collapsible Advanced Options (hidden by default) ---
        self._adv_open = False
        self._adv_toggle_btn = tk.Button(
            sidebar,
            text="▸ Tùy chọn nâng cao",
            command=self._toggle_advanced_panel,
            font=("Segoe UI", 8, "bold"),
            bg="#FFFBEB",
            fg="#92400E",
            activebackground="#FEF3C7",
            relief=tk.FLAT,
            anchor="w",
            cursor="hand2",
        )
        self._adv_toggle_btn.pack(fill=tk.X, pady=(0, 4))

        self._adv_panel = tk.Frame(sidebar, bg="#FFFFFF", padx=8, pady=6, highlightbackground="#FDE68A", highlightthickness=1)
        tk.Button(
            self._adv_panel,
            text="📄 Chọn nhiều File (.xlsx) cho Bước 1",
            command=self._pick_b1_files,
            font=("Segoe UI", 8),
            bg="#FEF3C7",
            fg="#78350F",
            relief=tk.FLAT,
            pady=4,
            cursor="hand2",
        ).pack(fill=tk.X, pady=(0, 4))
        tk.Checkbutton(
            self._adv_panel,
            text="Tự mở file/ảnh kết quả sau khi chạy",
            variable=self.auto_open_var,
            command=self._on_toggle_auto_open,
            font=("Segoe UI", 8),
            bg="#FFFFFF",
            fg="#451A03",
            activebackground="#FFFFFF",
            anchor="w",
            cursor="hand2",
        ).pack(fill=tk.X)

        # --- Left Sidebar: Dynamic Pending Sync & Quick Open Bar ---
        self.actions_box = tk.Frame(sidebar, bg="#FFFBEB")
        self.actions_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))

        self.btn_flush_pending = tk.Button(
            self.actions_box,
            text="🔄 Đẩy thay đổi chờ vào File Tổng",
            command=self._flush_pending_sync,
            font=("Segoe UI", 8, "bold"),
            bg="#DC2626",
            fg="#FFFFFF",
            relief=tk.FLAT,
            pady=5,
            state=tk.DISABLED,
            cursor="hand2",
        )
        # Packed dynamically only when pending sync exists

        quick_row = tk.Frame(self.actions_box, bg="#FFFBEB")
        quick_row.pack(fill=tk.X)
        self.btn_open_master = tk.Button(
            quick_row,
            text="📂 Mở File Tổng",
            command=lambda: self._open_path(self._last_master_path, "File Tổng"),
            font=("Segoe UI", 8, "bold"),
            bg="#FEF3C7",
            fg="#78350F",
            relief=tk.FLAT,
            padx=8,
            pady=5,
            state=tk.DISABLED,
            cursor="hand2",
        )
        self.btn_open_master.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))

        self.btn_open_dir = tk.Button(
            quick_row,
            text="📁 Thư mục KQ",
            command=lambda: self._open_path(self._last_output_dir, "Thư mục Kết quả"),
            font=("Segoe UI", 8, "bold"),
            bg="#FEF3C7",
            fg="#78350F",
            relief=tk.FLAT,
            padx=8,
            pady=5,
            state=tk.DISABLED,
            cursor="hand2",
        )
        self.btn_open_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

        # Keep hidden reference for poster quick-open state updates
        self.btn_open_poster = tk.Button(
            self.actions_box,
            text="🖼️ Mở Ảnh Poster",
            command=lambda: self._open_path(self._last_poster_path, "Ảnh Poster"),
            state=tk.DISABLED,
        )

        # --- Right Workspace: KPI Cards (Red-Gold theme) ---
        kpi_row = tk.Frame(workspace, bg="#FFFDF9")
        kpi_row.pack(fill=tk.X, pady=(0, 6))

        self._kpi_labels = {}
        kpi_specs = [
            ("checked", "TỔNG ĐÃ KT", "#FEF2F2", "#991B1B", "#FECACA"),
            ("dat", "ĐẠT", "#ECFDF5", "#047857", "#A7F3D0"),
            ("loi", "LỖI", "#FEF2F2", "#DC2626", "#FCA5A5"),
            ("rate", "TỶ LỆ LỖI", "#FFFBEB", "#B45309", "#FDE68A"),
        ]
        for idx, (key, title, bg_c, fg_c, bd_c) in enumerate(kpi_specs):
            pad_r = 0 if idx == len(kpi_specs) - 1 else 6
            card = tk.Frame(kpi_row, bg=bg_c, padx=10, pady=6, highlightbackground=bd_c, highlightthickness=1)
            card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, pad_r))
            tk.Label(card, text=title, font=("Segoe UI", 8, "bold"), bg=bg_c, fg="#57534E").pack(anchor="w")
            lbl_val = tk.Label(card, text="—", font=("Segoe UI", 12, "bold"), bg=bg_c, fg=fg_c)
            lbl_val.pack(anchor="w")
            self._kpi_labels[key] = lbl_val

        # --- Right Workspace: Busy Indicator ---
        status_bar = tk.Frame(workspace, bg="#FFFDF9")
        status_bar.pack(fill=tk.X, pady=(0, 4))
        self.progress = ttk.Progressbar(status_bar, mode="indeterminate", length=150)
        self.progress.pack(side=tk.LEFT, padx=(0, 8))
        tk.Label(status_bar, textvariable=self.status_var, font=("Segoe UI", 9, "bold"), bg="#FFFDF9", fg="#7F1D1D", anchor="w").pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )

        # --- Right Workspace: Text Log Box (pack BOTTOM BEFORE Notebook so it is never pushed off-screen) ---
        log_box = tk.LabelFrame(
            workspace,
            text=" 📝 Nhật ký Xử lý ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#991B1B",
            padx=6,
            pady=4,
        )
        log_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))
        log_scroll = ttk.Scrollbar(log_box, orient=tk.VERTICAL)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt_log = tk.Text(
            log_box,
            height=6,
            font=("Consolas", 9),
            bg="#FFFFFF",
            fg="#1C1917",
            relief=tk.FLAT,
            borderwidth=0,
            yscrollcommand=log_scroll.set,
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)
        self.log_text = self.txt_log
        log_scroll.config(command=self.txt_log.yview)
        self._log("Sẵn sàng xử lý Hồ sơ Kiểm sát Điện tử (HSKSDT).")

        self.nb_results = ttk.Notebook(workspace)
        self.nb_results.pack(fill=tk.BOTH, expand=True)

        # Tab 1: DS Cần Kiểm Tra
        self.tab_kt = tk.Frame(self.nb_results, bg="#FFFFFF")
        self.nb_results.add(self.tab_kt, text="📋 DS Cần Kiểm Tra")
        kt_cols = ("stt", "don_vi", "ma_va", "ten_va", "ngay_ktva", "so_ngay")
        kt_headers = {
            "stt": ("STT", 50, "center"),
            "don_vi": ("ĐƠN VỊ", 160, "w"),
            "ma_va": ("MÃ VỤ ÁN", 130, "w"),
            "ten_va": ("TÊN VỤ ÁN", 380, "w"),
            "ngay_ktva": ("NGÀY KTVA", 110, "center"),
            "so_ngay": ("SỐ NGÀY", 85, "center"),
        }
        self.tree_kt = self._create_treeview(self.tab_kt, kt_cols, kt_headers)

        # Tab 2: Bảng Theo Dõi & Phân Tích
        self.tab_tables = tk.Frame(self.nb_results, bg="#F8FAFC")
        self.nb_results.add(self.tab_tables, text="📊 Bảng Theo Dõi & Phân Tích")

        lbl_td = tk.Label(
            self.tab_tables,
            text="BẢNG THEO DÕI (Đợt kiểm tra mới nhất — Các vụ lỗi)",
            font=("Segoe UI", 9, "bold"),
            bg="#F8FAFC",
            fg="#B91C1C",
            anchor="w",
        )
        lbl_td.pack(fill=tk.X, padx=6, pady=(4, 2))
        td_wrap = tk.Frame(self.tab_tables, bg="#FFFFFF", height=120)
        td_wrap.pack(fill=tk.BOTH, expand=True, padx=4, pady=(0, 4))
        td_cols = ("stt", "unit", "errors", "checked", "rate", "top_reason")
        td_headers = {
            "stt": ("STT", 45, "center"),
            "unit": ("ĐƠN VỊ", 180, "w"),
            "errors": ("SỐ VỤ LỖI", 85, "center"),
            "checked": ("ĐÃ KT", 75, "center"),
            "rate": ("TỶ LỆ LỖI", 85, "center"),
            "top_reason": ("LÝ DO CHÍNH", 420, "w"),
        }
        self.tree_theo_doi = self._create_treeview(td_wrap, td_cols, td_headers, height=5)

        lbl_pt = tk.Label(
            self.tab_tables,
            text="BẢNG PHÂN TÍCH (22 Đơn vị cố định + 3 Tỷ lệ)",
            font=("Segoe UI", 9, "bold"),
            bg="#F8FAFC",
            fg="#1E3A8A",
            anchor="w",
        )
        lbl_pt.pack(fill=tk.X, padx=6, pady=(2, 2))
        pt_wrap = tk.Frame(self.tab_tables, bg="#FFFFFF", height=160)
        pt_wrap.pack(fill=tk.BOTH, expand=True, padx=4, pady=(0, 4))
        pt_cols = ("stt", "don_vi", "loi", "tam_on", "da_kt", "tong_thu_ly", "tl_loi_kt", "tl_loi_tl", "tl_da_kt")
        pt_headers = {
            "stt": ("STT", 45, "center"),
            "don_vi": ("ĐƠN VỊ", 190, "w"),
            "loi": ("LỖI", 65, "center"),
            "tam_on": ("TẠM ỔN", 75, "center"),
            "da_kt": ("ĐÃ KT", 70, "center"),
            "tong_thu_ly": ("TỔNG THỤ LÝ", 100, "center"),
            "tl_loi_kt": ("TL LỖI/KT", 90, "center"),
            "tl_loi_tl": ("TL LỖI/TL", 90, "center"),
            "tl_da_kt": ("TL ĐÃ KT", 90, "center"),
        }
        self.tree_phan_tich = self._create_treeview(pt_wrap, pt_cols, pt_headers, height=7)

        # Tab 3: Xem trước Poster PNG
        self.tab_poster = tk.Frame(self.nb_results, bg="#FFFFFF")
        self.nb_results.add(self.tab_poster, text="🖼️ Xem trước Poster PNG")
        poster_bar = tk.Frame(self.tab_poster, bg="#F1F5F9", padx=8, pady=5)
        poster_bar.pack(fill=tk.X)
        self.lbl_poster_info = tk.Label(
            poster_bar,
            text="Chưa có ảnh Poster. Hãy chạy Bước 2 hoặc nạp File Tổng để xuất Poster.",
            font=("Segoe UI", 9),
            bg="#F1F5F9",
            fg="#475569",
            anchor="w",
        )
        self.lbl_poster_info.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.btn_reexport_poster = tk.Button(
            poster_bar,
            text="🔄 Xuất lại Poster theo Mẫu đã chọn",
            command=self._reexport_poster,
            font=("Segoe UI", 9, "bold"),
            bg="#059669",
            fg="#FFFFFF",
            relief=tk.FLAT,
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_reexport_poster.pack(side=tk.RIGHT)

        self.lbl_poster_preview = tk.Label(
            self.tab_poster,
            text="Chưa có Poster PNG để hiển thị.",
            font=("Segoe UI", 10),
            bg="#E2E8F0",
            fg="#475569",
        )
        self.lbl_poster_preview.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.lbl_poster_preview.bind("<Configure>", self._on_poster_area_resize)

    def _create_treeview(self, parent, columns, headers, height=10):
        frame = tk.Frame(parent, bg="#FFFFFF")
        frame.pack(fill=tk.BOTH, expand=True)
        yscroll = ttk.Scrollbar(frame, orient=tk.VERTICAL)
        xscroll = ttk.Scrollbar(frame, orient=tk.HORIZONTAL)
        tree = ttk.Treeview(
            frame,
            columns=columns,
            show="headings",
            height=height,
            yscrollcommand=yscroll.set,
            xscrollcommand=xscroll.set,
        )
        yscroll.config(command=tree.yview)
        xscroll.config(command=tree.xview)
        yscroll.pack(side=tk.RIGHT, fill=tk.Y)
        xscroll.pack(side=tk.BOTTOM, fill=tk.X)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        for col in columns:
            text, width, anchor = headers[col]
            tree.heading(col, text=text)
            tree.column(col, width=width, minwidth=40, anchor=anchor)
        return tree

    def _toggle_advanced_panel(self):
        self._adv_open = not getattr(self, "_adv_open", False)
        if self._adv_open:
            self._adv_toggle_btn.config(text="▾ Tùy chọn nâng cao")
            self._adv_panel.pack(fill=tk.X, pady=(0, 6), before=self.actions_box)
        else:
            self._adv_toggle_btn.config(text="▸ Tùy chọn nâng cao")
            self._adv_panel.pack_forget()

    def _on_toggle_auto_open(self):
        save_config({"auto_open_results": bool(self.auto_open_var.get())})

    def _log(self, msg: str):
        self.txt_log.insert(tk.END, msg + "\n")
        self.txt_log.see(tk.END)

    def _refresh_pending_sync_button(self, force_enable: bool = False):
        if not hasattr(self, "btn_flush_pending"):
            return
        if force_enable:
            self.btn_flush_pending.config(state=tk.NORMAL)
            if not self.btn_flush_pending.winfo_manager():
                self.btn_flush_pending.pack(fill=tk.X, pady=(0, 5))
            return
        has_pending = False
        try:
            from qlahs_app.hsksdt import core as hsksdt_core

            fn = getattr(hsksdt_core, "has_pending_sync", None)
            if callable(fn):
                has_pending = bool(fn())
        except Exception:
            has_pending = False
        if has_pending:
            self.btn_flush_pending.config(state=tk.NORMAL)
            if not self.btn_flush_pending.winfo_manager():
                self.btn_flush_pending.pack(fill=tk.X, pady=(0, 5))
        else:
            self.btn_flush_pending.config(state=tk.DISABLED)
            if self.btn_flush_pending.winfo_manager():
                self.btn_flush_pending.pack_forget()

    def _flush_pending_sync(self):
        if self._is_running:
            return
        fixed_master = self.fixed_master_var.get().strip()
        if not fixed_master or not os.path.isfile(fixed_master):
            messagebox.showwarning(
                "Thiếu File Tổng cố định",
                "Vui lòng cấu hình File Tổng Cố định hợp lệ trước khi đẩy thay đổi chờ.",
                parent=self,
            )
            return
        try:
            from qlahs_app.hsksdt import core as hsksdt_core

            flush_fn = getattr(hsksdt_core, "flush_pending_sync", None)
        except Exception as exc:
            flush_fn = None
            self._log(f"⚠️ Không thể nạp module đồng bộ hàng chờ: {exc}")
        if not callable(flush_fn):
            messagebox.showwarning(
                "Chưa hỗ trợ Pending Sync",
                "Phiên bản core hiện tại chưa có hàm flush_pending_sync.",
                parent=self,
            )
            return

        self._set_busy(True, "⏳ Đang đẩy thay đổi chờ vào File Tổng cố định...")
        self._log("\n🔄 Đang đẩy thay đổi chờ (Pending Sync) vào File Tổng cố định...")

        def worker():
            try:
                raw = flush_fn(fixed_master)
                if isinstance(raw, tuple) and len(raw) == 2:
                    ok = bool(raw[0])
                    res = raw[1] if isinstance(raw[1], dict) else {"message": str(raw[1])}
                elif isinstance(raw, dict):
                    ok = bool(raw.get("ok", not raw.get("error")))
                    res = raw
                else:
                    ok = bool(raw)
                    res = {"message": str(raw)}
            except Exception as exc:
                ok, res = False, {"error": str(exc), "message": str(exc)}
            if self.winfo_exists():
                self.after(0, lambda: self._on_flush_pending_done(ok, res))

        threading.Thread(target=worker, daemon=True).start()

    def _on_flush_pending_done(self, ok: bool, res: dict):
        self._set_busy(
            False,
            "✅ Đã đẩy thay đổi chờ vào File Tổng." if ok else "❌ Chưa đẩy được thay đổi chờ.",
        )
        if not ok:
            err = res.get("error") or res.get("message") or "Không thể đẩy thay đổi chờ vào File Tổng."
            self._log(f"❌ Lỗi Pending Sync: {err}")
            messagebox.showwarning("Chưa đẩy được thay đổi chờ", err, parent=self)
            self._refresh_pending_sync_button()
            return
        msg = res.get("message") or "Đã đẩy toàn bộ thay đổi chờ vào File Tổng cố định."
        self._log(f"✅ {msg}")
        self._refresh_pending_sync_button()

    def _refresh_fixed_master_ui(self):
        fm = self.fixed_master_var.get().strip()
        has_fm = bool(fm and os.path.isfile(fm))
        if has_fm:
            self.lbl_fm_badge.config(
                text=f"✅ Đang dùng File Tổng cố định: {fm}",
                bg="#ECFDF5",
                fg="#047857",
            )
            self.btn_clear_fm.config(state=tk.NORMAL)
            self.r1_manual_master.pack_forget()
            self.r2_manual_master.pack_forget()
            self._last_master_path = fm
            self.btn_open_master.config(state=tk.NORMAL)
        else:
            if fm and not os.path.isfile(fm):
                badge_text = f"⚠️ File Tổng cố định không tồn tại: {fm} (chuyển sang chế độ chọn tay)"
            else:
                badge_text = "ℹ️ Chưa đặt File Tổng cố định — có thể chọn tay File Tổng ở Bước 1 & Bước 2"
            self.lbl_fm_badge.config(text=badge_text, bg="#F1F5F9", fg="#475569")
            self.btn_clear_fm.config(state=tk.NORMAL if fm else tk.DISABLED)
            self.r1_manual_master.pack(fill=tk.X, pady=3)
            self.r2_manual_master.pack(fill=tk.X, pady=3)

    def _pick_fixed_master(self):
        p = filedialog.askopenfilename(
            title="Chọn File Tổng Cố Định (.xlsx)",
            filetypes=[("Excel files", "*.xlsx")],
            parent=self,
        )
        if p:
            self.fixed_master_var.set(p)
            save_config({"fixed_master_path": p})
            self._refresh_fixed_master_ui()
            self._log(f"📌 Đã lưu File Tổng cố định: {p}")
            self._trigger_auto_preview(p)

    def _clear_fixed_master(self):
        self.fixed_master_var.set("")
        save_config({"fixed_master_path": ""})
        self._refresh_fixed_master_ui()
        self._log("✖ Đã bỏ chọn File Tổng cố định.")

    def _pick_b1_folder(self):
        p = filedialog.askdirectory(title="Chọn thư mục chứa các file Excel của đơn vị", parent=self)
        if p:
            self._b1_files = []
            self.b1_input_var.set(p)

    def _pick_b1_files(self):
        paths = filedialog.askopenfilenames(
            title="Chọn 1 hoặc nhiều file Excel (.xlsx) của đơn vị",
            filetypes=[("Excel files", "*.xlsx")],
            parent=self,
        )
        if paths:
            self._b1_files = list(paths)
            if len(self._b1_files) == 1:
                self.b1_input_var.set(self._b1_files[0])
            else:
                self.b1_input_var.set(f"{len(self._b1_files)} file: " + "; ".join(os.path.basename(f) for f in self._b1_files[:3]))

    def _pick_b1_manual_master(self):
        p = filedialog.askopenfilename(title="Chọn File Tổng cũ (tùy chọn)", filetypes=[("Excel files", "*.xlsx")], parent=self)
        if p:
            self.b1_manual_master_var.set(p)

    def _pick_b2_kt(self):
        p = filedialog.askopenfilename(
            title="Chọn file DANH_SACH_KIEM_TRA.xlsx đã ghi chú",
            filetypes=[("Excel files", "*.xlsx")],
            parent=self,
        )
        if p:
            self.b2_kt_var.set(p)
            self._trigger_auto_preview(p)

    def _pick_b2_manual_master(self):
        p = filedialog.askopenfilename(title="Chọn File Tổng (.xlsx)", filetypes=[("Excel files", "*.xlsx")], parent=self)
        if p:
            self.b2_manual_master_var.set(p)

    def _set_busy(self, busy: bool, status_text: str):
        self._is_running = busy
        state = tk.DISABLED if busy else tk.NORMAL
        self.btn_b1_run.config(state=state)
        self.btn_b2_run.config(state=state)
        self.status_var.set(status_text)
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()

    def _run_step1(self):
        if self._is_running:
            return
        folder_or_files = self._b1_files if self._b1_files else self.b1_input_var.get().strip()
        if not folder_or_files:
            messagebox.showwarning("Thiếu đầu vào", "Vui lòng chọn Thư mục hoặc các file Excel của đơn vị.", parent=self)
            return
        if isinstance(folder_or_files, str) and not os.path.exists(folder_or_files):
            messagebox.showwarning("Đường dẫn không tồn tại", "Thư mục/file nguồn Bước 1 không tồn tại.", parent=self)
            return

        try:
            check_days = int(self.b1_days_var.get().strip() or "16")
        except ValueError:
            check_days = 16

        save_config({"last_check_days": check_days})

        fm = self.fixed_master_var.get().strip()
        fixed_master = fm if (fm and os.path.isfile(fm)) else None
        manual_master = None if fixed_master else (self.b1_manual_master_var.get().strip() or None)

        self._set_busy(True, "⏳ Đang chạy Bước 1: Tổng hợp & Lọc án cần kiểm tra...")
        self._log(f"\n▶ BẮT ĐẦU BƯỚC 1 (Số ngày KTVA ≥ {check_days})...")

        def worker():
            try:
                ok, res = buoc_1_tong_hop_va_loc(
                    folder_or_files,
                    output_dir=None,
                    check_days=check_days,
                    existing_master_path=manual_master,
                    use_timestamp=False,
                    fixed_master_path=fixed_master,
                )
            except Exception as exc:
                ok, res = False, {"error": str(exc), "message": str(exc)}
            if self.winfo_exists():
                self.after(0, lambda: self._on_step1_done(ok, res))

        threading.Thread(target=worker, daemon=True).start()

    def _on_step1_done(self, ok: bool, res: dict):
        self._set_busy(False, "✅ Hoàn tất Bước 1." if ok else "❌ Bước 1 gặp lỗi.")
        if not ok:
            err = res.get("message") or res.get("error") or "Lỗi không xác định."
            self._log(f"❌ Lỗi Bước 1: {err}")
            messagebox.showerror("Lỗi Bước 1", err, parent=self)
            return

        play_startup_sound()
        self._log(f"✅ {res.get('message', 'Hoàn tất Bước 1!')}")
        self._log(
            f"   - Tổng hồ sơ: {res.get('total_cases', 0)} | Mới thêm: {res.get('new_added', 0)} | "
            f"Cập nhật: {res.get('updated_cases', 0)} | Cần kiểm tra: {res.get('cases_filtered', 0)}"
        )
        added_list = res.get("added_mava_list") or []
        if added_list:
            suffix = " ..." if len(added_list) > 10 else ""
            self._log(
                f"   - Mã mới bổ sung ({len(added_list)}): {', '.join(str(x) for x in added_list[:10])}{suffix}"
            )
        fs_sync = res.get("fixed_sync") or {}
        if isinstance(fs_sync, dict) and fs_sync.get("error"):
            err_sync = fs_sync["error"]
            self._log(f"⚠️ CẢNH BÁO: Chưa ghi được vào File Tổng cố định: {err_sync}")
            messagebox.showwarning("Chưa cập nhật được File Tổng cố định", f"Bước 1 đã tạo DS Kiểm tra nhưng chưa ghi được vào File Tổng cố định:\n{err_sync}", parent=self)
        elif isinstance(fs_sync, dict) and fs_sync.get("total_rows") is not None:
            self._log(f"   - Đã ghi vào File Tổng cố định: +{fs_sync.get('appended_count', 0)} mã mới (Tổng {fs_sync.get('total_rows')} dòng).")
        pending_saved = bool(
            res.get("pending_sync_saved")
            or (fs_sync.get("pending_sync_saved") if isinstance(fs_sync, dict) else False)
        )
        if pending_saved:
            self._refresh_pending_sync_button(force_enable=True)
            self._log("   ⏳ Đã lưu thay đổi vào hàng chờ Pending Sync. Đóng File Tổng (nếu đang mở Read-Only) rồi bấm '🔄 Đẩy thay đổi chờ vào File Tổng'.")
        else:
            self._refresh_pending_sync_button()
        changes_preview = res.get("changes_preview") or []
        if changes_preview:
            rows = [c.get("excel_row") for c in changes_preview if c.get("excel_row") is not None]
            row_range = f"Dòng Excel #{min(rows)}..#{max(rows)}" if rows else f"{len(changes_preview)} thay đổi"
            self._log(f"   - Chi tiết ghi File Tổng ({row_range}, hiển thị {min(10, len(changes_preview))}/{len(changes_preview)}):")
            for item in changes_preview[:10]:
                self._log(
                    f"     • Dòng #{item.get('excel_row', '?')} | {item.get('action', '')} | "
                    f"{item.get('ma_va', '')} ({item.get('don_vi', '')})"
                )
        file_kt = res.get("file_kt") or ""
        file_tong = res.get("file_tong") or ""
        out_dir = res.get("output_dir") or ""

        if file_kt:
            self.b2_kt_var.set(file_kt)
            self._log(f"   - File DS Kiểm tra (đã điền vào Bước 2): {file_kt}")
        if file_tong:
            if not (self.fixed_master_var.get().strip() and os.path.isfile(self.fixed_master_var.get().strip())):
                self.b2_manual_master_var.set(file_tong)
            self._last_master_path = file_tong
            self.btn_open_master.config(state=tk.NORMAL)
        if out_dir:
            self._last_output_dir = out_dir
            self.btn_open_dir.config(state=tk.NORMAL)

        self._populate_kt_tree(res.get("preview_kt_rows", []))
        self.nb_results.select(self.tab_kt)
        if self.auto_open_var.get() and file_kt and os.path.exists(file_kt):
            self._safe_startfile(file_kt)

    def _run_step2(self):
        if self._is_running:
            return
        file_kt = self.b2_kt_var.get().strip()
        if not file_kt or not os.path.isfile(file_kt):
            messagebox.showwarning("Thiếu file kiểm tra", "Vui lòng chọn file DANH_SACH_KIEM_TRA.xlsx đã ghi chú.", parent=self)
            return

        fm = self.fixed_master_var.get().strip()
        fixed_master = fm if (fm and os.path.isfile(fm)) else None
        manual_master = self.b2_manual_master_var.get().strip() if not fixed_master else fixed_master
        if not fixed_master and (not manual_master or not os.path.isfile(manual_master)):
            messagebox.showwarning("Thiếu File Tổng", "Vui lòng chọn File Tổng (.xlsx) hoặc cấu hình File Tổng Cố định.", parent=self)
            return

        tpl_id = self._tpl_map.get(self.b2_tpl_var.get(), 1)
        poster_date = self.b2_poster_date_var.get().strip() or None

        self._set_busy(True, "⏳ Đang chạy Bước 2: Cập nhật, Làm mới Pivot & Xuất Poster...")
        self._log(f"\n▶ BẮT ĐẦU BƯỚC 2 (Mẫu Poster #{tpl_id})...")

        def worker():
            try:
                ok, res = buoc_2_cap_nhat_va_bao_cao(
                    manual_master,
                    file_kt,
                    output_dir=None,
                    use_timestamp=False,
                    fixed_master_path=fixed_master,
                    poster_date=poster_date,
                    template_id=tpl_id,
                )
            except Exception as exc:
                ok, res = False, {"error": str(exc), "message": str(exc)}
            if self.winfo_exists():
                self.after(0, lambda: self._on_step2_done(ok, res))

        threading.Thread(target=worker, daemon=True).start()

    def _on_step2_done(self, ok: bool, res: dict):
        self._set_busy(False, "✅ Hoàn tất Bước 2." if ok else "❌ Bước 2 gặp lỗi.")
        if not ok:
            err = res.get("message") or res.get("error") or "Lỗi không xác định."
            self._log(f"❌ Lỗi Bước 2: {err}")
            messagebox.showerror("Lỗi Bước 2", err, parent=self)
            return

        play_startup_sound()
        self._log(f"✅ {res.get('message', 'Hoàn tất Bước 2!')}")
        self._log(
            f"   - Đối soát Tổng: Khớp cập nhật {res.get('matched_updated', 0)} | "
            f"Bổ sung mã mới {res.get('new_appended_to_master', 0)} | "
            f"Loại trừ (xóa) {res.get('excluded_count', 0)}"
        )
        fs_sync = res.get("fixed_sync") or {}
        if isinstance(fs_sync, dict) and fs_sync.get("error"):
            err_sync = fs_sync["error"]
            self._log(f"⚠️ CẢNH BÁO: Chưa ghi được vào File Tổng cố định: {err_sync}")
            messagebox.showwarning("Chưa cập nhật được File Tổng cố định", f"Chưa ghi được kết quả vào File Tổng cố định:\n{err_sync}", parent=self)
        elif isinstance(fs_sync, dict) and fs_sync.get("total_rows") is not None:
            self._log(f"   - Đã đồng bộ File Tổng cố định: cập nhật {fs_sync.get('updated_count', 0)}, thêm mới {fs_sync.get('appended_count', 0)} (Tổng {fs_sync.get('total_rows')} dòng).")
        pending_saved = bool(
            res.get("pending_sync_saved")
            or (fs_sync.get("pending_sync_saved") if isinstance(fs_sync, dict) else False)
        )
        if pending_saved:
            self._refresh_pending_sync_button(force_enable=True)
            self._log("   ⏳ Đã lưu thay đổi vào hàng chờ Pending Sync. Đóng File Tổng (nếu đang mở Read-Only) rồi bấm '🔄 Đẩy thay đổi chờ vào File Tổng'.")
        else:
            self._refresh_pending_sync_button()
        changes_preview = res.get("changes_preview") or []
        if changes_preview:
            self._log(f"   - Chi tiết đồng bộ File Tổng (hiển thị {min(15, len(changes_preview))}/{len(changes_preview)}):")
            for item in changes_preview[:15]:
                self._log(
                    f"     • Dòng #{item.get('excel_row', '?')} | {item.get('action', '')} | "
                    f"{item.get('ma_va', '')} -> {item.get('detail', '')}"
                )
        self._kpi_labels["checked"].config(text=str(res.get("total_checked", 0)))
        self._kpi_labels["dat"].config(text=str(res.get("total_dat", 0)))
        self._kpi_labels["loi"].config(text=str(res.get("total_errors", 0)))
        self._kpi_labels["rate"].config(text=str(res.get("error_rate", "0.0%")))

        master_out = res.get("file_master") or self.fixed_master_var.get().strip()
        poster_out = res.get("poster_path") or ""
        out_dir = res.get("output_dir") or ""

        if master_out:
            self._last_master_path = master_out
            self.btn_open_master.config(state=tk.NORMAL)
            self._log(f"   - File Tổng hoàn thiện: {master_out}")
        if poster_out:
            self._last_poster_path = poster_out
            self.btn_open_poster.config(state=tk.NORMAL)
            self._log(f"   - Ảnh Poster PNG: {poster_out}")
        if out_dir:
            self._last_output_dir = out_dir
            self.btn_open_dir.config(state=tk.NORMAL)

        self._last_preview_data = res
        self._populate_tables(res.get("bang_theo_doi_rows", []), res.get("phan_tich_rows", []))
        if poster_out and os.path.isfile(poster_out):
            self._load_poster_preview(poster_out)
            self.nb_results.select(self.tab_poster)
        else:
            self.nb_results.select(self.tab_tables)

        if self.auto_open_var.get():
            target_open = poster_out if (poster_out and os.path.exists(poster_out)) else master_out
            if target_open and os.path.exists(target_open):
                self._safe_startfile(target_open)

    def _safe_startfile(self, path: str):
        try:
            os.startfile(path)
        except Exception as exc:
            self._log(f"⚠️ Không thể tự động mở tệp ({path}): {exc}")

    def _populate_kt_tree(self, rows):
        for iid in self.tree_kt.get_children():
            self.tree_kt.delete(iid)
        for idx, r in enumerate(rows or [], 1):
            self.tree_kt.insert(
                "",
                tk.END,
                values=(
                    r.get("stt", idx),
                    r.get("don_vi", ""),
                    r.get("ma_va", ""),
                    r.get("ten_va", ""),
                    r.get("ngay_ktva", ""),
                    r.get("so_ngay", ""),
                ),
            )

    def _populate_tables(self, bang_theo_doi_rows, phan_tich_rows):
        for iid in self.tree_theo_doi.get_children():
            self.tree_theo_doi.delete(iid)
        for idx, r in enumerate(bang_theo_doi_rows or [], 1):
            errs = int(r.get("errors", 0) or 0)
            chk = int(r.get("checked", 0) or 0)
            rate_str = r.get("rate") or (f"{(errs / chk * 100.0):.1f}%" if chk > 0 else "0.0%")
            self.tree_theo_doi.insert(
                "",
                tk.END,
                values=(
                    idx,
                    r.get("unit", ""),
                    errs,
                    chk,
                    rate_str,
                    r.get("top_reason", ""),
                ),
            )

        for iid in self.tree_phan_tich.get_children():
            self.tree_phan_tich.delete(iid)
        for idx, r in enumerate(phan_tich_rows or [], 1):
            self.tree_phan_tich.insert(
                "",
                tk.END,
                values=(
                    r.get("stt", idx),
                    r.get("don_vi", ""),
                    r.get("loi", 0),
                    r.get("tam_on", 0),
                    r.get("da_kt", 0),
                    r.get("tong_thu_ly", 0),
                    f"{float(r.get('ty_le_loi_kt', 0.0) or 0.0):.1f}%",
                    f"{float(r.get('ty_le_loi_tl', 0.0) or 0.0):.1f}%",
                    f"{float(r.get('ty_le_da_kt', 0.0) or 0.0):.1f}%",
                ),
            )

    def _load_poster_preview(self, poster_path: str):
        if not poster_path or not os.path.isfile(poster_path):
            return
        self._last_poster_path = poster_path
        self.lbl_poster_info.config(text=f"🖼️ {poster_path}")
        try:
            self.update_idletasks()
            max_w = max(self.lbl_poster_preview.winfo_width() - 16, 600)
            max_h = max(self.lbl_poster_preview.winfo_height() - 16, 260)
            with Image.open(poster_path) as img:
                src_w, src_h = img.size
                scale = min(max_w / max(src_w, 1), max_h / max(src_h, 1), 1.0)
                new_w = max(int(src_w * scale), 1)
                new_h = max(int(src_h * scale), 1)
                resized = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(resized)
            self._poster_photo = photo
            self.lbl_poster_preview.config(image=self._poster_photo, text="")
        except Exception as exc:
            self._poster_photo = None
            self.lbl_poster_preview.config(image="", text=f"Không thể hiển thị ảnh Poster:\n{exc}")

    def _on_poster_area_resize(self, _event=None):
        if self._last_poster_path and os.path.isfile(self._last_poster_path):
            if getattr(self, "_resize_after_id", None):
                self.after_cancel(self._resize_after_id)
            self._resize_after_id = self.after(180, lambda: self._load_poster_preview(self._last_poster_path))

    def _trigger_auto_preview(self, file_path: str):
        if not file_path or not os.path.isfile(file_path):
            return
        target_date = self.b2_poster_date_var.get().strip() or None
        self.status_var.set(f"⏳ Đang nạp xem trước: {os.path.basename(file_path)}...")

        def worker():
            try:
                ok, res = preview_hsksdt_file(file_path, target_date=target_date)
            except Exception as exc:
                ok, res = False, {"error": str(exc)}
            if self.winfo_exists():
                self.after(0, lambda: self._on_preview_done(ok, res, file_path))

        threading.Thread(target=worker, daemon=True).start()

    def _on_preview_done(self, ok: bool, res: dict, file_path: str):
        if not ok:
            err = res.get("error") or "Không thể đọc file xem trước."
            self.status_var.set("⚠️ Xem trước thất bại.")
            self._log(f"⚠️ Lỗi xem trước ({os.path.basename(file_path)}): {err}")
            return

        self._last_preview_data = res
        self._kpi_labels["checked"].config(text=str(res.get("total_checked", 0)))
        self._kpi_labels["dat"].config(text=str(res.get("total_dat", 0)))
        self._kpi_labels["loi"].config(text=str(res.get("total_errors", 0)))
        self._kpi_labels["rate"].config(text=str(res.get("error_rate", "0.0%")))

        self._populate_tables(res.get("bang_theo_doi_rows", []), res.get("phan_tich_rows", []))
        self.nb_results.select(self.tab_tables)
        self.status_var.set(
            f"✅ Đã nạp xem trước ({res.get('target_date', '')}): "
            f"{res.get('total_checked', 0)} đã KT, {res.get('total_errors', 0)} lỗi."
        )
        self._log(
            f"👁️ Đã nạp xem trước từ {os.path.basename(file_path)} "
            f"(Ngày {res.get('target_date', '')}: {res.get('total_checked', 0)} đã KT, {res.get('total_errors', 0)} lỗi)."
        )

    def _reexport_poster(self):
        if self._is_running:
            return
        data = self._last_preview_data
        if not data:
            messagebox.showinfo(
                "Chưa có dữ liệu",
                "Vui lòng nạp File Tổng / DS Kiểm tra hoặc chạy Bước 2 trước khi xuất Poster.",
                parent=self,
            )
            return

        unit_rows = data.get("bang_theo_doi_rows") or []
        tpl_id = self._tpl_map.get(self.b2_tpl_var.get(), 1)
        target_date_str = self.b2_poster_date_var.get().strip() or data.get("target_date") or ""
        total_errors = int(data.get("total_errors", 0) or 0)
        total_checked = int(data.get("total_checked", 0) or 0)

        out_dir = (
            self._last_output_dir
            or (os.path.dirname(self._last_poster_path) if self._last_poster_path else "")
            or (os.path.dirname(self._last_master_path) if self._last_master_path else "")
            or os.getcwd()
        )
        out_png = os.path.join(out_dir, f"POSTER_HSKSDT_MAU_{tpl_id}.png")

        self._set_busy(True, f"⏳ Đang xuất lại Poster Mẫu #{tpl_id}...")
        self._log(f"🔄 Đang xuất lại Poster Mẫu #{tpl_id} (Ngày: {target_date_str or 'mới nhất'})...")

        def worker():
            try:
                saved = generate_bang_theo_doi_poster(
                    unit_rows=unit_rows,
                    output_path=out_png,
                    target_date_str=target_date_str,
                    total_errors=total_errors,
                    total_checked=total_checked,
                    template_id=tpl_id,
                )
                ok, err = True, ""
            except Exception as exc:
                saved, ok, err = "", False, str(exc)
            if self.winfo_exists():
                self.after(0, lambda: self._on_reexport_done(ok, saved, err, tpl_id))

        threading.Thread(target=worker, daemon=True).start()

    def _on_reexport_done(self, ok: bool, saved_path: str, err: str, tpl_id: int):
        self._set_busy(False, f"✅ Đã xuất Poster Mẫu #{tpl_id}." if ok else "❌ Lỗi xuất lại Poster.")
        if not ok or not saved_path:
            self._log(f"❌ Lỗi xuất lại Poster: {err}")
            messagebox.showerror("Lỗi xuất Poster", err or "Không thể tạo file Poster.", parent=self)
            return

        play_startup_sound()
        self._last_poster_path = saved_path
        self.btn_open_poster.config(state=tk.NORMAL)
        self._load_poster_preview(saved_path)
        self.nb_results.select(self.tab_poster)
        self._log(f"✅ Đã xuất lại Poster Mẫu #{tpl_id}: {saved_path}")
        total_errors = int((self._last_preview_data or {}).get("total_errors", 0) or 0)
        log_audit_event(
            "POSTER",
            "SUCCESS",
            f"Xuất lại Poster Mẫu #{tpl_id}",
            {"poster_path": saved_path, "template_id": tpl_id, "total_errors": total_errors},
        )
        if self.auto_open_var.get() and os.path.exists(saved_path):
            self._safe_startfile(saved_path)

    def _open_path(self, path: str, label: str):
        if not path or not os.path.exists(path):
            messagebox.showwarning("Không tìm thấy", f"{label} chưa có hoặc không tồn tại:\n{path}", parent=self)
            return
        try:
            os.startfile(path)
        except Exception as exc:
            messagebox.showerror("Lỗi mở tệp", f"Không thể mở {label}:\n{exc}", parent=self)
