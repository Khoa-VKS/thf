#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Standalone entry point for Overdue Summary module (Tong hop qua han)."""
import tkinter as tk
from qlahs_app.overdue_ui import OverdueSummaryDialog


def main():
    root = tk.Tk()
    root.withdraw()
    dlg = OverdueSummaryDialog(root)
    dlg.protocol("WM_DELETE_WINDOW", root.destroy)
    dlg.wait_window()


if __name__ == "__main__":
    main()
