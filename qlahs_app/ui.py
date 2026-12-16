#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compatibility shim exposing OverdueSummaryDialog on standalone branch."""
from qlahs_app.overdue_ui import (
    LoadingDialog,
    OverdueSummaryDialog,
    _template_id_from_label,
    _wave_pane,
)

__all__ = [
    "LoadingDialog",
    "OverdueSummaryDialog",
    "_template_id_from_label",
    "_wave_pane",
]
