# -*- coding: utf-8 -*-
"""
Persistent configuration store for Fixed Master File path and user preferences.
Saved locally in vks-tong-hop-an/config.json (100% offline).
"""

import json
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")

DEFAULT_CONFIG = {
    "fixed_master_path": "",
    "last_output_dir": "",
    "last_check_days": 16,
}


def load_config():
    """Load saved configuration from config.json, returning defaults if missing."""
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                cfg.update(data)
        except Exception:
            pass
    return cfg


def save_config(updates):
    """Merge updates into config.json and persist cleanly."""
    cfg = load_config()
    cfg.update(updates or {})
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return cfg
