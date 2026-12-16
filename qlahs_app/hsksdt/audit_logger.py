# -*- coding: utf-8 -*-
"""
Persistent monthly JSONL audit logger for HSKSDT workflow steps.
Logs are stored in <app_root>/logs/hsksdt_audit_YYYYMM.log (100% offline).
"""

from __future__ import annotations

import json
import os
import sys
from datetime import datetime


def _get_writable_app_root() -> str:
    """Return writable app root: executable directory when frozen, else project root."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def get_current_audit_log_path() -> str:
    """Return the current monthly audit log path, creating the logs directory if needed."""
    logs_dir = os.path.join(_get_writable_app_root(), "logs")
    os.makedirs(logs_dir, exist_ok=True)
    month_tag = datetime.now().strftime("%Y%m")
    return os.path.join(logs_dir, f"hsksdt_audit_{month_tag}.log")


def log_audit_event(
    step: str,
    status: str,
    summary: str,
    details: dict | None = None,
) -> dict:
    """Append a UTF-8 JSONL audit entry to the current monthly log file and return it."""
    entry = {
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "step": str(step),
        "status": str(status),
        "summary": str(summary),
        "details": dict(details) if details is not None else {},
    }
    log_path = get_current_audit_log_path()
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(json.dumps(entry, ensure_ascii=False, default=str) + "\n")
    return entry


def read_recent_audit_events(limit: int = 50) -> list[dict]:
    """Read up to `limit` most recent audit events (newest-first) from the current monthly log."""
    if limit <= 0:
        return []
    log_path = get_current_audit_log_path()
    if not os.path.isfile(log_path):
        return []
    events: list[dict] = []
    with open(log_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                parsed = json.loads(line)
                if isinstance(parsed, dict):
                    events.append(parsed)
            except json.JSONDecodeError:
                continue
    events.reverse()
    return events[:limit]
