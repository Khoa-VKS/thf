# -*- coding: utf-8 -*-
"""
Poster PNG Generator for VKSND TP.HCM Electronic Case Monitoring:
Uses the exact HTML template (frontend/poster_template.html - 8 styles) rendered
via headless Edge/Chrome (--headless --dump-dom) at scale 3, with a clean Pillow fallback
if no Chromium browser is available.
"""

import base64
import json
import os
import re
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

def _resolve_poster_template_path():
    fallback = os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        "poster_template.html",
    )
    try:
        from qlahs_app.config import get_resource_path
        resolved = get_resource_path(os.path.join("qlahs_app", "poster_template.html"))
        if resolved and os.path.isfile(resolved):
            return resolved
    except Exception:
        pass
    return fallback


POSTER_TEMPLATE_PATH = _resolve_poster_template_path()

POSTER_TEMPLATES = {
    1: "Mẫu 1: Mặc định (Bokeh Đỏ-Đen)",
    2: "Mẫu 2: Xanh - Vàng",
    3: "Mẫu 3: Noel",
    4: "Mẫu 4: Tết",
    5: "Mẫu 5: Excel",
    6: "Mẫu 6: Kiểm sát",
    7: "Mẫu 7: Hoàng hôn",
    8: "Mẫu 8: Cầu vồng",
}


def _find_headless_browser():
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    ]
    for p in candidates:
        if p and os.path.isfile(p):
            return p
    return ""


def _render_via_html_template(
    unit_rows,
    out_png_path,
    title="DANH SÁCH KIỂM TRA NGẪU NHIÊN HỒ SƠ KIỂM SÁT ĐIỆN TỬ",
    subtitle="",
    template_id=1,
    total_errors=0,
    total_checked=0,
):
    browser_exe = _find_headless_browser()
    if not os.path.isfile(POSTER_TEMPLATE_PATH) or not browser_exe:
        return False

    try:
        with open(POSTER_TEMPLATE_PATH, "r", encoding="utf-8") as f:
            html_content = f.read()
        if "<!--__AUTO_POSTER_SCRIPT__-->" not in html_content:
            return False

        lines = ["ĐƠN VỊ\tSỐ VỤ LỖI\tĐÃ KIỂM TRA\tTỶ LỆ LỖI (%)\tLỖI CHỦ YẾU"]
        for item in unit_rows:
            err_n = int(item.get("errors", 0))
            chk_n = int(item.get("checked", 0))
            rate_s = f"{(err_n / chk_n * 100.0):.1f}%" if chk_n > 0 else "0.0%"
            reason_s = str(item.get("top_reason", "") or "").replace("\t", " ").replace("\n", " ")[:48]
            lines.append(f"{item.get('unit', '')}\t{err_n}\t{chk_n}\t{rate_s}\t{reason_s}")

        if unit_rows:
            table_total_checked = sum(int(item.get("checked", 0) or 0) for item in unit_rows)
            table_total_errors = sum(int(item.get("errors", 0) or 0) for item in unit_rows)
        else:
            table_total_checked = total_checked
            table_total_errors = total_errors

        tot_rate_s = f"{(table_total_errors / table_total_checked * 100.0):.1f}%" if table_total_checked > 0 else "0.0%"
        lines.append(f"TỔNG CỘNG\t{table_total_errors}\t{table_total_checked}\t{tot_rate_s}\t")
        raw_data = "\n".join(lines)

        payload = {
            "title": title,
            "subtitle": subtitle,
            "rawData": raw_data,
            "scale": 3,
            "template": max(1, min(8, int(template_id or 1))),
        }
        payload_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
        inject_script = f"<script>window.__AUTO_POSTER_DATA__ = {payload_json};</script>"
        rendered_html = html_content.replace("<!--__AUTO_POSTER_SCRIPT__-->", inject_script, 1)

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_html = os.path.join(tmp_dir, "poster_render.html")
            with open(tmp_html, "w", encoding="utf-8") as f:
                f.write(rendered_html)

            proc = subprocess.run(
                [
                    browser_exe,
                    "--headless",
                    "--disable-gpu",
                    "--no-first-run",
                    "--virtual-time-budget=3000",
                    "--dump-dom",
                    Path(tmp_html).as_uri(),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="ignore",
                timeout=25,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )

        match = re.search(r"data:image/png;base64,([A-Za-z0-9+/=]+)", proc.stdout or "")
        if not match:
            return False

        png_bytes = base64.b64decode(match.group(1))
        os.makedirs(os.path.dirname(os.path.abspath(out_png_path)), exist_ok=True)
        with open(out_png_path, "wb") as f:
            f.write(png_bytes)
        return os.path.isfile(out_png_path) and os.path.getsize(out_png_path) > 0
    except Exception:
        return False


def _load_pil_font(size, bold=False):
    candidates = (
        ["C:/Windows/Fonts/segoeuib.ttf", "C:/Windows/Fonts/arialbd.ttf"]
        if bold
        else ["C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/arial.ttf"]
    )
    for fp in candidates:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _render_pillow_fallback(unit_rows, output_path, target_date_str, total_errors, total_checked, title_text):
    if unit_rows:
        table_total_checked = sum(int(item.get("checked", 0) or 0) for item in unit_rows)
        table_total_errors = sum(int(item.get("errors", 0) or 0) for item in unit_rows)
    else:
        table_total_checked = total_checked
        table_total_errors = total_errors

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    width = 1280
    visible = unit_rows[:24]
    height = 280 + max(1, len(visible)) * 42 + 60
    img = Image.new("RGB", (width, height), "#0B1628")
    draw = ImageDraw.Draw(img)
    f_title = _load_pil_font(28, bold=True)
    f_sub = _load_pil_font(18, bold=False)
    f_td = _load_pil_font(17, bold=False)

    draw.text((48, 30), title_text, font=f_title, fill="#FFD54F")
    draw.text((48, 72), f"Đợt kiểm tra: {target_date_str} | Tổng kiểm tra: {table_total_checked} | Lỗi: {table_total_errors}", font=f_sub, fill="#E2E8F0")
    y = 130
    for i, item in enumerate(visible, 1):
        draw.text((48, y), f"{i}. {item.get('unit', '')}: {item.get('errors', 0)}/{item.get('checked', 0)} vụ lỗi — {item.get('top_reason', '')}", font=f_td, fill="#FFFFFF")
        y += 40
    img.save(output_path, format="PNG")
    return os.path.abspath(output_path)


def generate_bang_theo_doi_poster(
    unit_rows,
    output_path,
    target_date_str="",
    total_errors=0,
    total_checked=0,
    error_group_counts=None,
    title_text="DANH SÁCH KIỂM TRA NGẪU NHIÊN HỒ SƠ KIỂM SÁT ĐIỆN TỬ",
    template_id=1,
):
    """
    Generate Poster PNG from BẢNG THEO DÕI using frontend/poster_template.html (8 templates).
    Falls back to Pillow if headless browser is unavailable.
    """
    date_label = target_date_str or datetime.now().strftime("%d/%m/%Y")
    now = datetime.now()
    subtitle = f"ĐỢT KIỂM TRA NGÀY {date_label} (CẬP NHẬT LÚC {now.hour}h{now.minute:02d})"

    if _render_via_html_template(
        unit_rows=unit_rows,
        out_png_path=output_path,
        title=title_text,
        subtitle=subtitle,
        template_id=template_id,
        total_errors=total_errors,
        total_checked=total_checked,
    ):
        return os.path.abspath(output_path)

    return _render_pillow_fallback(
        unit_rows=unit_rows,
        output_path=output_path,
        target_date_str=date_label,
        total_errors=total_errors,
        total_checked=total_checked,
        title_text=title_text,
    )
