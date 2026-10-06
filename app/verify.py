# -*- coding: utf-8 -*-
"""打开国家税务总局发票查验平台（字段由用户双击复制后自行粘贴）。"""
from __future__ import annotations

import webbrowser

VERIFY_URL = "https://inv-veri.chinatax.gov.cn/fpcygzfw/national-invoice-check"


def open_verify_site() -> tuple[bool, str]:
    try:
        webbrowser.open_new(VERIFY_URL)
    except Exception as exc:
        return False, f"无法打开查验网站：{exc}"
    return True, "已打开查验网站。请双击表格中的字段复制，再到网页中粘贴。"
