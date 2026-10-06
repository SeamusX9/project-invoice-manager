# -*- coding: utf-8 -*-
"""将解析结果导出为 Excel。"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from parser import Invoice

SUMMARY_COLUMNS = [
    ("文件名", "file_name", 36),
    ("发票类型", "invoice_type", 26),
    ("发票代码", "invoice_code", 16),
    ("发票号码", "invoice_number", 22),
    ("开票日期", "issue_date", 14),
    ("购买方名称", "buyer_name", 32),
    ("购买方税号", "buyer_tax_id", 22),
    ("销售方名称", "seller_name", 32),
    ("销售方税号", "seller_tax_id", 22),
    ("合计金额", "amount", 14),
    ("合计税额", "tax", 14),
    ("价税合计", "total", 14),
    ("价税合计（大写）", "total_cn", 28),
    ("开票人", "issuer", 12),
    ("收款人", "payee", 12),
    ("复核人", "reviewer", 12),
    ("备注", "remark", 40),
    ("购买方开户银行", "buyer_bank", 28),
    ("购买方账号", "buyer_account", 22),
    ("购买方地址", "buyer_address", 36),
    ("购买方电话", "buyer_phone", 16),
    ("销售方开户银行", "seller_bank", 28),
    ("销售方账号", "seller_account", 26),
    ("销售方地址", "seller_address", 40),
    ("销售方电话", "seller_phone", 14),
    ("校验码", "check_code", 22),
    ("机器编号", "machine_no", 16),
    ("明细行数", "item_count", 10),
    ("源文件", "file_path", 50),
]

ITEM_COLUMNS = [
    ("发票号码", 22),
    ("开票日期", 14),
    ("销售方名称", 32),
    ("购买方名称", 32),
    ("行号", 8),
    ("项目名称", 36),
    ("规格型号", 28),
    ("单位", 8),
    ("数量", 10),
    ("单价", 16),
    ("金额", 14),
    ("税率/征收率", 12),
    ("税额", 14),
    ("源文件", 50),
]

MONEY_KEYS = {"amount", "tax", "total"}
HEADER_FILL = PatternFill("solid", fgColor="0F766E")
HEADER_FONT = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
BODY_FONT = Font(name="微软雅黑", size=10)
MONEY_FONT = Font(name="微软雅黑", size=10)
TOTAL_FILL = PatternFill("solid", fgColor="ECFDF5")
ALT_FILL = PatternFill("solid", fgColor="F8FAFC")
THIN = Border(
    left=Side(style="thin", color="E5E7EB"),
    right=Side(style="thin", color="E5E7EB"),
    top=Side(style="thin", color="E5E7EB"),
    bottom=Side(style="thin", color="E5E7EB"),
)
WRAP = Alignment(vertical="center", wrap_text=True)
LEFT = Alignment(vertical="center", horizontal="left")
RIGHT = Alignment(vertical="center", horizontal="right")


def _to_number(value: str):
    if value is None or value == "":
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return value


def _style_header(ws: Worksheet, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(1, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        cell.border = THIN
    ws.row_dimensions[1].height = 24
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False


def _apply_body(cell, money: bool = False) -> None:
    cell.font = BODY_FONT
    cell.border = THIN
    cell.alignment = RIGHT if money else LEFT
    if money and isinstance(cell.value, (int, float)):
        cell.number_format = '#,##0.00'


def export_invoices(invoices: list[Invoice], dest: str | Path) -> Path:
    dest = Path(dest)
    ok = [inv for inv in invoices if not inv.error]
    failed = [inv for inv in invoices if inv.error]

    wb = Workbook()
    ws = wb.active
    ws.title = "发票汇总"

    for i, (title, _key, width) in enumerate(SUMMARY_COLUMNS, 1):
        ws.cell(1, i, title)
        ws.column_dimensions[get_column_letter(i)].width = width
    _style_header(ws, len(SUMMARY_COLUMNS))

    sum_amount = sum_tax = sum_total = 0.0
    for r, inv in enumerate(ok, 2):
        values = []
        for title, key, _w in SUMMARY_COLUMNS:
            if key == "item_count":
                values.append(len(inv.items))
            else:
                values.append(getattr(inv, key, ""))
        for c, (title, key, _w) in enumerate(SUMMARY_COLUMNS, 1):
            val = values[c - 1]
            money = key in MONEY_KEYS
            if money:
                val = _to_number(val)
            cell = ws.cell(r, c, val)
            _apply_body(cell, money=money)
            if r % 2 == 0:
                cell.fill = ALT_FILL
            if key == "remark":
                cell.alignment = WRAP
        ws.row_dimensions[r].height = 20
        try:
            sum_amount += float(inv.amount or 0)
            sum_tax += float(inv.tax or 0)
            sum_total += float(inv.total or 0)
        except ValueError:
            pass

    total_row = len(ok) + 2
    ws.cell(total_row, 1, f"合计（{len(ok)} 张）")
    money_cols = {key: i for i, (_t, key, _w) in enumerate(SUMMARY_COLUMNS, 1) if key in MONEY_KEYS}
    ws.cell(total_row, money_cols["amount"], sum_amount)
    ws.cell(total_row, money_cols["tax"], sum_tax)
    ws.cell(total_row, money_cols["total"], sum_total)
    for c in range(1, len(SUMMARY_COLUMNS) + 1):
        cell = ws.cell(total_row, c)
        cell.fill = TOTAL_FILL
        cell.font = Font(name="微软雅黑", bold=True, size=10)
        cell.border = THIN
        if c in money_cols.values() and isinstance(cell.value, (int, float)):
            cell.number_format = '#,##0.00'
            cell.alignment = RIGHT
    ws.auto_filter.ref = f"A1:{get_column_letter(len(SUMMARY_COLUMNS))}{max(len(ok) + 1, 1)}"

    ws2 = wb.create_sheet("商品明细")
    for i, (title, width) in enumerate(ITEM_COLUMNS, 1):
        ws2.cell(1, i, title)
        ws2.column_dimensions[get_column_letter(i)].width = width
    _style_header(ws2, len(ITEM_COLUMNS))

    r = 2
    for inv in ok:
        for item in inv.items:
            row = [
                inv.invoice_number,
                inv.issue_date,
                inv.seller_name,
                inv.buyer_name,
                item.row_no,
                item.name,
                item.spec,
                item.unit,
                _to_number(item.qty),
                _to_number(item.price),
                _to_number(item.amount),
                item.tax_rate,
                _to_number(item.tax),
                inv.file_path,
            ]
            money_idx = {9, 10, 11, 13}
            for c, val in enumerate(row, 1):
                cell = ws2.cell(r, c, val)
                _apply_body(cell, money=c in money_idx)
                if c == 10 and isinstance(val, float):
                    cell.number_format = "0.00########"
                if r % 2 == 0:
                    cell.fill = ALT_FILL
            ws2.row_dimensions[r].height = 20
            r += 1
    if r > 2:
        ws2.auto_filter.ref = f"A1:{get_column_letter(len(ITEM_COLUMNS))}{r - 1}"

    if failed:
        ws3 = wb.create_sheet("解析失败")
        headers = ["文件名", "失败原因", "源文件"]
        widths = [40, 50, 60]
        for i, (title, width) in enumerate(zip(headers, widths), 1):
            ws3.cell(1, i, title)
            ws3.column_dimensions[get_column_letter(i)].width = width
        _style_header(ws3, 3)
        for i, inv in enumerate(failed, 2):
            ws3.cell(i, 1, inv.file_name)
            ws3.cell(i, 2, inv.error)
            ws3.cell(i, 3, inv.file_path)
            for c in range(1, 4):
                _apply_body(ws3.cell(i, c))

    ws_info = wb.create_sheet("导出说明")
    ws_info["A1"] = "PDF发票管理助手"
    ws_info["A1"].font = Font(name="微软雅黑", bold=True, size=14, color="0F766E")
    ws_info["A2"] = f"导出时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws_info["A2"].font = BODY_FONT
    ws_info["A3"] = f"成功 {len(ok)} 张，失败 {len(failed)} 张，明细 {sum(len(i.items) for i in ok)} 行"
    ws_info["A3"].font = BODY_FONT
    ws_info["A4"] = "「发票汇总」每张发票一行；「商品明细」每个税目一行。"
    ws_info["A4"].font = BODY_FONT
    ws_info.column_dimensions["A"].width = 80

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest
