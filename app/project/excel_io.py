# -*- coding: utf-8 -*-
"""报价单导入、开票内容导出、项目发票 Excel 导入导出。"""
from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from project.models import IssueBatch, IssueLine, Project, QuotationLine

HEADER_FILL = PatternFill("solid", fgColor="3D5A73")
HEADER_FONT = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
BODY_FONT = Font(name="微软雅黑", size=10)
UNMATCH_FILL = PatternFill("solid", fgColor="FDE68A")
WARN_FILL = PatternFill("solid", fgColor="FECACA")
ALT_FILL = PatternFill("solid", fgColor="F8FAFC")
THIN = Border(
    left=Side(style="thin", color="E5E7EB"),
    right=Side(style="thin", color="E5E7EB"),
    top=Side(style="thin", color="E5E7EB"),
    bottom=Side(style="thin", color="E5E7EB"),
)

# 报价单表头别名
COL_ALIASES = {
    "name": {"项目名称", "名称", "品名", "商品名称", "货物或应税劳务名称", "产品名称"},
    "spec": {"规格型号", "型号", "规格", "货号", "物料编码", "产品型号"},
    "unit": {"单位", "计量单位"},
    "qty": {"数量", "qty", "数量（台）"},
    "price": {"单价", "销售单价", "含税单价", "未税单价", "报价", "price"},
    "amount": {"金额", "合计", "价税合计", "销售金额", "amount"},
    "remark": {"备注", "说明"},
}


def _norm_header(v: Any) -> str:
    return str(v or "").strip().replace("\n", "").replace(" ", "")


def _map_headers(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for idx, h in enumerate(headers):
        nh = _norm_header(h).lower()
        nh_cn = _norm_header(h)
        for field, aliases in COL_ALIASES.items():
            if field in mapping:
                continue
            for a in aliases:
                if nh == a.lower() or nh_cn == a:
                    mapping[field] = idx
                    break
    return mapping


def import_quotation_excel(path: str | Path) -> list[QuotationLine]:
    """导入 Excel 报价/销项清单。自动识别常见列名。"""
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return []

    header_row_idx = 0
    mapping: dict[str, int] = {}
    for i, row in enumerate(rows[:15]):
        headers = [_norm_header(c) for c in row]
        m = _map_headers(headers)
        if "spec" in m or "name" in m:
            mapping = m
            header_row_idx = i
            break
    if not mapping:
        raise ValueError("未识别报价单表头，请包含「规格型号/型号」或「项目名称」等列")

    lines: list[QuotationLine] = []
    for row in rows[header_row_idx + 1 :]:
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue

        def cell(field: str) -> Any:
            idx = mapping.get(field)
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        name = str(cell("name") or "").strip()
        spec = str(cell("spec") or "").strip()
        if not name and not spec:
            continue
        qty = _num(cell("qty"))
        price = _num(cell("price"))
        amount = _num(cell("amount"))
        if price <= 0 and qty > 0 and amount > 0:
            price = round(amount / qty, 6)
        if amount <= 0 and qty > 0 and price > 0:
            amount = round(qty * price, 2)
        lines.append(
            QuotationLine(
                name=name,
                spec=spec,
                unit=str(cell("unit") or "").strip(),
                qty=qty,
                price=price,
                amount=amount,
                remark=str(cell("remark") or "").strip(),
            )
        )
    return lines


def export_issue_excel(
    project: Project,
    lines: Iterable[IssueLine],
    dest: str | Path,
    *,
    unmatched_keys: set[str] | None = None,
) -> Path:
    """导出编制好的开票内容。"""
    dest = Path(dest)
    wb = Workbook()
    ws = wb.active
    ws.title = "开票明细"
    headers = [
        ("项目名称", 36),
        ("规格型号", 28),
        ("单位", 8),
        ("数量", 10),
        ("成本单价", 12),
        ("销售单价", 12),
        ("金额", 14),
        ("税率", 10),
        ("报价匹配", 10),
        ("备注", 24),
    ]
    for i, (title, width) in enumerate(headers, 1):
        cell = ws.cell(1, i, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"

    unmatched_keys = unmatched_keys or set()
    r = 2
    for line in lines:
        vals = [
            line.name,
            line.spec,
            line.unit,
            line.qty,
            line.cost_price,
            line.sale_price,
            line.amount or round(line.qty * line.sale_price, 2),
            line.tax_rate,
            "是" if line.matched_quote else "否",
            "",
        ]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(r, c, val)
            cell.font = BODY_FONT
            cell.border = THIN
            if c in {4, 5, 6, 7} and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            fill = None
            if not line.matched_quote or line.pool_key in unmatched_keys:
                fill = UNMATCH_FILL
            if r % 2 == 0 and fill is None:
                fill = ALT_FILL
            if fill:
                cell.fill = fill
        r += 1

    info = wb.create_sheet("导出说明")
    info["A1"] = "项目进销项 — 开票内容导出"
    info["A1"].font = Font(name="微软雅黑", bold=True, size=13, color="3D5A73")
    info["A2"] = f"项目：{project.name}"
    info["A3"] = f"客户：{project.customer}"
    info["A4"] = f"导出时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    info["A5"] = "黄色行为报价未匹配或需人工核价条目。"
    info.column_dimensions["A"].width = 70

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def _write_header(ws, titles: list[str], widths: list[float] | None = None) -> None:
    for i, title in enumerate(titles, 1):
        cell = ws.cell(1, i, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = THIN
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if widths and i <= len(widths):
            ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
        else:
            ws.column_dimensions[get_column_letter(i)].width = 16
    ws.freeze_panes = "A2"


def export_project_invoices_excel(project: Project, dest: str | Path) -> Path:
    """导出项目下全部挂载发票（统计+汇总+明细+开票方）。"""
    from project.logic import build_invoice_stats

    dest = Path(dest)
    wb = Workbook()
    stats = build_invoice_stats(project)
    cat_map = {"cost": "进项成本", "expense": "费用", "sales": "销项"}

    # --- 统计汇总 ---
    ws0 = wb.active
    ws0.title = "统计汇总"
    _write_header(ws0, ["分类", "发票张数", "明细行数", "合计金额", "合计税额", "价税合计"], [14, 12, 12, 14, 14, 14])
    r = 2
    for cstat in stats["by_category"]:
        row = [
            cstat["label"],
            cstat["invoice_count"],
            cstat["item_count"],
            cstat["amount"],
            cstat["tax"],
            cstat["total"],
        ]
        for c, val in enumerate(row, 1):
            cell = ws0.cell(r, c, val)
            cell.font = BODY_FONT
            cell.border = THIN
            if c >= 4 and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
        r += 1
    tot = stats["totals"]
    for c, val in enumerate(
        ["全部合计", tot["invoice_count"], tot["item_count"], tot["amount"], tot["tax"], tot["total"]],
        1,
    ):
        cell = ws0.cell(r, c, val)
        cell.font = Font(name="微软雅黑", bold=True, size=10)
        cell.border = THIN
        cell.fill = PatternFill("solid", fgColor="E8EEF3")
        if c >= 4 and isinstance(val, (int, float)):
            cell.number_format = "#,##0.00"
    ws0.cell(r + 2, 1, f"开票方数：{tot['seller_count']}；解析失败：{tot['fail_count']} 张")
    ws0.cell(r + 2, 1).font = BODY_FONT
    ws0.cell(r + 3, 1, f"项目：{project.name}；客户：{project.customer}")
    ws0.cell(r + 3, 1).font = BODY_FONT
    ws0.cell(r + 4, 1, f"导出时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    ws0.cell(r + 4, 1).font = BODY_FONT

    # --- 开票方汇总 ---
    ws_s = wb.create_sheet("开票方汇总")
    _write_header(
        ws_s,
        ["开票方", "涉及分类", "发票张数", "明细行数", "合计金额", "合计税额", "价税合计"],
        [36, 20, 12, 12, 14, 14, 14],
    )
    r = 2
    for s in stats["sellers"]:
        row = [
            s["seller_name"],
            s["categories"],
            s["invoice_count"],
            s["item_count"],
            s["amount"],
            s["tax"],
            s["total"],
        ]
        for c, val in enumerate(row, 1):
            cell = ws_s.cell(r, c, val)
            cell.font = BODY_FONT
            cell.border = THIN
            if c >= 5 and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
        r += 1

    # --- 发票汇总 ---
    ws = wb.create_sheet("项目发票汇总")
    cols = [
        "分类", "文件名", "发票号码", "开票日期", "发票类型",
        "购买方", "开票方", "合计金额", "合计税额", "价税合计", "明细行数", "备注", "源文件",
    ]
    _write_header(ws, cols, [12, 28, 18, 12, 18, 28, 28, 12, 12, 12, 10, 24, 40])
    r = 2
    for inv in project.invoices:
        row = [
            cat_map.get(inv.category, inv.category),
            inv.file_name,
            inv.invoice_number,
            inv.issue_date,
            inv.invoice_type,
            inv.buyer_name,
            inv.seller_name,
            inv.amount,
            inv.tax,
            inv.total,
            len(inv.items),
            inv.remark,
            inv.file_path,
        ]
        for c, val in enumerate(row, 1):
            cell = ws.cell(r, c, val)
            cell.font = BODY_FONT
            cell.border = THIN
            if c in {8, 9, 10} and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
        r += 1

    # --- 商品明细 ---
    ws2 = wb.create_sheet("商品明细")
    item_cols = [
        "分类", "发票号码", "开票日期", "开票方", "购买方", "行号",
        "项目名称", "规格型号", "单位", "数量", "单价", "金额", "税率", "税额",
    ]
    _write_header(ws2, item_cols, [12, 18, 12, 28, 28, 8, 28, 20, 8, 10, 12, 12, 10, 12])
    r = 2
    for inv in project.invoices:
        for it in inv.items:
            row = [
                cat_map.get(inv.category, inv.category),
                inv.invoice_number,
                inv.issue_date,
                inv.seller_name,
                inv.buyer_name,
                it.row_no,
                it.name,
                it.spec,
                it.unit,
                it.qty,
                it.price,
                it.amount,
                it.tax_rate,
                it.tax,
            ]
            for c, val in enumerate(row, 1):
                cell = ws2.cell(r, c, val)
                cell.font = BODY_FONT
                cell.border = THIN
                if c in {10, 11, 12, 14} and isinstance(val, (int, float)):
                    cell.number_format = "#,##0.00"
            r += 1

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def export_project_json(project: Project, dest: str | Path) -> Path:
    from project.logic import build_invoice_stats

    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    data = project.to_dict()
    data["statistics"] = build_invoice_stats(project)
    dest.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return dest


def import_project_json(path: str | Path) -> dict[str, Any]:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if isinstance(data, dict) and "projects" in data and isinstance(data["projects"], list):
        # 兼容整库导出：取第一个
        if not data["projects"]:
            raise ValueError("文件中没有项目数据")
        return data["projects"][0]
    if not isinstance(data, dict) or "name" not in data:
        raise ValueError("不是有效的项目 JSON")
    return data


def export_issue_batch_excel(project: Project, batch: IssueBatch, dest: str | Path) -> Path:
    return export_issue_excel(project, batch.lines, dest)


def _num(v: Any) -> float:
    if v is None or v == "":
        return 0.0
    try:
        return float(str(v).replace(",", "").replace("¥", "").replace("￥", "").strip())
    except ValueError:
        return 0.0
