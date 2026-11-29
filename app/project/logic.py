# -*- coding: utf-8 -*-
"""可开库存池、报价匹配、数量校验与利润预警。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Iterable

from project.models import (
    IssueBatch,
    IssueLine,
    LinkedInvoice,
    ProfitSettings,
    Project,
    QuotationLine,
    normalize_high_profit_rate,
)


def normalize_key(spec: str = "", name: str = "") -> str:
    """型号优先；无型号时用项目名称。"""
    s = (spec or "").strip().upper().replace(" ", "").replace("　", "")
    if s:
        return f"SPEC:{s}"
    n = (name or "").strip().upper().replace(" ", "").replace("　", "")
    return f"NAME:{n}" if n else ""


def _round2(v: float) -> float:
    return round(float(v) + 1e-12, 2)


@dataclass
class PoolItem:
    pool_key: str
    name: str
    spec: str
    unit: str
    tax_rate: str
    total_qty: float = 0.0
    issued_qty: float = 0.0
    cost_amount: float = 0.0  # 不含税金额累计，用于加权成本
    cost_qty: float = 0.0
    source_invoice_nos: list[str] = field(default_factory=list)

    @property
    def available_qty(self) -> float:
        return _round2(max(0.0, self.total_qty - self.issued_qty))

    @property
    def avg_cost_price(self) -> float:
        if self.cost_qty <= 0:
            return 0.0
        return _round2(self.cost_amount / self.cost_qty)


@dataclass
class MatchedIssueRow:
    """开票编制界面一行（可勾选编辑）。"""
    pool_key: str
    name: str
    spec: str
    unit: str
    tax_rate: str
    available_qty: float
    cost_price: float
    sale_price: float
    matched_quote: bool
    quote_qty: float = 0.0
    default_qty: float = 0.0
    warn: str = ""  # unmatched / negative / high / ""


def build_cost_pool(project: Project) -> dict[str, PoolItem]:
    """仅进项成本发票进入可开库存池。"""
    pool: dict[str, PoolItem] = {}
    for inv in project.invoices:
        if inv.category != "cost" or inv.error:
            continue
        for it in inv.items:
            key = normalize_key(it.spec, it.name)
            if not key or it.qty <= 0:
                continue
            item = pool.get(key)
            if item is None:
                item = PoolItem(
                    pool_key=key,
                    name=it.name or "",
                    spec=it.spec or "",
                    unit=it.unit or "",
                    tax_rate=it.tax_rate or "",
                )
                pool[key] = item
            item.total_qty = _round2(item.total_qty + it.qty)
            # 优先用金额，否则 单价*数量
            line_amt = it.amount if it.amount else _round2(it.price * it.qty)
            if line_amt > 0 and it.qty > 0:
                item.cost_amount = _round2(item.cost_amount + line_amt)
                item.cost_qty = _round2(item.cost_qty + it.qty)
            if inv.invoice_number and inv.invoice_number not in item.source_invoice_nos:
                item.source_invoice_nos.append(inv.invoice_number)
            # 保留首次非空名称/单位
            if not item.name and it.name:
                item.name = it.name
            if not item.unit and it.unit:
                item.unit = it.unit
            if not item.tax_rate and it.tax_rate:
                item.tax_rate = it.tax_rate

    issued = issued_qty_by_key(project.issue_batches)
    for key, qty in issued.items():
        if key in pool:
            pool[key].issued_qty = _round2(qty)
        else:
            # 历史已开但进项已移除：保留占位，可开=0
            pool[key] = PoolItem(
                pool_key=key,
                name="",
                spec=key.replace("SPEC:", "").replace("NAME:", ""),
                unit="",
                tax_rate="",
                total_qty=0.0,
                issued_qty=_round2(qty),
            )
    return pool


def issued_qty_by_key(batches: Iterable[IssueBatch]) -> dict[str, float]:
    out: dict[str, float] = {}
    for b in batches:
        for line in b.lines:
            key = line.pool_key or normalize_key(line.spec, line.name)
            if not key:
                continue
            out[key] = _round2(out.get(key, 0.0) + line.qty)
    return out


def quotation_price_map(lines: list[QuotationLine]) -> dict[str, QuotationLine]:
    """同型号多行时取最后一条（后导入覆盖）。"""
    m: dict[str, QuotationLine] = {}
    for line in lines:
        key = normalize_key(line.spec, line.name)
        if key:
            m[key] = line
    return m


def build_issue_rows(project: Project) -> list[MatchedIssueRow]:
    """根据进项池 + 报价单生成可供开票明细。"""
    pool = build_cost_pool(project)
    qmap = quotation_price_map(project.quotation_lines)
    settings = project.profit_settings
    rows: list[MatchedIssueRow] = []

    for key, item in sorted(pool.items(), key=lambda kv: (kv[1].spec or kv[1].name)):
        if item.available_qty <= 0 and key not in qmap:
            # 无可开且无报价：仍展示已耗尽的进项行，方便查看
            if item.total_qty <= 0:
                continue
        q = qmap.get(key)
        matched = q is not None and (q.price > 0 or q.amount > 0)
        sale_price = 0.0
        quote_qty = 0.0
        if q:
            quote_qty = q.qty
            if q.price > 0:
                sale_price = q.price
            elif q.qty > 0 and q.amount > 0:
                sale_price = _round2(q.amount / q.qty)

        default_qty = min(item.available_qty, quote_qty) if quote_qty > 0 else item.available_qty
        default_qty = _round2(max(0.0, default_qty))

        warn = ""
        if not matched:
            warn = "unmatched"
        else:
            warn = profit_warn(item.avg_cost_price, sale_price, settings) or ""

        rows.append(
            MatchedIssueRow(
                pool_key=key,
                name=item.name or (q.name if q else ""),
                spec=item.spec or (q.spec if q else ""),
                unit=item.unit or (q.unit if q else ""),
                tax_rate=item.tax_rate,
                available_qty=item.available_qty,
                cost_price=item.avg_cost_price,
                sale_price=sale_price,
                matched_quote=matched,
                quote_qty=quote_qty,
                default_qty=default_qty,
                warn=warn,
            )
        )

    # 报价中有、进项池没有的型号：突出未匹配，可手工填价但默认不可超量开（可开=0）
    for key, q in qmap.items():
        if key in pool:
            continue
        sale_price = q.price
        if sale_price <= 0 and q.qty > 0 and q.amount > 0:
            sale_price = _round2(q.amount / q.qty)
        rows.append(
            MatchedIssueRow(
                pool_key=key,
                name=q.name,
                spec=q.spec,
                unit=q.unit,
                tax_rate="",
                available_qty=0.0,
                cost_price=0.0,
                sale_price=sale_price,
                matched_quote=True,
                quote_qty=q.qty,
                default_qty=0.0,
                warn="no_stock",
            )
        )
    return rows


def profit_warn(cost_price: float, sale_price: float, settings: ProfitSettings) -> str | None:
    if not settings.enabled:
        return None
    if sale_price <= 0:
        return None
    profit = sale_price - cost_price
    if settings.warn_negative and profit < 0:
        return "negative"
    if settings.warn_high and cost_price > 0:
        rate = profit / cost_price
        threshold = normalize_high_profit_rate(settings.high_profit_rate)
        if rate + 1e-12 >= threshold:
            return "high"
    return None


def validate_issue_lines(
    project: Project,
    lines: list[IssueLine],
) -> tuple[list[str], list[str]]:
    """返回 (errors, warnings)。errors 阻止确认；warnings 为利润等提示。"""
    errors: list[str] = []
    warnings: list[str] = []
    pool = build_cost_pool(project)
    settings = project.profit_settings

    # 同批次内合并校验
    need: dict[str, float] = {}
    for line in lines:
        key = line.pool_key or normalize_key(line.spec, line.name)
        if not key:
            errors.append(f"存在无型号/名称的明细行：{line.name}")
            continue
        if line.qty <= 0:
            errors.append(f"「{line.spec or line.name}」开票数量必须大于 0")
            continue
        need[key] = _round2(need.get(key, 0.0) + line.qty)

        w = profit_warn(line.cost_price, line.sale_price, settings)
        label = line.spec or line.name or key
        if w == "negative":
            warnings.append(
                f"「{label}」销售单价低于成本（成本 {line.cost_price:.2f} / 售价 {line.sale_price:.2f}）"
            )
        elif w == "high":
            rate = (line.sale_price - line.cost_price) / line.cost_price * 100 if line.cost_price else 0
            warnings.append(f"「{label}」利润过高（约 {rate:.0f}%）")

    for key, qty in need.items():
        item = pool.get(key)
        avail = item.available_qty if item else 0.0
        label = (item.spec or item.name) if item else key
        if qty > avail + 1e-9:
            errors.append(f"「{label}」开票数量 {qty:g} 超过可开数量 {avail:g}，禁止超量开票")

    return errors, warnings


def confirm_issue(
    project: Project,
    lines: list[IssueLine],
    *,
    customer_name: str = "",
    remark: str = "",
) -> IssueBatch:
    errors, _warnings = validate_issue_lines(project, lines)
    if errors:
        raise ValueError("\n".join(errors))
    cleaned: list[IssueLine] = []
    for line in lines:
        if line.qty <= 0:
            continue
        amount = line.amount if line.amount > 0 else _round2(line.sale_price * line.qty)
        cleaned.append(
            IssueLine(
                pool_key=line.pool_key or normalize_key(line.spec, line.name),
                name=line.name,
                spec=line.spec,
                unit=line.unit,
                qty=_round2(line.qty),
                cost_price=_round2(line.cost_price),
                sale_price=_round2(line.sale_price),
                amount=_round2(amount),
                tax_rate=line.tax_rate,
                matched_quote=line.matched_quote,
            )
        )
    if not cleaned:
        raise ValueError("请至少勾选一条有效开票明细")
    batch = IssueBatch(customer_name=customer_name or project.customer, remark=remark, lines=cleaned)
    project.issue_batches.append(batch)
    project.touch()
    return batch


CAT_LABELS = {"cost": "进项成本", "expense": "费用", "sales": "销项"}


def build_invoice_stats(project: Project) -> dict:
    """项目发票统计：分类合计、开票方汇总、明细行汇总。"""
    by_category: dict[str, dict] = {
        key: {
            "category": key,
            "label": label,
            "invoice_count": 0,
            "item_count": 0,
            "amount": 0.0,
            "tax": 0.0,
            "total": 0.0,
        }
        for key, label in CAT_LABELS.items()
    }
    sellers: dict[str, dict] = {}
    items: list[dict] = []
    ok_invoices = 0
    fail_invoices = 0

    for inv in project.invoices:
        if inv.error:
            fail_invoices += 1
            continue
        ok_invoices += 1
        cat = inv.category if inv.category in by_category else "cost"
        bucket = by_category[cat]
        bucket["invoice_count"] += 1
        bucket["item_count"] += len(inv.items)
        bucket["amount"] = _round2(bucket["amount"] + (inv.amount or 0.0))
        bucket["tax"] = _round2(bucket["tax"] + (inv.tax or 0.0))
        bucket["total"] = _round2(bucket["total"] + (inv.total or 0.0))

        seller = (inv.seller_name or "").strip() or "（未识别开票方）"
        s = sellers.get(seller)
        if s is None:
            s = {
                "seller_name": seller,
                "invoice_count": 0,
                "item_count": 0,
                "amount": 0.0,
                "tax": 0.0,
                "total": 0.0,
                "categories": set(),
            }
            sellers[seller] = s
        s["invoice_count"] += 1
        s["item_count"] += len(inv.items)
        s["amount"] = _round2(s["amount"] + (inv.amount or 0.0))
        s["tax"] = _round2(s["tax"] + (inv.tax or 0.0))
        s["total"] = _round2(s["total"] + (inv.total or 0.0))
        s["categories"].add(CAT_LABELS.get(inv.category, inv.category))

        for it in inv.items:
            items.append(
                {
                    "category": CAT_LABELS.get(inv.category, inv.category),
                    "invoice_number": inv.invoice_number,
                    "issue_date": inv.issue_date,
                    "seller_name": inv.seller_name,
                    "buyer_name": inv.buyer_name,
                    "row_no": it.row_no,
                    "name": it.name,
                    "spec": it.spec,
                    "unit": it.unit,
                    "qty": it.qty,
                    "price": it.price,
                    "amount": it.amount,
                    "tax_rate": it.tax_rate,
                    "tax": it.tax,
                }
            )

    seller_list = []
    for s in sellers.values():
        seller_list.append(
            {
                "seller_name": s["seller_name"],
                "invoice_count": s["invoice_count"],
                "item_count": s["item_count"],
                "amount": s["amount"],
                "tax": s["tax"],
                "total": s["total"],
                "categories": "、".join(sorted(s["categories"])),
            }
        )
    seller_list.sort(key=lambda x: x["total"], reverse=True)

    cat_list = [by_category[k] for k in ("cost", "expense", "sales")]
    totals = {
        "invoice_count": ok_invoices,
        "fail_count": fail_invoices,
        "item_count": sum(c["item_count"] for c in cat_list),
        "amount": _round2(sum(c["amount"] for c in cat_list)),
        "tax": _round2(sum(c["tax"] for c in cat_list)),
        "total": _round2(sum(c["total"] for c in cat_list)),
        "seller_count": len(seller_list),
    }
    return {
        "by_category": cat_list,
        "sellers": seller_list,
        "totals": totals,
        "items": items,
    }


def invoice_from_parser(inv, category: str) -> LinkedInvoice:
    """将 parser.Invoice 转为 LinkedInvoice 快照。"""
    from project.models import InvoiceLineSnap, LinkedInvoice, _f

    items = []
    for it in inv.items:
        items.append(
            InvoiceLineSnap(
                row_no=it.row_no,
                name=it.name,
                spec=it.spec,
                unit=it.unit,
                qty=_f(it.qty),
                price=_f(it.price),
                amount=_f(it.amount),
                tax_rate=it.tax_rate,
                tax=_f(it.tax),
            )
        )
    return LinkedInvoice(
        category=category,
        file_name=inv.file_name,
        file_path=inv.file_path,
        invoice_type=inv.invoice_type,
        invoice_code=inv.invoice_code,
        invoice_number=inv.invoice_number,
        issue_date=inv.issue_date,
        buyer_name=inv.buyer_name,
        buyer_tax_id=inv.buyer_tax_id,
        seller_name=inv.seller_name,
        seller_tax_id=inv.seller_tax_id,
        amount=_f(inv.amount),
        tax=_f(inv.tax),
        total=_f(inv.total),
        remark=inv.remark,
        items=items,
        error=inv.error or "",
    )
