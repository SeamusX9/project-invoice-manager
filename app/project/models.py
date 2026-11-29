# -*- coding: utf-8 -*-
"""项目进销项数据模型。"""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import datetime
from typing import Any
from uuid import uuid4


def new_id(prefix: str = "") -> str:
    uid = uuid4().hex[:12]
    return f"{prefix}{uid}" if prefix else uid


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def normalize_high_profit_rate(value: Any, *, from_percent_ui: bool = False) -> float:
    """统一为比率：0.5 表示相对成本毛利率 50%。

    - 界面输入一律按百分比（50 表示 50%）
    - 存储/比较一律用比率
    - 兼容历史脏数据：误把百分比直接写入（如 50）时自动换算
    """
    try:
        rate = float(str(value).replace("%", "").replace(",", "").strip() or 0)
    except (TypeError, ValueError):
        rate = 0.5
    if from_percent_ui:
        rate = rate / 100.0
    elif rate > 5:
        # 历史 bug / 外部 JSON：把 50 写成了比率
        rate = rate / 100.0
    if rate < 0:
        rate = 0.0
    return round(rate, 6)


def high_profit_rate_to_percent(rate: float) -> str:
    pct = normalize_high_profit_rate(rate) * 100.0
    text = f"{pct:.4f}".rstrip("0").rstrip(".")
    return text or "0"


@dataclass
class ProfitSettings:
    """销项利润控制预警。"""
    enabled: bool = False
    warn_negative: bool = True
    warn_high: bool = True
    # 毛利率 = (售价-成本)/成本，超过该阈值视为过高利润；存比率，如 0.5=50%
    high_profit_rate: float = 0.5

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "ProfitSettings":
        data = data or {}
        return cls(
            enabled=bool(data.get("enabled", False)),
            warn_negative=bool(data.get("warn_negative", True)),
            warn_high=bool(data.get("warn_high", True)),
            high_profit_rate=normalize_high_profit_rate(data.get("high_profit_rate", 0.5)),
        )


@dataclass
class InvoiceLineSnap:
    row_no: int = 0
    name: str = ""
    spec: str = ""
    unit: str = ""
    qty: float = 0.0
    price: float = 0.0
    amount: float = 0.0
    tax_rate: str = ""
    tax: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "InvoiceLineSnap":
        return cls(
            row_no=int(data.get("row_no") or 0),
            name=str(data.get("name") or ""),
            spec=str(data.get("spec") or ""),
            unit=str(data.get("unit") or ""),
            qty=_f(data.get("qty")),
            price=_f(data.get("price")),
            amount=_f(data.get("amount")),
            tax_rate=str(data.get("tax_rate") or ""),
            tax=_f(data.get("tax")),
        )


@dataclass
class LinkedInvoice:
    """挂到项目下的发票快照。category: cost / expense / sales"""
    id: str = field(default_factory=lambda: new_id("inv_"))
    category: str = "cost"
    file_name: str = ""
    file_path: str = ""
    invoice_type: str = ""
    invoice_code: str = ""
    invoice_number: str = ""
    issue_date: str = ""
    buyer_name: str = ""
    buyer_tax_id: str = ""
    seller_name: str = ""
    seller_tax_id: str = ""
    amount: float = 0.0
    tax: float = 0.0
    total: float = 0.0
    remark: str = ""
    items: list[InvoiceLineSnap] = field(default_factory=list)
    error: str = ""
    added_at: str = field(default_factory=now_iso)

    def to_dict(self) -> dict[str, Any]:
        d = asdict(self)
        return d

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "LinkedInvoice":
        items = [InvoiceLineSnap.from_dict(x) for x in (data.get("items") or [])]
        return cls(
            id=str(data.get("id") or new_id("inv_")),
            category=str(data.get("category") or "cost"),
            file_name=str(data.get("file_name") or ""),
            file_path=str(data.get("file_path") or ""),
            invoice_type=str(data.get("invoice_type") or ""),
            invoice_code=str(data.get("invoice_code") or ""),
            invoice_number=str(data.get("invoice_number") or ""),
            issue_date=str(data.get("issue_date") or ""),
            buyer_name=str(data.get("buyer_name") or ""),
            buyer_tax_id=str(data.get("buyer_tax_id") or ""),
            seller_name=str(data.get("seller_name") or ""),
            seller_tax_id=str(data.get("seller_tax_id") or ""),
            amount=_f(data.get("amount")),
            tax=_f(data.get("tax")),
            total=_f(data.get("total")),
            remark=str(data.get("remark") or ""),
            items=items,
            error=str(data.get("error") or ""),
            added_at=str(data.get("added_at") or now_iso()),
        )


@dataclass
class QuotationLine:
    """导入的销项/报价清单行。"""
    name: str = ""
    spec: str = ""
    unit: str = ""
    qty: float = 0.0
    price: float = 0.0
    amount: float = 0.0
    remark: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "QuotationLine":
        return cls(
            name=str(data.get("name") or ""),
            spec=str(data.get("spec") or ""),
            unit=str(data.get("unit") or ""),
            qty=_f(data.get("qty")),
            price=_f(data.get("price")),
            amount=_f(data.get("amount")),
            remark=str(data.get("remark") or ""),
        )


@dataclass
class IssueLine:
    """一次确认开票中的明细行。"""
    pool_key: str = ""
    name: str = ""
    spec: str = ""
    unit: str = ""
    qty: float = 0.0
    cost_price: float = 0.0
    sale_price: float = 0.0
    amount: float = 0.0
    tax_rate: str = ""
    matched_quote: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "IssueLine":
        return cls(
            pool_key=str(data.get("pool_key") or ""),
            name=str(data.get("name") or ""),
            spec=str(data.get("spec") or ""),
            unit=str(data.get("unit") or ""),
            qty=_f(data.get("qty")),
            cost_price=_f(data.get("cost_price")),
            sale_price=_f(data.get("sale_price")),
            amount=_f(data.get("amount")),
            tax_rate=str(data.get("tax_rate") or ""),
            matched_quote=bool(data.get("matched_quote", False)),
        )


@dataclass
class IssueBatch:
    """已确认的对外开票批次（扣减可开数量）。"""
    id: str = field(default_factory=lambda: new_id("iss_"))
    created_at: str = field(default_factory=now_iso)
    customer_name: str = ""
    remark: str = ""
    lines: list[IssueLine] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "IssueBatch":
        lines = [IssueLine.from_dict(x) for x in (data.get("lines") or [])]
        return cls(
            id=str(data.get("id") or new_id("iss_")),
            created_at=str(data.get("created_at") or now_iso()),
            customer_name=str(data.get("customer_name") or ""),
            remark=str(data.get("remark") or ""),
            lines=lines,
        )


@dataclass
class Project:
    id: str = field(default_factory=lambda: new_id("prj_"))
    name: str = ""
    customer: str = ""
    remark: str = ""
    # 是否启用对外开票编制
    enable_external_invoice: bool = True
    created_at: str = field(default_factory=now_iso)
    updated_at: str = field(default_factory=now_iso)
    invoices: list[LinkedInvoice] = field(default_factory=list)
    quotation_lines: list[QuotationLine] = field(default_factory=list)
    issue_batches: list[IssueBatch] = field(default_factory=list)
    profit_settings: ProfitSettings = field(default_factory=ProfitSettings)

    def touch(self) -> None:
        self.updated_at = now_iso()

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "name": self.name,
            "customer": self.customer,
            "remark": self.remark,
            "enable_external_invoice": self.enable_external_invoice,
            "created_at": self.created_at,
            "updated_at": self.updated_at,
            "invoices": [x.to_dict() for x in self.invoices],
            "quotation_lines": [x.to_dict() for x in self.quotation_lines],
            "issue_batches": [x.to_dict() for x in self.issue_batches],
            "profit_settings": self.profit_settings.to_dict(),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "Project":
        return cls(
            id=str(data.get("id") or new_id("prj_")),
            name=str(data.get("name") or ""),
            customer=str(data.get("customer") or ""),
            remark=str(data.get("remark") or ""),
            enable_external_invoice=bool(data.get("enable_external_invoice", True)),
            created_at=str(data.get("created_at") or now_iso()),
            updated_at=str(data.get("updated_at") or now_iso()),
            invoices=[LinkedInvoice.from_dict(x) for x in (data.get("invoices") or [])],
            quotation_lines=[QuotationLine.from_dict(x) for x in (data.get("quotation_lines") or [])],
            issue_batches=[IssueBatch.from_dict(x) for x in (data.get("issue_batches") or [])],
            profit_settings=ProfitSettings.from_dict(data.get("profit_settings")),
        )


def _f(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    try:
        return float(str(value).replace(",", "").replace("¥", "").replace("￥", "").strip())
    except ValueError:
        return 0.0
