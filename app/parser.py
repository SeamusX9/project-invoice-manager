# -*- coding: utf-8 -*-
"""中国增值税电子发票 / 全电发票 PDF 解析。"""
from __future__ import annotations

import re
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any

import fitz

TAX_ID_RE = re.compile(r"^[0-9A-HJ-NP-RT-UW-Y]{15,20}$", re.I)
INVOICE_NO_RE = re.compile(r"^\d{8,20}$")
MONEY_RE = re.compile(r"^[¥￥]?\s*-?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^[¥￥]?\s*-?\d+(?:\.\d+)?$")
RATE_RE = re.compile(r"^(\d+(?:\.\d+)?%|免税|不征税|\*\*\*|零税率)$")
DATE_CN_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")
DATE_ISO_RE = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})")

SKIP_ITEM_LABELS = {
    "项目名称", "规格型号", "单位", "数量", "单价", "金额", "税额",
    "税率/征收率", "税率", "征收率", "单", "位", "数", "量", "金", "额", "税",
    "合", "计", "货物或应税劳务、服务名称", "货物或应税劳务名称",
}


@dataclass
class Word:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str
    page: int = 0

    @property
    def xc(self) -> float:
        return (self.x0 + self.x1) / 2

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2


@dataclass
class InvoiceItem:
    row_no: int = 0
    name: str = ""
    spec: str = ""
    unit: str = ""
    qty: str = ""
    price: str = ""
    amount: str = ""
    tax_rate: str = ""
    tax: str = ""


@dataclass
class Invoice:
    file_name: str = ""
    file_path: str = ""
    invoice_type: str = ""
    invoice_code: str = ""
    invoice_number: str = ""
    issue_date: str = ""
    check_code: str = ""
    machine_no: str = ""
    buyer_name: str = ""
    buyer_tax_id: str = ""
    seller_name: str = ""
    seller_tax_id: str = ""
    amount: str = ""
    tax: str = ""
    total: str = ""
    total_cn: str = ""
    payee: str = ""
    reviewer: str = ""
    issuer: str = ""
    remark: str = ""
    buyer_bank: str = ""
    buyer_account: str = ""
    buyer_address: str = ""
    buyer_phone: str = ""
    seller_bank: str = ""
    seller_account: str = ""
    seller_address: str = ""
    seller_phone: str = ""
    download_count: str = ""
    items: list[InvoiceItem] = field(default_factory=list)
    error: str = ""

    def to_summary_dict(self) -> dict[str, Any]:
        d = asdict(self)
        d.pop("items", None)
        d.pop("error", None)
        d["明细行数"] = len(self.items)
        return d


def parse_money(text: str) -> str:
    if not text:
        return ""
    s = str(text).replace("¥", "").replace("￥", "").replace(",", "").replace(" ", "").strip()
    if not s:
        return ""
    try:
        return f"{float(s):.2f}"
    except ValueError:
        return text.strip()


def parse_date(text: str) -> str:
    if not text:
        return ""
    t = text.strip()
    m = DATE_CN_RE.search(t)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = DATE_ISO_RE.search(t)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return t


def _join(parts: list[str]) -> str:
    return "".join(p.strip() for p in parts if p and p.strip())


def _extract_words(page: fitz.Page, page_index: int) -> list[Word]:
    words: list[Word] = []
    for w in page.get_text("words"):
        text = (w[4] or "").strip()
        if not text:
            continue
        words.append(Word(float(w[0]), float(w[1]), float(w[2]), float(w[3]), text, page_index))
    return words


def _find_labels(words: list[Word], *labels: str) -> list[Word]:
    wanted = set(labels)
    hits: list[Word] = []
    for w in words:
        raw = w.text.replace(" ", "")
        if raw in wanted or raw.rstrip("：:") in {x.rstrip("：:") for x in wanted}:
            hits.append(w)
    return hits


def _right_of(label: Word, words: list[Word], *, ytol: float = 8, xmax: float | None = None,
              xmin_slop: float = 10) -> str:
    parts: list[Word] = []
    for w in words:
        if w.page != label.page:
            continue
        if abs(w.y0 - label.y0) > ytol and abs(w.yc - label.yc) > ytol:
            continue
        if w.x0 < label.x1 - xmin_slop:
            continue
        if xmax is not None and w.xc >= xmax:
            continue
        if w is label:
            continue
        if w.text.rstrip("：:") in {"发票号码", "开票日期", "发票代码", "校验码", "名称", "开票人"}:
            continue
        parts.append(w)
    parts.sort(key=lambda x: x.x0)
    return _join(t.text for t in parts)


def _full_text(words: list[Word]) -> str:
    return "\n".join(w.text for w in words)


def _regex_field(text: str, *patterns: str) -> str:
    for p in patterns:
        m = re.search(p, text, re.S)
        if m:
            return m.group(1).strip()
    return ""


def _col_of(w: Word) -> str:
    x = w.xc
    if x < 115:
        return "name"
    if x < 185:
        return "spec"
    if x < 248:
        return "unit"
    if x < 296:
        return "qty"
    if x < 385:
        return "price"
    if x < 446:
        return "amount"
    if x < 528 or "%" in w.text:
        return "tax_rate"
    return "tax"


def _item_starts(region: list[Word]) -> list[float]:
    """优先按税收分类简称「*类别*名称」切分明细；否则按税率所在行切分。"""
    starts: list[float] = []
    for w in region:
        if _col_of(w) != "name":
            continue
        if w.text.startswith("*"):
            starts.append(w.y0)
    merged: list[float] = []
    for y in sorted(starts):
        if not merged or y - merged[-1] > 10:
            merged.append(y)
    if merged:
        return merged
    numeric: list[float] = []
    for w in region:
        if RATE_RE.match(w.text.replace(" ", "")) and _col_of(w) in {"tax_rate", "tax"}:
            numeric.append(w.y0)
    for y in sorted(numeric):
        if not merged or y - merged[-1] > 10:
            merged.append(y)
    return merged


def _parse_item_chunk(chunk: list[Word], row_no: int) -> InvoiceItem:
    buckets: dict[str, list[str]] = {k: [] for k in
                                     ("name", "spec", "unit", "qty", "price", "amount", "tax_rate", "tax")}
    for w in sorted(chunk, key=lambda x: (x.y0, x.x0)):
        if w.text.startswith("¥") or w.text.startswith("￥"):
            continue
        col = _col_of(w)
        if col == "tax_rate" and not RATE_RE.match(w.text.replace(" ", "")):
            # 误分到税率列的其它文字
            if MONEY_RE.match(w.text):
                col = "tax" if w.xc > 500 else "amount"
            else:
                continue
        buckets[col].append(w.text)

    def pick_num(values: list[str]) -> str:
        for v in values:
            if MONEY_RE.match(v) or re.match(r"^-?\d+(?:\.\d+)?$", v):
                return v
        return values[-1] if values else ""

    unit = ""
    for v in buckets["unit"]:
        if not MONEY_RE.match(v) and not RATE_RE.match(v) and v not in SKIP_ITEM_LABELS:
            unit = v
            break
    return InvoiceItem(
        row_no=row_no,
        name=_join(buckets["name"]),
        spec=_join(buckets["spec"]),
        unit=unit,
        qty=pick_num(buckets["qty"]),
        price=pick_num(buckets["price"]),
        amount=parse_money(pick_num(buckets["amount"])),
        tax_rate=next((v for v in buckets["tax_rate"] if RATE_RE.match(v.replace(" ", ""))), ""),
        tax=parse_money(pick_num(buckets["tax"])),
    )


def _parse_items(words: list[Word], header_y: float, total_y: float) -> list[InvoiceItem]:
    region = [
        w for w in words
        if header_y + 5 < w.y0 < total_y - 2
        and w.text not in SKIP_ITEM_LABELS
        and not w.text.startswith("¥")
        and not w.text.startswith("￥")
        and w.xc < 590
    ]
    starts = _item_starts(region)
    if not starts:
        return []
    items: list[InvoiceItem] = []
    for i, y0 in enumerate(starts):
        y1 = starts[i + 1] if i + 1 < len(starts) else total_y
        chunk = [w for w in region if y0 - 2 <= w.y0 < y1 - 0.5]
        item = _parse_item_chunk(chunk, i + 1)
        if item.name or item.amount:
            items.append(item)
    return items


def _parse_remark_kv(remark: str, inv: Invoice) -> None:
    if not remark:
        return
    text = remark.replace("；", ";")
    # 银行账号 紧跟在 开户银行 之后，用最近一次银行字段决定归属
    last_bank_side = ""
    for seg in re.split(r"[;\n]+", text):
        seg = seg.strip().strip("；;、")
        if not seg:
            continue
        if ":" not in seg and "：" not in seg:
            continue
        key, val = re.split(r"[:：]", seg, maxsplit=1)
        key, val = key.strip(), val.strip().strip(";")
        if not val:
            continue
        if key in {"购方开户银行", "购买方开户银行"}:
            inv.buyer_bank = val
            last_bank_side = "buyer"
        elif key in {"销方开户银行", "销售方开户银行"}:
            inv.seller_bank = val
            last_bank_side = "seller"
        elif key in {"银行账号", "账号"}:
            if last_bank_side == "seller":
                inv.seller_account = val
            elif last_bank_side == "buyer":
                inv.buyer_account = val
            elif not inv.buyer_account:
                inv.buyer_account = val
            else:
                inv.seller_account = val
        elif key in {"销售方地址", "销方地址"}:
            inv.seller_address = val
        elif key in {"购买方地址", "购方地址"}:
            inv.buyer_address = val
        elif key in {"电话"}:
            if inv.seller_address and not inv.seller_phone:
                inv.seller_phone = val
            elif inv.buyer_address and not inv.buyer_phone:
                inv.buyer_phone = val
            elif not inv.seller_phone:
                inv.seller_phone = val
            else:
                inv.buyer_phone = val
        elif key in {"销售方电话", "销方电话"}:
            inv.seller_phone = val
        elif key in {"购买方电话", "购方电话"}:
            inv.buyer_phone = val
        elif key == "收款人":
            inv.payee = val
        elif key == "复核人":
            inv.reviewer = val


def _layout_parse(words: list[Word], page_width: float) -> Invoice:
    inv = Invoice()
    mid = page_width / 2
    text = _full_text(words)

    type_hits = [w for w in words if "发票" in w.text and w.y0 < 60 and len(w.text) >= 4]
    if type_hits:
        type_hits.sort(key=lambda w: w.y0)
        inv.invoice_type = type_hits[0].text

    for label in _find_labels(words, "发票号码：", "发票号码:"):
        inv.invoice_number = _right_of(label, words, ytol=6)
        break
    for label in _find_labels(words, "发票代码：", "发票代码:"):
        inv.invoice_code = _right_of(label, words, ytol=6)
        break
    for label in _find_labels(words, "开票日期：", "开票日期:"):
        inv.issue_date = parse_date(_right_of(label, words, ytol=8))
        break
    for label in _find_labels(words, "校验码：", "校验码:"):
        inv.check_code = _right_of(label, words, ytol=8)
        break
    for label in _find_labels(words, "机器编号：", "机器编号:"):
        inv.machine_no = _right_of(label, words, ytol=8)
        break
    for label in _find_labels(words, "开票人：", "开票人:"):
        inv.issuer = _right_of(label, words, ytol=6)
        break

    name_labels = _find_labels(words, "名称：", "名称:")
    for label in name_labels:
        value = _right_of(label, words, ytol=6, xmax=label.x0 + 250)
        if label.xc < mid:
            if not inv.buyer_name:
                inv.buyer_name = value
        else:
            if not inv.seller_name:
                inv.seller_name = value

    tax_ids = [w for w in words if TAX_ID_RE.match(w.text) and 80 < w.y0 < 200]
    for w in tax_ids:
        if w.xc < mid and not inv.buyer_tax_id:
            inv.buyer_tax_id = w.text
        elif w.xc >= mid and not inv.seller_tax_id:
            inv.seller_tax_id = w.text

    header_candidates = [w for w in words if w.text in {"项目名称", "货物或应税劳务、服务名称", "货物或应税劳务名称"}]
    header_y = min((w.y0 for w in header_candidates), default=140)

    heji = [w for w in words if w.text == "合" and w.xc < 130 and w.y0 > header_y]
    total_y = min((w.y0 for w in heji), default=0)
    if not total_y:
        yen = [w for w in words if w.text.startswith(("¥", "￥")) and w.y0 > header_y]
        total_y = min((w.y0 for w in yen), default=max((w.y0 for w in words), default=300))

    inv.items = _parse_items(words, header_y, total_y)

    yen_words = [w for w in words if w.text.startswith(("¥", "￥")) and w.y0 >= total_y - 4]
    yen_words.sort(key=lambda w: (w.y0, w.x0))
    # 合计行两个金额：金额、税额；下一行价税合计小写
    row1 = [w for w in yen_words if abs(w.y0 - yen_words[0].y0) < 8] if yen_words else []
    if len(row1) >= 1:
        inv.amount = parse_money(row1[0].text)
    if len(row1) >= 2:
        inv.tax = parse_money(row1[-1].text)
    rest = [w for w in yen_words if row1 and w.y0 - row1[0].y0 > 8]
    if rest:
        inv.total = parse_money(rest[0].text)
    elif inv.amount and inv.tax:
        try:
            inv.total = f"{float(inv.amount) + float(inv.tax):.2f}"
        except ValueError:
            pass

    cn_hits = [w for w in words if re.search(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿圆元整分角]", w.text)
               and "价税" not in w.text and w.y0 > total_y]
    if cn_hits:
        cn_hits.sort(key=lambda w: (w.y0, w.x0))
        y = cn_hits[0].y0
        inv.total_cn = _join(w.text for w in cn_hits if abs(w.y0 - y) < 8)

    issuer_y = min((w.y0 for w in _find_labels(words, "开票人：", "开票人:")), default=10**9)
    jshj_y = max((w.y0 for w in words if "价税合计" in w.text), default=total_y)
    remark_top = jshj_y + 10
    remark_parts: list[Word] = []
    for w in words:
        if not (remark_top < w.y0 < issuer_y - 4):
            continue
        if w.xc < 28 and w.text in {"备", "注"}:
            continue
        if "价税合计" in w.text or w.text in {"（小写）", "(小写)"}:
            continue
        if w.text.startswith(("¥", "￥")):
            continue
        remark_parts.append(w)
    remark_parts.sort(key=lambda w: (w.y0, w.x0))
    # 按行拼接
    lines: list[str] = []
    current_y = None
    buf: list[str] = []
    for w in remark_parts:
        if current_y is None or abs(w.y0 - current_y) < 7:
            buf.append(w.text)
            current_y = w.y0 if current_y is None else current_y
        else:
            lines.append("".join(buf))
            buf = [w.text]
            current_y = w.y0
    if buf:
        lines.append("".join(buf))
    inv.remark = "\n".join(x.strip() for x in lines if x.strip())
    _parse_remark_kv(inv.remark, inv)

    m = re.search(r"下载次数[:：]?\s*(\d+)", text)
    if m:
        inv.download_count = m.group(1)

    # 正则补缺
    if not inv.invoice_number:
        inv.invoice_number = _regex_field(text, r"发票号码[:：]\s*(\d{8,20})", r"\b(\d{20})\b")
    if not inv.invoice_code:
        inv.invoice_code = _regex_field(text, r"发票代码[:：]\s*(\d{10,12})")
    if not inv.issue_date:
        inv.issue_date = parse_date(_regex_field(text, r"开票日期[:：]\s*([0-9]{4}年[0-9]{1,2}月[0-9]{1,2}日)"))
    if not inv.check_code:
        inv.check_code = _regex_field(text, r"校验码[:：]\s*([\d\s]{5,24})")
    if not inv.issuer:
        inv.issuer = _regex_field(text, r"开票人[:：]\s*([^\s\n]+)")
    if not inv.payee:
        inv.payee = _regex_field(text, r"收款人[:：]\s*([^;\s；]+)")
    if not inv.reviewer:
        inv.reviewer = _regex_field(text, r"复核人[:：]\s*([^;\s；]+)")
    return inv


def parse_invoice_pdf(path: str | Path) -> Invoice:
    path = Path(path)
    inv = Invoice(file_name=path.name, file_path=str(path.resolve()))
    try:
        doc = fitz.open(path)
    except Exception as exc:
        inv.error = f"无法打开 PDF：{exc}"
        return inv
    try:
        if doc.is_encrypted and not doc.authenticate(""):
            inv.error = "PDF 已加密，无法读取"
            return inv
        all_words: list[Word] = []
        page_width = 595.0
        for i, page in enumerate(doc):
            page_width = float(page.rect.width)
            all_words.extend(_extract_words(page, i))
        if len(all_words) < 8:
            inv.error = "未能提取文字（可能是扫描件图片发票）"
            return inv
        parsed = _layout_parse(all_words, page_width)
        parsed.file_name = inv.file_name
        parsed.file_path = inv.file_path
        if not parsed.invoice_number and not parsed.buyer_name and not parsed.total:
            parsed.error = "未能识别为增值税电子发票"
        return parsed
    except Exception as exc:
        inv.error = f"解析失败：{exc}"
        return inv
    finally:
        doc.close()
