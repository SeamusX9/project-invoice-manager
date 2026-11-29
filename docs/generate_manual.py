# -*- coding: utf-8 -*-
"""截取项目进销项各功能页，并生成 PDF 操作说明书。"""
from __future__ import annotations

import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
APP = ROOT / "app"
DOCS = ROOT / "docs"
SHOTS = DOCS / "screenshots"
PDF_PATH = DOCS / "项目进销项发票管理_操作说明书.pdf"

if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from PIL import Image, ImageGrab  # noqa: E402
from fpdf import FPDF  # noqa: E402

from project.models import (  # noqa: E402
    InvoiceLineSnap,
    IssueBatch,
    IssueLine,
    LinkedInvoice,
    ProfitSettings,
    Project,
    QuotationLine,
    now_iso,
)
from project.store import ProjectStore, data_dir  # noqa: E402


def seed_demo_project() -> Project:
    prj = Project(
        id="prj_demo_manual",
        name="示范项目-智慧机房改造",
        customer="示例科技有限公司",
        remark="说明书截图用示例数据",
        enable_external_invoice=True,
        profit_settings=ProfitSettings(
            enabled=True,
            warn_negative=True,
            warn_high=True,
            high_profit_rate=0.5,
        ),
    )
    prj.invoices = [
        LinkedInvoice(
            category="cost",
            file_name="进项成本_服务器.pdf",
            invoice_number="25312000000000001234",
            issue_date="2026-01-08",
            invoice_type="电子发票（增值税专用发票）",
            buyer_name="本公司",
            seller_name="华北设备供应有限公司",
            amount=20000,
            tax=2600,
            total=22600,
            items=[
                InvoiceLineSnap(
                    row_no=1, name="机架式服务器", spec="R740", unit="台",
                    qty=4, price=5000, amount=20000, tax_rate="13%", tax=2600,
                ),
            ],
        ),
        LinkedInvoice(
            category="cost",
            file_name="进项成本_交换机.pdf",
            invoice_number="25312000000000005678",
            issue_date="2026-01-12",
            buyer_name="本公司",
            seller_name="南方网络设备有限公司",
            amount=8000,
            tax=1040,
            total=9040,
            items=[
                InvoiceLineSnap(
                    row_no=1, name="核心交换机", spec="S5720", unit="台",
                    qty=2, price=4000, amount=8000, tax_rate="13%", tax=1040,
                ),
            ],
        ),
        LinkedInvoice(
            category="expense",
            file_name="费用_运输.pdf",
            invoice_number="25312000000000009999",
            issue_date="2026-01-15",
            buyer_name="本公司",
            seller_name="快捷物流有限公司",
            amount=500,
            tax=30,
            total=530,
            items=[
                InvoiceLineSnap(
                    row_no=1, name="运输服务", spec="", unit="次",
                    qty=1, price=500, amount=500, tax_rate="6%", tax=30,
                ),
            ],
        ),
        LinkedInvoice(
            category="sales",
            file_name="销项_已开.pdf",
            invoice_number="25442000000000001111",
            issue_date="2026-02-01",
            buyer_name="示例科技有限公司",
            seller_name="本公司",
            amount=9000,
            tax=1170,
            total=10170,
            items=[
                InvoiceLineSnap(
                    row_no=1, name="机架式服务器", spec="R740", unit="台",
                    qty=1, price=9000, amount=9000, tax_rate="13%", tax=1170,
                ),
            ],
        ),
    ]
    prj.quotation_lines = [
        QuotationLine(name="机架式服务器", spec="R740", unit="台", qty=3, price=9000, amount=27000),
        QuotationLine(name="核心交换机", spec="S5720", unit="台", qty=2, price=6500, amount=13000),
        QuotationLine(name="维保服务", spec="SVC-1Y", unit="年", qty=1, price=3000, amount=3000, remark="报价有、进项暂无"),
    ]
    prj.issue_batches = [
        IssueBatch(
            id="iss_demo_001",
            created_at=now_iso(),
            customer_name="示例科技有限公司",
            remark="首批开票",
            lines=[
                IssueLine(
                    pool_key="SPEC:R740",
                    name="机架式服务器",
                    spec="R740",
                    unit="台",
                    qty=1,
                    cost_price=5000,
                    sale_price=9000,
                    amount=9000,
                    tax_rate="13%",
                    matched_quote=True,
                )
            ],
        )
    ]
    store = ProjectStore(data_dir() / "projects.json")
    store.projects[prj.id] = prj
    store.save()
    return prj


def _bring_to_front(widget) -> None:
    try:
        widget.attributes("-topmost", True)
        widget.lift()
        widget.focus_force()
        widget.update()
        time.sleep(0.2)
        widget.attributes("-topmost", False)
    except Exception:
        pass
    try:
        import ctypes

        hwnd = int(widget.winfo_id())
        # 向上找到顶层窗口
        user32 = ctypes.windll.user32
        GA_ROOT = 2
        root = user32.GetAncestor(hwnd, GA_ROOT) or hwnd
        user32.ShowWindow(root, 9)  # SW_RESTORE
        user32.SetForegroundWindow(root)
    except Exception:
        pass


def grab_window(widget, path: Path) -> Path:
    _bring_to_front(widget)
    widget.update_idletasks()
    widget.update()
    time.sleep(0.5)
    x = widget.winfo_rootx()
    y = widget.winfo_rooty()
    w = widget.winfo_width()
    h = widget.winfo_height()
    bbox = (x, y, x + max(w, 100), y + max(h, 100))
    img = ImageGrab.grab(bbox=bbox)
    path.parent.mkdir(parents=True, exist_ok=True)
    img.save(path)
    return path


def capture_screens() -> dict[str, Path]:
    from project.ui import ProjectApp

    if SHOTS.exists():
        for old in SHOTS.glob("*.png"):
            old.unlink(missing_ok=True)
    SHOTS.mkdir(parents=True, exist_ok=True)
    seed_demo_project()

    app = ProjectApp()
    app.geometry("1360x860+40+40")
    app.update()
    time.sleep(0.8)
    _bring_to_front(app)

    ids = getattr(app, "_prj_ids", [])
    if "prj_demo_manual" in ids:
        idx = ids.index("prj_demo_manual")
        app.prj_list.selection_clear(0, "end")
        app.prj_list.selection_set(idx)
        app.prj_list.activate(idx)
        app.current_id = "prj_demo_manual"
        app._reload_detail()
        app.update()
        time.sleep(0.4)

    shots: dict[str, Path] = {}

    def shot(name: str, tab: str) -> None:
        try:
            app.tabs.set(tab)
        except Exception:
            pass
        app.update()
        time.sleep(0.4)
        _bring_to_front(app)
        path = SHOTS / f"{name}.png"
        grab_window(app, path)
        shots[name] = path

    shot("01_overview", "项目发票")

    try:
        for child in app.tab_inv.winfo_children():
            if child.__class__.__name__ == "CTkTabview":
                for sub_name, file_name in (
                    ("发票列表", "02_invoice_list"),
                    ("商品明细", "03_invoice_items"),
                    ("开票方汇总", "04_invoice_sellers"),
                ):
                    child.set(sub_name)
                    app.tabs.set("项目发票")
                    app.update()
                    time.sleep(0.35)
                    _bring_to_front(app)
                    path = SHOTS / f"{file_name}.png"
                    grab_window(app, path)
                    shots[file_name] = path
                break
    except Exception as e:
        print("invoice subtabs:", e)
        shots.setdefault("02_invoice_list", shots["01_overview"])

    shot("05_quotation", "报价清单")
    shot("06_issue", "开票编制")
    shot("07_batches", "已开批次")
    shot("08_profit", "利润预警")

    app.destroy()
    return shots


class ManualPDF(FPDF):
    def __init__(self) -> None:
        super().__init__(format="A4")
        self.set_auto_page_break(auto=True, margin=18)
        font = Path(r"C:\Windows\Fonts\simhei.ttf")
        self.add_font("CN", "", str(font))
        self.add_font("CN", "B", str(font))
        self.set_font("CN", size=11)

    def _reset_x(self) -> None:
        self.set_x(self.l_margin)

    def header(self) -> None:
        if self.page_no() <= 1:
            return
        self.set_font("CN", size=9)
        self.set_text_color(100, 116, 139)
        self.cell(0, 8, "项目进销项发票管理 - 操作说明书", align="L", new_x="LMARGIN", new_y="NEXT")
        self.ln(2)

    def footer(self) -> None:
        if self.page_no() <= 1:
            return
        self.set_y(-14)
        self.set_font("CN", size=9)
        self.set_text_color(148, 163, 184)
        self.cell(0, 8, f"第 {self.page_no()} 页", align="C")

    def h1(self, text: str, *, track: bool = True) -> None:
        self._reset_x()
        if track:
            self.start_section(text, level=0)
        self.set_font("CN", "B", 16)
        self.set_text_color(30, 41, 59)
        self.multi_cell(0, 10, text, new_x="LMARGIN", new_y="NEXT")
        self.ln(2)

    def h2(self, text: str) -> None:
        self._reset_x()
        self.set_font("CN", "B", 13)
        self.set_text_color(45, 55, 72)
        self.multi_cell(0, 9, text, new_x="LMARGIN", new_y="NEXT")
        self.ln(1)

    def body(self, text: str) -> None:
        self._reset_x()
        self.set_font("CN", size=11)
        self.set_text_color(51, 65, 85)
        self.multi_cell(0, 7, text, new_x="LMARGIN", new_y="NEXT")
        self.ln(2)

    def bullet(self, text: str) -> None:
        self._reset_x()
        self.set_font("CN", size=11)
        self.set_text_color(51, 65, 85)
        self.multi_cell(0, 7, f"- {text}", new_x="LMARGIN", new_y="NEXT")

    def center_line(self, text: str, size: int = 12, bold: bool = False) -> None:
        self._reset_x()
        self.set_font("CN", "B" if bold else "", size)
        self.multi_cell(0, 8 if size < 18 else 12, text, align="C", new_x="LMARGIN", new_y="NEXT")

    def add_shot(self, path: Path | None, caption: str) -> None:
        """图片在上、说明在下居中；图片+说明同一页不拆开。"""
        if not path or not path.exists():
            self.body(f"（截图缺失：{caption}）")
            return

        max_w = self.w - self.l_margin - self.r_margin
        with Image.open(path) as im:
            iw, ih = im.size
        img_h = max_w * ih / iw if iw else 80
        caption_h = 10
        gap = 3
        need = img_h + caption_h + gap + 4
        bottom = self.h - self.b_margin
        if self.get_y() + need > bottom:
            self.add_page()

        # 若单页仍放不下，等比缩小图片
        avail = bottom - self.get_y() - caption_h - gap - 2
        draw_w = max_w
        if img_h > avail > 40:
            draw_w = max_w * (avail / img_h)
            img_h = avail

        x = self.l_margin + (max_w - draw_w) / 2
        self.image(str(path), x=x, w=draw_w)
        self.ln(gap)
        self._reset_x()
        self.set_font("CN", size=10)
        self.set_text_color(71, 85, 105)
        self.multi_cell(0, 6, caption, align="C", new_x="LMARGIN", new_y="NEXT")
        self.ln(4)


def _write_cover(pdf: ManualPDF) -> None:
    pdf.add_page()
    pdf.ln(40)
    pdf.set_text_color(30, 41, 59)
    pdf.center_line("项目进销项发票管理", size=22, bold=True)
    pdf.ln(4)
    pdf.center_line("操作说明书", size=16, bold=True)
    pdf.ln(10)
    pdf.set_text_color(100, 116, 139)
    pdf.center_line("面向项目成本管理的进销项发票工具", size=13)
    pdf.ln(6)
    pdf.center_line("本地单机运行  |  项目数据保存在程序目录 data 文件夹", size=11)
    pdf.ln(20)
    pdf.set_text_color(51, 65, 85)
    pdf.center_line("本说明书依据当前软件界面整理，配合功能页截图说明日常操作。", size=11)


def _write_toc(pdf: ManualPDF, section_pages: list[tuple[str, int]]) -> None:
    pdf.add_page()
    pdf.set_y(28)
    pdf.set_font("CN", "B", 16)
    pdf.set_text_color(30, 41, 59)
    pdf.cell(0, 12, "目录", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)
    usable = pdf.w - pdf.l_margin - pdf.r_margin
    for title, page in section_pages:
        pdf.set_x(pdf.l_margin)
        pdf.set_font("CN", size=12)
        pdf.set_text_color(30, 41, 59)
        pdf.cell(usable - 18, 9, title, align="L")
        pdf.cell(18, 9, str(page), align="R", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(2)


def _write_body(pdf: ManualPDF, shots: dict[str, Path], on_h1) -> None:
    pdf.add_page()
    on_h1("一、软件概述")
    pdf.body(
        "本软件主要面向项目成本管理场景：以「项目」为单位归集进项成本、费用与销项发票，"
        "掌握项目真实成本构成与可开票资源，并据此编制对外开票内容，避免超量开票、失控利润。"
    )
    pdf.body("软件提供两类相关能力，相互配合使用：")
    pdf.body("（1）PDF 电子发票解析：识别票面与明细，作为项目成本归集的数据来源。")
    pdf.body(
        "（2）项目进销项管理：按项目挂载发票、统计成本与开票方，导入报价匹配售价，"
        "编制并导出开票内容，确认后扣减可开数量，并可设置利润预警。"
    )
    pdf.h2("1.1 主要功能")
    for line in [
        "以项目为中心管理成本发票：创建 / 编辑 / 删除项目，数据本地持久化。",
        "项目内分别挂载进项成本、费用、销项发票（拖入或添加 PDF 自动解析）。",
        "统计展示分类合计、商品明细、开票方汇总，便于项目成本核对。",
        "按进项成本自动形成可开库存（型号 / 数量），支撑对外开票编制。",
        "导入 Excel 报价清单，按规格型号匹配销售单价；未匹配高亮，可手工改价。",
        "勾选开票、改数量与金额；禁止超过进项可开数量；确认后自动扣减。",
        "可选利润预警：负利润、过高利润（相对成本毛利率阈值可配置）。",
        "开票内容导出 Excel；项目发票 Excel / 项目 JSON 备份与迁移。",
    ]:
        pdf.bullet(line)

    pdf.h2("1.2 界面总览")
    pdf.body(
        "左侧为项目列表；右侧为当前项目详情，功能页包括："
        "项目发票、报价清单、开票编制、已开批次、利润预警。"
    )
    pdf.add_shot(shots.get("01_overview"), "图1  主界面总览（项目发票页）")

    pdf.add_page()
    on_h1("二、项目管理")
    pdf.h2("2.1 新建 / 编辑 / 删除")
    pdf.bullet("点击左上角「+」新建项目，填写项目名称、客户、备注，并勾选是否「启用对外开票」。")
    pdf.bullet("选中项目后点「编辑」可修改基本信息；「删除」将移除项目及其挂载发票与开票记录（不可恢复）。")
    pdf.bullet("「导入JSON」可从备份恢复项目；「导出项目JSON」位于项目发票页工具栏。")
    pdf.h2("2.2 数据保存位置")
    pdf.body("项目数据保存在程序所在目录的 data/projects.json。请定期备份该文件及 data 文件夹。")

    on_h1("三、项目发票")
    pdf.body(
        "本页是项目成本归集的核心页面。选择发票分类（进项成本 / 费用发票 / 销项发票）后，"
        "拖入 PDF 或点「添加PDF」。进项成本明细进入可开库存池；费用与销项用于归集与统计。"
        "顶部统计卡片显示各类张数与价税合计。"
    )
    pdf.h2("3.1 发票列表")
    pdf.body("展示每张发票的分类、号码、日期、开票方、购买方、金额与状态。")
    pdf.add_shot(shots.get("02_invoice_list") or shots.get("01_overview"), "图2  项目发票 - 发票列表与统计")
    pdf.h2("3.2 商品明细")
    pdf.body("展开全部挂载发票的税目行，含开票方、规格型号、数量、单价、金额等，便于核对项目成本明细。")
    pdf.add_shot(shots.get("03_invoice_items"), "图3  项目发票 - 商品明细")
    pdf.h2("3.3 开票方汇总")
    pdf.body("按开票方（销售方）汇总发票张数、明细行数与金额，便于核对供应商进项成本。")
    pdf.add_shot(shots.get("04_invoice_sellers"), "图4  项目发票 - 开票方汇总")
    pdf.h2("3.4 导出")
    pdf.bullet("导出项目发票 Excel：含统计汇总、开票方汇总、发票汇总、商品明细。")
    pdf.bullet("导出项目 JSON：含完整项目数据及统计信息，用于备份与迁移。")

    pdf.add_page()
    on_h1("四、报价清单")
    pdf.body(
        "点击「导入报价Excel」选择报价 / 销项清单。程序自动识别常见列名："
        "规格型号 / 型号、项目名称、数量、单价、金额、单位、备注。"
        "导入后用于开票编制页的销售单价匹配；「清空报价」可删除当前项目报价行。"
    )
    pdf.add_shot(shots.get("05_quotation"), "图5  报价清单页")

    on_h1("五、开票编制")
    pdf.body(
        "系统根据进项成本自动生成可开明细，并结合报价单按型号匹配销售单价，"
        "保证开票范围不超出项目已归集的成本资源。"
        "颜色提示：黄色未匹配报价；橙色无进项库存；粉 / 红色系为利润预警。"
    )
    pdf.bullet("单击「勾选」列切换选中；可在底部修改开票数量与销售单价后点「应用」。")
    pdf.bullet("开票数量不得超过可开数量，否则禁止确认。")
    pdf.bullet("「导出勾选Excel」导出当前编制内容；「确认开票(扣减)」写入已开批次并扣减可开数量。")
    pdf.add_shot(shots.get("06_issue"), "图6  开票编制页")

    pdf.add_page()
    on_h1("六、已开批次")
    pdf.body("展示历史确认开票批次。可导出选中批次 Excel，或「撤销选中批次」以恢复对应可开数量。")
    pdf.add_shot(shots.get("07_batches"), "图7  已开批次页")

    on_h1("七、利润预警")
    pdf.body(
        "启用后，开票编制与确认时按规则提示："
        "负利润（销售单价低于成本）；过高利润（(销售单价-成本单价)/成本单价 >= 设定百分比）。"
        "阈值请按百分比填写，例如 50 表示 50%。修改后需点「保存设置」。"
    )
    pdf.add_shot(shots.get("08_profit"), "图8  利润预警设置页")

    pdf.add_page()
    on_h1("八、注意事项")
    pdf.bullet("软件本地运行，发票文件不会上传网络。")
    pdf.bullet("请先创建并选中项目，再拖入发票或导入报价。")
    pdf.bullet("仅「进项成本」计入可开库存；费用发票不参与对外开票数量池。")
    pdf.bullet("确认开票后数量即扣减；误操作可用已开批次中的撤销恢复。")
    pdf.bullet("请定期备份程序目录下的 data 文件夹，避免项目成本数据丢失。")


def build_pdf(shots: dict[str, Path]) -> Path:
    # 预演一遍，确定各章页码（与正式排版一致：封面 + 目录 + 正文）
    dry = ManualPDF()
    section_pages: list[tuple[str, int]] = []

    def dry_h1(text: str) -> None:
        section_pages.append((text, dry.page_no()))
        dry.h1(text, track=False)

    _write_cover(dry)
    dry.add_page()  # 目录占位
    _write_body(dry, shots, dry_h1)

    # 正式生成
    pdf = ManualPDF()
    _write_cover(pdf)
    _write_toc(pdf, section_pages)
    _write_body(pdf, shots, lambda t: pdf.h1(t, track=False))

    PDF_PATH.parent.mkdir(parents=True, exist_ok=True)
    pdf.output(str(PDF_PATH))
    return PDF_PATH


def load_existing_shots() -> dict[str, Path] | None:
    names = [
        "01_overview",
        "02_invoice_list",
        "03_invoice_items",
        "04_invoice_sellers",
        "05_quotation",
        "06_issue",
        "07_batches",
        "08_profit",
    ]
    shots = {n: SHOTS / f"{n}.png" for n in names}
    if all(p.exists() and p.stat().st_size > 1000 for p in shots.values()):
        return shots
    return None


def main() -> None:
    reuse = "--reuse-shots" in sys.argv
    shots = load_existing_shots() if reuse else None
    if shots is None:
        print("capturing screenshots (fresh)...")
        shots = capture_screens()
    else:
        print("reusing existing screenshots")
    print("shots:", {k: v.name for k, v in shots.items()})
    print("building pdf...")
    out = build_pdf(shots)
    # 同步到 dist
    dist_pdf = ROOT / "dist" / PDF_PATH.name
    if (ROOT / "dist").exists():
        dist_pdf.write_bytes(out.read_bytes())
        print("copied:", dist_pdf)
    print("PDF:", out)


if __name__ == "__main__":
    main()
