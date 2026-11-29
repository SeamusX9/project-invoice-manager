# -*- coding: utf-8 -*-
"""项目进销项发票管理 — 独立窗口入口。"""
from __future__ import annotations

import sys
import threading
from pathlib import Path
from queue import Empty, Queue
from tkinter import filedialog, messagebox, ttk
import tkinter as tk

import customtkinter as ctk

from parser import parse_invoice_pdf
from project.excel_io import (
    export_issue_excel,
    export_project_invoices_excel,
    export_project_json,
    import_project_json,
    import_quotation_excel,
)
from project.logic import (
    build_invoice_stats,
    build_issue_rows,
    confirm_issue,
    invoice_from_parser,
    validate_issue_lines,
)
from project.models import (
    IssueLine,
    Project,
    ProfitSettings,
    high_profit_rate_to_percent,
    new_id,
    normalize_high_profit_rate,
    now_iso,
)
from project.store import ProjectStore, app_base_dir, data_dir

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # pragma: no cover
    DND_FILES = None
    TkinterDnD = None


def resource_path(*parts: str) -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        bundled = Path(sys._MEIPASS).joinpath(*parts)
        if bundled.exists():
            return bundled
    return app_base_dir().joinpath(*parts)


SEA_ICO = resource_path("sea.ico")

INK = "#1E293B"
MUTED = "#64748B"
BG = "#F4F6F8"
CARD = "#FFFFFF"
LINE = "#D5DCE3"
ACCENT = "#3D5A73"
ACCENT_SOFT = "#E8EEF3"
BTN_FG = "#2F4558"
BTN_HOVER = "#243646"
BTN_TEXT = "#FFFFFF"
BTN2_FG = "#FFFFFF"
BTN2_HOVER = "#EEF2F6"
BTN2_TEXT = "#1E293B"
BTN2_BORDER = "#C5CDD6"
FONT = "Microsoft YaHei UI"
WARN_YELLOW = "#B45309"
WARN_RED = "#B91C1C"


class DnDApp(ctk.CTk if TkinterDnD is None else type("CTkDnD", (ctk.CTk, TkinterDnD.DnDWrapper), {})):
    pass


class ProjectDialog(ctk.CTkToplevel):
    def __init__(self, master, title: str, project: Project | None = None):
        super().__init__(master)
        self.title(title)
        self.geometry("460x360")
        self.resizable(False, False)
        self.configure(fg_color=BG)
        self.result: Project | None = None
        self.transient(master)
        self.grab_set()

        prj = project or Project()
        pad = {"padx": 16, "pady": 6}
        ctk.CTkLabel(self, text="项目名称 *", text_color=INK, font=ctk.CTkFont(family=FONT, size=13)).pack(
            anchor="w", **pad
        )
        self.name_var = tk.StringVar(value=prj.name)
        ctk.CTkEntry(self, textvariable=self.name_var, height=32).pack(fill="x", padx=16)

        ctk.CTkLabel(self, text="客户名称", text_color=INK, font=ctk.CTkFont(family=FONT, size=13)).pack(
            anchor="w", **pad
        )
        self.customer_var = tk.StringVar(value=prj.customer)
        ctk.CTkEntry(self, textvariable=self.customer_var, height=32).pack(fill="x", padx=16)

        ctk.CTkLabel(self, text="备注", text_color=INK, font=ctk.CTkFont(family=FONT, size=13)).pack(
            anchor="w", **pad
        )
        self.remark = ctk.CTkTextbox(self, height=80)
        self.remark.pack(fill="x", padx=16)
        self.remark.insert("1.0", prj.remark)

        self.ext_var = tk.BooleanVar(value=prj.enable_external_invoice)
        ctk.CTkCheckBox(
            self, text="启用对外开票", variable=self.ext_var,
            text_color=INK, font=ctk.CTkFont(family=FONT, size=13),
        ).pack(anchor="w", padx=16, pady=10)

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.pack(fill="x", padx=16, pady=12)
        ctk.CTkButton(
            btns, text="取消", width=100, command=self.destroy,
            fg_color=BTN2_FG, hover_color=BTN2_HOVER, text_color=BTN2_TEXT,
            border_width=1, border_color=BTN2_BORDER,
        ).pack(side="right")
        ctk.CTkButton(
            btns, text="保存", width=100, command=lambda: self._ok(prj),
            fg_color=BTN_FG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
        ).pack(side="right", padx=(0, 8))

    def _ok(self, base: Project) -> None:
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("提示", "请填写项目名称", parent=self)
            return
        base.name = name
        base.customer = self.customer_var.get().strip()
        base.remark = self.remark.get("1.0", "end").strip()
        base.enable_external_invoice = bool(self.ext_var.get())
        if not base.id:
            base.id = new_id("prj_")
        if not base.created_at:
            base.created_at = now_iso()
        self.result = base
        self.destroy()


class ProjectApp(DnDApp):
    def __init__(self) -> None:
        super().__init__()
        if TkinterDnD is not None and not hasattr(self, "TkdndVersion"):
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                pass

        self.title("项目进销项发票管理")
        self.geometry("1360x860")
        self.minsize(1100, 700)
        self.configure(fg_color=BG)
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.store = ProjectStore()
        self.current_id: str | None = None
        self._drop_category = "cost"
        self._issue_rows: dict[str, dict] = {}  # iid -> editable fields
        self._result_q: Queue = Queue()
        self._busy = False

        self._set_icon()
        self._build_ui()
        self._style_tree()
        self._bind_dnd()
        self._refresh_project_list()

    def _set_icon(self) -> None:
        try:
            if SEA_ICO.exists():
                self.iconbitmap(str(SEA_ICO))
        except Exception:
            pass

    # ---------- UI ----------
    def _build_ui(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        head = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=44)
        head.grid(row=0, column=0, columnspan=2, sticky="ew")
        head.grid_propagate(False)
        ctk.CTkLabel(
            head, text="项目进销项发票管理",
            text_color=INK, font=ctk.CTkFont(family=FONT, size=16, weight="bold"),
        ).pack(side="left", padx=16, pady=8)

        # 左侧项目列表
        left = ctk.CTkFrame(self, fg_color=CARD, corner_radius=10, border_width=1, border_color=LINE, width=280)
        left.grid(row=1, column=0, sticky="nsew", padx=(14, 6), pady=10)
        left.grid_propagate(False)
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)

        lb = ctk.CTkFrame(left, fg_color="transparent")
        lb.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        ctk.CTkLabel(lb, text="项目列表", text_color=INK, font=ctk.CTkFont(family=FONT, size=13, weight="bold")).pack(
            side="left"
        )
        ctk.CTkButton(
            lb, text="+", width=32, height=28, command=self.create_project,
            fg_color=BTN_FG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
        ).pack(side="right")

        self.prj_list = tk.Listbox(
            left, font=(FONT, 11), activestyle="dotbox",
            selectbackground="#D7E1EA", selectforeground=INK,
            highlightthickness=0, bd=0, bg="white", fg=INK,
        )
        self.prj_list.grid(row=1, column=0, sticky="nsew", padx=10, pady=4)
        self.prj_list.bind("<<ListboxSelect>>", self._on_select_project)

        lbtns = ctk.CTkFrame(left, fg_color="transparent")
        lbtns.grid(row=2, column=0, sticky="ew", padx=10, pady=(4, 10))
        self._sec_btn(lbtns, "编辑", self.edit_project, 72).pack(side="left", padx=(0, 4))
        self._sec_btn(lbtns, "删除", self.delete_project, 72).pack(side="left", padx=4)
        self._sec_btn(lbtns, "导入JSON", self.import_project_file, 80).pack(side="right")

        # 右侧详情
        right = ctk.CTkFrame(self, fg_color=CARD, corner_radius=10, border_width=1, border_color=LINE)
        right.grid(row=1, column=1, sticky="nsew", padx=(6, 14), pady=10)
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        self.detail_title = ctk.CTkLabel(
            right, text="请选择或创建项目", text_color=INK,
            font=ctk.CTkFont(family=FONT, size=14, weight="bold"),
        )
        self.detail_title.grid(row=0, column=0, sticky="w", padx=12, pady=(10, 0))

        self.tabs = ctk.CTkTabview(
            right, fg_color=CARD, segmented_button_fg_color=ACCENT_SOFT,
            segmented_button_selected_color="#C5D2DE",
            segmented_button_selected_hover_color="#B7C6D4",
            segmented_button_unselected_color=ACCENT_SOFT,
            segmented_button_unselected_hover_color="#D7E1EA",
            text_color=INK,
            height=36,
        )
        self.tabs.grid(row=1, column=0, sticky="nsew", padx=8, pady=8)
        try:
            self.tabs._segmented_button.configure(
                height=40,
                font=ctk.CTkFont(family=FONT, size=15, weight="bold"),
            )
        except Exception:
            pass

        self.tab_inv = self.tabs.add("项目发票")
        self.tab_quote = self.tabs.add("报价清单")
        self.tab_issue = self.tabs.add("开票编制")
        self.tab_done = self.tabs.add("已开批次")
        self.tab_set = self.tabs.add("利润预警")

        self._build_invoice_tab()
        self._build_quote_tab()
        self._build_issue_tab()
        self._build_done_tab()
        self._build_settings_tab()

        foot = ctk.CTkFrame(self, fg_color="transparent")
        foot.grid(row=2, column=0, columnspan=2, sticky="ew", padx=16, pady=(0, 8))
        foot.grid_columnconfigure(0, weight=1)
        self.status_lbl = ctk.CTkLabel(
            foot, text=f"数据目录：{data_dir()}", text_color=MUTED,
            font=ctk.CTkFont(family=FONT, size=11),
        )
        self.status_lbl.grid(row=0, column=0, sticky="w")

    def _pri_btn(self, parent, text, cmd, width=100):
        return ctk.CTkButton(
            parent, text=text, command=cmd, width=width, height=30, corner_radius=6,
            fg_color=BTN_FG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
            font=ctk.CTkFont(family=FONT, size=12),
        )

    def _sec_btn(self, parent, text, cmd, width=100):
        return ctk.CTkButton(
            parent, text=text, command=cmd, width=width, height=30, corner_radius=6,
            fg_color=BTN2_FG, hover_color=BTN2_HOVER, text_color=BTN2_TEXT,
            border_width=1, border_color=BTN2_BORDER,
            font=ctk.CTkFont(family=FONT, size=12),
        )

    def _make_tree(self, parent, cols, selectmode="extended", *, row: int = 0) -> ttk.Treeview:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(row, weight=1)
        wrap = tk.Frame(parent, bg="white", highlightthickness=0)
        wrap.grid(row=row, column=0, sticky="nsew", padx=4, pady=4)
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(0, weight=1)
        names = [c[0] for c in cols]
        tree = ttk.Treeview(wrap, columns=names, show="headings", selectmode=selectmode)
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(wrap, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        for name, width in cols:
            tree.heading(name, text=name)
            tree.column(name, width=width, minwidth=40, anchor="w")
        tree.tag_configure("odd", background="#F7F8FA")
        tree.tag_configure("even", background="#FFFFFF")
        tree.tag_configure("unmatched", background="#FDE68A", foreground=WARN_YELLOW)
        tree.tag_configure("no_stock", background="#FED7AA", foreground=WARN_YELLOW)
        tree.tag_configure("negative", background="#FECACA", foreground=WARN_RED)
        tree.tag_configure("high", background="#FBCFE8", foreground=WARN_RED)
        tree.tag_configure("checked", background="#DBEAFE")
        return tree

    def _style_tree(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "Treeview", background="white", foreground=INK, fieldbackground="white",
            rowheight=28, font=(FONT, 10), borderwidth=0,
        )
        style.configure(
            "Treeview.Heading", background=ACCENT_SOFT, foreground=INK,
            font=(FONT, 10, "bold"), relief="flat",
        )
        style.map("Treeview", background=[("selected", "#D7E1EA")], foreground=[("selected", INK)])

    def _build_invoice_tab(self) -> None:
        tab = self.tab_inv
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(3, weight=1)

        tip = ctk.CTkFrame(tab, fg_color=ACCENT_SOFT, corner_radius=8, height=40)
        tip.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 4))
        tip.grid_propagate(False)
        self.drop_hint = ctk.CTkLabel(
            tip, text="拖入 PDF 到窗口：按下方分类挂到当前项目（进项成本进入可开库存）",
            text_color=INK, font=ctk.CTkFont(family=FONT, size=12),
        )
        self.drop_hint.pack(expand=True)

        # 统计卡片
        stats = ctk.CTkFrame(tab, fg_color="transparent")
        stats.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 4))
        for i in range(4):
            stats.grid_columnconfigure(i, weight=1)
        self.stat_cost = self._stat_card(stats, "进项成本")
        self.stat_expense = self._stat_card(stats, "费用发票")
        self.stat_sales = self._stat_card(stats, "销项发票")
        self.stat_all = self._stat_card(stats, "全部合计")
        self.stat_cost.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.stat_expense.grid(row=0, column=1, sticky="ew", padx=2)
        self.stat_sales.grid(row=0, column=2, sticky="ew", padx=2)
        self.stat_all.grid(row=0, column=3, sticky="ew", padx=(4, 0))

        bar = ctk.CTkFrame(tab, fg_color="transparent")
        bar.grid(row=2, column=0, sticky="ew", padx=4, pady=4)
        self.cat_var = tk.StringVar(value="cost")
        for text, val in (("进项成本", "cost"), ("费用发票", "expense"), ("销项发票", "sales")):
            ctk.CTkRadioButton(
                bar, text=text, variable=self.cat_var, value=val,
                text_color=INK, font=ctk.CTkFont(family=FONT, size=12),
                command=self._on_cat_change,
            ).pack(side="left", padx=(0, 12))
        self._pri_btn(bar, "添加PDF", self.add_pdfs, 90).pack(side="left", padx=(8, 4))
        self._sec_btn(bar, "移除选中", self.remove_invoices, 90).pack(side="left", padx=4)
        self._pri_btn(bar, "导出项目发票Excel", self.export_invoices_excel, 140).pack(side="right")
        self._sec_btn(bar, "导出项目JSON", self.export_project_file, 120).pack(side="right", padx=(0, 6))

        inner = ctk.CTkTabview(
            tab, fg_color=CARD, segmented_button_fg_color=ACCENT_SOFT,
            segmented_button_selected_color="#C5D2DE",
            segmented_button_selected_hover_color="#B7C6D4",
            segmented_button_unselected_color=ACCENT_SOFT,
            segmented_button_unselected_hover_color="#D7E1EA",
            text_color=INK,
        )
        inner.grid(row=3, column=0, sticky="nsew", padx=2, pady=(0, 2))
        try:
            inner._segmented_button.configure(
                height=34,
                font=ctk.CTkFont(family=FONT, size=13, weight="bold"),
            )
        except Exception:
            pass
        self.tab_inv_list = inner.add("发票列表")
        self.tab_inv_items = inner.add("商品明细")
        self.tab_inv_sellers = inner.add("开票方汇总")

        inv_cols = [
            ("分类", 80), ("文件名", 180), ("发票号码", 130), ("开票日期", 90),
            ("开票方", 160), ("购买方", 140), ("合计金额", 90), ("税额", 80),
            ("价税合计", 90), ("明细行", 55), ("状态", 90),
        ]
        self.tree_inv = self._make_tree(self.tab_inv_list, inv_cols, row=0)

        item_cols = [
            ("分类", 80), ("发票号码", 130), ("开票方", 150), ("项目名称", 180),
            ("规格型号", 140), ("单位", 45), ("数量", 70), ("单价", 90),
            ("金额", 90), ("税率", 70), ("税额", 80),
        ]
        self.tree_inv_items = self._make_tree(self.tab_inv_items, item_cols, row=0)

        seller_cols = [
            ("开票方", 260), ("涉及分类", 140), ("发票张数", 80),
            ("明细行数", 80), ("合计金额", 100), ("合计税额", 100), ("价税合计", 100),
        ]
        self.tree_inv_sellers = self._make_tree(self.tab_inv_sellers, seller_cols, row=0)

    def _stat_card(self, parent, title: str) -> ctk.CTkFrame:
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=8, border_width=1, border_color=LINE)
        card.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            card, text=title, text_color=MUTED, font=ctk.CTkFont(family=FONT, size=12),
        ).grid(row=0, column=0, sticky="w", padx=10, pady=(8, 0))
        val = ctk.CTkLabel(
            card, text="0 张  ·  ¥0.00", text_color=INK,
            font=ctk.CTkFont(family=FONT, size=14, weight="bold"),
        )
        val.grid(row=1, column=0, sticky="w", padx=10, pady=(2, 8))
        card.value_lbl = val  # type: ignore[attr-defined]
        return card

    def _set_stat_card(self, card: ctk.CTkFrame, count: int, total: float) -> None:
        card.value_lbl.configure(text=f"{count} 张  ·  ¥{total:,.2f}")  # type: ignore[attr-defined]

    def _build_quote_tab(self) -> None:
        tab = self.tab_quote
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(1, weight=1)
        bar = ctk.CTkFrame(tab, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", padx=4, pady=4)
        self._pri_btn(bar, "导入报价Excel", self.import_quotation, 120).pack(side="left")
        self._sec_btn(bar, "清空报价", self.clear_quotation, 90).pack(side="left", padx=6)
        ctk.CTkLabel(
            bar, text="列名支持：规格型号/型号、项目名称、数量、单价、金额",
            text_color=MUTED, font=ctk.CTkFont(family=FONT, size=11),
        ).pack(side="left", padx=8)
        cols = [
            ("项目名称", 220), ("规格型号", 180), ("单位", 50),
            ("数量", 80), ("单价", 100), ("金额", 100), ("备注", 160),
        ]
        self.tree_quote = self._make_tree(tab, cols, row=1)

    def _build_issue_tab(self) -> None:
        tab = self.tab_issue
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(2, weight=1)

        tip = ctk.CTkLabel(
            tab,
            text="由进项成本自动生成可开明细；勾选后可改数量/销售单价。黄色=报价未匹配，橙色=无库存，红色系=利润预警。",
            text_color=MUTED, font=ctk.CTkFont(family=FONT, size=11),
            wraplength=900, justify="left",
        )
        tip.grid(row=0, column=0, sticky="w", padx=8, pady=(4, 0))

        bar = ctk.CTkFrame(tab, fg_color="transparent")
        bar.grid(row=1, column=0, sticky="ew", padx=4, pady=4)
        self._pri_btn(bar, "刷新可开明细", self.refresh_issue_rows, 110).pack(side="left")
        self._sec_btn(bar, "全选有库存", self.select_available, 100).pack(side="left", padx=4)
        self._sec_btn(bar, "清除勾选", self.clear_checks, 90).pack(side="left", padx=4)
        self._pri_btn(bar, "确认开票(扣减)", self.confirm_issue_batch, 120).pack(side="right")
        self._sec_btn(bar, "导出勾选Excel", self.export_selected_issue, 120).pack(side="right", padx=(0, 6))

        cols = [
            ("勾选", 50), ("项目名称", 180), ("规格型号", 140), ("单位", 40),
            ("可开数量", 80), ("开票数量", 80), ("成本单价", 80), ("销售单价", 80),
            ("金额", 90), ("匹配", 50), ("提示", 90),
        ]
        self.tree_issue = self._make_tree(tab, cols, selectmode="browse", row=2)
        self.tree_issue.bind("<Button-1>", self._on_issue_click)
        self.tree_issue.bind("<Double-1>", self._on_issue_edit)

        edit = ctk.CTkFrame(tab, fg_color="transparent")
        edit.grid(row=3, column=0, sticky="ew", padx=8, pady=6)
        ctk.CTkLabel(edit, text="编辑选中行：", text_color=INK, font=ctk.CTkFont(family=FONT, size=12)).pack(
            side="left"
        )
        ctk.CTkLabel(edit, text="数量", text_color=MUTED).pack(side="left", padx=(8, 2))
        self.edit_qty = ctk.CTkEntry(edit, width=80, height=28)
        self.edit_qty.pack(side="left")
        ctk.CTkLabel(edit, text="销售单价", text_color=MUTED).pack(side="left", padx=(10, 2))
        self.edit_price = ctk.CTkEntry(edit, width=100, height=28)
        self.edit_price.pack(side="left")
        self._pri_btn(edit, "应用", self.apply_issue_edit, 70).pack(side="left", padx=8)

    def _build_done_tab(self) -> None:
        tab = self.tab_done
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(1, weight=1)
        bar = ctk.CTkFrame(tab, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", padx=4, pady=4)
        self._sec_btn(bar, "导出选中批次", self.export_selected_batch, 120).pack(side="left")
        self._sec_btn(bar, "撤销选中批次", self.revoke_batch, 120).pack(side="left", padx=6)
        cols = [
            ("批次ID", 120), ("开票时间", 140), ("客户", 160),
            ("行数", 50), ("数量合计", 80), ("金额合计", 100), ("备注", 200),
        ]
        self.tree_done = self._make_tree(tab, cols, selectmode="browse", row=1)

    def _build_settings_tab(self) -> None:
        tab = self.tab_set
        box = ctk.CTkFrame(tab, fg_color=ACCENT_SOFT, corner_radius=10)
        box.pack(fill="x", padx=12, pady=12)
        self.profit_enabled = tk.BooleanVar(value=False)
        self.warn_neg = tk.BooleanVar(value=True)
        self.warn_high = tk.BooleanVar(value=True)
        self.high_rate = tk.StringVar(value="50")

        ctk.CTkCheckBox(
            box, text="启用销项发票利润控制预警", variable=self.profit_enabled,
            text_color=INK, font=ctk.CTkFont(family=FONT, size=13),
        ).pack(anchor="w", padx=16, pady=(16, 8))
        ctk.CTkCheckBox(
            box, text="负利润报警（销售单价 < 成本单价）", variable=self.warn_neg,
            text_color=INK, font=ctk.CTkFont(family=FONT, size=12),
        ).pack(anchor="w", padx=16, pady=4)
        row = ctk.CTkFrame(box, fg_color="transparent")
        row.pack(anchor="w", padx=16, pady=4)
        ctk.CTkCheckBox(
            row, text="过高利润报警：(销售单价−成本单价)/成本单价 ≥", variable=self.warn_high,
            text_color=INK, font=ctk.CTkFont(family=FONT, size=12),
        ).pack(side="left")
        ctk.CTkEntry(row, textvariable=self.high_rate, width=60, height=28).pack(side="left", padx=6)
        ctk.CTkLabel(row, text="%（请填百分比，如 50 表示 50%）", text_color=MUTED).pack(side="left")
        self._pri_btn(box, "保存设置", self.save_profit_settings, 100).pack(anchor="w", padx=16, pady=16)

    # ---------- DnD / parse ----------
    def _bind_dnd(self) -> None:
        if DND_FILES is None:
            return
        try:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass

    def _on_cat_change(self) -> None:
        self._drop_category = self.cat_var.get()

    def _on_drop(self, event) -> None:
        paths = self._split_drop(event.data)
        self._ingest_pdfs(paths, self.cat_var.get())

    def _split_drop(self, data: str) -> list[str]:
        out: list[str] = []
        token = ""
        in_brace = False
        for ch in data:
            if ch == "{":
                in_brace = True
                token = ""
            elif ch == "}":
                in_brace = False
                if token:
                    out.append(token)
                token = ""
            elif ch == " " and not in_brace:
                if token:
                    out.append(token)
                    token = ""
            else:
                token += ch
        if token:
            out.append(token)
        return out

    def add_pdfs(self) -> None:
        if not self._require_project():
            return
        paths = filedialog.askopenfilenames(
            title="选择发票 PDF",
            filetypes=[("PDF", "*.pdf"), ("全部", "*.*")],
        )
        if paths:
            self._ingest_pdfs(list(paths), self.cat_var.get())

    def _ingest_pdfs(self, paths: list[str], category: str) -> None:
        prj = self._current()
        if not prj:
            messagebox.showinfo("提示", "请先选择项目")
            return
        pdfs: list[Path] = []
        for p in paths:
            path = Path(p)
            if path.is_dir():
                pdfs.extend(sorted(path.rglob("*.pdf")))
            elif path.suffix.lower() == ".pdf":
                pdfs.append(path)
        if not pdfs:
            return
        self._set_status(f"正在解析 {len(pdfs)} 个 PDF…")
        self._busy = True

        def worker():
            for i, pdf in enumerate(pdfs, 1):
                try:
                    inv = parse_invoice_pdf(pdf)
                except Exception as e:  # noqa: BLE001
                    from parser import Invoice
                    inv = Invoice(file_name=pdf.name, file_path=str(pdf.resolve()), error=str(e))
                self._result_q.put((category, inv, i, len(pdfs)))
            self._result_q.put(None)

        threading.Thread(target=worker, daemon=True).start()
        self.after(80, self._poll_parse)

    def _poll_parse(self) -> None:
        try:
            while True:
                item = self._result_q.get_nowait()
                if item is None:
                    self._busy = False
                    self.store.upsert(self._current())
                    self._reload_detail()
                    self._set_status("解析完成")
                    return
                category, inv, i, total = item
                prj = self._current()
                if not prj:
                    continue
                linked = invoice_from_parser(inv, category)
                # 同路径去重
                prj.invoices = [x for x in prj.invoices if x.file_path != linked.file_path]
                prj.invoices.append(linked)
                self._set_status(f"解析中 {i}/{total}：{linked.file_name}")
        except Empty:
            pass
        if self._busy:
            self.after(80, self._poll_parse)

    # ---------- project CRUD ----------
    def _current(self) -> Project | None:
        if not self.current_id:
            return None
        return self.store.get(self.current_id)

    def _require_project(self) -> Project | None:
        prj = self._current()
        if not prj:
            messagebox.showinfo("提示", "请先选择或创建项目")
        return prj

    def _refresh_project_list(self) -> None:
        self.prj_list.delete(0, tk.END)
        self._prj_ids = []
        for p in self.store.ordered():
            self.prj_list.insert(tk.END, f"{p.name}  ({p.customer or '无客户'})")
            self._prj_ids.append(p.id)
        if self.current_id and self.current_id in self._prj_ids:
            idx = self._prj_ids.index(self.current_id)
            self.prj_list.selection_set(idx)
            self.prj_list.see(idx)

    def _on_select_project(self, _event=None) -> None:
        sel = self.prj_list.curselection()
        if not sel:
            return
        self.current_id = self._prj_ids[sel[0]]
        self._reload_detail()

    def create_project(self) -> None:
        dlg = ProjectDialog(self, "新建项目")
        self.wait_window(dlg)
        if not dlg.result:
            return
        self.store.upsert(dlg.result)
        self.current_id = dlg.result.id
        self._refresh_project_list()
        self._reload_detail()

    def edit_project(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        dlg = ProjectDialog(self, "编辑项目", prj)
        self.wait_window(dlg)
        if not dlg.result:
            return
        self.store.upsert(dlg.result)
        self._refresh_project_list()
        self._reload_detail()

    def delete_project(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        if not messagebox.askyesno("确认", f"删除项目「{prj.name}」？此操作不可恢复。"):
            return
        self.store.delete(prj.id)
        self.current_id = None
        self._refresh_project_list()
        self.detail_title.configure(text="请选择或创建项目")
        for tree in (
            self.tree_inv, self.tree_inv_items, self.tree_inv_sellers,
            self.tree_quote, self.tree_issue, self.tree_done,
        ):
            tree.delete(*tree.get_children())
        self._set_stat_card(self.stat_cost, 0, 0.0)
        self._set_stat_card(self.stat_expense, 0, 0.0)
        self._set_stat_card(self.stat_sales, 0, 0.0)
        self._set_stat_card(self.stat_all, 0, 0.0)

    def import_project_file(self) -> None:
        path = filedialog.askopenfilename(
            title="导入项目 JSON",
            filetypes=[("JSON", "*.json"), ("全部", "*.*")],
        )
        if not path:
            return
        try:
            data = import_project_json(path)
            prj = self.store.import_project_dict(data)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("导入失败", str(e))
            return
        self.current_id = prj.id
        self._refresh_project_list()
        self._reload_detail()
        self._set_status(f"已导入项目：{prj.name}")

    def export_project_file(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        path = filedialog.asksaveasfilename(
            title="导出项目 JSON",
            defaultextension=".json",
            initialfile=f"{prj.name}_项目.json",
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        export_project_json(prj, path)
        self._set_status(f"已导出：{path}")

    def export_invoices_excel(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        path = filedialog.asksaveasfilename(
            title="导出项目发票 Excel",
            defaultextension=".xlsx",
            initialfile=f"{prj.name}_项目发票.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        export_project_invoices_excel(prj, path)
        self._set_status(f"已导出：{path}")

    # ---------- detail refresh ----------
    def _reload_detail(self) -> None:
        prj = self._current()
        if not prj:
            return
        flag = "· 对外开票已启用" if prj.enable_external_invoice else "· 对外开票未启用"
        self.detail_title.configure(text=f"{prj.name}  —  {prj.customer or '无客户'}  {flag}")
        self._fill_invoices(prj)
        self._fill_quotes(prj)
        self.refresh_issue_rows()
        self._fill_batches(prj)
        ps = prj.profit_settings
        self.profit_enabled.set(ps.enabled)
        self.warn_neg.set(ps.warn_negative)
        self.warn_high.set(ps.warn_high)
        self.high_rate.set(high_profit_rate_to_percent(ps.high_profit_rate))

    def _fill_invoices(self, prj: Project) -> None:
        self.tree_inv.delete(*self.tree_inv.get_children())
        self.tree_inv_items.delete(*self.tree_inv_items.get_children())
        self.tree_inv_sellers.delete(*self.tree_inv_sellers.get_children())
        cat_map = {"cost": "进项成本", "expense": "费用", "sales": "销项"}
        for i, inv in enumerate(prj.invoices):
            tags = ("even" if i % 2 == 0 else "odd",)
            self.tree_inv.insert(
                "", "end", iid=inv.id,
                values=(
                    cat_map.get(inv.category, inv.category),
                    inv.file_name,
                    inv.invoice_number,
                    inv.issue_date,
                    inv.seller_name,
                    inv.buyer_name,
                    f"{inv.amount:,.2f}" if inv.amount else "",
                    f"{inv.tax:,.2f}" if inv.tax else "",
                    f"{inv.total:,.2f}" if inv.total else "",
                    len(inv.items),
                    inv.error or "正常",
                ),
                tags=tags,
            )
            for j, it in enumerate(inv.items):
                self.tree_inv_items.insert(
                    "", "end",
                    values=(
                        cat_map.get(inv.category, inv.category),
                        inv.invoice_number,
                        inv.seller_name,
                        it.name,
                        it.spec,
                        it.unit,
                        f"{it.qty:g}" if it.qty else "",
                        f"{it.price:.4f}".rstrip("0").rstrip(".") if it.price else "",
                        f"{it.amount:,.2f}" if it.amount else "",
                        it.tax_rate,
                        f"{it.tax:,.2f}" if it.tax else "",
                    ),
                    tags=("even" if j % 2 == 0 else "odd",),
                )

        stats = build_invoice_stats(prj)
        by = {c["category"]: c for c in stats["by_category"]}
        self._set_stat_card(self.stat_cost, by["cost"]["invoice_count"], by["cost"]["total"])
        self._set_stat_card(self.stat_expense, by["expense"]["invoice_count"], by["expense"]["total"])
        self._set_stat_card(self.stat_sales, by["sales"]["invoice_count"], by["sales"]["total"])
        tot = stats["totals"]
        self._set_stat_card(self.stat_all, tot["invoice_count"], tot["total"])

        for i, s in enumerate(stats["sellers"]):
            self.tree_inv_sellers.insert(
                "", "end",
                values=(
                    s["seller_name"],
                    s["categories"],
                    s["invoice_count"],
                    s["item_count"],
                    f"{s['amount']:,.2f}",
                    f"{s['tax']:,.2f}",
                    f"{s['total']:,.2f}",
                ),
                tags=("even" if i % 2 == 0 else "odd",),
            )

    def _fill_quotes(self, prj: Project) -> None:
        self.tree_quote.delete(*self.tree_quote.get_children())
        for i, q in enumerate(prj.quotation_lines):
            self.tree_quote.insert(
                "", "end",
                values=(q.name, q.spec, q.unit, q.qty, q.price, q.amount, q.remark),
                tags=("even" if i % 2 == 0 else "odd",),
            )

    def _fill_batches(self, prj: Project) -> None:
        self.tree_done.delete(*self.tree_done.get_children())
        for i, b in enumerate(reversed(prj.issue_batches)):
            qty = sum(x.qty for x in b.lines)
            amt = sum(x.amount or x.qty * x.sale_price for x in b.lines)
            self.tree_done.insert(
                "", "end", iid=b.id,
                values=(b.id, b.created_at, b.customer_name, len(b.lines), f"{qty:g}", f"{amt:.2f}", b.remark),
                tags=("even" if i % 2 == 0 else "odd",),
            )

    def remove_invoices(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        sel = self.tree_inv.selection()
        if not sel:
            return
        ids = set(sel)
        prj.invoices = [x for x in prj.invoices if x.id not in ids]
        self.store.upsert(prj)
        self._reload_detail()

    # ---------- quotation ----------
    def import_quotation(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        path = filedialog.askopenfilename(
            title="导入报价/销项清单 Excel",
            filetypes=[("Excel", "*.xlsx;*.xlsm;*.xltx;*.xltm"), ("全部", "*.*")],
        )
        if not path:
            return
        try:
            lines = import_quotation_excel(path)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("导入失败", str(e))
            return
        if not lines:
            messagebox.showwarning("提示", "未读取到有效行")
            return
        prj.quotation_lines = lines
        self.store.upsert(prj)
        self._reload_detail()
        self._set_status(f"已导入报价 {len(lines)} 行")
        self.tabs.set("开票编制")

    def clear_quotation(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        if not messagebox.askyesno("确认", "清空当前项目的报价清单？"):
            return
        prj.quotation_lines = []
        self.store.upsert(prj)
        self._reload_detail()

    # ---------- issue ----------
    def refresh_issue_rows(self) -> None:
        prj = self._current()
        self.tree_issue.delete(*self.tree_issue.get_children())
        self._issue_rows.clear()
        if not prj:
            return
        if not prj.enable_external_invoice:
            self._set_status("当前项目未启用对外开票")
            return
        rows = build_issue_rows(prj)
        for i, row in enumerate(rows):
            iid = row.pool_key
            checked = False
            qty = row.default_qty
            price = row.sale_price
            amount = round(qty * price, 2) if qty and price else 0.0
            tip = {
                "unmatched": "未匹配报价",
                "no_stock": "无进项库存",
                "negative": "负利润",
                "high": "利润过高",
            }.get(row.warn, "")
            self._issue_rows[iid] = {
                "checked": checked,
                "name": row.name,
                "spec": row.spec,
                "unit": row.unit,
                "tax_rate": row.tax_rate,
                "available": row.available_qty,
                "qty": qty,
                "cost_price": row.cost_price,
                "sale_price": price,
                "amount": amount,
                "matched": row.matched_quote,
                "warn": row.warn,
            }
            tags = [row.warn] if row.warn in {"unmatched", "no_stock", "negative", "high"} else [
                "even" if i % 2 == 0 else "odd"
            ]
            self.tree_issue.insert(
                "", "end", iid=iid,
                values=(
                    "☐",
                    row.name,
                    row.spec,
                    row.unit,
                    f"{row.available_qty:g}",
                    f"{qty:g}",
                    f"{row.cost_price:.4f}".rstrip("0").rstrip(".") if row.cost_price else "0",
                    f"{price:.4f}".rstrip("0").rstrip(".") if price else "",
                    f"{amount:.2f}" if amount else "",
                    "是" if row.matched_quote else "否",
                    tip,
                ),
                tags=tuple(tags),
            )

    def _on_issue_click(self, event) -> None:
        region = self.tree_issue.identify_region(event.x, event.y)
        if region != "cell":
            return
        col = self.tree_issue.identify_column(event.x)
        row_id = self.tree_issue.identify_row(event.y)
        if not row_id or row_id not in self._issue_rows:
            return
        if col == "#1":
            data = self._issue_rows[row_id]
            data["checked"] = not data["checked"]
            self._refresh_issue_row_display(row_id)
            return
        # 选中后同步到底部编辑框
        data = self._issue_rows[row_id]
        self.edit_qty.delete(0, tk.END)
        self.edit_qty.insert(0, f"{data['qty']:g}")
        self.edit_price.delete(0, tk.END)
        if data["sale_price"]:
            self.edit_price.insert(0, f"{data['sale_price']}")

    def _on_issue_edit(self, event) -> None:
        row_id = self.tree_issue.identify_row(event.y)
        if not row_id or row_id not in self._issue_rows:
            return
        data = self._issue_rows[row_id]
        self.tree_issue.selection_set(row_id)
        self.edit_qty.delete(0, tk.END)
        self.edit_qty.insert(0, f"{data['qty']:g}")
        self.edit_price.delete(0, tk.END)
        if data["sale_price"]:
            self.edit_price.insert(0, f"{data['sale_price']}")

    def _refresh_issue_row_display(self, iid: str) -> None:
        data = self._issue_rows[iid]
        amount = round(float(data["qty"]) * float(data["sale_price"]), 2) if data["qty"] and data["sale_price"] else 0.0
        data["amount"] = amount
        tip = {
            "unmatched": "未匹配报价",
            "no_stock": "无进项库存",
            "negative": "负利润",
            "high": "利润过高",
        }.get(data["warn"], "")
        if data["checked"] and not data["matched"] and not data["sale_price"]:
            tip = tip or "需手工输价"
        tags = []
        if data["checked"]:
            tags.append("checked")
        elif data["warn"] in {"unmatched", "no_stock", "negative", "high"}:
            tags.append(data["warn"])
        self.tree_issue.item(
            iid,
            values=(
                "☑" if data["checked"] else "☐",
                data["name"],
                data["spec"],
                data["unit"],
                f"{data['available']:g}",
                f"{data['qty']:g}",
                f"{data['cost_price']:.4f}".rstrip("0").rstrip(".") if data["cost_price"] else "0",
                f"{data['sale_price']}" if data["sale_price"] else "",
                f"{amount:.2f}" if amount else "",
                "是" if data["matched"] else "否",
                tip,
            ),
            tags=tuple(tags) if tags else ("odd",),
        )

    def apply_issue_edit(self) -> None:
        sel = self.tree_issue.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选中一行")
            return
        iid = sel[0]
        data = self._issue_rows.get(iid)
        if not data:
            return
        try:
            qty = float(self.edit_qty.get().strip() or "0")
            price = float(self.edit_price.get().strip() or "0")
        except ValueError:
            messagebox.showwarning("提示", "数量/单价请输入数字")
            return
        if qty < 0 or price < 0:
            messagebox.showwarning("提示", "数量/单价不能为负")
            return
        if qty > data["available"] + 1e-9:
            messagebox.showerror("超量", f"开票数量不能超过可开数量 {data['available']:g}")
            return
        data["qty"] = qty
        data["sale_price"] = price
        if price > 0 and not data["matched"]:
            data["warn"] = data["warn"] if data["warn"] == "no_stock" else ""
            # 手工输价后仍可标记原 unmatched 提示弱化：保留 unmatched 但允许开票
        prj = self._current()
        if prj:
            from project.logic import profit_warn
            w = profit_warn(data["cost_price"], price, prj.profit_settings)
            if w:
                data["warn"] = w
            elif data["warn"] in {"negative", "high"}:
                data["warn"] = "" if data["matched"] else "unmatched"
        data["checked"] = True
        self._refresh_issue_row_display(iid)

    def select_available(self) -> None:
        for iid, data in self._issue_rows.items():
            if data["available"] > 0:
                data["checked"] = True
                self._refresh_issue_row_display(iid)

    def clear_checks(self) -> None:
        for iid, data in self._issue_rows.items():
            data["checked"] = False
            self._refresh_issue_row_display(iid)

    def _checked_lines(self) -> list[IssueLine]:
        lines: list[IssueLine] = []
        for iid, data in self._issue_rows.items():
            if not data["checked"]:
                continue
            lines.append(
                IssueLine(
                    pool_key=iid,
                    name=data["name"],
                    spec=data["spec"],
                    unit=data["unit"],
                    qty=float(data["qty"]),
                    cost_price=float(data["cost_price"]),
                    sale_price=float(data["sale_price"]),
                    amount=float(data["amount"]),
                    tax_rate=data["tax_rate"],
                    matched_quote=bool(data["matched"]),
                )
            )
        return lines

    def export_selected_issue(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        lines = self._checked_lines()
        if not lines:
            messagebox.showinfo("提示", "请先勾选要导出的明细")
            return
        path = filedialog.asksaveasfilename(
            title="导出开票内容",
            defaultextension=".xlsx",
            initialfile=f"{prj.name}_开票内容.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        unmatched = {x.pool_key for x in lines if not x.matched_quote}
        export_issue_excel(prj, lines, path, unmatched_keys=unmatched)
        self._set_status(f"已导出开票内容：{path}")

    def confirm_issue_batch(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        if not prj.enable_external_invoice:
            messagebox.showwarning("提示", "请先在项目中启用对外开票")
            return
        lines = self._checked_lines()
        if not lines:
            messagebox.showinfo("提示", "请勾选要开票的条目")
            return
        # 未匹配且无售价
        missing = [x for x in lines if x.sale_price <= 0]
        if missing:
            messagebox.showerror(
                "缺少销售价格",
                "以下勾选项未匹配报价且未手工输入销售单价：\n"
                + "\n".join(f"- {x.spec or x.name}" for x in missing[:12]),
            )
            return
        errors, warnings = validate_issue_lines(prj, lines)
        if errors:
            messagebox.showerror("无法开票", "\n".join(errors))
            return
        if warnings:
            if not messagebox.askyesno("利润预警", "检测到以下预警，是否仍确认开票？\n\n" + "\n".join(warnings)):
                return
        try:
            batch = confirm_issue(prj, lines, customer_name=prj.customer)
        except ValueError as e:
            messagebox.showerror("无法开票", str(e))
            return
        self.store.upsert(prj)
        self._reload_detail()
        self.tabs.set("已开批次")
        self._set_status(f"已确认开票批次 {batch.id}，已扣减可开数量")
        messagebox.showinfo("完成", f"已确认开票，共 {len(batch.lines)} 行。\n可开数量已自动扣减。")

    def export_selected_batch(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        sel = self.tree_done.selection()
        if not sel:
            messagebox.showinfo("提示", "请选择批次")
            return
        batch = next((b for b in prj.issue_batches if b.id == sel[0]), None)
        if not batch:
            return
        path = filedialog.asksaveasfilename(
            title="导出批次",
            defaultextension=".xlsx",
            initialfile=f"{prj.name}_{batch.id}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        export_issue_excel(prj, batch.lines, path)
        self._set_status(f"已导出批次：{path}")

    def revoke_batch(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        sel = self.tree_done.selection()
        if not sel:
            return
        if not messagebox.askyesno("确认", "撤销该开票批次？可开数量将恢复。"):
            return
        prj.issue_batches = [b for b in prj.issue_batches if b.id != sel[0]]
        self.store.upsert(prj)
        self._reload_detail()

    def save_profit_settings(self) -> None:
        prj = self._require_project()
        if not prj:
            return
        raw = self.high_rate.get().strip() or "50"
        try:
            float(raw.replace("%", ""))
        except ValueError:
            messagebox.showwarning("提示", "过高利润阈值请输入数字（百分比，如 50）")
            return
        rate = normalize_high_profit_rate(raw, from_percent_ui=True)
        prj.profit_settings = ProfitSettings(
            enabled=bool(self.profit_enabled.get()),
            warn_negative=bool(self.warn_neg.get()),
            warn_high=bool(self.warn_high.get()),
            high_profit_rate=rate,
        )
        self.store.upsert(prj)
        self.high_rate.set(high_profit_rate_to_percent(rate))
        self.refresh_issue_rows()
        self._set_status("利润预警设置已保存")
        messagebox.showinfo(
            "已保存",
            f"利润预警已保存。\n过高利润阈值：{high_profit_rate_to_percent(rate)}%（相对成本毛利率）",
        )

    def _set_status(self, text: str) -> None:
        self.status_lbl.configure(text=text)


def main() -> None:
    data_dir()  # ensure exists
    app = ProjectApp()
    app.mainloop()


if __name__ == "__main__":
    main()
