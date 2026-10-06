# -*- coding: utf-8 -*-
"""PDF 发票管理助手 — 拖放 / 浏览加载电子发票，解析票面并导出 Excel。"""
from __future__ import annotations

import os
import sys
import threading
from datetime import datetime
from pathlib import Path
from queue import Empty, Queue
from tkinter import filedialog, messagebox, ttk
import tkinter as tk

import customtkinter as ctk

from exporter import export_invoices
from parser import Invoice, parse_invoice_pdf
from verify import open_verify_site

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # pragma: no cover
    DND_FILES = None
    TkinterDnD = None


def app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_path(*parts: str) -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        bundled = Path(sys._MEIPASS).joinpath(*parts)
        if bundled.exists():
            return bundled
    return app_base_dir().joinpath(*parts)


BASE_DIR = app_base_dir()
SEA_ICO = resource_path("sea.ico")

# 清新中性：深字浅底，不用大红大绿
INK = "#1E293B"
MUTED = "#64748B"
BG = "#F4F6F8"
CARD = "#FFFFFF"
LINE = "#D5DCE3"
ACCENT = "#3D5A73"
ACCENT_HOVER = "#2F4860"
ACCENT_SOFT = "#E8EEF3"
BTN_FG = "#2F4558"
BTN_HOVER = "#243646"
BTN_TEXT = "#FFFFFF"
BTN2_FG = "#FFFFFF"
BTN2_HOVER = "#EEF2F6"
BTN2_TEXT = "#1E293B"
BTN2_BORDER = "#C5CDD6"
FONT = "Microsoft YaHei UI"

SUMMARY_COLS = [
    ("发票号码", 160),
    ("开票日期", 100),
    ("发票类型", 180),
    ("购买方名称", 200),
    ("销售方名称", 200),
    ("合计金额", 90),
    ("合计税额", 90),
    ("价税合计", 90),
    ("开票人", 80),
    ("备注", 220),
]
ITEM_COLS = [
    ("发票号码", 160),
    ("行号", 50),
    ("项目名称", 240),
    ("规格型号", 180),
    ("单位", 50),
    ("数量", 70),
    ("单价", 110),
    ("金额", 90),
    ("税率/征收率", 90),
    ("税额", 90),
]
FILE_COLS = [
    ("文件名", 280),
    ("状态", 80),
    ("发票号码", 160),
    ("价税合计", 90),
    ("说明", 260),
]


class StatCard(ctk.CTkFrame):
    def __init__(self, master, title: str, value: str = "0", **kwargs):
        super().__init__(master, fg_color=CARD, corner_radius=8, border_width=1, border_color=LINE, **kwargs)
        self.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(self, text=title, text_color=MUTED, font=ctk.CTkFont(family=FONT, size=12)).grid(
            row=0, column=0, sticky="w", padx=(12, 8), pady=8
        )
        self.value_lbl = ctk.CTkLabel(
            self, text=value, text_color=INK, font=ctk.CTkFont(family=FONT, size=16, weight="bold")
        )
        self.value_lbl.grid(row=0, column=1, sticky="e", padx=(0, 12), pady=8)

    def set_value(self, value) -> None:
        self.value_lbl.configure(text=str(value))


class DnDApp(ctk.CTk if TkinterDnD is None else type("CTkDnD", (ctk.CTk, TkinterDnD.DnDWrapper), {})):
    pass


class InvoiceApp(DnDApp):
    def __init__(self) -> None:
        super().__init__()
        if TkinterDnD is not None and not hasattr(self, "TkdndVersion"):
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                pass

        self.title("PDF发票管理助手")
        self.geometry("1280x800")
        self.minsize(1080, 680)
        self.configure(fg_color=BG)
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self._invoices: dict[str, Invoice] = {}
        self._order: list[str] = []
        self._busy = False
        self._logo_ref = None
        self._result_q: Queue = Queue()
        self._parse_queue: list[Path] = []

        self._set_icon()
        self._build_ui()
        self._style_tree()
        self._bind_dnd()

    def _set_icon(self) -> None:
        try:
            if SEA_ICO.exists():
                self.iconbitmap(str(SEA_ICO))
        except Exception:
            pass

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_header()
        self._build_toolbar()
        self._build_body()
        self._build_footer()

    def _build_header(self) -> None:
        head = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=36)
        head.grid(row=0, column=0, sticky="ew")
        head.grid_propagate(False)
        head.grid_columnconfigure(0, weight=1)
        inner = ctk.CTkFrame(head, fg_color="transparent")
        inner.grid(row=0, column=0, sticky="ew", padx=14)
        ctk.CTkLabel(
            inner, text="PDF 发票管理助手", text_color=INK,
            font=ctk.CTkFont(family=FONT, size=14, weight="bold"),
        ).pack(side="left", pady=6)
        ctk.CTkLabel(
            inner, text="  ·  拖放 PDF 解析导出；双击单元格可复制，便于验真粘贴",
            text_color=MUTED, font=ctk.CTkFont(family=FONT, size=12),
        ).pack(side="left", pady=6)

    def _build_toolbar(self) -> None:
        wrap = ctk.CTkFrame(self, fg_color="transparent")
        wrap.grid(row=1, column=0, sticky="ew", padx=14, pady=(8, 4))
        wrap.grid_columnconfigure(0, weight=1)

        self.drop_zone = ctk.CTkFrame(
            wrap, fg_color=ACCENT_SOFT, corner_radius=8, border_width=1, border_color=LINE, height=48
        )
        self.drop_zone.grid(row=0, column=0, sticky="ew")
        self.drop_zone.grid_propagate(False)
        self.drop_hint = ctk.CTkLabel(
            self.drop_zone,
            text="将 PDF 电子发票拖放到这里，或使用下方按钮添加（支持多文件 / 文件夹）",
            text_color=INK, font=ctk.CTkFont(family=FONT, size=13),
        )
        self.drop_hint.pack(expand=True)

        btns = ctk.CTkFrame(wrap, fg_color="transparent")
        btns.grid(row=1, column=0, sticky="ew", pady=(8, 0))

        def primary(text, cmd, width=108):
            return ctk.CTkButton(
                btns, text=text, command=cmd, width=width, height=32, corner_radius=6,
                fg_color=BTN_FG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
                font=ctk.CTkFont(family=FONT, size=13),
            )

        def secondary(text, cmd, width=108):
            return ctk.CTkButton(
                btns, text=text, command=cmd, width=width, height=32, corner_radius=6,
                fg_color=BTN2_FG, hover_color=BTN2_HOVER, text_color=BTN2_TEXT,
                border_width=1, border_color=BTN2_BORDER,
                font=ctk.CTkFont(family=FONT, size=13),
            )

        primary("添加文件", self.add_files).pack(side="left", padx=(0, 6))
        primary("添加文件夹", self.add_folder).pack(side="left", padx=6)
        secondary("移除选中", self.remove_selected).pack(side="left", padx=6)
        secondary("清空列表", self.clear_all).pack(side="left", padx=6)
        primary("打开验真网站", self.open_verify_site, width=120).pack(side="right")
        primary("导出 Excel", self.export_excel, width=120).pack(side="right", padx=(0, 6))
        secondary("打开目录", self.open_export_dir, width=96).pack(side="right", padx=(0, 8))

        stats = ctk.CTkFrame(wrap, fg_color="transparent")
        stats.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        for i in range(4):
            stats.grid_columnconfigure(i, weight=1)
        self.card_files = StatCard(stats, "已加载")
        self.card_ok = StatCard(stats, "解析成功")
        self.card_fail = StatCard(stats, "解析失败")
        self.card_sum = StatCard(stats, "价税合计", "¥0.00")
        self.card_files.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.card_ok.grid(row=0, column=1, sticky="ew", padx=3)
        self.card_fail.grid(row=0, column=2, sticky="ew", padx=3)
        self.card_sum.grid(row=0, column=3, sticky="ew", padx=(6, 0))

    def _build_body(self) -> None:
        body = ctk.CTkFrame(self, fg_color=CARD, corner_radius=10, border_width=1, border_color=LINE)
        body.grid(row=2, column=0, sticky="nsew", padx=14, pady=(4, 4))
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(0, weight=1)

        self.tabs = ctk.CTkTabview(
            body, fg_color=CARD, segmented_button_fg_color=ACCENT_SOFT,
            segmented_button_selected_color="#C5D2DE", segmented_button_selected_hover_color="#B7C6D4",
            segmented_button_unselected_color=ACCENT_SOFT,
            segmented_button_unselected_hover_color="#D7E1EA",
            text_color=INK, text_color_disabled=MUTED,
        )
        self.tabs.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        self.tab_sum = self.tabs.add("发票汇总")
        self.tab_item = self.tabs.add("商品明细")
        self.tab_file = self.tabs.add("文件列表")
        self.tree_sum = self._make_tree(self.tab_sum, SUMMARY_COLS, selectmode="browse")
        self.tree_item = self._make_tree(self.tab_item, ITEM_COLS, selectmode="browse")
        self.tree_file = self._make_tree(self.tab_file, FILE_COLS)
        self.tree_sum.bind("<Double-1>", self._copy_tree_cell)
        self.tree_item.bind("<Double-1>", self._copy_tree_cell)
        self.tree_file.bind("<Double-1>", self._copy_tree_cell)
        self.tree_file.bind("<Control-Double-1>", self._open_selected_pdf)

    def _make_tree(self, parent, cols, selectmode: str = "extended") -> ttk.Treeview:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)
        wrap = tk.Frame(parent, bg="white", highlightthickness=0)
        wrap.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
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
            anchor = "e" if name in {"合计金额", "合计税额", "价税合计", "数量", "单价", "金额", "税额"} else "w"
            tree.column(name, width=width, minwidth=50, anchor=anchor)
        tree.tag_configure("odd", background="#F7F8FA")
        tree.tag_configure("even", background="#FFFFFF")
        tree.tag_configure("ok", foreground=INK)
        tree.tag_configure("fail", foreground=MUTED)
        tree.tag_configure("wait", foreground=ACCENT)
        return tree

    def _build_footer(self) -> None:
        foot = ctk.CTkFrame(self, fg_color="transparent", height=32)
        foot.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 8))
        foot.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            foot, text="本地单机运行，发票文件不会上传",
            text_color=MUTED, font=ctk.CTkFont(family=FONT, size=11),
        ).grid(row=0, column=0, sticky="w")
        self.progress = ctk.CTkProgressBar(foot, height=6, progress_color=ACCENT, fg_color="#E2E8F0")
        self.progress.grid(row=0, column=1, sticky="ew", padx=16)
        self.progress.set(0)
        self.status_lbl = ctk.CTkLabel(
            foot, text="就绪", text_color=MUTED, font=ctk.CTkFont(family=FONT, size=11)
        )
        self.status_lbl.grid(row=0, column=2, sticky="e")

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
            font=(FONT, 10, "bold"), relief="flat", borderwidth=0,
        )
        style.map("Treeview", background=[("selected", "#D7E1EA")], foreground=[("selected", INK)])
        style.map("Treeview.Heading", background=[("active", "#D7E1EA")])

    # ----- drag & drop -----
    def _bind_dnd(self) -> None:
        if DND_FILES is None:
            self.drop_hint.configure(text="当前环境未启用拖放，请使用「添加文件 / 添加文件夹」加载 PDF")
            return
        try:
            for widget in (self, self.drop_zone):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
                widget.dnd_bind("<<DragEnter>>", lambda e: self.drop_zone.configure(border_color=ACCENT))
                widget.dnd_bind("<<DragLeave>>", lambda e: self.drop_zone.configure(border_color=LINE))
        except Exception:
            self.drop_hint.configure(text="拖放不可用，请使用「添加文件 / 添加文件夹」加载 PDF")

    def _on_drop(self, event) -> None:
        self.drop_zone.configure(border_color=LINE)
        paths = self._split_drop(event.data)
        self._ingest_paths(paths)

    def _split_drop(self, data: str) -> list[str]:
        if not data:
            return []
        try:
            return list(self.tk.splitlist(data))
        except Exception:
            return [p.strip().strip("{}") for p in data.split() if p.strip()]

    def _collect_pdfs(self, paths: list[str]) -> list[Path]:
        found: list[Path] = []
        for raw in paths:
            p = Path(raw)
            if not p.exists():
                continue
            if p.is_dir():
                found.extend(sorted(p.rglob("*.pdf")))
                found.extend(sorted(p.rglob("*.PDF")))
            elif p.suffix.lower() == ".pdf":
                found.append(p)
        # 去重并保持顺序
        seen: set[str] = set()
        uniq: list[Path] = []
        for p in found:
            key = str(p.resolve()).lower()
            if key in seen:
                continue
            seen.add(key)
            uniq.append(p)
        return uniq

    def add_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="选择 PDF 电子发票",
            filetypes=[("PDF 发票", "*.pdf;*.PDF"), ("所有文件", "*.*")],
        )
        if files:
            self._ingest_paths(list(files))

    def add_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含 PDF 发票的文件夹")
        if folder:
            self._ingest_paths([folder])

    def _ingest_paths(self, paths: list[str]) -> None:
        pdfs = self._collect_pdfs(paths)
        if not pdfs:
            messagebox.showinfo("提示", "没有找到 PDF 文件。")
            return
        new_files = []
        for p in pdfs:
            key = str(p.resolve())
            if key in self._invoices:
                continue
            self._invoices[key] = Invoice(file_name=p.name, file_path=key, error="解析中…")
            self._order.append(key)
            new_files.append(p)
        if not new_files:
            self.status_lbl.configure(text="所选文件均已在列表中")
            self._refresh_all()
            return
        self._refresh_all()
        self._parse_async(new_files)

    def _parse_async(self, files: list[Path]) -> None:
        self._parse_queue.extend(files)
        if self._busy:
            return
        self._busy = True
        self.progress.set(0)
        self._kick_parse()

    def _kick_parse(self) -> None:
        if not self._parse_queue:
            self._busy = False
            ok = sum(1 for v in self._invoices.values() if not v.error)
            fail = sum(1 for v in self._invoices.values() if v.error and v.error != "解析中…")
            self.status_lbl.configure(text=f"解析完成：成功 {ok}，失败 {fail}")
            self.progress.set(1)
            return
        files = list(self._parse_queue)
        self._parse_queue.clear()
        total = len(files)
        self.status_lbl.configure(text=f"正在解析 {total} 个文件…")

        def worker(batch: list[Path], n: int) -> None:
            for i, path in enumerate(batch, 1):
                inv = parse_invoice_pdf(path)
                self._result_q.put(("one", inv, i, n))
            self._result_q.put(("done", n))

        threading.Thread(target=worker, args=(files, total), daemon=True).start()
        self.after(40, self._poll_parse)

    def _poll_parse(self) -> None:
        try:
            while True:
                msg = self._result_q.get_nowait()
                if msg[0] == "one":
                    self._accept_result(msg[1], msg[2], msg[3])
                elif msg[0] == "done":
                    self._kick_parse()
                    return
        except Empty:
            pass
        if self._busy:
            self.after(40, self._poll_parse)

    def _accept_result(self, inv: Invoice, index: int, total: int) -> None:
        key = inv.file_path
        self._invoices[key] = inv
        self.progress.set(index / max(total, 1))
        self.status_lbl.configure(text=f"正在解析 {index}/{total}：{inv.file_name}")
        self._refresh_all()

    def remove_selected(self) -> None:
        selected = self.tree_file.selection()
        if not selected:
            messagebox.showinfo("提示", "请在「文件列表」中选中要移除的文件。")
            return
        for iid in selected:
            if iid in self._invoices:
                self._order = [k for k in self._order if k != iid]
                self._invoices.pop(iid, None)
        self._refresh_all()

    def clear_all(self) -> None:
        if not self._order:
            return
        if not messagebox.askyesno("确认", "清空当前全部发票？"):
            return
        self._invoices.clear()
        self._order.clear()
        self.progress.set(0)
        self.status_lbl.configure(text="已清空")
        self._refresh_all()

    def _copy_tree_cell(self, event) -> None:
        tree = event.widget
        if tree.identify_region(event.x, event.y) != "cell":
            return
        row = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row or not col:
            return
        try:
            col_idx = int(col.lstrip("#")) - 1
        except ValueError:
            return
        values = tree.item(row, "values")
        if col_idx < 0 or col_idx >= len(values):
            return
        text = str(values[col_idx] if values[col_idx] is not None else "").strip()
        col_ids = list(tree["columns"])
        col_name = col_ids[col_idx] if 0 <= col_idx < len(col_ids) else "字段"
        if not text:
            self.status_lbl.configure(text=f"「{col_name}」为空，未复制")
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(text)
            self.update_idletasks()
        except Exception as exc:
            messagebox.showerror("复制失败", str(exc))
            return
        self.status_lbl.configure(text=f"已复制「{col_name}」：{text}")

    def open_verify_site(self) -> None:
        self.status_lbl.configure(text="正在打开国家税务总局查验平台…")
        self.update_idletasks()
        ok, msg = open_verify_site()
        self.status_lbl.configure(text=msg)
        if not ok:
            messagebox.showinfo("打开验真网站", msg)

    def _open_selected_pdf(self, _event=None) -> None:
        sel = self.tree_file.selection()
        if not sel:
            return
        path = sel[0]
        if path not in self._invoices:
            return
        try:
            os.startfile(path)  # noqa: S606
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    def open_export_dir(self) -> None:
        try:
            os.startfile(str(BASE_DIR))  # noqa: S606
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    def export_excel(self) -> None:
        if not self._order:
            messagebox.showinfo("导出", "请先加载 PDF 发票。")
            return
        if self._busy:
            messagebox.showinfo("导出", "正在解析，请稍候。")
            return
        default = f"发票汇总_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        path = filedialog.asksaveasfilename(
            title="导出 Excel",
            defaultextension=".xlsx",
            initialdir=str(BASE_DIR),
            initialfile=default,
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if not path:
            return
        invoices = [self._invoices[k] for k in self._order]
        try:
            export_invoices(invoices, path)
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc))
            return
        ok = sum(1 for i in invoices if not i.error)
        self.status_lbl.configure(text=f"已导出 {ok} 张发票 → {path}")
        if messagebox.askyesno("导出成功", f"已生成 Excel：\n{path}\n\n是否立即打开？"):
            try:
                os.startfile(path)  # noqa: S606
            except Exception as exc:
                messagebox.showerror("打开失败", str(exc))

    def _refresh_all(self) -> None:
        invoices = [self._invoices[k] for k in self._order]
        ok_list = [i for i in invoices if not i.error]
        fail_list = [i for i in invoices if i.error]
        total = 0.0
        for inv in ok_list:
            try:
                total += float(inv.total or 0)
            except ValueError:
                pass
        self.card_files.set_value(len(invoices))
        self.card_ok.set_value(len(ok_list))
        self.card_fail.set_value(len(fail_list))
        self.card_sum.set_value(f"¥{total:,.2f}")

        self._fill_tree(self.tree_sum, [
            (
                inv.invoice_number, inv.issue_date, inv.invoice_type, inv.buyer_name, inv.seller_name,
                inv.amount, inv.tax, inv.total, inv.issuer, inv.remark.replace("\n", " "),
            )
            for inv in ok_list
        ], iids=[inv.file_path for inv in ok_list])
        item_rows = []
        for inv in ok_list:
            for it in inv.items:
                item_rows.append((
                    inv.invoice_number, it.row_no, it.name, it.spec, it.unit,
                    it.qty, it.price, it.amount, it.tax_rate, it.tax,
                ))
        self._fill_tree(self.tree_item, item_rows)

        file_rows = []
        tags = []
        iids = []
        for inv in invoices:
            if inv.error == "解析中…":
                status, tag = "解析中", "wait"
                extra = ""
            elif inv.error:
                status, tag = "失败", "fail"
                extra = inv.error
            else:
                status, tag = "成功", "ok"
                extra = inv.invoice_type
            file_rows.append((inv.file_name, status, inv.invoice_number, inv.total, extra))
            tags.append(tag)
            iids.append(inv.file_path)
        self._fill_tree(self.tree_file, file_rows, tags, iids)

    @staticmethod
    def _fill_tree(tree: ttk.Treeview, rows, extra_tags: list[str] | None = None,
                   iids: list[str] | None = None) -> None:
        tree.delete(*tree.get_children())
        for i, row in enumerate(rows):
            tags = ["even" if i % 2 == 0 else "odd"]
            if extra_tags:
                tags.append(extra_tags[i])
            kwargs = {"values": row, "tags": tuple(tags)}
            if iids:
                kwargs["iid"] = iids[i]
            tree.insert("", "end", **kwargs)


def main() -> None:
    os.chdir(BASE_DIR)
    app = InvoiceApp()
    app.mainloop()


if __name__ == "__main__":
    main()
