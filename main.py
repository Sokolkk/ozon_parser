import os
import json
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from analyzer import OzonParser
from scraper import scrape_ozon_page, scrape_search_query
import database as db

CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")


def _load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def _save_config(updates: dict):
    try:
        cfg = {}
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
        cfg.update(updates)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Config save error: {e}")


def _export_to_excel(filename, headers, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Отчет"

    hfont = Font(bold=True, color="FFFFFF", size=11)
    hfill = PatternFill(start_color="005BFF", end_color="005BFF", fill_type="solid")
    halign = Alignment(horizontal="center", vertical="center")
    border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = hfont
        c.fill = hfill
        c.alignment = halign
        c.border = border

    for ri, row in enumerate(rows, 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = border
            c.alignment = Alignment(horizontal="center" if ci > 1 else "left")

    for ci in range(1, len(headers) + 1):
        mx = max(len(str(ws.cell(row=r, column=ci).value or "")) for r in range(1, len(rows) + 2))
        ws.column_dimensions[chr(64 + ci)].width = min(mx + 4, 60)

    wb.save(filename)


def _fmt_price(val):
    if val is None:
        return "—"
    return f"{val:,} ₽".replace(",", " ")


# ---------------------------------------------------------------------------
# Sortable Treeview helper
# ---------------------------------------------------------------------------
def _make_tree_sortable(tree, rows, conv_funcs=None):
    col_ids = list(tree["columns"])

    def _on_heading_click(col_str):
        col_idx = col_ids.index(col_str)
        if tree._sort_col == col_str:
            tree._sort_rev = not tree._sort_rev
        else:
            tree._sort_col = col_str
            tree._sort_rev = False

        rev = tree._sort_rev
        fn = tree._conv.get(col_str, lambda v: (v or "").lower() if isinstance(v, str) else (v or 0))

        sorted_rows = sorted(tree._rows, key=lambda r: fn(r[col_idx] if col_idx < len(r) else ""), reverse=rev)
        tree._rows = sorted_rows

        for item in tree.get_children():
            tree.delete(item)
        for row in sorted_rows:
            tree.insert("", tk.END, values=row)

        for cid in col_ids:
            txt = tree.heading(cid)["text"].rstrip(" ▲▼")
            if cid == col_str:
                txt += " ▲" if not rev else " ▼"
            tree.heading(cid, text=txt)

    # Store data on tree widget
    tree._rows = list(rows)
    tree._conv = conv_funcs or {}
    tree._sort_col = None
    tree._sort_rev = False

    for cid in col_ids:
        tree.heading(cid, command=lambda c=cid: _on_heading_click(c))


def _save_col_widths(window_key, tree):
    cols = list(tree["columns"])
    widths = {}
    for c in cols:
        try:
            widths[str(c)] = tree.column(c, "width")
        except Exception:
            pass
    if widths:
        cfg = _load_config()
        cw = cfg.get("col_widths", {})
        cw[window_key] = widths
        _save_config({"col_widths": cw})


def _load_col_widths(window_key, tree):
    cfg = _load_config()
    cw = cfg.get("col_widths", {}).get(window_key, {})
    for col_str, w in cw.items():
        try:
            tree.column(col_str, width=w)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Base report window (table + save to Excel)
# ---------------------------------------------------------------------------
class _ReportWindow:

    def __init__(self, parent, title, headers, rows):
        self.headers = headers
        self.rows = rows
        self.window = tk.Toplevel(parent)
        self.window.title(title)
        self.window_key = "ReportWindow_" + title
        self.window.geometry("960x620")
        self.window.minsize(640, 420)
        self.window.transient(parent)
        self.window.protocol("WM_DELETE_WINDOW", self._on_close)
        self._build()
        _load_col_widths(self.window_key, self.tree)

    def _build(self):
        top = ttk.Frame(self.window, padding=(12, 8))
        top.pack(fill=tk.BOTH, expand=True)

        tf = ttk.Frame(top)
        tf.pack(fill=tk.BOTH, expand=True)

        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        hsb = ttk.Scrollbar(tf, orient=tk.HORIZONTAL)

        self.tree = ttk.Treeview(
            tf, columns=list(range(len(self.headers))),
            show="headings", yscrollcommand=vsb.set, xscrollcommand=hsb.set,
        )
        vsb.config(command=self.tree.yview)
        hsb.config(command=self.tree.xview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True)

        for idx, h in enumerate(self.headers):
            self.tree.heading(idx, text=h)
            self.tree.column(idx, anchor=tk.CENTER if idx > 0 else tk.W, width=120, minwidth=80)

        for row in self.rows:
            self.tree.insert("", tk.END, values=row)

        _make_tree_sortable(self.tree, self.rows)

        bf = ttk.Frame(top, padding=(0, 8, 0, 0))
        bf.pack(fill=tk.X)
        ttk.Button(bf, text="Сохранить отчет в Excel", command=self._save).pack(side=tk.RIGHT)
        ttk.Button(bf, text="Закрыть", command=self._on_close).pack(side=tk.RIGHT, padx=(0, 8))

    def _on_close(self):
        _save_col_widths(self.window_key, self.tree)
        self.window.destroy()

    def _save(self):
        fn = filedialog.asksaveasfilename(
            parent=self.window, defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")], title="Сохранить отчет",
        )
        if not fn:
            return
        try:
            _export_to_excel(fn, self.headers, self.rows)
            messagebox.showinfo("Готово", f"Отчёт сохранён:\n{fn}", parent=self.window)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить:\n{e}", parent=self.window)


# ---------------------------------------------------------------------------
# Helper: static-content window for summary-like data
# ---------------------------------------------------------------------------
class _StaticReportWindow:

    def __init__(self, parent, title, content_pairs):
        self.window = tk.Toplevel(parent)
        self.window.title(title)
        self.window_key = "StaticReport_" + title
        self.window.geometry("700x500")
        self.window.minsize(500, 350)
        self.window.transient(parent)
        self.window.protocol("WM_DELETE_WINDOW", self._on_close)
        self.content_pairs = content_pairs
        self._build()
        _load_col_widths(self.window_key, self.tree)

    def _build(self):
        top = ttk.Frame(self.window, padding=(16, 12))
        top.pack(fill=tk.BOTH, expand=True)

        tf = ttk.Frame(top)
        tf.pack(fill=tk.BOTH, expand=True)

        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        self.tree = ttk.Treeview(tf, columns=(0, 1), show="headings",
                                 yscrollcommand=vsb.set)
        vsb.config(command=self.tree.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(fill=tk.BOTH, expand=True)

        self.tree.heading(0, text="Параметр")
        self.tree.heading(1, text="Значение")
        self.tree.column(0, anchor=tk.W, width=280, minwidth=160)
        self.tree.column(1, anchor=tk.W, width=340, minwidth=160)

        for pair in self.content_pairs:
            self.tree.insert("", tk.END, values=pair)

        _make_tree_sortable(self.tree, self.content_pairs)

        bf = ttk.Frame(top, padding=(0, 8, 0, 0))
        bf.pack(fill=tk.X)
        ttk.Button(bf, text="Сохранить в Excel", command=self._save).pack(side=tk.RIGHT)
        ttk.Button(bf, text="Закрыть", command=self._on_close).pack(side=tk.RIGHT, padx=(0, 8))

    def _on_close(self):
        _save_col_widths(self.window_key, self.tree)
        self.window.destroy()

    def _save(self):
        fn = filedialog.asksaveasfilename(
            parent=self.window, defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")], title="Сохранить отчёт",
        )
        if not fn:
            return
        try:
            _export_to_excel(fn, ["Параметр", "Значение"], self.content_pairs)
            messagebox.showinfo("Готово", f"Отчёт сохранён:\n{fn}", parent=self.window)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить:\n{e}", parent=self.window)


# ---------------------------------------------------------------------------
# Niche Audit Window (3 tabs)
# ---------------------------------------------------------------------------
class _NicheAuditWindow:

    def __init__(self, parent, data):
        self.data = data
        self._trees = []  # (tree_widget, window_key, rows_data)
        self.window = tk.Toplevel(parent)
        self.window.title("Глубокий аудит жизнеспособности ниши")
        self.window.geometry("1020x680")
        self.window.minsize(800, 560)
        self.window.transient(parent)
        self.window.protocol("WM_DELETE_WINDOW", self._on_close)
        self._build()

    def _on_close(self):
        for tree, wkey, _ in self._trees:
            _save_col_widths(wkey, tree)
        self.window.destroy()

    def _build(self):
        main = ttk.Frame(self.window, padding=(12, 10))
        main.pack(fill=tk.BOTH, expand=True)

        nb = ttk.Notebook(main)
        nb.pack(fill=tk.BOTH, expand=True)

        self._build_tab_a(nb)
        self._build_tab_b(nb)
        self._build_tab_c(nb)
        self._build_tab_list(nb)

        bf = ttk.Frame(main, padding=(0, 8, 0, 0))
        bf.pack(fill=tk.X)
        ttk.Button(bf, text="Сохранить все таблицы в Excel",
                   command=self._save_all).pack(side=tk.RIGHT)
        ttk.Button(bf, text="Закрыть", command=self._on_close).pack(side=tk.RIGHT, padx=(0, 8))

    # ------ Tab A: Monopolisation (CR3/CR5) ------
    def _build_tab_a(self, nb):
        tab = ttk.Frame(nb, padding=(12, 10))
        nb.add(tab, text="Монополизация (CR3/CR5)")

        # Verdict
        color = self.data.get("monopoly_color", "black")
        verdict = self.data.get("monopoly_verdict", "")
        vf = ttk.Frame(tab)
        vf.pack(fill=tk.X, pady=(0, 10))
        vcolor = color if color in ("red", "green") else "orange"
        lbl = tk.Label(vf, text=verdict, fg=vcolor,
                       font=("Segoe UI", 11, "bold"), wraplength=900)
        lbl.pack(fill=tk.X)
        ttk.Separator(tab, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 10))

        # Two tables side by side
        tw = ttk.Frame(tab)
        tw.pack(fill=tk.BOTH, expand=True)

        # Sellers table
        sf = ttk.LabelFrame(tw, text="Топ-5 Продавцов", padding=(8, 6))
        sf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        st = ttk.Treeview(sf, columns=("name", "share"), show="headings", height=6)
        st.heading("name", text="Продавец")
        st.heading("share", text="Доля %")
        st.column("name", anchor=tk.W, width=200, minwidth=120)
        st.column("share", anchor=tk.CENTER, width=90)
        st.pack(fill=tk.BOTH, expand=True)
        seller_rows = [(s["name"], f'{s["share"]}%') for s in self.data.get("top_sellers", [])]
        for row in seller_rows:
            st.insert("", tk.END, values=row)
        _make_tree_sortable(st, seller_rows)
        self._trees.append((st, "Niche_Sellers", seller_rows))
        _load_col_widths("Niche_Sellers", st)

        # Brands table
        bf2 = ttk.LabelFrame(tw, text="Топ-5 Брендов", padding=(8, 6))
        bf2.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0))

        bt = ttk.Treeview(bf2, columns=("name", "share"), show="headings", height=6)
        bt.heading("name", text="Бренд")
        bt.heading("share", text="Доля %")
        bt.column("name", anchor=tk.W, width=200, minwidth=120)
        bt.column("share", anchor=tk.CENTER, width=90)
        bt.pack(fill=tk.BOTH, expand=True)
        brand_rows = [(b["name"], f'{b["share"]}%') for b in self.data.get("top_brands", [])]
        for row in brand_rows:
            bt.insert("", tk.END, values=row)
        _make_tree_sortable(bt, brand_rows)
        self._trees.append((bt, "Niche_Brands", brand_rows))
        _load_col_widths("Niche_Brands", bt)

    # ------ Tab B: Newcomer chance ------
    def _build_tab_b(self, nb):
        tab = ttk.Frame(nb, padding=(12, 10))
        nb.add(tab, text="Шансы новичка")

        share = self.data.get("newcomer_share", 0)
        count = self.data.get("newcomer_count", 0)
        total = self.data.get("products", [])
        total = len(total)

        # Metric card
        card = tk.Frame(tab, bg="#f0f4ff", bd=1, relief=tk.GROOVE)
        card.pack(fill=tk.X, pady=(0, 14), ipady=12)

        tk.Label(
            card, text=f"Доля новичков в выдаче: {share}%",
            font=("Segoe UI", 22, "bold"), bg="#f0f4ff", fg="#005BFF"
        ).pack(pady=(6, 2))
        tk.Label(
            card, text=f"Товаров с < 15 отзывами: {count} из {total}",
            font=("Segoe UI", 12), bg="#f0f4ff", fg="#555"
        ).pack()

        ttk.Separator(tab, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 10))

        # Verdict
        verdict = self.data.get("newcomer_verdict", "")
        vcolor = "#1a7d36" if share > 20 else "#b02a2a"
        tk.Label(
            tab, text=verdict, fg=vcolor,
            font=("Segoe UI", 12, "bold"), wraplength=900
        ).pack(fill=tk.X, pady=(0, 10))

        ttk.Separator(tab, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 10))

        # Product table
        ttk.Label(tab, text="Все товары выдаче:",
                  font=("Segoe UI", 10, "bold")).pack(anchor=tk.W)
        tf = ttk.Frame(tab)
        tf.pack(fill=tk.BOTH, expand=True)
        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        tree = ttk.Treeview(
            tf, columns=("pos", "title", "reviews", "price", "seller", "brand"),
            show="headings", yscrollcommand=vsb.set, height=10,
        )
        vsb.config(command=tree.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(fill=tk.BOTH, expand=True)

        for col, txt, w in [
            ("pos", "Поз.", 50), ("title", "Название", 240),
            ("reviews", "Отзывы", 70), ("price", "Цена", 80),
            ("seller", "Продавец", 120), ("brand", "Бренд", 100),
        ]:
            tree.heading(col, text=txt)
            tree.column(col, anchor=tk.CENTER if col != "title" else tk.W, width=w, minwidth=50)

        b_rows = []
        for pr in self.data.get("products", []):
            row = (pr["pos"], pr["title"], pr["reviews"],
                   _fmt_price(pr["price"]),
                   pr["seller_name"] or "—",
                   pr["brand_name"] or "—")
            b_rows.append(row)
            tree.insert("", tk.END, values=row)

        _make_tree_sortable(tree, b_rows)
        self._trees.append((tree, "Niche_Products", b_rows))
        _load_col_widths("Niche_Products", tree)

    # ------ Tab C: Logistics scoring ------
    def _build_tab_c(self, nb):
        tab = ttk.Frame(nb, padding=(12, 10))
        nb.add(tab, text="Логистический скоринг")

        pct = self.data.get("logistics_high_risk_pct", 0)
        cnt = self.data.get("logistics_high_risk_count", 0)
        med = self.data.get("median_price")
        total = len(self.data.get("products", []))

        # Metric card
        card = tk.Frame(tab, bg="#fff5f5" if pct > 10 else "#f0fff0", bd=1, relief=tk.GROOVE)
        card.pack(fill=tk.X, pady=(0, 14), ipady=10)

        tk.Label(
            card, text=f"Доля высокорисковых: {pct}%",
            font=("Segoe UI", 20, "bold"),
            bg=card["bg"], fg="#cc0000" if pct > 10 else "#1a7d36",
        ).pack(pady=(4, 0))
        tk.Label(
            card, text=f"Товаров с ценой < 800₽ и тяжёлыми ключевыми словами: {cnt} из {total}"
                       f"  |  Медианная цена: {_fmt_price(med)}",
            font=("Segoe UI", 11), bg=card["bg"], fg="#555",
        ).pack()

        ttk.Separator(tab, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 10))

        # Verdict
        verdict = self.data.get("logistics_verdict", "")
        is_critical = self.data.get("logistics_is_critical", False)
        if is_critical:
            vbox = tk.Frame(tab, bg="#fff5f5", bd=2, relief=tk.SOLID, highlightbackground="#cc0000")
            vbox.pack(fill=tk.X, pady=(0, 10), ipady=8, ipadx=8)
            tk.Label(
                vbox, text="КРИТИЧЕСКОЕ ПРЕДУПРЕЖДЕНИЕ",
                font=("Segoe UI", 13, "bold"), bg="#fff5f5", fg="#cc0000",
            ).pack(pady=(4, 2))
            tk.Label(
                vbox, text=verdict,
                font=("Segoe UI", 11), bg="#fff5f5", fg="#333", wraplength=900,
            ).pack(pady=(0, 4))
        else:
            tk.Label(
                tab, text=verdict or "Средний чек ниши достаточен для комфортной логистики.",
                font=("Segoe UI", 12), fg="#1a7d36", wraplength=900,
            ).pack(fill=tk.X, pady=(0, 10))

        ttk.Separator(tab, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 10))

        # Product detail table
        ttk.Label(tab, text="Детализация по товарам:",
                  font=("Segoe UI", 10, "bold")).pack(anchor=tk.W)
        tf = ttk.Frame(tab)
        tf.pack(fill=tk.BOTH, expand=True)
        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        tree = ttk.Treeview(
            tf, columns=("pos", "title", "price", "risk"),
            show="headings", yscrollcommand=vsb.set, height=10,
        )
        vsb.config(command=tree.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(fill=tk.BOTH, expand=True)

        tree.heading("pos", text="Поз.")
        tree.heading("title", text="Название")
        tree.heading("price", text="Цена")
        tree.heading("risk", text="Риск логистики")
        tree.column("pos", anchor=tk.CENTER, width=50)
        tree.column("title", anchor=tk.W, width=340)
        tree.column("price", anchor=tk.CENTER, width=80)
        tree.column("risk", anchor=tk.CENTER, width=120)

        HIGH_RISK_KEYWORDS = [
            "набор", "комплект", "большой", "большая", "большое",
            "коробка", "оргстекло", "пластик", "дерево", "металл",
            "крупный", "тяжелый", "объемный", "габаритный",
        ]

        c_rows = []
        for pr in self.data.get("products", []):
            is_risk = (
                pr["price"] is not None
                and pr["price"] < 800
                and any(kw in pr["title"].lower() for kw in HIGH_RISK_KEYWORDS)
            )
            row = (pr["pos"], pr["title"], _fmt_price(pr["price"]),
                   "ВЫСОКИЙ" if is_risk else "Низкий")
            c_rows.append(row)
            tree.insert("", tk.END, values=row)

        _make_tree_sortable(tree, c_rows)
        self._trees.append((tree, "Niche_Logistics", c_rows))
        _load_col_widths("Niche_Logistics", tree)

    # ------ Tab D: All products list ------
    def _build_tab_list(self, nb):
        tab = ttk.Frame(nb, padding=(12, 10))
        nb.add(tab, text="Список товаров")

        products = self.data.get("products", [])
        total = len(products)
        ttk.Label(
            tab, text=f"Все товары ({total} шт.)",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor=tk.W, pady=(0, 8))

        tf = ttk.Frame(tab)
        tf.pack(fill=tk.BOTH, expand=True)
        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        hsb = ttk.Scrollbar(tf, orient=tk.HORIZONTAL)

        self.tree_list = ttk.Treeview(
            tf,
            columns=("pos", "title", "reviews", "price", "rating", "seller", "brand"),
            show="headings",
            yscrollcommand=vsb.set,
            xscrollcommand=hsb.set,
            height=18,
        )
        vsb.config(command=self.tree_list.yview)
        hsb.config(command=self.tree_list.xview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree_list.pack(fill=tk.BOTH, expand=True)

        columns_def = [
            ("pos", "Поз.", 45, tk.CENTER),
            ("title", "Название", 280, tk.W),
            ("reviews", "Отзывы", 65, tk.CENTER),
            ("price", "Цена", 75, tk.CENTER),
            ("rating", "Рейтинг", 60, tk.CENTER),
            ("seller", "Продавец", 120, tk.W),
            ("brand", "Бренд", 90, tk.W),
        ]
        for col, hdr, width, anchor in columns_def:
            self.tree_list.heading(col, text=hdr)
            self.tree_list.column(col, anchor=anchor, width=width, minwidth=40)

        list_rows = []
        for pr in products:
            row = (pr["pos"], pr["title"], pr["reviews"],
                   _fmt_price(pr["price"]),
                   str(pr.get("rating", "")) if pr.get("rating") else "—",
                   pr.get("seller_name") or "—",
                   pr.get("brand_name") or "—")
            list_rows.append(row)
            self.tree_list.insert("", tk.END, values=row)

        _make_tree_sortable(self.tree_list, list_rows)
        self._trees.append((self.tree_list, "Niche_List", list_rows))
        _load_col_widths("Niche_List", self.tree_list)

    # ------ Save all ------
    def _save_all(self):
        fn = filedialog.asksaveasfilename(
            parent=self.window, defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Сохранить все таблицы аудита",
        )
        if not fn:
            return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

            wb = Workbook()

            # Sheet 1: Monopoly
            ws1 = wb.active
            ws1.title = "Монополизация"
            ws1.append(["Тип", "Имя", "Доля %"])
            for s in self.data.get("top_sellers", []):
                ws1.append(["Продавец", s["name"], s["share"]])
            ws1.append([])
            ws1.append(["Вердикт", self.data.get("monopoly_verdict", "")])

            # Sheet 2: Newcomer
            ws2 = wb.create_sheet("Шансы новичка")
            ws2.append(["Параметр", "Значение"])
            ws2.append(["Доля новичков", f'{self.data.get("newcomer_share", 0)}%'])
            ws2.append(["Товаров <15 отзывов", self.data.get("newcomer_count", 0)])
            ws2.append(["Вердикт", self.data.get("newcomer_verdict", "")])

            # Sheet 3: Logistics
            ws3 = wb.create_sheet("Логистика")
            ws3.append(["Параметр", "Значение"])
            ws3.append(["Высокорисковых %", f'{self.data.get("logistics_high_risk_pct", 0)}%'])
            ws3.append(["Медианная цена", str(self.data.get("median_price", "N/A"))])
            if self.data.get("logistics_verdict"):
                ws3.append(["Вердикт", self.data.get("logistics_verdict", "")])

            wb.save(fn)
            messagebox.showinfo("Готово", f"Отчёт сохранён:\n{fn}", parent=self.window)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить:\n{e}", parent=self.window)


# ---------------------------------------------------------------------------
# Monitor window: list of pages + actions
# ---------------------------------------------------------------------------
class _MonitorWindow:

    def __init__(self, parent):
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title("Мониторинг страниц")
        self.window.geometry("900x540")
        self.window.minsize(640, 380)
        self.window.transient(parent)
        self._build()

    def _build(self):
        main = ttk.Frame(self.window, padding=(14, 10))
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="Наблюдаемые страницы", font=("Segoe UI", 13, "bold")).pack(anchor=tk.W)
        ttk.Separator(main, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(6, 10))

        tf = ttk.Frame(main)
        tf.pack(fill=tk.BOTH, expand=True)

        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        self.tree = ttk.Treeview(
            tf, columns=("id", "name", "url", "type", "last"),
            show="headings", yscrollcommand=vsb.set, height=12,
        )
        vsb.config(command=self.tree.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(fill=tk.BOTH, expand=True)

        for col, txt, w in [
            ("id", "ID", 35), ("name", "Название", 180),
            ("url", "URL", 280), ("type", "Тип", 90), ("last", "Последний скрап", 140),
        ]:
            self.tree.heading(col, text=txt)
            self.tree.column(col, anchor=tk.W, width=w, minwidth=50)

        self._refresh_list()

        bf = ttk.Frame(main, padding=(0, 8, 0, 0))
        bf.pack(fill=tk.X)

        ttk.Button(bf, text="Обновить выбранную страницу",
                   command=self._update_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bf, text="История изменений",
                   command=self._show_history).pack(side=tk.LEFT, padx=(6, 6))
        ttk.Button(bf, text="Удалить страницу",
                   command=self._delete_selected).pack(side=tk.LEFT, padx=(6, 6))
        ttk.Button(bf, text="Закрыть", command=self.window.destroy).pack(side=tk.RIGHT)

    def _refresh_list(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        pages = db.get_all_pages()
        for p in pages:
            self.tree.insert("", tk.END, values=(
                p["id"], p["name"], p["url"][:60],
                "Поиск" if p["page_type"] == "search" else "Витрина",
                p["last_scraped_at"] or "—",
            ))

    def _get_selected_id(self) -> int | None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Нет выбора", "Выберите страницу из списка.", parent=self.window)
            return None
        vals = self.tree.item(sel[0], "values")
        return int(vals[0])

    def _update_selected(self):
        pid = self._get_selected_id()
        if not pid:
            return
        pages = db.get_all_pages()
        page = next((p for p in pages if p["id"] == pid), None)
        if not page:
            return

        messagebox.showinfo(
            "Обновление",
            f"Запускаю скрапинг страницы:\n{page['url']}\n\n"
            f"Это займёт 20-40 секунд. Дождитесь завершения.",
            parent=self.window,
        )
        threading.Thread(target=self._run_update, args=(page,), daemon=True).start()

    def _run_update(self, page: dict):
        try:
            url = page["url"]
            is_url = url.startswith("http://") or url.startswith("https://")

            def progress_cb(typ, msg):
                self.parent.after(0, lambda: self._set_status(msg))

            if is_url:
                html_path, json_path = scrape_ozon_page(url, headless=True, progress_callback=progress_cb)
            else:
                html_path, json_path = scrape_search_query(url, headless=True, progress_callback=progress_cb)

            parser = OzonParser(html_path)
            products_data = [
                {"id": p.product_id, "title": p.title, "price": p.price,
                 "old_price": p.old_price, "reviews": p.reviews, "rating": p.rating,
                 "seller_name": p.seller_name, "brand_name": p.brand_name,
                 "is_sponsored": p.is_sponsored, "position": p.position}
                for p in parser.products
            ]

            # Detect changes
            changes = db.detect_changes(page["id"], products_data)

            # Save snapshot
            db.save_snapshot(page["id"], products_data)
            db.save_snapshot(page["id"], parser.products)

            self.parent.after(0, self._on_update_done, changes)

            import os as _os
            for f in (html_path, json_path):
                if _os.path.exists(f):
                    _os.remove(f)

        except Exception as e:
            self.parent.after(0, messagebox.showerror, "Ошибка", str(e), self.window)

    def _set_status(self, msg):
        pass

    def _on_update_done(self, changes):
        nc = changes["new_count"]
        cc = changes["changed_count"]
        msg = f"Обновление завершено: {nc} новых, {cc} изменений, {changes['unchanged_count']} без изменений."
        messagebox.showinfo("Готово", msg, parent=self.window)
        self._refresh_list()

        if cc > 0 or nc > 0:
            _ChangeReportWindow(self.window, changes)

    def _show_history(self):
        pid = self._get_selected_id()
        if not pid:
            return
        _HistoryWindow(self.window, pid)

    def _delete_selected(self):
        pid = self._get_selected_id()
        if not pid:
            return
        if messagebox.askyesno("Удалить", "Удалить страницу и всю историю?", parent=self.window):
            db.delete_page(pid)
            self._refresh_list()


# ---------------------------------------------------------------------------
# Change report window (shows what changed)
# ---------------------------------------------------------------------------
class _ChangeReportWindow:

    def __init__(self, parent, changes: dict):
        self.window = tk.Toplevel(parent)
        self.window.title("Обнаружены изменения")
        self.window.geometry("700x500")
        self.window.transient(parent)

        main = ttk.Frame(self.window, padding=(14, 10))
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="Новые товары", font=("Segoe UI", 11, "bold")).pack(anchor=tk.W)
        ttk.Label(main, text=f"{changes['new_count']} новых карточек добавлено").pack(anchor=tk.W, pady=(0, 8))

        ttk.Label(main, text="Изменения", font=("Segoe UI", 11, "bold")).pack(anchor=tk.W)
        tf = ttk.Frame(main)
        tf.pack(fill=tk.BOTH, expand=True)
        vsb = ttk.Scrollbar(tf, orient=tk.VERTICAL)
        tree = ttk.Treeview(tf, columns=("id", "field", "old", "new"), show="headings",
                             yscrollcommand=vsb.set, height=14)
        vsb.config(command=tree.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(fill=tk.BOTH, expand=True)
        tree.heading("id", text="Товар ID")
        tree.heading("field", text="Поле")
        tree.heading("old", text="Старое значение")
        tree.heading("new", text="Новое значение")
        tree.column("id", width=100)
        tree.column("field", width=80)
        tree.column("old", width=150)
        tree.column("new", width=150)

        for pid, diffs in changes["changed"]:
            for field, vals in diffs.items():
                tree.insert("", tk.END, values=(pid, field, str(vals["old"]), str(vals["new"])))

        bf = ttk.Frame(main, padding=(0, 8, 0, 0))
        bf.pack(fill=tk.X)
        ttk.Button(bf, text="Закрыть", command=self.window.destroy).pack(side=tk.RIGHT)


# ---------------------------------------------------------------------------
# History window: price/review changes over time for a page
# ---------------------------------------------------------------------------
class _HistoryWindow:

    def __init__(self, parent, page_id: int):
        self.page_id = page_id
        self.window = tk.Toplevel(parent)
        page_name = db.get_page_name(page_id)
        self.window.title(f"История — {page_name}")
        self.window.geometry("960x640")
        self.window.minsize(700, 480)
        self.window.transient(parent)
        self._build()

    def _build(self):
        main = ttk.Frame(self.window, padding=(14, 10))
        main.pack(fill=tk.BOTH, expand=True)

        pages = db.get_all_pages()
        page = next((p for p in pages if p["id"] == self.page_id), {})
        ttk.Label(main, text=f"Страница: {page.get('name', '')}", font=("Segoe UI", 13, "bold")).pack(anchor=tk.W)
        ttk.Label(main, text=page.get("url", ""), font=("Segoe UI", 9), foreground="#888").pack(anchor=tk.W)
        ttk.Separator(main, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(6, 10))

        # Product list + history detail side by side
        pf = ttk.LabelFrame(main, text="Товары", padding=(8, 6))
        pf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        vsb = ttk.Scrollbar(pf, orient=tk.VERTICAL)
        self.prod_tree = ttk.Treeview(
            pf, columns=("id", "title", "reviews", "price", "change"),
            show="headings", yscrollcommand=vsb.set, height=20,
        )
        vsb.config(command=self.prod_tree.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.prod_tree.pack(fill=tk.BOTH, expand=True)

        for col, txt, w in [
            ("id", "ID", 70), ("title", "Название", 180),
            ("reviews", "Отзывы", 55), ("price", "Цена", 60), ("change", "Статус", 70),
        ]:
            self.prod_tree.heading(col, text=txt)
            self.prod_tree.column(col, anchor=tk.W if col == "title" else tk.CENTER, width=w)

        # Load products from last snapshot
        latest = db.get_last_snapshot(self.page_id)
        for pr in latest:
            self.prod_tree.insert("", tk.END, values=(
                pr["product_id"], pr["title"][:60], pr["reviews"],
                pr["price"] or "—", "—",
            ))

        self.prod_tree.bind("<Double-1>", self._on_product_click)

        # History panel
        hf = ttk.LabelFrame(main, text="История изменений", padding=(8, 6))
        hf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0))

        hvsb = ttk.Scrollbar(hf, orient=tk.VERTICAL)
        self.hist_tree = ttk.Treeview(
            hf, columns=("date", "price", "reviews", "rating"),
            show="headings", yscrollcommand=hvsb.set, height=20,
        )
        hvsb.config(command=self.hist_tree.yview)
        hvsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.hist_tree.pack(fill=tk.BOTH, expand=True)

        for col, txt, w in [
            ("date", "Дата", 140), ("price", "Цена", 70),
            ("reviews", "Отзывы", 70), ("rating", "Рейтинг", 60),
        ]:
            self.hist_tree.heading(col, text=txt)
            self.hist_tree.column(col, anchor=tk.CENTER, width=w)

        ttk.Label(hf, text="Нажмите на товар, чтобы увидеть историю",
                  font=("Segoe UI", 9), foreground="#888").pack(anchor=tk.W, pady=(4, 0))

    def _on_product_click(self, event):
        sel = self.prod_tree.selection()
        if not sel:
            return
        vals = self.prod_tree.item(sel[0], "values")
        product_id = vals[0]
        history = db.get_snapshot_history(self.page_id, product_id)

        for item in self.hist_tree.get_children():
            self.hist_tree.delete(item)
        for h in history:
            self.hist_tree.insert("", tk.END, values=(
                h["scraped_at"], h["price"] or "—", h["reviews"], h["rating"] or "—",
            ))


# ---------------------------------------------------------------------------
# Main application
# ---------------------------------------------------------------------------
class OzonAnalyzerApp:

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Ozon Анализатор Конкурентов")
        self.root.geometry("780x560")
        self.root.minsize(620, 460)

        self._style = ttk.Style()
        self._style.theme_use("clam")

        self._style.configure("Title.TLabel", font=("Segoe UI", 15, "bold"))
        self._style.configure("Section.TLabelframe.Label", font=("Segoe UI", 10, "bold"))
        self._style.configure("Action.TButton", font=("Segoe UI", 9), padding=(10, 6))
        self._style.configure("Browse.TButton", font=("Segoe UI", 10), padding=(10, 6))
        self._style.configure("Status.TLabel", font=("Segoe UI", 9), foreground="#555555")

        self._parser = None
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        db.init_db()
        self._build_ui()
        self._load_last_path()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=(20, 16))
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="Ozon Аналитика", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Separator(main, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(8, 14))

        # ---- File selection ----
        fs = ttk.LabelFrame(main, text="Файл данных", padding=(12, 8))
        fs.pack(fill=tk.X)
        fr = ttk.Frame(fs)
        fr.pack(fill=tk.X)

        self.file_path_var = tk.StringVar(value="Файл не выбран...")
        ttk.Entry(fr, textvariable=self.file_path_var, state="readonly",
                  font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(fr, text="Обзор / Выбрать файл", style="Browse.TButton",
                   command=self._browse_file).pack(side=tk.RIGHT)

        # ---- URL loading ----
        url_section = ttk.LabelFrame(main, text="ИЛИ загрузить по ссылке / поисковому запросу", padding=(12, 8))
        url_section.pack(fill=tk.X, pady=(12, 0))
        url_row = ttk.Frame(url_section)
        url_row.pack(fill=tk.X)

        self.url_var = tk.StringVar(value="")
        ttk.Entry(url_row, textvariable=self.url_var,
                  font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        self.headless_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(url_row, text="Headless (фоновый)", variable=self.headless_var).pack(
            side=tk.LEFT, padx=(0, 6))
        self.btn_load_url = ttk.Button(url_row, text="Загрузить страницу",
                                        style="Browse.TButton",
                                        command=self._start_loading_url)
        self.btn_load_url.pack(side=tk.RIGHT)

        # ---- Mode selector ----
        ms = ttk.LabelFrame(main, text="Режим анализа", padding=(12, 8))
        ms.pack(fill=tk.X, pady=(12, 0))

        mf = ttk.Frame(ms)
        mf.pack(fill=tk.X)

        self.mode_var = tk.StringVar(value="seller")
        ttk.Radiobutton(mf, text="Витрина магазина", variable=self.mode_var,
                        value="seller", command=self._on_mode_change).pack(side=tk.LEFT, padx=(0, 20))
        ttk.Radiobutton(mf, text="Поисковая выдача (SERP)", variable=self.mode_var,
                        value="search", command=self._on_mode_change).pack(side=tk.LEFT)

        # ---- Store mode buttons ----
        self._store_frame = ttk.LabelFrame(main, text="Анализ витрины магазина", padding=(12, 12))
        self._store_frame.pack(fill=tk.X, pady=(12, 0))
        bg = ttk.Frame(self._store_frame)
        bg.pack(fill=tk.X)

        self.btn_abc = ttk.Button(bg, text="ABC-анализ матрицы",
                                  style="Action.TButton",
                                  command=lambda: self._start_analysis("abc"))
        self.btn_abc.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        self.btn_freq = ttk.Button(bg, text="Частотный анализ (Теги)",
                                   style="Action.TButton",
                                   command=lambda: self._start_analysis("frequency"))
        self.btn_freq.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))

        self.btn_summary = ttk.Button(bg, text="Сводная статистика",
                                      style="Action.TButton",
                                      command=lambda: self._start_analysis("summary"))
        self.btn_summary.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 0))

        # ---- Search mode buttons ----
        self._search_frame = ttk.LabelFrame(main, text="Анализ поисковой выдачи", padding=(12, 12))
        self._search_frame.pack(fill=tk.X, pady=(12, 0))

        sg = ttk.Frame(self._search_frame)
        sg.pack(fill=tk.X)

        self.btn_ad = ttk.Button(sg, text="Анализ рекламного давления",
                                 style="Action.TButton",
                                 command=lambda: self._start_analysis("ad_pressure"))
        self.btn_ad.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        self.btn_organic = ttk.Button(sg, text="Органический ценз (Топ-20)",
                                      style="Action.TButton",
                                      command=lambda: self._start_analysis("organic_top20"))
        self.btn_organic.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))

        self.btn_price = ttk.Button(sg, text="Ценовые коридоры",
                                     style="Action.TButton",
                                     command=lambda: self._start_analysis("price_corridors"))
        self.btn_price.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 0))

        # ---- Niche audit button ----
        self._niche_frame = ttk.LabelFrame(main, text="Глубокий аудит", padding=(12, 12))
        self._niche_frame.pack(fill=tk.X, pady=(12, 0))
        ng = ttk.Frame(self._niche_frame)
        ng.pack(fill=tk.X)

        self.btn_niche = ttk.Button(ng, text="Глубокий аудит ниши",
                                     style="Action.TButton",
                                     command=lambda: self._start_analysis("niche_audit"))
        self.btn_niche.pack(fill=tk.X, expand=True)

        # ---- Monitoring ----
        self._mon_frame = ttk.LabelFrame(main, text="Мониторинг изменений", padding=(12, 10))
        self._mon_frame.pack(fill=tk.X, pady=(12, 0))
        mg = ttk.Frame(self._mon_frame)
        mg.pack(fill=tk.X)

        self.btn_add_mon = ttk.Button(mg, text="+ Добавить текущую страницу в базу",
                                       style="Action.TButton",
                                       command=self._add_current_to_monitoring)
        self.btn_add_mon.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        self.btn_open_mon = ttk.Button(mg, text="Список страниц и история",
                                        style="Action.TButton",
                                        command=self._open_monitor_window)
        self.btn_open_mon.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 0))

        # ---- Loading / status ----
        self.loading_frame = ttk.Frame(main)
        self.progress_bar = ttk.Progressbar(self.loading_frame, mode="indeterminate", length=300)
        self.loading_label = ttk.Label(self.loading_frame, text="Загрузка и анализ данных...",
                                       style="Status.TLabel")
        self.progress_bar.pack(pady=(4, 0))
        self.loading_label.pack()

        self.status_bar = ttk.Label(main, text="Готов к работе", style="Status.TLabel", anchor=tk.W)
        self.status_bar.pack(fill=tk.X, side=tk.BOTTOM, pady=(12, 0))

        self._update_search_buttons()

    # ------------------------------------------------------------------
    # Mode switching
    # ------------------------------------------------------------------
    def _on_mode_change(self):
        self._update_search_buttons()
        _save_config({"mode": self.mode_var.get()})

    def _update_search_buttons(self):
        mode = self.mode_var.get()
        state = tk.NORMAL if mode == "search" else tk.DISABLED
        self.btn_ad.config(state=state)
        self.btn_organic.config(state=state)
        self.btn_price.config(state=state)
        self.btn_niche.config(state=state)

    # ------------------------------------------------------------------
    # File / config
    # ------------------------------------------------------------------
    def _load_last_path(self):
        cfg = _load_config()
        lp = cfg.get("last_file_path", "")
        if lp and os.path.exists(lp):
            self.file_path_var.set(lp)
            self.status_bar.config(text=f"Загружен: {os.path.basename(lp)}")
        last_url = cfg.get("last_url", "")
        if last_url:
            self.url_var.set(last_url)
        saved_mode = cfg.get("mode", "seller")
        self.mode_var.set(saved_mode)
        self._on_mode_change()

    def _browse_file(self):
        fn = filedialog.askopenfilename(
            parent=self.root, title="Выберите HTML-файл Ozon",
            filetypes=[("HTML files", "*.html"), ("All files", "*.*")],
        )
        if not fn:
            return
        self.file_path_var.set(fn)
        _save_config({"last_file_path": fn})
        self.status_bar.config(text=f"Выбран: {os.path.basename(fn)}")

    # ------------------------------------------------------------------
    # URL loading via Playwright
    # ------------------------------------------------------------------
    def _start_loading_url(self):
        raw = self.url_var.get().strip()
        if not raw:
            messagebox.showwarning("Пусто", "Введите URL или поисковый запрос.")
            return

        self._set_buttons_state(tk.DISABLED)
        self.btn_load_url.config(state=tk.DISABLED)
        self._show_loading()
        self.status_bar.config(text="Загрузка страницы через браузер...")

        threading.Thread(target=self._load_url_thread, args=(raw,), daemon=True).start()

    def _load_url_thread(self, raw_value: str):
        try:
            is_url = raw_value.startswith("http://") or raw_value.startswith("https://")
            headless = self.headless_var.get()

            def progress_cb(typ, msg):
                self.root.after(0, self._update_progress, msg)

            if is_url:
                html_path, json_path = scrape_ozon_page(
                    raw_value,
                    headless=headless,
                    progress_callback=progress_cb,
                )
            else:
                html_path, json_path = scrape_search_query(
                    raw_value,
                    headless=headless,
                    progress_callback=progress_cb,
                )

            self.root.after(0, self._on_url_loaded, html_path, raw_value)

        except Exception as e:
            self.root.after(0, self._show_error, str(e))
            self.root.after(0, self._on_url_done)

    def _update_progress(self, msg):
        self.status_bar.config(text=msg)

    def _on_url_loaded(self, filepath, raw_value):
        self.file_path_var.set(filepath)
        _save_config({"last_file_path": filepath, "last_url": raw_value, "mode": self.mode_var.get()})
        self.status_bar.config(text=f"Загружено: {os.path.basename(filepath)}")
        self._on_url_done()

    def _on_url_done(self):
        self._hide_loading()
        self._set_buttons_state(tk.NORMAL)
        self.btn_load_url.config(state=tk.NORMAL)
        self._update_search_buttons()

    # ------------------------------------------------------------------
    # Monitoring
    # ------------------------------------------------------------------
    def _add_current_to_monitoring(self):
        url = self.url_var.get().strip()
        fp = self.file_path_var.get().strip()
        if not url and (not fp or fp == "Файл не выбран..."):
            messagebox.showwarning("Нет данных", "Сначала загрузите страницу или введите URL.")
            return
        if not url:
            url = fp
        db.add_page(url, page_type=self.mode_var.get())
        messagebox.showinfo("Готово", f"Страница добавлена в мониторинг:\n{url[:60]}")
        self.status_bar.config(text=f"Добавлено: {url[:50]}")

    def _open_monitor_window(self):
        _MonitorWindow(self.root)

    # ------------------------------------------------------------------
    # Loading / busy state
    # ------------------------------------------------------------------
    def _set_buttons_state(self, state):
        for btn in (self.btn_abc, self.btn_freq, self.btn_summary,
                    self.btn_ad, self.btn_organic, self.btn_price,
                    self.btn_niche):
            btn.config(state=state)

    def _show_loading(self):
        self.loading_frame.pack(fill=tk.X, pady=(12, 0))
        self.progress_bar.start(10)

    def _hide_loading(self):
        self.progress_bar.stop()
        self.loading_frame.pack_forget()

    # ------------------------------------------------------------------
    # Threaded analysis dispatch
    # ------------------------------------------------------------------
    def _start_analysis(self, analysis_type):
        fp = self.file_path_var.get().strip()
        if not fp or fp == "Файл не выбран...":
            messagebox.showwarning("Нет файла", "Пожалуйста, сначала выберите HTML-файл.")
            return

        self._set_buttons_state(tk.DISABLED)
        self._show_loading()
        self.status_bar.config(text="Выполняется анализ...")

        threading.Thread(target=self._run, args=(fp, analysis_type), daemon=True).start()

    def _run(self, file_path, analysis_type):
        try:
            self._parser = OzonParser(file_path)
            parser = self._parser

            dispatch = {
                "abc": (self._show_abc, parser.analyze_abc()),
                "frequency": (self._show_frequency, parser.analyze_frequency()),
                "summary": (self._show_summary, parser.analyze_summary()),
                "ad_pressure": (self._show_ad_pressure, parser.analyze_ad_pressure()),
                "organic_top20": (self._show_organic_top20, parser.analyze_organic_top20()),
                "price_corridors": (self._show_price_corridors, parser.analyze_price_corridors()),
                "niche_audit": (self._show_niche_audit, parser.analyze_niche_audit()),
            }

            callback, results = dispatch[analysis_type]
            self.root.after(0, callback, results)

        except Exception as e:
            self.root.after(0, self._show_error, str(e))
        finally:
            self.root.after(0, self._on_done)

    def _on_done(self):
        self._hide_loading()
        self._set_buttons_state(tk.NORMAL)
        self._update_search_buttons()
        self.status_bar.config(text="Готов к работе")

    def _show_error(self, msg):
        messagebox.showerror("Ошибка анализа", f"Не удалось обработать файл:\n\n{msg}")

    # ------------------------------------------------------------------
    # Window builders: store mode
    # ------------------------------------------------------------------
    def _show_abc(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет данных для ABC-анализа.")
            return
        headers = ["№", "Название товара", "Отзывы", "Доля %", "Накопит. %", "Категория"]
        rows = [(i, r["title"], r["reviews"], r["share"], r["cumulative_share"], r["category"])
                for i, r in enumerate(results, 1)]
        _ReportWindow(self.root, "ABC-анализ матрицы", headers, rows)

    def _show_frequency(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет данных для частотного анализа.")
            return
        headers = ["№", "Тег / Слово", "Вес (сумма отзывов)"]
        rows = [(i, w, wt) for i, (w, wt) in enumerate(results, 1)]
        _ReportWindow(self.root, "Частотный анализ (Теги)", headers, rows)

    def _show_summary(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет данных для сводной статистики.")
            return
        pairs = [
            ("Режим страницы", "Витрина магазина" if results.get("mode") == "seller" else "Поисковая выдача"),
            ("Всего товаров (уникальных)", str(results["total_items"])),
            ("Всего отзывов", str(results["total_reviews"])),
            ("Среднее кол-во отзывов на товар", str(results["avg_reviews"])),
        ]
        if results["avg_price"] is not None:
            pairs.append(("Средняя цена (из найденных)", _fmt_price(results["avg_price"])))
            pairs.append(("Потенциальная выручка (прокси)", _fmt_price(results["potential_revenue"])))
        pairs.append(("Товаров с указанием цены", str(results["products_with_price"])))
        pairs.append(("Спонсорских / рекламных", str(results["sponsored_count"])))
        _StaticReportWindow(self.root, "Сводная статистика", pairs)

    # ------------------------------------------------------------------
    # Window builders: SERP mode
    # ------------------------------------------------------------------
    def _show_ad_pressure(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет данных для анализа рекламного давления.")
            return
        total = results["total_items"]
        sp = results["sponsored_count"]
        org = results["organic_count"]
        share = results["ad_share"]

        pairs = [
            ("Всего товаров на странице", str(total)),
            ("Рекламных / спонсорских", str(sp)),
            ("Органических", str(org)),
            ("Доля рекламы (Ad Share)", f"{share}%"),
        ]
        _StaticReportWindow(self.root, "Анализ рекламного давления", pairs)

        # Also show position table
        headers = ["Позиция", "Тип", "Название"]
        rows = []
        for item in results.get("ad_items", []):
            rows.append((item["pos"], "Реклама", item["title"]))
        for item in results.get("organic_items", []):
            rows.append((item["pos"], "Органика", item["title"]))
        rows.sort(key=lambda r: r[0])
        _ReportWindow(self.root, "Рекламное давление — карта позиций", headers, rows)

    def _show_organic_top20(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет органических товаров для анализа.")
            return
        pairs = [
            ("Всего органических товаров", str(results["organic_total"])),
            ("Проанализировано (Топ-20)", str(results["top20_count"])),
            ("Медиана отзывов", str(results["median_reviews"])),
            ("Мин. отзывов для входа в Топ-20", str(results["min_reviews_top20"])),
        ]
        if results["avg_rating"] is not None:
            pairs.append(("Средний рейтинг", str(results["avg_rating"])))
        if results["avg_price"] is not None:
            pairs.append(("Средняя цена", _fmt_price(results["avg_price"])))

        _StaticReportWindow(self.root, "Органический ценз (Топ-20)", pairs)

        headers = ["Позиция", "Название", "Отзывы", "Цена", "Рейтинг"]
        rows = [
            (it["pos"], it["title"], it["reviews"],
             _fmt_price(it["price"]),
             str(it["rating"]) if it["rating"] else "—")
            for it in results.get("items", [])
        ]
        _ReportWindow(self.root, "Топ-20 органических товаров", headers, rows)

    def _show_price_corridors(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет ценовых данных для анализа.")
            return

        med_org = results.get("median_organic_price")
        med_sp = results.get("median_sponsored_price")
        q1 = results.get("q1", 0)
        q3 = results.get("q3", 0)
        segs = results.get("segments", {})

        pairs = [
            ("Медианная цена (органические)", _fmt_price(med_org)),
            ("Медианная цена (рекламные)", _fmt_price(med_sp)),
            ("Граница низкого сегмента (Q1)", _fmt_price(q1)),
            ("Граница высокого сегмента (Q3)", _fmt_price(q3)),
            ("Товаров в низком сегменте", str(segs.get("Низкий", 0))),
            ("Товаров в среднем сегменте", str(segs.get("Средний", 0))),
            ("Товаров в высоком сегменте", str(segs.get("Высокий", 0))),
        ]
        _StaticReportWindow(self.root, "Ценовые коридоры", pairs)

        headers = ["Позиция", "Название", "Цена", "Сегмент", "Тип"]
        rows = [
            (it["pos"], it["title"], _fmt_price(it["price"]),
             it["segment"], "Реклама" if it["is_sponsored"] else "Органика")
            for it in results.get("segment_items", [])
        ]
        _ReportWindow(self.root, "Ценовые коридоры — детализация", headers, rows)

    # ------------------------------------------------------------------
    # Niche audit window
    # ------------------------------------------------------------------
    def _show_niche_audit(self, results):
        if not results:
            messagebox.showinfo("Результат", "Нет данных для аудита ниши.")
            return
        _NicheAuditWindow(self.root, results)

    # ------------------------------------------------------------------
    # Entry point
    # ------------------------------------------------------------------
    def run(self):
        try:
            self.root.mainloop()
        except KeyboardInterrupt:
            self._on_close()

    def _on_close(self):
        try:
            self.root.destroy()
        except Exception:
            pass


if __name__ == "__main__":
    app = OzonAnalyzerApp()
    app.run()
