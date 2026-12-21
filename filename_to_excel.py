# -*- coding: utf-8 -*-
"""
文件名提取 + Excel 对比 工具
Tab1 文件名提取：拖拽收集文件名，按规则处理，导出 Excel
Tab2 Excel 对比：对比两个 Excel，过滤相同/不同，智能排序，差异标红
"""
import os
import re
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

try:
    from pypinyin import lazy_pinyin
    PY_OK = True
except Exception:
    PY_OK = False

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    DND_OK = True
except Exception:
    DND_OK = False

from round_widgets import RoundEntry, RoundButton, RoundSpinbox, RoundCombobox, RoundCheck

# ---------- 深灰主题配色 ----------
C_BG       = "#2B2B2B"   # 主背景（深灰）
C_HEADER   = "#1F1F1F"   # 顶栏
C_PANEL    = "#333333"   # 面板/输入区
C_FIELD    = "#3A3A3A"   # 输入框底色
C_BORDER   = "#3F3F3F"   # 弱化边框
C_TEXT     = "#F5F5F5"   # 主文字（提亮）
C_MUTED    = "#D0D0D0"   # 次要文字（提亮）
C_PH       = "#A8A8A8"   # 占位符（提亮）
C_PRIMARY  = "#5B6EE1"   # 主色
C_PRIMARY_H= "#4A5BC7"
C_SUCCESS  = "#2E9E6B"
C_SUCCESS_H= "#278A5D"
C_DANGER   = "#D64545"
C_DANGER_H = "#C23A3A"
C_ROW_ODD  = "#303030"
C_ROW_EVEN = "#2B2B2B"
C_DIFF     = "#6E2B2B"   # 差异行标红
C_DIFF_SEL = "#8A3535"
C_ACCENT   = "#A5B4FC"


def resource_path(rel):
    """兼容 PyInstaller onefile 的资源路径"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def split_drop_data(data):
    paths, buf, in_brace = [], "", False
    for ch in data:
        if ch == "{":
            in_brace = True
            continue
        elif ch == "}":
            in_brace = False
            continue
        elif ch == " " and not in_brace:
            if buf:
                paths.append(buf)
                buf = ""
            continue
        buf += ch
    if buf:
        paths.append(buf)
    return paths


# ---------- 智能排序 ----------
def smart_sort_key(value):
    """数字按数值升序，字母/中文按拼音逐字升序，数字排在前面。"""
    s = "" if value is None else str(value)
    t = s.strip()
    try:  # 纯数字
        return (0, float(t), "")
    except (ValueError, TypeError):
        pass
    if PY_OK:
        norm = "".join(lazy_pinyin(t)).lower()
    else:
        norm = t.lower()
    return (1, 0.0, norm)


# ---------- 文件读取与对比 ----------
def clean_value(text):
    """清洗单元格文本：去不可见字符、去字符间空格、去首尾空白。"""
    s = str(text)
    # 1) 去掉零宽/不可见字符（零宽空格、BOM、软连字符、零宽不连字等）
    for ch in ("\u200b", "\u200c", "\u200d", "\ufeff", "\u00ad", "\u2060"):
        s = s.replace(ch, "")
    # 2) 把各种 Unicode 空白（不间断空格、窄空格等）统一为普通空格
    s = re.sub(r"[\xa0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000]", " ", s)
    s = s.strip()
    if not s:
        return ""
    # 3) NFKC 规范化先行（全角转半角、兼容字符统一），这样「１ ０」→「1 0」
    import unicodedata
    s = unicodedata.normalize("NFKC", s)
    # 4) 去掉汉字之间、数字之间、汉字与数字之间的空格
    s = re.sub(r"(?<=[\u4e00-\u9fff0-9]) +(?=[\u4e00-\u9fff0-9])", "", s)
    # 5) 去掉汉字与英文字母之间的空格
    s = re.sub(r"(?<=[\u4e00-\u9fff]) +(?=[A-Za-z])", "", s)
    s = re.sub(r"(?<=[A-Za-z]) +(?=[\u4e00-\u9fff])", "", s)
    # 6) 折叠连续空格为一个（纯英文间保留一个分隔）
    s = re.sub(r" +", " ", s)
    # 7) 繁体转简体，避免「彥/彦」等同形异码字被判为不同
    try:
        from opencc import OpenCC
        if not hasattr(clean_value, "_cc"):
            clean_value._cc = OpenCC("t2s")
        s = clean_value._cc.convert(s)
    except Exception:
        pass
    return s.strip()


def is_blank(value):
    """判断单元格是否为空白（None、空串、纯空白或不可见字符）。"""
    if value is None:
        return True
    s = str(value)
    for ch in ("\u200b", "\u200c", "\u200d", "\ufeff", "\u00ad", "\u2060"):
        s = s.replace(ch, "")
    return s.strip() == ""


def _read_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    rows = []
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                if all(is_blank(c) for c in row):   # 整行空白 → 跳过空行
                    continue
                vals = [clean_value(c) for c in row if not is_blank(c)]
                vals = [v for v in vals if v]
                if vals:
                    rows.append(vals)
    finally:
        wb.close()
    return rows


def _read_xls(path):
    import xlrd
    book = xlrd.open_workbook(path)
    rows = []
    for sheet in book.sheets():
        for r in range(sheet.nrows):
            if all(is_blank(sheet.cell_value(r, c)) for c in range(sheet.ncols)):
                continue                       # 跳过空行
            vals = []
            for c in range(sheet.ncols):
                cell = sheet.cell_value(r, c)
                if is_blank(cell):
                    continue
                v = clean_value(cell)
                if v:
                    vals.append(v)
            if vals:
                rows.append(vals)
    return rows


def _read_html(path):
    """从 HTML 表格中提取单元格文本，按 tr 分行。"""
    from html.parser import HTMLParser
    class TP(HTMLParser):
        def __init__(self):
            super().__init__()
            self.in_td = False
            self.rows = []
            self.cur = []
        def handle_starttag(self, tag, attrs):
            if tag == "tr":
                self.cur = []
            elif tag in ("td", "th"):
                self.in_td = True
        def handle_endtag(self, tag):
            if tag in ("td", "th"):
                self.in_td = False
            elif tag == "tr":
                if self.cur:
                    self.rows.append(self.cur)
                    self.cur = []
        def handle_data(self, data):
            if self.in_td:
                t = clean_value(data)
                if t:
                    self.cur.append(t)
    for enc in ("utf-8", "gbk", "gb18030"):
        try:
            with open(path, "r", encoding=enc, errors="strict") as f:
                html = f.read()
            p = TP()
            p.feed(html)
            return p.rows
        except UnicodeDecodeError:
            continue
    return []


def _read_text(path):
    """按行读取纯文本/CSV，CSV 按逗号或制表符拆分单元格。"""
    for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
        try:
            with open(path, "r", encoding=enc) as f:
                content = f.read()
            break
        except UnicodeDecodeError:
            content = None
            continue
    if content is None:
        return []
    rows = []
    sep = "\t" if "\t" in content else ("," if "," in content else None)
    for line in content.splitlines():
        parts = line.split(sep) if sep else [line]
        vals = [clean_value(p.strip().strip('"').strip("'")) for p in parts]
        vals = [v for v in vals if v]
        if vals:                              # 跳过空行
            rows.append(vals)
    return rows


def read_rows(path):
    """读取文件为行列表（已清洗：去空行、去汉字间空格）。按文件头识别真实类型。"""
    with open(path, "rb") as f:
        head = f.read(8)
    if head[:2] == b"PK":                                   # xlsx = zip
        return _read_xlsx(path)
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":    # 老式 xls
        try:
            return _read_xls(path)
        except Exception:
            pass
    lower = head.lower()
    if lower.startswith(b"<html") or lower.startswith(b"<!doctype") or b"<table" in lower:
        rows = _read_html(path)
        if rows:
            return rows
    return _read_text(path)


def read_values(path):
    """读取所有非空文本值（扁平），兼容旧调用。"""
    return [v for row in read_rows(path) for v in row]


def compare_values(path_a, path_b, mode="whole"):
    """
    对比两个文件。返回 [(行号, 值, 在A, 在B, 状态), ...] 已排序。
    mode='whole'：整个表格按内容集合对比（行号=0）
    mode='row'  ：按行号逐行对比（行号从1开始）
    """
    rows_a = read_rows(path_a)
    rows_b = read_rows(path_b)
    result = []
    if mode == "row":
        maxr = max(len(rows_a), len(rows_b))
        for i in range(maxr):
            sa = set(rows_a[i]) if i < len(rows_a) else set()
            sb = set(rows_b[i]) if i < len(rows_b) else set()
            for v in sa | sb:
                ina, inb = v in sa, v in sb
                status = "相同" if ina and inb else ("仅表A" if ina else "仅表B")
                result.append((i + 1, v, ina, inb, status))
        result.sort(key=lambda r: (r[0], smart_sort_key(r[1])))
    else:
        va = set(v for row in rows_a for v in row)
        vb = set(v for row in rows_b for v in row)
        for v in va | vb:
            ina, inb = v in va, v in vb
            status = "相同" if ina and inb else ("仅表A" if ina else "仅表B")
            result.append((0, v, ina, inb, status))
        result.sort(key=lambda r: smart_sort_key(r[1]))
    return result


class NameTransform:
    def __init__(self, prefix="", suffix="", find="", replace="", regex="",
                 use_stem=False, keep_cn=False, keep_digit=False,
                 lower=False, upper=False, numbering=False,
                 number_start=1, number_step=1, digits=3):
        self.prefix, self.suffix = prefix, suffix
        self.find, self.replace, self.regex = find, replace, regex
        self.use_stem, self.keep_cn, self.keep_digit = use_stem, keep_cn, keep_digit
        self.lower, self.upper, self.numbering = lower, upper, numbering
        self.number_start, self.number_step, self.digits = number_start, number_step, digits

    def apply_batch(self, names):
        results, n = [], self.number_start
        for name in names:
            v = name
            if self.use_stem:
                v = os.path.splitext(v)[0]
            if self.find:
                v = v.replace(self.find, self.replace)
            if self.regex:
                try:
                    m = re.search(self.regex, v)
                    v = m.group(1) if m and m.groups() else (m.group(0) if m else v)
                except re.error:
                    pass
            if self.keep_cn or self.keep_digit:
                if self.keep_cn and self.keep_digit:
                    pat = r"[^\u4e00-\u9fff0-9]"
                elif self.keep_cn:
                    pat = r"[^\u4e00-\u9fff]"
                else:
                    pat = r"[^0-9]"
                v = re.sub(pat, "", v)
            if self.lower:
                v = v.lower()
            if self.upper:
                v = v.upper()
            v = self.prefix + v + self.suffix
            if self.numbering:
                v = str(n).zfill(self.digits) + "_" + v
                n += self.number_step
            results.append(v)
        return results


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("文件名提取 · Excel 对比 工具")
        self.root.geometry("1200x800")
        self.root.minsize(1060, 680)
        self.root.configure(bg=C_BG)
        # 应用图标（Windows 用 ico，macOS/Linux 用 png）
        try:
            if sys.platform == "win32":
                ico = resource_path("app.ico")
                if os.path.exists(ico):
                    self.root.iconbitmap(ico)
            else:
                png = resource_path("app.png")
                if os.path.exists(png):
                    self._app_icon = tk.PhotoImage(file=png)
                    self.root.iconphoto(True, self._app_icon)
        except Exception:
            pass

        self.items = []
        self.ph = {}
        self.entries = {}
        # 对比数据
        self.cmp_rows = []
        self.cmp_mode = tk.StringVar(value="whole")   # whole=整个表格, row=同行
        self.cmp_path_a = ""
        self.cmp_path_b = ""
        self.cmp_filter = tk.StringVar(value="全部")
        self.cmp_order = tk.StringVar(value="升序")
        self._filter_labels = {
            "全部": "全部", "只看相同": "只看相同", "只看不同": "只看不同",
            "仅表A": "仅表A不同", "仅表B": "仅表B不同",
        }

        self._apply_style()
        self._build_ui()

    # ---------- 圆角控件辅助 ----------
    def _btn(self, parent, text, command=None, kind="normal", width=100):
        colors = {
            "normal": (C_PANEL, "#454545", C_TEXT),
            "primary": (C_PRIMARY, C_PRIMARY_H, "white"),
            "success": (C_SUCCESS, C_SUCCESS_H, "white"),
            "danger": (C_DANGER, C_DANGER_H, "white"),
        }
        bg, hover, fg = colors.get(kind, colors["normal"])
        bold = kind in ("success", "primary")
        return RoundButton(parent, text=text, command=command, bg=bg, hover=hover,
                           fg=fg, width=width,
                           font=("Microsoft YaHei UI", 10, "bold") if bold
                           else ("Microsoft YaHei UI", 10))

    # ---------- 样式 ----------
    def _apply_style(self):
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except Exception:
            pass

        st.configure("TFrame", background=C_BG)
        st.configure("TLabel", background=C_BG, foreground=C_TEXT,
                     font=("Microsoft YaHei UI", 10))
        st.configure("Muted.TLabel", background=C_BG, foreground=C_MUTED,
                     font=("Microsoft YaHei UI", 9))

        # 按钮/输入框使用自绘圆角控件（round_widgets），此处只保留 ttk 基础样式
        st.configure("TButton", font=("Microsoft YaHei UI", 10))
        st.configure("TEntry", foreground=C_TEXT, fieldbackground=C_FIELD)
        # 下拉框（用于过滤/排序）：无边框、暗色
        st.configure("TCombobox", fieldbackground=C_FIELD, background=C_FIELD,
                     foreground=C_TEXT, arrowcolor=C_MUTED, borderwidth=0,
                     relief="flat", padding=3)

        # 勾选框：选中后框变主色、文字变亮紫，明显可见
        st.configure("TCheckbutton", background=C_BG, foreground=C_TEXT,
                     font=("Microsoft YaHei UI", 10), indicatorsize=17,
                     indicatorcolor=C_FIELD, indicatorforeground="white")
        st.map("TCheckbutton",
               indicatorcolor=[("selected", C_PRIMARY), ("!selected", C_FIELD)],
               foreground=[("selected", C_ACCENT), ("!selected", C_TEXT)],
               background=[("active", C_BG)])

        st.configure("Treeview", background=C_ROW_EVEN, fieldbackground=C_ROW_EVEN,
                     foreground=C_TEXT, rowheight=27,
                     font=("Microsoft YaHei UI", 9), borderwidth=0)
        st.configure("Treeview.Heading", background="#3A3A3A", foreground=C_ACCENT,
                     font=("Microsoft YaHei UI", 9, "bold"), relief="flat", padding=5)
        st.map("Treeview.Heading", background=[("active", "#454545")])
        st.map("Treeview", background=[("selected", C_PRIMARY)],
               foreground=[("selected", "white")])

        # Notebook 标签
        st.configure("TNotebook", background=C_BG, borderwidth=0)
        st.configure("TNotebook.Tab", background=C_PANEL, foreground=C_MUTED,
                     padding=(20, 9), font=("Microsoft YaHei UI", 11, "bold"),
                     borderwidth=0)
        st.map("TNotebook.Tab",
               background=[("selected", C_PRIMARY)],
               foreground=[("selected", "white")])

    # ---------- UI 主结构 ----------
    def _build_ui(self):
        header = tk.Frame(self.root, bg=C_HEADER, height=70)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        tk.Label(header, text="文件名提取 · Excel 对比工具", bg=C_HEADER, fg="white",
                 font=("Microsoft YaHei UI", 16, "bold")).pack(side=tk.LEFT, padx=22)
        tk.Label(header, text="拖拽提取  ·  智能对比  ·  差异标红", bg=C_HEADER,
                 fg=C_ACCENT, font=("Microsoft YaHei UI", 10)).pack(side=tk.LEFT, padx=(8, 0))

        self.status = tk.Label(self.root, text="准备就绪",
                               bg="#1F1F1F", fg=C_ACCENT, anchor="w",
                               font=("Microsoft YaHei UI", 10), padx=14, pady=6)
        self.status.pack(fill=tk.X, side=tk.BOTTOM)

        # 自绘圆角 Tab 按钮
        tabbar = ttk.Frame(self.root)
        tabbar.pack(fill=tk.X, padx=12, pady=(10, 0))
        self.tab_extract_btn = self._btn(tabbar, "  文件名提取  ",
                                         lambda: self.switch_tab("extract"), "primary", 128)
        self.tab_extract_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.tab_compare_btn = self._btn(tabbar, "  Excel 对比  ",
                                         lambda: self.switch_tab("compare"), "normal", 128)
        self.tab_compare_btn.pack(side=tk.LEFT)

        content = ttk.Frame(self.root)
        content.pack(fill=tk.BOTH, expand=True, padx=12, pady=(6, 8))
        self.tab_extract = ttk.Frame(content)
        self.tab_compare = ttk.Frame(content)
        self._build_extract_tab(self.tab_extract)
        self._build_compare_tab(self.tab_compare)
        self.current_tab = "extract"
        self.tab_extract.pack(fill=tk.BOTH, expand=True)

    def switch_tab(self, which):
        self.current_tab = which
        if which == "extract":
            self.tab_compare.pack_forget()
            self.tab_extract.pack(fill=tk.BOTH, expand=True)
            self.tab_extract_btn.config(bg=C_PRIMARY, fg="white")
            self.tab_compare_btn.config(bg=C_PANEL, fg=C_TEXT)
        else:
            self.tab_extract.pack_forget()
            self.tab_compare.pack(fill=tk.BOTH, expand=True)
            self.tab_compare_btn.config(bg=C_PRIMARY, fg="white")
            self.tab_extract_btn.config(bg=C_PANEL, fg=C_TEXT)

    # ---------- Tab1：文件名提取 ----------
    def _build_extract_tab(self, parent):
        toolbar = ttk.Frame(parent)
        toolbar.pack(fill=tk.X, pady=(12, 10), padx=12)
        self._btn(toolbar, "＋ 添加文件", self.add_files, "primary", 104).pack(side=tk.LEFT, padx=(0, 8), pady=2)
        self._btn(toolbar, "＋ 添加文件夹", self.add_folder, "primary", 118).pack(side=tk.LEFT, padx=(0, 8), pady=2)
        self._btn(toolbar, "删除选中", self.remove_selected, "normal", 90).pack(side=tk.LEFT, padx=(0, 8), pady=2)
        self._btn(toolbar, "清空列表", self.clear_all, "danger", 90).pack(side=tk.LEFT, pady=2)
        self._btn(toolbar, "导出 Excel  ↗", self.export_excel, "success", 130).pack(side=tk.RIGHT, pady=2)

        paned = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))
        self.paned = paned

        left = ttk.Frame(paned, padding=(0, 0, 8, 0))
        paned.add(left, weight=3)
        title_row = ttk.Frame(left)
        title_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(title_row, text="文件列表（实时预览）",
                  font=("Microsoft YaHei UI", 11, "bold")).pack(side=tk.LEFT)
        self.count_badge = tk.Label(title_row, text="已导入 0 个", bg=C_PRIMARY,
                                    fg="white", font=("Microsoft YaHei UI", 9, "bold"),
                                    padx=10, pady=2)
        self.count_badge.pack(side=tk.LEFT, padx=(12, 0))

        tree_wrap = ttk.Frame(left)
        tree_wrap.pack(fill=tk.BOTH, expand=True)
        cols = ("no", "name", "source")
        tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", selectmode="extended")
        tree.heading("no", text="#")
        tree.heading("name", text="处理后文件名")
        tree.heading("source", text="来源路径")
        tree.column("no", width=48, anchor=tk.CENTER, stretch=tk.NO)
        tree.column("name", width=230, anchor=tk.W)
        tree.column("source", width=440, anchor=tk.W)
        tree.tag_configure("oddrow", background=C_ROW_ODD)
        tree.tag_configure("evenrow", background=C_ROW_EVEN)
        vsb = ttk.Scrollbar(tree_wrap, orient=tk.VERTICAL, command=tree.yview)
        hsb = ttk.Scrollbar(tree_wrap, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree = tree
        if DND_OK:
            tree.drop_target_register(DND_FILES)
            tree.dnd_bind("<<Drop>>", self.on_drop)
            left.drop_target_register(DND_FILES)
            left.dnd_bind("<<Drop>>", self.on_drop)

        right = ttk.Frame(paned, padding=(10, 0, 0, 0))
        paned.add(right, weight=2)

        g1 = ttk.Frame(right, padding=10)
        g1.pack(fill=tk.X)
        tk.Label(g1, text="字符处理", bg=C_BG, fg=C_ACCENT,
                 font=("Microsoft YaHei UI", 10, "bold")).grid(
                     row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))
        self.var_stem = tk.BooleanVar(value=False)
        self.var_keep_cn = tk.BooleanVar(value=False)
        self.var_keep_digit = tk.BooleanVar(value=False)
        self.var_lower = tk.BooleanVar(value=False)
        self.var_upper = tk.BooleanVar(value=False)
        self.var_num = tk.BooleanVar(value=False)
        checks = [
            ("去掉扩展名", self.var_stem), ("只保留汉字", self.var_keep_cn),
            ("只保留数字", self.var_keep_digit), ("全部小写", self.var_lower),
            ("全部大写", self.var_upper), ("添加序号", self.var_num),
        ]
        for idx, (text, var) in enumerate(checks):
            r, c = divmod(idx, 2)
            RoundCheck(g1, text=text, variable=var,
                       command=self.refresh_preview).grid(row=r + 1, column=c,
                                                          sticky="w", padx=(0, 18), pady=5)
        numrow = ttk.Frame(g1)
        numrow.grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(numrow, text="起始：").pack(side=tk.LEFT)
        self.spin_start = RoundSpinbox(numrow, from_=0, to=99999, width=54, value="1",
                                       command=self.refresh_preview)
        self.spin_start.pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(numrow, text="位数：").pack(side=tk.LEFT)
        self.spin_digits = RoundSpinbox(numrow, from_=1, to=8, width=50, value="3",
                                        command=self.refresh_preview)
        self.spin_digits.pack(side=tk.LEFT)

        g2 = ttk.Frame(right, padding=10)
        g2.pack(fill=tk.X, pady=(12, 0))
        tk.Label(g2, text="文本处理", bg=C_BG, fg=C_ACCENT,
                 font=("Microsoft YaHei UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 6))
        self._entry_row(g2, "前缀：", "prefix", "例如：IMG_")
        self._entry_row(g2, "后缀：", "suffix", "例如：_备份")
        self._entry_row(g2, "查找：", "find", "要替换掉的文本")
        self._entry_row(g2, "替换为：", "replace", "替换后的文本")
        self._entry_row(g2, "正则提取：", "regex", "(\\d+) 提取第一段数字")

        g3 = ttk.Frame(right, padding=(10, 0, 10, 10))
        g3.pack(fill=tk.X)
        self._btn(g3, "↺ 重置全部规则", self.reset_rules, "normal", 150).pack(fill=tk.X, pady=2)
        tk.Label(g3, text="提示：「只保留汉字」与「只保留数字」可同时勾选",
                 bg=C_BG, fg=C_MUTED, font=("Microsoft YaHei UI", 9),
                 wraplength=380, justify="left").pack(anchor=tk.W, pady=(8, 0))

        def init_pane():
            try:
                self.paned.sashpos(0, max(560, self.root.winfo_width() - 470))
            except Exception:
                pass
        self.root.after(100, init_pane)

    def _entry_row(self, parent, label, attr, placeholder):
        row = ttk.Frame(parent)
        row.pack(fill=tk.X, pady=3)
        ttk.Label(row, text=label, width=9, anchor="w").pack(side=tk.LEFT)
        entry = RoundEntry(row, width=200, placeholder=placeholder)
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.ph[attr] = placeholder
        self.entries[attr] = entry
        setattr(self, "var_" + attr, entry.var)
        entry.var.trace_add("write", lambda *a: self.refresh_preview())

    def _text(self, attr):
        value = getattr(self, "var_" + attr).get()
        return "" if value == self.ph.get(attr) else value

    # ---------- Tab2：文件对比 ----------
    def _build_compare_tab(self, parent):
        top = ttk.Frame(parent)
        top.pack(fill=tk.X, padx=12, pady=(12, 8))
        ttk.Label(top, text="表 A：").grid(row=0, column=0, sticky="w", pady=4)
        self.cmp_name_a = tk.StringVar(value="")
        RoundEntry(top, width=430, textvariable=self.cmp_name_a).grid(row=0, column=1, sticky="w", padx=(0, 8), pady=2)
        self._btn(top, "选择…", self.choose_file_a, "normal", 66).grid(row=0, column=2, pady=2)

        ttk.Label(top, text="表 B：").grid(row=1, column=0, sticky="w", pady=4)
        self.cmp_name_b = tk.StringVar(value="")
        RoundEntry(top, width=430, textvariable=self.cmp_name_b).grid(row=1, column=1, sticky="w", padx=(0, 8), pady=2)
        self._btn(top, "选择…", self.choose_file_b, "normal", 66).grid(row=1, column=2, pady=2)

        self._btn(top, "开始对比", self.run_compare, "primary", 108).grid(row=0, column=3, rowspan=2, padx=(16, 0), pady=2)
        self._btn(top, "导出结果  ↗", self.export_compare, "success", 120).grid(row=0, column=4, rowspan=2, padx=(8, 0), pady=2)

        hint = tk.Label(top, text="拖入：第1个→表A，第2个→表B；自动去空行、去汉字间空格。支持 Excel/xls/CSV/txt",
                        bg=C_BG, fg=C_MUTED, font=("Microsoft YaHei UI", 9))
        hint.grid(row=2, column=0, columnspan=5, sticky="w", pady=(6, 0))

        ctrl = ttk.Frame(parent)
        ctrl.pack(fill=tk.X, padx=12, pady=(2, 8))
        ttk.Label(ctrl, text="对比方式：").pack(side=tk.LEFT, padx=(0, 6))
        self.mode_buttons = {}
        for label, key in [("整个表格", "whole"), ("按行对比", "row")]:
            b = self._btn(ctrl, label, lambda k=key: self.set_mode(k), "normal", 92)
            b.pack(side=tk.LEFT, padx=(0, 6))
            self.mode_buttons[key] = b
        ttk.Label(ctrl, text="  过滤：").pack(side=tk.LEFT, padx=(8, 6))
        self.filter_buttons = {}
        for label, key in [("全部", "全部"), ("只看相同", "只看相同"),
                           ("只看不同", "只看不同"), ("仅表A不同", "仅表A"), ("仅表B不同", "仅表B")]:
            b = self._btn(ctrl, label, lambda k=key: self.set_filter(k), "normal", 88)
            b.pack(side=tk.LEFT, padx=(0, 6))
            self.filter_buttons[key] = b
        ttk.Label(ctrl, text=" 排序：").pack(side=tk.LEFT, padx=(8, 6))
        self.order_btn = self._btn(ctrl, "升序 ↓", self.toggle_order, "normal", 80)
        self.order_btn.pack(side=tk.LEFT, padx=(0, 12))
        self.cmp_stat = tk.Label(ctrl, text="共 0 项  ·  相同 0  ·  不同 0",
                                 bg=C_BG, fg=C_MUTED, font=("Microsoft YaHei UI", 10))
        self.cmp_stat.pack(side=tk.LEFT)

        wrap = ttk.Frame(parent)
        wrap.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))
        cols = ("row", "a", "b", "status")
        tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended")
        tree.heading("row", text="行")
        tree.heading("a", text="表格 A 内容")
        tree.heading("b", text="表格 B 内容")
        tree.heading("status", text="状态")
        tree.column("row", width=50, anchor=tk.CENTER, stretch=tk.NO)
        tree.column("a", width=420, anchor=tk.W)
        tree.column("b", width=420, anchor=tk.W)
        tree.column("status", width=100, anchor=tk.CENTER)
        tree.tag_configure("diff", background=C_DIFF, foreground="#FFD6D6")
        tree.tag_configure("same", foreground=C_TEXT)
        # 表头点击排序：行号按数字，其余按智能排序
        self._sort_state = {}
        for col in cols:
            tree.heading(col, command=lambda c=col: self.sort_tree_by(c))
        vsb = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=tree.yview)
        hsb = ttk.Scrollbar(wrap, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.cmp_tree = tree

        # 整个对比页可拖放
        for w in (parent, top, wrap, tree):
            if DND_OK:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_cmp_drop)

    def sort_tree_by(self, col):
        """点击表头排序：行号按数字，内容按智能排序。"""
        items = list(self.cmp_tree.get_children())
        if not items:
            return
        asc = not self._sort_state.get(col, False)
        self._sort_state[col] = asc

        def key_of(iid):
            vals = self.cmp_tree.item(iid, "values")
            idx = {"row": 0, "a": 1, "b": 2, "status": 3}.get(col, 0)
            raw = vals[idx] if idx < len(vals) else ""
            if col == "row":
                try:
                    return (0, int(raw), "")   # 数字排序
                except (ValueError, TypeError):
                    return (1, 0, str(raw))    # — 排最后
            return (0, 0, smart_sort_key(raw))

        ordered = sorted(items, key=key_of, reverse=not asc)
        for pos, iid in enumerate(ordered):
            self.cmp_tree.move(iid, "", pos)

    def set_filter(self, key):
        self.cmp_filter.set(key)
        self.refresh_compare_tree()

    def set_mode(self, key):
        self.cmp_mode.set(key)
        if self.cmp_path_a and self.cmp_path_b:
            self.run_compare()        # 重新读取并按新模式对比
        else:
            self.refresh_compare_tree()
        self._set_status("对比方式：" + ("整个表格（跨行按内容）" if key == "whole" else "按行对比（同一行）"))

    def toggle_order(self):
        self.cmp_order.set("降序" if self.cmp_order.get() == "升序" else "升序")
        self.order_btn.config(text="降序 ↑" if self.cmp_order.get() == "降序" else "升序 ↓")
        self.refresh_compare_tree()

    def _update_mode_buttons(self):
        cur = self.cmp_mode.get()
        labels = {"whole": "整个表格", "row": "按行对比"}
        for key, b in self.mode_buttons.items():
            b.config(bg=C_PRIMARY if key == cur else C_PANEL,
                     text=("● " if key == cur else "") + labels[key])

    def _update_filter_buttons(self):
        cur = self.cmp_filter.get()
        for key, b in self.filter_buttons.items():
            b.config(bg=C_PRIMARY if key == cur else C_PANEL,
                     text=("● " if key == cur else "") + self._filter_labels[key])
        self._update_mode_buttons()

    def _set_cmp_path(self, which, path):
        """设置表 A/B 的文件路径，显示文件名。"""
        name = os.path.basename(path)
        if which == "a":
            self.cmp_path_a = path
            self.cmp_name_a.set(name)
        else:
            self.cmp_path_b = path
            self.cmp_name_b.set(name)

    def on_cmp_drop(self, event):
        paths = split_drop_data(event.data)
        # 允许任意扩展名（按文件头识别），只过滤明显非数据文件的目录
        paths = [p for p in paths if os.path.isfile(p)]
        if not paths:
            return
        # 依次填入：第一个→表A，第二个→表B；都满后再拖则重置从表A开始
        for p in paths:
            if not self.cmp_path_a:
                self._set_cmp_path("a", p)
            elif not self.cmp_path_b:
                self._set_cmp_path("b", p)
            else:
                # 两个都满了：新一轮，清掉旧的，从表A开始
                self.cmp_path_a = ""
                self.cmp_path_b = ""
                self.cmp_name_a.set("")
                self.cmp_name_b.set("")
                self._set_cmp_path("a", p)
        self._set_status(f"表A={os.path.basename(self.cmp_path_a)}  表B={os.path.basename(self.cmp_path_b) or '待拖入'}")
        if self.cmp_path_a and self.cmp_path_b:
            self.run_compare()

    def choose_file_a(self):
        p = filedialog.askopenfilename(title="选择表 A",
                                       filetypes=[("表格和文本", "*.xlsx *.xlsm *.xls *.csv *.txt *.html"), ("所有文件", "*.*")])
        if p:
            self._set_cmp_path("a", p)
            self.run_compare()

    def choose_file_b(self):
        p = filedialog.askopenfilename(title="选择表 B",
                                       filetypes=[("表格和文本", "*.xlsx *.xlsm *.xls *.csv *.txt *.html"), ("所有文件", "*.*")])
        if p:
            self._set_cmp_path("b", p)
            self.run_compare()

    def run_compare(self):
        a = getattr(self, "cmp_path_a", "")
        b = getattr(self, "cmp_path_b", "")
        if not a or not b:
            messagebox.showwarning("提示", "请先选择或拖入两个文件（Excel / txt）")
            return
        if not os.path.isfile(a) or not os.path.isfile(b):
            messagebox.showerror("错误", "文件路径无效")
            return
        try:
            self.cmp_rows = compare_values(a, b, mode=self.cmp_mode.get())
            self.refresh_compare_tree()
            same = sum(1 for r in self.cmp_rows if r[4] == "相同")
            mode_txt = "整个表格" if self.cmp_mode.get() == "whole" else "按行"
            self._set_status(f"{mode_txt}对比完成：共 {len(self.cmp_rows)} 项，相同 {same}，不同 {len(self.cmp_rows)-same}")
        except Exception as e:
            messagebox.showerror("对比失败", str(e))
            self._set_status(f"对比失败：{e}")

    def refresh_compare_tree(self):
        for row in self.cmp_tree.get_children():
            self.cmp_tree.delete(row)
        f = self.cmp_filter.get()
        self._update_filter_buttons()
        rows = list(self.cmp_rows)
        whole = self.cmp_mode.get() == "whole"
        if self.cmp_order.get() == "降序":
            if whole:
                rows.sort(key=lambda r: smart_sort_key(r[1]), reverse=True)
            else:
                # 按行模式：行号始终数字升序，行内内容按降序
                rows.sort(key=lambda r: (r[0], smart_sort_key(r[1])), reverse=False)
                # 先按行号分组，组内内容降序
                from itertools import groupby
                grouped = []
                for rn, grp in groupby(rows, key=lambda r: r[0]):
                    grouped.extend(sorted(grp, key=lambda r: smart_sort_key(r[1]), reverse=True))
                rows = grouped
        shown = 0
        for rowno, v, ina, inb, status in rows:
            if f == "只看相同" and status != "相同":
                continue
            if f == "只看不同" and status == "相同":
                continue
            if f == "仅表A" and status != "仅表A":
                continue
            if f == "仅表B" and status != "仅表B":
                continue
            tag = "same" if status == "相同" else "diff"
            shown += 1
            # 整个表格模式：行号按显示顺序编号 1、2、3…；按行模式：用原始行号
            display_no = shown if whole else rowno
            self.cmp_tree.insert("", tk.END,
                                 values=(display_no, v if ina else "",
                                         v if inb else "", status),
                                 tags=(tag,))
        same = sum(1 for r in self.cmp_rows if r[4] == "相同")
        diff = len(self.cmp_rows) - same
        self.cmp_stat.config(text=f"显示 {shown} / {len(self.cmp_rows)}  ·  相同 {same}  ·  不同 {diff}")

    def export_compare(self):
        if not self.cmp_rows:
            messagebox.showwarning("提示", "请先对比")
            return
        path = filedialog.asksaveasfilename(title="保存对比结果", defaultextension=".xlsx",
                                            filetypes=[("Excel 工作簿", "*.xlsx")],
                                            initialfile="对比结果.xlsx")
        if not path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "对比结果"
            ws.append(["行", "表格 A 内容", "表格 B 内容", "状态"])
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="5B6EE1")
                c.alignment = Alignment(horizontal="center", vertical="center")
            f = self.cmp_filter.get()
            rows = list(self.cmp_rows)
            whole = self.cmp_mode.get() == "whole"
            if self.cmp_order.get() == "降序":
                if whole:
                    rows.sort(key=lambda r: smart_sort_key(r[1]), reverse=True)
                else:
                    from itertools import groupby
                    grouped = []
                    for rn, grp in groupby(sorted(rows, key=lambda r: r[0]), key=lambda r: r[0]):
                        grouped.extend(sorted(grp, key=lambda r: smart_sort_key(r[1]), reverse=True))
                    rows = grouped
            shown = 0
            for rowno, v, ina, inb, status in rows:
                if f == "只看相同" and status != "相同":
                    continue
                if f == "只看不同" and status == "相同":
                    continue
                if f == "仅表A" and status != "仅表A":
                    continue
                if f == "仅表B" and status != "仅表B":
                    continue
                shown += 1
                display_no = shown if whole else rowno
                ws.append([display_no, v if ina else "", v if inb else "", status])
                if status != "相同":
                    for c in ws[ws.max_row]:
                        c.fill = PatternFill("solid", fgColor="FCE8E6")
                        c.font = Font(color="C00000", bold=True)
            for col, w in zip("ABCD", (8, 56, 56, 12)):
                ws.column_dimensions[col].width = w
            ws.freeze_panes = "A2"
            wb.save(path)
            self._set_status(f"对比结果已导出：{path}")
            messagebox.showinfo("完成", f"已导出到：\n{path}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    # ---------- Tab1 逻辑 ----------
    def _set_status(self, text):
        self.status.config(text=text)

    def on_drop(self, event):
        self.add_paths(split_drop_data(event.data))

    def add_files(self):
        paths = filedialog.askopenfilenames(title="选择文件")
        if paths:
            self.add_paths(paths)

    def add_folder(self):
        folder = filedialog.askdirectory(title="选择文件夹")
        if folder:
            self.add_paths([folder])

    def add_paths(self, paths):
        added = 0
        for p in paths:
            p = p.strip().strip('"')
            if not p:
                continue
            if os.path.isdir(p):
                for root, dirs, files in os.walk(p):
                    dirs.sort()
                    files.sort()
                    for f in files:
                        self.items.append((os.path.join(root, f), f))
                        added += 1
            elif os.path.isfile(p):
                self.items.append((p, os.path.basename(p)))
                added += 1
        if added:
            self.refresh_preview()
            self._set_status(f"已添加 {added} 个文件，当前共 {len(self.items)} 个")
        else:
            messagebox.showwarning("提示", "没有识别到可添加的文件")

    def remove_selected(self):
        sel = list(self.tree.selection())
        if not sel:
            return
        idxs = sorted([int(self.tree.item(i, "values")[0]) - 1 for i in sel], reverse=True)
        for i in idxs:
            if 0 <= i < len(self.items):
                del self.items[i]
        self.refresh_preview()
        self._set_status(f"已删除 {len(sel)} 项，剩余 {len(self.items)} 个")

    def clear_all(self):
        if self.items and messagebox.askyesno("确认", "确定清空列表？"):
            self.items.clear()
            self.refresh_preview()
            self._set_status("列表已清空")

    def build_transform(self):
        def safe_int(v, d):
            try:
                return int(str(v).strip())
            except Exception:
                return d
        return NameTransform(
            prefix=self._text("prefix"), suffix=self._text("suffix"),
            find=self._text("find"), replace=self._text("replace"),
            regex=self._text("regex"), use_stem=self.var_stem.get(),
            keep_cn=self.var_keep_cn.get(), keep_digit=self.var_keep_digit.get(),
            lower=self.var_lower.get(), upper=self.var_upper.get(),
            numbering=self.var_num.get(), number_start=safe_int(self.spin_start.get(), 1),
            number_step=1, digits=safe_int(self.spin_digits.get(), 3))

    def processed_names(self):
        return self.build_transform().apply_batch([i[1] for i in self.items])

    def refresh_preview(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        names = self.processed_names()
        for i, ((src, original), new_name) in enumerate(zip(self.items, names), 1):
            tag = "oddrow" if i % 2 else "evenrow"
            self.tree.insert("", tk.END, values=(i, new_name, src), tags=(tag,))
        self.count_badge.config(text=f"已导入 {len(self.items)} 个")
        self._set_status(f"当前共 {len(self.items)} 个文件   ·   处理后预览已更新")

    def reset_rules(self):
        for var in (self.var_stem, self.var_keep_cn, self.var_keep_digit,
                    self.var_lower, self.var_upper, self.var_num):
            var.set(False)
        for attr, placeholder in self.ph.items():
            e = self.entries[attr]
            e.var.set(placeholder)
            e.entry.configure(fg=e._ph_color)
        self.spin_start.set("1")
        self.spin_digits.set("3")
        self.refresh_preview()
        self._set_status("规则已重置为默认")

    def export_excel(self):
        if not self.items:
            messagebox.showwarning("提示", "列表为空，请先添加文件")
            return
        path = filedialog.asksaveasfilename(title="保存 Excel", defaultextension=".xlsx",
                                            filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")],
                                            initialfile="文件名列表.xlsx")
        if not path:
            return
        try:
            self.save_workbook(path)
            messagebox.showinfo("完成", f"已导出到：\n{path}")
            self._set_status(f"导出成功：{path}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))
            self._set_status(f"导出失败：{e}")

    def save_workbook(self, path):
        names = self.processed_names()
        wb = Workbook()
        ws = wb.active
        ws.title = "文件名列表"
        ws.append(["序号", "原文件名", "处理后文件名", "来源路径", "文件大小(字节)"])
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="5B6EE1")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for i, ((src, original), new_name) in enumerate(zip(self.items, names), 1):
            try:
                size = os.path.getsize(src)
            except Exception:
                size = ""
            ws.append([i, original, new_name, src, size])
        for idx, w in enumerate((8, 28, 34, 60, 16), 1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "A2"
        wb.save(path)


def main():
    root = TkinterDnD.Tk() if DND_OK else tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
