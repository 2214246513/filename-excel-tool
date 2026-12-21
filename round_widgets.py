# -*- coding: utf-8 -*-
"""自绘圆角控件：Canvas 画圆角底 + 原生 tk 控件叠加。无黑边、无箭头溢出。"""
import tkinter as tk
from tkinter import ttk
import math

BORDER_BG = "#2B2B2B"   # 与软件背景一致


def _rounded_points(w, h, r):
    pts = []
    r = max(0, min(r, h // 2, w // 2))
    corners = [
        (w - r, r, -90, 0), (w - r, h - r, 0, 90),
        (r, h - r, 90, 180), (r, r, 180, 270),
    ]
    for cx, cy, a0, a1 in corners:
        for a in range(a0, a1 + 1, 12):
            rad = math.radians(a)
            pts.append(cx + r * math.cos(rad))
            pts.append(cy + r * math.sin(rad))
    return pts


class RoundEntry(tk.Frame):
    """圆角输入框。用 .var 或 get()/set() 访问文本。"""

    def __init__(self, master, width=200, bg="#3A3A3A", fg="#F5F5F5",
                 radius=7, font=None, placeholder="", ph_color="#A8A8A8",
                 masterbg=BORDER_BG, height=28, textvariable=None):
        super().__init__(master, bg=masterbg, highlightthickness=0, bd=0)
        self._bg, self._fg = bg, fg
        self._radius = radius
        self._placeholder = placeholder
        self._ph_color = ph_color
        self.var = textvariable if textvariable is not None else tk.StringVar()
        self.canvas = tk.Canvas(self, width=width, height=height, bg=masterbg,
                                highlightthickness=0, bd=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda e: self._draw())
        self.entry = tk.Entry(self, textvariable=self.var, bg=bg, fg=fg, bd=0,
                              highlightthickness=0, insertbackground=fg,
                              font=font or ("Microsoft YaHei UI", 10), relief="flat")
        # 左右留白
        self.entry.place(x=9, y=0, relwidth=1, relheight=1, width=-18)
        self.var.trace_add("write", lambda *a: self._on_change())
        self._draw()
        if placeholder:
            self.var.set(placeholder)
            self.entry.configure(fg=ph_color)
        self.entry.bind("<FocusIn>", self._on_in)
        self.entry.bind("<FocusOut>", self._on_out)

    def _draw(self):
        self.canvas.delete("bg")
        w, h = self.canvas.winfo_width() or 100, self.canvas.winfo_height() or 28
        self.canvas.create_polygon(_rounded_points(w, h, self._radius),
                                   fill=self._bg, outline="", tags="bg")
        self.canvas.tag_lower("bg")

    def _on_change(self):
        pass

    def _on_in(self, e):
        if self.var.get() == self._placeholder:
            self.var.set("")
            self.entry.configure(fg=self._fg)

    def _on_out(self, e):
        if not self.var.get() and self._placeholder:
            self.var.set(self._placeholder)
            self.entry.configure(fg=self._ph_color)

    def get(self):
        v = self.var.get()
        return "" if v == self._placeholder else v

    def set(self, value):
        self.var.set(value)

    def configure(self, **kw):
        if "foreground" in kw:
            self.entry.configure(fg=kw.pop("foreground"))
        if "state" in kw:
            self.entry.configure(state=kw.pop("state"))
        if kw:
            self.entry.configure(**kw)

    config = configure

    def bind(self, *a, **kw):
        self.entry.bind(*a, **kw)

    def focus_set(self):
        self.entry.focus_set()


class RoundButton(tk.Frame):
    """圆角按钮，无边框。"""

    def __init__(self, master, text="", command=None, bg="#5B6EE1", fg="white",
                 hover=None, radius=8, font=None, width=100, height=30,
                 masterbg=BORDER_BG):
        super().__init__(master, bg=masterbg, highlightthickness=0, bd=0)
        self._bg, self._hover = bg, hover or bg
        self._radius = radius
        self._text = text
        self._font = font or ("Microsoft YaHei UI", 10)
        self._fg = fg
        self._cmd = command
        self.canvas = tk.Canvas(self, width=width, height=height, bg=masterbg,
                                highlightthickness=0, bd=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.bind("<Enter>", lambda e: self._draw(self._hover))
        self.canvas.bind("<Leave>", lambda e: self._draw(self._bg))
        self.canvas.bind("<Button-1>", self._click)
        self.canvas.bind("<Configure>", lambda e: self._draw(self._bg))
        self._draw(self._bg)

    def _draw(self, color):
        self.canvas.delete("all")
        w, h = self.canvas.winfo_width() or 80, self.canvas.winfo_height() or 28
        self.canvas.create_polygon(_rounded_points(w, h, self._radius), fill=color, outline="")
        self.canvas.create_text(w // 2, h // 2, text=self._text, fill=self._fg, font=self._font)

    def _click(self, e):
        if self._cmd:
            self._cmd()

    def config(self, **kw):
        if "text" in kw:
            self._text = kw.pop("text")
        if "bg" in kw:
            self._bg = kw.pop("bg")
        if "foreground" in kw:
            self._fg = kw.pop("foreground")
        self._draw(self._bg)

    configure = config


class RoundCheck(tk.Frame):
    """自绘勾选框：选中后红色方块 + 白色对勾。变量用 tk.BooleanVar。"""

    def __init__(self, master, text="", variable=None, command=None,
                 bg=BORDER_BG, fg="#F0F0F0", checked_color="#E03333",
                 font=None, box=17, masterbg=BORDER_BG):
        super().__init__(master, bg=masterbg, highlightthickness=0, bd=0)
        self._text = text
        self._fg = fg
        self._box = box
        self._checked_color = checked_color
        self._font = font or ("Microsoft YaHei UI", 10)
        self.var = variable if variable is not None else tk.BooleanVar(value=False)
        self._cmd = command
        self.canvas = tk.Canvas(self, width=box + 8, height=box + 6, bg=masterbg,
                                highlightthickness=0, bd=0)
        self.canvas.pack(side=tk.LEFT)
        self.label = tk.Label(self, text=text, bg=masterbg, fg=fg, font=self._font,
                              anchor="w")
        self.label.pack(side=tk.LEFT, padx=(2, 0))
        self.canvas.bind("<Button-1>", self._toggle)
        self.label.bind("<Button-1>", self._toggle)
        self.var.trace_add("write", lambda *a: self._draw())
        self._draw()

    def _draw(self):
        self.canvas.delete("all")
        b = self._box
        on = bool(self.var.get())
        x0, y0, x1, y1 = 2, 2, 2 + b, 2 + b
        if on:
            pts = _rounded_points(x1 - x0, y1 - y0, 4)
            pts = [(x0 + px, y0 + py) for px, py in zip(pts[0::2], pts[1::2])]
            self.canvas.create_polygon(pts, fill=self._checked_color, outline="")
            # 白色对勾
            self.canvas.create_line(x0 + 4, y0 + b // 2, x0 + 7, y0 + b - 4,
                                    fill="white", width=2)
            self.canvas.create_line(x0 + 7, y0 + b - 4, x0 + b - 3, y0 + 4,
                                    fill="white", width=2)
            self.label.configure(fg="#FFFFFF")
        else:
            pts = _rounded_points(x1 - x0, y1 - y0, 4)
            pts = [(x0 + px, y0 + py) for px, py in zip(pts[0::2], pts[1::2])]
            self.canvas.create_polygon(pts, fill="#3A3A3A", outline="#7A7A7A")
            self.label.configure(fg=self._fg)

    def _toggle(self, e):
        self.var.set(not self.var.get())
        if self._cmd:
            self._cmd()


class RoundSpinbox(tk.Frame):
    """圆角数字框：Canvas 底 + 原生 tk.Entry（无增减箭头）。"""

    def __init__(self, master, from_=0, to=99999, width=60, value="1",
                 bg="#3A3A3A", fg="#E8E8E8", radius=7, font=None,
                 masterbg=BORDER_BG, command=None, height=28):
        super().__init__(master, bg=masterbg, highlightthickness=0, bd=0)
        self._bg, self._radius = bg, radius
        self.canvas = tk.Canvas(self, width=width, height=height, bg=masterbg,
                                highlightthickness=0, bd=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda e: self._draw())
        self.var = tk.StringVar(value=str(value))
        self.spin = tk.Entry(self, textvariable=self.var,
                             bg=bg, fg=fg, bd=0, highlightthickness=0,
                             insertbackground=fg,
                             font=font or ("Microsoft YaHei UI", 10),
                             relief="flat", width=4, justify="center")
        self.spin.place(x=6, y=0, relheight=1, relwidth=1, width=-12)
        self._draw()

    def _draw(self):
        self.canvas.delete("bg")
        w, h = self.canvas.winfo_width() or 60, self.canvas.winfo_height() or 28
        self.canvas.create_polygon(_rounded_points(w, h, self._radius),
                                   fill=self._bg, outline="", tags="bg")
        self.canvas.tag_lower("bg")

    def get(self):
        return self.var.get()

    def set(self, value):
        self.var.set(value)


class RoundCombobox(tk.Frame):
    """自绘圆角下拉框：圆角底 + 只读文本 + 点击弹出 Listbox。完全暗色、无黑边。"""

    def __init__(self, master, values=(), width=120, value="",
                 bg="#3A3A3A", fg="#F5F5F5", radius=7, font=None,
                 masterbg=BORDER_BG, masterfg="#A8A8A8", on_change=None, height=28,
                 textvariable=None):
        super().__init__(master, bg=masterbg, highlightthickness=0, bd=0)
        self._bg, self._radius = bg, radius
        self._fg = fg
        self._values = list(values)
        self._font = font or ("Microsoft YaHei UI", 10)
        self._masterbg = masterbg
        self.var = textvariable if textvariable is not None else tk.StringVar(value=value)
        if not self.var.get() and self._values:
            self.var.set(self._values[0])

        self.canvas = tk.Canvas(self, width=width, height=height, bg=masterbg,
                                highlightthickness=0, bd=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda e: self._draw())
        self.canvas.bind("<Button-1>", self._popup)
        self._draw()

        # 变量变化时重画显示文字
        self.var.trace_add("write", lambda *a: self._draw())
        if on_change:
            self.var.trace_add("write", lambda *a: on_change())

    def _draw(self):
        self.canvas.delete("all")
        w, h = self.canvas.winfo_width() or 120, self.canvas.winfo_height() or 28
        self.canvas.create_polygon(_rounded_points(w, h, self._radius), fill=self._bg, outline="")
        self.canvas.create_text(10, h // 2, text=self.var.get(), anchor="w",
                                fill=self._fg, font=self._font)
        # 下拉箭头
        self.canvas.create_polygon([w - 18, h // 2 - 2, w - 10, h // 2 - 2, w - 14, h // 2 + 3],
                                   fill="#A8A8A8")

    def _popup(self, e):
        if getattr(self, "_menu", None):
            try:
                self._menu.destroy()
            except Exception:
                pass
            self._menu = None
            return
        menu = tk.Toplevel(self)
        menu.overrideredirect(True)
        menu.configure(bg=self._bg)
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        w = self.winfo_width()
        menu.geometry(f"{w}x{len(self._values) * 26 + 6}+{x}+{y}")
        lst = tk.Listbox(menu, bg=self._bg, fg=self._fg, bd=0,
                         highlightthickness=0, font=self._font,
                         selectbackground="#5B6EE1", selectforeground="white")
        lst.pack(fill=tk.BOTH, expand=True, padx=3, pady=3)
        for v in self._values:
            lst.insert(tk.END, v)
        if self.var.get() in self._values:
            lst.selection_set(self._values.index(self.var.get()))

        def pick(evt):
            sel = lst.curselection()
            if sel:
                self.var.set(self._values[sel[0]])
                self._draw()
            menu.destroy()
            self._menu = None

        lst.bind("<<ListboxSelect>>", pick)
        menu.bind("<FocusOut>", lambda ev: (menu.destroy(), setattr(self, "_menu", None)))
        self._menu = menu
        lst.focus_set()

    def get(self):
        return self.var.get()

    def set(self, value):
        self.var.set(value)
        self._draw()
