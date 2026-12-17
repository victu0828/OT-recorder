#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
加班紀錄
========
簡單的加班時數登記工具，只用 Python 內建模組（tkinter），不用另外安裝套件。

執行方式：python 加班紀錄.py
資料檔案：跟這支腳本同一個資料夾的「加班紀錄.csv」（可以直接用 Excel 開）

功能：
  - 輸入日期、開始時間、結束時間，自動算時數（跨午夜會算到隔天）
  - 點欄位標題或排序按鈕切換升冪 / 降冪（日期、時數都可以排）
  - 依月份篩選，顯示該月合計
  - 跟著系統的淺色 / 深色模式自動切換
  - 視窗拉大拉小時，文字和排版會跟著縮放
"""

import csv
import os
import subprocess
import sys
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, timedelta
from pathlib import Path
from tkinter import messagebox, ttk

APP_TITLE = "加班紀錄"
FIELDS = ["日期", "開始", "結束", "時數"]
WEEKDAYS = "一二三四五六日"
ALL_MONTHS = "全部月份"
HINT = "日期可打 12/17 或 1217，時間可打 18:30 或 1830，打完按 Enter 就會新增。"

if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent
DATA_FILE = APP_DIR / "加班紀錄.csv"


# ----------------------------------------------------------------------------
# 資料與計算邏輯
# ----------------------------------------------------------------------------

class Record:
    """一筆加班紀錄。start / end 是從 00:00 起算的分鐘數。"""

    __slots__ = ("day", "start", "end")

    def __init__(self, day, start, end):
        self.day = day
        self.start = start
        self.end = end

    @property
    def minutes(self):
        """加班分鐘數。結束時間比開始早就當作跨午夜。"""
        return (self.end - self.start) % 1440

    @property
    def overnight(self):
        return self.end < self.start

    @property
    def month_label(self):
        return f"{self.day.year} 年 {self.day.month} 月"


def parse_date(text, today=None):
    """把使用者打的日期轉成 date。沒打年份就用今年。

    接受：12/17、12-17、12月17日、1217、17（當月 17 號）、2026/12/17、20261217
    """
    today = today or date.today()
    t = text.strip()
    for a, b in (("年", "/"), ("月", "/"), ("日", ""), ("號", ""),
                 ("-", "/"), (".", "/"), ("／", "/"), (" ", "")):
        t = t.replace(a, b)
    if not t:
        raise ValueError("empty date")

    if "/" in t:
        parts = [p for p in t.split("/") if p]
    elif t.isdigit() and len(t) == 8:
        parts = [t[:4], t[4:6], t[6:]]
    elif t.isdigit() and len(t) in (3, 4):
        parts = [t[:-2], t[-2:]]
    elif t.isdigit() and len(t) <= 2:
        parts = [str(today.month), t]
    else:
        raise ValueError("bad date")

    nums = [int(p) for p in parts]
    if len(nums) == 3:
        y, m, d = nums
        if y < 100:
            y += 2000
        return date(y, m, d)
    if len(nums) == 2:
        m, d = nums
        result = date(today.year, m, d)
        # 一月初補登十二月的加班：沒打年份又落在未來一週之後，就當作去年
        if result > today + timedelta(days=7):
            result = date(today.year - 1, m, d)
        return result
    raise ValueError("bad date")


def parse_time(text):
    """把使用者打的時間轉成分鐘數。接受 18:30、1830、830、18（整點）。"""
    t = text.strip().replace("：", ":").replace("點", ":").replace("分", "").replace(" ", "")
    if t.endswith(":"):
        t = t[:-1]
    if ":" in t:
        h, m = t.split(":", 1)
    elif t.isdigit() and len(t) <= 2:
        h, m = t, "0"
    elif t.isdigit() and len(t) in (3, 4):
        h, m = t[:-2], t[-2:]
    else:
        raise ValueError("bad time")
    h, m = int(h), int(m or 0)
    if h == 24 and m == 0:
        h = 0
    if not (0 <= h <= 23 and 0 <= m <= 59):
        raise ValueError("bad time")
    return h * 60 + m


def fmt_time(minutes):
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def fmt_hours(minutes):
    """分鐘數轉成小時字串：150 -> '2.5'、120 -> '2'、100 -> '1.67'"""
    return f"{minutes / 60:.2f}".rstrip("0").rstrip(".")


def fmt_date(day):
    return f"{day.year}/{day.month:02d}/{day.day:02d}"


def load_records(path=None):
    path = path or DATA_FILE
    records = []
    if not path.exists():
        return records
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            try:
                day = parse_date(row["日期"])
                start = parse_time(row["開始"])
                end = parse_time(row["結束"])
            except (KeyError, ValueError, TypeError):
                continue  # 壞掉的列直接略過
            if start != end:
                records.append(Record(day, start, end))
    return records


def save_records(records, path=None):
    """先寫到暫存檔再換名字，寫到一半當機也不會弄壞原本的檔案。"""
    path = path or DATA_FILE
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(FIELDS)
        for r in sorted(records, key=lambda r: (r.day, r.start)):
            w.writerow([r.day.isoformat(), fmt_time(r.start), fmt_time(r.end),
                        fmt_hours(r.minutes)])
    os.replace(tmp, path)


# ----------------------------------------------------------------------------
# 系統外觀（淺色 / 深色）
# ----------------------------------------------------------------------------

LIGHT = dict(
    bg="#F4F5F7", card="#FFFFFF", field="#FFFFFF", text="#1F2328", muted="#667085",
    border="#D5DAE1", accent="#2563EB", accent_hover="#1D4FD8", accent_fg="#FFFFFF",
    btn="#EBEEF2", btn_hover="#DFE3E9", row_alt="#F6F7F9", head="#EEF1F4",
    select="#D6E4FF", select_fg="#12233F", danger="#C0392B",
)
DARK = dict(
    bg="#1A1C1F", card="#24272B", field="#1D2023", text="#E6E8EB", muted="#9AA3AE",
    border="#3A3F46", accent="#5B93FF", accent_hover="#78A6FF", accent_fg="#0B1220",
    btn="#30343A", btn_hover="#3A3F46", row_alt="#292C31", head="#2C3035",
    select="#2B4578", select_fg="#F2F5FA", danger="#FF7B6B",
)


def system_is_dark():
    """讀系統目前是不是深色模式。讀不到就當淺色。"""
    forced = os.environ.get("OVERTIME_THEME", "").lower()
    if forced in ("dark", "light"):
        return forced == "dark"
    try:
        if sys.platform == "win32":
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
            try:
                value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            finally:
                winreg.CloseKey(key)
            return value == 0
        if sys.platform == "darwin":
            r = subprocess.run(["defaults", "read", "-g", "AppleInterfaceStyle"],
                               capture_output=True, text=True, timeout=2)
            return "dark" in r.stdout.lower()
        r = subprocess.run(["gsettings", "get", "org.gnome.desktop.interface", "color-scheme"],
                           capture_output=True, text=True, timeout=2)
        if "dark" in r.stdout.lower():
            return True
        r = subprocess.run(["gsettings", "get", "org.gnome.desktop.interface", "gtk-theme"],
                           capture_output=True, text=True, timeout=2)
        return "dark" in r.stdout.lower()
    except Exception:
        return False


def enable_hidpi():
    """Windows 高解析度螢幕：讓文字清晰不模糊。"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def set_windows_titlebar(root, dark):
    """Windows 10 / 11：標題列也跟著變深色。"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())
        value = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):  # 新舊版 Windows 的屬性代號不同
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(value), ctypes.sizeof(value)) == 0:
                break
    except Exception:
        pass


def pick_font_family(root):
    families = set(tkfont.families(root))
    for name in ("Microsoft JhengHei UI", "Microsoft JhengHei", "PingFang TC",
                 "Noto Sans CJK TC", "Noto Sans TC", "Source Han Sans TC",
                 "Heiti TC", "WenQuanYi Micro Hei"):
        if name in families:
            return name
    return tkfont.nametofont("TkDefaultFont").actual("family")


# ----------------------------------------------------------------------------
# 介面
# ----------------------------------------------------------------------------

class App:
    BASE_W, BASE_H = 880, 620          # 以這個視窗大小當作 100% 縮放
    MIN_SCALE, MAX_SCALE = 0.85, 1.6
    FONT_SIZES = dict(base=11, bold=11, small=10, title=20, big=15)

    def __init__(self, root):
        self.root = root
        self.records = load_records()
        self.sort_key = "date"       # "date" 或 "hours"
        self.sort_desc = True        # 預設新的在上面
        self.editing = None          # 正在修改的那筆紀錄
        self.row_map = {}            # 表格列 id -> Record
        self.scale = 1.0
        self.dark = None
        self.c = LIGHT
        self._resize_job = None
        self._gaps = []              # (widget, 原始間距) 縮放時一起調整

        family = pick_font_family(root)
        self.fonts = {
            name: tkfont.Font(root=root, family=family, size=size,
                              weight="bold" if name in ("bold", "title", "big") else "normal")
            for name, size in self.FONT_SIZES.items()
        }
        root.option_add("*TCombobox*Listbox.font", self.fonts["base"])

        self.style = ttk.Style(root)
        self.style.theme_use("clam")

        self._build()
        self.apply_theme(system_is_dark())
        self._apply_metrics()
        self.refresh()

        root.bind("<Configure>", self._on_configure)
        root.bind("<Escape>", lambda e: self.cancel_edit())
        root.after(3000, self._poll_theme)
        self.start_entry.focus_set()

    # ---- 版面 ----------------------------------------------------------------

    def _gap(self, widget, pady):
        self._gaps.append((widget, pady))
        return widget

    def _build(self):
        root = self.root
        self.outer = ttk.Frame(root, style="App.TFrame")
        self.outer.pack(fill="both", expand=True)

        # 標題列 + 本月合計
        head = self._gap(ttk.Frame(self.outer, style="App.TFrame"), (0, 14))
        head.pack(fill="x")
        ttk.Label(head, text=APP_TITLE, style="Title.TLabel").pack(side="left")
        self.month_sum = ttk.Label(head, style="Big.TLabel")
        self.month_sum.pack(side="right")
        self.month_sum_caption = ttk.Label(head, text="本月合計", style="Muted.TLabel")
        self.month_sum_caption.pack(side="right", padx=(0, 10))

        # 輸入區
        self.form = self._gap(ttk.Frame(self.outer, style="Card.TFrame"), (0, 14))
        self.form.pack(fill="x")
        for col, weight in enumerate((5, 4, 4, 4, 0)):
            self.form.columnconfigure(col, weight=weight, uniform="f" if weight else "")

        self.date_var = tk.StringVar(value=fmt_date(date.today()))
        self.start_var = tk.StringVar()
        self.end_var = tk.StringVar()

        labels = ("日期", "開始時間", "結束時間", "時數")
        for col, text in enumerate(labels):
            ttk.Label(self.form, text=text, style="CardMuted.TLabel").grid(
                row=0, column=col, sticky="w", padx=(0, 14), pady=(0, 6))

        self.date_entry = ttk.Entry(self.form, textvariable=self.date_var, font=self.fonts["base"])
        self.start_entry = ttk.Entry(self.form, textvariable=self.start_var, font=self.fonts["base"])
        self.end_entry = ttk.Entry(self.form, textvariable=self.end_var, font=self.fonts["base"])
        for col, entry in enumerate((self.date_entry, self.start_entry, self.end_entry)):
            entry.grid(row=1, column=col, sticky="ew", padx=(0, 14))
            entry.bind("<Return>", self.submit)
            entry.bind("<KP_Enter>", self.submit)

        self.hours_label = ttk.Label(self.form, text="", style="Hours.TLabel")
        self.hours_label.grid(row=1, column=3, sticky="w", padx=(0, 14))

        buttons = ttk.Frame(self.form, style="CardInner.TFrame")
        buttons.grid(row=1, column=4, sticky="e")
        self.cancel_btn = ttk.Button(buttons, text="取消", command=self.cancel_edit)
        self.submit_btn = ttk.Button(buttons, text="新增", style="Accent.TButton",
                                     command=self.submit)
        self.submit_btn.pack(side="right")

        self.status = ttk.Label(self.form, text=HINT, style="CardMuted.TLabel")
        self.status.grid(row=2, column=0, columnspan=5, sticky="w", pady=(10, 0))

        self.start_var.trace_add("write", self._update_preview)
        self.end_var.trace_add("write", self._update_preview)
        self._update_preview()

        # 工具列：月份篩選、排序、修改、刪除
        bar = self._gap(ttk.Frame(self.outer, style="App.TFrame"), (0, 10))
        bar.pack(fill="x")
        self.month_var = tk.StringVar(value=ALL_MONTHS)
        self.month_box = ttk.Combobox(bar, textvariable=self.month_var, state="readonly",
                                      width=14, font=self.fonts["base"])
        self.month_box.pack(side="left")
        self.month_box.bind("<<ComboboxSelected>>", self._on_month_selected)
        self.sort_btn = ttk.Button(bar, command=self.toggle_direction)
        self.sort_btn.pack(side="left", padx=(10, 0))
        self.delete_btn = ttk.Button(bar, text="刪除", style="Danger.TButton",
                                     command=self.delete_selected)
        self.delete_btn.pack(side="right")
        self.edit_btn = ttk.Button(bar, text="修改", command=self.edit_selected)
        self.edit_btn.pack(side="right", padx=(0, 10))

        # 底部合計（先放，視窗再小也不會被清單擠掉）
        self.footer = ttk.Label(self.outer, style="Muted.TLabel")
        self.footer.pack(side="bottom", fill="x")

        # 清單
        self.table = self._gap(ttk.Frame(self.outer, style="Table.TFrame"), (0, 10))
        self.table.pack(fill="both", expand=True)
        self.table.rowconfigure(0, weight=1)
        self.table.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(self.table, columns=("date", "time", "hours"),
                                 show="headings", selectmode="extended", height=4)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        scroll = ttk.Scrollbar(self.table, orient="vertical", command=self.tree.yview)
        scroll.grid(row=0, column=1, sticky="ns", padx=(0, 1), pady=1)
        self.tree.configure(yscrollcommand=scroll.set)

        self.tree.heading("date", command=lambda: self.sort_by("date"))
        self.tree.heading("time", text="時間")
        self.tree.heading("hours", command=lambda: self.sort_by("hours"))
        self.tree.column("date", anchor="center", width=260, minwidth=150)
        self.tree.column("time", anchor="center", width=300, minwidth=170)
        self.tree.column("hours", anchor="center", width=200, minwidth=110)

        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Delete>", lambda e: self.delete_selected())
        self.tree.bind("<BackSpace>", lambda e: self.delete_selected())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._update_buttons())

        self.empty = ttk.Label(self.table, text="還沒有紀錄，從上面新增第一筆吧。",
                               style="CardMuted.TLabel")

        root.geometry(self._initial_geometry())
        root.minsize(640, 470)

    def _initial_geometry(self):
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        w, h = min(self.BASE_W, sw - 80), min(self.BASE_H, sh - 120)
        return f"{w}x{h}+{(sw - w) // 2}+{max(20, (sh - h) // 3)}"

    # ---- 外觀：顏色 ----------------------------------------------------------

    def apply_theme(self, dark):
        self.dark = dark
        c = self.c = DARK if dark else LIGHT
        s, f = self.style, self.fonts
        self.root.configure(bg=c["bg"])

        s.configure(".", background=c["bg"], foreground=c["text"], font=f["base"],
                    bordercolor=c["border"], troughcolor=c["bg"], focuscolor=c["accent"])
        s.configure("App.TFrame", background=c["bg"])
        for name in ("Card.TFrame", "Table.TFrame"):
            s.configure(name, background=c["card"], bordercolor=c["border"],
                        lightcolor=c["card"], darkcolor=c["card"],
                        relief="solid", borderwidth=1)
        s.configure("CardInner.TFrame", background=c["card"])

        s.configure("TLabel", background=c["bg"], foreground=c["text"], font=f["base"])
        s.configure("Title.TLabel", font=f["title"])
        s.configure("Big.TLabel", font=f["big"], foreground=c["accent"])
        s.configure("Muted.TLabel", foreground=c["muted"], font=f["small"])
        s.configure("CardMuted.TLabel", background=c["card"], foreground=c["muted"],
                    font=f["small"])
        s.configure("CardError.TLabel", background=c["card"], foreground=c["danger"],
                    font=f["small"])
        s.configure("Hours.TLabel", background=c["card"], foreground=c["accent"],
                    font=f["bold"])

        s.configure("TEntry", fieldbackground=c["field"], foreground=c["text"],
                    insertcolor=c["text"], bordercolor=c["border"],
                    lightcolor=c["field"], darkcolor=c["field"],
                    selectbackground=c["accent"], selectforeground=c["accent_fg"])
        s.map("TEntry", bordercolor=[("focus", c["accent"])],
              lightcolor=[("focus", c["accent"])], darkcolor=[("focus", c["accent"])])

        s.configure("TButton", background=c["btn"], foreground=c["text"],
                    bordercolor=c["border"], lightcolor=c["btn"], darkcolor=c["btn"],
                    focuscolor=c["btn"], relief="flat", font=f["base"])
        s.map("TButton",
              background=[("disabled", c["bg"]), ("pressed", c["btn_hover"]),
                          ("active", c["btn_hover"])],
              lightcolor=[("disabled", c["bg"]), ("active", c["btn_hover"])],
              darkcolor=[("disabled", c["bg"]), ("active", c["btn_hover"])],
              foreground=[("disabled", c["muted"])])
        s.configure("Accent.TButton", background=c["accent"], foreground=c["accent_fg"],
                    bordercolor=c["accent"], lightcolor=c["accent"], darkcolor=c["accent"],
                    focuscolor=c["accent"], font=f["bold"])
        s.map("Accent.TButton",
              background=[("pressed", c["accent_hover"]), ("active", c["accent_hover"])],
              lightcolor=[("active", c["accent_hover"])],
              darkcolor=[("active", c["accent_hover"])],
              foreground=[("disabled", c["accent_fg"])])
        s.configure("Danger.TButton", foreground=c["danger"])
        s.map("Danger.TButton", foreground=[("disabled", c["muted"])])

        s.configure("TCombobox", fieldbackground=c["field"], background=c["btn"],
                    foreground=c["text"], arrowcolor=c["text"], bordercolor=c["border"],
                    lightcolor=c["field"], darkcolor=c["field"],
                    selectbackground=c["field"], selectforeground=c["text"])
        s.map("TCombobox",
              fieldbackground=[("readonly", c["field"])],
              foreground=[("readonly", c["text"])],
              selectbackground=[("readonly", c["field"])],
              selectforeground=[("readonly", c["text"])],
              background=[("active", c["btn_hover"])],
              bordercolor=[("focus", c["accent"])])

        s.configure("Treeview", background=c["card"], fieldbackground=c["card"],
                    foreground=c["text"], borderwidth=0, font=f["base"],
                    lightcolor=c["card"], darkcolor=c["card"], bordercolor=c["card"])
        s.map("Treeview", background=[("selected", c["select"])],
              foreground=[("selected", c["select_fg"])])
        s.configure("Treeview.Heading", background=c["head"], foreground=c["muted"],
                    font=f["bold"], relief="flat", bordercolor=c["head"],
                    lightcolor=c["head"], darkcolor=c["head"])
        s.map("Treeview.Heading",
              background=[("active", c["btn_hover"])],
              foreground=[("active", c["text"])])
        s.configure("Vertical.TScrollbar", background=c["btn"], troughcolor=c["card"],
                    bordercolor=c["card"], lightcolor=c["btn"], darkcolor=c["btn"],
                    arrowcolor=c["muted"], relief="flat")
        s.map("Vertical.TScrollbar", background=[("active", c["btn_hover"])])

        self.tree.tag_configure("even", background=c["card"])
        self.tree.tag_configure("odd", background=c["row_alt"])

        # 下拉選單的清單是傳統 tk 元件，要另外上色
        for opt, val in (("background", c["field"]), ("foreground", c["text"]),
                         ("selectBackground", c["accent"]),
                         ("selectForeground", c["accent_fg"])):
            self.root.option_add(f"*TCombobox*Listbox.{opt}", val)
        try:
            popdown = self.root.tk.eval(f"ttk::combobox::PopdownWindow {self.month_box}")
            self.root.tk.call(f"{popdown}.f.l", "configure",
                              "-background", c["field"], "-foreground", c["text"],
                              "-selectbackground", c["accent"],
                              "-selectforeground", c["accent_fg"])
        except tk.TclError:
            pass

        self.root.update_idletasks()
        set_windows_titlebar(self.root, dark)

    def _poll_theme(self):
        """每 3 秒看一次系統有沒有切換淺色 / 深色。"""
        dark = system_is_dark()
        if dark != self.dark:
            self.apply_theme(dark)
        self.root.after(3000, self._poll_theme)

    # ---- 外觀：縮放 ----------------------------------------------------------

    def _on_configure(self, event):
        if event.widget is not self.root:
            return
        if self._resize_job:
            self.root.after_cancel(self._resize_job)
        self._resize_job = self.root.after(60, self._rescale)

    def _rescale(self):
        self._resize_job = None
        w, h = self.root.winfo_width(), self.root.winfo_height()
        scale = min(w / self.BASE_W, h / self.BASE_H)
        scale = max(self.MIN_SCALE, min(self.MAX_SCALE, scale))
        scale = round(scale * 20) / 20      # 每 5% 一階，拖拉時不會一直抖
        if scale != self.scale:
            self.scale = scale
            self._apply_metrics()

    def _apply_metrics(self):
        """依目前的縮放比例調整字體大小、列高、留白。"""
        k = self.scale
        px = lambda n: max(1, round(n * k))
        for name, size in self.FONT_SIZES.items():
            self.fonts[name].configure(size=max(8, round(size * k)))

        s = self.style
        s.configure("TEntry", padding=(px(9), px(7)))
        s.configure("TCombobox", padding=(px(9), px(6)))
        s.configure("TButton", padding=(px(16), px(7)))
        s.configure("Treeview", rowheight=round(self.fonts["base"].metrics("linespace") * 2.0))
        s.configure("Treeview.Heading", padding=(px(8), px(9)))

        self.outer.configure(padding=(px(24), px(20), px(24), px(16)))
        self.form.configure(padding=(px(18), px(16)))
        for widget, (top, bottom) in self._gaps:
            widget.pack_configure(pady=(px(top), px(bottom)))

    # ---- 清單 ----------------------------------------------------------------

    def visible_records(self):
        month = self.month_var.get()
        rows = [r for r in self.records if month == ALL_MONTHS or r.month_label == month]
        if self.sort_key == "hours":
            rows.sort(key=lambda r: (r.minutes, r.day, r.start), reverse=self.sort_desc)
        else:
            rows.sort(key=lambda r: (r.day, r.start), reverse=self.sort_desc)
        return rows

    def refresh(self, select=None):
        months = sorted({(r.day.year, r.day.month) for r in self.records}, reverse=True)
        values = [ALL_MONTHS] + [f"{y} 年 {m} 月" for y, m in months]
        self.month_box["values"] = values
        if self.month_var.get() not in values:
            self.month_var.set(ALL_MONTHS)

        rows = self.visible_records()
        self.tree.delete(*self.tree.get_children())
        self.row_map = {}
        for i, r in enumerate(rows):
            span = f"{fmt_time(r.start)} ~ {fmt_time(r.end)}"
            if r.overnight:
                span += "（隔日）"
            iid = self.tree.insert(
                "", "end", tags=("odd" if i % 2 else "even",),
                values=(f"{fmt_date(r.day)}（{WEEKDAYS[r.day.weekday()]}）", span,
                        f"{fmt_hours(r.minutes)} 小時"))
            self.row_map[iid] = r
            if r is select:
                self.tree.selection_set(iid)
                self.tree.see(iid)

        if rows:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.55, anchor="center")

        arrow = " ▼" if self.sort_desc else " ▲"
        self.tree.heading("date", text="日期" + (arrow if self.sort_key == "date" else ""))
        self.tree.heading("hours", text="時數" + (arrow if self.sort_key == "hours" else ""))
        if self.sort_key == "date":
            self.sort_btn.configure(text="日期：新到舊 ▼" if self.sort_desc else "日期：舊到新 ▲")
        else:
            self.sort_btn.configure(text="時數：多到少 ▼" if self.sort_desc else "時數：少到多 ▲")

        total = sum(r.minutes for r in rows)
        scope = self.month_var.get()
        self.footer.configure(text=f"{scope}：共 {len(rows)} 筆，合計 {fmt_hours(total)} 小時")

        today = date.today()
        this_month = sum(r.minutes for r in self.records
                         if (r.day.year, r.day.month) == (today.year, today.month))
        self.month_sum.configure(text=f"{fmt_hours(this_month)} 小時")
        self._update_buttons()

    def _update_buttons(self):
        n = len(self.tree.selection())
        self.edit_btn.state(["!disabled"] if n == 1 else ["disabled"])
        self.delete_btn.state(["!disabled"] if n >= 1 else ["disabled"])

    def _on_month_selected(self, _event=None):
        self.month_box.selection_clear()
        self.refresh()

    def sort_by(self, key):
        """點欄位標題：同一欄就反轉方向，換欄就從大到小開始。"""
        if self.sort_key == key:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_key, self.sort_desc = key, True
        self.refresh()

    def toggle_direction(self):
        self.sort_desc = not self.sort_desc
        self.refresh()

    # ---- 新增 / 修改 / 刪除 --------------------------------------------------

    def _update_preview(self, *_):
        try:
            start, end = parse_time(self.start_var.get()), parse_time(self.end_var.get())
        except ValueError:
            self.hours_label.configure(text="自動計算")
            return
        if start == end:
            self.hours_label.configure(text="自動計算")
            return
        text = f"{fmt_hours((end - start) % 1440)} 小時"
        if end < start:
            text += "（隔日）"
        self.hours_label.configure(text=text)

    def _say(self, text, error=False):
        self.status.configure(text=text,
                              style="CardError.TLabel" if error else "CardMuted.TLabel")

    def _fail(self, text, entry):
        self._say(text, error=True)
        entry.focus_set()
        entry.selection_range(0, "end")

    def submit(self, _event=None):
        try:
            day = parse_date(self.date_var.get())
        except ValueError:
            return self._fail("日期看不懂，請打像 12/17 或 2026/12/17 這樣。", self.date_entry)
        try:
            start = parse_time(self.start_var.get())
        except ValueError:
            return self._fail("開始時間看不懂，請打像 18:30 或 1830 這樣。", self.start_entry)
        try:
            end = parse_time(self.end_var.get())
        except ValueError:
            return self._fail("結束時間看不懂，請打像 21:00 或 2100 這樣。", self.end_entry)
        if start == end:
            return self._fail("開始和結束時間一樣，算不出時數。", self.end_entry)

        if self.editing is not None:
            record = self.editing
            old = (record.day, record.start, record.end)
            record.day, record.start, record.end = day, start, end
        else:
            record, old = Record(day, start, end), None
            self.records.append(record)

        if not self._save():
            if old is None:
                self.records.remove(record)
            else:
                record.day, record.start, record.end = old
            return

        was_editing = self.editing is not None
        self._leave_edit_mode()
        if self.month_var.get() not in (ALL_MONTHS, record.month_label):
            self.month_var.set(ALL_MONTHS)
        self.refresh(select=record)

        self.date_var.set(fmt_date(day))
        self.start_var.set("")
        self.end_var.set("")
        verb = "已修改" if was_editing else "已新增"
        self._say(f"{verb}：{fmt_date(day)} {fmt_time(start)} ~ {fmt_time(end)}，"
                  f"{fmt_hours(record.minutes)} 小時。")
        self.start_entry.focus_set()

    def _save(self):
        try:
            save_records(self.records)
            return True
        except OSError as exc:
            messagebox.showerror(
                APP_TITLE,
                f"存檔失敗：{exc}\n\n如果「{DATA_FILE.name}」正用 Excel 開著，請先關掉再試一次。",
                parent=self.root)
            return False

    def _selected_records(self):
        return [self.row_map[i] for i in self.tree.selection() if i in self.row_map]

    def _on_double_click(self, event):
        if self.tree.identify_region(event.x, event.y) == "cell":
            self.edit_selected()

    def edit_selected(self):
        chosen = self._selected_records()
        if len(chosen) != 1:
            return
        r = self.editing = chosen[0]
        self.date_var.set(fmt_date(r.day))
        self.start_var.set(fmt_time(r.start))
        self.end_var.set(fmt_time(r.end))
        self.submit_btn.configure(text="儲存修改")
        self.cancel_btn.pack(side="right", padx=(0, 8))
        self._say("修改中，改完按 Enter 儲存，按 Esc 取消。")
        self.start_entry.focus_set()
        self.start_entry.selection_range(0, "end")

    def _leave_edit_mode(self):
        self.editing = None
        self.submit_btn.configure(text="新增")
        self.cancel_btn.pack_forget()

    def cancel_edit(self):
        if self.editing is None:
            return
        self._leave_edit_mode()
        self.start_var.set("")
        self.end_var.set("")
        self.date_var.set(fmt_date(date.today()))
        self._say(HINT)

    def delete_selected(self):
        chosen = self._selected_records()
        if not chosen:
            return
        if len(chosen) == 1:
            r = chosen[0]
            what = f"{fmt_date(r.day)} {fmt_time(r.start)} ~ {fmt_time(r.end)} 這筆紀錄"
        else:
            what = f"選取的 {len(chosen)} 筆紀錄"
        if not messagebox.askyesno(APP_TITLE, f"確定要刪除{what}嗎？", parent=self.root):
            return
        backup = list(self.records)
        ids = {id(r) for r in chosen}
        self.records = [r for r in self.records if id(r) not in ids]
        if not self._save():
            self.records = backup
            return
        if self.editing is not None and id(self.editing) in ids:
            self.cancel_edit()
        self.refresh()
        self._say(f"已刪除 {len(chosen)} 筆。")


def main():
    enable_hidpi()
    root = tk.Tk()
    root.title(APP_TITLE)
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
