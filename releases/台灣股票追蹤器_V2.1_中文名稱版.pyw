# -*- coding: utf-8 -*-
"""
台灣股票追蹤器 V2.1 完整版
------------------------------------------------------------
新增功能：
1. 股票名稱改成中文名稱
2. 支援 ETF 中文名稱
3. 可輸入股票代號，例如 2330、0050
4. 可輸入股票名稱，例如 台積電、鴻海、元大台灣50
5. 自動下載上市 / 上櫃清單
6. 股票名稱清單快取，避免每次啟動都重新下載
7. 自選股追蹤清單
8. 自動儲存 / 載入追蹤清單
9. 股價、漲跌、漲跌幅、成交量、MA5、MA20
10. 每 5 分鐘自動更新
11. 匯出 CSV
12. 自動檢查並安裝缺少套件

需要套件：
pandas
yfinance
requests
lxml

程式會自動安裝缺少套件。
"""

import os
import sys
import csv
import json
import time
import subprocess
import importlib
import traceback
from datetime import datetime, timedelta
from pathlib import Path


# ============================================================
# 自動安裝套件
# ============================================================

REQUIRED_PACKAGES = [
    ("pandas", "pandas"),
    ("yfinance", "yfinance"),
    ("requests", "requests"),
    ("lxml", "lxml"),
]


def ensure_package(import_name, pip_name=None):
    if pip_name is None:
        pip_name = import_name

    try:
        importlib.import_module(import_name)
        return True
    except ImportError:
        print(f"[套件檢查] 缺少 {pip_name}，開始自動安裝...")

        try:
            subprocess.check_call([
                sys.executable,
                "-m",
                "pip",
                "install",
                "--upgrade",
                pip_name
            ])
            print(f"[套件檢查] {pip_name} 安裝完成")
            return True
        except Exception as e:
            print(f"[套件檢查] {pip_name} 安裝失敗：{e}")
            return False


def check_required_packages():
    failed = []

    for import_name, pip_name in REQUIRED_PACKAGES:
        if not ensure_package(import_name, pip_name):
            failed.append(pip_name)

    if failed:
        msg = "以下套件安裝失敗：\n" + "\n".join(failed)
        msg += "\n\n請手動執行：\n"
        msg += "pip install " + " ".join(failed)
        raise RuntimeError(msg)


check_required_packages()


# 套件確認後再匯入
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd
import requests
import yfinance as yf


# ============================================================
# 基本設定
# ============================================================

APP_TITLE = "台灣股票追蹤器 V2.1"
APP_VERSION = "V2.1"

BASE_DIR = Path.home() / "TaiwanStockTracker"
BASE_DIR.mkdir(exist_ok=True)

WATCHLIST_FILE = BASE_DIR / "watchlist.json"
STOCK_NAME_CACHE_FILE = BASE_DIR / "tw_stock_names.json"
LOG_FILE = BASE_DIR / "error_log.txt"

AUTO_REFRESH_MINUTES = 5
CACHE_EXPIRE_DAYS = 7


# ============================================================
# 工具函式
# ============================================================

def write_error_log(error_text):
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write("\n" + "=" * 80 + "\n")
            f.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + "\n")
            f.write(error_text + "\n")
    except Exception:
        pass


def safe_float(value, default=0.0):
    try:
        if pd.isna(value):
            return default
        return float(value)
    except Exception:
        return default


def safe_int(value, default=0):
    try:
        if pd.isna(value):
            return default
        return int(value)
    except Exception:
        return default


def fmt_price(value):
    try:
        return f"{float(value):,.2f}"
    except Exception:
        return "-"


def fmt_volume(value):
    try:
        return f"{int(value):,}"
    except Exception:
        return "-"


def display_symbol(symbol):
    return symbol.replace(".TW", "").replace(".TWO", "")


def symbol_market_name(symbol):
    if symbol.endswith(".TWO"):
        return "上櫃"
    return "上市"


def normalize_symbol(code, market="TW"):
    code = str(code).strip().upper()
    if not code:
        return ""

    if code.endswith(".TW") or code.endswith(".TWO"):
        return code

    code = code.replace(" ", "")

    if market == "TWO":
        return f"{code}.TWO"

    return f"{code}.TW"


def is_cache_valid(path, expire_days=7):
    if not path.exists():
        return False

    try:
        mtime = datetime.fromtimestamp(path.stat().st_mtime)
        return datetime.now() - mtime < timedelta(days=expire_days)
    except Exception:
        return False


# ============================================================
# 中文股票名稱下載與快取
# ============================================================

def parse_isin_table(url, market_label):
    """
    從 ISIN 公開資料頁解析股票 / ETF 名稱。
    strMode=2 上市
    strMode=4 上櫃
    """
    result = {}

    try:
        headers = {
            "User-Agent": "Mozilla/5.0"
        }

        html = requests.get(url, headers=headers, timeout=20)
        html.encoding = "big5"

        tables = pd.read_html(html.text)

        if not tables:
            return result

        df = tables[0]

        # 第一列通常是欄位名
        df.columns = df.iloc[0]
        df = df[1:]

        if "有價證券代號及名稱" not in df.columns:
            return result

        for _, row in df.iterrows():
            text = str(row.get("有價證券代號及名稱", "")).strip()

            if not text or text == "nan":
                continue

            # 常見格式：2330　台積電
            if "　" in text:
                code, name = text.split("　", 1)
            elif " " in text:
                code, name = text.split(" ", 1)
            else:
                continue

            code = code.strip()
            name = name.strip()

            if not code:
                continue

            # 台股 / ETF 代號可能有數字，也可能有英文，例如 KY 股或特別股
            if len(code) < 2:
                continue

            symbol_suffix = ".TW" if market_label == "上市" else ".TWO"
            symbol = f"{code}{symbol_suffix}"

            result[symbol] = {
                "code": code,
                "name": name,
                "market": market_label,
            }

    except Exception:
        write_error_log(traceback.format_exc())

    return result


def download_tw_stock_names():
    data = {}

    # 上市
    listed = parse_isin_table(
        "https://isin.twse.com.tw/isin/C_public.jsp?strMode=2",
        "上市"
    )
    data.update(listed)

    # 上櫃
    otc = parse_isin_table(
        "https://isin.twse.com.tw/isin/C_public.jsp?strMode=4",
        "上櫃"
    )
    data.update(otc)

    return data


def load_stock_name_cache(force_refresh=False):
    """
    載入中文股票名稱快取。
    若快取不存在或超過 7 天，自動重新下載。
    """
    if not force_refresh and is_cache_valid(STOCK_NAME_CACHE_FILE, CACHE_EXPIRE_DAYS):
        try:
            with open(STOCK_NAME_CACHE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and data:
                return data
        except Exception:
            write_error_log(traceback.format_exc())

    data = download_tw_stock_names()

    if data:
        try:
            with open(STOCK_NAME_CACHE_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            write_error_log(traceback.format_exc())

    return data


# ============================================================
# 主程式
# ============================================================

class TaiwanStockTrackerV21:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1320x740")
        self.root.minsize(1180, 650)

        self.watchlist = []
        self.stock_name_map = {}
        self.name_to_symbol = {}
        self.auto_refresh_enabled = tk.BooleanVar(value=True)
        self.market_var = tk.StringVar(value="TW")
        self.sort_reverse = {}
        self.last_update_time = None

        self.setup_style()
        self.build_ui()

        self.set_status("正在載入中文股票名稱清單...")
        self.root.update_idletasks()

        self.stock_name_map = load_stock_name_cache(force_refresh=False)
        self.build_name_index()
        self.update_name_count_label()

        self.load_watchlist()
        self.refresh_all(silent=True)

        self.root.after(AUTO_REFRESH_MINUTES * 60 * 1000, self.auto_refresh)

    # --------------------------------------------------------
    # UI
    # --------------------------------------------------------

    def setup_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "Treeview",
            font=("Microsoft JhengHei UI", 11),
            rowheight=32
        )
        style.configure(
            "Treeview.Heading",
            font=("Microsoft JhengHei UI", 11, "bold")
        )
        style.map("Treeview", background=[("selected", "#D6EAF8")])

    def build_ui(self):
        title_frame = tk.Frame(self.root, bg="#F4F6F7")
        title_frame.pack(fill=tk.X)

        tk.Label(
            title_frame,
            text=APP_TITLE,
            font=("Microsoft JhengHei UI", 24, "bold"),
            bg="#F4F6F7",
            fg="#1F2D3D"
        ).pack(side=tk.LEFT, padx=18, pady=14)

        tk.Label(
            title_frame,
            text="中文股票名稱 / 名稱搜尋 / 自選股 / MA5 / MA20 / CSV",
            font=("Microsoft JhengHei UI", 11),
            bg="#F4F6F7",
            fg="#607D8B"
        ).pack(side=tk.LEFT, padx=10, pady=20)

        top = tk.Frame(self.root)
        top.pack(fill=tk.X, padx=15, pady=10)

        tk.Label(
            top,
            text="股票代號或名稱：",
            font=("Microsoft JhengHei UI", 12)
        ).pack(side=tk.LEFT)

        self.stock_entry = tk.Entry(
            top,
            font=("Microsoft JhengHei UI", 13),
            width=22
        )
        self.stock_entry.pack(side=tk.LEFT, padx=5)
        self.stock_entry.insert(0, "台積電")
        self.stock_entry.bind("<Return>", lambda event: self.add_stock())
        self.stock_entry.bind("<KeyRelease>", self.update_suggestions)

        tk.Radiobutton(
            top,
            text="上市 .TW",
            variable=self.market_var,
            value="TW",
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.LEFT, padx=3)

        tk.Radiobutton(
            top,
            text="上櫃 .TWO",
            variable=self.market_var,
            value="TWO",
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.LEFT, padx=3)

        tk.Button(top, text="加入追蹤", width=12, command=self.add_stock).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="立即更新", width=12, command=self.refresh_all).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="更新名稱清單", width=13, command=self.refresh_name_cache).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="刪除選取", width=12, command=self.delete_selected).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="清空清單", width=12, command=self.clear_all).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="匯出 CSV", width=12, command=self.export_csv).pack(side=tk.LEFT, padx=4)

        tk.Checkbutton(
            top,
            text="每 5 分鐘自動更新",
            variable=self.auto_refresh_enabled,
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.RIGHT, padx=8)

        # 搜尋建議
        suggestion_frame = tk.Frame(self.root)
        suggestion_frame.pack(fill=tk.X, padx=15)

        tk.Label(
            suggestion_frame,
            text="搜尋建議：",
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.LEFT)

        self.suggestion_var = tk.StringVar(value="")
        self.suggestion_combo = ttk.Combobox(
            suggestion_frame,
            textvariable=self.suggestion_var,
            width=55,
            state="readonly",
            font=("Microsoft JhengHei UI", 10)
        )
        self.suggestion_combo.pack(side=tk.LEFT, padx=5)
        self.suggestion_combo.bind("<<ComboboxSelected>>", self.apply_suggestion)

        self.name_count_label = tk.Label(
            suggestion_frame,
            text="中文名稱清單：載入中",
            font=("Microsoft JhengHei UI", 10),
            fg="#607D8B"
        )
        self.name_count_label.pack(side=tk.LEFT, padx=10)

        # 表格
        table_frame = tk.Frame(self.root)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=8)

        columns = (
            "代號",
            "市場",
            "中文名稱",
            "現價",
            "漲跌",
            "漲跌幅",
            "開盤",
            "最高",
            "最低",
            "成交量",
            "MA5",
            "MA20",
            "更新時間"
        )

        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="extended"
        )
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar_y = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)

        scrollbar_x = ttk.Scrollbar(self.root, orient=tk.HORIZONTAL, command=self.tree.xview)
        scrollbar_x.pack(fill=tk.X, padx=15)

        self.tree.configure(
            yscrollcommand=scrollbar_y.set,
            xscrollcommand=scrollbar_x.set
        )

        widths = {
            "代號": 85,
            "市場": 70,
            "中文名稱": 210,
            "現價": 95,
            "漲跌": 95,
            "漲跌幅": 95,
            "開盤": 95,
            "最高": 95,
            "最低": 95,
            "成交量": 130,
            "MA5": 95,
            "MA20": 95,
            "更新時間": 170,
        }

        for col in columns:
            self.tree.heading(
                col,
                text=col,
                command=lambda c=col: self.sort_by_column(c)
            )
            self.tree.column(
                col,
                width=widths.get(col, 100),
                anchor=tk.CENTER,
                stretch=True
            )

        self.tree.tag_configure("up", foreground="#C0392B")
        self.tree.tag_configure("down", foreground="#148F77")
        self.tree.tag_configure("flat", foreground="#2C3E50")
        self.tree.tag_configure("error", foreground="#7F8C8D")

        bottom = tk.Frame(self.root, bg="#F4F6F7")
        bottom.pack(fill=tk.X)

        self.status_label = tk.Label(
            bottom,
            text="狀態：等待操作",
            font=("Microsoft JhengHei UI", 10),
            bg="#F4F6F7",
            anchor="w"
        )
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=15, pady=8)

        self.count_label = tk.Label(
            bottom,
            text="追蹤 0 檔",
            font=("Microsoft JhengHei UI", 10),
            bg="#F4F6F7"
        )
        self.count_label.pack(side=tk.RIGHT, padx=15)

    # --------------------------------------------------------
    # 中文名稱
    # --------------------------------------------------------

    def build_name_index(self):
        self.name_to_symbol = {}

        for symbol, item in self.stock_name_map.items():
            code = item.get("code", display_symbol(symbol))
            name = item.get("name", code)

            self.name_to_symbol[code] = symbol
            self.name_to_symbol[name] = symbol

            # 去除空白後也建立索引
            self.name_to_symbol[str(name).replace(" ", "")] = symbol

    def get_chinese_name(self, symbol):
        item = self.stock_name_map.get(symbol)
        if item:
            return item.get("name", display_symbol(symbol))
        return display_symbol(symbol)

    def resolve_input_to_symbol(self, text):
        raw = str(text).strip()

        if not raw:
            return ""

        # 如果使用者選了建議：2330 台積電 [上市]
        if "[" in raw and "]" in raw:
            code = raw.split(" ", 1)[0].strip()
            market = "TWO" if "上櫃" in raw else "TW"
            return normalize_symbol(code, market)

        # 完整 symbol
        up = raw.upper()
        if up.endswith(".TW") or up.endswith(".TWO"):
            return up

        # 先用名稱索引找
        compact = raw.replace(" ", "")
        if raw in self.name_to_symbol:
            return self.name_to_symbol[raw]

        if compact in self.name_to_symbol:
            return self.name_to_symbol[compact]

        # 模糊名稱搜尋：包含關鍵字就取第一筆
        matches = self.search_name(raw, limit=1)
        if matches:
            return matches[0][0]

        # 當作代號
        return normalize_symbol(raw, self.market_var.get())

    def search_name(self, keyword, limit=20):
        keyword = str(keyword).strip().replace(" ", "")
        if not keyword:
            return []

        result = []

        for symbol, item in self.stock_name_map.items():
            code = item.get("code", display_symbol(symbol))
            name = str(item.get("name", "")).replace(" ", "")
            market = item.get("market", symbol_market_name(symbol))

            if keyword in code or keyword in name:
                result.append((symbol, code, item.get("name", ""), market))

            if len(result) >= limit:
                break

        return result

    def update_suggestions(self, event=None):
        keyword = self.stock_entry.get().strip()

        if not keyword:
            self.suggestion_combo["values"] = []
            self.suggestion_var.set("")
            return

        matches = self.search_name(keyword, limit=30)
        values = [
            f"{code} {name} [{market}]"
            for _, code, name, market in matches
        ]

        self.suggestion_combo["values"] = values

        if values:
            self.suggestion_var.set(values[0])
        else:
            self.suggestion_var.set("")

    def apply_suggestion(self, event=None):
        value = self.suggestion_var.get().strip()
        if not value:
            return

        self.stock_entry.delete(0, tk.END)
        self.stock_entry.insert(0, value)

    def refresh_name_cache(self):
        self.set_status("正在重新下載中文名稱清單...")
        self.root.update_idletasks()

        data = load_stock_name_cache(force_refresh=True)

        if data:
            self.stock_name_map = data
            self.build_name_index()
            self.update_name_count_label()
            self.refresh_all(silent=True)
            messagebox.showinfo("完成", f"中文名稱清單已更新，共 {len(data)} 筆")
            self.set_status("中文名稱清單更新完成")
        else:
            messagebox.showwarning("提醒", "中文名稱清單下載失敗，請檢查網路")
            self.set_status("中文名稱清單下載失敗")

    def update_name_count_label(self):
        self.name_count_label.config(
            text=f"中文名稱清單：{len(self.stock_name_map)} 筆"
        )

    # --------------------------------------------------------
    # 資料抓取
    # --------------------------------------------------------

    def fetch_stock_data(self, symbol):
        stock = yf.Ticker(symbol)

        hist = stock.history(
            period="3mo",
            interval="1d",
            auto_adjust=False
        )

        if hist is None or hist.empty:
            raise ValueError(f"{symbol} 查無資料，請確認股票代號或市場類型")

        hist = hist.dropna(subset=["Close"])

        if hist.empty:
            raise ValueError(f"{symbol} 沒有可用收盤價資料")

        latest = hist.iloc[-1]

        if len(hist) >= 2:
            previous = hist.iloc[-2]
        else:
            previous = latest

        price = safe_float(latest["Close"])
        prev_close = safe_float(previous["Close"], price)

        change = price - prev_close
        change_percent = change / prev_close * 100 if prev_close else 0.0

        ma5 = safe_float(hist["Close"].tail(5).mean())
        ma20 = safe_float(hist["Close"].tail(20).mean())

        return {
            "symbol": symbol,
            "code": display_symbol(symbol),
            "market": symbol_market_name(symbol),
            "name": self.get_chinese_name(symbol),
            "price": price,
            "change": change,
            "change_percent": change_percent,
            "open": safe_float(latest["Open"]),
            "high": safe_float(latest["High"]),
            "low": safe_float(latest["Low"]),
            "volume": safe_int(latest["Volume"]),
            "ma5": ma5,
            "ma20": ma20,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    # --------------------------------------------------------
    # 自選股
    # --------------------------------------------------------

    def add_stock(self):
        raw = self.stock_entry.get().strip()

        if not raw:
            messagebox.showwarning("提醒", "請輸入股票代號或名稱，例如 2330、台積電、0050")
            return

        symbol = self.resolve_input_to_symbol(raw)

        if not symbol:
            messagebox.showwarning("提醒", "無法判斷股票代號")
            return

        if symbol in self.watchlist:
            messagebox.showinfo("提醒", f"{display_symbol(symbol)} 已在追蹤清單中")
            return

        self.set_status(f"正在加入 {display_symbol(symbol)} {self.get_chinese_name(symbol)}...")
        self.root.update_idletasks()

        try:
            data = self.fetch_stock_data(symbol)
            self.watchlist.append(symbol)
            self.insert_or_update_row(data)
            self.save_watchlist()
            self.update_count()
            self.set_status(f"已加入 {data['code']} {data['name']}")
        except Exception as e:
            write_error_log(traceback.format_exc())
            messagebox.showerror("加入失敗", str(e))
            self.set_status("加入失敗，請確認股票代號或市場")

    def delete_selected(self):
        selected = self.tree.selection()

        if not selected:
            messagebox.showinfo("提醒", "請先選取要刪除的股票")
            return

        for item in selected:
            values = self.tree.item(item, "values")
            if not values:
                continue

            code = values[0]
            market = values[1]
            symbol = f"{code}.TWO" if market == "上櫃" else f"{code}.TW"

            if symbol in self.watchlist:
                self.watchlist.remove(symbol)

            self.tree.delete(item)

        self.save_watchlist()
        self.update_count()
        self.set_status("已刪除選取股票")

    def clear_all(self):
        if not self.watchlist:
            return

        if not messagebox.askyesno("確認", "確定要清空所有追蹤股票嗎？"):
            return

        self.watchlist.clear()

        for item in self.tree.get_children():
            self.tree.delete(item)

        self.save_watchlist()
        self.update_count()
        self.set_status("已清空追蹤清單")

    # --------------------------------------------------------
    # 更新資料
    # --------------------------------------------------------

    def refresh_all(self, silent=False):
        if not self.watchlist:
            self.update_count()
            if not silent:
                self.set_status("目前沒有追蹤股票")
            return

        success = 0
        failed = 0

        self.set_status("正在更新股價資料...")
        self.root.update_idletasks()

        for symbol in list(self.watchlist):
            try:
                data = self.fetch_stock_data(symbol)
                self.insert_or_update_row(data)
                success += 1
            except Exception:
                failed += 1
                write_error_log(f"{symbol}\n" + traceback.format_exc())
                self.insert_error_row(symbol)

        self.last_update_time = datetime.now()

        self.set_status(
            f"更新完成：成功 {success} 檔，失敗 {failed} 檔，時間 {self.last_update_time.strftime('%H:%M:%S')}"
        )
        self.update_count()

    def auto_refresh(self):
        try:
            if self.auto_refresh_enabled.get():
                self.refresh_all(silent=True)
        finally:
            self.root.after(AUTO_REFRESH_MINUTES * 60 * 1000, self.auto_refresh)

    # --------------------------------------------------------
    # 表格
    # --------------------------------------------------------

    def insert_or_update_row(self, data):
        values = (
            data["code"],
            data["market"],
            data["name"],
            fmt_price(data["price"]),
            f'{data["change"]:+,.2f}',
            f'{data["change_percent"]:+.2f}%',
            fmt_price(data["open"]),
            fmt_price(data["high"]),
            fmt_price(data["low"]),
            fmt_volume(data["volume"]),
            fmt_price(data["ma5"]),
            fmt_price(data["ma20"]),
            data["time"],
        )

        tag = "flat"
        if data["change"] > 0:
            tag = "up"
        elif data["change"] < 0:
            tag = "down"

        found_item = None

        for item in self.tree.get_children():
            item_values = self.tree.item(item, "values")
            if (
                item_values
                and item_values[0] == data["code"]
                and item_values[1] == data["market"]
            ):
                found_item = item
                break

        if found_item:
            self.tree.item(found_item, values=values, tags=(tag,))
        else:
            self.tree.insert("", tk.END, values=values, tags=(tag,))

    def insert_error_row(self, symbol):
        code = display_symbol(symbol)
        market = symbol_market_name(symbol)
        name = self.get_chinese_name(symbol)

        values = (
            code,
            market,
            name,
            "更新失敗",
            "-",
            "-",
            "-",
            "-",
            "-",
            "-",
            "-",
            "-",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )

        found_item = None

        for item in self.tree.get_children():
            item_values = self.tree.item(item, "values")
            if item_values and item_values[0] == code and item_values[1] == market:
                found_item = item
                break

        if found_item:
            self.tree.item(found_item, values=values, tags=("error",))
        else:
            self.tree.insert("", tk.END, values=values, tags=("error",))

    def sort_by_column(self, col):
        items = []

        for item in self.tree.get_children(""):
            value = self.tree.set(item, col)
            items.append((self.sort_value(value), item))

        reverse = self.sort_reverse.get(col, False)
        items.sort(reverse=reverse)

        for index, (_, item) in enumerate(items):
            self.tree.move(item, "", index)

        self.sort_reverse[col] = not reverse

    def sort_value(self, value):
        text = str(value).replace(",", "").replace("%", "").replace("+", "").strip()
        try:
            return float(text)
        except Exception:
            return str(value)

    # --------------------------------------------------------
    # 儲存 / 載入
    # --------------------------------------------------------

    def save_watchlist(self):
        try:
            data = {
                "version": APP_VERSION,
                "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "watchlist": self.watchlist,
            }

            with open(WATCHLIST_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)

        except Exception:
            write_error_log(traceback.format_exc())

    def load_watchlist(self):
        if not WATCHLIST_FILE.exists():
            return

        try:
            with open(WATCHLIST_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)

            watchlist = data.get("watchlist", [])

            clean = []
            for symbol in watchlist:
                symbol = str(symbol).strip().upper()
                if symbol and symbol not in clean:
                    clean.append(symbol)

            self.watchlist = clean

            for symbol in self.watchlist:
                code = display_symbol(symbol)
                market = symbol_market_name(symbol)
                name = self.get_chinese_name(symbol)

                self.tree.insert(
                    "",
                    tk.END,
                    values=(
                        code,
                        market,
                        name,
                        "等待更新",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                    ),
                    tags=("flat",),
                )

            self.update_count()
            self.set_status(f"已載入追蹤清單：{len(self.watchlist)} 檔")

        except Exception:
            write_error_log(traceback.format_exc())
            messagebox.showerror("錯誤", f"追蹤清單載入失敗，已寫入：\n{LOG_FILE}")

    # --------------------------------------------------------
    # 匯出
    # --------------------------------------------------------

    def export_csv(self):
        items = self.tree.get_children()

        if not items:
            messagebox.showinfo("提醒", "目前沒有資料可以匯出")
            return

        default_name = f"台灣股票追蹤_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"

        file_path = filedialog.asksaveasfilename(
            title="匯出 CSV",
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV 檔案", "*.csv")]
        )

        if not file_path:
            return

        try:
            columns = self.tree["columns"]

            with open(file_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(columns)

                for item in items:
                    writer.writerow(self.tree.item(item, "values"))

            messagebox.showinfo("完成", f"CSV 匯出完成：\n{file_path}")

        except Exception as e:
            write_error_log(traceback.format_exc())
            messagebox.showerror("錯誤", f"匯出失敗：{e}")

    # --------------------------------------------------------
    # 狀態
    # --------------------------------------------------------

    def set_status(self, text):
        self.status_label.config(text=f"狀態：{text}")

    def update_count(self):
        self.count_label.config(text=f"追蹤 {len(self.watchlist)} 檔")


# ============================================================
# 主入口
# ============================================================

def main():
    try:
        root = tk.Tk()
        app = TaiwanStockTrackerV21(root)
        root.mainloop()
    except Exception:
        error_text = traceback.format_exc()
        write_error_log(error_text)

        try:
            messagebox.showerror(
                "程式錯誤",
                "程式發生錯誤，已寫入錯誤記錄：\n"
                f"{LOG_FILE}\n\n"
                f"{error_text}"
            )
        except Exception:
            print(error_text)


if __name__ == "__main__":
    main()
