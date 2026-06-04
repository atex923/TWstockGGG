# -*- coding: utf-8 -*-
"""
台灣股票追蹤器 V2.2 穩定升級版
============================================================
重點：
1. 中文股票名稱修正，不再只顯示股票代碼
2. 使用 SQLite 儲存股票名稱資料庫
3. 四層名稱來源：
   - 內建常用股票 / ETF 名稱
   - TWSE OpenAPI 上市資料
   - twstock 股票代碼表
   - 使用者輸入代號 fallback
4. 可輸入：
   - 2330
   - 0050
   - 台積電
   - 鴻海
   - 元大台灣50
5. 自動檢查並安裝套件
6. 自選股自動儲存
7. 股價 / 漲跌 / 成交量 / MA5 / MA20
8. 每 5 分鐘自動更新
9. 匯出 CSV
10. pyw 雙擊執行時不顯示 CMD 視窗

需要套件：
pandas, yfinance, requests, twstock
程式會自動安裝。
"""

import os
import sys
import csv
import json
import sqlite3
import subprocess
import importlib
import traceback
from datetime import datetime
from pathlib import Path


# ============================================================
# 自動安裝套件
# ============================================================

REQUIRED_PACKAGES = [
    ("pandas", "pandas"),
    ("yfinance", "yfinance"),
    ("requests", "requests"),
    ("twstock", "twstock"),
]


def ensure_package(import_name, pip_name=None):
    if pip_name is None:
        pip_name = import_name

    try:
        importlib.import_module(import_name)
        return True
    except ImportError:
        try:
            subprocess.check_call([
                sys.executable,
                "-m",
                "pip",
                "install",
                "--upgrade",
                pip_name
            ])
            return True
        except Exception:
            return False


def check_required_packages():
    failed = []

    for import_name, pip_name in REQUIRED_PACKAGES:
        if not ensure_package(import_name, pip_name):
            failed.append(pip_name)

    if failed:
        raise RuntimeError(
            "以下套件自動安裝失敗：\n"
            + "\n".join(failed)
            + "\n\n請手動執行：\n"
            + "pip install "
            + " ".join(failed)
        )


check_required_packages()


# ============================================================
# 套件匯入
# ============================================================

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd
import requests
import yfinance as yf
import twstock


# ============================================================
# 基本設定
# ============================================================

APP_TITLE = "台灣股票追蹤器 V2.2 穩定升級版"
APP_VERSION = "V2.2"

BASE_DIR = Path.home() / "TaiwanStockTracker"
BASE_DIR.mkdir(exist_ok=True)

DB_FILE = BASE_DIR / "stock_tracker.db"
WATCHLIST_FILE = BASE_DIR / "watchlist.json"
LOG_FILE = BASE_DIR / "error_log.txt"

AUTO_REFRESH_MINUTES = 5


# ============================================================
# 內建常用股票 / ETF 中文名稱
# ============================================================

COMMON_STOCKS = {
    "0050.TW": ("0050", "元大台灣50", "上市"),
    "0056.TW": ("0056", "元大高股息", "上市"),
    "006208.TW": ("006208", "富邦台50", "上市"),
    "00878.TW": ("00878", "國泰永續高股息", "上市"),
    "00919.TW": ("00919", "群益台灣精選高息", "上市"),
    "00929.TW": ("00929", "復華台灣科技優息", "上市"),
    "00940.TW": ("00940", "元大台灣價值高息", "上市"),

    "1101.TW": ("1101", "台泥", "上市"),
    "1216.TW": ("1216", "統一", "上市"),
    "1301.TW": ("1301", "台塑", "上市"),
    "1303.TW": ("1303", "南亞", "上市"),
    "2002.TW": ("2002", "中鋼", "上市"),
    "2303.TW": ("2303", "聯電", "上市"),
    "2308.TW": ("2308", "台達電", "上市"),
    "2317.TW": ("2317", "鴻海", "上市"),
    "2330.TW": ("2330", "台積電", "上市"),
    "2344.TW": ("2344", "華邦電", "上市"),
    "2357.TW": ("2357", "華碩", "上市"),
    "2379.TW": ("2379", "瑞昱", "上市"),
    "2382.TW": ("2382", "廣達", "上市"),
    "2408.TW": ("2408", "南亞科", "上市"),
    "2454.TW": ("2454", "聯發科", "上市"),
    "2603.TW": ("2603", "長榮", "上市"),
    "2609.TW": ("2609", "陽明", "上市"),
    "2615.TW": ("2615", "萬海", "上市"),
    "2880.TW": ("2880", "華南金", "上市"),
    "2881.TW": ("2881", "富邦金", "上市"),
    "2882.TW": ("2882", "國泰金", "上市"),
    "2883.TW": ("2883", "開發金", "上市"),
    "2884.TW": ("2884", "玉山金", "上市"),
    "2885.TW": ("2885", "元大金", "上市"),
    "2886.TW": ("2886", "兆豐金", "上市"),
    "2891.TW": ("2891", "中信金", "上市"),
    "2892.TW": ("2892", "第一金", "上市"),
    "3034.TW": ("3034", "聯詠", "上市"),
    "3231.TW": ("3231", "緯創", "上市"),
    "3661.TW": ("3661", "世芯-KY", "上市"),
    "3711.TW": ("3711", "日月光投控", "上市"),

    "5274.TWO": ("5274", "信驊", "上櫃"),
    "5483.TWO": ("5483", "中美晶", "上櫃"),
    "6488.TWO": ("6488", "環球晶", "上櫃"),
    "8299.TWO": ("8299", "群聯", "上櫃"),
}


# ============================================================
# 工具函式
# ============================================================

def write_error_log(text):
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write("\n" + "=" * 80 + "\n")
            f.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + "\n")
            f.write(text + "\n")
    except Exception:
        pass


def display_symbol(symbol):
    return str(symbol).replace(".TW", "").replace(".TWO", "")


def symbol_market(symbol):
    return "上櫃" if str(symbol).endswith(".TWO") else "上市"


def normalize_symbol(text, market="上市"):
    text = str(text).strip().upper().replace(" ", "")

    if not text:
        return ""

    if text.endswith(".TW") or text.endswith(".TWO"):
        return text

    if market == "上櫃":
        return text + ".TWO"

    return text + ".TW"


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


# ============================================================
# SQLite 股票名稱資料庫
# ============================================================

class StockNameDB:
    def __init__(self, db_path):
        self.db_path = db_path
        self.init_db()

    def connect(self):
        return sqlite3.connect(self.db_path)

    def init_db(self):
        with self.connect() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS stock_master (
                    symbol TEXT PRIMARY KEY,
                    code TEXT NOT NULL,
                    name TEXT NOT NULL,
                    market TEXT NOT NULL,
                    source TEXT,
                    updated_at TEXT
                )
            """)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_stock_code ON stock_master(code)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_stock_name ON stock_master(name)")

    def upsert_many(self, rows):
        if not rows:
            return

        with self.connect() as conn:
            conn.executemany("""
                INSERT INTO stock_master(symbol, code, name, market, source, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(symbol) DO UPDATE SET
                    code=excluded.code,
                    name=excluded.name,
                    market=excluded.market,
                    source=excluded.source,
                    updated_at=excluded.updated_at
            """, rows)

    def count(self):
        with self.connect() as conn:
            cur = conn.execute("SELECT COUNT(*) FROM stock_master")
            return cur.fetchone()[0]

    def get(self, symbol):
        with self.connect() as conn:
            cur = conn.execute("""
                SELECT symbol, code, name, market
                FROM stock_master
                WHERE symbol=?
            """, (symbol,))
            row = cur.fetchone()

        if not row:
            return None

        return {
            "symbol": row[0],
            "code": row[1],
            "name": row[2],
            "market": row[3],
        }

    def find_one(self, text):
        text = str(text).strip()
        compact = text.replace(" ", "")

        if not text:
            return None

        with self.connect() as conn:
            cur = conn.execute("""
                SELECT symbol, code, name, market
                FROM stock_master
                WHERE code=?
                   OR name=?
                   OR REPLACE(name, ' ', '')=?
                ORDER BY code
                LIMIT 1
            """, (text, text, compact))
            row = cur.fetchone()

        if row:
            return {
                "symbol": row[0],
                "code": row[1],
                "name": row[2],
                "market": row[3],
            }

        results = self.search(text, limit=1)
        return results[0] if results else None

    def search(self, keyword, limit=30):
        keyword = str(keyword).strip()

        if not keyword:
            return []

        like = f"%{keyword}%"

        with self.connect() as conn:
            cur = conn.execute("""
                SELECT symbol, code, name, market
                FROM stock_master
                WHERE code LIKE ?
                   OR name LIKE ?
                ORDER BY
                    CASE
                        WHEN code=? THEN 0
                        WHEN name=? THEN 1
                        WHEN code LIKE ? THEN 2
                        ELSE 3
                    END,
                    code
                LIMIT ?
            """, (like, like, keyword, keyword, keyword + "%", limit))
            rows = cur.fetchall()

        return [
            {
                "symbol": row[0],
                "code": row[1],
                "name": row[2],
                "market": row[3],
            }
            for row in rows
        ]


# ============================================================
# 名稱資料更新
# ============================================================

def build_common_rows():
    rows = []
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    for symbol, (code, name, market) in COMMON_STOCKS.items():
        rows.append((symbol, code, name, market, "builtin", now))

    return rows


def fetch_twse_openapi_rows():
    rows = []
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    try:
        url = "https://openapi.twse.com.tw/v1/exchangeReport/STOCK_DAY_ALL"
        resp = requests.get(url, timeout=20, headers={"User-Agent": "Mozilla/5.0"})
        resp.raise_for_status()
        data = resp.json()

        for item in data:
            code = str(item.get("Code", "")).strip()
            name = str(item.get("Name", "")).strip()

            if not code or not name:
                continue

            rows.append((f"{code}.TW", code, name, "上市", "twse_openapi", now))

    except Exception:
        write_error_log(traceback.format_exc())

    return rows


def fetch_twstock_rows():
    rows = []
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    try:
        for code, info in twstock.codes.items():
            code = str(code).strip()
            name = str(getattr(info, "name", "") or "").strip()
            market_raw = str(getattr(info, "market", "") or "").strip()

            if not code or not name:
                continue

            if "上櫃" in market_raw:
                market = "上櫃"
                symbol = f"{code}.TWO"
            else:
                market = "上市"
                symbol = f"{code}.TW"

            rows.append((symbol, code, name, market, "twstock", now))

    except Exception:
        write_error_log(traceback.format_exc())

    return rows


# ============================================================
# 主程式
# ============================================================

class TaiwanStockTrackerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1320x750")
        self.root.minsize(1180, 650)

        self.db = StockNameDB(DB_FILE)
        self.watchlist = []
        self.market_var = tk.StringVar(value="上市")
        self.auto_refresh_enabled = tk.BooleanVar(value=True)
        self.sort_reverse = {}

        self.setup_style()
        self.build_ui()

        self.prepare_name_db()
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

        style.configure("Treeview", font=("Microsoft JhengHei UI", 11), rowheight=32)
        style.configure("Treeview.Heading", font=("Microsoft JhengHei UI", 11, "bold"))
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
            text="中文名稱 / SQLite / 自選股 / MA5 / MA20 / CSV",
            font=("Microsoft JhengHei UI", 11),
            bg="#F4F6F7",
            fg="#607D8B"
        ).pack(side=tk.LEFT, padx=10, pady=20)

        top = tk.Frame(self.root)
        top.pack(fill=tk.X, padx=15, pady=10)

        tk.Label(top, text="股票代號或名稱：", font=("Microsoft JhengHei UI", 12)).pack(side=tk.LEFT)

        self.stock_entry = tk.Entry(top, font=("Microsoft JhengHei UI", 13), width=24)
        self.stock_entry.pack(side=tk.LEFT, padx=5)
        self.stock_entry.insert(0, "台積電")
        self.stock_entry.bind("<Return>", lambda event: self.add_stock())
        self.stock_entry.bind("<KeyRelease>", self.update_suggestions)

        tk.Radiobutton(
            top,
            text="上市 .TW",
            variable=self.market_var,
            value="上市",
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.LEFT, padx=3)

        tk.Radiobutton(
            top,
            text="上櫃 .TWO",
            variable=self.market_var,
            value="上櫃",
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.LEFT, padx=3)

        tk.Button(top, text="加入追蹤", width=12, command=self.add_stock).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="立即更新", width=12, command=self.refresh_all).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="更新中文名稱", width=13, command=self.force_update_names).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="刪除選取", width=12, command=self.delete_selected).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="清空清單", width=12, command=self.clear_all).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="匯出 CSV", width=12, command=self.export_csv).pack(side=tk.LEFT, padx=4)

        tk.Checkbutton(
            top,
            text="每 5 分鐘自動更新",
            variable=self.auto_refresh_enabled,
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.RIGHT, padx=8)

        suggest_frame = tk.Frame(self.root)
        suggest_frame.pack(fill=tk.X, padx=15)

        tk.Label(suggest_frame, text="搜尋建議：", font=("Microsoft JhengHei UI", 10)).pack(side=tk.LEFT)

        self.suggestion_var = tk.StringVar(value="")
        self.suggestion_combo = ttk.Combobox(
            suggest_frame,
            textvariable=self.suggestion_var,
            width=60,
            state="readonly",
            font=("Microsoft JhengHei UI", 10)
        )
        self.suggestion_combo.pack(side=tk.LEFT, padx=5)
        self.suggestion_combo.bind("<<ComboboxSelected>>", self.apply_suggestion)

        self.name_count_label = tk.Label(
            suggest_frame,
            text="中文名稱資料庫：0 筆",
            font=("Microsoft JhengHei UI", 10),
            fg="#607D8B"
        )
        self.name_count_label.pack(side=tk.LEFT, padx=10)

        table_frame = tk.Frame(self.root)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=8)

        columns = (
            "股票",
            "市場",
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

        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="extended")
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar_y = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)

        scrollbar_x = ttk.Scrollbar(self.root, orient=tk.HORIZONTAL, command=self.tree.xview)
        scrollbar_x.pack(fill=tk.X, padx=15)

        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        widths = {
            "股票": 220,
            "市場": 70,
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
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_by_column(c))
            self.tree.column(col, width=widths.get(col, 100), anchor=tk.CENTER, stretch=True)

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
    # 名稱資料庫
    # --------------------------------------------------------

    def prepare_name_db(self):
        self.set_status("正在建立中文股票名稱資料庫...")
        self.root.update_idletasks()

        # 先載入內建常用名稱，確保基本名稱一定可用
        self.db.upsert_many(build_common_rows())

        # 如果資料太少，再自動補抓
        if self.db.count() < 100:
            self.force_update_names(show_message=False)
        else:
            self.update_name_count()

    def force_update_names(self, show_message=True):
        self.set_status("正在更新中文名稱資料庫...")
        self.root.update_idletasks()

        rows = []
        rows.extend(build_common_rows())
        rows.extend(fetch_twse_openapi_rows())
        rows.extend(fetch_twstock_rows())

        if rows:
            self.db.upsert_many(rows)

        count = self.db.count()
        self.update_name_count()

        if show_message:
            messagebox.showinfo("完成", f"中文名稱資料庫已更新，共 {count} 筆")

        self.set_status(f"中文名稱資料庫更新完成，共 {count} 筆")

    def update_name_count(self):
        self.name_count_label.config(text=f"中文名稱資料庫：{self.db.count()} 筆")

    def get_stock_info(self, symbol):
        info = self.db.get(symbol)

        if info:
            return info

        # 如果找不到，至少用內建資料再補一次
        if symbol in COMMON_STOCKS:
            code, name, market = COMMON_STOCKS[symbol]
            self.db.upsert_many([(
                symbol,
                code,
                name,
                market,
                "builtin_late",
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            )])
            return {
                "symbol": symbol,
                "code": code,
                "name": name,
                "market": market,
            }

        code = display_symbol(symbol)
        market = symbol_market(symbol)

        return {
            "symbol": symbol,
            "code": code,
            "name": code,
            "market": market,
        }

    def resolve_input_to_symbol(self, text):
        raw = str(text).strip()

        if not raw:
            return ""

        # 搜尋建議格式：2330 台積電 [上市]
        if "[" in raw and "]" in raw:
            code = raw.split(" ", 1)[0].strip()
            market = "上櫃" if "上櫃" in raw else "上市"
            return normalize_symbol(code, market)

        up = raw.upper()

        if up.endswith(".TW") or up.endswith(".TWO"):
            return up

        found = self.db.find_one(raw)

        if found:
            return found["symbol"]

        return normalize_symbol(raw, self.market_var.get())

    def update_suggestions(self, event=None):
        keyword = self.stock_entry.get().strip()

        if not keyword:
            self.suggestion_combo["values"] = []
            self.suggestion_var.set("")
            return

        results = self.db.search(keyword, limit=30)

        values = [
            f'{item["code"]} {item["name"]} [{item["market"]}]'
            for item in results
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

    # --------------------------------------------------------
    # 股價資料
    # --------------------------------------------------------

    def fetch_stock_data(self, symbol):
        info = self.get_stock_info(symbol)

        stock = yf.Ticker(symbol)
        hist = stock.history(period="3mo", interval="1d", auto_adjust=False)

        if hist is None or hist.empty:
            raise ValueError(f"{symbol} 查無股價資料，請確認代號與上市/上櫃市場")

        hist = hist.dropna(subset=["Close"])

        if hist.empty:
            raise ValueError(f"{symbol} 沒有可用收盤價資料")

        latest = hist.iloc[-1]
        previous = hist.iloc[-2] if len(hist) >= 2 else latest

        price = safe_float(latest["Close"])
        prev_close = safe_float(previous["Close"], price)

        change = price - prev_close
        change_percent = change / prev_close * 100 if prev_close else 0

        ma5 = safe_float(hist["Close"].tail(5).mean())
        ma20 = safe_float(hist["Close"].tail(20).mean())

        return {
            "symbol": symbol,
            "code": info["code"],
            "name": info["name"],
            "market": info["market"],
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
    # 自選股操作
    # --------------------------------------------------------

    def add_stock(self):
        raw = self.stock_entry.get().strip()

        if not raw:
            messagebox.showwarning("提醒", "請輸入股票代號或中文名稱，例如 2330、台積電、0050")
            return

        symbol = self.resolve_input_to_symbol(raw)

        if not symbol:
            messagebox.showwarning("提醒", "無法判斷股票代號")
            return

        if symbol in self.watchlist:
            messagebox.showinfo("提醒", f"{symbol} 已在追蹤清單")
            return

        info = self.get_stock_info(symbol)
        self.set_status(f"正在加入 {info['code']} {info['name']}...")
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
            self.set_status("加入失敗，請確認代號與市場")

    def delete_selected(self):
        selected = self.tree.selection()

        if not selected:
            messagebox.showinfo("提醒", "請先選取要刪除的股票")
            return

        for item in selected:
            values = self.tree.item(item, "values")

            if not values:
                continue

            stock_text = values[0]
            code = stock_text.split(" ", 1)[0]
            market = values[1]
            symbol = normalize_symbol(code, market)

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
    # 更新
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
                write_error_log(symbol + "\n" + traceback.format_exc())
                self.insert_error_row(symbol)

        self.update_count()
        self.set_status(
            f"更新完成：成功 {success} 檔，失敗 {failed} 檔，時間 {datetime.now().strftime('%H:%M:%S')}"
        )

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
        stock_display = f'{data["code"]} {data["name"]}'

        values = (
            stock_display,
            data["market"],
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

        found = None

        for item in self.tree.get_children():
            item_values = self.tree.item(item, "values")

            if item_values and item_values[0].split(" ", 1)[0] == data["code"] and item_values[1] == data["market"]:
                found = item
                break

        if found:
            self.tree.item(found, values=values, tags=(tag,))
        else:
            self.tree.insert("", tk.END, values=values, tags=(tag,))

    def insert_error_row(self, symbol):
        info = self.get_stock_info(symbol)
        stock_display = f'{info["code"]} {info["name"]}'

        values = (
            stock_display,
            info["market"],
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

        found = None

        for item in self.tree.get_children():
            item_values = self.tree.item(item, "values")

            if item_values and item_values[0].split(" ", 1)[0] == info["code"] and item_values[1] == info["market"]:
                found = item
                break

        if found:
            self.tree.item(found, values=values, tags=("error",))
        else:
            self.tree.insert("", tk.END, values=values, tags=("error",))

    def sort_by_column(self, col):
        items = []

        for item in self.tree.get_children(""):
            value = self.tree.set(item, col)
            items.append((self.sort_value(value), item))

        reverse = self.sort_reverse.get(col, False)
        items.sort(reverse=reverse)

        for idx, (_, item) in enumerate(items):
            self.tree.move(item, "", idx)

        self.sort_reverse[col] = not reverse

    def sort_value(self, value):
        text = str(value).replace(",", "").replace("%", "").replace("+", "").strip()

        try:
            return float(text)
        except Exception:
            return str(value)

    # --------------------------------------------------------
    # 儲存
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
            self.update_count()
            return

        try:
            with open(WATCHLIST_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)

            loaded = data.get("watchlist", [])

            clean = []

            for symbol in loaded:
                symbol = str(symbol).strip().upper()

                if symbol and symbol not in clean:
                    clean.append(symbol)

            self.watchlist = clean

            for symbol in self.watchlist:
                info = self.get_stock_info(symbol)
                self.tree.insert(
                    "",
                    tk.END,
                    values=(
                        f'{info["code"]} {info["name"]}',
                        info["market"],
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
        app = TaiwanStockTrackerApp(root)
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
