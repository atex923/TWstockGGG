# -*- coding: utf-8 -*-
"""
跟著鈴鈴五零走 / TWStockGGG V2.6.0
============================================================
修正重點：
1. 可直接用 .pyw 雙擊執行，不再因 pip 自動安裝造成 NoneType readable 錯誤
2. 不在 .pyw 背景自動安裝套件；缺少套件時跳出視窗提示
3. 股票名稱欄向左對齊
4. 點選表格空白處會取消反白
5. 自動更新改成 1 分鐘
6. 右上角增加「匯出所有資料」「匯入所有資料」
7. 持股分析增加「刪除持股」按鈕，可刪除輸入錯誤股票所有交易資料
8. 第二分頁持股分析：買入 / 賣出 / 平均成本 / 股數 / 市值 / 損益
9. V2.6.0 起資料儲存在：
   C:\\Users\\你的帳號\\TWStockGGG\\
10. 自動遷移舊版 TaiwanStockTracker 資料
11. 記住視窗大小、位置與欄位寬度
12. 持股分析加入持股比例、損益排行與雙擊交易明細

第一次使用若缺少套件，請手動執行：
python -m pip install --upgrade pandas yfinance requests twstock
"""

import os
import sys
import csv
import json
import zipfile
import shutil
import sqlite3
import traceback
from datetime import datetime
from pathlib import Path


# ============================================================
# pyw 穩定啟動：先檢查套件，不自動 pip install
# ============================================================

REQUIRED_MODULES = [
    ("pandas", "pandas"),
    ("yfinance", "yfinance"),
    ("requests", "requests"),
    ("twstock", "twstock"),
]


APP_TITLE = "跟著鈴鈴五零走 / TWStockGGG V2.6.0"
APP_VERSION = "V2.6.0"

BASE_DIR = Path.home() / "TWStockGGG"
LEGACY_BASE_DIR = Path.home() / "TaiwanStockTracker"
BASE_DIR.mkdir(exist_ok=True)

DATA_DIR = BASE_DIR / "Data"
EXPORT_DIR = BASE_DIR / "Export"
LOG_DIR = BASE_DIR / "Logs"
CHART_DIR = BASE_DIR / "Charts"

for _dir in (DATA_DIR, EXPORT_DIR, LOG_DIR, CHART_DIR):
    _dir.mkdir(exist_ok=True)

DB_FILE = DATA_DIR / "stock_tracker.db"
WATCHLIST_FILE = DATA_DIR / "watchlist.json"
SETTINGS_FILE = DATA_DIR / "settings.json"
LOG_FILE = LOG_DIR / "error_log.txt"

AUTO_REFRESH_MINUTES = 1

DEFAULT_SETTINGS = {
    "auto_refresh_minutes": 1,
    "auto_refresh_enabled": True,
    "last_export_dir": str(EXPORT_DIR),
    "window_geometry": "1280x760",
    "column_widths": {},
}


def copy_if_missing(source, target):
    try:
        if source.exists() and not target.exists():
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)
    except Exception:
        pass


def migrate_legacy_data():
    if not LEGACY_BASE_DIR.exists() or LEGACY_BASE_DIR == BASE_DIR:
        return

    legacy_data = LEGACY_BASE_DIR / "Data"
    legacy_logs = LEGACY_BASE_DIR / "Logs"

    copy_if_missing(legacy_data / "stock_tracker.db", DB_FILE)
    copy_if_missing(legacy_data / "watchlist.json", WATCHLIST_FILE)
    copy_if_missing(legacy_data / "settings.json", SETTINGS_FILE)
    copy_if_missing(legacy_logs / "error_log.txt", LOG_FILE)

    copy_if_missing(LEGACY_BASE_DIR / "stock_tracker.db", DB_FILE)
    copy_if_missing(LEGACY_BASE_DIR / "watchlist.json", WATCHLIST_FILE)


migrate_legacy_data()



def write_error_log(text):
    try:
        BASE_DIR.mkdir(exist_ok=True)
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write("\n" + "=" * 80 + "\n")
            f.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + "\n")
            f.write(text + "\n")
    except Exception:
        pass


def check_modules_for_pyw():
    missing = []

    for import_name, pip_name in REQUIRED_MODULES:
        try:
            __import__(import_name)
        except ImportError:
            missing.append(pip_name)

    if missing:
        try:
            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(
                "缺少必要套件",
                "這個版本支援直接用 .pyw 執行，為避免背景安裝造成錯誤，請先手動安裝套件。\n\n"
                "缺少套件：\n"
                + "\n".join(missing)
                + "\n\n請開啟 CMD 或 PowerShell，執行：\n\n"
                + "python -m pip install --upgrade "
                + " ".join(missing)
                + "\n\n安裝完成後，再重新雙擊 .pyw 檔案。"
            )
            root.destroy()
        except Exception:
            pass

        sys.exit(1)


check_modules_for_pyw()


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

def load_settings():
    try:
        if SETTINGS_FILE.exists():
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            settings = DEFAULT_SETTINGS.copy()
            settings.update(data)
            return settings
    except Exception:
        write_error_log(traceback.format_exc())
    return DEFAULT_SETTINGS.copy()


def save_settings(settings):
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception:
        write_error_log(traceback.format_exc())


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


def fmt_amount(value):
    try:
        return f"{float(value):,.0f}"
    except Exception:
        return "-"


def fmt_volume(value):
    try:
        return f"{int(float(value)):,}"
    except Exception:
        return "-"


def parse_number(text):
    text = str(text).replace(",", "").strip()
    return float(text)


# ============================================================
# SQLite 資料庫
# ============================================================

class StockDB:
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

            conn.execute("""
                CREATE TABLE IF NOT EXISTS trade_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    symbol TEXT NOT NULL,
                    side TEXT NOT NULL,
                    shares REAL NOT NULL,
                    price REAL NOT NULL,
                    fee REAL DEFAULT 0,
                    tax REAL DEFAULT 0,
                    trade_date TEXT NOT NULL,
                    note TEXT,
                    created_at TEXT
                )
            """)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_symbol ON trade_records(symbol)")

    def upsert_names(self, rows):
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

    def count_names(self):
        with self.connect() as conn:
            cur = conn.execute("SELECT COUNT(*) FROM stock_master")
            return cur.fetchone()[0]

    def get_stock(self, symbol):
        with self.connect() as conn:
            cur = conn.execute("""
                SELECT symbol, code, name, market
                FROM stock_master
                WHERE symbol=?
            """, (symbol,))
            row = cur.fetchone()

        if not row:
            return None

        return {"symbol": row[0], "code": row[1], "name": row[2], "market": row[3]}

    def find_stock(self, text):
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
            return {"symbol": row[0], "code": row[1], "name": row[2], "market": row[3]}

        results = self.search_stock(text, limit=1)
        return results[0] if results else None

    def search_stock(self, keyword, limit=30):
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
            {"symbol": row[0], "code": row[1], "name": row[2], "market": row[3]}
            for row in rows
        ]

    def add_trade(self, symbol, side, shares, price, fee=0, tax=0, trade_date=None, note=""):
        if trade_date is None:
            trade_date = datetime.now().strftime("%Y-%m-%d")

        with self.connect() as conn:
            conn.execute("""
                INSERT INTO trade_records(
                    symbol, side, shares, price, fee, tax, trade_date, note, created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                symbol,
                side,
                shares,
                price,
                fee,
                tax,
                trade_date,
                note,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ))

    def delete_trade(self, trade_id):
        with self.connect() as conn:
            conn.execute("DELETE FROM trade_records WHERE id=?", (trade_id,))

    def delete_all_trades_for_symbol(self, symbol):
        with self.connect() as conn:
            conn.execute("DELETE FROM trade_records WHERE symbol=?", (symbol,))

    def get_trades(self, symbol=None):
        with self.connect() as conn:
            if symbol:
                cur = conn.execute("""
                    SELECT id, symbol, side, shares, price, fee, tax, trade_date, note
                    FROM trade_records
                    WHERE symbol=?
                    ORDER BY trade_date DESC, id DESC
                """, (symbol,))
            else:
                cur = conn.execute("""
                    SELECT id, symbol, side, shares, price, fee, tax, trade_date, note
                    FROM trade_records
                    ORDER BY trade_date DESC, id DESC
                """)
            rows = cur.fetchall()

        return rows

    def get_position_symbols(self):
        with self.connect() as conn:
            cur = conn.execute("""
                SELECT DISTINCT symbol
                FROM trade_records
                ORDER BY symbol
            """)
            rows = cur.fetchall()

        return [row[0] for row in rows]

    def calc_position(self, symbol):
        rows = self.get_trades(symbol)
        rows = list(reversed(rows))

        shares = 0.0
        cost = 0.0
        realized = 0.0

        for trade_id, symbol, side, qty, price, fee, tax, trade_date, note in rows:
            qty = float(qty)
            price = float(price)
            fee = float(fee or 0)
            tax = float(tax or 0)

            if side == "買入":
                shares += qty
                cost += qty * price + fee + tax

            elif side == "賣出":
                if shares <= 0:
                    continue

                sell_qty = min(qty, shares)
                avg_cost = cost / shares if shares else 0
                reduce_cost = avg_cost * sell_qty
                proceeds = sell_qty * price - fee - tax

                realized += proceeds - reduce_cost
                shares -= sell_qty
                cost -= reduce_cost

                if shares <= 0.000001:
                    shares = 0.0
                    cost = 0.0

        avg_cost = cost / shares if shares > 0 else 0

        return {
            "shares": shares,
            "cost": cost,
            "avg_cost": avg_cost,
            "realized": realized,
        }


# ============================================================
# 名稱資料來源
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
# 交易輸入視窗
# ============================================================

class TradeDialog(tk.Toplevel):
    def __init__(self, parent, title, stock_display="", default_side="買入", default_price=""):
        super().__init__(parent)
        self.title(title)
        self.geometry("430x380")
        self.resizable(False, False)
        self.result = None

        self.transient(parent)
        self.grab_set()

        frame = tk.Frame(self)
        frame.pack(fill=tk.BOTH, expand=True, padx=18, pady=15)

        tk.Label(frame, text=stock_display, font=("Microsoft JhengHei UI", 14, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 12)
        )

        tk.Label(frame, text="買賣類型：").grid(row=1, column=0, sticky="e", pady=6)
        self.side_var = tk.StringVar(value=default_side)
        side_box = ttk.Combobox(frame, textvariable=self.side_var, values=["買入", "賣出"], state="readonly", width=18)
        side_box.grid(row=1, column=1, sticky="w", pady=6)

        tk.Label(frame, text="股數：").grid(row=2, column=0, sticky="e", pady=6)
        self.shares_entry = tk.Entry(frame, width=24)
        self.shares_entry.grid(row=2, column=1, sticky="w", pady=6)
        self.shares_entry.insert(0, "1000")

        tk.Label(frame, text="成交股價：").grid(row=3, column=0, sticky="e", pady=6)
        self.price_entry = tk.Entry(frame, width=24)
        self.price_entry.grid(row=3, column=1, sticky="w", pady=6)
        self.price_entry.insert(0, default_price)

        tk.Label(frame, text="手續費：").grid(row=4, column=0, sticky="e", pady=6)
        self.fee_entry = tk.Entry(frame, width=24)
        self.fee_entry.grid(row=4, column=1, sticky="w", pady=6)
        self.fee_entry.insert(0, "0")

        tk.Label(frame, text="交易稅：").grid(row=5, column=0, sticky="e", pady=6)
        self.tax_entry = tk.Entry(frame, width=24)
        self.tax_entry.grid(row=5, column=1, sticky="w", pady=6)
        self.tax_entry.insert(0, "0")

        tk.Label(frame, text="日期：").grid(row=6, column=0, sticky="e", pady=6)
        self.date_entry = tk.Entry(frame, width=24)
        self.date_entry.grid(row=6, column=1, sticky="w", pady=6)
        self.date_entry.insert(0, datetime.now().strftime("%Y-%m-%d"))

        tk.Label(frame, text="備註：").grid(row=7, column=0, sticky="e", pady=6)
        self.note_entry = tk.Entry(frame, width=24)
        self.note_entry.grid(row=7, column=1, sticky="w", pady=6)

        btn_frame = tk.Frame(frame)
        btn_frame.grid(row=8, column=0, columnspan=2, pady=18)

        tk.Button(btn_frame, text="確定", width=12, command=self.ok).pack(side=tk.LEFT, padx=6)
        tk.Button(btn_frame, text="取消", width=12, command=self.cancel).pack(side=tk.LEFT, padx=6)

        self.shares_entry.focus_set()

    def ok(self):
        try:
            side = self.side_var.get()
            shares = parse_number(self.shares_entry.get())
            price = parse_number(self.price_entry.get())
            fee = parse_number(self.fee_entry.get() or 0)
            tax = parse_number(self.tax_entry.get() or 0)
            trade_date = self.date_entry.get().strip()
            note = self.note_entry.get().strip()

            if shares <= 0 or price <= 0:
                raise ValueError("股數與股價必須大於 0")

            self.result = {
                "side": side,
                "shares": shares,
                "price": price,
                "fee": fee,
                "tax": tax,
                "trade_date": trade_date,
                "note": note,
            }
            self.destroy()

        except Exception as e:
            messagebox.showerror("輸入錯誤", str(e), parent=self)

    def cancel(self):
        self.result = None
        self.destroy()


# ============================================================
# 主程式
# ============================================================

class TaiwanStockTrackerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.settings = load_settings()
        self.root.geometry(str(self.settings.get("window_geometry", "1280x760")))
        self.root.minsize(900, 560)
        self.root.resizable(True, True)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        self.db = StockDB(DB_FILE)
        self.watchlist = []
        self.market_var = tk.StringVar(value="上市")
        self.holding_market_var = tk.StringVar(value="上市")
        self.refresh_interval_var = tk.StringVar(value=str(self.settings.get("auto_refresh_minutes", 1)))
        self.auto_refresh_enabled = tk.BooleanVar(value=bool(self.settings.get("auto_refresh_enabled", True)))
        self.sort_reverse = {}
        self.holding_sort_reverse = {}
        self.latest_price_cache = {}

        self.setup_style()
        self.build_ui()

        self.prepare_name_db()
        self.load_watchlist()
        self.refresh_all(silent=True)
        self.refresh_holdings()

        self.root.after(self.get_refresh_ms(), self.auto_refresh)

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

        backup_frame = tk.Frame(title_frame, bg="#F4F6F7")
        backup_frame.pack(side=tk.RIGHT, padx=15)

        tk.Button(
            backup_frame,
            text="匯出所有資料",
            width=14,
            command=self.export_all_data
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            backup_frame,
            text="匯入所有資料",
            width=14,
            command=self.import_all_data
        ).pack(side=tk.LEFT, padx=4)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=12, pady=8)

        self.watch_tab = tk.Frame(self.notebook)
        self.holding_tab = tk.Frame(self.notebook)

        self.notebook.add(self.watch_tab, text="自選股追蹤")
        self.notebook.add(self.holding_tab, text="持股分析")

        self.build_watch_tab()
        self.build_holding_tab()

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

    def build_watch_tab(self):
        top = tk.Frame(self.watch_tab)
        top.pack(fill=tk.X, padx=10, pady=10)

        tk.Label(top, text="股票代號或名稱：", font=("Microsoft JhengHei UI", 12)).pack(side=tk.LEFT)

        self.stock_entry = tk.Entry(top, font=("Microsoft JhengHei UI", 13), width=24)
        self.stock_entry.pack(side=tk.LEFT, padx=5)
        self.stock_entry.insert(0, "台積電")
        self.stock_entry.bind("<Return>", lambda event: self.add_stock())
        self.stock_entry.bind("<KeyRelease>", self.update_suggestions)

        tk.Radiobutton(top, text="上市 .TW", variable=self.market_var, value="上市").pack(side=tk.LEFT, padx=3)
        tk.Radiobutton(top, text="上櫃 .TWO", variable=self.market_var, value="上櫃").pack(side=tk.LEFT, padx=3)

        tk.Button(top, text="加入追蹤", width=12, command=self.add_stock).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="立即更新", width=12, command=self.refresh_all).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="更新中文名稱", width=13, command=self.force_update_names).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="刪除選取", width=12, command=self.delete_selected).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="清空清單", width=12, command=self.clear_all).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="匯出 CSV", width=12, command=self.export_watch_csv).pack(side=tk.LEFT, padx=4)

        refresh_frame = tk.Frame(top)
        refresh_frame.pack(side=tk.RIGHT, padx=8)

        tk.Checkbutton(
            refresh_frame,
            text="自動更新",
            variable=self.auto_refresh_enabled,
            command=self.on_refresh_setting_changed
        ).pack(side=tk.LEFT)

        tk.Label(refresh_frame, text="間隔").pack(side=tk.LEFT, padx=(8, 2))

        self.refresh_combo = ttk.Combobox(
            refresh_frame,
            textvariable=self.refresh_interval_var,
            values=["1", "5", "10", "30", "手動"],
            state="readonly",
            width=6
        )
        self.refresh_combo.pack(side=tk.LEFT)
        self.refresh_combo.bind("<<ComboboxSelected>>", self.on_refresh_setting_changed)

        tk.Label(refresh_frame, text="分鐘").pack(side=tk.LEFT, padx=(2, 0))

        suggest_frame = tk.Frame(self.watch_tab)
        suggest_frame.pack(fill=tk.X, padx=10)

        tk.Label(suggest_frame, text="搜尋建議：").pack(side=tk.LEFT)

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

        self.name_count_label = tk.Label(suggest_frame, text="中文名稱資料庫：0 筆", fg="#607D8B")
        self.name_count_label.pack(side=tk.LEFT, padx=10)

        table_frame = tk.Frame(self.watch_tab)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        columns = ("股票", "市場", "現價", "漲跌", "漲跌幅", "開盤", "最高", "最低", "成交量", "MA5", "MA20", "更新時間")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="extended")
        self.tree.grid(row=0, column=0, sticky="nsew")

        scrollbar_y = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar_y.grid(row=0, column=1, sticky="ns")

        scrollbar_x = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        scrollbar_x.grid(row=1, column=0, sticky="ew")

        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        widths = {
            "股票": 230,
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

        self.watch_column_widths = self.load_column_widths("watch", widths)

        for col in columns:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_by_column(c))
            self.tree.column(
                col,
                width=widths.get(col, 100),
                minwidth=150 if col == "股票" else 70,
                anchor=self.get_column_anchor(col),
                stretch=True
            )

        self.tree.bind(
            "<Configure>",
            lambda event: self.schedule_resize_tree(self.tree, self.watch_column_widths)
        )

        self.tree.tag_configure("up", foreground="#C0392B")
        self.tree.tag_configure("down", foreground="#148F77")
        self.tree.tag_configure("flat", foreground="#2C3E50")
        self.tree.tag_configure("error", foreground="#7F8C8D")

        self.tree.bind("<Button-1>", lambda event: self.clear_selection_on_blank(event, self.tree))

    def build_holding_tab(self):
        top = tk.Frame(self.holding_tab)
        top.pack(fill=tk.X, padx=10, pady=10)

        tk.Label(top, text="持股代號或名稱：", font=("Microsoft JhengHei UI", 12)).pack(side=tk.LEFT)

        self.holding_entry = tk.Entry(top, font=("Microsoft JhengHei UI", 13), width=24)
        self.holding_entry.pack(side=tk.LEFT, padx=5)
        self.holding_entry.insert(0, "台積電")
        self.holding_entry.bind("<Return>", lambda event: self.add_holding_trade())
        self.holding_entry.bind("<KeyRelease>", self.update_holding_suggestions)

        tk.Radiobutton(top, text="上市 .TW", variable=self.holding_market_var, value="上市").pack(side=tk.LEFT, padx=3)
        tk.Radiobutton(top, text="上櫃 .TWO", variable=self.holding_market_var, value="上櫃").pack(side=tk.LEFT, padx=3)

        tk.Button(top, text="新增買入", width=12, command=lambda: self.add_holding_trade("買入")).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="新增賣出", width=12, command=lambda: self.add_holding_trade("賣出")).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="選取買入", width=12, command=lambda: self.add_trade_for_selected_holding("買入")).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="選取賣出", width=12, command=lambda: self.add_trade_for_selected_holding("賣出")).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="刪除持股", width=12, command=self.delete_selected_holding).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="重新計算", width=12, command=self.refresh_holdings).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="交易明細", width=12, command=self.show_trades_for_selected).pack(side=tk.LEFT, padx=4)
        tk.Button(top, text="匯出持股CSV", width=13, command=self.export_holding_csv).pack(side=tk.LEFT, padx=4)

        suggest_frame = tk.Frame(self.holding_tab)
        suggest_frame.pack(fill=tk.X, padx=10)

        tk.Label(suggest_frame, text="持股搜尋建議：").pack(side=tk.LEFT)

        self.holding_suggestion_var = tk.StringVar(value="")
        self.holding_suggestion_combo = ttk.Combobox(
            suggest_frame,
            textvariable=self.holding_suggestion_var,
            width=60,
            state="readonly",
            font=("Microsoft JhengHei UI", 10)
        )
        self.holding_suggestion_combo.pack(side=tk.LEFT, padx=5)
        self.holding_suggestion_combo.bind("<<ComboboxSelected>>", self.apply_holding_suggestion)

        summary = tk.Frame(self.holding_tab, bg="#FFF8E1")
        summary.pack(fill=tk.X, padx=10, pady=8)

        self.total_cost_label = tk.Label(summary, text="總成本：-", bg="#FFF8E1", font=("Microsoft JhengHei UI", 12, "bold"))
        self.total_cost_label.pack(side=tk.LEFT, padx=15, pady=8)

        self.total_value_label = tk.Label(summary, text="總市值：-", bg="#FFF8E1", font=("Microsoft JhengHei UI", 12, "bold"))
        self.total_value_label.pack(side=tk.LEFT, padx=15)

        self.total_pl_label = tk.Label(summary, text="總損益：-", bg="#FFF8E1", font=("Microsoft JhengHei UI", 12, "bold"))
        self.total_pl_label.pack(side=tk.LEFT, padx=15)

        self.total_return_label = tk.Label(summary, text="總報酬率：-", bg="#FFF8E1", font=("Microsoft JhengHei UI", 12, "bold"))
        self.total_return_label.pack(side=tk.LEFT, padx=15)

        table_frame = tk.Frame(self.holding_tab)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        columns = (
            "排名", "股票", "市場", "持有股數", "平均成本", "現價", "投入成本",
            "目前市值", "持股比例", "未實現損益", "報酬率", "已實現損益", "更新時間"
        )

        self.holding_tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="extended")
        self.holding_tree.grid(row=0, column=0, sticky="nsew")

        scrollbar_y = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.holding_tree.yview)
        scrollbar_y.grid(row=0, column=1, sticky="ns")

        scrollbar_x = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.holding_tree.xview)
        scrollbar_x.grid(row=1, column=0, sticky="ew")

        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.holding_tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        widths = {
            "排名": 70,
            "股票": 230,
            "市場": 70,
            "持有股數": 110,
            "平均成本": 105,
            "現價": 95,
            "投入成本": 120,
            "目前市值": 120,
            "持股比例": 95,
            "未實現損益": 120,
            "報酬率": 95,
            "已實現損益": 120,
            "更新時間": 170,
        }

        self.holding_column_widths = self.load_column_widths("holding", widths)

        for col in columns:
            self.holding_tree.heading(col, text=col, command=lambda c=col: self.sort_holding_by_column(c))
            self.holding_tree.column(
                col,
                width=widths.get(col, 100),
                minwidth=150 if col == "股票" else 70,
                anchor=self.get_column_anchor(col),
                stretch=True
            )

        self.holding_tree.bind(
            "<Configure>",
            lambda event: self.schedule_resize_tree(self.holding_tree, self.holding_column_widths)
        )

        self.holding_tree.tag_configure("gain", foreground="#C0392B")
        self.holding_tree.tag_configure("loss", foreground="#148F77")
        self.holding_tree.tag_configure("flat", foreground="#2C3E50")

        self.holding_tree.bind("<Button-1>", lambda event: self.clear_selection_on_blank(event, self.holding_tree))
        self.holding_tree.bind("<Double-1>", self.open_trades_on_double_click)

    def clear_selection_on_blank(self, event, tree):
        region = tree.identify_region(event.x, event.y)
        row = tree.identify_row(event.y)
        if region in ("nothing", "separator") or not row:
            tree.selection_remove(tree.selection())

    def get_column_anchor(self, col):
        """
        股票欄靠左，市場/更新時間置中，其餘數字欄靠右。
        """
        center_cols = {"排名", "市場", "更新時間"}
        left_cols = {"股票"}

        if col in left_cols:
            return tk.W

        if col in center_cols:
            return tk.CENTER

        return tk.E

    def load_column_widths(self, table_name, defaults):
        saved = self.settings.get("column_widths", {}).get(table_name, {})
        widths = defaults.copy()

        for col, value in saved.items():
            if col not in widths:
                continue
            try:
                widths[col] = max(int(value), 50)
            except Exception:
                pass

        return widths

    def save_ui_state(self):
        try:
            column_widths = self.settings.get("column_widths", {})
            column_widths["watch"] = {
                col: int(self.tree.column(col, "width"))
                for col in self.tree["columns"]
            }
            column_widths["holding"] = {
                col: int(self.holding_tree.column(col, "width"))
                for col in self.holding_tree["columns"]
            }

            self.settings["window_geometry"] = self.root.geometry()
            self.settings["column_widths"] = column_widths
            save_settings(self.settings)
        except Exception:
            write_error_log(traceback.format_exc())

    def on_close(self):
        self.save_watchlist()
        self.save_ui_state()
        self.root.destroy()

    def auto_resize_tree_columns(self, tree, width_profile):
        """
        依目前 Treeview 寬度自動調整欄寬。
        視窗縮小時保留水平捲軸；視窗放大時欄位跟著放大。
        """
        try:
            total_width = max(tree.winfo_width() - 24, 300)
            base_total = sum(width_profile.values())

            if base_total <= 0:
                return

            scale = max(total_width / base_total, 0.75)

            for col, base_width in width_profile.items():
                new_width = max(int(base_width * scale), 65)

                if col == "股票":
                    new_width = max(new_width, 160)
                    min_width = 150
                elif col == "更新時間":
                    new_width = max(new_width, 140)
                    min_width = 130
                else:
                    min_width = 70

                tree.column(
                    col,
                    width=new_width,
                    minwidth=min_width,
                    stretch=True,
                    anchor=self.get_column_anchor(col)
                )

        except Exception:
            pass

    def schedule_resize_tree(self, tree, width_profile):
        try:
            key = f"_resize_after_id_{id(tree)}"
            old_after_id = getattr(self, key, None)
            if old_after_id:
                self.root.after_cancel(old_after_id)
        except Exception:
            pass

        setattr(
            self,
            f"_resize_after_id_{id(tree)}",
            self.root.after(120, lambda: self.auto_resize_tree_columns(tree, width_profile))
        )

    def get_refresh_minutes(self):
        value = str(self.refresh_interval_var.get()).strip()
        if value == "手動":
            return 0
        try:
            minutes = int(value)
            return max(minutes, 1)
        except Exception:
            return 1

    def get_refresh_ms(self):
        minutes = self.get_refresh_minutes()
        if minutes <= 0:
            return 60 * 1000
        return minutes * 60 * 1000

    def on_refresh_setting_changed(self, event=None):
        minutes = self.get_refresh_minutes()
        self.settings["auto_refresh_minutes"] = minutes
        self.settings["auto_refresh_enabled"] = bool(self.auto_refresh_enabled.get())
        save_settings(self.settings)

        if str(self.refresh_interval_var.get()) == "手動":
            self.set_status("已切換為手動更新")
        else:
            self.set_status(f"自動更新間隔已改為 {minutes} 分鐘")

    # --------------------------------------------------------
    # 名稱資料庫
    # --------------------------------------------------------

    def prepare_name_db(self):
        self.set_status("正在建立中文股票名稱資料庫...")
        self.root.update_idletasks()

        self.db.upsert_names(build_common_rows())

        if self.db.count_names() < 100:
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
            self.db.upsert_names(rows)

        count = self.db.count_names()
        self.update_name_count()

        if show_message:
            messagebox.showinfo("完成", f"中文名稱資料庫已更新，共 {count} 筆")

        self.set_status(f"中文名稱資料庫更新完成，共 {count} 筆")

    def update_name_count(self):
        self.name_count_label.config(text=f"中文名稱資料庫：{self.db.count_names()} 筆")

    def get_stock_info(self, symbol):
        info = self.db.get_stock(symbol)

        if info:
            return info

        if symbol in COMMON_STOCKS:
            code, name, market = COMMON_STOCKS[symbol]
            self.db.upsert_names([(
                symbol, code, name, market, "builtin_late",
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            )])
            return {"symbol": symbol, "code": code, "name": name, "market": market}

        code = display_symbol(symbol)
        market = symbol_market(symbol)
        return {"symbol": symbol, "code": code, "name": code, "market": market}

    def resolve_input_to_symbol(self, text, market="上市"):
        raw = str(text).strip()

        if not raw:
            return ""

        if "[" in raw and "]" in raw:
            code = raw.split(" ", 1)[0].strip()
            mkt = "上櫃" if "上櫃" in raw else "上市"
            return normalize_symbol(code, mkt)

        up = raw.upper()

        if up.endswith(".TW") or up.endswith(".TWO"):
            return up

        found = self.db.find_stock(raw)

        if found:
            return found["symbol"]

        return normalize_symbol(raw, market)

    def update_suggestions(self, event=None):
        self.update_combo_suggestions(self.stock_entry, self.suggestion_combo, self.suggestion_var)

    def apply_suggestion(self, event=None):
        value = self.suggestion_var.get().strip()
        if value:
            self.stock_entry.delete(0, tk.END)
            self.stock_entry.insert(0, value)

    def update_holding_suggestions(self, event=None):
        self.update_combo_suggestions(self.holding_entry, self.holding_suggestion_combo, self.holding_suggestion_var)

    def apply_holding_suggestion(self, event=None):
        value = self.holding_suggestion_var.get().strip()
        if value:
            self.holding_entry.delete(0, tk.END)
            self.holding_entry.insert(0, value)

    def update_combo_suggestions(self, entry, combo, var):
        keyword = entry.get().strip()

        if not keyword:
            combo["values"] = []
            var.set("")
            return

        results = self.db.search_stock(keyword, limit=30)

        values = [
            f'{item["code"]} {item["name"]} [{item["market"]}]'
            for item in results
        ]

        combo["values"] = values

        if values:
            var.set(values[0])
        else:
            var.set("")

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

        data = {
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

        self.latest_price_cache[symbol] = data
        return data

    def get_latest_price(self, symbol):
        try:
            data = self.fetch_stock_data(symbol)
            return data["price"], data["time"]
        except Exception:
            if symbol in self.latest_price_cache:
                data = self.latest_price_cache[symbol]
                return data["price"], data["time"]
            raise

    # --------------------------------------------------------
    # 自選股操作
    # --------------------------------------------------------

    def add_stock(self):
        raw = self.stock_entry.get().strip()

        if not raw:
            messagebox.showwarning("提醒", "請輸入股票代號或中文名稱，例如 2330、台積電、0050")
            return

        symbol = self.resolve_input_to_symbol(raw, self.market_var.get())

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
            self.insert_or_update_watch_row(data)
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

    def refresh_all(self, silent=False):
        if not self.watchlist:
            self.update_count()
            if not silent:
                self.set_status("目前沒有追蹤股票")
            self.refresh_holdings()
            return

        success = 0
        failed = 0

        self.set_status("正在更新股價資料...")
        self.root.update_idletasks()

        for symbol in list(self.watchlist):
            try:
                data = self.fetch_stock_data(symbol)
                self.insert_or_update_watch_row(data)
                success += 1
            except Exception:
                failed += 1
                write_error_log(symbol + "\n" + traceback.format_exc())
                self.insert_error_watch_row(symbol)

        self.update_count()
        self.refresh_holdings()
        self.set_status(f"更新完成：成功 {success} 檔，失敗 {failed} 檔，時間 {datetime.now().strftime('%H:%M:%S')}")

    def auto_refresh(self):
        try:
            manual_mode = str(self.refresh_interval_var.get()) == "手動"
            if self.auto_refresh_enabled.get() and not manual_mode:
                self.refresh_all(silent=True)

            self.settings["auto_refresh_minutes"] = self.get_refresh_minutes()
            self.settings["auto_refresh_enabled"] = bool(self.auto_refresh_enabled.get())
            save_settings(self.settings)
        finally:
            self.root.after(self.get_refresh_ms(), self.auto_refresh)

    # --------------------------------------------------------
    # 持股功能
    # --------------------------------------------------------

    def add_holding_trade(self, default_side="買入"):
        raw = self.holding_entry.get().strip()

        if not raw:
            messagebox.showwarning("提醒", "請輸入股票代號或中文名稱")
            return

        symbol = self.resolve_input_to_symbol(raw, self.holding_market_var.get())
        self.open_trade_dialog(symbol, default_side)

    def add_trade_for_selected_holding(self, default_side="買入"):
        selected = self.holding_tree.selection()

        if not selected:
            messagebox.showinfo("提醒", "請先選取一支持股")
            return

        symbol = self.get_holding_symbol_from_item(selected[0])

        self.open_trade_dialog(symbol, default_side)

    def get_holding_symbol_from_item(self, item):
        values = self.holding_tree.item(item, "values")
        stock_text = values[1]
        code = stock_text.split(" ", 1)[0]
        market = values[2]
        return normalize_symbol(code, market)

    def open_trade_dialog(self, symbol, default_side="買入"):
        info = self.get_stock_info(symbol)
        stock_display = f'{info["code"]} {info["name"]} [{info["market"]}]'

        default_price = ""
        try:
            price, _ = self.get_latest_price(symbol)
            default_price = f"{price:.2f}"
        except Exception:
            pass

        dialog = TradeDialog(self.root, "新增買賣紀錄", stock_display, default_side, default_price)
        self.root.wait_window(dialog)

        if not dialog.result:
            return

        try:
            result = dialog.result
            self.db.add_trade(
                symbol=symbol,
                side=result["side"],
                shares=result["shares"],
                price=result["price"],
                fee=result["fee"],
                tax=result["tax"],
                trade_date=result["trade_date"],
                note=result["note"],
            )

            if symbol not in self.watchlist:
                self.watchlist.append(symbol)
                self.save_watchlist()

            self.refresh_all(silent=True)
            self.refresh_holdings()
            self.set_status(f"已新增 {stock_display} {result['side']} 紀錄")

        except Exception as e:
            write_error_log(traceback.format_exc())
            messagebox.showerror("錯誤", str(e))

    def delete_selected_holding(self):
        selected = self.holding_tree.selection()

        if not selected:
            messagebox.showinfo("提醒", "請先選取要刪除的持股")
            return

        msg = "這會刪除選取股票的所有買入/賣出紀錄，確定要刪除嗎？"
        if not messagebox.askyesno("確認刪除持股", msg):
            return

        for item in selected:
            values = self.holding_tree.item(item, "values")
            if not values:
                continue

            symbol = self.get_holding_symbol_from_item(item)

            self.db.delete_all_trades_for_symbol(symbol)

            if symbol in self.watchlist:
                # 持股刪除時只刪交易資料，不強制刪自選股；如要也刪可改這裡
                pass

        self.refresh_holdings()
        self.set_status("已刪除選取持股的所有交易紀錄")

    def refresh_holdings(self):
        for item in self.holding_tree.get_children():
            self.holding_tree.delete(item)

        symbols = self.db.get_position_symbols()

        total_cost = 0.0
        total_value = 0.0
        total_realized = 0.0
        positions = []

        for symbol in symbols:
            pos = self.db.calc_position(symbol)
            shares = pos["shares"]

            if shares <= 0:
                total_realized += pos["realized"]
                continue

            info = self.get_stock_info(symbol)

            try:
                price, update_time = self.get_latest_price(symbol)
            except Exception:
                price = 0.0
                update_time = "更新失敗"

            market_value = shares * price
            cost = pos["cost"]
            unrealized = market_value - cost
            return_pct = unrealized / cost * 100 if cost else 0
            total_cost += cost
            total_value += market_value
            total_realized += pos["realized"]

            tag = "flat"
            if unrealized > 0:
                tag = "gain"
            elif unrealized < 0:
                tag = "loss"

            positions.append({
                "info": info,
                "shares": shares,
                "avg_cost": pos["avg_cost"],
                "price": price,
                "cost": cost,
                "market_value": market_value,
                "unrealized": unrealized,
                "return_pct": return_pct,
                "realized": pos["realized"],
                "update_time": update_time,
                "tag": tag,
            })

        positions.sort(key=lambda item: item["unrealized"], reverse=True)

        for rank, item in enumerate(positions, start=1):
            info = item["info"]
            holding_pct = item["market_value"] / total_value * 100 if total_value else 0

            values = (
                rank,
                f'{info["code"]} {info["name"]}',
                info["market"],
                fmt_volume(item["shares"]),
                fmt_price(item["avg_cost"]),
                fmt_price(item["price"]),
                fmt_amount(item["cost"]),
                fmt_amount(item["market_value"]),
                f'{holding_pct:.2f}%',
                f'{item["unrealized"]:+,.0f}',
                f'{item["return_pct"]:+.2f}%',
                f'{item["realized"]:+,.0f}',
                item["update_time"],
            )

            self.holding_tree.insert("", tk.END, values=values, tags=(item["tag"],))

        total_pl = total_value - total_cost
        total_return = total_pl / total_cost * 100 if total_cost else 0

        self.total_cost_label.config(text=f"總成本：{fmt_amount(total_cost)}")
        self.total_value_label.config(text=f"總市值：{fmt_amount(total_value)}")
        self.total_pl_label.config(text=f"總損益：{total_pl:+,.0f}")
        self.total_return_label.config(text=f"總報酬率：{total_return:+.2f}%")

        if total_pl > 0:
            self.total_pl_label.config(fg="#C0392B")
            self.total_return_label.config(fg="#C0392B")
        elif total_pl < 0:
            self.total_pl_label.config(fg="#148F77")
            self.total_return_label.config(fg="#148F77")
        else:
            self.total_pl_label.config(fg="#2C3E50")
            self.total_return_label.config(fg="#2C3E50")

    def show_trades_for_selected(self):
        selected = self.holding_tree.selection()

        if not selected:
            messagebox.showinfo("提醒", "請先選取一支持股")
            return

        symbol = self.get_holding_symbol_from_item(selected[0])
        info = self.get_stock_info(symbol)

        win = tk.Toplevel(self.root)
        win.title(f"交易明細 - {info['code']} {info['name']}")
        win.geometry("900x420")

        cols = ("ID", "日期", "類型", "股數", "股價", "手續費", "交易稅", "備註")
        tree = ttk.Treeview(win, columns=cols, show="headings", selectmode="extended")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, anchor=tk.CENTER, width=100)

        for trade_id, symbol, side, shares, price, fee, tax, trade_date, note in self.db.get_trades(symbol):
            tree.insert(
                "",
                tk.END,
                values=(
                    trade_id,
                    trade_date,
                    side,
                    fmt_volume(shares),
                    fmt_price(price),
                    fmt_amount(fee),
                    fmt_amount(tax),
                    note or "",
                )
            )

        btn_frame = tk.Frame(win)
        btn_frame.pack(fill=tk.X, padx=10, pady=8)

        def delete_selected_trades():
            selected_items = tree.selection()

            if not selected_items:
                messagebox.showinfo("提醒", "請先選取交易紀錄", parent=win)
                return

            if not messagebox.askyesno("確認", "確定刪除選取交易紀錄？", parent=win):
                return

            for item in selected_items:
                trade_id = tree.item(item, "values")[0]
                self.db.delete_trade(trade_id)
                tree.delete(item)

            self.refresh_holdings()
            self.set_status("已刪除交易紀錄")

        tk.Button(btn_frame, text="刪除選取交易", width=16, command=delete_selected_trades).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="關閉", width=12, command=win.destroy).pack(side=tk.RIGHT, padx=5)

    def open_trades_on_double_click(self, event):
        region = self.holding_tree.identify_region(event.x, event.y)
        row = self.holding_tree.identify_row(event.y)

        if region == "cell" and row:
            self.holding_tree.selection_set(row)
            self.show_trades_for_selected()

    # --------------------------------------------------------
    # 表格
    # --------------------------------------------------------

    def insert_or_update_watch_row(self, data):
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

    def insert_error_watch_row(self, symbol):
        info = self.get_stock_info(symbol)
        values = (
            f'{info["code"]} {info["name"]}',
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

    def sort_holding_by_column(self, col):
        items = []
        for item in self.holding_tree.get_children(""):
            value = self.holding_tree.set(item, col)
            items.append((self.sort_value(value), item))

        reverse = self.holding_sort_reverse.get(col, False)
        items.sort(reverse=reverse)

        for idx, (_, item) in enumerate(items):
            self.holding_tree.move(item, "", idx)

        self.holding_sort_reverse[col] = not reverse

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
    # 全資料備份 / 還原
    # --------------------------------------------------------

    def export_all_data(self):
        default_name = f"TWStockGGG_Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
        file_path = filedialog.asksaveasfilename(
            title="匯出所有資料",
            defaultextension=".zip",
            initialdir=str(EXPORT_DIR),
            initialfile=default_name,
            filetypes=[("ZIP 備份檔", "*.zip")]
        )

        if not file_path:
            return

        try:
            self.save_watchlist()

            with zipfile.ZipFile(file_path, "w", zipfile.ZIP_DEFLATED) as z:
                if DB_FILE.exists():
                    z.write(DB_FILE, "stock_tracker.db")
                if WATCHLIST_FILE.exists():
                    z.write(WATCHLIST_FILE, "watchlist.json")
                if SETTINGS_FILE.exists():
                    z.write(SETTINGS_FILE, "settings.json")
                if LOG_FILE.exists():
                    z.write(LOG_FILE, "error_log.txt")

                meta = {
                    "app": APP_TITLE,
                    "version": APP_VERSION,
                    "exported_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }
                z.writestr("backup_info.json", json.dumps(meta, ensure_ascii=False, indent=2))

            self.settings["last_export_dir"] = str(Path(file_path).parent)
            save_settings(self.settings)
            messagebox.showinfo("完成", f"所有資料已匯出：\n{file_path}")

        except Exception as e:
            write_error_log(traceback.format_exc())
            messagebox.showerror("錯誤", f"匯出失敗：{e}")

    def import_all_data(self):
        file_path = filedialog.askopenfilename(
            title="匯入所有資料",
            initialdir=str(EXPORT_DIR),
            filetypes=[("ZIP 備份檔", "*.zip")]
        )

        if not file_path:
            return

        if not messagebox.askyesno(
            "確認匯入",
            "匯入會覆蓋目前的資料庫與自選股清單。\n\n確定要繼續嗎？"
        ):
            return

        try:
            backup_dir = BASE_DIR / f"before_import_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            backup_dir.mkdir(exist_ok=True)

            if DB_FILE.exists():
                shutil.copy2(DB_FILE, backup_dir / DB_FILE.name)
            if WATCHLIST_FILE.exists():
                shutil.copy2(WATCHLIST_FILE, backup_dir / WATCHLIST_FILE.name)

            with zipfile.ZipFile(file_path, "r") as z:
                names = z.namelist()

                if "stock_tracker.db" in names:
                    z.extract("stock_tracker.db", DATA_DIR)
                if "watchlist.json" in names:
                    z.extract("watchlist.json", DATA_DIR)
                if "settings.json" in names:
                    z.extract("settings.json", DATA_DIR)
                if "error_log.txt" in names:
                    z.extract("error_log.txt", LOG_DIR)

            self.settings = load_settings()
            self.refresh_interval_var.set(str(self.settings.get("auto_refresh_minutes", 1)))
            self.auto_refresh_enabled.set(bool(self.settings.get("auto_refresh_enabled", True)))
            self.db = StockDB(DB_FILE)

            for item in self.tree.get_children():
                self.tree.delete(item)
            for item in self.holding_tree.get_children():
                self.holding_tree.delete(item)

            self.watchlist = []
            self.load_watchlist()
            self.refresh_all(silent=True)
            self.refresh_holdings()
            self.update_name_count()

            messagebox.showinfo("完成", "資料匯入完成")

        except Exception as e:
            write_error_log(traceback.format_exc())
            messagebox.showerror("錯誤", f"匯入失敗：{e}")

    # --------------------------------------------------------
    # 匯出 CSV
    # --------------------------------------------------------

    def export_watch_csv(self):
        self.export_tree_csv(self.tree, "自選股追蹤")

    def export_holding_csv(self):
        self.export_tree_csv(self.holding_tree, "持股分析")

    def export_tree_csv(self, tree, prefix):
        items = tree.get_children()

        if not items:
            messagebox.showinfo("提醒", "目前沒有資料可以匯出")
            return

        default_name = f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"

        file_path = filedialog.asksaveasfilename(
            title="匯出 CSV",
            defaultextension=".csv",
            initialdir=str(EXPORT_DIR),
            initialfile=default_name,
            filetypes=[("CSV 檔案", "*.csv")]
        )

        if not file_path:
            return

        try:
            columns = tree["columns"]

            with open(file_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(columns)

                for item in items:
                    writer.writerow(tree.item(item, "values"))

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
    root = tk.Tk()
    app = TaiwanStockTrackerApp(root)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        error_text = traceback.format_exc()
        write_error_log(error_text)

        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(
                "程式錯誤",
                "程式發生錯誤，已寫入錯誤記錄：\n"
                f"{LOG_FILE}\n\n"
                f"{error_text[:2000]}"
            )
            root.destroy()
        except Exception:
            pass
