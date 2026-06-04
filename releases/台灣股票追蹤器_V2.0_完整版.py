# -*- coding: utf-8 -*-
"""
台灣股票追蹤器 V2.0 完整版
------------------------------------------------------------
功能：
1. 自動檢查並安裝缺少套件
2. 台灣上市股票 .TW / 上櫃股票 .TWO 支援
3. 自選股追蹤清單
4. 自動儲存 / 載入追蹤清單
5. 即時更新近期股價資料
6. 漲跌顏色標示
7. 每 5 分鐘自動更新
8. 匯出 CSV
9. 顯示 MA5 / MA20
10. 適合 Windows 直接執行與 PyInstaller 打包

安裝方式：
直接執行本檔案即可，程式會自動安裝缺少套件。

如果要手動安裝：
pip install yfinance pandas requests
"""

import os
import sys
import csv
import json
import time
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
]


def ensure_package(import_name, pip_name=None):
    """
    檢查套件是否存在，若不存在則自動安裝。
    import_name：Python import 名稱
    pip_name：pip install 名稱
    """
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
        ok = ensure_package(import_name, pip_name)
        if not ok:
            failed.append(pip_name)

    if failed:
        msg = "以下套件安裝失敗：\n" + "\n".join(failed)
        msg += "\n\n請手動執行：\n"
        msg += "pip install " + " ".join(failed)
        raise RuntimeError(msg)


check_required_packages()


# 套件檢查完成後再 import
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd
import yfinance as yf


# ============================================================
# 基本設定
# ============================================================

APP_TITLE = "台灣股票追蹤器 V2.0"
APP_VERSION = "V2.0"

BASE_DIR = Path.home() / "TaiwanStockTracker"
BASE_DIR.mkdir(exist_ok=True)

WATCHLIST_FILE = BASE_DIR / "watchlist.json"
LOG_FILE = BASE_DIR / "error_log.txt"

AUTO_REFRESH_MINUTES = 5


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


def normalize_symbol(code, market="TW"):
    """
    將輸入代號轉換為 Yahoo Finance 台股格式。
    2330 -> 2330.TW
    0050 -> 0050.TW
    6488 + TWO -> 6488.TWO
    """
    code = str(code).strip().upper()

    if not code:
        return ""

    if code.endswith(".TW") or code.endswith(".TWO"):
        return code

    code = code.replace(" ", "")

    if market == "TWO":
        return f"{code}.TWO"

    return f"{code}.TW"


def display_symbol(symbol):
    return symbol.replace(".TW", "").replace(".TWO", "")


# ============================================================
# 主程式
# ============================================================

class TaiwanStockTrackerV2:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1280x720")
        self.root.minsize(1120, 620)

        self.watchlist = []
        self.auto_refresh_enabled = tk.BooleanVar(value=True)
        self.market_var = tk.StringVar(value="TW")

        self.sort_reverse = {}
        self.last_update_time = None

        self.setup_style()
        self.build_ui()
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

        default_font = ("Microsoft JhengHei UI", 11)
        heading_font = ("Microsoft JhengHei UI", 11, "bold")

        style.configure("Treeview", font=default_font, rowheight=32)
        style.configure("Treeview.Heading", font=heading_font)
        style.map("Treeview", background=[("selected", "#D6EAF8")])

    def build_ui(self):
        # 標題
        title_frame = tk.Frame(self.root, bg="#F4F6F7")
        title_frame.pack(fill=tk.X)

        title = tk.Label(
            title_frame,
            text=APP_TITLE,
            font=("Microsoft JhengHei UI", 24, "bold"),
            bg="#F4F6F7",
            fg="#1F2D3D"
        )
        title.pack(side=tk.LEFT, padx=18, pady=14)

        subtitle = tk.Label(
            title_frame,
            text="自選股 / 股價 / 漲跌 / MA5 / MA20 / CSV 匯出",
            font=("Microsoft JhengHei UI", 11),
            bg="#F4F6F7",
            fg="#607D8B"
        )
        subtitle.pack(side=tk.LEFT, padx=10, pady=20)

        # 上方輸入區
        top = tk.Frame(self.root)
        top.pack(fill=tk.X, padx=15, pady=10)

        tk.Label(
            top,
            text="股票代號：",
            font=("Microsoft JhengHei UI", 12)
        ).pack(side=tk.LEFT)

        self.stock_entry = tk.Entry(
            top,
            font=("Microsoft JhengHei UI", 13),
            width=14
        )
        self.stock_entry.pack(side=tk.LEFT, padx=5)
        self.stock_entry.insert(0, "2330")
        self.stock_entry.bind("<Return>", lambda event: self.add_stock())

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

        tk.Button(
            top,
            text="加入追蹤",
            width=12,
            command=self.add_stock
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            top,
            text="立即更新",
            width=12,
            command=self.refresh_all
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            top,
            text="刪除選取",
            width=12,
            command=self.delete_selected
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            top,
            text="清空清單",
            width=12,
            command=self.clear_all
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            top,
            text="匯出 CSV",
            width=12,
            command=self.export_csv
        ).pack(side=tk.LEFT, padx=4)

        tk.Checkbutton(
            top,
            text="每 5 分鐘自動更新",
            variable=self.auto_refresh_enabled,
            font=("Microsoft JhengHei UI", 10)
        ).pack(side=tk.RIGHT, padx=8)

        # 表格區
        table_frame = tk.Frame(self.root)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        columns = (
            "代號",
            "市場",
            "名稱",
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

        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        widths = {
            "代號": 80,
            "市場": 70,
            "名稱": 190,
            "現價": 95,
            "漲跌": 95,
            "漲跌幅": 95,
            "開盤": 95,
            "最高": 95,
            "最低": 95,
            "成交量": 125,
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

        # 下方資訊列
        bottom = tk.Frame(self.root, bg="#F4F6F7")
        bottom.pack(fill=tk.X, padx=0, pady=0)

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
    # 資料抓取
    # --------------------------------------------------------

    def fetch_stock_data(self, symbol):
        """
        使用 yfinance 抓取台股資料。
        注意：Yahoo Finance 資料可能延遲，不適合作為下單依據。
        """
        stock = yf.Ticker(symbol)

        # 抓 3 個月資料，用來計算 MA5 / MA20
        hist = stock.history(period="3mo", interval="1d", auto_adjust=False)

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
        change_percent = (change / prev_close * 100) if prev_close else 0.0

        ma5 = safe_float(hist["Close"].tail(5).mean())
        ma20 = safe_float(hist["Close"].tail(20).mean())

        name = self.get_stock_name(stock, symbol)

        market = "上市" if symbol.endswith(".TW") else "上櫃"

        return {
            "symbol": symbol,
            "code": display_symbol(symbol),
            "market": market,
            "name": name,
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

    def get_stock_name(self, stock, symbol):
        """
        yfinance 的 info 有時較慢，失敗就用代號顯示，避免閃退。
        """
        try:
            info = stock.get_info()
            name = (
                info.get("longName")
                or info.get("shortName")
                or info.get("displayName")
                or symbol
            )
            return name
        except Exception:
            return symbol

    # --------------------------------------------------------
    # 追蹤清單操作
    # --------------------------------------------------------

    def add_stock(self):
        code = self.stock_entry.get().strip()

        if not code:
            messagebox.showwarning("提醒", "請輸入股票代號，例如 2330、0050、6488")
            return

        symbol = normalize_symbol(code, self.market_var.get())

        if symbol in self.watchlist:
            messagebox.showinfo("提醒", f"{symbol} 已經在追蹤清單中")
            return

        self.set_status(f"正在加入 {symbol}...")
        self.root.update_idletasks()

        try:
            data = self.fetch_stock_data(symbol)
            self.watchlist.append(symbol)
            self.insert_or_update_row(data)
            self.save_watchlist()
            self.update_count()
            self.set_status(f"已加入 {symbol}")
        except Exception as e:
            write_error_log(traceback.format_exc())
            messagebox.showerror("加入失敗", str(e))
            self.set_status("加入失敗，請確認股票代號")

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
            symbol_tw = code + ".TW"
            symbol_two = code + ".TWO"

            if symbol_tw in self.watchlist:
                self.watchlist.remove(symbol_tw)

            if symbol_two in self.watchlist:
                self.watchlist.remove(symbol_two)

            self.tree.delete(item)

        self.save_watchlist()
        self.update_count()
        self.set_status("已刪除選取股票")

    def clear_all(self):
        if not self.watchlist:
            return

        confirm = messagebox.askyesno("確認", "確定要清空所有追蹤股票嗎？")
        if not confirm:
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
    # 表格顯示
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
            if item_values and item_values[0] == data["code"] and item_values[1] == data["market"]:
                found_item = item
                break

        if found_item:
            self.tree.item(found_item, values=values, tags=(tag,))
        else:
            self.tree.insert("", tk.END, values=values, tags=(tag,))

    def insert_error_row(self, symbol):
        code = display_symbol(symbol)
        market = "上市" if symbol.endswith(".TW") else "上櫃"

        values = (
            code,
            market,
            "更新失敗",
            "-",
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
        if value is None:
            return ""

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
                market = "上市" if symbol.endswith(".TW") else "上櫃"
                self.tree.insert(
                    "",
                    tk.END,
                    values=(
                        code,
                        market,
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
                        "-",
                    ),
                    tags=("flat",),
                )

            self.update_count()
            self.set_status(f"已載入追蹤清單：{len(self.watchlist)} 檔")

        except Exception:
            write_error_log(traceback.format_exc())
            messagebox.showerror("錯誤", "追蹤清單載入失敗，已寫入 error_log.txt")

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
        app = TaiwanStockTrackerV2(root)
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
