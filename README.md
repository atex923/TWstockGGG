# 跟著鈴鈴五零走 / TWStockGGG

台灣股票追蹤與持股分析工具。

## 專案名稱

- 中文：跟著鈴鈴五零走
- 英文：TWStockGGG
- GitHub：`https://github.com/atex923/TWstockGGG.git`

## 目前穩定版

目前整理到：V2.6.0

## 主要功能

- 台股自選股追蹤
- 股票中文名稱顯示
- 代號 / 中文名稱搜尋
- 上市 / 上櫃支援
- 股價、漲跌、成交量
- MA5 / MA20
- 第二分頁持股分析
- 買入 / 賣出紀錄
- 平均成本、總市值、未實現損益、已實現損益
- 持股比例與損益排行
- 雙擊持股開啟交易明細
- 記住視窗大小、位置與欄位寬度
- ZIP 匯出 / 匯入全部資料
- `.pyw` 雙擊執行
- 視窗自適應縮放
- 數字欄位右對齊

## 安裝套件

```bash
python -m pip install --upgrade pandas yfinance requests twstock
```

## 執行

GitHub 首頁根目錄主程式：

```bash
python TWStockGGG.py
```

或雙擊：

```text
TWStockGGG.pyw
```

開發用同步檔：

```bash
python src/TWStockGGG_current.py
```

或雙擊：

```text
src/TWStockGGG_current.pyw
```

## 資料夾

V2.6.0 起資料位置：

```text
C:\Users\你的帳號\TWStockGGG\
```

第一次開啟 V2.6.0 時，會自動從舊版資料夾遷移既有資料：

```text
C:\Users\你的帳號\TaiwanStockTracker\
```
