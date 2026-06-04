@echo off
chcp 65001 >nul
title 台灣股票追蹤器 V2.5.C - 套件安裝
echo ========================================
echo 台灣股票追蹤器 V2.5.C 套件安裝
echo ========================================
echo.
python -m pip install --upgrade pip
python -m pip install --upgrade pandas yfinance requests twstock
echo.
echo 安裝完成，請重新雙擊 台灣股票追蹤器_V2.5.C_數字右對齊版.pyw
pause
