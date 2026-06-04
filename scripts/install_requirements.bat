@echo off
chcp 65001 >nul
python -m pip install --upgrade pip
python -m pip install --upgrade -r requirements.txt
pause
