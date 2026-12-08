@echo off
chcp 65001 >nul
title 安裝必要套件 - 宏肯品檢異常紀錄自動分類系統
cd /d "%~dp0"

echo ========================================================
echo   正在為此電腦安裝執行所需的 Python 套件...
echo   (streamlit, easyocr, openpyxl, pillow)
echo ========================================================
echo.

python -m pip install --upgrade pip
python -m pip install -r requirements.txt

echo.
echo ========================================================
echo   安裝完成！現在可直接雙擊「啟動系統.bat」開啟系統。
echo ========================================================
pause
