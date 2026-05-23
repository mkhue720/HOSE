@echo off
chcp 65001 > nul
echo ============================================
echo  Tool Tim Ngay Chao San HOSE - Google Sheets
echo ============================================
echo.
cd /d "%~dp0"
.venv\Scripts\python.exe find_listed_date_gsheet.py
pause
