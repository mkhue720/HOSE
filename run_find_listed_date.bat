@echo off
chcp 65001 > nul
echo ============================================
echo  Tool Tim Ngay Chao San HOSE - AI Search
echo ============================================
echo.
cd /d "%~dp0"
.venv\Scripts\python.exe find_listed_date.py
pause
