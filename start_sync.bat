@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "E:\DATABASE POWER BI Online Dashboard"
python sync_to_dashboard.py --watch
pause
