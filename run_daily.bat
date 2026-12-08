@echo off
REM 每日排程執行：由 Windows 工作排程器呼叫
cd /d "%~dp0"
python report.py
