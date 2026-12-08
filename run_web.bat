@echo off
REM 啟動網頁版對話助理：雙擊執行後，瀏覽器開 http://localhost:8501
REM 試玩假資料：run_web.bat --demo
cd /d "%~dp0"
if "%1"=="--demo" (
    python -m streamlit run web.py --server.port 8501 -- --demo
) else (
    python -m streamlit run web.py --server.port 8501
)
