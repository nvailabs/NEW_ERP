@echo off
setlocal
cd /d "%~dp0"
title ERP Migration Assistant
if not exist "venv\Scripts\python.exe" (
    echo The application is not installed yet. Please run install.bat first.
    pause
    exit /b 1
)
echo Starting ERP Migration Assistant...
echo Your browser will open automatically. KEEP THIS WINDOW OPEN while you work.
echo Close this window (or press Ctrl+C) to stop the application.
echo.
"venv\Scripts\python.exe" -m streamlit run app.py --server.headless false --browser.gatherUsageStats false
pause
