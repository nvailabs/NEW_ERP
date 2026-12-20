@echo off
setlocal
cd /d "%~dp0"
title ERP Migration Assistant - First-time Install
echo ============================================================
echo   ERP Migration Assistant - FIRST-TIME INSTALL
echo ============================================================
echo.

rem ---- 1. find Python
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY ( where python >nul 2>nul && set "PY=python" )
if not defined PY (
    echo [ERROR] Python 3.10 or newer was not found.
    echo         Install it from https://www.python.org/downloads/
    echo         and tick "Add Python to PATH" during setup. Then run install.bat again.
    pause
    exit /b 1
)
echo [1/5] Python found: %PY%

rem ---- 2. virtual environment
if not exist "venv\Scripts\python.exe" (
    echo [2/5] Creating virtual environment...
    %PY% -m venv venv
    if errorlevel 1 ( echo [ERROR] Could not create the virtual environment. & pause & exit /b 1 )
) else (
    echo [2/5] Virtual environment already exists.
)

rem ---- 3. dependencies
echo [3/5] Installing packages (this can take a few minutes)...
"venv\Scripts\python.exe" -m pip install --upgrade pip >nul
"venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 ( echo [ERROR] Package installation failed. Check your internet connection. & pause & exit /b 1 )

rem ---- 4. check run (self-test with the spec examples)
echo [4/5] Running self-test...
"venv\Scripts\python.exe" tests\test_models.py
if errorlevel 1 (
    echo.
    echo [ERROR] Self-test FAILED. Do not use the application. Send a screenshot of this window to the project owner.
    pause
    exit /b 1
)
echo Self-test passed.

rem ---- 5. desktop shortcut
echo [5/5] Creating desktop shortcut...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0create_shortcut.ps1"

echo.
echo ============================================================
echo   INSTALL COMPLETE
echo   Double-click "ERP Migration Assistant" on your Desktop to start.
echo ============================================================
pause
