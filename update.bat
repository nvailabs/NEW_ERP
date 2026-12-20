@echo off
setlocal
cd /d "%~dp0"
title ERP Migration Assistant - Update
echo ============================================================
echo   ERP Migration Assistant - UPDATE TO LATEST VERSION
echo ============================================================
echo.
where git >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Git is not installed. Get it from https://git-scm.com/download/win
    pause
    exit /b 1
)
if not exist ".git" (
    echo [ERROR] This folder was not downloaded with "git clone", so it cannot update itself.
    echo         Ask the project owner for the clone command.
    pause
    exit /b 1
)
if not exist "venv\Scripts\python.exe" (
    echo The application is not installed yet. Please run install.bat first.
    pause
    exit /b 1
)

echo [1/3] Downloading the latest version...
git pull --ff-only
if errorlevel 1 (
    echo.
    echo [ERROR] Update failed. You may have changed files in this folder.
    echo         Do NOT edit files here. Ask the project owner for help.
    pause
    exit /b 1
)

echo [2/3] Updating packages...
"venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 ( echo [ERROR] Package update failed. & pause & exit /b 1 )

echo [3/3] Running self-test...
"venv\Scripts\python.exe" tests\test_models.py
if errorlevel 1 (
    echo [ERROR] Self-test FAILED after the update. Do not use the application. Contact the project owner.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   UPDATE COMPLETE - you are on the latest version.
echo   Start the app from the desktop icon as usual.
echo ============================================================
pause
