@echo off
setlocal enabledelayedexpansion
title Translation Target Detection Engine v2.6
color 0A
mode con: cols=70 lines=35
cd /d "%~dp0"

echo.
echo  ============================================================
echo   TRANSLATION TARGET DETECTION ENGINE  v2.6
echo  ============================================================
echo.

:: ── Python check ─────────────────────────────────────────────────
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo  [ERROR] Python not found.
    echo  Install from https://python.org - check "Add Python to PATH"
    pause & exit /b 1
)
for /f "tokens=*" %%v in ('python --version 2^>^&1') do echo  [OK] %%v

:: ── Kill any existing process on port 8501 ────────────────────────
for /f "tokens=5" %%p in ('netstat -aon 2^>nul ^| findstr ":8501 " ^| findstr "LISTENING"') do (
    taskkill /F /PID %%p >nul 2>&1
)
timeout /t 1 /nobreak >nul

:: ── Dependencies ─────────────────────────────────────────────────
echo  [Checking] Dependencies...
python -c "import streamlit,docx,lxml,openpyxl" >nul 2>&1
if %errorlevel% neq 0 (
    echo  [Setup] Installing dependencies - ~1 minute...
    python -m pip install streamlit python-docx lxml openpyxl --quiet
    if !errorlevel! neq 0 (
        echo  [ERROR] Install failed. Check internet connection.
        pause & exit /b 1
    )
    echo  [OK] Dependencies installed.
) else (
    echo  [OK] Dependencies ready.
)

:: ── Launch ───────────────────────────────────────────────────────
echo.
echo  ============================================================
echo   Starting... browser opens automatically.
echo   Keep this window open while using the tool.
echo   Press Ctrl+C to stop.
echo  ============================================================
echo.

:: Start streamlit headless (it will NOT open browser itself)
start "" /B python -m streamlit run app.py ^
    --server.headless true ^
    --server.port 8501 ^
    --server.address localhost ^
    --browser.gatherUsageStats false ^
    --server.maxUploadSize 200

:: Poll until server is up then open browser ONCE
echo  Waiting for server...
set /a tries=0
:poll
    timeout /t 1 /nobreak >nul
    set /a tries+=1
    powershell -NoProfile -Command ^
        "try{[void](New-Object Net.WebClient).DownloadString('http://localhost:8501');exit 0}catch{exit 1}" >nul 2>&1
    if !errorlevel! equ 0 goto :open
    if !tries! geq 25 goto :open
    goto :poll

:open
start "" http://localhost:8501
echo  [READY] http://localhost:8501
echo.

:: Keep window alive so streamlit keeps running
:keep
timeout /t 3 /nobreak >nul
powershell -NoProfile -Command ^
    "try{[void](New-Object Net.WebClient).DownloadString('http://localhost:8501');exit 0}catch{exit 1}" >nul 2>&1
if !errorlevel! equ 0 goto :keep

echo.
echo  [Stopped] Server stopped. Press any key to close.
pause >nul
