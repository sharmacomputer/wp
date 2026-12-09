@echo off
chcp 65001 >nul
set "APP_DIR=%~dp0"
cd /d "%APP_DIR%"

if /i "%~1"=="bg" (
    wscript.exe "%APP_DIR%start-background.vbs"
    echo [OK] WhatsApp Auto-Printer started silently in background.
    exit /b 0
)

if /i "%~1"=="log" (
    if exist "%APP_DIR%service.log" (
        powershell -NoProfile -Command "Get-Content '%APP_DIR%service.log' -Tail 25"
    ) else (
        echo (No log entries yet)
    )
    exit /b 0
)

if /i "%~1"=="stop" (
    if exist "%APP_DIR%service.pid" (
        for /f %%i in ('type "%APP_DIR%service.pid"') do taskkill /PID %%i /F >nul 2>&1
        del "%APP_DIR%service.pid" >nul 2>&1
    )
    powershell -NoProfile -Command "Get-Process -Name chrome -ErrorAction SilentlyContinue | Where-Object { $_.Path -like '*puppeteer*' } | Stop-Process -Force -ErrorAction SilentlyContinue" >nul 2>&1
    echo [OK] Background service stopped.
    exit /b 0
)

call "%APP_DIR%start-service.bat"
