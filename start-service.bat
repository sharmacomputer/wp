@echo off
chcp 65001 >nul
title WhatsApp Auto-Printer Hub
cd /d "%~dp0"

set BG_MODE=0
if "%~1"=="--background" set BG_MODE=1

:: 24-hour automatic update check for WhatsApp Web & Puppeteer/Chrome
node -e "const fs=require('fs'),p='.last_update_check',now=Date.now(); let last=0; try{last=Number(fs.readFileSync(p,'utf8'))||0}catch(e){} if(now-last>86400000){fs.writeFileSync(p,String(now)); process.exit(1)} process.exit(0)" >nul 2>&1
if %ERRORLEVEL%==1 (
    echo ===================================================
    echo   Checking for WhatsApp / Chrome updates...
    echo ===================================================
    call npm update whatsapp-web.js puppeteer --no-audit --no-fund --loglevel=error
    echo.
)

:: Interactive double-click opens the All-in-One Hub Menu
if "%BG_MODE%"=="0" (
    node manage-groups.js
    exit /b
)

:: Background auto-start mode on PC boot
:loop
powershell -NoProfile -Command "Get-Process -Name chrome -ErrorAction SilentlyContinue | Where-Object { $_.Path -like '*puppeteer*' } | Stop-Process -Force -ErrorAction SilentlyContinue" >nul 2>&1

node index.js --background
set EXITCODE=%ERRORLEVEL%

if "%EXITCODE%"=="42" (
    timeout /t 2 >nul
    goto loop
)

if "%EXITCODE%"=="43" (
    call npm update whatsapp-web.js puppeteer --no-audit --no-fund --loglevel=error
    timeout /t 2 >nul
    goto loop
)
