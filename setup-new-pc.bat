@echo off
title WhatsApp Auto-Printer - 1-Click Auto Installer
cd /d "%~dp0"

echo ===================================================================
echo       WhatsApp Auto-Printer: 1-Click Auto Setup
echo ===================================================================
echo.

:: 1. Node.js जांचें
where node >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    echo [✔] Node.js पहले से इंस्टॉल है।
    goto check_modules
)

echo [1/3] Node.js नहीं मिला। ऑटोमैटिक डाउनलोड शुरू हो रहा है...
powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; (New-Object System.Net.WebClient).DownloadFile('https://nodejs.org/dist/v20.18.0/node-v20.18.0-x64.msi', 'node_installer.msi')"

if not exist "node_installer.msi" (
    echo [❌] डाउनलोड विफल हुआ। कृपया इंटरनेट कनेक्शन की जांच करें।
    pause
    exit /b 1
)

echo [2/3] Node.js बैकग्राउंड में इंस्टॉल हो रहा है (कृपया 30-40 सेकंड प्रतीक्षा करें)...
msiexec /i node_installer.msi /qn /norestart
del node_installer.msi >nul 2>nul

:: Path रिफ्रेश करें
set "PATH=%ProgramFiles%\nodejs;%LOCALAPPDATA%\Programs\node;%PATH%"

:: दोबारा चेक करें
where node >nul 2>nul
if %ERRORLEVEL% NEQ 0 (
    set "PATH=C:\Program Files\nodejs;%PATH%"
)

:check_modules
:: 2. चेक करें कि क्या node_modules मौजूद हैं
if not exist "node_modules" (
    echo [3/3] आवश्यक लाइब्रेरीज़ इंस्टॉल की जा रही हैं...
    call npm.cmd install
) else (
    echo [✔] आवश्यक लाइब्रेरीज़ पहले से मौजूद हैं।
)

:: 3. डिफ़ॉल्ट प्रिंटर चेक करें
echo.
echo ===================================================================
echo   ✅ सेटअप 100%% पूरा हुआ! अब सर्विस चालू की जा रही है...
echo ===================================================================
echo.
timeout /t 3 >nul

call start-service.bat
