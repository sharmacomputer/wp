@echo off
chcp 65001 >nul
title WhatsApp Auto Printer - Settings Manager
cd /d "%~dp0"
node manage-groups.js
pause
