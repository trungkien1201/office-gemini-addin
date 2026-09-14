@echo off
cd /d "%~dp0"
title Gemini Office Suite Server (Port 3000)
cls
echo ==========================================================
echo  [1/2] Dang kiem tra va tu dong dong tien trinh cu...
echo ==========================================================

:: Tu dong tat moi tien trinh dang chiem cong 3000
for /f "tokens=5" %%a in ('netstat -aon ^| findstr /r ":3000.*LISTENING"') do (
    taskkill /f /pid %%a >nul 2>&1
)

echo [OK] Cong 3000 da san sang!
echo.
echo ==========================================================
echo  [2/2] Dang khoi dong Gemini Office Add-in Server...
echo ==========================================================
echo  Dia chi: https://localhost:3000/taskpane.html
echo  Thu muc: %~dp0
echo ==========================================================
echo.
node server.js
if %errorlevel% neq 0 (
    echo.
    echo Server da dung lai (Exit code %errorlevel%).
)
pause
