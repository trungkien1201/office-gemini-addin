@echo off
chcp 65001 >nul
title Cài đặt khởi động cùng Windows

set "STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
set "TARGET_FILE=%~dp0CHAY_NGAM.vbs"
set "VBS_FILE=%STARTUP_DIR%\gemini_addin_startup.vbs"

echo Set WshShell = CreateObject("WScript.Shell") > "%VBS_FILE%"
echo WshShell.CurrentDirectory = "%~dp0" >> "%VBS_FILE%"
echo WshShell.Run "wscript.exe ""%TARGET_FILE%""", 0, False >> "%VBS_FILE%"

echo =========================================================
echo  [OK] Đã thiết lập thành công!
echo  Gemini Office Add-in sẽ tự động chạy ngầm mỗi khi mở máy.
echo =========================================================
echo.
pause
