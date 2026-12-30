@echo off
chcp 65001 >nul
title Hủy khởi động cùng Windows

set "STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
set "VBS_FILE=%STARTUP_DIR%\gemini_addin_startup.vbs"

echo =========================================================
if exist "%VBS_FILE%" (
    del /f /q "%VBS_FILE%"
    echo  [OK] Đã hủy khởi động cùng Windows thành công!
) else (
    echo  [INFO] Chưa được cài đặt khởi động cùng Windows.
)
echo =========================================================
echo.
pause
