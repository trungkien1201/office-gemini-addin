@echo off
chcp 65001 >nul
title Kích hoạt Gemini Add-in cho Office 2019

:: Kiểm tra quyền Admin, nếu chưa có thì tự động xin quyền
net session >nul 2>&1
if %errorLevel% neq 0 (
    echo Đang yêu cầu quyền Administrator để cấu hình thư mục chia sẻ...
    powershell -Command "Start-Process cmd -ArgumentList '/c \"%~f0\"' -Verb RunAs"
    exit /b
)

echo ==========================================================
echo    CẤU HÌNH OFFICE 2019 TỰ ĐỘNG CHO GEMINI ADD-IN
echo ==========================================================

:: 1. Tạo thư mục và copy manifest
if not exist "C:\OfficeAddins" mkdir "C:\OfficeAddins"
copy /y "%~dp0manifest.xml" "C:\OfficeAddins\manifest.xml" >nul

:: 2. Tạo Windows Share
net share OfficeAddins="C:\OfficeAddins" /grant:Everyone,FULL >nul 2>&1
if %errorLevel% neq 0 (
    echo Thư mục chia sẻ OfficeAddins đã tồn tại hoặc vừa được cập nhật.
) else (
    echo [OK] Đã tạo thành công thư mục chia sẻ: \\ADMIN-PC\OfficeAddins
)

:: 3. Đăng ký vào Trust Center của Office 2019
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{11111111-1111-1111-1111-111111111111}" /v "Id" /t REG_SZ /d "{11111111-1111-1111-1111-111111111111}" /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{11111111-1111-1111-1111-111111111111}" /v "Url" /t REG_SZ /d "\\ADMIN-PC\OfficeAddins" /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{11111111-1111-1111-1111-111111111111}" /v "Flags" /t REG_DWORD /d 1 /f >nul

reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{d3b9e4a1-7c25-4c0a-9d32-6a1e8cf59e21}" /v "Id" /t REG_SZ /d "{d3b9e4a1-7c25-4c0a-9d32-6a1e8cf59e21}" /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{d3b9e4a1-7c25-4c0a-9d32-6a1e8cf59e21}" /v "Url" /t REG_SZ /d "\\localhost\OfficeAddins" /f >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{d3b9e4a1-7c25-4c0a-9d32-6a1e8cf59e21}" /v "Flags" /t REG_DWORD /d 1 /f >nul

echo [OK] Đã đăng ký đường dẫn tin cậy cho Office 2019!
echo.
echo ==========================================================
echo HOÀN TẤT!
echo BÂY GIỜ BẠN CHỈ CẦN:
echo 1. Khởi động lại Word, Excel hoặc PowerPoint.
echo 2. Vào Insert (Chèn) -> My Add-ins (Tiện ích bổ sung của tôi) -> See All...
echo 3. Chọn tab SHARED FOLDER (Thư mục chia sẻ) -> bấm Refresh (Làm mới) -> chọn Gemini Assistant.
echo ==========================================================
echo.
pause
