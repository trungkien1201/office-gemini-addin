@echo off
cls
echo ===================================================
echo [1/2] Enabling Localhost Loopback for Office 2019...
echo ===================================================
CheckNetIsolation.exe LoopbackExempt -a -n=microsoft.win32webviewhost_cw5n1h2txyewy
CheckNetIsolation.exe LoopbackExempt -a -p=S-1-15-2-1

echo.
echo ===================================================
echo [2/2] Installing SSL Certificate for localhost...
echo ===================================================
certutil.exe -addstore -f Root "C:\Users\Admin\.office-addin-dev-certs\ca.crt"

echo.
echo ===================================================
echo  ALL DONE! PLEASE RELOAD EXCEL ADD-IN.
echo ===================================================
pause
