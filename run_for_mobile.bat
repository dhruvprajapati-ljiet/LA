@echo off
REM Run server so you can open it from your mobile (same Wi-Fi or hotspot).
REM 1. Connect PC and phone to the SAME network
REM 2. Run this script (double-click or from terminal)
REM 3. On phone browser, open the URL shown below

echo.
echo ========================================
echo   LJIET Attendance - Mobile Access
echo ========================================
echo.

REM Allow phone Host header while DEBUG=True (local testing only)
set DEV_ALLOW_ALL_HOSTS=1

for /f "delims=" %%i in ('powershell -NoProfile -Command "(Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.IPAddress -notlike '127.*' } | Select-Object -First 1 -ExpandProperty IPAddress)" 2^>nul') do set "LOCAL_IP=%%i"

if "%LOCAL_IP%"=="" (
    echo Could not detect IP. Run: ipconfig ^| findstr IPv4
    echo Then open on phone: http://YOUR_PC_IP:8000
    echo.
) else (
    set CSRF_TRUSTED_ORIGINS=http://%LOCAL_IP%:8000
    echo On your PHONE browser open:
    echo.
    echo   http://%LOCAL_IP%:8000
    echo.
    echo PC and phone must be on the same Wi-Fi (not mobile data only).
    echo If the page does not load, allow Python/port 8000 in Windows Firewall.
    echo.
)

echo Starting server on all interfaces (0.0.0.0:8000)...
echo Press Ctrl+C to stop.
echo.
python manage.py runserver 0.0.0.0:8000
pause
