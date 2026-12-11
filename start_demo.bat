@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if errorlevel 1 (
    echo Python launcher "py" is not installed. Install Python 3 and try again.
    pause
    exit /b 1
)

echo Checking and installing required packages...
py -m pip install -r requirements.txt
if errorlevel 1 (
    echo Could not install project requirements.
    pause
    exit /b 1
)

echo.
echo Open one of these addresses on another device connected to the same Wi-Fi:
powershell -NoProfile -Command "$addresses = Get-NetIPConfiguration | Where-Object { $_.IPv4DefaultGateway -and $_.IPv4Address } | ForEach-Object { $_.IPv4Address.IPAddress } | Where-Object { $_ -match '^(10\.|192\.168\.|172\.(1[6-9]|2[0-9]|3[01])\.)' }; if (-not $addresses) { $addresses = Get-NetIPAddress -AddressFamily IPv4 -AddressState Preferred | Where-Object { $_.IPAddress -match '^(10\.|192\.168\.|172\.(1[6-9]|2[0-9]|3[01])\.)' } | Select-Object -ExpandProperty IPAddress }; if ($addresses) { $addresses | ForEach-Object { Write-Host ('  http://' + $_ + ':5000') } } else { Write-Host '  Could not detect a local IP address. Run ipconfig to find it.' }"
echo.
echo Keep this window open while demonstrating the site. Press Ctrl+C to stop it.
echo.
py app.py
pause
