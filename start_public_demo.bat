@echo off
setlocal
cd /d "%~dp0"

echo This will publish your site to the Internet temporarily.
echo Anyone with the link can open the login page. Use only demo data.
echo.
if /I "%~1"=="/yes" goto confirmed
set /p "CONFIRM=Continue? (Y/N): "
if /I not "%CONFIRM%"=="Y" exit /b 0

:confirmed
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

set "FLASK_SECRET_KEY="
for /f "delims=" %%K in ('powershell -NoProfile -Command "[guid]::NewGuid().ToString() + [guid]::NewGuid().ToString()"') do set "FLASK_SECRET_KEY=%%K"
if not defined FLASK_SECRET_KEY (
    echo Could not generate a session secret.
    pause
    exit /b 1
)

powershell -NoProfile -Command "try { $response = Invoke-WebRequest -UseBasicParsing -Uri 'http://127.0.0.1:5000/' -TimeoutSec 2; exit 0 } catch { exit 1 }"
if not errorlevel 1 (
    echo A website is already running on port 5000.
    echo Close it first, then run this file so it can start the site with a fresh session key.
    pause
    exit /b 1
)

echo Starting the website in a minimized window...
powershell -NoProfile -Command "Start-Process -FilePath 'py' -ArgumentList 'app.py' -WorkingDirectory '%~dp0' -WindowStyle Minimized"
if errorlevel 1 (
    echo Could not start the website.
    pause
    exit /b 1
)
echo Waiting for the website to start...
powershell -NoProfile -Command "$ready = $false; for ($i = 0; $i -lt 30; $i++) { try { $response = Invoke-WebRequest -UseBasicParsing -Uri 'http://127.0.0.1:5000/' -TimeoutSec 2; if ($response.StatusCode -eq 200) { $ready = $true; break } } catch { Start-Sleep -Seconds 1 } }; if (-not $ready) { exit 1 }"
if errorlevel 1 (
    echo The website did not start. Check the minimized Python window.
    pause
    exit /b 1
)

set "CLOUDFLARED=%LOCALAPPDATA%\Programs\cloudflared\cloudflared.exe"
if not exist "%CLOUDFLARED%" (
    echo Downloading Cloudflare Tunnel...
    if /I "%PROCESSOR_ARCHITECTURE%"=="ARM64" (
        set "CLOUDFLARED_URL=https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-arm64.exe"
    ) else (
        set "CLOUDFLARED_URL=https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe"
    )
    powershell -NoProfile -Command "$ErrorActionPreference = 'Stop'; New-Item -ItemType Directory -Force -Path (Split-Path $env:CLOUDFLARED) | Out-Null; Invoke-WebRequest -UseBasicParsing -Uri $env:CLOUDFLARED_URL -OutFile $env:CLOUDFLARED"
    if errorlevel 1 (
        echo Could not download Cloudflare Tunnel. Check your Internet connection.
        pause
        exit /b 1
    )
)

echo.
echo Keep this window open. The public HTTPS link will appear below.
echo Close this window to stop public access. The website window can be closed separately.
echo.
"%CLOUDFLARED%" tunnel --url http://127.0.0.1:5000
pause
