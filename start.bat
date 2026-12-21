@echo off
setlocal
cd /d "%~dp0"
title ATS Resume Analyzer (Dev Server)

set "PORT=5000"
set "URL=http://127.0.0.1:%PORT%"

powershell -NoProfile -Command "try { $c = New-Object Net.Sockets.TcpClient('127.0.0.1', %PORT%); $c.Close(); exit 0 } catch { exit 1 }"
if %ERRORLEVEL%==0 (
    echo ATS Resume Analyzer is already running at %URL%
    start "" "%URL%"
    exit /b 0
)

if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else (
    set "PY=python"
)

set "FLASK_DEBUG=1"
echo Starting ATS Resume Analyzer with auto-reload at %URL% ...
echo Press Ctrl+C in this window to stop.
start "" /b powershell -NoProfile -Command "for ($i=0; $i -lt 30; $i++) { try { $r = Invoke-WebRequest -Uri '%URL%' -UseBasicParsing -TimeoutSec 1; Start-Process '%URL%'; exit 0 } catch { Start-Sleep -Milliseconds 300 } }"
"%PY%" app.py
