@echo off
setlocal
cd /d "%~dp0"
title ATS Resume Analyzer Tests

if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else (
    set "PY=python"
)

"%PY%" -m pytest -v
set "CODE=%ERRORLEVEL%"
echo.
if %CODE%==0 (
    echo All tests passed.
) else (
    echo Tests failed with exit code %CODE%.
)
if "%1" neq "--no-pause" pause
exit /b %CODE%
