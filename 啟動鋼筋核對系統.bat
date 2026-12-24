@echo off
setlocal
cd /d "%~dp0"
if errorlevel 1 (
    echo [ERROR] Cannot enter folder.
    pause
    exit /b 1
)
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
python -u server.py %*
if errorlevel 1 (
    echo.
    echo [ERROR] Server exited unexpectedly.
    pause
)
endlocal
