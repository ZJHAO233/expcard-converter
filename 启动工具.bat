@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONUNBUFFERED=1"
echo ExpCard Converter - starting...
if exist "%~dp0python-runtime\python.exe" (
    "%~dp0python-runtime\python.exe" -X utf8 -u "%~dp0app.py"
) else if exist "%~dp0python.exe" (
    "%~dp0python.exe" -X utf8 -u "%~dp0app.py"
) else (
    python -X utf8 -u "%~dp0app.py"
)
set "RESULT=%ERRORLEVEL%"
echo.
echo ExpCard stopped. Exit code: %RESULT%
pause
exit /b %RESULT%
