@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
    py "%~dp0run_all.py"
) else (
    where python >nul 2>nul
    if %errorlevel%==0 (
        python "%~dp0run_all.py"
    ) else (
        echo [ERROR] Python not found. Please install Python first.
        echo         https://www.python.org/downloads/
        echo.
        pause
        exit /b 1
    )
)

echo.
pause
