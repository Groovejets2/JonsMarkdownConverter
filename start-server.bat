@echo off
REM Jon's Markdown Converter - Auto-start Server
REM This script runs the Flask web server in the background

cd /d "%~dp0"

REM Check if server is already running on port 5050
netstat -aon | find "5050" | find "LISTENING" > nul
if %errorlevel% equ 0 (
    echo.
    echo ========================================
    echo Jon's Markdown Converter
    echo ========================================
    echo.
    echo ✓ Server is already running!
    echo You can access it at: http://localhost:5050
    echo.
    echo To stop the server, run: stop-server.bat
    echo.
    pause
    exit /b 0
)

REM Get the parent directory (workspace root)
cd ..

REM Activate venv and start the server
echo Starting Jon's Markdown Converter...
call .venv\Scripts\activate.bat
python JonsMarkitdownConverter\JonsMarkitdownConverter.py

REM If the script exits, pause to show any error messages
pause
