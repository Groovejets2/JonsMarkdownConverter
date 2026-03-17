@echo off
REM Jon's Markdown Converter - Stop Server
REM This script stops the running Flask server

echo Stopping Jon's Markdown Converter...
echo.

REM Kill the Python process listening on port 5050
for /f "tokens=5" %%a in ('netstat -aon ^| find "5050" ^| find "LISTENING"') do (
    taskkill /PID %%a /F
)

echo Server stopped.
pause
