@echo off
REM Jon's Markdown Converter - Setup Auto-Start
REM This script creates a startup shortcut for the web server

setlocal enabledelayedexpansion

REM Get the paths
set "SCRIPT_DIR=%~dp0"
set "STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
set "BATCH_FILE=%SCRIPT_DIR%start-server.bat"
set "SHORTCUT_PATH=%STARTUP_DIR%\Jon's Markdown Converter.lnk"

echo.
echo ========================================
echo Jon's Markdown Converter - Setup
echo ========================================
echo.
echo This will create a shortcut in your Windows Startup folder.
echo The server will automatically start when you log in.
echo.
echo Startup folder: %STARTUP_DIR%
echo Batch file: %BATCH_FILE%
echo.  
echo Server will be available at: http://localhost:5050
echo.

REM Create the shortcut using PowerShell
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$WshShell = New-Object -ComObject WScript.Shell; " ^
  "$Shortcut = $WshShell.CreateShortcut('%SHORTCUT_PATH%'); " ^
  "$Shortcut.TargetPath = '%BATCH_FILE%'; " ^
  "$Shortcut.WorkingDirectory = '%SCRIPT_DIR%'; " ^
  "$Shortcut.WindowStyle = 7; " ^
  "$Shortcut.Save()"

if %errorlevel% equ 0 (
    echo ✓ Shortcut created successfully!
    echo.
    echo The server will start automatically when Windows boots.
    echo You can access it at: http://localhost:5050
    echo.
    echo To stop the server, close the command window that appears.
    echo To remove from startup, delete the shortcut from:
    echo %STARTUP_DIR%
) else (
    echo ✗ Failed to create shortcut
    echo Please run this script as Administrator
)

echo.
pause
