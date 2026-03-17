@echo off
REM Jon's Local Markdown Converter - Startup Script

echo.
echo ================================================================
echo   Jon's Local Markdown Converter
echo ================================================================
echo.

REM Activate virtual environment (go up one level to parent .venv)
call ..\..\.venv\Scripts\activate.bat

echo Starting the web server...
echo.
echo ================================================================
echo   Open your browser and navigate to:
echo   
echo   http://localhost:5001
echo ================================================================
echo.

python JonsMarkitdownConverter.py

pause
