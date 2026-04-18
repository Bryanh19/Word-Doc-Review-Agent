@echo off
echo ============================================
echo   Document Review Agent - Setup
echo ============================================
echo.
echo This will install the required Python packages.
echo You only need to run this once.
echo.

:: Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python is not installed or not on your PATH.
    echo.
    echo Download Python from: https://www.python.org/downloads/
    echo IMPORTANT: Check "Add Python to PATH" during installation.
    echo.
    pause
    exit /b 1
)

echo Installing required packages...
echo.
pip install anthropic python-docx
echo.

if errorlevel 1 (
    echo.
    echo ERROR: Package installation failed.
    echo Try running this as Administrator.
    echo.
    pause
    exit /b 1
)

echo.
echo ============================================
echo   Setup complete!
echo ============================================
echo.
echo Next steps:
echo   1. Make sure the .env file has the API key
echo   2. Double-click "Review Document.bat" to launch the app
echo.
pause
