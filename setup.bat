@echo off
echo ============================================================
echo  ZIP Reader - Setup
echo ============================================================
echo.

:: Check Python is available
py --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python from https://python.org
    pause
    exit /b 1
)

echo [OK] Python found:
py --version
echo.

:: Install dependencies
echo Installing dependencies from requirements.txt ...
py -m pip install -r requirements.txt

echo.
echo ============================================================
echo  Setup complete!
echo.
echo  Next steps:
echo  1. Open config.ini and set your API key + folder paths
echo  2. Double-click run.bat to process your .zip files
echo ============================================================
echo.
pause
