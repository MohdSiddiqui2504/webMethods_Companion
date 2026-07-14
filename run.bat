@echo off
echo ============================================================
echo  wM AI Pipeline - Running
echo ============================================================
echo.

:: Check Python is available
py --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Please run setup.bat first.
    pause
    exit /b 1
)

:: Run the script
py src/wm_ai_pipeline.py

echo.
echo ============================================================
echo  Done. Press any key to close.
echo ============================================================
pause
