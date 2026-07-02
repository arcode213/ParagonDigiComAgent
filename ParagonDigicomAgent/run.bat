@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo   ParagonDigicom Email Sending Agent
echo ============================================================

REM --- Create this project's own virtual environment on first run ---
if not exist ".venv\Scripts\python.exe" (
    echo First run: creating a local virtual environment ^(.venv^)...
    python -m venv .venv
    if errorlevel 1 (
        echo.
        echo ERROR: Could not create the virtual environment.
        echo Make sure Python 3.10+ is installed and on your PATH ^(python --version^).
        pause
        exit /b 1
    )
    echo Installing dependencies...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
)

echo.
echo Open http://127.0.0.1:5000 in your browser.
echo (Close this window to stop the app.)
echo.
".venv\Scripts\python.exe" app.py
pause
