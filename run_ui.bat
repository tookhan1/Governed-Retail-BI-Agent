@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo   Retail QBR Builder
echo ============================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [Setup] Creating virtual environment at .venv...
    py -3 -m venv .venv 2>nul || python -m venv .venv
)
if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Could not find Python 3. Please install Python 3.11+ from python.org.
    pause
    exit /b 1
)
if not exist ".venv\Scripts\streamlit.exe" (
    echo [Setup] Installing required packages. This can take a few minutes...
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
)
if not exist ".venv\Scripts\streamlit.exe" (
    echo [ERROR] Failed to install dependencies from requirements.txt.
    pause
    exit /b 1
)

echo The app will open in your browser. Keep this window open while you use it.
echo To stop the app, close this window.
echo.
".venv\Scripts\python.exe" -m streamlit run app.py
if errorlevel 1 pause
