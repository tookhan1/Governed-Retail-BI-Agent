@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo   Governed Retail BI Agent - 1-Click Pipeline Runner
echo ============================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [Setup] Creating virtual environment at .venv...
    where py >nul 2>&1
    if %errorlevel%==0 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
    if errorlevel 1 (
        echo [ERROR] Could not find Python 3. Please install Python 3.11+ from python.org.
        pause
        exit /b 1
    )
    echo [Setup] Installing required packages from requirements.txt...
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERROR] Failed to install dependencies from requirements.txt.
        pause
        exit /b 1
    )
)

echo [Run] Starting 4-agent BI pipeline...
".venv\Scripts\python.exe" run_agentic_pipeline.py
if errorlevel 1 (
    echo.
    echo [STOPPED] The pipeline halted. Review the message above to fix the input data.
    pause
    exit /b 1
)

echo.
echo [SUCCESS] Deliverables are ready in the outputs\ folder!
echo   - outputs\qbr_presentation.pptx
echo   - outputs\qbr_workbook.xlsx
echo   - outputs\qbr_summary.md
echo.
start "" explorer "%~dp0outputs"
pause
