@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo   Human-Gated GitHub Publish Helper
echo ============================================================
echo.

if not exist ".venv\Scripts\pytest.exe" (
    echo [ERROR] .venv not found. Run run.bat first to set up the environment.
    pause
    exit /b 1
)

echo [1/4] Running pytest suite...
".venv\Scripts\pytest.exe" -v
if errorlevel 1 (
    echo [ABORTED] Tests failed. Fix failing tests before pushing to GitHub.
    pause
    exit /b 1
)

where git >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Git is not installed or not on PATH. Install Git for Windows first.
    pause
    exit /b 1
)

echo.
echo [2/4] Current Git status:
git status
echo.

set /p CONFIRM="Proceed with git add, commit, and push to origin? (Y/N): "
if /I not "%CONFIRM%"=="Y" (
    echo [CANCELLED] Nothing was committed or pushed.
    pause
    exit /b 0
)

set /p COMMIT_MSG="Enter commit message [Update governed-retail-bi-agent]: "
if "%COMMIT_MSG%"=="" set COMMIT_MSG=Update governed-retail-bi-agent

echo.
echo [3/4] Staging and committing changes...
git add .
git commit -m "%COMMIT_MSG%"
if errorlevel 1 (
    echo [NOTE] Nothing new to commit or commit returned an error.
)

echo.
echo [4/4] Pushing to GitHub...
git push
pause
