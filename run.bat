@echo off
setlocal

cd /d "%~dp0"

set "VENV_DIR=%~dp0.venv"
set "HOST=127.0.0.1"
set "PORT=8765"
set "URL=http://%HOST%:%PORT%"

if not exist "%VENV_DIR%\Scripts\python.exe" (
    echo [TumorBoard Mate] Creating local Python virtual environment...
    python -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo [TumorBoard Mate] Error: Python 3 is required. Please install Python 3 and try again.
        pause
        exit /b 1
    )
)

echo [TumorBoard Mate] Ensuring dependencies are installed...
"%VENV_DIR%\Scripts\pip.exe" install --quiet --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
    echo [TumorBoard Mate] Error: Failed to install dependencies.
    pause
    exit /b 1
)

echo [TumorBoard Mate] Starting 100%% offline local server at %URL%
echo [TumorBoard Mate] Press Ctrl+C to stop.

start "" "%URL%"
"%VENV_DIR%\Scripts\uvicorn.exe" app.main:app --host %HOST% --port %PORT%

endlocal
