@echo off
REM ─────────────────────────────────────────────────────────────
REM Eval Viewer — One-Click Launcher for Windows
REM Double-click this file to start the app. No setup needed.
REM ─────────────────────────────────────────────────────────────

cd /d "%~dp0"

echo ============================================
echo   Eval Viewer — Starting up...
echo ============================================
echo.

REM --- 1. Check / install uv (fast Python package manager) ---
where uv >nul 2>nul
if %errorlevel% neq 0 (
    echo [1/3] Installing uv ^(Python package manager^)...
    powershell -ExecutionPolicy Bypass -Command "irm https://astral.sh/uv/install.ps1 | iex"

    REM Refresh PATH to pick up newly-installed uv
    set "PATH=%USERPROFILE%\.local\bin;%USERPROFILE%\.cargo\bin;%PATH%"
    where uv >nul 2>nul
    if %errorlevel% neq 0 (
        echo.
        echo ERROR: Could not install uv automatically.
        echo Please install it manually: https://docs.astral.sh/uv/getting-started/installation/
        echo.
        pause
        exit /b 1
    )
    echo   uv installed successfully.
) else (
    echo [1/3] uv is already installed.
)

REM --- 2. Install dependencies ---
echo [2/3] Installing Python dependencies ^(this may take a moment the first time^)...
uv pip install --system -r requirements.txt --quiet 2>nul || uv pip install -r requirements.txt --quiet 2>nul || uv run pip install -r requirements.txt --quiet 2>nul

REM --- 3. Launch the app ---
echo [3/3] Launching the Eval Viewer...
echo.
echo   The app will open in your browser automatically.
echo   If it doesn't, go to: http://localhost:8501
echo.
echo   To stop the app, close this window or press Ctrl+C.
echo ============================================
echo.

uv run streamlit run sxs_eval_viewer.py
pause
