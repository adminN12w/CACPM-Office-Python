@echo off
SETLOCAL

REM Check if python is available in the system path
where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Error: Python is not installed or not in your PATH.
    pause
    exit /b
)

REM Check for the SPECIFIC Windows venv folder
REM Change ".venv" to ".venv-window" here
if not exist ".venv-window" (
    echo Creating Windows-specific virtual environment...
    python -m venv .venv-window
) else (
    echo Windows virtual environment already exists.
)

REM Activate using the CORRECT path
if exist ".venv-window\Scripts\activate.bat" (
    call ".venv-window\Scripts\activate.bat"
) else (
    echo Error: Activation script missing in .venv-window.
    pause
    exit /b
)

REM Upgrade core tools
echo Upgrading pip, setuptools, and wheel...
python -m pip install --upgrade pip setuptools wheel

REM Install required packages
if exist "requirements.txt" (
    echo Installing requirements...
    pip install --no-cache-dir -r requirements.txt
) else (
    echo Warning: requirements.txt not found. Skipping installation.
)

REM Run your app
if exist "app.py" (
    echo Starting the application...
    python app.py
) else (
    echo Error: app.py not found.
    pause
)

pause