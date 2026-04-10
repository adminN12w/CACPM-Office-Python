@echo off
SETLOCAL

REM Check if python is available in the system path
where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Error: Python is not installed or not in your PATH.
    pause
    exit /b
)

REM Check if the .venv folder already exists
if not exist ".venv" (
    echo Creating virtual environment using system default Python...
    python -m venv .venv
) else (
    echo Virtual environment already exists. Skipping creation...
)

REM Activate the virtual environment
if exist ".venv\Scripts\activate.bat" (
    call .venv\Scripts\activate.bat
) else (
    echo Error: Virtual environment found but activation script is missing.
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