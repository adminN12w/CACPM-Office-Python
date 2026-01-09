@echo off
REM Check if the .venv folder already exists
if not exist ".venv" (
    echo Creating virtual environment...
    py -3.11 -m venv .venv
) else (
    echo Virtual environment already exists. Skipping creation...
)

REM Activate the virtual environment
call .venv\Scripts\activate.bat

REM Upgrade core tools
echo Upgrading pip, setuptools, and wheel...
python -m pip install --upgrade pip setuptools wheel

REM Install required packages
echo Installing requirements...
pip install --no-cache-dir -r requirements.txt

REM Run your app
echo Starting the application...
python app.py