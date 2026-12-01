@echo off
rem One-time setup: installs the libraries dmtool needs into the installed Python (3.11 or newer).
cd /d "%~dp0"
py --version >nul 2>&1
if errorlevel 1 (
    echo Python was not found. Install Python 3.11 or newer from https://www.python.org/downloads/ and run this file again.
    pause
    exit /b 1
)
py --version
py -m pip install --disable-pip-version-check -r requirements.txt
if not exist objects mkdir objects
echo.
echo Setup finished. See README.md for the next steps.
pause
