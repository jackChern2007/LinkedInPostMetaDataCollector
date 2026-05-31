@echo off
REM Double-click this file on Windows to launch the LinkedIn Post Data Compiler.
REM It installs the one dependency (openpyxl) the first time, then opens the app.

cd /d "%~dp0"

echo Checking dependencies...
python -m pip install --quiet --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
    echo.
    echo Could not install dependencies. Make sure Python is installed and on PATH:
    echo   https://www.python.org/downloads/  ^(tick "Add python.exe to PATH"^)
    echo.
    pause
    exit /b 1
)

python run.py
if errorlevel 1 (
    echo.
    echo The app exited with an error. See the message above.
    pause
)
