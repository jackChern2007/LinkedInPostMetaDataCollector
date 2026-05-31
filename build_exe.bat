@echo off
REM Build a standalone Windows .exe (no Python needed to run the result).
REM Run this once on a Windows machine that has Python installed.
REM The finished program lands in  dist\LinkedInPostCompiler.exe

cd /d "%~dp0"

echo Installing build tools...
python -m pip install --quiet --disable-pip-version-check pyinstaller openpyxl
if errorlevel 1 ( echo Failed to install PyInstaller. & pause & exit /b 1 )

echo Building executable...
python -m PyInstaller --noconfirm --onefile --windowed ^
    --name LinkedInPostCompiler ^
    run.py

echo.
echo Done. Find your program at:  dist\LinkedInPostCompiler.exe
pause
