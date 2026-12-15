@echo off
rem First-time setup for Form Import. Double-click this file.
cd /d "%~dp0"
python --version >nul 2>nul
if errorlevel 1 (
  echo Python isn't installed. Get it from https://www.python.org/downloads/
  echo and tick "Add python.exe to PATH" during installation, then run this again.
  pause
  exit /b 1
)
echo Installing the libraries Form Import needs...
python -m pip install --upgrade --quiet -r requirements.txt
if errorlevel 1 (
  echo.
  echo Installing the libraries failed - see the messages above.
  pause
  exit /b 1
)
python -m drugtest_import setup
pause
