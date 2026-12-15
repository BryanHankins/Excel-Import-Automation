@echo off
rem Starts the Form Import web app and opens it in your browser. Close this window to stop it.
cd /d "%~dp0"
python -m drugtest_import web --open
pause
