@echo off
rem Starts the single-user desktop app.
cd /d "%~dp0"
start "" pythonw -m drugtest_import desktop
