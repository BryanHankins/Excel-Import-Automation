@echo off
rem Makes a backup of your records. It does NOT include the recovery key - keep that separately.
cd /d "%~dp0"
python -m drugtest_import backup
pause
