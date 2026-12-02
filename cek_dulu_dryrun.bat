@echo off
title Automation ALC System - Cek (Dry Run)
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
python automation_alc.py --dry-run %*
echo.
pause
