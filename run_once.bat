@echo off
title Automation ALC System v1.1.0 - Run Sekali
cd /d "%~dp0"
echo Memeriksa library...
python -m pip install -q -r requirements.txt
python automation_alc.py --once %*
echo.
pause
