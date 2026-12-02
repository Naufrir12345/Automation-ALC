@echo off
title Automation ALC System v1.0.6
cd /d "%~dp0"
echo Memeriksa library...
python -m pip install -q -r requirements.txt
python automation_alc.py %*
echo.
pause
