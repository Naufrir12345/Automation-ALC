@echo off
title Automation ALC System v1.1.0 - Mode NUC 24/7
cd /d "%~dp0"
echo Memeriksa library...
python -m pip install -q -r requirements.txt
python automation_alc.py --daemon %*
echo.
pause
