@echo off
title Automation ALC System - Setup Login
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
python automation_alc.py --login
pause
