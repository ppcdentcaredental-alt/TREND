@echo off
title Trend Analysis Server
cd /d "%~dp0"
echo Starting Trend Analysis Server on http://127.0.0.1:5007...
python app.py
pause
