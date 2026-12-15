@echo off
rem Deskmate - start the local work page (closes when you close this window)
cd /d "%~dp0"
title Deskmate
where py >/dev/null 2>/dev/null
if %errorlevel%==0 (
  py -3.15 app.py
) else (
  python app.py
)
pause
