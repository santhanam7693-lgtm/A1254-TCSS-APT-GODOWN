@echo off
rem Starts the app with Python (no .exe needed). Needs Python 3.9+ from python.org.
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 ( set PY=py ) else ( set PY=python )
%PY% -m pip install --quiet openpyxl
%PY% app.py
if errorlevel 1 pause
