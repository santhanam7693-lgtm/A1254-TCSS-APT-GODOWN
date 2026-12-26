@echo off
rem Builds a single double-click program: dist\A1254_TCSS_Manager.exe
rem Needs Python 3.9+ from python.org (tick "Add Python to PATH" and keep tcl/tk selected).
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 ( set PY=py ) else ( set PY=python )
%PY% -m pip install --upgrade pip
%PY% -m pip install openpyxl pyinstaller
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed --name A1254_TCSS_Manager app.py
echo.
if exist dist\A1254_TCSS_Manager.exe (
  echo Done. Your program is: %~dp0dist\A1254_TCSS_Manager.exe
) else (
  echo Build failed - see the messages above.
)
pause
