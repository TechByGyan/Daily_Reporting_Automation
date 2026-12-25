@echo off
cd /d "%~dp0"
set PY=python
python -c "import sys" >nul 2>&1 || set PY=py -3
%PY% -c "import sys; sys.exit(sys.version_info < (3, 9))" >nul 2>&1
if errorlevel 1 (
  echo Python 3.9 or newer was not found. Install it from python.org and tick "Add python.exe to PATH".
  pause
  exit /b 1
)
%PY% -c "import openpyxl" >nul 2>&1 || %PY% -m pip install -r requirements.txt
%PY% daily_report.py %*
echo.
pause
