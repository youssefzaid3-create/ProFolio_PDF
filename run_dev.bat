@echo off
cd /d "%~dp0"
set PY=
py -3.12 --version >nul 2>&1 && set PY=py -3.12
if not defined PY py -3 --version >nul 2>&1 && set PY=py -3
if not defined PY python --version >nul 2>&1 && set PY=python
if not defined PY (
  echo Python was not found.
  echo Install Python 3.12 from https://www.python.org/downloads/release/python-3120/
  echo and tick "Add python.exe to PATH" in the installer, then run this file again.
  pause
  exit /b 1
)
echo Running file: %~dp0profolio.py
%PY% --version
%PY% -m pip install --upgrade pip
%PY% -m pip install PySide6 PyMuPDF
if errorlevel 1 (
  echo.
  echo Package install failed - see the message above.
  pause
  exit /b 1
)
%PY% profolio.py %*
echo.
echo Program closed. If it failed, the error is above and in %LOCALAPPDATA%\ProFolio\error.log
pause
