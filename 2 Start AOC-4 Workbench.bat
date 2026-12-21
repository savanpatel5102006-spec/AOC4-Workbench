@echo off
cd /d "%~dp0"
if not exist python_path.txt (
  echo Please double-click "1 Setup (run once)" first.
  pause
  exit /b 1
)
set /p PY=<python_path.txt
set "PYW=%PY:python.exe=pythonw.exe%"
if exist "%PYW%" (start "" "%PYW%" "%~dp0app\main.py") else (start "" "%PY%" "%~dp0app\main.py")
