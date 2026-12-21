@echo off
title AOC-4 Workbench - Setup
cd /d "%~dp0"
echo.
echo  AOC-4 Workbench - one-time setup
echo  This needs the internet and takes a few minutes. Keep this window open.
echo.
set "PY="
set "OWN=%LOCALAPPDATA%\AOC4_Python\python.exe"
rem 1) Python this app installed earlier, 2) Anaconda / Miniconda, 3) any Python on the PATH. Must be 3.11 - 3.13 and have tkinter.
for %%P in ("%OWN%" "%USERPROFILE%\anaconda3\python.exe" "%LOCALAPPDATA%\anaconda3\python.exe" "%ProgramData%\anaconda3\python.exe" "%LOCALAPPDATA%\Continuum\anaconda3\python.exe" "C:\anaconda3\python.exe" "%USERPROFILE%\miniconda3\python.exe" "%LOCALAPPDATA%\miniconda3\python.exe" "%ProgramData%\miniconda3\python.exe") do (
  if not defined PY if exist "%%~P" call :try "%%~P"
)
if not defined PY (
  for /f "delims=" %%P in ('where python 2^>nul') do if not defined PY call :try "%%P"
)
if not defined PY (
  echo  No suitable Python was found on this computer. That is fine.
  echo  Downloading and installing Python 3.12 for this user only. This is a one-time step of about 25 MB.
  echo  It does not change any other program. Keep this window open.
  echo.
  powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; $ProgressPreference='SilentlyContinue'; Invoke-WebRequest -UseBasicParsing 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe' -OutFile '%TEMP%\aoc4_python_setup.exe'"
  if not exist "%TEMP%\aoc4_python_setup.exe" (
    echo  PROBLEM: could not download Python. Check the internet connection and run this again.
    echo  Or install Python 3.12 by hand from https://www.python.org/downloads/ ^(tick "tcl/tk" and "Add to PATH"^) and run this again.
    pause
    exit /b 1
  )
  "%TEMP%\aoc4_python_setup.exe" /quiet InstallAllUsers=0 TargetDir="%LOCALAPPDATA%\AOC4_Python" Include_tcltk=1 Include_pip=1 Include_launcher=0 Include_test=0 PrependPath=0 Shortcuts=0 AssociateFiles=0
  del "%TEMP%\aoc4_python_setup.exe" >nul 2>nul
  if exist "%OWN%" call :try "%OWN%"
)
if not defined PY (
  echo.
  echo  PROBLEM: Python could not be installed automatically.
  echo  Please install Python 3.12 from https://www.python.org/downloads/ and run this again.
  echo  Take a photo of this window and send it to Claude if you need help.
  pause
  exit /b 1
)
echo  Found Python: %PY%
set "PATH=%PATH%;%PY%\..\Library\bin"
echo  Installing the reading and OCR components into this folder only...
if exist lib rmdir /s /q lib
"%PY%" -m pip install --disable-pip-version-check --only-binary=:all: --target "%~dp0lib" -r requirements.txt
if errorlevel 1 (
  echo.
  echo  PROBLEM: the download did not finish. Check the internet connection and run this again.
  echo  If it fails twice, take a photo of this window and send it to Claude.
  pause
  exit /b 1
)
"%PY%" -c "import sys; sys.path.insert(0, 'lib'); import tkinter, pymupdf, openpyxl, docx, onnxruntime, rapidocr, spellchecker"
if errorlevel 1 (
  echo.
  echo  PROBLEM: the components installed but did not start.
  echo  Take a photo of this window and send it to Claude.
  pause
  exit /b 1
)
> python_path.txt echo %PY%
echo.
echo  SETUP COMPLETE. From now on, double-click "2 Start AOC-4 Workbench".
echo.
pause
exit /b 0

:try
"%~1" -c "import sys, tkinter; sys.exit(0 if (3,11) <= sys.version_info[:2] <= (3,13) else 1)" >nul 2>nul
if not errorlevel 1 set "PY=%~1"
exit /b 0
