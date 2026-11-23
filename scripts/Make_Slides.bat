@echo off
setlocal
cd /d "%~dp0"
if "%~1"=="" (
  echo Drag the order-of-service PDF onto this file.
  pause
  exit /b 1
)

set PY=
py -3 --version >nul 2>nul && set PY=py -3
if not defined PY python --version >nul 2>nul && set PY=python
if not defined PY (
  echo Python was not found. Install it from python.org and tick "Add python.exe to PATH".
  pause
  exit /b 1
)

%PY% -c "import pypdf, pptx" >nul 2>nul
if errorlevel 1 (
  echo Installing the tools ^(one time, needs internet^)...
  %PY% -m pip install -r "%~dp0..\requirements.txt"
)

%PY% "%~dp0..\src\iphc_slide_generator.py" "%~1"
if errorlevel 1 pause
