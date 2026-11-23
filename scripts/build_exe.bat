@echo off
setlocal
cd /d "%~dp0.."
echo Building IPHC_Slide_Generator.exe ...
echo.
set PY=
py -3 --version >nul 2>nul && set PY=py -3
if not defined PY python --version >nul 2>nul && set PY=python
if not defined PY (
  echo ERROR: Python was not found. Install it from python.org and tick "Add python.exe to PATH".
  goto :fail
)
%PY% -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
  echo ERROR: could not install the tools. Check your internet connection.
  goto :fail
)
%PY% -m PyInstaller --noconfirm --clean --onefile --console --name IPHC_Slide_Generator --collect-data pptx src\iphc_slide_generator.py
if errorlevel 1 (
  echo ERROR: the build failed. Read the error lines above.
  goto :fail
)
if not exist "dist\IPHC_Slide_Generator.exe" (
  echo ERROR: dist\IPHC_Slide_Generator.exe was not created.
  goto :fail
)
copy /y "src\corrections.txt" "dist\" >nul
echo.
echo SUCCESS. Open the "dist" folder and put your template .pptx in it, next to the .exe.
echo (kjv_bible.json is downloaded automatically the first time it runs.)
echo Then drag each Sunday's PDF onto IPHC_Slide_Generator.exe.
explorer "%CD%\dist"
pause
exit /b 0

:fail
echo.
echo ---- The build did NOT finish. Read the message above. ----
pause
exit /b 1
