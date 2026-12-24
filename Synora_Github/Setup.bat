@echo off
setlocal
cd /d "%~dp0"

if defined PYTHON_EXE goto python_ready
if defined VIRTUAL_ENV if exist "%VIRTUAL_ENV%\Scripts\python.exe" (
  set "PYTHON_EXE=%VIRTUAL_ENV%\Scripts\python.exe"
)
if not defined PYTHON_EXE if exist "%~dp0.venv\Scripts\python.exe" (
  set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
)
if not defined PYTHON_EXE (
  python -m venv "%~dp0.venv"
  if errorlevel 1 exit /b 1
  set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
)

:python_ready
"%PYTHON_EXE%" -m pip install -r requirements.txt
if errorlevel 1 exit /b 1

if exist "build\work\Synora" rmdir /s /q "build\work\Synora"
if exist "build\dist\Synora" rmdir /s /q "build\dist\Synora"

"%PYTHON_EXE%" -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --noconsole ^
  --onedir ^
  --name Synora ^
  --icon "%~dp0assets\synora_icon.ico" ^
  --distpath build\dist ^
  --workpath build\work ^
  --specpath build ^
  --add-data "%~dp0frontend_gnome;frontend_gnome" ^
  --add-data "%~dp0assets;assets" ^
  --collect-all curl_cffi ^
  --collect-all ddgs ^
  --hidden-import openpyxl ^
  main.py

if errorlevel 1 exit /b 1
if not exist "%~dp0build\dist\Synora\Synora.exe" exit /b 1
echo.
echo Portable application created in build\dist\Synora\
del /q "build\dist\Synora\_internal\PySide6\resources\*.debug.pak" >nul 2>nul
del /q "build\dist\Synora\_internal\PySide6\resources\v8_context_snapshot.debug.bin" >nul 2>nul
echo Debug QtWebEngine resources removed.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0create_desktop_shortcut.ps1" ^
  -AppPath "%~dp0build\dist\Synora\Synora.exe" ^
  -IconPath "%~dp0assets\synora_icon.ico"
if errorlevel 1 exit /b 1
powershell -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0installation_complete.ps1" ^
  -AppPath "%~dp0build\dist\Synora\Synora.exe" ^
  -IconPath "%~dp0assets\synora_icon.ico"
if errorlevel 1 exit /b 1
