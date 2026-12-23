@echo off
setlocal
cd /d "%~dp0"

set "APP=%~dp0build\dist\Synora\Synora.exe"
if exist "%APP%" (
  start "" "%APP%"
  exit /b 0
)

if defined PYTHON_EXE set "PYTHON=%PYTHON_EXE%"
if not defined PYTHON if defined VIRTUAL_ENV if exist "%VIRTUAL_ENV%\Scripts\python.exe" (
  set "PYTHON=%VIRTUAL_ENV%\Scripts\python.exe"
)
if not defined PYTHON if exist "C:\SynoraEnv\Scripts\python.exe" (
  set "PYTHON=C:\SynoraEnv\Scripts\python.exe"
)
if not defined PYTHON if exist "%~dp0.venv\Scripts\python.exe" (
  set "PYTHON=%~dp0.venv\Scripts\python.exe"
)
if not defined PYTHON set "PYTHON=python"

set "QT_QPA_PLATFORM=windows"
"%PYTHON%" "%~dp0main.py"
exit /b %errorlevel%
