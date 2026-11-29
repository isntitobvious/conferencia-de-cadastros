@echo off
cd /d "%~dp0"
if not exist app.py (
  echo Falta o arquivo app.py. O antivirus pode ter posto em quarentena: restaure de la, ou baixe o programa de novo.
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" call "%~dp0instalar.bat" /seguir
if not exist ".venv\Scripts\python.exe" exit /b 1
".venv\Scripts\python.exe" app.py %*
if errorlevel 1 pause
