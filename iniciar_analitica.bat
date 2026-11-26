@echo off
setlocal
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  echo No se encontro el entorno de Python. Ejecuta primero instalar_windows.bat
  pause
  exit /b 1
)
"%CD%\.venv\Scripts\python.exe" interfaz_windows.py
if errorlevel 1 echo Ocurrio un error al iniciar la analitica. La consola se cerrara.

