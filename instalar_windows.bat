@echo off
setlocal
cd /d "%~dp0"
title Instalacion Analitica de Camara
echo ==============================================
echo Instalacion de analitica de camara USB
echo ==============================================
echo.

set "PY_CMD="

py -3.11 -c "import sys" >nul 2>&1 && set "PY_CMD=py -3.11"
if not defined PY_CMD py -3.12 -c "import sys" >nul 2>&1 && set "PY_CMD=py -3.12"
if not defined PY_CMD py -3 -c "import sys" >nul 2>&1 && set "PY_CMD=py -3"
if not defined PY_CMD python -c "import sys" >nul 2>&1 && set "PY_CMD=python"

if not defined PY_CMD (
  echo No se encontro una instalacion ejecutable de Python 3.11 o 3.12.
  echo Instala Python 3.11 o 3.12 de 64 bits desde https://www.python.org/downloads/windows/
  echo Durante la instalacion marca: Add Python to PATH
  echo Despues cierra esta ventana y vuelve a ejecutar instalar_windows.bat.
  pause
  exit /b 1
)

echo Python detectado: %PY_CMD%
echo.

if not exist .venv\Scripts\python.exe (
  echo Creando entorno virtual...
  %PY_CMD% -m venv .venv
  if errorlevel 1 (
    echo ERROR: no se pudo crear el entorno virtual.
    pause
    exit /b 1
  )
)

echo Actualizando pip...
"%CD%\.venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 (
  echo ERROR al actualizar pip.
  pause
  exit /b 1
)
echo Instalando dependencias. Esta etapa puede tardar varios minutos...
"%CD%\.venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo ERROR al instalar las dependencias.
  pause
  exit /b 1
)
echo.
echo Instalacion terminada. Ejecuta iniciar_analitica.bat
pause

