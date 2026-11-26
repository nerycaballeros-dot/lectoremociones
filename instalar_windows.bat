@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"
title Instalacion Analitica de Camara
echo ==============================================
echo Instalacion de analitica de camara USB
echo ==============================================
echo.

for %%F in ("yolo11n.pt" "face_detection_yunet_2023mar.onnx" "age_googlenet.onnx") do (
  if not exist "%%~F" (
    echo ERROR: falta el modelo %%~F en esta carpeta.
    pause
    exit /b 1
  )
)

set "VENV_PY=%CD%\.venv\Scripts\python.exe"
if exist "%VENV_PY%" (
  "%VENV_PY%" -c "import sys,struct; sys.exit(0 if sys.version_info >= (3,11) and struct.calcsize('P') == 8 else 1)" >nul 2>&1
  if errorlevel 1 (
    echo ERROR: el entorno .venv no funciona o no es Python 3.11+ de 64 bits.
    echo Cambia el nombre de .venv y vuelve a ejecutar este instalador.
    pause
    exit /b 1
  )
  echo Usando el entorno virtual existente.
) else (
  set "PY_CMD="
  py -3.11 -c "import struct; raise SystemExit(struct.calcsize('P') != 8)" >nul 2>&1 && set "PY_CMD=py -3.11"
  if not defined PY_CMD py -3.12 -c "import struct; raise SystemExit(struct.calcsize('P') != 8)" >nul 2>&1 && set "PY_CMD=py -3.12"
  if not defined PY_CMD python -c "import sys,struct; raise SystemExit(sys.version_info[:2] not in ((3,11),(3,12)) or struct.calcsize('P') != 8)" >nul 2>&1 && set "PY_CMD=python"
  if not defined PY_CMD (
    echo ERROR: no se encontro Python 3.11 o 3.12 de 64 bits.
    echo Instalalo desde https://www.python.org/downloads/windows/
    echo Despues cierra esta ventana y vuelve a ejecutar instalar_windows.bat.
    pause
    exit /b 1
  )
  echo Python detectado: !PY_CMD!
  echo Creando entorno virtual...
  !PY_CMD! -m venv .venv
  if errorlevel 1 (
    echo ERROR: no se pudo crear el entorno virtual.
    pause
    exit /b 1
  )
)

"%VENV_PY%" -m pip --version >nul 2>&1
if errorlevel 1 "%VENV_PY%" -m ensurepip --upgrade
if errorlevel 1 (
  echo ERROR: pip no esta disponible en el entorno virtual.
  pause
  exit /b 1
)
echo Instalando dependencias. Esta etapa puede tardar varios minutos...
"%VENV_PY%" -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
  echo ERROR al instalar las dependencias.
  pause
  exit /b 1
)
"%VENV_PY%" -m pip check
if errorlevel 1 (
  echo ERROR: hay dependencias incompatibles en el entorno virtual.
  pause
  exit /b 1
)
echo Comprobando que los modelos y modulos abren...
"%VENV_PY%" -c "import analitica_camara as a; import cv2,lap,openpyxl; a.YOLO(a.MODEL_NAME); cv2.dnn.readNetFromONNX(a.AGE_GROUP_MODEL); cv2.FaceDetectorYN_create(a.FACE_MODEL,'',(320,320))"
if errorlevel 1 (
  echo ERROR: la comprobacion de modelos o modulos fallo.
  pause
  exit /b 1
)
echo.
echo Instalacion terminada. Ejecuta iniciar_analitica.bat
pause
exit /b 0

