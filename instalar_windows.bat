@echo off
echo Iniciando instalador de analitica...
setlocal EnableDelayedExpansion
cd /d "%~dp0"
if errorlevel 1 (
  echo ERROR: no se pudo abrir la carpeta del programa.
  pause
  exit /b 1
)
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
set "NEED_NEW_VENV=1"
if exist "%VENV_PY%" (
  "%VENV_PY%" -c "import sys,struct; sys.exit(0 if sys.version_info[:2] in ((3,11),(3,12)) and struct.calcsize('P') == 8 else 1)" >nul 2>&1
  if not errorlevel 1 (
    set "NEED_NEW_VENV="
    echo Usando el entorno virtual existente con Python 3.11 o 3.12.
  ) else (
    echo El entorno .venv usa otra version de Python y sera conservado como respaldo.
  )
)
if defined NEED_NEW_VENV (
  set "PY_CMD="
  echo Buscando Python 3.12 ya instalado...
  for /f "usebackq delims=" %%P in (`pymanager list --one --format=exe 3.12 2^>nul`) do (
    if not defined PY_CMD (
      "%%P" -c "import sys,struct; sys.exit(0 if sys.version_info[:2] == (3,12) and struct.calcsize('P') == 8 else 1)" >nul 2>&1
      if not errorlevel 1 set PY_CMD="%%P"
    )
  )
  if not defined PY_CMD (
    where pymanager >nul 2>&1
    if not errorlevel 1 (
      echo Verificando Python 3.12 directamente con pymanager...
      pymanager exec -V:3.12 -c "import sys,struct; print(sys.executable); sys.exit(0 if sys.version_info[:2] == (3,12) and struct.calcsize('P') == 8 else 1)"
      if not errorlevel 1 set "PY_CMD=pymanager exec -V:3.12"
    )
  )
  if not defined PY_CMD echo Probando el lanzador clasico...
  if not defined PY_CMD py -3.12 -c "import sys,struct; sys.exit(0 if struct.calcsize('P') == 8 else 1)" >nul 2>&1 && set "PY_CMD=py -3.12"
  if not defined PY_CMD py -3.11 -c "import sys,struct; sys.exit(0 if struct.calcsize('P') == 8 else 1)" >nul 2>&1 && set "PY_CMD=py -3.11"
  if not defined PY_CMD echo Probando el comando python...
  if not defined PY_CMD python -c "import sys,struct; sys.exit(0 if sys.version_info[:2] in ((3,11),(3,12)) and struct.calcsize('P') == 8 else 1)" >nul 2>&1 && set "PY_CMD=python"
  if not defined PY_CMD (
    where pymanager >nul 2>&1
    if not errorlevel 1 (
      echo Buscando o instalando Python 3.12 con Python install manager...
      pymanager install 3.12
      if not errorlevel 1 (
        echo Verificando Python despues de la instalacion...
        pymanager exec -V:3.12 -c "import sys,struct; print(sys.executable); sys.exit(0 if sys.version_info[:2] == (3,12) and struct.calcsize('P') == 8 else 1)"
        if not errorlevel 1 set "PY_CMD=pymanager exec -V:3.12"
      )
    )
  )
  if not defined PY_CMD (
    echo ERROR: no se encontro Python 3.11 o 3.12 de 64 bits.
    echo Prueba: pymanager list --one --format=exe 3.12
    echo Si pymanager funciona pero py no, el lanzador antiguo py.exe tiene prioridad.
    echo Instalalo desde https://www.python.org/downloads/windows/
    echo Despues cierra esta ventana y vuelve a ejecutar instalar_windows.bat.
    pause
    exit /b 1
  )
  echo Python detectado: !PY_CMD!
  if exist ".venv" (
    set "BACKUP=.venv_anterior"
    if exist "!BACKUP!" set "BACKUP=.venv_anterior_!RANDOM!"
    if exist "!BACKUP!" (
      echo ERROR: no se pudo elegir un nombre libre para respaldar .venv.
      pause
      exit /b 1
    )
    echo Guardando el entorno anterior en !BACKUP!...
    move ".venv" "!BACKUP!" >nul
    if errorlevel 1 (
      echo ERROR: no se pudo respaldar el entorno .venv.
      pause
      exit /b 1
    )
  )
  echo Creando entorno virtual...
  !PY_CMD! -m venv .venv
  if errorlevel 1 (
    echo ERROR: no se pudo crear el entorno virtual.
    if defined BACKUP echo El entorno anterior sigue en !BACKUP!.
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
echo Comprobando bibliotecas de Windows para PyTorch...
"%VENV_PY%" -c "import torch; print('PyTorch', torch.__version__, 'carga correctamente')"
if errorlevel 1 (
  echo.
  echo ERROR: PyTorch no pudo cargar una biblioteca de Windows.
  echo Si aparece WinError 126 o c10.dll, instala Microsoft Visual C++ Redistributable x64:
  echo https://aka.ms/vc14/vc_redist.x64.exe
  echo Despues vuelve a ejecutar este instalador. Las dependencias de Python ya instaladas se conservaran.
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

