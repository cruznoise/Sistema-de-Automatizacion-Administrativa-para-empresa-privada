@echo off
REM Script de inicio para Windows
REM Sistema de Rendiciones v2.0

title Sistema de Rendiciones v2.0

echo ========================================
echo   Sistema de Rendiciones v2.0
echo ========================================
echo.

REM Verificar que estamos en el directorio correcto
if not exist "app_gui_v2.py" (
    echo ERROR: No se encuentra app_gui_v2.py
    echo Asegurate de ejecutar este script desde la carpeta del proyecto
    echo.
    pause
    exit /b 1
)

REM Verificar Python
python --version >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Python no esta instalado
    echo Descarga Python 3.8 o superior de https://python.org
    echo.
    pause
    exit /b 1
)

echo Python detectado correctamente
echo.

REM Verificar si existe el entorno virtual
if not exist "venv" (
    echo Creando entorno virtual...
    python -m venv venv
    if %ERRORLEVEL% NEQ 0 (
        echo ERROR: No se pudo crear el entorno virtual
        pause
        exit /b 1
    )
    echo.
)

REM Activar entorno virtual
echo Activando entorno virtual...
call venv\Scripts\activate.bat
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: No se pudo activar el entorno virtual
    pause
    exit /b 1
)

REM Instalar/actualizar dependencias
echo Verificando dependencias...
pip install -q -r requirements_fixed.txt
if %ERRORLEVEL% NEQ 0 (
    echo ADVERTENCIA: Algunas dependencias no se instalaron correctamente
    echo Continuando de todas formas...
    echo.
)

REM Verificar LibreOffice (opcional)
where soffice >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    if not exist "C:\Program Files\LibreOffice\program\soffice.exe" (
        if not exist "C:\Program Files (x86)\LibreOffice\program\soffice.exe" (
            echo.
            echo NOTA: LibreOffice no esta instalado
            echo La exportacion a PDF sera limitada
            echo.
            echo Opciones:
            echo 1. Instalar LibreOffice: https://www.libreoffice.org/download
            echo 2. Usar Excel si ya lo tienes instalado
            echo 3. Continuar sin exportacion PDF
            echo.
        )
    )
)

REM Verificar instalacion
echo Verificando instalacion...
python verificar_instalacion.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Hay problemas con la instalacion
    pause
    exit /b 1
)

REM Ejecutar aplicación
echo.
echo Iniciando aplicacion...
echo.
python app_gui_v2.py

REM Capturar codigo de salida
set EXIT_CODE=%ERRORLEVEL%

REM Desactivar entorno virtual al salir
deactivate

if %EXIT_CODE% NEQ 0 (
    echo.
    echo La aplicacion se cerro con errores (codigo: %EXIT_CODE%)
    echo.
    echo Si el problema persiste:
    echo 1. Lee INICIO_RAPIDO.md
    echo 2. Ejecuta: python verificar_instalacion.py
    echo 3. Contacta al desarrollador
    echo.
    pause
)

