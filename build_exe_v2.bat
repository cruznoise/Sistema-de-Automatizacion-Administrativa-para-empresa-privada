@echo off
REM Script para construir ejecutable de Rendiciones v2.0
REM Requiere Python 3.8+ y las dependencias instaladas

echo ======================================
echo Construyendo Rendiciones v2.0
echo ======================================
echo.

REM Verificar que estamos en el directorio correcto
if not exist "app_gui_v2.py" (
    echo ERROR: No se encontro app_gui_v2.py
    echo Ejecuta este script desde la raiz del proyecto
    pause
    exit /b 1
)

REM Instalar/actualizar pyinstaller
echo Instalando PyInstaller...
pip install pyinstaller --upgrade
echo.

REM Limpiar builds anteriores
echo Limpiando builds anteriores...
if exist "build" rmdir /s /q build
if exist "dist" rmdir /s /q dist
if exist "rendiciones_v2.spec" del rendiciones_v2.spec
echo.

REM Construir ejecutable
echo Construyendo ejecutable...
echo Esto puede tardar varios minutos...
echo.

pyinstaller --name="Rendiciones" ^
    --onefile ^
    --windowed ^
    --add-data "assets;assets" ^
    --add-data "data;data" ^
    --hidden-import="tkinter" ^
    --hidden-import="tkcalendar" ^
    --hidden-import="PIL" ^
    --hidden-import="openpyxl" ^
    --hidden-import="babel.numbers" ^
    --collect-all="tkcalendar" ^
    --collect-all="babel" ^
    app_gui_v2.py

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo ERROR: Fallo la construccion
    pause
    exit /b 1
)

echo.
echo ======================================
echo BUILD EXITOSO
echo ======================================
echo.
echo El ejecutable esta en: dist\Rendiciones.exe
echo.
echo Para distribuir:
echo 1. Copia dist\Rendiciones.exe
echo 2. Incluye la carpeta assets\ (plantillas)
echo 3. Opcional: LibreOffice para exportar PDF
echo.

REM Abrir carpeta dist
start "" "dist"

pause
