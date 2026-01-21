@echo off
REM Crear EXE con PyInstaller (Windows)
REM Primero: pip install pyinstaller
pyinstaller --noconfirm --onedir --name Rendiciones ^
  --add-data "assets\plantillas.xlsx;assets" ^
  --add-data "assets\firmas;assets\firmas" ^
  --add-data "data\schemas;data\schemas" ^
  --hidden-import openpyxl --hidden-import xlwings ^
  scripts\run_rendicion_gui.py
echo.
echo Hecho. Ejecutable en: dist\Rendiciones\Rendiciones.exe
