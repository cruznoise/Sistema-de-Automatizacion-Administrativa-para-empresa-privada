#!/bin/bash
# Script de inicio para Linux/Mac
# Sistema de Rendiciones v2.0

echo "========================================"
echo "  Sistema de Rendiciones v2.0"
echo "========================================"
echo ""

# Verificar Python
if ! command -v python3 &> /dev/null; then
    echo "ERROR: Python 3 no está instalado"
    echo "Instala Python 3.8 o superior"
    exit 1
fi

# Verificar si existe el entorno virtual
if [ ! -d "venv" ]; then
    echo "Creando entorno virtual..."
    python3 -m venv venv
    echo ""
fi

# Activar entorno virtual
echo "Activando entorno virtual..."
source venv/bin/activate

# Instalar/actualizar dependencias
echo "Verificando dependencias..."
pip install -q -r requirements_fixed.txt

# Verificar LibreOffice (opcional pero recomendado)
if ! command -v soffice &> /dev/null && ! command -v libreoffice &> /dev/null; then
    echo ""
    echo "ADVERTENCIA: LibreOffice no está instalado"
    echo "Se recomienda instalarlo para exportar a PDF:"
    echo "  Ubuntu/Debian: sudo apt install libreoffice"
    echo "  macOS: brew install libreoffice"
    echo ""
    read -p "Presiona ENTER para continuar sin PDF o Ctrl+C para cancelar..."
fi

# Ejecutar aplicación
echo ""
echo "Iniciando aplicación..."
echo ""
python3 app_gui_v2.py

# Desactivar entorno virtual al salir
deactivate
