"""
Script de verificación de instalación
Verifica que todos los archivos necesarios existen
"""
from pathlib import Path
import sys

def verificar_instalacion():
    """Verifica que la instalación esté completa"""
    
    print("=" * 60)
    print("VERIFICACIÓN DE INSTALACIÓN - Sistema de Rendiciones v2.0")
    print("=" * 60)
    print()
    
    errores = []
    advertencias = []
    
    # Obtener directorio base
    BASE = Path(__file__).resolve().parent
    print(f"📁 Directorio base: {BASE}")
    print()
    
    # Archivos críticos
    archivos_criticos = [
        "app_gui_v2.py",
        "app/core/schema.py",
        "app/core/excel_engine.py",
        "app/core/utils.py",
        "app/core/config.py",
        "app/core/validation.py",
        "app/core/pdf_export.py",
        "app/core/drafts.py",
        "data/schemas/RENDICION.json",
        "assets/plantillas.xlsx",
        "requirements_fixed.txt"
    ]
    
    print("🔍 Verificando archivos críticos...")
    for archivo in archivos_criticos:
        ruta = BASE / archivo
        if ruta.exists():
            print(f"  ✅ {archivo}")
        else:
            print(f"  ❌ {archivo} - NO ENCONTRADO")
            errores.append(f"Falta archivo: {archivo}")
    print()
    
    # Directorios necesarios
    directorios = [
        "app",
        "app/core",
        "data",
        "data/schemas",
        "assets",
        "salidas"
    ]
    
    print("🔍 Verificando directorios...")
    for directorio in directorios:
        ruta = BASE / directorio
        if ruta.exists() and ruta.is_dir():
            print(f"  ✅ {directorio}/")
        else:
            print(f"  ⚠️  {directorio}/ - No existe, se creará al ejecutar")
            if directorio not in ["salidas", "data/borradores"]:
                advertencias.append(f"Falta directorio: {directorio}")
    print()
    
    # Verificar Python
    print("🐍 Verificando Python...")
    version = sys.version_info
    print(f"  📌 Versión: Python {version.major}.{version.minor}.{version.micro}")
    if version.major >= 3 and version.minor >= 8:
        print(f"  ✅ Versión compatible (3.8+)")
    else:
        print(f"  ❌ Se requiere Python 3.8 o superior")
        errores.append(f"Python {version.major}.{version.minor} es muy antiguo")
    print()
    
    # Verificar módulos
    print("📦 Verificando módulos de Python...")
    modulos = [
        ('tkinter', 'GUI'),
        ('openpyxl', 'Manipulación Excel'),
        ('PIL', 'Imágenes'),
        ('tkcalendar', 'Date Picker')
    ]
    
    for modulo, descripcion in modulos:
        try:
            __import__(modulo)
            print(f"  ✅ {modulo:15} - {descripcion}")
        except ImportError:
            print(f"  ❌ {modulo:15} - {descripcion} - NO INSTALADO")
            errores.append(f"Falta módulo: {modulo}")
    print()
    
    # Módulos opcionales
    print("📦 Verificando módulos opcionales...")
    opcionales = [
        ('xlwings', 'Exportación PDF (Excel)'),
        ('win32com', 'Exportación PDF (COM)')
    ]
    
    for modulo, descripcion in opcionales:
        try:
            __import__(modulo)
            print(f"  ✅ {modulo:15} - {descripcion}")
        except ImportError:
            print(f"  ⚠️  {modulo:15} - {descripcion} - No disponible")
    print()
    
    # Verificar LibreOffice
    print("📄 Verificando exportadores PDF...")
    
    import shutil
    import platform
    
    libreoffice_found = False
    excel_available = False
    
    if shutil.which("soffice") or shutil.which("libreoffice"):
        print(f"  ✅ LibreOffice encontrado")
        libreoffice_found = True
    elif platform.system() == "Windows":
        rutas = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
        ]
        for ruta in rutas:
            if Path(ruta).exists():
                print(f"  ✅ LibreOffice encontrado en {ruta}")
                libreoffice_found = True
                break
    
    if not libreoffice_found:
        print(f"  ⚠️  LibreOffice no encontrado")
        advertencias.append("LibreOffice no instalado - Exportación PDF limitada")
    
    try:
        import win32com.client
        print(f"  ✅ Excel COM disponible")
        excel_available = True
    except:
        pass
    
    if not libreoffice_found and not excel_available:
        print(f"  ⚠️  Sin métodos de exportación PDF disponibles")
        print(f"     Instala LibreOffice: https://www.libreoffice.org/download")
    print()
    
    # Resumen
    print("=" * 60)
    print("RESUMEN")
    print("=" * 60)
    
    if not errores and not advertencias:
        print("✅ ¡Instalación completa y correcta!")
        print()
        print("🚀 Puedes ejecutar la aplicación con:")
        print("   • Windows: run.bat")
        print("   • Linux/Mac: ./run.sh")
        print("   • Python: python app_gui_v2.py")
        return True
    
    if errores:
        print(f"❌ Se encontraron {len(errores)} error(es) crítico(s):")
        for error in errores:
            print(f"   • {error}")
        print()
        print("🔧 Solución:")
        print("   1. Verifica que extrajiste todos los archivos del ZIP")
        print("   2. Ejecuta: pip install -r requirements_fixed.txt")
        print("   3. Vuelve a ejecutar este script")
    
    if advertencias:
        print()
        print(f"⚠️  {len(advertencias)} advertencia(s):")
        for adv in advertencias:
            print(f"   • {adv}")
        print()
        print("💡 Estas son opcionales pero recomendadas")
    
    return len(errores) == 0

if __name__ == "__main__":
    exito = verificar_instalacion()
    print()
    input("Presiona ENTER para cerrar...")
    sys.exit(0 if exito else 1)
