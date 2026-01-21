"""
Script para aplicar correcciones al excel_engine.py
Ejecutar con: python aplicar_correcciones.py
"""
import re
from pathlib import Path

def aplicar_correcciones():
    """Aplica todas las correcciones necesarias al archivo"""
    
    excel_engine_path = Path("app/core/excel_engine.py")
    
    if not excel_engine_path.exists():
        print(f"ERROR: No se encuentra {excel_engine_path}")
        return False
    
    # Leer archivo
    with open(excel_engine_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    original_content = content
    
    # CORRECCIÓN 1: Mejorar manejo de fechas en encabezado
    print("Aplicando corrección 1: Manejo de fechas...")
    content = re.sub(
        r'if k == "fecha" and isinstance\(val, str\):.*?val = normalize_date\(val\)\s+ws\[spec\["xlsx"\]\] = val',
        '''if k in ("fecha", "periodo_del", "periodo_al") and isinstance(val, str):
            try:
                val = normalize_date(val)
            except:
                pass
        if "xlsx" in spec and val is not None:
            ws[spec["xlsx"]] = val''',
        content,
        flags=re.DOTALL
    )
    
    # CORRECCIÓN 2: Eliminar código duplicado de DEL/AL
    print("Aplicando corrección 2: Eliminar write_right_of_label para DEL/AL...")
    content = re.sub(
        r'# — Periodo \(DEL / AL\) —.*?write_right_of_label\(ws, "AL",  format_dd_mon_yy\(al_raw\)\)',
        '# Fechas DEL/AL ahora se escriben via schema en Y5 y AJ5',
        content,
        flags=re.DOTALL
    )
    
    # CORRECCIÓN 3: Simplificar write_total_value
    print("Aplicando corrección 3: Simplificar write_total_value...")
    pattern = r'def write_total_value\(ws, total_row.*?\n    write_value_respecting_merge\(ws, total_row, target_col, value\)'
    replacement = '''def write_total_value(ws, total_row: int, label_col_letter: str, preferred_value_col_letter: str, value):
    """Escribe el valor total directamente en la columna especificada"""
    val_col = column_index_from_string(preferred_value_col_letter)
    write_value_respecting_merge(ws, total_row, val_col, value)'''
    
    content = re.sub(pattern, replacement, content, flags=re.DOTALL)
    
    # CORRECCIÓN 4: Actualizar insert_signature
    print("Aplicando corrección 4: Mejorar insert_signature...")
    pattern = r'def insert_signature\(ws, label_row: int, png_path: Path, max_height_px: int = 90\):.*?ws\.add_image\(img, f"A\{target_row\}"\)'
    replacement = '''def insert_signature(ws, label_row: int, png_path: Path, max_height_px: int = 60, offset_rows: int = 3):
    """Inserta firma PNG con offset configurable desde la etiqueta"""
    if not png_path or not Path(png_path).exists():
        return
    target_row = max(1, label_row - offset_rows)
    img = XLImage(str(png_path))
    img.height = max_height_px
    ws.add_image(img, f"A{target_row}")'''
    
    content = re.sub(pattern, replacement, content, flags=re.DOTALL)
    
    # CORRECCIÓN 5: Actualizar llamada a insert_signature
    print("Aplicando corrección 5: Actualizar llamada a insert_signature...")
    pattern = r'if firma_hit and firma_png:\s+insert_signature\(ws, firma_hit\[0\], Path\(firma_png\), max_height_px=schema\["firma"\]\["max_height_px"\]\)'
    replacement = '''if firma_hit and firma_png:
        offset = schema["firma"].get("offset_rows_above", 3)
        insert_signature(
            ws,
            firma_hit[0],
            Path(firma_png),
            max_height_px=schema["firma"]["max_height_px"],
            offset_rows=offset
        )'''
    
    content = re.sub(pattern, replacement, content, flags=re.DOTALL)
    
    # Verificar si se hicieron cambios
    if content == original_content:
        print("\n⚠️  ADVERTENCIA: No se aplicaron cambios")
        print("Esto puede significar que:")
        print("  1. El archivo ya está corregido")
        print("  2. Los patrones de búsqueda no coinciden")
        return False
    
    # Guardar archivo corregido
    backup_path = excel_engine_path.parent / "excel_engine_antes_correccion.py"
    with open(backup_path, 'w', encoding='utf-8') as f:
        f.write(original_content)
    print(f"\n📦 Backup guardado en: {backup_path}")
    
    with open(excel_engine_path, 'w', encoding='utf-8') as f:
        f.write(content)
    
    print(f"\n✅ Correcciones aplicadas exitosamente!")
    print(f"📝 Archivo actualizado: {excel_engine_path}")
    print("\nCambios aplicados:")
    print("  ✓ Manejo mejorado de fechas (periodo_del, periodo_al)")
    print("  ✓ Eliminado código duplicado de DEL/AL")
    print("  ✓ Corregido write_total_value (no desplaza columna)")
    print("  ✓ Mejorado insert_signature (offset configurable)")
    print("  ✓ Actualizada llamada a insert_signature")
    
    return True

if __name__ == "__main__":
    print("=" * 60)
    print("APLICANDO CORRECCIONES A excel_engine.py")
    print("=" * 60)
    print()
    
    exito = aplicar_correcciones()
    
    if exito:
        print("\n" + "=" * 60)
        print("LISTO - Prueba la aplicación ahora")
        print("=" * 60)
        print("\nSi algo falla, restaura desde:")
        print("  app/core/excel_engine_antes_correccion.py")
    else:
        print("\nVerifica el archivo manualmente")
    
    input("\nPresiona ENTER para continuar...")
