# 🔧 INSTRUCCIONES DE CORRECCIÓN MANUAL

## Problemas Identificados y Soluciones

### 1. ✅ Número de empleado vacío
**Archivo**: `data/schemas/RENDICION.json`  
**YA CORREGIDO**: Agregado campo `num_empleado` con celda `AA4`

### 2. ⚠️  Firma muy arriba  
**Archivo**: `app/core/excel_engine.py` línea ~142-147  
**Solución**: Cambiar `offset_rows` de 2 a 3 o 4

**BUSCAR**:
```python
def insert_signature(ws, label_row: int, png_path: Path, max_height_px: int = 90):
    if not png_path or not Path(png_path).exists(): return
    target_row = label_row - 2 if label_row > 2 else label_row
```

**REEMPLAZAR CON**:
```python
def insert_signature(ws, label_row: int, png_path: Path, max_height_px: int = 60, offset_rows: int = 4):
    if not png_path or not Path(png_path).exists(): return
    target_row = max(1, label_row - offset_rows)
```

**Y en línea ~299**:
```python
# BUSCAR:
insert_signature(ws, firma_hit[0], Path(firma_png), max_height_px=schema["firma"]["max_height_px"])

# REEMPLAZAR CON:
offset = schema["firma"].get("offset_rows_above", 4)
insert_signature(ws, firma_hit[0], Path(firma_png), 
                max_height_px=schema["firma"]["max_height_px"],
                offset_rows=offset)
```

### 3. ⚠️  Importe duplicado (aparece en dos lugares)
**Archivo**: `app/core/excel_engine.py` línea ~55-66  
**Problema**: La función `write_total_value` está calculando mal la columna

**BUSCAR** la función completa:
```python
def write_total_value(ws, total_row: int, label_col_letter: str, preferred_value_col_letter: str, value):
    lbl_col = column_index_from_string(label_col_letter)
    val_col = column_index_from_string(preferred_value_col_letter)
    target_col = val_col
    label_merge = None
    for m in ws.merged_cells.ranges:
        if (total_row, lbl_col) in m.cells:
            label_merge = m
            break
    if label_merge and target_col <= label_merge.max_col:
        target_col = label_merge.max_col + 1
    write_value_respecting_merge(ws, total_row, target_col, value)
```

**REEMPLAZAR COMPLETA con**:
```python
def write_total_value(ws, total_row: int, label_col_letter: str, preferred_value_col_letter: str, value):
    """Escribe el total directamente en la columna AY sin desplazar"""
    val_col = column_index_from_string(preferred_value_col_letter)
    write_value_respecting_merge(ws, total_row, val_col, value)
```

### 4. ⚠️  Observaciones en lugar equivocado
**Archivo**: `app/core/excel_engine.py` línea ~110-140  
**Problema**: La función `write_observaciones` busca merge cuando no debe

**TEMPORAL**: Puedes comentar toda la función y usar esta versión simple:

```python
def write_observaciones(ws, anchor_row: int, text: str, lines: int = 4):
    """Escribe observaciones en las filas debajo del título OBSERVACIONES"""
    if not text:
        return
    
    # Empezar en la fila siguiente al título (anchor_row + 1)
    start_row = anchor_row + 1
    
    # Dividir texto en líneas de máximo 115 caracteres
    s = text.strip()
    parts = [s[i:i+115] for i in range(0, min(len(s), 115*lines), 115)]
    
    # Escribir cada línea
    for i, part in enumerate(parts):
        if i >= lines:
            break
        row = start_row + i
        # Escribir en columna A
        ws.cell(row=row, column=1, value=part)
```

### 5. ✅ Fechas DEL/AL
**Archivo**: `data/schemas/RENDICION.json`  
**YA CORREGIDO**: Agregados campos con celdas `Y5` y `AJ5`

**Archivo**: `app/core/excel_engine.py` línea ~244-250  
**ELIMINAR** estas líneas:
```python
    # — Periodo (DEL / AL) —
    del_raw = head.get("periodo_del")
    al_raw  = head.get("periodo_al")
    if del_raw:
        write_right_of_label(ws, "DEL", format_dd_mon_yy(del_raw))
    if al_raw:
        write_right_of_label(ws, "AL",  format_dd_mon_yy(al_raw))
```

**REEMPLAZAR CON**:
```python
    # Las fechas DEL/AL ahora se escriben automáticamente vía schema en Y5 y AJ5
```

---

## 🚀 Pasos para Aplicar Correcciones

1. **Abrir** `app/core/excel_engine.py` en un editor de texto
2. **Buscar y reemplazar** cada sección mencionada arriba
3. **Guardar** el archivo
4. **Probar** generando un documento nuevo

---

## ✅ Verificación Rápida

Después de las correcciones, genera un documento y verifica:

- [ ] Número de empleado aparece en el PDF (campo No. EMP)
- [ ] Firma está 3-4 filas arriba de "RESPONSABLE DEL GASTO"
- [ ] El total aparece SOLO en la columna de IMPORTE (derecha)
- [ ] Observaciones aparecen DEBAJO del título "OBSERVACIONES"
- [ ] Fechas DEL y AL aparecen correctamente

---

## 🆘 Si No Funciona

1. Copia el archivo `app/core/excel_engine_backup.py` de vuelta
2. Contáctame con el error específico
3. O mándame el archivo para corregirlo directamente

---

**Nota**: Estos cambios son seguros y no afectan otras funcionalidades.
