# 🔧 Solución de Problemas

## Error: FileNotFoundError - No such file or directory: 'data/schemas/RENDICION.json'

### Causa
El programa no encuentra el archivo de configuración de la plantilla.

### Solución

#### Opción 1: Verificar extracción completa (MÁS COMÚN)
```
1. Verifica que extrajiste TODOS los archivos del ZIP
2. La estructura debe ser:
   rendiciones_v2_mejorado/
   ├── app/
   │   └── core/
   ├── assets/
   ├── data/
   │   └── schemas/
   │       └── RENDICION.json  ← Este archivo debe existir
   ├── app_gui_v2.py
   └── run.bat
```

#### Opción 2: Ejecutar desde el directorio correcto
```
1. Abre el Explorador de Archivos
2. Ve a la carpeta rendiciones_v2_mejorado/
3. Asegúrate de ver app_gui_v2.py en la raíz
4. DESDE ESA CARPETA ejecuta run.bat
```

#### Opción 3: Verificar instalación
```
1. Ejecuta: python verificar_instalacion.py
2. Verá qué archivos faltan
3. Re-extrae el ZIP si es necesario
```

---

## Error: ModuleNotFoundError: No module named 'tkcalendar'

### Causa
Falta instalar dependencias.

### Solución
```bash
# Opción 1: Usar run.bat (recomendado)
run.bat  # Instala automáticamente

# Opción 2: Manual
pip install -r requirements_fixed.txt

# Opción 3: Instalar solo lo que falta
pip install tkcalendar pillow openpyxl
```

---

## Error: No module named 'tkinter'

### Causa
tkinter no está instalado (común en Linux).

### Solución

#### Windows
```
Reinstalar Python desde python.org
Marcar "tcl/tk and IDLE" durante instalación
```

#### Linux (Ubuntu/Debian)
```bash
sudo apt update
sudo apt install python3-tk
```

#### Linux (Fedora/RedHat)
```bash
sudo dnf install python3-tkinter
```

#### macOS
```bash
# Tkinter viene incluido con Python de Homebrew
brew install python-tk
```

---

## Error: "No se pudo exportar a PDF"

### Causa
No hay ningún exportador PDF instalado.

### Solución

#### Opción 1: Instalar LibreOffice (RECOMENDADO)
```
1. Descarga: https://www.libreoffice.org/download
2. Instala normalmente
3. Reinicia la aplicación
4. La exportación PDF funcionará automáticamente
```

#### Opción 2: Usar Excel (Windows)
```
Si ya tienes Microsoft Office instalado:
1. Cierra y reabre la aplicación
2. Debería detectar Excel automáticamente
3. Exportación PDF funcionará
```

#### Opción 3: Solo generar XLSX
```
1. Desmarca "Exportar a PDF"
2. Genera solo el archivo Excel
3. Abre el Excel y guarda como PDF manualmente
```

---

## Error: "Responsable es obligatorio" al generar

### Causa
Campos obligatorios vacíos.

### Solución
```
Asegúrate de llenar:
✓ Responsable
✓ No. Proyecto/Cliente
✓ Al menos un gasto
```

---

## Error: "Importe inválido"

### Causa
El importe tiene formato incorrecto.

### Solución
```
Formato correcto:
✓ 123.45
✓ 123
✓ 1234.56

Formato incorrecto:
✗ $123.45  (sin símbolo $)
✗ 123,45   (usa punto, no coma)
✗ ciento veintitrés (solo números)
```

---

## Error: "Fecha inválida"

### Causa
Formato de fecha incorrecto.

### Solución
```
Formatos aceptados:
✓ 2025-01-21  (YYYY-MM-DD)
✓ 21/01/2025  (DD/MM/YYYY)
✓ 21-01-2025  (DD-MM-YYYY)

Formato incorrecto:
✗ 21 de enero de 2025
✗ 01/21/2025  (MM/DD/YYYY - formato USA)
```

---

## La aplicación no inicia / Se cierra inmediatamente

### Diagnóstico
```
1. Ejecuta: python verificar_instalacion.py
2. Lee los errores que muestra
3. Sigue las soluciones indicadas
```

### Soluciones comunes

#### Python muy antiguo
```
Versión actual: python --version
Requerido: Python 3.8 o superior

Solución: Actualiza Python desde python.org
```

#### Falta archivo crítico
```
Solución: Re-extrae el ZIP completo
Verifica que todos los archivos estén presentes
```

#### Error en imports
```
Solución:
pip install --upgrade -r requirements_fixed.txt
```

---

## El auto-guardado no funciona

### Verificación
```
1. Espera 2 minutos con la aplicación abierta
2. Busca mensaje en barra de estado: "Auto-guardado realizado"
3. Cierra y reabre la aplicación
4. Debería preguntar si quieres cargar el auto-guardado
```

### Si no funciona
```
Verifica que la carpeta data/borradores/ exista
Si no existe, créala manualmente
```

---

## No puedo editar un gasto

### Solución
```
1. Haz doble click en la fila del gasto
   O
2. Selecciona la fila y click en "Editar seleccionado"
```

---

## El total no se actualiza

### Causa
Error en el formato del importe.

### Solución
```
1. Verifica que todos los importes sean números válidos
2. Edita los gastos con formato incorrecto
3. El total se actualizará automáticamente
```

---

## "Permission denied" al generar documento

### Causa
El archivo está abierto en Excel.

### Solución
```
1. Cierra el archivo Excel anterior
2. Vuelve a generar
```

---

## Python no reconocido (Windows)

### Causa
Python no está en el PATH.

### Solución
```
1. Reinstala Python desde python.org
2. Durante instalación, marca "Add Python to PATH"
3. Reinicia la terminal/cmd
```

---

## El ejecutable (EXE) no funciona

### Causa común
Antivirus bloqueando.

### Solución
```
1. Agrega excepción en el antivirus
2. O ejecuta desde Python directamente:
   python app_gui_v2.py
```

---

## Error: "Excel.Application" no disponible (Windows)

### Causa
Excel no está instalado o no es accesible vía COM.

### Solución
```
Opción 1: Instalar LibreOffice (no requiere Excel)
Opción 2: Verificar instalación de Excel
Opción 3: Desmarcar "Exportar a PDF" temporalmente
```

---

## Preguntas Frecuentes

### ¿Puedo usar la aplicación sin LibreOffice?
```
Sí, pero:
- No podrás exportar a PDF
- Solo generará archivos Excel (.xlsx)
- Puedes convertir a PDF manualmente después
```

### ¿Los borradores se guardan automáticamente?
```
Sí:
- Auto-guardado cada 2 minutos
- Se recupera al reiniciar la aplicación
- También puedes guardar manualmente (Archivo → Guardar borrador)
```

### ¿Dónde se guardan los documentos generados?
```
En: salidas/RENDICION/
Con nombre: RENDICION_FECHA_PROYECTO_RESPONSABLE.xlsx
```

### ¿Puedo agregar más empleados?
```
Sí, editando app_gui_v2.py:
Busca las líneas:
  EMPLEADOS = ["ENRIQUE CUAN MARTINEZ"]
  NUM_EMPLEADOS = ["60489"]

Agrega más:
  EMPLEADOS = ["ENRIQUE CUAN MARTINEZ", "OTRO EMPLEADO"]
  NUM_EMPLEADOS = ["60489", "12345"]
```

### ¿Funciona sin internet?
```
Sí, completamente offline.
Solo necesitas internet para:
- Instalar dependencias (primera vez)
- Descargar LibreOffice (opcional)
```

---

## 📞 Última Instancia

Si ninguna solución funcionó:

### Paso 1: Recolectar información
```
1. Ejecuta: python verificar_instalacion.py
2. Captura screenshot del error completo
3. Anota qué estabas haciendo cuando ocurrió
```

### Paso 2: Reinstalación limpia
```
1. Elimina carpeta venv/
2. Re-extrae el ZIP completo
3. Ejecuta: run.bat
```

### Paso 3: Contactar soporte
```
Proporciona:
- Sistema operativo y versión
- Versión de Python (python --version)
- Screenshot del error
- Resultado de verificar_instalacion.py
```

---

**Actualizado**: Enero 2025  
**Desarrollador**: Angel Cruz
