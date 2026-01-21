# 🚀 Inicio Rápido - Sistema de Rendiciones v2.0

## Para Usuarios (Enrique)

### Windows - Método 1: Ejecutable (Recomendado)

1. Descarga `Rendiciones.exe` del desarrollador
2. Colócalo en una carpeta junto con la carpeta `assets/`
3. Doble click en `Rendiciones.exe`
4. ¡Listo! La aplicación se abre

### Windows - Método 2: Desde código

1. Doble click en `run.bat`
2. La primera vez instalará dependencias (tarda ~1 minuto)
3. La aplicación se abre automáticamente

### Linux/Mac

1. Abrir terminal en la carpeta del proyecto
2. Ejecutar: `./run.sh`
3. La primera vez instalará dependencias
4. La aplicación se abre automáticamente

---

## Uso Básico en 5 Pasos

### 1️⃣ Llenar Encabezado
```
✓ Seleccionar tipo: "REEMBOLSO" o "COMPROBACION"
✓ Período: Del ___ al ___
✓ Responsable: (tu nombre)
✓ Proyecto: (código del proyecto)
```

### 2️⃣ Agregar Gastos
```
Click en "Agregar gasto"
→ Fecha, Proveedor, Importe (obligatorios)
→ No. Factura (si tienes)
→ Descripción (seleccionar categoría)
```

### 3️⃣ Observaciones (Opcional)
```
Escribir notas adicionales
Máximo 4 renglones
```

### 4️⃣ Firma (Opcional)
```
Click "Buscar..."
→ Seleccionar archivo PNG de tu firma
```

### 5️⃣ Generar
```
✓ Marcar "Exportar a PDF" si quieres PDF
Click en "GENERAR"
→ Archivos en: salidas/RENDICION/
```

---

## 💡 Tips Rápidos

### Atajos
- **Doble click** en un gasto para editarlo
- **Menú Archivo** → Guardar borrador
- **Auto-guardado** cada 2 minutos automáticamente

### Formato de Campos
- **Fechas**: YYYY-MM-DD (ej: 2025-01-21)
- **Importes**: Números con decimales (ej: 123.45)
- **Todo lo demás**: Texto libre

### Exportar PDF
Para que funcione la exportación a PDF:

**Opción A (Recomendado)**: Instalar LibreOffice
- Gratis y multiplataforma
- Descarga: https://www.libreoffice.org

**Opción B (Windows)**: Tener Excel instalado
- Si ya tienes Office, funcionará automáticamente

---

## 🐛 Problemas Comunes

### "No se pudo exportar a PDF"
→ **Solución**: Instala LibreOffice o usa Excel

### "Error de validación"
→ **Solución**: Revisa que todos los campos obligatorios estén llenos
→ Responsable, Proyecto, Fecha, Proveedor, Importe son obligatorios

### "No puedo editar un gasto"
→ **Solución**: Doble click en la fila o selecciónala y click "Editar"

### La aplicación no inicia
→ **Solución**: Verifica que Python 3.8+ esté instalado
→ Windows: `python --version` en CMD
→ Linux/Mac: `python3 --version` en Terminal

---

## 📞 Ayuda

### Para usuarios:
1. Revisa este documento
2. Contacta al desarrollador: Angel Cruz

### Para desarrolladores:
1. Lee `README_v2.md` completo
2. Revisa el código (bien comentado)
3. Consulta `CHANGELOG.md` para cambios

---

## 🎯 Próximos Pasos

Una vez que domines lo básico:

1. **Borradores**: Usa Archivo → Guardar borrador para trabajo en progreso
2. **Plantillas**: Personaliza empleados y descripciones
3. **Múltiples Proyectos**: Crea carpetas por proyecto en `salidas/`

---

## 📄 Documentos que Genera

### Archivos XLSX
- Formato original editable
- Compatible con Excel/LibreOffice
- Fórmulas y formato intactos

### Archivos PDF
- Listo para enviar
- No editable (seguridad)
- Formato profesional

### Ubicación
```
salidas/
  └── RENDICION/
      ├── RENDICION_2025-01-21_MX0123_ENRIQUE_CUAN.xlsx
      └── RENDICION_2025-01-21_MX0123_ENRIQUE_CUAN.pdf
```

---

**¿Listo?** → Ejecuta `run.bat` (Windows) o `./run.sh` (Linux/Mac)

**¿Dudas?** → Lee `README_v2.md` para documentación completa
