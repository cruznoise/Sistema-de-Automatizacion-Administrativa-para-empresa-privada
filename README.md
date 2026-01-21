# 📋 Sistema de Rendiciones - Automatización Administrativa

> Aplicación de escritorio multiplataforma para automatizar la generación de documentos de rendición de gastos, reduciendo el tiempo de procesamiento en 90%.

[![Python](https://img.shields.io/badge/Python-3.8%2B-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/License-Private-red.svg)]()
[![Status](https://img.shields.io/badge/Status-Production-success.svg)]()

---

## 📸 Screenshots

### Interfaz Principal
![Pantalla Principal]
<img width="1102" height="802" alt="Captura de pantalla 2026-01-21 125741" src="https://github.com/user-attachments/assets/e6f2089b-9b3a-4554-8467-567bbae5271f" />

*Interfaz moderna y fácil de usar con validación en tiempo real*

### Agregar Gastos
![Agregar Gasto]<img width="413" height="335" alt="Captura de pantalla 2026-01-21 125808" src="https://github.com/user-attachments/assets/bb181727-746d-4e02-a422-e395ab6a9bc3" />

*Diálogo para captura rápida de gastos con validación*

### Documento Generado
![Documento PDF]<img width="1146" height="658" alt="Captura de pantalla 2026-01-21 130555" src="https://github.com/user-attachments/assets/986b716c-11c7-4156-a653-d6b22a06b29f" />

*Documento profesional generado automáticamente*

---

## 🎯 Problema que Resuelve

Anteriormente, generar un documento de rendición de gastos tomaba **15-20 minutos** y requería:
- Llenar manualmente plantillas de Excel
- Copiar/pegar datos repetitivos
- Calcular totales manualmente
- Convertir a PDF manualmente
- Alto riesgo de errores humanos

**Con este sistema**: <2 minutos, cero errores, formato profesional consistente.

---

## ✨ Características

### Funcionalidades Core
- ✅ **Múltiples Plantillas**: Soporte para diferentes tipos de documentos
- ✅ **Exportación Automática**: Genera XLSX y PDF en un click
- ✅ **Interfaz Intuitiva**: GUI moderna con Tkinter
- ✅ **Validación Robusta**: Previene errores antes de generar

### Gestión de Datos
- 💾 **Auto-guardado**: Cada 2 minutos automáticamente
- 📁 **Sistema de Borradores**: Guardar/cargar trabajo en progreso
- 🔄 **Recuperación**: Restaura sesión al reiniciar

### Exportación Multiplataforma
- 🪟 **Windows**: Excel COM, xlwings, LibreOffice
- 🐧 **Linux**: LibreOffice
- 🍎 **macOS**: LibreOffice

### Validaciones
- ✅ Fechas en múltiples formatos (YYYY-MM-DD, DD/MM/YYYY, DD-MM-YYYY)
- ✅ Números con comas y símbolos ($)
- ✅ Campos obligatorios según configuración
- ✅ Mensajes de error contextuales

---

## 🏗️ Arquitectura

### Stack Tecnológico

```
Backend:
├── Python 3.8+
├── openpyxl (Manipulación Excel)
├── xlwings / win32com (Automatización Excel)
└── subprocess (LibreOffice)

Frontend:
├── Tkinter (GUI nativa)
├── tkcalendar (Date picker)
└── PIL/Pillow (Imágenes)

Patterns:
├── MVC (Model-View-Controller)
├── Strategy (PDF exporters)
├── Dependency Injection
└── Observer (UI updates)

Tools:
├── PyInstaller (Empaquetado)
└── Git (Control de versiones)
```

### Estructura Modular

```
rendiciones/
├── app/
│   └── core/
│       ├── config.py          # Gestión de plantillas
│       ├── validation.py      # Validación de datos
│       ├── excel_engine.py    # Motor generación Excel
│       ├── pdf_export.py      # Exportación PDF
│       ├── drafts.py          # Sistema de borradores
│       └── schema.py          # Manejo de schemas
├── assets/
│   └── plantillas.xlsx        # Plantillas Excel
├── data/
│   └── schemas/               # Definiciones JSON
└── app_gui.py                 # Aplicación principal
```

---

## 🚀 Características Técnicas Destacadas

### 1. Sistema de Validación Robusto

```python
# Validación con mensajes contextuales
validator.validate_date(value, "Fecha")
validator.validate_number(value, "Importe", min_value=0)
validator.validate_enum(value, choices, "Descripción")
```

### 2. Exportación PDF Multiplataforma

```python
# Detecta automáticamente el mejor método disponible
exporter = PDFExporter()
methods = exporter.detect_available_methods()
# ['libreoffice', 'excel_com', 'xlwings']

success, path = exporter.export_to_pdf(xlsx_path)
```

### 3. Sistema de Borradores

```python
# Auto-guardado periódico
draft_mgr.auto_save("RENDICION", data)

# Recuperación al inicio
auto_saved = draft_mgr.load_auto_save("RENDICION")
```

### 4. Configuración Declarativa (JSON)

```json
{
  "encabezado": {
    "responsable": {
      "type": "string",
      "xlsx": "F4",
      "required": true
    }
  },
  "tabla_items": {
    "columns": {
      "importe": {
        "type": "number",
        "col": "AY",
        "min": 0
      }
    }
  }
}
```

---

## 📊 Impacto y Resultados

### Métricas de Rendimiento
| Métrica | Antes | Después | Mejora |
|---------|-------|---------|--------|
| **Tiempo por documento** | 15-20 min | <2 min | **90%** ↓ |
| **Errores de captura** | 2-3 por doc | 0 | **100%** ↓ |
| **Formato consistente** | No | Sí | ✅ |
| **Pérdida de trabajo** | Ocasional | 0 (auto-save) | ✅ |

### Beneficios Cualitativos
- ✅ Reducción drástica de tiempo administrativo
- ✅ Eliminación de errores humanos
- ✅ Formato profesional consistente
- ✅ Fácil auditoría y trazabilidad
- ✅ No requiere capacitación extensa

---

## 🎓 Aprendizajes y Desafíos

### Skills Desarrollados

- 🎯 Diseño de arquitectura modular y escalable
- 🔧 Integración con APIs de sistema (COM, subprocess)
- 🎨 Diseño de UX para usuarios no técnicos
- 📝 Documentación técnica completa
- 🧪 Manejo de edge cases y errores
- 📦 Empaquetado para distribución

---

## 💼 Casos de Uso

### Caso 1: Rendición de Gastos de Viaje
```
1. Seleccionar "COMPROBACION DE GASTOS"
2. Período: 15-20 Enero 2025
3. Agregar gastos: hotel, comidas, transporte
4. Generar → Documento listo en <2 min
```

### Caso 2: Reembolso con Facturas
```
1. Seleccionar "REEMBOLSO DE GASTOS"
2. Ingresar gastos con números de factura
3. Cargar firma digital
4. Exportar PDF para aprobación
5. Excel para contabilidad
```

---

## 🛠️ Tecnologías y Herramientas

### Lenguajes
- Python 3.8+

### Librerías Principales
- `openpyxl` - Manipulación Excel sin Office
- `tkinter` - GUI nativa multiplataforma
- `tkcalendar` - Date picker
- `xlwings` / `pywin32` - Automatización Excel (Windows)
- `PIL/Pillow` - Procesamiento imágenes

### Herramientas de Desarrollo
- Git - Control de versiones
- PyInstaller - Empaquetado ejecutables
- VS Code - Editor principal

---


## 👤 Sobre el Proyecto

**Desarrollado por**: Luis Angel Cruz Tenorio
**Para**: Empresa Privada 
**Lenguaje**: Python  

### Contexto

Proyecto desarrollado como parte de mi formación en Ingeniería. El sistema fue diseñado para resolver una necesidad real de automatización administrativa, demostrando habilidades en:

- Análisis de requerimientos con usuario final
- Diseño de software orientado a usabilidad
- Implementación de arquitectura escalable
- Documentación técnica profesional
- Deployment y mantenimiento

---

## 📄 Licencia

Este proyecto es de uso privado. El código no está disponible públicamente por contener lógica de negocio sensible.

---


<p align="center">
  <i>Desarrollado con 💙 por Angel Cruz</i>
</p>

<p align="center">
  <sub>Este README es una demostración pública del proyecto. El código fuente es privado.</sub>
</p>
