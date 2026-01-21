# Changelog

Todos los cambios importantes al proyecto serán documentados en este archivo.

## [2.0.0] - 2025-01-21

### ✨ Añadido
- **GUI completamente rediseñada** con mejor UX
- **Sistema de auto-guardado** cada 2 minutos
- **Guardado/carga de borradores** con nombre personalizado
- **Validación robusta de datos** en tiempo real
- **Exportación PDF multiplataforma** (Windows/Linux/Mac)
- **Display de total en tiempo real** mientras se agregan gastos
- **Campo de número de empleado** ahora se guarda correctamente
- **Menú de archivo** con opciones de guardar/cargar
- **Diálogo "Acerca de"** con información del sistema
- **Confirmación al salir** si hay trabajo sin guardar
- **Recuperación automática** de auto-guardados al iniciar
- **Mejor manejo de errores** con mensajes claros
- **Módulo de configuración** (config.py) para gestión centralizada
- **Módulo de validación** (validation.py) con validadores reutilizables
- **Módulo de PDF** (pdf_export.py) con múltiples backends
- **Módulo de borradores** (drafts.py) para persistencia de datos

### 🔧 Mejorado
- **Arquitectura modular** mucho mejor organizada
- **Separación de responsabilidades** entre módulos
- **Validación de fechas** acepta múltiples formatos
- **Validación de importes** maneja comas y símbolos
- **Motor de Excel** ahora usa el nuevo sistema de PDF
- **Interfaz más limpia** con mejor espaciado
- **Mensajes de error más descriptivos**
- **Performance mejorada** al trabajar con muchos gastos

### 🐛 Corregido
- **Número de empleado** ahora se guarda en el documento
- **Dependencias faltantes** agregadas a requirements
- **Fin de línea inconsistente** en archivos (CRLF -> LF)
- **Exportación PDF** ya no falla silenciosamente
- **Validación de campos** ya no permite datos inválidos
- **Crash al cerrar** sin guardar

### 📦 Dependencias
- Agregado: `tkcalendar>=1.6.1`
- Agregado: `pillow>=10.0.0`
- Actualizado: `openpyxl==3.1.5`
- Opcional: `xlwings==0.32.1` (Windows)
- Opcional: `pywin32>=306` (Windows)

### 📝 Documentación
- README completo y profesional
- Comentarios en código mejorados
- Docstrings en todas las funciones
- Guía de solución de problemas

### 🔐 Seguridad
- Validación de entrada mejorada
- Sanitización de nombres de archivo
- Manejo seguro de rutas

### 🎯 Para Desarrollo
- Estructura preparada para tests
- Módulos desacoplados y testables
- Configuración centralizada
- Logs mejorados

## [1.0.0] - 2024-08-15

### Versión Inicial
- Generación básica de rendiciones
- Interfaz GUI simple
- Exportación a Excel
- Exportación a PDF (solo Windows con Excel)
- Campos básicos de encabezado
- Tabla de gastos
- Observaciones
- Firma PNG

---

## Formato

Este changelog sigue [Keep a Changelog](https://keepachangelog.com/es-ES/1.0.0/).

### Tipos de Cambios
- `✨ Añadido` para funcionalidades nuevas
- `🔧 Mejorado` para cambios en funcionalidades existentes
- `🐛 Corregido` para corrección de bugs
- `🗑️ Eliminado` para funcionalidades removidas
- `🔐 Seguridad` para vulnerabilidades

---

**Convenciones de Versionado**: [Semantic Versioning](https://semver.org/lang/es/)
- MAJOR.MINOR.PATCH
- MAJOR: Cambios incompatibles en la API
- MINOR: Funcionalidades nuevas compatibles
- PATCH: Correcciones de bugs compatibles
