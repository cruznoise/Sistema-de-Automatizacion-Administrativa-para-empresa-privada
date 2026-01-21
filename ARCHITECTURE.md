# 🏗️ Arquitectura del Sistema

## Vista General

El Sistema de Rendiciones sigue una arquitectura modular basada en el patrón **MVC (Model-View-Controller)** con separación clara de responsabilidades.

```
┌─────────────────────────────────────────────────────────┐
│                     USUARIO FINAL                        │
└────────────────────┬────────────────────────────────────┘
                     │
                     ▼
┌─────────────────────────────────────────────────────────┐
│                  CAPA DE PRESENTACIÓN                    │
│                                                          │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐ │
│  │   GUI Main   │  │   Dialogs    │  │  Validation  │ │
│  │  (app_gui.py)│  │   (Tkinter)  │  │   Messages   │ │
│  └──────────────┘  └──────────────┘  └──────────────┘ │
└────────────────────┬────────────────────────────────────┘
                     │
                     ▼
┌─────────────────────────────────────────────────────────┐
│                  CAPA DE LÓGICA                          │
│                                                          │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐ │
│  │  Validation  │  │    Config    │  │    Drafts    │ │
│  │    Engine    │  │   Manager    │  │   Manager    │ │
│  └──────────────┘  └──────────────┘  └──────────────┘ │
└────────────────────┬────────────────────────────────────┘
                     │
                     ▼
┌─────────────────────────────────────────────────────────┐
│               CAPA DE GENERACIÓN                         │
│                                                          │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐ │
│  │    Excel     │  │     PDF      │  │    Schema    │ │
│  │    Engine    │  │   Exporter   │  │    Loader    │ │
│  └──────────────┘  └──────────────┘  └──────────────┘ │
└────────────────────┬────────────────────────────────────┘
                     │
                     ▼
┌─────────────────────────────────────────────────────────┐
│                  CAPA DE DATOS                           │
│                                                          │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐ │
│  │   Schemas    │  │  Templates   │  │   Borradores │ │
│  │    (JSON)    │  │   (Excel)    │  │    (JSON)    │ │
│  └──────────────┘  └──────────────┘  └──────────────┘ │
└─────────────────────────────────────────────────────────┘
```

---

## Componentes Principales

### 1. GUI Layer (`app_gui.py`)

**Responsabilidad**: Interfaz de usuario y manejo de eventos

```python
class RendicionesApp(tk.Tk):
    - Construcción de interfaz
    - Manejo de eventos de usuario
    - Delegación a capa de lógica
    - Actualización de vista
```

**Características**:
- Arquitectura event-driven
- Separación vista-lógica
- Validación en tiempo real
- Feedback inmediato al usuario

---

### 2. Validation Engine (`validation.py`)

**Responsabilidad**: Validación de datos con mensajes contextuales

```python
class Validator:
    validate_date()    # Múltiples formatos
    validate_number()  # Con restricciones
    validate_string()  # Longitud, requerido
    validate_enum()    # Opciones válidas
```

**Estrategia**:
- Validación progresiva
- Mensajes específicos por campo
- Prevención en lugar de corrección
- Sin bloqueo de UX

---

### 3. Config Manager (`config.py`)

**Responsabilidad**: Gestión centralizada de configuración

```python
class ConfigManager:
    - Carga de schemas JSON
    - Cache de configuraciones
    - Gestión de plantillas
    - Valores por defecto
```

**Ventajas**:
- Configuración declarativa
- Fácil mantenimiento
- Sin hardcoding
- Extensible a nuevas plantillas

---

### 4. Excel Engine (`excel_engine.py`)

**Responsabilidad**: Generación de documentos Excel

```python
Funciones principales:
    generar_rendicion()      # Orquestador principal
    write_value_respecting_merge()  # Escritura en celdas combinadas
    copy_row_style()         # Preserva formato
    insert_signature()       # Firma digital
```

**Técnicas Avanzadas**:
- Detección de anclas (labels)
- Manejo de celdas combinadas
- Preservación de estilos
- Copia dinámica de filas

---

### 5. PDF Exporter (`pdf_export.py`)

**Responsabilidad**: Exportación PDF multiplataforma

```python
class PDFExporter:
    - Detección de métodos disponibles
    - Fallback automático
    - Soporte multiplataforma
```

**Estrategia Pattern**:
```
┌───────────────┐
│ PDF Exporter  │
└───────┬───────┘
        │
        ├─→ LibreOffice Strategy (Multiplataforma)
        ├─→ Excel COM Strategy (Windows)
        └─→ xlwings Strategy (Windows)
```

---

### 6. Drafts Manager (`drafts.py`)

**Responsabilidad**: Persistencia de trabajo en progreso

```python
class DraftManager:
    save_draft()        # Manual con nombre
    load_draft()        # Desde archivo
    auto_save()         # Periódico automático
    list_drafts()       # Con metadata y preview
```

**Características**:
- Auto-guardado no intrusivo
- Metadata rica (fecha, preview)
- Recuperación al inicio
- Gestión de múltiples borradores

---

## Flujo de Datos

### Flujo de Generación de Documento

```
1. Usuario llena formulario
   └─→ GUI valida en tiempo real
   
2. Usuario click "GENERAR"
   └─→ Validación completa
       └─→ ¿Válido?
           ├─→ NO: Mensaje de error
           └─→ SÍ: Continuar

3. Recopilación de datos
   └─→ Construir diccionario con:
       - Encabezado
       - Gastos
       - Observaciones
       - Configuración

4. Motor Excel
   ├─→ Cargar plantilla
   ├─→ Escribir encabezado
   ├─→ Escribir gastos (con formato)
   ├─→ Calcular totales
   ├─→ Escribir observaciones
   ├─→ Insertar firma
   ├─→ Importe en letra
   └─→ Guardar XLSX

5. Exportación PDF (si se solicitó)
   ├─→ Intentar LibreOffice
   │   └─→ ¿Éxito? → FIN
   ├─→ Intentar Excel COM
   │   └─→ ¿Éxito? → FIN
   └─→ Intentar xlwings
       └─→ ¿Éxito? → FIN
       └─→ Mensaje: Sin PDF disponible

6. Notificación al usuario
   └─→ Abrir carpeta de salida
```

---

## Patrones de Diseño Utilizados

### 1. **MVC (Model-View-Controller)**
- **Model**: Schemas JSON, datos en memoria
- **View**: GUI Tkinter
- **Controller**: Lógica en módulos core

### 2. **Strategy Pattern**
- Exportadores PDF intercambiables
- Fallback automático entre estrategias

### 3. **Dependency Injection**
- ConfigManager inyectado en App
- Schema pasado a Excel Engine
- Facilita testing

### 4. **Observer Pattern**
- Actualización de total en tiempo real
- UI responde a cambios en datos

### 5. **Facade Pattern**
- `generar_rendicion()` oculta complejidad
- API simple para operaciones complejas

---

## Decisiones de Arquitectura

### ¿Por qué Tkinter y no PyQt/wxPython?

**Razones**:
- ✅ Incluido en Python (sin dependencias extra)
- ✅ Nativo en cada plataforma
- ✅ Curva de aprendizaje menor
- ✅ Suficiente para este caso de uso
- ✅ Ejecutable más pequeño

### ¿Por qué JSON para configuración?

**Razones**:
- ✅ Legible por humanos
- ✅ Fácil de editar sin código
- ✅ Soportado nativamente en Python
- ✅ Permite validación de esquema
- ✅ Extensible

### ¿Por qué múltiples backends de PDF?

**Razones**:
- ✅ Portabilidad multiplataforma
- ✅ No depender de software específico
- ✅ Mejor experiencia de usuario
- ✅ Fallback robusto

### ¿Por qué no usar base de datos?

**Razones**:
- ✅ Volumen de datos pequeño
- ✅ Simplicidad de deployment
- ✅ Sin necesidad de servidor
- ✅ Archivos JSON suficientes
- ✅ Portabilidad

---

## Escalabilidad

### Agregar Nueva Plantilla

```
1. Crear schema JSON en data/schemas/
2. Agregar hoja en plantillas.xlsx
3. (Opcional) Actualizar GUI con campos específicos
```

**Tiempo estimado**: 1-2 horas

### Agregar Nuevo Campo

```
1. Actualizar schema JSON
2. Agregar campo en GUI
3. Excel Engine lo maneja automáticamente
```

**Tiempo estimado**: 15-30 minutos

### Migrar a Base de Datos

```
1. Crear módulo database.py
2. Implementar interface similar a DraftManager
3. Sustituir carga/guardado de JSON
```

**Tiempo estimado**: 4-8 horas

---

## Seguridad

### Validación de Entrada
- ✅ Todos los campos validados antes de procesamiento
- ✅ Sanitización de nombres de archivo
- ✅ Prevención de inyección en paths

### Manejo de Archivos
- ✅ Verificación de existencia antes de lectura
- ✅ Manejo seguro de paths con pathlib
- ✅ Try-catch en todas las operaciones de I/O

### Datos Sensibles
- ✅ No se almacenan credenciales
- ✅ Borradores locales (no en nube)
- ✅ Sin telemetría ni tracking

---

## Performance

### Optimizaciones Implementadas

1. **Cache de Schemas**
   - Schemas cargados una vez
   - Reutilizados en toda la sesión

2. **Validación Progresiva**
   - Solo valida campo modificado
   - No re-valida todo el formulario

3. **Copia de Estilo Eficiente**
   - Solo copia estilos necesarios
   - Evita operaciones redundantes

4. **Auto-guardado Inteligente**
   - Timer cancelable
   - Solo si hay cambios

### Métricas

| Operación | Tiempo | Notas |
|-----------|--------|-------|
| Inicio aplicación | <2s | Carga inicial |
| Generar XLSX | <1s | Documento simple |
| Exportar PDF | 2-5s | Depende del backend |
| Auto-guardar | <100ms | No bloquea UI |
| Validar campo | <10ms | En tiempo real |

---

## Mantenibilidad

### Código Limpio
- ✅ Funciones pequeñas y específicas
- ✅ Nombres descriptivos
- ✅ Comentarios donde necesario
- ✅ Docstrings en todas las funciones

### Modularidad
- ✅ Alta cohesión, bajo acoplamiento
- ✅ Responsabilidad única por módulo
- ✅ Interfaces claras entre componentes

### Documentación
- ✅ README completo
- ✅ Arquitectura documentada
- ✅ Ejemplos de uso

---


---
