# Planificador de Clases por Sesión (16 Semanas) 📅

Aplicación de escritorio para la **planificación de clases por sesión** a partir de documentos curriculares en **Word (`.docx`)**, **Excel (`.xlsx`)** o **PDF (`.pdf`)**.

Desarrollado para: **Javier Almeida**
Periodo Académico: **16 Semanas**
Formato de salida: **Excel (.xlsx)**

---

## 📦 Ejecutable Portable para Windows (.exe)

Para compilar el ejecutable desde el código, instala las dependencias de `requirements.txt` y PyInstaller, y ejecuta `python build_exe.py` desde `class_planner/`. Abre `PlanificadorClases_Portable\PlanificadorClases.exe` desde la carpeta resultante.

---

## 🎯 Flujo de Trabajo

1. **Paso 1 — Carga Multiformato**:
   - Detecta y carga automáticamente uno de los PEA de ejemplo incluidos en la carpeta.
   - Permite subir cualquier archivo alternativo en formato **Word (.docx)**, **Excel (.xlsx)** o **PDF (.pdf)**.

2. **Paso 2 — Horario, Horas y Tipo de Actividad**:
   - Fecha de inicio (Semana 1).
   - Selección interactiva de los días de la semana (Lunes a Domingo).
   - Horas de clase por día designado.
   - **ID Tipo Actividad**:
     - `1 - AULA`
     - `2 - LABORATORIO`
     - `3 - TALLER`

3. **Paso 3 — Generación, Verificación y Descarga**:
   - Tabla de vista previa con todas las sesiones generadas.
   - **Descarga directa en Excel (`.xlsx`)** con las 9 columnas institucionales.

---

## 📋 Estructura de Columnas en el Excel Final

| Columna | Encabezado | Contenido en la Celda |
| :---: | :--- | :--- |
| **A** | **# Semana** | `Semana 1`, `Semana 2`, etc. |
| **B** | **Unidad de Estudio** | Nombre completo de la unidad. |
| **C** | **Resultados de Aprendizaje (Resumen Unidad)** | **En una sola celda continua**, todos los RA pertenecientes a esa unidad. |
| **D** | **Resultado de Aprendizaje (Semana)** | RA específico de la semana correspondiente. |
| **E** | **Día** | Día asignado (ej. `Lunes`, `Miércoles`). |
| **F** | **Fecha** | Fecha calendario real en formato `dd/mm/aaaa`. |
| **G** | **Horas** | Horas asignadas para ese día. |
| **H** | **ID Tipo Actividad** | **Estrictamente sólo el número** (`1`, `2` o `3`). |
| **I** | **Contenidos de la Clase** | **Contenidos completos de la semana directa sin separar**. |

---

## 🚀 Cómo Iniciar la Aplicación

### Opción 1: Ejecutable Directo (.exe)
Haz doble clic en:
```text
class_planner\PlanificadorClases_Portable\PlanificadorClases.exe
```

### Opción 2: Script de Lanzamiento Rápido
Haz doble clic en:
```text
class_planner\iniciar.bat
```
