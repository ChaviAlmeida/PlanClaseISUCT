# 📅 PlanClase AI - Automatizador de Planificación Semestral (16 Semanas / 4 Meses) en Excel

**[⬇️ Descargar PlanClase AI v5.0.0 para Windows (.zip)](https://github.com/ChaviAlmeida/PlanClaseISUCT/releases/download/v5.0.0/PlanClaseAI_Portable_Windows_v5.zip)**

Aplicación de escritorio en Python y Streamlit que convierte un PEA de Word, PDF o Excel en una planificación de 16 semanas. Admite Google Gemini, OpenRouter, Groq, OpenAI y Anthropic. El libro de Excel contiene cuatro pestañas de planificación mensual y una pestaña de rúbricas por mes:
- **`MES 1`** (Semanas 1 a 4)
- **`MES 2`** (Semanas 5 a 8)
- **`MES 3`** (Semanas 9 a 12)
- **`MES 4`** (Semanas 13 a 16)

---

## 🚀 Características Principales

1. **Soporte Tri-Formato de PEA**:
   - Carga cualquier PEA en formato **Word (.docx)**, **PDF (.pdf)** o **Excel (.xlsx)**.
   - Detecta automáticamente el desglose semanal y las unidades temáticas.
2. **Generación Integral de 16 Semanas (4 Meses)**:
   - El sistema valida las semanas y conserva el avance de la sesión si es necesario reanudar con otro modelo o proveedor.
   - Para las tablas semanales identificadas en Word, conserva las actividades y evidencias del PEA.
3. **Catálogos Oficiales Institucionales**:
   - Vinculado a `Plantilla.xlsx`: selecciona **5 Estrategias Metodológicas** y **3 Habilidades Blandas** oficiales por semana desde las hojas `ESTRATEGIA` y `HABILIDAD BLANDA`.
   - Asigna los textos oficiales de la hoja `VALORES` para cada una de las 16 semanas:
     - Mes 1: Responsabilidad, Equidad e Inclusión, Ética, Honestidad.
     - Mes 2: Justicia, Excelencia, Respeto, Lealtad.
     - Mes 3: Gratitud, Humanismo, Tolerancia, Paz.
     - Mes 4: Integridad, Solidaridad, Pertenencia, Perseverancia.
4. **Cálculo Automático de Calendario**:
   - Ingresas el lunes de inicio del semestre y el sistema calcula los 16 intervalos de lunes a viernes automáticamente.
5. **Plantilla y cabecera editables**:
   - Cada docente puede subir su PEA y su plantilla institucional. Los campos de cabecera empiezan en blanco y se completan de forma opcional.
6. **Ejecutable de Escritorio Autónomo (.exe)**:
   - Incluye versión ejecutable (`PlanClaseAI.exe`) y paquete portátil (`PlanClaseAI_Portable_Windows.zip`) para compartir con cualquier docente sin que necesite instalar Python.

---

## ▶️ Opciones para Ejecutar la Aplicación

### Opción 1: Ejecutable de Escritorio (.exe)
Descarga y extrae el paquete de [versiones de GitHub](https://github.com/ChaviAlmeida/PlanClaseISUCT/releases) y abre **`PlanClaseAI.exe`** desde la carpeta extraída. Para compilarlo localmente, ejecuta `python build_exe.py`.

### Opción 2: Con doble clic en Windows
Haz doble clic sobre el archivo **`iniciar_app.bat`** o **`Lanzador_PlanClaseAI.vbs`** (este último inicia sin ventana negra de consola).

### Opción 3: Desde la terminal / PowerShell
```powershell
python run_app.py
```

La aplicación se abrirá en `http://127.0.0.1:8501`. El lanzador cierra el servidor al cerrar la última pestaña.

El [planificador por sesión](class_planner/README.md) se ejecuta por separado desde `class_planner/`.
