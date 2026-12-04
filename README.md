# 📅 PlanClase AI - Automatizador de Planificación Semestral (16 Semanas / 4 Meses) en Excel

Aplicación de escritorio local desarrollada en Python y Streamlit, conectada a la API de **Google Gemini** para transformar documentos curriculares (**PEA** en Word `.docx`, PDF `.pdf` o Excel `.xlsx`) en una **Planificación Semestral Completa (16 Semanas / 4 Meses)** dentro de un único libro de **Excel (.xlsx)** estructurado en 4 pestañas:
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
   - Con un solo clic (`⚡ GENERAR PLANIFICACIÓN COMPLETA`), el sistema procesa los 4 meses encadenados sin truncar texto ni agotar tokens.
3. **Catálogos Oficiales Institucionales**:
   - Vinculado a `Plantilla.xlsx`: selecciona **5 Estrategias Metodológicas** y **3 Habilidades Blandas** oficiales por semana desde las hojas `ESTRATEGIA` y `HABILIDAD BLANDA`.
   - Asigna los textos oficiales de la hoja `VALORES` para cada una de las 16 semanas:
     - Mes 1: Responsabilidad, Equidad e Inclusión, Ética, Honestidad.
     - Mes 2: Justicia, Excelencia, Respeto, Lealtad.
     - Mes 3: Gratitud, Humanismo, Tolerancia, Paz.
     - Mes 4: Integridad, Solidaridad, Pertenencia, Perseverancia.
4. **Cálculo Automático de Calendario**:
   - Ingresas el lunes de inicio del semestre y el sistema calcula los 16 intervalos de lunes a viernes automáticamente.
5. **Multi-Usuario y 100% Personalizable**:
   - Cada docente puede subir su propio PEA, su propia plantilla institucional y editar sus datos de cabecera (Carrera, Asignatura, Docente, Paralelo, Horas semanales).
6. **Ejecutable de Escritorio Autónomo (.exe)**:
   - Incluye versión ejecutable (`PlanClaseAI.exe`) y paquete portátil (`PlanClaseAI_Portable_Windows.zip`) para compartir con cualquier docente sin que necesite instalar Python.

---

## ▶️ Opciones para Ejecutar la Aplicación

### Opción 1: Ejecutable de Escritorio (.exe)
Ve a la carpeta `dist\PlanClaseAI\` y haz doble clic en **`PlanClaseAI.exe`**.
*(O comparte el archivo `PlanClaseAI_Portable_Windows.zip` con otros docentes)*.

### Opción 2: Con doble clic en Windows
Haz doble clic sobre el archivo **`iniciar_app.bat`** o **`Lanzador_PlanClaseAI.vbs`** (este último inicia sin ventana negra de consola).

### Opción 3: Desde la terminal / PowerShell
```powershell
python -m streamlit run app.py
```

La aplicación se abrirá en tu navegador web en `http://localhost:8501`.
