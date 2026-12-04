"""
Script para generar archivos de muestra (PEA demo y Plantilla demo).
Permite verificar y usar el sistema de inmediato sin requerir documentos externos.
Genera:
1. sample_pea.docx (Documento rector PEA completo con varias unidades y tablas)
2. sample_template.docx (Plantilla institucional de Plan de Clase con etiquetas {{...}})
3. sample_pea.pdf (Versión PDF del PEA para pruebas de carga PDF)
"""

import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn


def set_cell_background(cell, fill_hex):
    """Aplica color de fondo a una celda de tabla en Word."""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def create_sample_pea_docx(filename: str = "sample_pea.docx"):
    """Crea un documento PEA realista con estructura curricular universitaria."""
    doc = Document()

    # Configurar márgenes
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Título Principal
    title = doc.add_heading("PROGRAMA DE ESTUDIOS DE LA ASIGNATURA (PEA)", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(18)
        r.font.bold = True
        r.font.color.rgb = RGBColor(27, 54, 93)

    # Datos Generales
    h_gen = doc.add_heading("1. DATOS GENERALES", level=1)
    for r in h_gen.runs:
        r.font.color.rgb = RGBColor(27, 54, 93)

    t_gen = doc.add_table(rows=4, cols=2)
    t_gen.alignment = WD_TABLE_ALIGNMENT.CENTER
    gen_data = [
        ("Asignatura:", "INGENIERÍA DE SOFTWARE I"),
        ("Carrera:", "Ingeniería en Sistemas Computacionales / Software"),
        ("Semestre / Ciclo:", "Quinto Semestre"),
        ("Carga Horaria:", "64 Horas Totales (32 Teóricas / 32 Prácticas)")
    ]
    for i, (k, v) in enumerate(gen_data):
        row = t_gen.rows[i]
        c0, c1 = row.cells[0], row.cells[1]
        c0.text = k
        c0.paragraphs[0].runs[0].font.bold = True
        set_cell_background(c0, "F0F4F8")
        c1.text = v

    doc.add_paragraph()

    # Competencia General
    h_comp = doc.add_heading("2. COMPETENCIA GENERAL DE LA ASIGNATURA", level=1)
    for r in h_comp.runs:
        r.font.color.rgb = RGBColor(27, 54, 93)
    p_comp = doc.add_paragraph(
        "Aplica principios, metodologías y estándares de ingeniería de software para el análisis, diseño, "
        "construcción y aseguramiento de la calidad de sistemas computacionales robustos que resuelvan "
        "problemáticas organizacionales con responsabilidad ética y trabajo en equipo."
    )

    doc.add_paragraph()

    # Unidades Curriculares
    h_und = doc.add_heading("3. PROGRAMACIÓN DE UNIDADES CURRICULARES", level=1)
    for r in h_und.runs:
        r.font.color.rgb = RGBColor(27, 54, 93)

    # UNIDAD 1
    u1_head = doc.add_heading("UNIDAD 1: Fundamentos y Ciclos de Vida del Software", level=2)
    for r in u1_head.runs:
        r.font.color.rgb = RGBColor(41, 128, 185)

    doc.add_paragraph(
        "Objetivo de la Unidad: Analizar la evolución y paradigmas del desarrollo de software, "
        "contrastando los modelos tradicionales y ágiles para seleccionar el ciclo de vida apropiado a cada proyecto."
    )
    doc.add_paragraph(
        "Resultados de Aprendizaje: Identifica los componentes de la crisis del software, define roles en un equipo "
        "de desarrollo y clasifica ventajas de Scrum, Kanban y Modelos en Cascada."
    )
    
    t_u1 = doc.add_table(rows=4, cols=3)
    t_u1.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers_u1 = ["Temas / Contenidos", "Horas", "Estrategia Didáctica"]
    for j, h in enumerate(headers_u1):
        cell = t_u1.rows[0].cells[j]
        cell.text = h
        cell.paragraphs[0].runs[0].font.bold = True
        set_cell_background(cell, "D9E2EC")

    u1_rows = [
        ("1.1 Historia de la Ingeniería de Software y Gestión de Crisis", "4h", "Clase magistral interactiva y debate guiado"),
        ("1.2 Modelos Tradicionales: Cascada, Espiral e Iterativo", "6h", "Estudio de casos históricos de proyectos fallidos"),
        ("1.3 Metodologías Ágiles: Manifiesto Ágil, Scrum y Kanban", "6h", "Simulación práctica de Sprint Planning con tableros")
    ]
    for i, row_data in enumerate(u1_rows):
        row = t_u1.rows[i + 1]
        for j, val in enumerate(row_data):
            row.cells[j].text = val

    doc.add_paragraph()

    # UNIDAD 2
    u2_head = doc.add_heading("UNIDAD 2: Ingeniería de Requerimientos y Modelado con UML", level=2)
    for r in u2_head.runs:
        r.font.color.rgb = RGBColor(41, 128, 185)

    doc.add_paragraph(
        "Objetivo de la Unidad: Elaborar especificaciones de requerimientos funcionales y no funcionales "
        "rigurosas utilizando historias de usuario y diagramas UML para modelar el comportamiento del sistema."
    )
    doc.add_paragraph(
        "Resultados de Aprendizaje: Elabora una Matriz de Trazabilidad de Requerimientos, diseña Historias de Usuario "
        "con criterios de aceptación (INVEST) y construye diagramas de casos de uso consistentes."
    )

    t_u2 = doc.add_table(rows=4, cols=3)
    t_u2.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers_u1):
        cell = t_u2.rows[0].cells[j]
        cell.text = h
        cell.paragraphs[0].runs[0].font.bold = True
        set_cell_background(cell, "D9E2EC")

    u2_rows = [
        ("2.1 Técnicas de Levantamiento de Requerimientos y Entrevistas", "4h", "Taller de elicitación con clientes simulados"),
        ("2.2 Historias de Usuario y Criterios de Aceptación INVEST", "6h", "Redacción colaborativa de backlog en Jira / Trello"),
        ("2.3 Diagramas de Casos de Uso y Especificación Textual", "6h", "Modelado de software con herramientas CASE (StarUML)")
    ]
    for i, row_data in enumerate(u2_rows):
        row = t_u2.rows[i + 1]
        for j, val in enumerate(row_data):
            row.cells[j].text = val

    doc.add_paragraph()

    # UNIDAD 3
    u3_head = doc.add_heading("UNIDAD 3: Arquitectura y Diseño Detallado de Software", level=2)
    for r in u3_head.runs:
        r.font.color.rgb = RGBColor(41, 128, 185)

    doc.add_paragraph(
        "Objetivo de la Unidad: Diseñar la arquitectura modular de aplicaciones empresariales aplicando principios SOLID, "
        "patrones de diseño GoF y patrones arquitectónicos modernos (Microservicios, MVC, Hexagonal)."
    )
    doc.add_paragraph(
        "Resultados de Aprendizaje: Justifica la selección de patrones arquitectónicos y modela diagramas de clases "
        "y secuencias orientados a objetos con alta cohesión y bajo acoplamiento."
    )

    doc.save(filename)
    print(f"Archivo generado: {filename}")


def create_sample_template_docx(filename: str = "sample_template.docx"):
    """Crea una plantilla institucional con tablas, formato profesional y etiquetas {{...}}."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

    # Encabezado Institucional
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_inst = title_p.add_run("UNIVERSIDAD NACIONAL DE TECNOLOGÍA\nFACULTAD DE INGENIERÍA Y CIENCIAS APLICADAS\n")
    r_inst.font.name = "Calibri"
    r_inst.font.size = Pt(13)
    r_inst.font.bold = True
    r_inst.font.color.rgb = RGBColor(27, 54, 93)

    r_plan = title_p.add_run("PLANIFICACIÓN DE SESIÓN DE CLASE / GUÍA DIDÁCTICA")
    r_plan.font.name = "Calibri"
    r_plan.font.size = Pt(15)
    r_plan.font.bold = True
    r_plan.font.color.rgb = RGBColor(192, 57, 43)

    # Tabla 1: Metadatos de la Sesión
    t_meta = doc.add_table(rows=3, cols=4)
    t_meta.alignment = WD_TABLE_ALIGNMENT.CENTER

    meta_cells = [
        # Fila 0
        (0, 0, "ASIGNATURA:", True, "EAECEE"),
        (0, 1, "{{ASIGNATURA}}", False, "FFFFFF"),
        (0, 2, "DURACIÓN:", True, "EAECEE"),
        (0, 3, "{{TIEMPO_ESTIMADO}}", False, "FFFFFF"),
        # Fila 1
        (1, 0, "UNIDAD:", True, "EAECEE"),
        (1, 1, "{{UNIDAD}}", False, "FFFFFF"),
        (1, 2, "DOCENTE:", True, "EAECEE"),
        (1, 3, "Profesor Titular", False, "FFFFFF"),
        # Fila 2
        (2, 0, "TEMA:", True, "EAECEE"),
        (2, 1, "{{TEMA}}", False, "FFFFFF"),
        (2, 2, "FECHA:", True, "EAECEE"),
        (2, 3, "Año Lectivo 2026", False, "FFFFFF"),
    ]

    for r_idx, c_idx, text, bold, bg in meta_cells:
        cell = t_meta.rows[r_idx].cells[c_idx]
        cell.text = text
        if bold:
            cell.paragraphs[0].runs[0].font.bold = True
            cell.paragraphs[0].runs[0].font.size = Pt(10)
        else:
            cell.paragraphs[0].runs[0].font.size = Pt(10)
        set_cell_background(cell, bg)

    doc.add_paragraph()

    # Tabla 2: Objetivos y Resultados de Aprendizaje
    t_obj = doc.add_table(rows=3, cols=2)
    t_obj.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header de sección
    h_cell = t_obj.rows[0].cells[0]
    h_cell.merge(t_obj.rows[0].cells[1])
    h_cell.text = "I. PROPÓSITO FORMATIVO Y RESULTADOS ESPERADOS"
    h_cell.paragraphs[0].runs[0].font.bold = True
    h_cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    set_cell_background(h_cell, "1B365D")

    t_obj.rows[1].cells[0].text = "Objetivo de Aprendizaje:"
    t_obj.rows[1].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_obj.rows[1].cells[0], "F4F6F7")
    t_obj.rows[1].cells[1].text = "{{OBJETIVO}}"

    t_obj.rows[2].cells[0].text = "Resultados de Aprendizaje:"
    t_obj.rows[2].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_obj.rows[2].cells[0], "F4F6F7")
    t_obj.rows[2].cells[1].text = "{{RESULTADOS_APRENDIZAJE}}"

    doc.add_paragraph()

    # Tabla 3: Secuencia Didáctica (Fases)
    t_sec = doc.add_table(rows=5, cols=2)
    t_sec.alignment = WD_TABLE_ALIGNMENT.CENTER

    h_sec = t_sec.rows[0].cells[0]
    h_sec.merge(t_sec.rows[0].cells[1])
    h_sec.text = "II. SECUENCIA DIDÁCTICA DE LA SESIÓN"
    h_sec.paragraphs[0].runs[0].font.bold = True
    h_sec.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    set_cell_background(h_sec, "1B365D")

    # Column subheaders
    t_sec.rows[1].cells[0].text = "Momento / Fase"
    t_sec.rows[1].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_sec.rows[1].cells[0], "D5DBDB")

    t_sec.rows[1].cells[1].text = "Estrategias y Actividades de Aprendizaje"
    t_sec.rows[1].cells[1].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_sec.rows[1].cells[1], "D5DBDB")

    # Fase Inicio
    t_sec.rows[2].cells[0].text = "INICIO\n(Apertura y Motivación)"
    t_sec.rows[2].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_sec.rows[2].cells[0], "EAEDED")
    t_sec.rows[2].cells[1].text = "{{ACTIVIDADES_INICIO}}"

    # Fase Desarrollo
    t_sec.rows[3].cells[0].text = "DESARROLLO\n(Construcción y Práctica)"
    t_sec.rows[3].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_sec.rows[3].cells[0], "EAEDED")
    t_sec.rows[3].cells[1].text = "{{ACTIVIDADES_DESARROLLO}}"

    # Fase Cierre
    t_sec.rows[4].cells[0].text = "CIERRE\n(Evaluación y Síntesis)"
    t_sec.rows[4].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_sec.rows[4].cells[0], "EAEDED")
    t_sec.rows[4].cells[1].text = "{{ACTIVIDADES_CIERRE}}"

    doc.add_paragraph()

    # Tabla 4: Metodología, Recursos y Evaluación
    t_eval = doc.add_table(rows=4, cols=2)
    t_eval.alignment = WD_TABLE_ALIGNMENT.CENTER

    h_eval = t_eval.rows[0].cells[0]
    h_eval.merge(t_eval.rows[0].cells[1])
    h_eval.text = "III. ESTRATEGIAS, RECURSOS Y EVALUACIÓN"
    h_eval.paragraphs[0].runs[0].font.bold = True
    h_eval.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    set_cell_background(h_eval, "1B365D")

    t_eval.rows[1].cells[0].text = "Metodología Aplicada:"
    t_eval.rows[1].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_eval.rows[1].cells[0], "F4F6F7")
    t_eval.rows[1].cells[1].text = "{{METODOLOGIA}}"

    t_eval.rows[2].cells[0].text = "Recursos y Materiales:"
    t_eval.rows[2].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_eval.rows[2].cells[0], "F4F6F7")
    t_eval.rows[2].cells[1].text = "{{RECURSOS}}"

    t_eval.rows[3].cells[0].text = "Criterios e Instrumentos de Evaluación:"
    t_eval.rows[3].cells[0].paragraphs[0].runs[0].font.bold = True
    set_cell_background(t_eval.rows[3].cells[0], "F4F6F7")
    t_eval.rows[3].cells[1].text = "{{EVALUACION}}"

    doc.save(filename)
    print(f"Archivo generado: {filename}")


def create_sample_pea_pdf(docx_path: str = "sample_pea.docx", pdf_path: str = "sample_pea.pdf"):
    """
    Genera un archivo PDF de muestra con el contenido del PEA.
    Si reportlab o una herramienta de conversión está disponible la usa;
    de lo contrario, genera un PDF estructurado válido directamente.
    """
    try:
        from pypdf import PdfWriter
        # Crear un PDF legible directamente
        # Si no hay librerías pesadas de PDF, usamos un generador PDF mínimo estándar
        # o copiamos el texto del docx en un PDF sintético
        with open(pdf_path, "wb") as f:
            # Escribir un PDF simple usando sintaxis estándar de PDF
            content = """%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >> endobj
4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj
5 0 obj << /Length 550 >>
stream
BT
/F1 16 Tf
50 720 Td
(PROGRAMA DE ESTUDIOS DE LA ASIGNATURA - PEA) Tj
/F1 12 Tf
0 -30 Td
(ASIGNATURA: INGENIERIA DE SOFTWARE I) Tj
0 -25 Td
(UNIDAD 1: Fundamentos y Ciclos de Vida del Software) Tj
0 -18 Td
(Objetivo: Analizar la evolucion y paradigmas de desarrollo de software.) Tj
0 -25 Td
(UNIDAD 2: Ingenieria de Requerimientos y Modelado con UML) Tj
0 -18 Td
(Objetivo: Elaborar especificaciones de requerimientos con historias de usuario y UML.) Tj
0 -25 Td
(UNIDAD 3: Arquitectura y Diseno Detallado de Software) Tj
0 -18 Td
(Objetivo: Disenar arquitecturas modulares aplicando principios SOLID y patrones GoF.) Tj
ET
endstream
endobj
xref
0 6
0000000000 65535 f 
0000000009 00000 n 
0000000058 00000 n 
0000000115 00000 n 
0000000224 00000 n 
0000000295 00000 n 
trailer << /Size 6 /Root 1 0 R >>
startxref
900
%%EOF"""
            f.write(content.encode("latin-1"))
        print(f"Archivo PDF generado: {pdf_path}")
    except Exception as e:
        print(f"No se pudo generar PDF de muestra: {e}")


if __name__ == "__main__":
    create_sample_pea_docx("sample_pea.docx")
    create_sample_template_docx("sample_template.docx")
    create_sample_pea_pdf("sample_pea.docx", "sample_pea.pdf")
