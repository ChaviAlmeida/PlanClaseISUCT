"""
Suite de pruebas automatizadas para verificar:
1. Extracción de PEA en formato Word (.docx) y PDF (.pdf)
2. Detección y segmentación selectiva de unidades a Markdown
3. Generación y reemplazo de etiquetas en plantilla Word (.docx)
4. Limpieza de respuestas JSON de la IA
"""

import os
import io
import sys
import docx

# Configurar stdout en utf-8 para compatibilidad con consola Windows
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from pea_parser import parse_pea_file, detect_units, extract_unit_content
from doc_generator import generate_class_plan_docx
from gemini_service import clean_json_response


def test_docx_parsing():
    print("--- [TEST 1] Extracción de PEA Word (.docx) ---")
    with open("sample_pea.docx", "rb") as f:
        md = parse_pea_file(f, "sample_pea.docx")

    assert len(md) > 100, "El texto Markdown extraído del docx es demasiado corto."
    assert "PROGRAMA DE ESTUDIOS" in md or "INGENIERÍA DE SOFTWARE" in md, "Faltan contenidos clave en el Markdown."
    print("✅ Markdown extraído correctamente del DOCX. Longitud:", len(md))

    units = detect_units(md)
    print("Unidades detectadas:", [u["title"] for u in units])
    assert len(units) >= 3, f"Se esperaban al menos 3 unidades, detectadas: {len(units)}"
    print("✅ Detección de unidades en DOCX exitosa.")

    # Prueba de segmentación
    unit_content = extract_unit_content(md, units[0]["title"], units)
    assert len(unit_content) > 50, "El recorte de la unidad 1 está vacío."
    assert units[0]["title"] in unit_content, "El título de la unidad 1 no está en el recorte."
    print("✅ Segmentación selectiva de la Unidad 1 exitosa. Longitud:", len(unit_content))


def test_pdf_parsing():
    print("\n--- [TEST 2] Extracción de PEA PDF (.pdf) ---")
    if not os.path.exists("sample_pea.pdf"):
        print("⚠️ Archivo sample_pea.pdf no encontrado, omitiendo test de PDF.")
        return

    with open("sample_pea.pdf", "rb") as f:
        md = parse_pea_file(f, "sample_pea.pdf")

    assert len(md) > 50, "El texto extraído del PDF está vacío o corrupto."
    print("✅ Texto extraído correctamente del PDF. Longitud:", len(md))

    units = detect_units(md)
    print("Unidades detectadas en PDF:", [u["title"] for u in units])
    assert len(units) >= 1, "No se detectaron unidades en el PDF."
    print("✅ Detección de unidades en PDF exitosa.")


def test_doc_generation():
    print("\n--- [TEST 3] Maquetación y reemplazo de etiquetas en plantilla Word ---")
    mock_ai_data = {
        "ASIGNATURA": "INGENIERÍA DE SOFTWARE I",
        "UNIDAD": "UNIDAD 1: Fundamentos y Ciclos de Vida del Software",
        "TEMA": "Metodologías Ágiles: Scrum y Sprint Planning",
        "OBJETIVO": "Diseñar un backlog priorizado y simular un Sprint Planning aplicando los principios del Manifiesto Ágil.",
        "RESULTADOS_APRENDIZAJE": "El estudiante formula historias de usuario con criterios de aceptación e integra tableros Kanban/Scrum.",
        "CONTENIDOS": "1. Manifiesto Ágil y valores\n2. Roles Scrum: Product Owner, Scrum Master y Developers\n3. Eventos y artefactos Scrum",
        "ACTIVIDADES_INICIO": "• Dinámica de activación de saberes previos con Mentimeter (15 min)\n• Presentación del reto de desarrollo de software",
        "ACTIVIDADES_DESARROLLO": "• Exposición dialogada sobre roles y eventos Scrum (30 min)\n• Taller práctico grupal de redacción de historias de usuario (45 min)",
        "ACTIVIDADES_CIERRE": "• Puesta en común y retrospectiva formativa tipo Kahoot (15 min)\n• Conclusiones y asignación de lectura preparatoria",
        "ACTIVIDADES": "Inicio: Dinámica Mentimeter\nDesarrollo: Taller Scrum\nCierre: Kahoot",
        "METODOLOGIA": "Aprendizaje Basado en Proyectos (ABP) y Aprendizaje Colaborativo",
        "RECURSOS": "Proyector multimedia, pizarra virtual Miro, plantillas de historias de usuario, Jira/Trello",
        "EVALUACION": "Rúbrica de evaluación para historias de usuario y lista de cotejo de participación colaborativa",
        "TIEMPO_ESTIMADO": "2 horas pedagógicas (90 minutos)"
    }

    with open("sample_template.docx", "rb") as f:
        template_bytes = f.read()

    output_stream = generate_class_plan_docx(template_bytes, mock_ai_data)
    assert output_stream is not None, "El stream resultante no debe ser None."

    # Guardar para inspección
    output_filename = "test_output_plan.docx"
    with open(output_filename, "wb") as f:
        f.write(output_stream.getvalue())

    # Reabrir el docx generado y verificar que las etiquetas fueron reemplazadas
    doc = docx.Document(output_filename)
    full_text_doc = []
    for p in doc.paragraphs:
        full_text_doc.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                full_text_doc.append(cell.text)

    combined_text = "\n".join(full_text_doc)
    assert "INGENIERÍA DE SOFTWARE I" in combined_text, "La asignatura no fue inyectada."
    assert "Metodologías Ágiles: Scrum y Sprint Planning" in combined_text, "El tema no fue inyectado."
    assert "Diseñar un backlog priorizado" in combined_text, "El objetivo no fue inyectado."
    assert "• Dinámica de activación de saberes previos" in combined_text, "Las actividades no fueron inyectadas."
    
    # Comprobar que no quedaron etiquetas sin reemplazar
    assert "{{OBJETIVO}}" not in combined_text, "La etiqueta {{OBJETIVO}} quedó sin reemplazar."
    assert "{{ASIGNATURA}}" not in combined_text, "La etiqueta {{ASIGNATURA}} quedó sin reemplazar."
    assert "{{TEMA}}" not in combined_text, "La etiqueta {{TEMA}} quedó sin reemplazar."

    print("✅ Todas las etiquetas fueron reemplazadas limpiamente en párrafos y tablas sin romper el documento.")


def test_json_cleaner():
    print("\n--- [TEST 4] Limpieza y validación de respuesta JSON de la IA ---")
    sample_raw_llm = '```json\n{"OBJETIVO": "Comprender los principios de Scrum", "ACTIVIDADES": "Taller grupal"}\n```'
    parsed = clean_json_response(sample_raw_llm)
    assert parsed["OBJETIVO"] == "Comprender los principios de Scrum"
    print("✅ Parseo de JSON con delimitadores de bloque markdown exitoso.")


if __name__ == "__main__":
    test_docx_parsing()
    test_pdf_parsing()
    test_doc_generation()
    test_json_cleaner()
    print("\n🎉 ¡TODOS LOS TESTS PASARON EXITOSAMENTE!")
