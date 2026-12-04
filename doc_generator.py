"""
Módulo para maquetación y generación de documentos Word (.docx).
Permite abrir una plantilla institucional con etiquetas tipo {{ETIQUETA}} o <<ETIQUETA>>,
reemplazando los marcadores sin alterar fuentes, estilos, tablas, bordes ni logotipos.
"""

import io
import re
from typing import Dict, Any, Union
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def replace_tags_in_paragraph(paragraph, replacements: Dict[str, str]) -> bool:
    """
    Reemplaza etiquetas en un párrafo preservando el formato original del texto (runs).
    Maneja el problema común en python-docx donde las etiquetas como {{OBJETIVO}}
    se fragmentan en múltiples runs internos (<w:r>).
    """
    full_text = paragraph.text
    if not full_text:
        return False

    has_changed = False

    # Verificar si alguna etiqueta está presente en el párrafo
    matching_tags = [tag for tag in replacements if tag in full_text]
    if not matching_tags:
        return False

    # Intentar primero reemplazo directo run por run si el tag está completo en un solo run
    for run in paragraph.runs:
        for tag in matching_tags:
            if tag in run.text:
                run.text = run.text.replace(tag, replacements[tag])
                has_changed = True

    # Actualizar full_text tras reemplazo directo
    full_text = paragraph.text
    remaining_tags = [tag for tag in replacements if tag in full_text]

    # Si quedan etiquetas partidas entre múltiples runs, reconstruir preservando el estilo
    if remaining_tags:
        for tag, replacement in replacements.items():
            if tag in full_text:
                full_text = full_text.replace(tag, replacement)
                has_changed = True

        if paragraph.runs:
            # Preservar las propiedades del primer run
            first_run = paragraph.runs[0]
            first_run.text = full_text

            # Vaciar los runs restantes para no duplicar el texto
            for run in paragraph.runs[1:]:
                run.text = ""
        else:
            paragraph.text = full_text

    return has_changed


def replace_tags_in_table(table, replacements: Dict[str, str]) -> int:
    """
    Recorre recursivamente todas las celdas de una tabla (incluyendo tablas anidadas)
    y reemplaza las etiquetas en cada párrafo.
    """
    changes_count = 0
    for row in table.rows:
        for cell in row.cells:
            # Párrafos de la celda
            for paragraph in cell.paragraphs:
                if replace_tags_in_paragraph(paragraph, replacements):
                    changes_count += 1
            # Tablas anidadas dentro de la celda
            for nested_table in cell.tables:
                changes_count += replace_tags_in_table(nested_table, replacements)
    return changes_count


def replace_tags_in_document(doc: Document, replacements: Dict[str, str]) -> int:
    """
    Aplica los reemplazos en todo el documento:
    - Párrafos del cuerpo principal.
    - Tablas y celdas.
    - Encabezados y pies de página de todas las secciones.
    """
    changes = 0

    # 1. Párrafos del cuerpo principal
    for paragraph in doc.paragraphs:
        if replace_tags_in_paragraph(paragraph, replacements):
            changes += 1

    # 2. Tablas del cuerpo principal
    for table in doc.tables:
        changes += replace_tags_in_table(table, replacements)

    # 3. Encabezados y pies de página
    for section in doc.sections:
        # Header
        header = section.header
        if header:
            for p in header.paragraphs:
                if replace_tags_in_paragraph(p, replacements):
                    changes += 1
            for t in header.tables:
                changes += replace_tags_in_table(t, replacements)

        # Footer
        footer = section.footer
        if footer:
            for p in footer.paragraphs:
                if replace_tags_in_paragraph(p, replacements):
                    changes += 1
            for t in footer.tables:
                changes += replace_tags_in_table(t, replacements)

    return changes


def normalize_replacements(data: Dict[str, Any]) -> Dict[str, str]:
    """
    Normaliza el diccionario de datos generado por la IA para soportar
    diferentes convenciones de etiquetas en la plantilla Word:
    - {{CLAVE}}
    - <<CLAVE>>
    - [CLAVE]
    - Variaciones mayúsculas / minúsculas.
    """
    normalized = {}

    for k, v in data.items():
        if v is None:
            v_str = ""
        elif isinstance(v, list):
            # Si es una lista de ítems o actividades, formatear como viñetas limpias
            v_str = "\n".join(f"• {item}" if not str(item).startswith("•") else str(item) for item in v)
        elif isinstance(v, dict):
            # Si es un sub-diccionario, formatear clave-valor
            v_str = "\n".join(f"{sub_k}: {sub_v}" for sub_k, sub_v in v.items())
        else:
            v_str = str(v).strip()

        key_clean = k.strip().upper().replace(" ", "_")

        # Generar las variantes más habituales de etiquetas
        variants = [
            f"{{{{{key_clean}}}}}",              # {{OBJETIVO}}
            f"{{{{{key_clean.lower()}}}}}",      # {{objetivo}}
            f"<<{key_clean}>>",                  # <<OBJETIVO>>
            f"<<{key_clean.lower()}>>",          # <<objetivo>>
            f"[{key_clean}]",                    # [OBJETIVO]
            f"{{{key_clean}}}",                  # {OBJETIVO}
        ]

        for var in variants:
            normalized[var] = v_str

    return normalized


def generate_class_plan_docx(
    template_source: Union[str, bytes, io.BytesIO],
    ai_data: Dict[str, Any]
) -> io.BytesIO:
    """
    Carga la plantilla .docx, reemplaza todas las etiquetas con los datos pedagógicos
    generados por la IA y retorna un stream io.BytesIO listo para descargar.
    """
    if isinstance(template_source, bytes):
        stream = io.BytesIO(template_source)
    elif hasattr(template_source, "read"):
        content = template_source.read()
        stream = io.BytesIO(content)
        if hasattr(template_source, "seek"):
            template_source.seek(0)
    else:
        with open(template_source, "rb") as f:
            stream = io.BytesIO(f.read())

    doc = Document(stream)
    replacements = normalize_replacements(ai_data)

    # Ejecutar reemplazo en todo el documento
    replace_tags_in_document(doc, replacements)

    # Guardar en memoria
    output_stream = io.BytesIO()
    doc.save(output_stream)
    output_stream.seek(0)

    return output_stream
