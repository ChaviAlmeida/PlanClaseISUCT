"""
Módulo de extracción y procesamiento de documentos PEA (Proceso de Enseñanza-Aprendizaje).
Soporta archivos Word (.docx), PDF (.pdf) y Excel (.xlsx), convirtiéndolos a Markdown
estructurado y permitiendo la extracción de contenidos semanales o por unidades.
"""

import io
import re
import unicodedata
from pathlib import Path
from typing import List, Dict, Any, Tuple, Optional
import mammoth
from docx import Document
from pypdf import PdfReader
import openpyxl


def extract_text_from_docx(file_source: Any) -> str:
    """Extrae el contenido de un archivo Word (.docx) y lo convierte a formato Markdown."""
    if isinstance(file_source, bytes):
        stream = io.BytesIO(file_source)
    elif hasattr(file_source, "read"):
        content = file_source.read()
        stream = io.BytesIO(content)
        if hasattr(file_source, "seek"):
            file_source.seek(0)
    else:
        with open(file_source, "rb") as f:
            stream = io.BytesIO(f.read())

    markdown_result = ""
    try:
        result = mammoth.convert_to_markdown(stream)
        markdown_result = result.value.strip()
    except Exception:
        markdown_result = ""

    if not markdown_result or len(markdown_result) < 50:
        stream.seek(0)
        doc = Document(stream)
        lines = []
        for p in doc.paragraphs:
            text = p.text.strip()
            if not text:
                continue
            if p.style.name.startswith("Heading 1"):
                lines.append(f"# {text}")
            elif p.style.name.startswith("Heading 2"):
                lines.append(f"## {text}")
            elif p.style.name.startswith("Heading 3"):
                lines.append(f"### {text}")
            else:
                lines.append(text)

        for table in doc.tables:
            lines.append("\n--- [TABLA] ---")
            for row in table.rows:
                row_cells = [cell.text.replace("\n", " ").strip() for cell in row.cells]
                clean_row = " | ".join(row_cells)
                if clean_row.strip():
                    lines.append(f"| {clean_row} |")
            lines.append("----------------\n")

        markdown_result = "\n\n".join(lines)

    return clean_markdown(markdown_result)


def extract_text_from_pdf(file_source: Any) -> str:
    """Extrae el contenido de un archivo PDF (.pdf) y lo formatea como Markdown estructurado."""
    if isinstance(file_source, bytes):
        stream = io.BytesIO(file_source)
    elif hasattr(file_source, "read"):
        content = file_source.read()
        stream = io.BytesIO(content)
        if hasattr(file_source, "seek"):
            file_source.seek(0)
    else:
        with open(file_source, "rb") as f:
            stream = io.BytesIO(f.read())

    reader = PdfReader(stream)
    pages_text = []

    unit_header_pattern = re.compile(
        r"^(unidad|tema|m[oó]dulo|cap[ií]tulo|bloque|semana)\s+([0-9ivxldcm]+|\d+)",
        re.IGNORECASE
    )

    for i, page in enumerate(reader.pages):
        text = page.extract_text()
        if not text:
            continue

        lines = [line.strip() for line in text.splitlines() if line.strip()]
        page_lines = []

        for line in lines:
            if unit_header_pattern.match(line):
                page_lines.append(f"\n## {line}\n")
            elif line.isupper() and len(line) < 60 and not line.isdigit():
                page_lines.append(f"\n### {line}\n")
            else:
                page_lines.append(line)

        pages_text.append("\n".join(page_lines))

    full_text = "\n\n".join(pages_text)
    return clean_markdown(full_text)


def extract_text_from_excel(file_source: Any) -> str:
    """Extrae el contenido de un archivo Excel (.xlsx / .xls) convirtiéndolo a Markdown estructurado."""
    if isinstance(file_source, bytes):
        stream = io.BytesIO(file_source)
    elif hasattr(file_source, "read"):
        content = file_source.read()
        stream = io.BytesIO(content)
        if hasattr(file_source, "seek"):
            file_source.seek(0)
    else:
        with open(file_source, "rb") as f:
            stream = io.BytesIO(f.read())

    wb = openpyxl.load_workbook(stream, data_only=True)
    md_sheets = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines = [f"## HOJA: {sheet_name}\n"]
        for row in ws.iter_rows(values_only=True):
            # Filtrar filas vacías
            row_vals = [str(v).replace("\n", " ").strip() if v is not None else "" for v in row]
            if any(row_vals):
                lines.append("| " + " | ".join(row_vals) + " |")

        md_sheets.append("\n".join(lines))

    full_text = "\n\n".join(md_sheets)
    return clean_markdown(full_text)


def clean_markdown(text: str) -> str:
    """Limpia el texto Markdown eliminando saltos y espacios excesivos."""
    if not text:
        return ""
    cleaned = re.sub(r"\n{3,}", "\n\n", text)
    cleaned = re.sub(r"[ \t]+", " ", cleaned)
    return cleaned.strip()


def parse_pea_file(file_source: Any, filename: str) -> str:
    """
    Punto de entrada unificado para procesar un archivo PEA en Word (.docx),
    PDF (.pdf) o Excel (.xlsx). Retorna Markdown estructurado.
    """
    fn = filename.lower()
    if fn.endswith(".docx"):
        return extract_text_from_docx(file_source)
    elif fn.endswith(".pdf"):
        return extract_text_from_pdf(file_source)
    elif fn.endswith(".xlsx") or fn.endswith(".xls"):
        return extract_text_from_excel(file_source)
    elif fn.endswith(".md") or fn.endswith(".txt"):
        if isinstance(file_source, bytes):
            return file_source.decode("utf-8", errors="ignore")
        elif hasattr(file_source, "read"):
            content = file_source.read()
            if isinstance(content, bytes):
                return content.decode("utf-8", errors="ignore")
            return content
        else:
            with open(file_source, "r", encoding="utf-8", errors="ignore") as f:
                return f.read()
    else:
        raise ValueError(f"Formato no soportado para '{filename}'. Debe ser .docx, .pdf o .xlsx.")


def detect_subject(markdown_text: str, filename: str) -> str:
    """Obtiene la asignatura de la cabecera del PEA o de un nombre con código curricular."""
    course_code = r"[A-Z]{2,10}-\d{2,5}"
    for line in markdown_text.splitlines()[:30]:
        text = line.strip().lstrip("#| ").replace("**", "")
        match = re.match(
            rf"(?:asignatura\s*(?::\s*\|?|\|)\s*|{course_code}\s*:\s*)([^|\s][^|]*)",
            text, re.IGNORECASE,
        )
        if match:
            return match.group(1).strip()

    stem = Path(filename).stem
    match = re.fullmatch(rf"{course_code}[\s_–—:]+(.+)", stem, re.IGNORECASE)
    if not match:
        return ""
    return re.sub(r"\s+(?:resumen(?:\s+old)?|old)\s*$", "", match.group(1), flags=re.IGNORECASE).strip()


def extract_word_week_requirements(content: bytes) -> Dict[int, Dict[str, str]]:
    """Lee las columnas curriculares de las tablas Word sin perder sus celdas."""
    weeks: Dict[int, Dict[str, str]] = {}
    for table in Document(io.BytesIO(content)).tables:
        columns: Dict[str, int] = {}
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            labels = [
                " ".join("".join(char for char in unicodedata.normalize("NFD", cell.casefold())
                                 if not unicodedata.combining(char)).split())
                for cell in cells
            ]
            if "semana" in labels:
                columns = {"semana": labels.index("semana")}
                for index, label in enumerate(labels):
                    if label.startswith("resultado") and "aprendizaje" in label:
                        columns["resultado"] = index
                    elif label.startswith(("contenido", "temas y subtemas")):
                        columns["temas"] = index
                    elif label.startswith("actividad"):
                        if "docencia" in label:
                            columns["docencia"] = index
                        elif "practica" in label:
                            columns["practica"] = index
                        elif "autonom" in label:
                            columns["autonoma"] = index
                    elif label.startswith("evidencia"):
                        columns["evidencia"] = index
                continue
            if not {"semana", "resultado", "temas"} <= columns.keys() or max(columns.values()) >= len(cells):
                continue
            match = re.fullmatch(r"(?:semana\s+)?(0?[1-9]|1[0-6])", cells[columns["semana"]], re.IGNORECASE)
            if not match:
                continue
            week = int(match.group(1))
            requirements = {key: cells[index] for key, index in columns.items() if key != "semana" and cells[index]}
            if not {"resultado", "temas"} <= requirements.keys():
                continue
            if week in weeks and weeks[week] != requirements:
                return {}  # Las dos filas de la misma semana no se pueden asignar sin ambigüedad.
            weeks[week] = requirements
    return weeks


def detect_units(markdown_text: str) -> List[Dict[str, Any]]:
    """Detecta las unidades, temas o semanas en el documento PEA."""
    pattern = re.compile(
        r"(?:^|\n)(#{1,4}\s*)?((?:UNIDAD|TEMA|M[ÓO]DULO|BLOQUE|CAP[ÍI]TULO)\s+([0-9IVXLCDM]+|\d+)(?:[\.\:\-–\s]+([^\n\r\|]+))?)",
        re.IGNORECASE
    )

    matches = list(pattern.finditer(markdown_text))
    units = []
    seen = set()

    for m in matches:
        raw_title = m.group(2).strip()
        cleaned_title = re.sub(r"\s+", " ", raw_title).strip("-–:.")
        norm_key = cleaned_title.lower()
        if norm_key in seen:
            continue
        seen.add(norm_key)

        units.append({
            "id": len(units) + 1,
            "title": cleaned_title,
            "start_idx": m.start(),
        })

    if not units:
        h_pattern = re.compile(r"(?:^|\n)(#{1,2}\s+([^\n\r]+))")
        for m in h_pattern.finditer(markdown_text):
            raw_title = m.group(2).strip()
            if len(raw_title) > 3 and not raw_title.lower().startswith("tabla"):
                units.append({
                    "id": len(units) + 1,
                    "title": raw_title,
                    "start_idx": m.start(),
                })

    return units


def extract_unit_content(markdown_text: str, selected_unit_title: str, all_units: List[Dict[str, Any]]) -> str:
    """Extrae exclusivamente el fragmento de la unidad seleccionada."""
    if not all_units:
        return markdown_text[:15000]

    target_idx = -1
    for i, u in enumerate(all_units):
        if u["title"].strip().lower() == selected_unit_title.strip().lower():
            target_idx = i
            break

    if target_idx == -1:
        for i, u in enumerate(all_units):
            if selected_unit_title.strip().lower() in u["title"].strip().lower():
                target_idx = i
                break

    if target_idx == -1:
        return markdown_text[:12000]

    current_unit = all_units[target_idx]
    start_pos = current_unit["start_idx"]
    end_pos = all_units[target_idx + 1]["start_idx"] if target_idx + 1 < len(all_units) else len(markdown_text)

    unit_text = markdown_text[start_pos:end_pos].strip()

    first_unit_start = all_units[0]["start_idx"]
    global_context = ""
    if first_unit_start > 50:
        global_context = markdown_text[:first_unit_start].strip()
        if len(global_context) > 2000:
            global_context = global_context[:2000] + "\n...[Contexto general]..."

    if global_context:
        return f"### DATOS GENERALES DEL PEA:\n{global_context}\n\n--- SECCIÓN A PLANIFICAR ---\n{unit_text}"
    return unit_text
