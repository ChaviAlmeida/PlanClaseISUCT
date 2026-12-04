"""
pea_extractor.py
================
Extractor universal de tablas curriculares para Word (.docx), Excel (.xlsx/.xls) y PDF (.pdf).

Soporta:
  - Documentos Word con múltiples tablas (cuando Word divide la tabla por saltos de página).
  - Filas de continuación de texto para RA y Contenidos.
  - Numeración de unidades tanto en números romanos (UNIDAD I, II, III...)
    como en números arábigos (UNIDAD 1, 2, 3...).
  - Extracción fiel de 16 semanas con sus Resultados de Aprendizaje y Contenidos completos.
"""

import io
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

import docx
import openpyxl
from pypdf import PdfReader


def _to_bytes_stream(source: Any) -> io.BytesIO:
    if isinstance(source, bytes):
        return io.BytesIO(source)
    elif hasattr(source, "read"):
        content = source.read()
        stream = io.BytesIO(content)
        if hasattr(source, "seek"):
            source.seek(0)
        return stream
    else:
        return io.BytesIO(Path(source).read_bytes())


# ─────────────────────────────────────────────────────────────────────────────
# 1. PARSER PARA WORD (.DOCX) — MULTI-TABLA Y CONTINUACIONES
# ─────────────────────────────────────────────────────────────────────────────
def _parse_docx(stream: io.BytesIO) -> Dict[str, Any]:
    doc = docx.Document(stream)
    if not doc.tables:
        raise ValueError("El archivo Word no contiene tablas curriculares.")

    units_dict: Dict[str, List[str]] = {}
    weeks: Dict[int, Dict[str, Any]] = {}
    current_unit = "UNIDAD GENERAL"
    last_w_num: Optional[int] = None

    # Procesar TODAS las tablas del documento en secuencia
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if not cells or not any(cells):
                continue

            c0 = cells[0] if len(cells) > 0 else ""
            c1 = cells[1] if len(cells) > 1 else ""
            c2 = cells[2] if len(cells) > 2 else ""

            # Omitir filas de encabezado repetidas (ej. 'Semana', 'Resultados de aprendizaje')
            if c0.lower().startswith("semana") and "resultado" in c1.lower():
                continue

            # Detectar fila de Unidad (c0 o c1 contiene 'UNIDAD <romano|arabe>')
            unit_candidate = None
            if re.match(r"^UNIDAD\s+[IVXLCDM0-9]+", c0, re.IGNORECASE):
                unit_candidate = c0.strip()
            elif not c0 and re.match(r"^UNIDAD\s+[IVXLCDM0-9]+", c1, re.IGNORECASE):
                unit_candidate = c1.strip()

            if unit_candidate:
                current_unit = unit_candidate
                if current_unit not in units_dict:
                    units_dict[current_unit] = []
                last_w_num = None
            # Detectar fila de Semana (número 1 a 16)
            elif c0.isdigit():
                w_num = int(c0)
                ra_sem = c1.strip()
                cont_sem = c2.strip()

                weeks[w_num] = {
                    "unit": current_unit,
                    "ra_semana": ra_sem,
                    "contenidos": cont_sem,
                }
                last_w_num = w_num
            # Fila de continuación (cuando c0 está vacía pero pertenece a la semana anterior)
            elif not c0 and last_w_num is not None:
                if c1:
                    sep = " " if weeks[last_w_num]["ra_semana"] else ""
                    weeks[last_w_num]["ra_semana"] += sep + c1.strip()
                if c2:
                    sep = " " if weeks[last_w_num]["contenidos"] else ""
                    weeks[last_w_num]["contenidos"] += sep + c2.strip()

    # Consolidar RAs por unidad
    for w_num in sorted(weeks.keys()):
        w_info = weeks[w_num]
        u = w_info["unit"]
        ra = w_info["ra_semana"]
        if u not in units_dict:
            units_dict[u] = []
        if ra and ra not in units_dict[u]:
            units_dict[u].append(ra)

    return _build_structure(units_dict, weeks)


# ─────────────────────────────────────────────────────────────────────────────
# 2. PARSER PARA EXCEL (.XLSX, .XLS)
# ─────────────────────────────────────────────────────────────────────────────
def _parse_excel(stream: io.BytesIO) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(stream, data_only=True)
    ws = wb.active

    units_dict: Dict[str, List[str]] = {}
    weeks: Dict[int, Dict[str, Any]] = {}
    current_unit = "UNIDAD GENERAL"
    last_w_num: Optional[int] = None

    for row in ws.iter_rows(values_only=True):
        if not row or not any(row):
            continue

        c0 = str(row[0]).strip().replace("\n", " ") if row[0] is not None else ""
        c1 = str(row[1]).strip().replace("\n", " ") if len(row) > 1 and row[1] is not None else ""
        c2 = str(row[2]).strip().replace("\n", " ") if len(row) > 2 and row[2] is not None else ""

        if c0.lower().startswith("semana") and "resultado" in c1.lower():
            continue

        unit_candidate = None
        if re.match(r"^UNIDAD\s+[IVXLCDM0-9]+", c0, re.IGNORECASE):
            unit_candidate = c0
        elif not c0 and re.match(r"^UNIDAD\s+[IVXLCDM0-9]+", c1, re.IGNORECASE):
            unit_candidate = c1

        if unit_candidate:
            current_unit = unit_candidate
            if current_unit not in units_dict:
                units_dict[current_unit] = []
            last_w_num = None
        elif c0.isdigit():
            w_num = int(c0)
            ra_sem = c1.strip()
            cont_sem = c2.strip()

            weeks[w_num] = {
                "unit": current_unit,
                "ra_semana": ra_sem,
                "contenidos": cont_sem,
            }
            last_w_num = w_num
        elif not c0 and last_w_num is not None:
            if c1:
                sep = " " if weeks[last_w_num]["ra_semana"] else ""
                weeks[last_w_num]["ra_semana"] += sep + c1.strip()
            if c2:
                sep = " " if weeks[last_w_num]["contenidos"] else ""
                weeks[last_w_num]["contenidos"] += sep + c2.strip()

    for w_num in sorted(weeks.keys()):
        w_info = weeks[w_num]
        u = w_info["unit"]
        ra = w_info["ra_semana"]
        if u not in units_dict:
            units_dict[u] = []
        if ra and ra not in units_dict[u]:
            units_dict[u].append(ra)

    return _build_structure(units_dict, weeks)


# ─────────────────────────────────────────────────────────────────────────────
# 3. PARSER PARA PDF (.PDF)
# ─────────────────────────────────────────────────────────────────────────────
def _parse_pdf(stream: io.BytesIO) -> Dict[str, Any]:
    reader = PdfReader(stream)
    full_text = "\n".join(page.extract_text() or "" for page in reader.pages)

    units_dict: Dict[str, List[str]] = {}
    weeks: Dict[int, Dict[str, Any]] = {}
    current_unit = "UNIDAD GENERAL"

    lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

    i = 0
    while i < len(lines):
        line = lines[i]

        # Detección de Unidad (romano o arábigo)
        if re.match(r"^UNIDAD\s+[IVXLCDM0-9]+", line, re.IGNORECASE):
            current_unit = line
            if current_unit not in units_dict:
                units_dict[current_unit] = []
            i += 1
            continue

        # Detección de número de semana solo en la línea
        m_week = re.match(r"^(\d{1,2})$", line)
        if m_week:
            w_num = int(m_week.group(1))
            if 1 <= w_num <= 16:
                ra_parts = []
                cont_parts = []
                i += 1
                while i < len(lines) and not re.match(r"^(\d{1,2})$", lines[i]) and not re.match(r"^UNIDAD\s+[IVXLCDM0-9]+", lines[i], re.IGNORECASE):
                    sub = lines[i]
                    if len(ra_parts) < 3 and not any(k in sub.lower() for k in ["horas", "página", "evaluación"]):
                        ra_parts.append(sub)
                    else:
                        cont_parts.append(sub)
                    i += 1

                ra_text = " ".join(ra_parts).strip()
                cont_text = " ".join(cont_parts[:4]).strip() if cont_parts else ra_text

                weeks[w_num] = {
                    "unit": current_unit,
                    "ra_semana": ra_text,
                    "contenidos": cont_text,
                }
                if current_unit not in units_dict:
                    units_dict[current_unit] = []
                if ra_text and ra_text not in units_dict[current_unit]:
                    units_dict[current_unit].append(ra_text)
                continue

        i += 1

    return _build_structure(units_dict, weeks)


# ─────────────────────────────────────────────────────────────────────────────
# CONSTRUCTOR COMÚN DE ESTRUCTURA Y RESUMEN CONSOLIDADO
# ─────────────────────────────────────────────────────────────────────────────
def _build_structure(units_dict: Dict[str, List[str]], weeks: Dict[int, Dict[str, Any]]) -> Dict[str, Any]:
    units_list = []
    for utitle, ras in units_dict.items():
        if len(ras) > 1:
            consolidated = " ".join(f"{i+1}. {r}" for i, r in enumerate(ras))
        elif len(ras) == 1:
            consolidated = ras[0]
        else:
            consolidated = f"Contenidos y competencias de {utitle}"

        units_list.append({
            "title": utitle,
            "ra_text": consolidated,
            "ra_list": ras,
        })

    return {
        "units": units_list,
        "weeks": weeks,
    }


def parse_curricular_document(file_source: Any, filename: str) -> Dict[str, Any]:
    """
    Punto de entrada universal para procesar tablas curriculares desde
    Word (.docx), Excel (.xlsx, .xls) o PDF (.pdf).
    """
    stream = _to_bytes_stream(file_source)
    fn = filename.lower()

    if fn.endswith(".docx"):
        return _parse_docx(stream)
    elif fn.endswith((".xlsx", ".xls")):
        return _parse_excel(stream)
    elif fn.endswith(".pdf"):
        return _parse_pdf(stream)
    else:
        raise ValueError(f"Formato no soportado: '{filename}'. Debe ser .docx, .xlsx o .pdf")
