"""
Módulo para maquetación y generación del Plan de Clase Semestral (16 semanas / 4 meses) en Excel.
Abre la plantilla oficial (Plantilla.xlsx), clona la hoja en 'MES 1', 'MES 2', 'MES 3' y 'MES 4',
sustituye las etiquetas semanales y valores de las 16 semanas, y preserva los catálogos intactos.
"""

import io
import os
import sys
import re
from textwrap import wrap
from typing import Dict, Any, Optional, List
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.hyperlink import Hyperlink
from catalog_service import get_catalogs


def normalize_tag_key(k: str) -> str:
    """Normaliza claves para comparar sin tildes ni guiones."""
    k_norm = k.strip().lower()
    k_norm = k_norm.replace("é", "e").replace("í", "i").replace("á", "a").replace("ó", "o").replace("ú", "u")
    k_norm = k_norm.replace("-", "_")
    return k_norm


def build_tag_lookup(ai_data: Dict[str, Any]) -> Dict[str, str]:
    """Construye un mapa de búsqueda flexible para todas las variantes posibles de etiquetas."""
    lookup = {}

    for raw_k, val in ai_data.items():
        if val is None:
            val_str = ""
        elif isinstance(val, list):
            val_str = "\n".join(str(item) for item in val)
        else:
            val_str = str(val).strip()

        clean_k = raw_k.strip()

        lookup[f"{{{{{clean_k}}}}}"] = val_str
        lookup[f"{{{{{clean_k.lower()}}}}}"] = val_str
        lookup[f"{{{{{clean_k.upper()}}}}}"] = val_str

        if "_" in clean_k:
            hyphen_k = clean_k.replace("_", "-")
            lookup[f"{{{{{hyphen_k}}}}}"] = val_str
            lookup[f"{{{{{hyphen_k.lower()}}}}}"] = val_str
        if "-" in clean_k:
            underscore_k = clean_k.replace("-", "_")
            lookup[f"{{{{{underscore_k}}}}}"] = val_str
            lookup[f"{{{{{underscore_k.lower()}}}}}"] = val_str

        if "metodo" in clean_k.lower():
            accent_k = re.sub(r"metodo", "método", clean_k, flags=re.IGNORECASE)
            no_accent_k = re.sub(r"método", "metodo", clean_k, flags=re.IGNORECASE)
            lookup[f"{{{{{accent_k}}}}}"] = val_str
            lookup[f"{{{{{no_accent_k}}}}}"] = val_str

    return lookup


ACTIVITY_ROWS = (29, 46, 63, 80)
ADMINISTRATIVE_CELLS = {
    "carrera": "C2",
    "asignatura": "E2",
    "docente": "C3",
    "horas_semanales": "E3",
    "titulo_3": "C4",
    "titulo_4": "E4",
    "periodo_lectivo": "C5",
    "periodo_academico": "E5",
    "paralelo": "C6",
    "jornada": "E6",
    "tutoria_lugar": "C83",
    "tutoria_horario": "E83",
    "aprobado_por": "D89",
}


def populate_month_sheet(
    ws,
    month_number: int,
    month_ai_data: Dict[str, Any],
    metadata: Optional[Dict[str, Any]] = None,
    valores_dict: Optional[Dict[str, str]] = None,
    *,
    clear_administrative: bool = False,
):
    """
    Rellena una hoja mensual (clonada de PLAN MENSUAL) para el mes indicado (1, 2, 3 o 4).
    Calcula las semanas correspondientes:
    - Mes 1: Semanas 1 a 4
    - Mes 2: Semanas 5 a 8
    - Mes 3: Semanas 9 a 12
    - Mes 4: Semanas 13 a 16
    """
    start_w = (month_number - 1) * 4 + 1
    w_indices = [start_w, start_w + 1, start_w + 2, start_w + 3]

    # 1. Actualizar título principal
    ws["B1"].value = f"PLANIFICACIÓN MENSUAL - MES {month_number} (SEMANAS {start_w} A {start_w + 3})"

    # 2. Actualizar encabezados de semanas en filas 8, 12 y 85 (Observaciones)
    cols = ["B", "C", "D", "E"]
    for idx, col in enumerate(cols):
        w_num = w_indices[idx]
        ws[f"{col}8"].value = f"SEMANA {w_num}"
        ws[f"{col}12"].value = f"SEMANA {w_num}"
        ws[f"{col}85"].value = f"SEMANA {w_num}"

        # 3. Asignar Valores institucionales de la semana desde el catálogo
        if valores_dict:
            w_key = f"SEMANA {w_num:02d}"
            if w_key in valores_dict:
                ws[f"{col}13"].value = valores_dict[w_key]

    # Limpiar observación de inducción en fila 86 si no es el Mes 1
    if month_number > 1:
        if ws["B86"].value and "inicio de semestre" in str(ws["B86"].value).lower():
            ws["B86"].value = None

    # 4. Actualizar títulos de bloques semanales
    block_rows = [14, 31, 48, 65]
    for idx, r in enumerate(block_rows):
        w_num = w_indices[idx]
        val = str(ws.cell(row=r, column=2).value or "")
        if "SEMANA" in val.upper():
            ws.cell(row=r, column=2).value = f"SEMANA {w_num}"

    # 5. Sustituir todas las 52 etiquetas de las 4 semanas
    tag_lookup = build_tag_lookup(month_ai_data)
    tag_pattern = re.compile(r"\{\{.*?\}\}")

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            val = cell.value
            if val and isinstance(val, str) and "{{" in val:
                new_val = val
                tags_found = tag_pattern.findall(val)
                for tag in tags_found:
                    if tag in tag_lookup:
                        new_val = new_val.replace(tag, tag_lookup[tag])
                    else:
                        clean_tag = tag.strip("{}")
                        norm_tag = normalize_tag_key(clean_tag)
                        for lookup_tag, rep_val in tag_lookup.items():
                            if normalize_tag_key(lookup_tag.strip("{}")) == norm_tag:
                                new_val = new_val.replace(tag, rep_val)
                                break
                cell.value = new_val

    # Limpia el ejemplo de la plantilla antes de insertar los datos autorizados.
    if clear_administrative:
        for address in (*ADMINISTRATIVE_CELLS.values(), "B89"):
            ws[address].value = None
    if metadata:
        for key, address in ADMINISTRATIVE_CELLS.items():
            if metadata.get(key):
                value = str(metadata[key])
                ws[address].value = value.strip() if key in {"docente", "aprobado_por"} else value
        if metadata.get("docente"):
            docente = ws["C3"].value
            prefixes = ("ing.", "lic.", "dr.", "msc.", "mtr.")
            ws["B89"].value = docente if docente.lower().startswith(prefixes) else f"Ing. {docente}"

    # 7. Blindaje estricto de casillas de actividades: garantizar 0 celdas en blanco
    for w_loc, r_act in enumerate(ACTIVITY_ROWS, start=1):
        r_aut = r_act + 1
        w_global_num = start_w + w_loc - 1
        tema_w = month_ai_data.get(f"Tema-Subtemas{w_loc}")
        if not tema_w or not str(tema_w).strip():
            tema_w = f"los contenidos didácticos de la Semana {w_global_num}"
        else:
            tema_w = str(tema_w).strip()

        # Inicio (Col B)
        c_ini = ws.cell(row=r_act, column=2)
        if not c_ini.value or not str(c_ini.value).strip():
            c_ini.value = f"Presentación motivacional y activación de saberes previos sobre {tema_w} (15 minutos)."

        # Desarrollo (Col C)
        c_des = ws.cell(row=r_act, column=3)
        if not c_des.value or not str(c_des.value).strip():
            c_des.value = f"Exposición dialogada de los fundamentos y resolución guiada de ejercicios/práctica sobre {tema_w} (150 minutos)."

        # Final (Col D)
        c_fin = ws.cell(row=r_act, column=4)
        if not c_fin.value or not str(c_fin.value).strip():
            c_fin.value = f"Evaluación formativa, retroalimentación grupal y síntesis de los conceptos clave sobre {tema_w} (30 minutos)."

        # Autónoma (Col C fila siguiente)
        c_aut = ws.cell(row=r_aut, column=3)
        if not c_aut.value or not str(c_aut.value).strip():
            c_aut.value = f"Lectura comprensiva, resolución de problemas prácticos y elaboración de un organizador gráfico sobre {tema_w}."

    # 8. Auditoría estricta: Garantizar 0 etiquetas {{...}} residuales en la hoja
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value and isinstance(cell.value, str) and "{{" in cell.value:
                cleaned_val = re.sub(r"\{\{[^\{\}]+\}\}", "", cell.value).strip()
                cell.value = cleaned_val if cleaned_val else None


def load_rubric_criteria(rubrica_path: str) -> List[Dict[str, str]]:
    """Carga los criterios y descriptores de la rúbrica institucional."""
    # Datos por defecto basados en Rubrica.md
    criterios_data = [
        {
            "criterio": "Contenido",
            "muy_bueno": "La actividad presenta información completa, pertinente y bien fundamentada, sin errores conceptuales.",
            "bueno": "La información es adecuada y responde a la actividad, con mínimos errores.",
            "regular": "La información es incompleta, con errores relevantes o poco fundamentada.",
            "insatisfactorio": "La información es insuficiente, incorrecta o irrelevante para la actividad."
        },
        {
            "criterio": "Aplicación",
            "muy_bueno": "Demuestra un uso preciso y adecuado de los conocimientos en la actividad, con ejemplos claros y contextualizados.",
            "bueno": "Aplica los conocimientos de forma adecuada, aunque con ejemplos limitados o poco detallados.",
            "regular": "Aplica los conocimientos de manera parcial, con confusiones o poca pertinencia.",
            "insatisfactorio": "No aplica los conocimientos solicitados o la aplicación es incorrecta."
        },
        {
            "criterio": "Análisis",
            "muy_bueno": "Presenta reflexiones profundas, comparaciones, relaciones y conclusiones bien argumentadas.",
            "bueno": "Incluye análisis adecuado con algunas reflexiones o comparaciones pertinentes.",
            "regular": "El análisis es superficial, con escasa reflexión o sin suficiente justificación.",
            "insatisfactorio": "No existe análisis o se limita a copiar información sin reflexión."
        },
        {
            "criterio": "Organización",
            "muy_bueno": "La presentación es clara, estructurada, coherente y cumple con todas las indicaciones.",
            "bueno": "La presentación es clara y ordenada, aunque con ligeros problemas de estructura.",
            "regular": "Presentación poco clara, con desorden o faltas en el cumplimiento de indicaciones.",
            "insatisfactorio": "Presentación desorganizada, incompleta o que no cumple con lo solicitado."
        }
    ]

    # Si Rubrica.md existe localmente, leerla para respetar posibles cambios del docente
    if not os.path.exists(rubrica_path):
        script_dir = os.path.dirname(os.path.abspath(__file__))
        candidate = os.path.join(script_dir, rubrica_path)
        if os.path.exists(candidate):
            rubrica_path = candidate
        elif getattr(sys, "_MEIPASS", None):
            meipass_candidate = os.path.join(sys._MEIPASS, rubrica_path)
            if os.path.exists(meipass_candidate):
                rubrica_path = meipass_candidate

    if os.path.exists(rubrica_path):
        try:
            with open(rubrica_path, "r", encoding="utf-8", errors="ignore") as f:
                lines = [l.strip() for l in f.readlines() if l.strip() and "|" in l]
            data_rows = [l for l in lines if not re.match(r"^\|\s*[\:\-]+", l) and "Criterio" not in l]
            if len(data_rows) >= 2:
                parsed = []
                for row_line in data_rows:
                    parts = [p.strip().replace("**", "") for p in row_line.split("|")[1:-1]]
                    if len(parts) >= 5:
                        parsed.append({
                            "criterio": parts[0],
                            "muy_bueno": parts[1],
                            "bueno": parts[2],
                            "regular": parts[3],
                            "insatisfactorio": parts[4]
                        })
                if parsed:
                    criterios_data = parsed
        except Exception as e:
            print(f"Aviso al cargar Rubrica.md: {e}. Usando rúbrica base.")

    return criterios_data


RUBRIC_EVIDENCE = {
    "Inicio": {
        "Contenido": "Identifica los conceptos pertinentes en la respuesta diagnóstica.",
        "Aplicación": "Relaciona un saber previo con la situación inicial.",
        "Análisis": "Justifica la respuesta inicial y explicita sus supuestos.",
        "Organización": "Comunica su idea inicial con claridad y en el formato solicitado.",
    },
    "Desarrollo": {
        "Contenido": "Emplea con precisión los conceptos trabajados durante la actividad.",
        "Aplicación": "Ejecuta el procedimiento o resuelve el problema y registra los pasos.",
        "Análisis": "Interpreta los resultados y fundamenta las decisiones tomadas.",
        "Organización": "Presenta las evidencias del proceso de manera ordenada y verificable.",
    },
    "Cierre": {
        "Contenido": "Sintetiza las ideas clave y responde a la consigna de cierre.",
        "Aplicación": "Usa lo aprendido para explicar la solución o un caso de transferencia.",
        "Análisis": "Contrasta su conclusión con las evidencias y reconoce qué debe mejorar.",
        "Organización": "Presenta la conclusión y la retroalimentación de forma comprensible.",
    },
    "Autónoma": {
        "Contenido": "Entrega un producto completo y pertinente a la consigna.",
        "Aplicación": "Resuelve de forma independiente la tarea y muestra cómo la realizó.",
        "Análisis": "Justifica sus decisiones o conclusiones con evidencias de su trabajo.",
        "Organización": "Cumple el formato y ordena la entrega para que pueda revisarse.",
    },
}


def set_internal_link(cell, sheet_name: str, coordinate: str, tooltip: str) -> None:
    """Crea un hipervínculo interno que Excel puede seguir sin red."""
    target = openpyxl.utils.quote_sheetname(sheet_name)
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"{target}!{coordinate}", tooltip=tooltip)


def add_month_rubrics(wb, month_sheet, month: int, month_data, criteria):
    """Añade cuatro rúbricas por semana y enlaza cada actividad con su sección."""
    ws = wb.create_sheet(title=f"RÚBRICAS MES {month}")
    dark = PatternFill("solid", fgColor="1B365D")
    light = PatternFill("solid", fgColor="EDF3F8")
    white = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    link_font = Font(name="Calibri", size=11, color="0563C1", underline="single")
    wrap_top = Alignment(vertical="top", wrap_text=True)
    widths = (21, 39, 34, 34, 34, 34)
    for column, width in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(column)].width = width
    ws.sheet_view.showGridLines = False

    row = 1
    for local_week, activity_row in enumerate(ACTIVITY_ROWS, start=1):
        week = (month - 1) * 4 + local_week
        link = month_sheet[f"E{activity_row}"]
        link.value = f"Ver rúbricas de la semana {week}"
        link.font = link_font
        month_sheet[f"E{activity_row - 1}"].value = "INSTRUMENTOS DE EVALUACIÓN"
        set_internal_link(link, ws.title, f"A{row}", f"Rúbricas de la semana {week}")

        activities = (
            ("Inicio", "de inicio", f"B{activity_row}"),
            ("Desarrollo", "de desarrollo", f"C{activity_row}"),
            ("Cierre", "de cierre", f"D{activity_row}"),
            ("Autónoma", "autónoma", f"C{activity_row + 1}"),
        )
        for phase, activity_name, address in activities:
            activity = month_sheet[address]
            title = f"Semana {week} · Actividad {activity_name}"
            set_internal_link(activity, ws.title, f"A{row}", f"Ver rúbrica de {phase.lower()}")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
            heading = ws.cell(row, 1, title)
            heading.font = white
            heading.fill = dark
            ws.row_dimensions[row].height = 21
            back = ws.cell(row, 6, f"Volver a {month_sheet.title}")
            back.font = link_font
            set_internal_link(back, month_sheet.title, address, "Volver a la actividad")

            context = (
                f"Actividad: {activity.value or ''}",
                f"Resultado de aprendizaje: {month_data.get(f'Resultados_aprendizaje{local_week}', '')}",
            )
            for offset, content in enumerate(context, start=1):
                context_row = row + offset
                ws.merge_cells(start_row=context_row, start_column=1, end_row=context_row, end_column=6)
                ws.cell(context_row, 1, content).alignment = wrap_top
                lines = sum(max(1, len(wrap(line, width=175))) for line in content.splitlines())
                ws.row_dimensions[context_row].height = min(408, max(28, 16 * lines + 6))

            headers = ("Criterio", "Evidencia observable", "Muy bueno (2,5)", "Bueno (2)", "Regular (1,5)", "Insatisfactorio (0,5)")
            for col, label in enumerate(headers, start=1):
                cell = ws.cell(row + 3, col, label)
                cell.font = white
                cell.fill = dark
                cell.alignment = wrap_top
            ws.row_dimensions[row + 3].height = 22

            for offset, criterion in enumerate(criteria, start=4):
                criterion_name = criterion["criterio"]
                evidence = RUBRIC_EVIDENCE[phase].get(
                    criterion_name, "Valora este criterio en la evidencia solicitada en la actividad."
                )
                entries = (
                    criterion_name, evidence, criterion["muy_bueno"], criterion["bueno"],
                    criterion["regular"], criterion["insatisfactorio"],
                )
                for col, value in enumerate(entries, start=1):
                    cell = ws.cell(row + offset, col, value)
                    cell.alignment = wrap_top
                    if offset % 2 == 0:
                        cell.fill = light
                ws.row_dimensions[row + offset].height = 72

            total_row = row + 4 + len(criteria)
            ws.cell(total_row, 1, "Puntaje máximo").font = Font(name="Calibri", bold=True)
            ws.cell(total_row, 2, 2.5 * len(criteria))
            row = total_row + 2
    return ws


def generate_full_semester_excel(
    template_source: Any,
    all_months_data: Dict[int, Dict[str, Any]],
    metadata: Optional[Dict[str, Any]] = None,
    rubrica_path: str = "Rubrica.md",
    *,
    clear_administrative: bool = False,
) -> io.BytesIO:
    """
    Genera el Plan Semestral completo de 16 semanas en un solo libro Excel.
    Crea 4 hojas: 'MES 1', 'MES 2', 'MES 3', 'MES 4' clonadas de 'PLAN MENSUAL',
    genera una hoja de rúbricas por mes con vínculos a cada actividad,
    reemplazando todas las etiquetas de las 16 semanas y preservando las 6 hojas de catálogos.
    """
    if template_source is None:
        template_source = "Plantilla.xlsx"

    if isinstance(template_source, str) and not os.path.exists(template_source):
        script_dir = os.path.dirname(os.path.abspath(__file__))
        candidate = os.path.join(script_dir, template_source)
        if os.path.exists(candidate):
            template_source = candidate
        elif getattr(sys, "_MEIPASS", None):
            meipass_candidate = os.path.join(sys._MEIPASS, template_source)
            if os.path.exists(meipass_candidate):
                template_source = meipass_candidate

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

    wb = openpyxl.load_workbook(stream)

    if "PLAN MENSUAL" not in wb.sheetnames:
        raise ValueError("El archivo Excel no contiene la hoja requerida 'PLAN MENSUAL'.")

    base_ws = wb["PLAN MENSUAL"]
    catalogs = get_catalogs()
    valores_dict = catalogs.get("valores", {})

    criteria = load_rubric_criteria(rubrica_path)
    plan_sheets = []
    rubric_sheets = []

    # Generar las 4 hojas mensuales: MES 1, MES 2, MES 3, MES 4
    for m in [1, 2, 3, 4]:
        sheet_name = f"MES {m}"
        new_ws = wb.copy_worksheet(base_ws)
        new_ws.title = sheet_name

        m_data = all_months_data.get(m, {})
        populate_month_sheet(
            ws=new_ws,
            month_number=m,
            month_ai_data=m_data,
            metadata=metadata,
            valores_dict=valores_dict,
            clear_administrative=clear_administrative,
        )
        plan_sheets.append(new_ws)
        rubric_sheets.append(add_month_rubrics(wb, new_ws, m, m_data, criteria))

    # Eliminar la hoja original 'PLAN MENSUAL'
    wb.remove(base_ws)

    output_sheets = plan_sheets + rubric_sheets
    wb._sheets = output_sheets + [sheet for sheet in wb.worksheets if sheet not in output_sheets]
    wb.active = 0

    output_stream = io.BytesIO()
    wb.save(output_stream)
    output_stream.seek(0)
    return output_stream


def convert_semester_excel_to_markdown(wb_or_stream: Any) -> str:
    """
    Convierte el libro de Excel con las hojas mensuales y sus rúbricas en un documento Markdown estructurado.
    Permite auditar visualmente y verificar que no existan etiquetas residuales {{...}}.
    """
    if isinstance(wb_or_stream, io.BytesIO):
        wb_or_stream.seek(0)
        wb = openpyxl.load_workbook(wb_or_stream, data_only=True)
    elif isinstance(wb_or_stream, (bytes, bytearray)):
        wb = openpyxl.load_workbook(io.BytesIO(wb_or_stream), data_only=True)
    elif isinstance(wb_or_stream, str):
        wb = openpyxl.load_workbook(wb_or_stream, data_only=True)
    else:
        wb = wb_or_stream

    md_lines: List[str] = []
    month_sheets = [s for s in wb.sheetnames if s.startswith(("MES ", "RÚBRICAS MES ")) or s == "RÚBRICA"]
    if not month_sheets:
        month_sheets = wb.sheetnames[:5]

    for sheet_name in month_sheets:
        ws = wb[sheet_name]
        md_lines.append(f"## {sheet_name}")
        md_lines.append("")
        md_lines.append("")

        for r in range(1, ws.max_row + 1):
            row_vals = []
            has_content = False
            for c in range(1, ws.max_column + 1):
                val = ws.cell(row=r, column=c).value
                if val is not None:
                    has_content = True
                    # Escapar saltos de línea y pipes para no romper la tabla markdown
                    v_str = str(val).replace("\r\n", " ").replace("\n", " ").replace("|", "\\|")
                    row_vals.append(v_str)
                else:
                    row_vals.append("")

            if has_content:
                line_str = "| " + " | ".join(row_vals) + " |"
                md_lines.append(line_str)
                if r == 1:
                    md_lines.append("| " + " | ".join(["---"] * len(row_vals)) + " |")

        md_lines.append("")

    return "\n".join(md_lines)


def audit_markdown_for_tags(md_text: str) -> List[str]:
    """Busca si queda alguna etiqueta {{...}} en el texto Markdown."""
    return re.findall(r"\{\{([^\{\}]+)\}\}", md_text)


def generate_plan_mensual_excel(
    template_source: Any,
    ai_data: Dict[str, Any],
    metadata: Optional[Dict[str, Any]] = None,
    month_number: int = 1
) -> io.BytesIO:
    """Compatibilidad para generar un único mes individual si el usuario lo requiere."""
    all_months = {month_number: ai_data}
    return generate_full_semester_excel(template_source, all_months, metadata)
