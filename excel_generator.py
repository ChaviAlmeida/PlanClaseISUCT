"""
Módulo para maquetación y generación del Plan de Clase Semestral (16 semanas / 4 meses) en Excel.
Abre la plantilla oficial (Plantilla.xlsx), clona la hoja en 'MES 1', 'MES 2', 'MES 3' y 'MES 4',
sustituye las etiquetas semanales y valores de las 16 semanas, y preserva los catálogos intactos.
"""

import io
import os
import sys
import re
from typing import Dict, Any, Optional, List
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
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


def populate_month_sheet(
    ws,
    month_number: int,
    month_ai_data: Dict[str, Any],
    metadata: Optional[Dict[str, Any]] = None,
    valores_dict: Optional[Dict[str, str]] = None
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

    # 6. Actualizar metadatos administrativos de cabecera y pie de página
    if metadata:
        if metadata.get("carrera"):
            ws["C2"].value = str(metadata["carrera"])
        if metadata.get("asignatura"):
            ws["E2"].value = str(metadata["asignatura"])
        if metadata.get("docente"):
            doc_str = str(metadata["docente"]).strip()
            ws["C3"].value = doc_str
            # En la firma B89:
            doc_formatted = doc_str if any(doc_str.lower().startswith(p) for p in ["ing.", "lic.", "dr.", "msc.", "mtr."]) else f"Ing. {doc_str}"
            ws["B89"].value = doc_formatted
        if metadata.get("horas_semanales"):
            ws["E3"].value = str(metadata["horas_semanales"])
        if metadata.get("titulo_3"):
            ws["C4"].value = str(metadata["titulo_3"])
        if metadata.get("titulo_4"):
            ws["E4"].value = str(metadata["titulo_4"])
        if metadata.get("periodo_lectivo"):
            ws["C5"].value = str(metadata["periodo_lectivo"])
        if metadata.get("periodo_academico"):
            ws["E5"].value = str(metadata["periodo_academico"])
        if metadata.get("paralelo"):
            ws["C6"].value = str(metadata["paralelo"])
        if metadata.get("jornada"):
            ws["E6"].value = str(metadata["jornada"])
        if metadata.get("tutoria_lugar"):
            ws["C83"].value = str(metadata["tutoria_lugar"])
        if metadata.get("tutoria_horario"):
            ws["E83"].value = str(metadata["tutoria_horario"])
        if metadata.get("aprobado_por"):
            ws["D89"].value = str(metadata["aprobado_por"]).strip()

    # 7. Blindaje estricto de casillas de actividades: garantizar 0 celdas en blanco
    activity_grid = [
        (29, 30, 1),  # Semana 1
        (46, 47, 2),  # Semana 2
        (63, 64, 3),  # Semana 3
        (80, 81, 4),  # Semana 4
    ]
    for r_act, r_aut, w_loc in activity_grid:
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


def create_rubrica_sheet(wb: openpyxl.Workbook, rubrica_path: str = "Rubrica.md") -> openpyxl.worksheet.worksheet.Worksheet:
    """
    Crea la hoja 'RÚBRICA' inmediatamente después de MES 4.
    Estructura la rúbrica de evaluación para actividades autónomas y asincrónicas (10 puntos)
    basada en Rubrica.md con formato y estilos institucionales.
    """
    if "RÚBRICA" in wb.sheetnames:
        ws = wb["RÚBRICA"]
    else:
        ws = wb.create_sheet(title="RÚBRICA")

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

    # Estilos institucionales
    thin_border = Border(
        left=Side(style='thin', color='B0BEC5'),
        right=Side(style='thin', color='B0BEC5'),
        top=Side(style='thin', color='B0BEC5'),
        bottom=Side(style='thin', color='B0BEC5')
    )
    title_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    subtitle_fill = PatternFill(start_color="F2F4F4", end_color="F2F4F4", fill_type="solid")
    header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    total_fill = PatternFill(start_color="EAECEE", end_color="EAECEE", fill_type="solid")
    alt_fill = PatternFill(start_color="FDFEFE", end_color="FDFEFE", fill_type="solid")
    even_fill = PatternFill(start_color="F8F9F9", end_color="F8F9F9", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="2C3E50")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1C2833")
    crit_font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    total_font = Font(name="Calibri", size=11, bold=True, color="1B365D")

    # 1. Título principal (Fila 2)
    ws.merge_cells("B2:F2")
    ws["B2"] = "RÚBRICA DE EVALUACIÓN PARA ACTIVIDADES AUTÓNOMAS Y ASINCRÓNICAS"
    ws["B2"].font = title_font
    ws["B2"].fill = title_fill
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 32

    # 2. Subtítulo e instrucciones (Fila 3)
    ws.merge_cells("B3:F3")
    ws["B3"] = "Instrumento institucional de evaluación formativa y sumativa para tareas, mapas conceptuales, reportes y actividades asincrónicas (Puntaje Máximo: 10.0 Puntos)."
    ws["B3"].font = subtitle_font
    ws["B3"].fill = subtitle_fill
    ws["B3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 24

    # 3. Encabezados de tabla (Fila 5)
    headers = [
        ("B5", "CRITERIO DE EVALUACIÓN", "center"),
        ("C5", "MUY BUENO (2.5 pts)", "center"),
        ("D5", "BUENO (2.0 pts)", "center"),
        ("E5", "REGULAR (1.5 pts)", "center"),
        ("F5", "INSATISFACTORIO (0.5 pts)", "center"),
    ]
    ws.row_dimensions[5].height = 28
    for cell_id, h_text, h_align in headers:
        c = ws[cell_id]
        c.value = h_text
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
        c.border = thin_border

    # 4. Filas de Criterios (Fila 6 en adelante)
    cur_r = 6
    for idx, item in enumerate(criterios_data):
        row_fill = even_fill if idx % 2 == 1 else alt_fill
        ws.row_dimensions[cur_r].height = 65

        cells = [
            ("B", item["criterio"], crit_font, Alignment(horizontal="center", vertical="center", wrap_text=True)),
            ("C", item["muy_bueno"], body_font, Alignment(horizontal="left", vertical="center", wrap_text=True)),
            ("D", item["bueno"], body_font, Alignment(horizontal="left", vertical="center", wrap_text=True)),
            ("E", item["regular"], body_font, Alignment(horizontal="left", vertical="center", wrap_text=True)),
            ("F", item["insatisfactorio"], body_font, Alignment(horizontal="left", vertical="center", wrap_text=True)),
        ]
        for col_letter, val, font, align in cells:
            cell = ws[f"{col_letter}{cur_r}"]
            cell.value = val
            cell.font = font
            cell.fill = row_fill
            cell.alignment = align
            cell.border = thin_border

        cur_r += 1

    # 5. Fila de Total (Fila final)
    ws.row_dimensions[cur_r].height = 26
    c_tot_label = ws[f"B{cur_r}"]
    c_tot_label.value = "PUNTAJE MÁXIMO TOTAL"
    c_tot_label.font = total_font
    c_tot_label.fill = total_fill
    c_tot_label.alignment = Alignment(horizontal="center", vertical="center")
    c_tot_label.border = thin_border

    ws.merge_cells(f"C{cur_r}:F{cur_r}")
    c_tot_val = ws[f"C{cur_r}"]
    c_tot_val.value = "10.0 PUNTOS (Suma de los 4 criterios de evaluación)"
    c_tot_val.font = total_font
    c_tot_val.fill = total_fill
    c_tot_val.alignment = Alignment(horizontal="center", vertical="center")
    c_tot_val.border = thin_border

    # Anchos de columna
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 38
    ws.column_dimensions["D"].width = 38
    ws.column_dimensions["E"].width = 38
    ws.column_dimensions["F"].width = 38

    return ws


def generate_full_semester_excel(
    template_source: Any,
    all_months_data: Dict[int, Dict[str, Any]],
    metadata: Optional[Dict[str, Any]] = None,
    rubrica_path: str = "Rubrica.md"
) -> io.BytesIO:
    """
    Genera el Plan Semestral completo de 16 semanas en un solo libro Excel.
    Crea 4 hojas: 'MES 1', 'MES 2', 'MES 3', 'MES 4' clonadas de 'PLAN MENSUAL',
    genera la hoja 'RÚBRICA' inmediatamente después de MES 4,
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

    created_sheets = []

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
            valores_dict=valores_dict
        )
        created_sheets.append(new_ws)

    # Generar la hoja 'RÚBRICA' institucional para actividades autónomas
    create_rubrica_sheet(wb, rubrica_path=rubrica_path)

    # Eliminar la hoja original 'PLAN MENSUAL'
    wb.remove(base_ws)

    # Reordenar hojas: MES 1, MES 2, MES 3, MES 4, RÚBRICA, seguidas de catálogos
    catalog_sheets = [s for s in wb.sheetnames if not s.startswith("MES ") and s != "RÚBRICA"]
    ordered_sheet_names = [f"MES {m}" for m in [1, 2, 3, 4]] + ["RÚBRICA"] + catalog_sheets
    wb._sheets = [wb[s] for s in ordered_sheet_names if s in wb.sheetnames]

    output_stream = io.BytesIO()
    wb.save(output_stream)
    output_stream.seek(0)
    return output_stream


def convert_semester_excel_to_markdown(wb_or_stream: Any) -> str:
    """
    Convierte el libro de Excel con las 4 hojas mensuales y la RÚBRICA en un documento Markdown estructurado.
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
    month_sheets = [s for s in wb.sheetnames if s.startswith("MES ") or s == "RÚBRICA"]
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
