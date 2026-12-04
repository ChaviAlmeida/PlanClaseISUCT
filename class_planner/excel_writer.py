"""
excel_writer.py
===============
Generador de Excel optimizado para la exportación directa de la planificación de clases.

Columnas generadas (una fila = una sesión de clase):
  Col A: # Semana
  Col B: Unidad de Estudio
  Col C: Resultados de Aprendizaje (Resumen Unidad) -> todos los RA de esa unidad en un solo texto continuo
  Col D: Resultado de Aprendizaje (Semana)
  Col E: Día
  Col F: Fecha (dd/mm/aaaa)
  Col G: Horas
  Col H: ID Tipo Actividad -> sólo el número (1: AULA, 2: LABORATORIO, 3: TALLER)
  Col I: Contenidos de la Clase -> todos los contenidos de la semana correspondientes, directos
"""

import io
from typing import Any, Dict, List

import openpyxl
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)
from openpyxl.utils import get_column_letter

COLOR_HEADER_BG = "1B365D"   # Azul institucional oscuro
COLOR_HEADER_FG = "FFFFFF"   # Blanco
COLOR_WEEK_ODD  = "EBF5FB"   # Azul muy suave para semanas impares
COLOR_WEEK_EVEN = "FFFFFF"   # Blanco para semanas pares

THIN_BORDER = Border(
    left=Side(style="thin", color="D0D3D4"),
    right=Side(style="thin", color="D0D3D4"),
    top=Side(style="thin", color="D0D3D4"),
    bottom=Side(style="thin", color="D0D3D4"),
)


def _header_cell(ws, row: int, col: int, value: str):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=True, color=COLOR_HEADER_FG, size=11, name="Calibri")
    cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    return cell


def _data_cell(ws, row: int, col: int, value: Any, bold: bool = False, bg: str = "FFFFFF", align: str = "left"):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=bold, size=10, name="Calibri")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    return cell


def generate_plan_excel(
    all_sessions: List[Dict],
    units_data: List[Dict],
    title: str = "PLANIFICACIÓN DE CLASES POR SESIÓN (16 SEMANAS)",
) -> bytes:
    """
    Genera el archivo Excel oficial (.xlsx) optimizado listo para descarga.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plan de Clases"

    # --- Fila 1: Título Principal ---
    ws.merge_cells("A1:I1")
    t = ws["A1"]
    t.value = title.upper()
    t.font = Font(bold=True, size=13, color=COLOR_HEADER_FG, name="Calibri")
    t.fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # --- Fila 2: Encabezados de Columnas ---
    HEADERS = [
        "# Semana",
        "Unidad de Estudio",
        "Resultados de Aprendizaje (Resumen Unidad)",
        "Resultado de Aprendizaje (Semana)",
        "Día",
        "Fecha",
        "Horas",
        "ID Tipo Actividad",
        "Contenidos de la Clase",
    ]
    HDR_ROW = 2
    for col_idx, h in enumerate(HEADERS, start=1):
        _header_cell(ws, HDR_ROW, col_idx, h)
    ws.row_dimensions[HDR_ROW].height = 34

    # Mapa Unidad -> Resumen RA consolidado de esa unidad
    unit_ra_map = {u["title"]: u.get("ra_text", "") for u in units_data}

    DATA_START = 3
    current_row = DATA_START

    for sess in all_sessions:
        week_num = sess.get("semana", 1)
        bg = COLOR_WEEK_ODD if week_num % 2 == 1 else COLOR_WEEK_EVEN
        unit_name = sess.get("unidad", "")

        # Col A: # Semana
        _data_cell(ws, current_row, 1, f"Semana {week_num}", bold=True, bg=bg, align="center")
        # Col B: Unidad de Estudio
        _data_cell(ws, current_row, 2, unit_name, bold=False, bg=bg)
        # Col C: Resultados de Aprendizaje (Resumen Unidad) -> todos los RA en un solo texto continuo
        ra_resumen_unidad = unit_ra_map.get(unit_name, "")
        _data_cell(ws, current_row, 3, ra_resumen_unidad, bold=False, bg=bg)
        # Col D: Resultado de Aprendizaje (Semana)
        _data_cell(ws, current_row, 4, sess.get("ra_semana", ""), bold=False, bg=bg)
        # Col E: Día
        _data_cell(ws, current_row, 5, sess.get("dia", ""), bold=False, bg=bg, align="center")
        # Col F: Fecha
        _data_cell(ws, current_row, 6, sess.get("fecha_str", ""), bold=False, bg=bg, align="center")
        # Col G: Horas
        _data_cell(ws, current_row, 7, sess.get("horas", ""), bold=False, bg=bg, align="center")
        # Col H: ID Tipo Actividad -> estrictamente sólo el número (1, 2 o 3)
        act_id = int(sess.get("id_tipo_actividad", 1))
        _data_cell(ws, current_row, 8, act_id, bold=True, bg=bg, align="center")
        # Col I: Contenidos de la Clase (directo, completo, sin separar)
        _data_cell(ws, current_row, 9, sess.get("contenido_sesion", ""), bold=False, bg=bg)

        ws.row_dimensions[current_row].height = 55
        current_row += 1

    # --- Anchos de Columnas Optimizados ---
    col_widths = [12, 34, 65, 45, 12, 14, 10, 18, 65]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Congelar encabezado en fila 3
    ws.freeze_panes = "A3"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()
