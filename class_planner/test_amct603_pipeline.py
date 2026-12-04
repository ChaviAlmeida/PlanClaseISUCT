from io import BytesIO
from pathlib import Path
from datetime import date
import openpyxl

from pea_extractor import parse_curricular_document
from calendar_engine import build_class_calendar, sessions_per_week
from content_distributor import distribute_contents
from excel_writer import generate_plan_excel

fixtures = Path(__file__).resolve().parent
docx_path = fixtures / "AMCT-603 INDUSTRIA 4.0 resumen old.docx"
xlsx_path = fixtures / "AMCT-603_test.xlsx"

print("=== TEST 1: Parsear formato DOCX ===")
parsed_docx = parse_curricular_document(str(docx_path), "AMCT-603.docx")
print("DOCX Unidades:", len(parsed_docx['units']), "| Semanas:", len(parsed_docx['weeks']))
assert len(parsed_docx['units']) == 10
assert len(parsed_docx['weeks']) == 16

print("\n=== TEST 2: Parsear formato XLSX ===")
parsed_xlsx = parse_curricular_document(str(xlsx_path), "AMCT-603.xlsx")
print("XLSX Unidades:", len(parsed_xlsx['units']), "| Semanas:", len(parsed_xlsx['weeks']))
assert len(parsed_xlsx['units']) == 10
assert len(parsed_xlsx['weeks']) == 16

print("\n=== TEST 3: Calendario con ID Tipo Actividad (Lunes: 1 AULA, Miércoles: 2 LABORATORIO) ===")
day_hours = {"Lunes": 3, "Miércoles": 2}
day_activities = {"Lunes": 1, "Miércoles": 2}  # 1: AULA, 2: LABORATORIO

sessions = build_class_calendar(
    start_date=date(2026, 10, 12),
    day_hours=day_hours,
    day_activities=day_activities,
    num_weeks=16
)
assert len(sessions) == 32
print(f"Total sesiones generadas: {len(sessions)}")

# Verificar que las sesiones tienen el ID asignado
for s in sessions[:4]:
    print(f"  Sem {s['semana']} | {s['dia']} | Horas: {s['horas']} | ID Tipo Actividad: {s['id_tipo_actividad']}")
    if s['dia'] == "Lunes":
        assert s['id_tipo_actividad'] == 1
    elif s['dia'] == "Miércoles":
        assert s['id_tipo_actividad'] == 2

print("\n=== TEST 4: Generar Excel y Validar Columna ID Tipo Actividad ===")
by_week = sessions_per_week(sessions)
all_enriched = []
for wnum, week_sess in sorted(by_week.items()):
    w_info = parsed_docx['weeks'][wnum]
    all_enriched.extend(distribute_contents(week_sess, w_info))

excel_bytes = generate_plan_excel(all_enriched, parsed_docx['units'])
wb = openpyxl.load_workbook(BytesIO(excel_bytes))
ws = wb['Plan de Clases']

headers = [ws.cell(2, c).value for c in range(1, 10)]
print("\nHeaders en Fila 2:", headers)
expected_headers = [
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
assert headers == expected_headers

# Fila 3: Lunes (ID = 1)
r3 = [ws.cell(3, c).value for c in range(1, 10)]
print("\nFila 3 (Lunes):")
for h, v in zip(headers, r3):
    print(f"  {h}: {v}")
assert r3[7] == 1, f"Se esperaba 1 para Lunes en ID Tipo Actividad, se obtuvo: {r3[7]}"

# Fila 4: Miércoles (ID = 2)
r4 = [ws.cell(4, c).value for c in range(1, 10)]
print("\nFila 4 (Miércoles):")
for h, v in zip(headers, r4):
    print(f"  {h}: {v}")
assert r4[7] == 2, f"Se esperaba 2 para Miércoles en ID Tipo Actividad, se obtuvo: {r4[7]}"

print("\n¡TODAS LAS PRUEBAS DE MULTIFORMATO Y TIPO DE ACTIVIDAD PASARON CON ÉXITO!")
