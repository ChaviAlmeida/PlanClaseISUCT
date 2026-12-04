"""
Suite de pruebas automatizadas para verificar la generación de los 4 meses (16 semanas)
en un solo libro de Excel con pestañas MES 1, MES 2, MES 3 y MES 4.
"""

import sys
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

import os
import openpyxl
from excel_generator import generate_full_semester_excel
from catalog_service import get_catalogs


def create_mock_month_data(month_num: int, start_week: int) -> dict:
    """Genera datos simulados coherentes para 4 semanas de un mes."""
    data = {}
    for idx in range(4):
        w_global = start_week + idx
        w_local = idx + 1
        data[f"fecha_ini{w_local}"] = f"{(w_global*7)%28 + 1:02d}/10/2026"
        data[f"fecha_fin{w_local}"] = f"{(w_global*7)%28 + 5:02d}/10/2026"
        data[f"Tema-Subtemas{w_local}"] = f"Temas y Contenidos de la Semana {w_global} según el PEA oficial"
        data[f"Resultados_aprendizaje{w_local}"] = f"Resultado de aprendizaje evaluable para la Semana {w_global}."
        data[f"Metodo{w_local}.1"] = "Clase expositiva"
        data[f"Metodo{w_local}.2"] = "Prácticas de laboratorio"
        data[f"Metodo{w_local}.3"] = "Aprendizaje colaborativo"
        data[f"Metodo{w_local}.4"] = "Simulación"
        data[f"Metodo{w_local}.5"] = "Taller"
        data[f"Habilidad{w_local}.1"] = "Pensamiento crítico"
        data[f"Habilidad{w_local}.2"] = "Trabajo en equipo"
        data[f"Habilidad{w_local}.3"] = "Análisis"
        data[f"Act_ini{w_local}"] = f"• Dinámica de apertura y saberes previos Semana {w_global} (15 min)."
        data[f"Act_des{w_local}"] = f"• Taller práctico y práctica de laboratorio #{w_global} (75 min)."
        data[f"Act_fin{w_local}"] = f"• Evaluación formativa y síntesis Semana {w_global} (20 min)."
        data[f"Act_aut{w_local}"] = f"Elaborar informe técnico del laboratorio #{w_global} y ejercicios complementarios."
    return data


def test_16_weeks_generation():
    print("--- [TEST] Verificación de Planificación Semestral de 16 Semanas en Excel ---")

    all_months_data = {
        1: create_mock_month_data(1, 1),
        2: create_mock_month_data(2, 5),
        3: create_mock_month_data(3, 9),
        4: create_mock_month_data(4, 13)
    }

    mock_metadata = {
        "carrera": "Mecatrónica",
        "asignatura": "Sistemas Digitales",
        "docente": "Javier Almeida",
        "horas_semanales": "5",
        "titulo_3": "Ingeniero Mecatrónico",
        "titulo_4": "Máster en Investigación en Educación",
        "periodo_lectivo": "2026-II",
        "periodo_academico": "2",
        "paralelo": "A",
        "jornada": "Matutina",
        "tutoria_lugar": "Oficina Mecatrónica",
        "tutoria_horario": "Lunes 16:00 a 17:00 / Jueves 12:00 a 13:00",
        "aprobado_por": "Ing. Roberto Ortega"
    }

    excel_output = generate_full_semester_excel(
        template_source="Plantilla.xlsx",
        all_months_data=all_months_data,
        metadata=mock_metadata
    )

    output_path = "test_output_semestre_16_semanas.xlsx"
    with open(output_path, "wb") as f:
        f.write(excel_output.getvalue())

    print(f"Archivo generado: {output_path} ({os.path.getsize(output_path)} bytes)")

    # Abrir e inspeccionar el archivo generado
    wb = openpyxl.load_workbook(output_path)
    sheet_names = wb.sheetnames
    print("Hojas en el libro final:", sheet_names)

    # 1. Verificar existencia de las 4 hojas mensuales
    for m in [1, 2, 3, 4]:
        expected_sheet = f"MES {m}"
        assert expected_sheet in sheet_names, f"Falta la hoja {expected_sheet} en el libro generado."

    # 2. Verificar que las hojas de catálogos siguen existiendo
    for cat in ["VALORES", "EJES TRANSVERSALES", "ESTRATEGIA", "EVALUACIÓN", "HABILIDAD BLANDA", "DISCAPACIDAD"]:
        # Buscar con o sin tilde
        found = any(cat.lower() in s.lower() for s in sheet_names)
        assert found, f"Falta la hoja de catálogo {cat} en el libro generado."

    # 3. Verificar que cada hoja mensual tiene sus semanas y valores correctos
    catalogs = get_catalogs()
    valores_dict = catalogs.get("valores", {})

    month_ranges = {
        1: (1, 4),
        2: (5, 8),
        3: (9, 12),
        4: (13, 16)
    }

    for m, (s_start, s_end) in month_ranges.items():
        ws = wb[f"MES {m}"]
        print(f"\nVerificando Hoja 'MES {m}':")
        assert f"MES {m}" in ws["B1"].value, f"Título B1 en MES {m} no contiene 'MES {m}'"
        print(f"  - Título: {ws['B1'].value}")

        # Comprobar encabezados de semanas
        assert ws["B8"].value == f"SEMANA {s_start}"
        assert ws["C8"].value == f"SEMANA {s_start + 1}"
        assert ws["D8"].value == f"SEMANA {s_start + 2}"
        assert ws["E8"].value == f"SEMANA {s_end}"
        print(f"  - Encabezados semanas: {ws['B8'].value}, {ws['C8'].value}, {ws['D8'].value}, {ws['E8'].value}")

        # Comprobar Valores institucionales
        v1_expected = valores_dict.get(f"SEMANA {s_start:02d}")
        if v1_expected:
            assert ws["B13"].value == v1_expected, f"El valor de B13 en MES {m} no coincide con el catálogo para SEMANA {s_start}."
        print(f"  - Valor Semana {s_start} verificado: {ws['B13'].value[:45]}...")

        # Verificar que no quedaron llaves {{...}}
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = str(ws.cell(row=r, column=c).value or "")
                assert "{{" not in val, f"Etiqueta pendiente sin reemplazar en MES {m}, celda {ws.cell(row=r, column=c).coordinate}: {val}"

    print("\n✅ Las 16 semanas fueron distribuidas y maquetadas al 100% en las 4 hojas sin etiquetas pendientes.")
    print("🎉 ¡TEST DE 16 SEMANAS / 4 MESES EXITOSO!")


if __name__ == "__main__":
    test_16_weeks_generation()
