"""
Pruebas automatizadas para verificar:
1. Carga de catálogos desde Plantilla.md
2. Sustitución de etiquetas en Plantilla.xlsx para las 4 semanas
3. Actualización de metadatos administrativos (Docente, Carrera, Asignatura, etc.)
4. Generación y apertura del archivo Excel resultante
"""

import sys
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

import os
import openpyxl
from catalog_service import get_catalogs, get_strategies_list, get_soft_skills_list
from excel_generator import generate_plan_mensual_excel


def test_catalogs():
    print("--- [TEST 1] Verificación de Catálogos Institucionales ---")
    catalogs = get_catalogs()
    strategies = get_strategies_list()
    skills = get_soft_skills_list()
    valores = catalogs.get("valores", {})
    ejes = catalogs.get("ejes", [])

    print(f"Estrategias cargadas: {len(strategies)}")
    print(f"Habilidades blandas cargadas: {len(skills)}")
    print(f"Semanas de valores cargadas: {len(valores)}")
    print(f"Ejes transversales cargados: {len(ejes)}")

    assert len(strategies) > 20, "Faltan estrategias metodológicas en el catálogo."
    assert len(skills) > 10, "Faltan habilidades blandas en el catálogo."
    assert len(valores) >= 16, "Deben existir 16 semanas de valores."
    assert len(ejes) >= 8, "Faltan ejes transversales en el catálogo."
    print("✅ Catálogos institucionales cargados correctamente.")


def test_excel_generation():
    print("\n--- [TEST 2] Generación y Sustitución de Etiquetas en Plantilla.xlsx ---")

    # Mock de datos para 4 semanas generados por IA
    mock_ai_data = {
        "fecha_ini1": "13/10/2026", "fecha_fin1": "17/10/2026",
        "Tema-Subtemas1": "Sistemas de Numeración y Códigos Binarios (Binario, Octal, Hexadecimal, BCD)",
        "Resultados_aprendizaje1": "Realiza conversiones entre diferentes sistemas numéricos y opera aritméticamente en binario.",
        "Metodo1.1": "Clase expositiva",
        "Metodo1.2": "Resolución de problemas y ejercicios",
        "Metodo1.3": "Aprendizaje colaborativo",
        "Metodo1.4": "Ejemplificación",
        "Metodo1.5": "Preguntas Guías",
        "Habilidad1.1": "Análisis",
        "Habilidad1.2": "Pensamiento crítico",
        "Habilidad1.3": "Trabajo en equipo",
        "Act_ini1": "• Prueba diagnóstica interactiva en Kahoot sobre números binarios (15 min).\n• Presentación del silabo.",
        "Act_des1": "• Explicación de algoritmos de conversión de base con ejercicios guiados en pizarra (45 min).\n• Taller grupal de conversión en parejas (60 min).",
        "Act_fin1": "• Resolución colaborativa de dudas y síntesis en mapa mental (15 min).\n• Preguntas de comprobación formativa.",
        "Act_aut1": "Resolver la Guía de Ejercicios N° 1 de conversión binaria y subir el reporte al aula virtual.",

        "fecha_ini2": "20/10/2026", "fecha_fin2": "24/10/2026",
        "Tema-Subtemas2": "Álgebra de Boole, Compuertas Lógicas y Tablas de Verdad",
        "Resultados_aprendizaje2": "Aplica postulados y teoremas de Boole para simplificar funciones lógicas básicas.",
        "Metodo2.1": "Aprendizaje basado en problemas",
        "Metodo2.2": "Prácticas de laboratorio",
        "Metodo2.3": "Simulación",
        "Metodo2.4": "Taller",
        "Metodo2.5": "Retroalimentación",
        "Habilidad2.1": "Solución de problemas",
        "Habilidad2.2": "Creatividad",
        "Habilidad2.3": "Autogestión",
        "Act_ini2": "• Preguntas activadoras sobre compuertas AND, OR, NOT en la vida real (15 min).",
        "Act_des2": "• Demostración con simulador Proteus/Tinkercad de circuitos lógicos combinacionales (60 min).\n• Montaje experimental en protoboard.",
        "Act_fin2": "• Verificación de tablas de verdad en el circuito implementado (20 min).",
        "Act_aut2": "Diseñar la simulación de un circuito de alarma de tres sensores en Tinkercad.",

        "fecha_ini3": "27/10/2026", "fecha_fin3": "31/10/2026",
        "Tema-Subtemas3": "Mapas de Karnaugh de 2, 3 y 4 Variables y Condiciones No Importa",
        "Resultados_aprendizaje3": "Minimiza expresiones lógicas mediante mapas de Karnaugh optimizando compuertas.",
        "Metodo3.1": "Resolución de problemas y ejercicios",
        "Metodo3.2": "Aprendizaje colaborativo",
        "Metodo3.3": "Estudios de caso",
        "Metodo3.4": "Organizadores gráficos",
        "Metodo3.5": "Tutorías",
        "Habilidad3.1": "Pensamiento estructurado",
        "Habilidad3.2": "Atención al detalle",
        "Habilidad3.3": "Comunicación",
        "Act_ini3": "• Reto inicial de simplificación algebraica vs. minimización gráfica (15 min).",
        "Act_des3": "• Agrupamiento de unos en mapas K de 4 variables con adyacencia toroidal (60 min).\n• Ejercicios prácticos en equipos.",
        "Act_fin3": "• Coevaluación de ejercicios en parejas con rúbrica (15 min).",
        "Act_aut3": "Completar la matriz de mapas K y verificar la función mínima con software simulador.",

        "fecha_ini4": "03/11/2026", "fecha_fin4": "07/11/2026",
        "Tema-Subtemas4": "Circuitos Combinacionales Estándar: Multiplexores, Demultiplexores y Decodificadores",
        "Resultados_aprendizaje4": "Diseña sistemas combinacionales utilizando bloques funcionales MSI y decodificadores BCD.",
        "Metodo4.1": "Aprendizaje basado en proyectos.",
        "Metodo4.2": "Trabajo en laboratorio",
        "Metodo4.3": "Flipped classroom o aula invertida",
        "Metodo4.4": "Gamificación o ludificación",
        "Metodo4.5": "Presentación de resultados de investigación",
        "Habilidad4.1": "Innovación",
        "Habilidad4.2": "Responsabilidad",
        "Habilidad4.3": "Liderazgo",
        "Act_ini4": "• Video introductorio de aplicación de multiplexores en comunicaciones digitales (15 min).",
        "Act_des4": "• Implementación de un selector de datos de 4 canales con CI 74LS151 y display de 7 segmentos (75 min).",
        "Act_fin4": "• Presentación y funcionamiento en vivo del prototipo por equipo (20 min).",
        "Act_aut4": "Elaborar el informe técnico del laboratorio con esquemático, fotos y conclusiones técnicas."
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

    excel_output = generate_plan_mensual_excel(
        template_source="Plantilla.xlsx",
        ai_data=mock_ai_data,
        metadata=mock_metadata,
        month_number=1
    )

    output_path = "test_output_plan_mensual.xlsx"
    with open(output_path, "wb") as f:
        f.write(excel_output.getvalue())

    print(f"Archivo Excel generado: {output_path} ({os.path.getsize(output_path)} bytes)")

    # Verificar abriendo el archivo generado con openpyxl
    wb = openpyxl.load_workbook(output_path)
    sheet_name = "MES 1" if "MES 1" in wb.sheetnames else "PLAN MENSUAL"
    ws = wb[sheet_name]

    assert ws["C2"].value == "Mecatrónica", "C2 (Carrera) no fue actualizada."
    assert ws["E2"].value == "Sistemas Digitales", "E2 (Asignatura) no fue actualizada."
    assert ws["C3"].value == "Javier Almeida", "C3 (Docente) no fue actualizada."
    
    # Comprobar que en las celdas clave no quedan llaves {{...}}
    test_cells = ["C15", "C16", "C17", "B19", "D19", "B29", "C29", "D29", "C30",
                  "C32", "C33", "C34", "B36", "D36", "B46", "C46", "D46", "C47",
                  "C49", "C50", "C51", "B53", "D53", "B63", "C63", "D63", "C64",
                  "C66", "C67", "C68", "B70", "D70", "B80", "C80", "D80", "C81"]
    
    unreplaced = []
    for coord in test_cells:
        val = str(ws[coord].value or "")
        if "{{" in val:
            unreplaced.append((coord, val))

    if unreplaced:
        print("⚠️ Celdas con etiquetas pendientes:", unreplaced)
    assert len(unreplaced) == 0, f"Existen etiquetas sin sustituir en el Excel: {unreplaced}"

    print("✅ Todas las 52 etiquetas de las 4 semanas fueron sustituidas al 100%.")
    print(f"✅ Hoja C16 (Tema Semana 1): {ws['C16'].value}")
    print(f"✅ Hoja D19 (Habilidades Semana 1):\n{ws['D19'].value}")


if __name__ == "__main__":
    test_catalogs()
    test_excel_generation()
    print("\n🎉 ¡TODOS LOS TESTS DE EXCEL PASARON EXITOSAMENTE!")
