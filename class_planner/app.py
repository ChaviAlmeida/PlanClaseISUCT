"""
app.py  ─  Planificador de Clases por Sesión (16 Semanas)
=========================================================
Aplicación en Streamlit optimizada para procesar tablas curriculares:
  1. Carga de archivo en Word (.docx), Excel (.xlsx) o PDF (.pdf).
     (Detecta automáticamente 'AMCT-603 INDUSTRIA 4.0 resumen old.docx').
  2. Selección de días de clase, asignación de horas y selección de:
     ID Tipo Actividad:
       1  AULA
       2  LABORATORIO
       3  TALLER
  3. Cálculo de fechas calendario exactas para las 16 semanas.
  4. Resultados de Aprendizaje consolidados por unidad en una sola celda.
  5. Contenidos de la semana correspondientes directos y completos.
  6. Presentación del ID Tipo Actividad estrictamente como número (1, 2 o 3).
  7. Vista previa de verificación final y descarga directa en Excel (.xlsx).
"""

import os
import sys
from datetime import date

import pandas as pd
import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pea_extractor import parse_curricular_document
from calendar_engine import build_class_calendar, sessions_per_week, DAYS_ES, TIPO_ACTIVIDAD_MAP
from content_distributor import distribute_contents
from excel_writer import generate_plan_excel

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN DE PÁGINA
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Planificador de Clases - 16 Semanas",
    page_icon="📅",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
    .main-title  { font-size: 2.0rem; font-weight: 700; color: #1B365D; margin-bottom: 0.2rem; }
    .sub-title   { font-size: 0.98rem; color: #566573; margin-bottom: 1.2rem; }
    .info-card   { background: #EBF5FB; border-left: 4px solid #1B365D;
                   padding: 10px 14px; border-radius: 4px; font-size: 0.92rem; margin: 8px 0; }
    .ok-card     { background: #EAFAF1; border-left: 4px solid #27AE60;
                   padding: 10px 14px; border-radius: 4px; font-size: 0.92rem; margin: 8px 0; }
    .day-card    { background: #F8F9F9; border: 1px solid #D5D8DC; border-radius: 6px;
                   padding: 12px; margin-bottom: 10px; }
    .stButton>button { border-radius: 6px; font-weight: 600; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# ESTADO DE SESIÓN
# ─────────────────────────────────────────────────────────────────────────────
if "parsed_data" not in st.session_state:
    st.session_state["parsed_data"] = None
if "all_sessions" not in st.session_state:
    st.session_state["all_sessions"] = []
if "excel_bytes" not in st.session_state:
    st.session_state["excel_bytes"] = None

# Buscar archivo predeterminado en el proyecto
parent_dir = os.path.dirname(os.path.abspath(__file__))
default_candidates = [
    os.path.join(parent_dir, "MCTNC-72 INDUSTRIA 4.0-1.docx"),
    os.path.join(parent_dir, "..", "MCTNC-72 INDUSTRIA 4.0-1.docx"),
    os.path.join(parent_dir, "AMCT-603 INDUSTRIA 4.0 resumen old.docx"),
    os.path.join(parent_dir, "..", "AMCT-603 INDUSTRIA 4.0 resumen old.docx"),
    os.path.join(parent_dir, "AMCT-603_test.xlsx"),
]
default_file = next((p for p in default_candidates if os.path.exists(p)), None)

# ─────────────────────────────────────────────────────────────────────────────
# ENCABEZADO
# ─────────────────────────────────────────────────────────────────────────────
st.markdown('<div class="main-title">📅 Planificador de Clases por Sesión (16 Semanas)</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="sub-title">'
    'Genera automáticamente el cronograma de clases en Excel con fechas calendario exactas, '
    'horas y tipo de actividad (<b>1 AULA, 2 LABORATORIO, 3 TALLER</b>), contenidos semanales directos y '
    '<b>Resultados de Aprendizaje consolidados por unidad</b>.'
    '</div>',
    unsafe_allow_html=True,
)

# ─────────────────────────────────────────────────────────────────────────────
# PASO 1: CARGAR ARCHIVO (WORD, EXCEL O PDF)
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("### 📄 Paso 1 — Subir Documento con la Tabla (Word, Excel o PDF)")

col_file1, col_file2 = st.columns([1, 1], gap="large")

with col_file1:
    uploaded_file = st.file_uploader(
        "Sube tu archivo curricular (Word .docx, Excel .xlsx o PDF .pdf):",
        type=["docx", "xlsx", "xls", "pdf"],
        help="El sistema extrae las unidades, resultados de aprendizaje y contenidos automáticamente.",
    )

    if uploaded_file is not None:
        try:
            with st.spinner(f"Procesando '{uploaded_file.name}'..."):
                parsed = parse_curricular_document(uploaded_file.read(), uploaded_file.name)
                st.session_state["parsed_data"] = parsed
                st.session_state["all_sessions"] = []
                st.session_state["excel_bytes"] = None
            st.success(f"✅ Archivo procesado: {uploaded_file.name} ({len(parsed['units'])} unidades, {len(parsed['weeks'])} semanas detectadas)")
        except Exception as e:
            st.error(f"❌ Error al procesar el archivo: {e}")

    elif default_file and st.session_state["parsed_data"] is None:
        fname = os.path.basename(default_file)
        try:
            parsed = parse_curricular_document(default_file, fname)
            st.session_state["parsed_data"] = parsed
            st.markdown(
                f'<div class="ok-card">📘 <b>Archivo detectado y cargado automáticamente:</b> {fname}<br>'
                f'• <b>{len(parsed["units"])} Unidades de estudio</b> detectadas.<br>'
                f'• <b>{len(parsed["weeks"])} Semanas lectivas</b> con sus respectivos RA y contenidos.</div>',
                unsafe_allow_html=True,
            )
        except Exception as e:
            st.error(f"Error al leer archivo local: {e}")

with col_file2:
    if st.session_state["parsed_data"]:
        data = st.session_state["parsed_data"]
        st.markdown(
            f'<div class="info-card">'
            f'<b>Estructura Curricular Lista:</b><br>'
            f'• Total Unidades: <b>{len(data["units"])}</b><br>'
            f'• Total Semanas Oficiales: <b>{len(data["weeks"])}</b><br>'
            f'• Contenidos asignados por semana: <b>Directos (completos, sin recortes)</b><br>'
            f'• Resultados de Aprendizaje por unidad: <b>Consolidados en un solo texto continuo</b>'
            f'</div>',
            unsafe_allow_html=True,
        )

# ─────────────────────────────────────────────────────────────────────────────
# PASO 2: HORARIO, HORAS Y TIPO DE ACTIVIDAD (AULA, LABORATORIO, TALLER)
# ─────────────────────────────────────────────────────────────────────────────
if st.session_state["parsed_data"]:
    st.markdown("---")
    st.markdown("### 🗓️ Paso 2 — Días de Clase, Horas y Tipo de Actividad")

    col_date, col_days = st.columns([1, 2], gap="large")

    with col_date:
        start_date = st.date_input(
            "Fecha de inicio de clases (Lunes de la Semana 1):",
            value=date.today(),
            help="El calendario calcula las fechas calendario exactas a partir de esta fecha.",
        )
        st.caption("Periodo lectivo fijo: **16 Semanas**")

    with col_days:
        st.markdown("**Selecciona los días en que se impartirá la cátedra:**")
        cols_chk = st.columns(5)
        day_selected = {}
        for i, d in enumerate(["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"]):
            with cols_chk[i]:
                day_selected[d] = st.checkbox(d, value=(d in ["Lunes", "Miércoles"]), key=f"sel_{d}")

        col_w1, col_w2, _ = st.columns([1, 1, 3])
        with col_w1:
            day_selected["Sábado"] = st.checkbox("Sábado", key="sel_Sab")
        with col_w2:
            day_selected["Domingo"] = st.checkbox("Domingo", key="sel_Dom")

        selected_days = [d for d in DAYS_ES if day_selected.get(d, False)]
        day_hours = {}
        day_activities = {}

        if selected_days:
            st.markdown("**Asigna las horas y el Tipo de Actividad para cada día:**")
            st.caption("El ID (número 1, 2 o 3) se presentará en la celda correspondiente del Excel final:")

            ACTIVIDAD_OPCIONES = [
                "1 - AULA",
                "2 - LABORATORIO",
                "3 - TALLER",
            ]

            for d in selected_days:
                st.markdown(f'<div class="day-card"><b>📌 {d}</b></div>', unsafe_allow_html=True)
                c_hrs, c_act = st.columns([1, 2])
                with c_hrs:
                    h = st.number_input(
                        f"Horas {d}:",
                        min_value=1,
                        max_value=8,
                        value=3 if d in ["Lunes", "Viernes"] else 2,
                        step=1,
                        key=f"hrs_{d}",
                    )
                    day_hours[d] = h
                with c_act:
                    default_idx = 1 if d in ["Miércoles", "Jueves"] else 0
                    act_label = st.selectbox(
                        f"ID Tipo Actividad {d}:",
                        options=ACTIVIDAD_OPCIONES,
                        index=default_idx,
                        key=f"act_{d}",
                    )
                    # Extraer solo el número (1, 2 o 3)
                    act_id = int(act_label.split(" - ")[0])
                    day_activities[d] = act_id

            total_sem = sum(day_hours.values())
            total_horas = total_sem * 16
            st.markdown(
                f'<div class="info-card">'
                f'📊 <b>Carga horaria:</b> {total_sem} h/semana &nbsp;|&nbsp; '
                f'<b>Total semestre (16 semanas):</b> {total_horas} horas &nbsp;|&nbsp; '
                f'<b>Total sesiones de clase:</b> {len(selected_days) * 16} clases'
                f'</div>',
                unsafe_allow_html=True,
            )
        else:
            st.warning("⚠️ Selecciona al menos un día de clase para calcular las fechas.")

    # ─────────────────────────────────────────────────────────────────────────
    # PASO 3: GENERACIÓN Y DESCARGA DIRECTA EN EXCEL
    # ─────────────────────────────────────────────────────────────────────────
    if selected_days:
        st.markdown("---")
        st.markdown("### 🚀 Paso 3 — Generación y Descarga Directa en Excel")

        if st.button("⚡ GENERAR PLANIFICACIÓN EN EXCEL", type="primary", use_container_width=True):
            data = st.session_state["parsed_data"]
            units = data["units"]
            weeks_data = data["weeks"]

            # Generar calendario de 16 semanas con horas y tipo de actividad por sesión
            sessions = build_class_calendar(
                start_date=start_date,
                day_hours=day_hours,
                day_activities=day_activities,
                num_weeks=16,
            )
            by_week = sessions_per_week(sessions)

            all_enriched = []
            for wnum, week_sess in sorted(by_week.items()):
                w_info = weeks_data.get(wnum, {
                    "unit": "UNIDAD GENERAL",
                    "ra_semana": "",
                    "contenidos": "",
                })
                # Asignar contenidos directos sin separación
                enriched = distribute_contents(week_sess, w_info)
                all_enriched.extend(enriched)

            st.session_state["all_sessions"] = all_enriched

            # Generar Excel oficial
            excel_bytes = generate_plan_excel(
                all_sessions=all_enriched,
                units_data=units,
                title="PLANIFICACIÓN DE CLASES POR SESIÓN (16 SEMANAS)",
            )
            st.session_state["excel_bytes"] = excel_bytes

        # ── VISTA PREVIA Y VERIFICACIÓN FINAL ────────────────────────────────
        if st.session_state["all_sessions"] and st.session_state["excel_bytes"]:
            sessions_list = st.session_state["all_sessions"]
            units_list = st.session_state["parsed_data"]["units"]
            unit_ra_map = {u["title"]: u.get("ra_text", "") for u in units_list}

            st.markdown("#### 👁️ Verificación Final de la Planificación")
            st.caption(
                "Verifica las sesiones generadas. "
                "En la columna <b>Resultados de Aprendizaje (Resumen Unidad)</b> se encuentran consolidados todos los RA de la unidad, "
                "la columna <b>ID Tipo Actividad</b> contiene estrictamente el número (1, 2 o 3), "
                "y en <b>Contenidos de la Clase</b> van todos los contenidos de la semana directa."
            )

            df_preview = pd.DataFrame([
                {
                    "Semana": f"Semana {s['semana']}",
                    "Unidad de Estudio": s.get("unidad", ""),
                    "Resumen RA (Unidad)": unit_ra_map.get(s.get("unidad", ""), ""),
                    "RA Semana": s.get("ra_semana", ""),
                    "Día": s["dia"],
                    "Fecha": s["fecha_str"],
                    "Horas": s["horas"],
                    "ID Tipo Actividad": s["id_tipo_actividad"],
                    "Contenidos de la Clase": s.get("contenido_sesion", ""),
                }
                for s in sessions_list
            ])
            st.dataframe(df_preview, use_container_width=True, height=450)

            # Botón directo de descarga en Excel
            st.download_button(
                label="📥 Descargar Planificación en Excel (.xlsx)",
                data=st.session_state["excel_bytes"],
                file_name="Planificacion_Clases_16_Semanas.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

            st.markdown(
                '<div class="ok-card">'
                '✅ <b>Excel listo para descargar y llevar a tu plataforma:</b><br>'
                '• <b>Col B (Unidad de Estudio):</b> Nombre de la unidad correspondiente.<br>'
                '• <b>Col C (Resumen RA):</b> Todos los Resultados de Aprendizaje de esa unidad en una sola celda continua.<br>'
                '• <b>Col D (RA Semana):</b> Resultado de Aprendizaje correspondiente a la semana.<br>'
                '• <b>Col E y F:</b> Día asignado y fecha calendario real (dd/mm/aaaa).<br>'
                '• <b>Col G:</b> Horas asignadas a la sesión.<br>'
                '• <b>Col H (ID Tipo Actividad):</b> <b>Estrictamente sólo el número (1: AULA, 2: LABORATORIO, 3: TALLER)</b>.<br>'
                '• <b>Col I (Contenidos):</b> Contenidos completos de la semana directa sin separaciones.'
                '</div>',
                unsafe_allow_html=True,
            )

# ─────────────────────────────────────────────────────────────────────────────
# PIE DE PÁGINA
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown(
    '<div style="text-align:center; color:#7F8C8D; font-size:0.85rem;">'
    'Planificador de Clases por Sesión · Desarrollado por Javier Almeida · 2026'
    '</div>',
    unsafe_allow_html=True,
)
