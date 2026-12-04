"""
Aplicación Principal Streamlit: Automatizador de Planificación Semestral (16 Semanas / 4 Meses) en Excel.
Basado en Plantilla.xlsx, catálogos institucionales y Google Gemini.
Soporta carga de PEA en Word (.docx), PDF (.pdf) y Excel (.xlsx).
"""

import io
import os
import re
from datetime import datetime, timedelta
import streamlit as st
from dotenv import load_dotenv

load_dotenv()

from pea_parser import parse_pea_file, detect_units, extract_unit_content
from gemini_service import (
    generate_full_semester_ai,
    generate_single_month_ai,
    get_available_models,
    test_provider_connection,
    AI_PROVIDERS,
    DEFAULT_MODEL,
    VERIFIED_FREE_MODELS
)
from excel_generator import (
    generate_full_semester_excel,
    convert_semester_excel_to_markdown,
    audit_markdown_for_tags
)
from catalog_service import get_catalogs, get_strategies_list, get_soft_skills_list

# Configuración de página
st.set_page_config(
    page_title="PlanClase AI - Planificación Semestral Completa (16 Semanas)",
    page_icon="📅",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos personalizados
st.markdown("""
<style>
    .main-title {
        font-size: 2.1rem;
        font-weight: 700;
        color: #1B365D;
        margin-bottom: 0.2rem;
    }
    .sub-title {
        font-size: 1.0rem;
        color: #566573;
        margin-bottom: 1.3rem;
    }
    .stButton>button {
        border-radius: 6px;
        font-weight: 600;
    }
    .badge-info {
        background-color: #E8F4F8;
        color: #1A5276;
        padding: 6px 12px;
        border-radius: 6px;
        font-size: 0.88rem;
        font-weight: 600;
        display: inline-block;
        margin-bottom: 8px;
    }
    .creator-card {
        background: linear-gradient(135deg, #1B365D 0%, #2E5C8A 100%);
        color: #FFFFFF;
        padding: 10px 14px;
        border-radius: 8px;
        font-size: 0.92rem;
        text-align: center;
        margin-bottom: 10px;
    }
    .creator-badge {
        display: inline-block;
        background-color: #FFF4E5;
        color: #8A4B08;
        padding: 4px 12px;
        border-radius: 14px;
        font-size: 0.88rem;
        font-weight: 600;
        margin-bottom: 1rem;
    }
    .app-footer {
        text-align: center;
        color: #7F8C8D;
        font-size: 0.85rem;
        padding: 18px 0 6px 0;
    }
</style>
""", unsafe_allow_html=True)


def resolve_asset(filename: str) -> str:
    """Ubica un recurso tanto en ejecución local como dentro del ejecutable (.exe)."""
    import sys
    candidates = [
        filename,
        os.path.join(os.path.dirname(os.path.abspath(__file__)), filename),
    ]
    if getattr(sys, "_MEIPASS", None):
        candidates.append(os.path.join(sys._MEIPASS, filename))
    for c in candidates:
        if os.path.exists(c):
            return c
    return ""


@st.dialog("☕ ¡Apoya este proyecto!")
def show_donation_dialog():
    st.markdown(
        "Si **PlanClase AI** te ha ahorrado tiempo, considera dejar una **donación voluntaria**. "
        "Tu apoyo ayuda a seguir mejorando la herramienta. 🙌"
    )
    qr_path = resolve_asset("donacion_qr.jpg")
    if qr_path:
        st.image(qr_path, width="stretch")
    else:
        st.info("Código QR de donación no disponible en esta instalación.")
    st.caption("Escanea el código con tu app **DeUna! (Banco Pichincha)**.")
    st.markdown("**¡Muchas gracias por tu valioso apoyo!** — *Javier Almeida*")


# ==========================================
# BARRA LATERAL (Configuración y Catálogos)
# ==========================================
with st.sidebar:
    st.image("https://img.icons8.com/color/96/ms-excel.png", width=65)
    st.markdown("## ⚙️ Configuración")

    # Selector de Proveedor de IA
    provider_names = list(AI_PROVIDERS.keys())
    selected_provider = st.selectbox(
        "Proveedor de IA",
        options=provider_names,
        index=0,
        help="Elige tu proveedor preferido: Google Gemini (gratuito), Groq Cloud (ultra rápido), OpenRouter (agregador con saldo/créditos), OpenAI o Anthropic."
    )
    prov_cfg = AI_PROVIDERS[selected_provider]
    st.caption(f"💡 {prov_cfg['info']}")

    # API Key del Proveedor Seleccionado
    env_key = os.getenv("GEMINI_API_KEY", "") if selected_provider == "Google Gemini" else ""
    api_key = st.text_input(
        f"API Key de {selected_provider}",
        value=env_key,
        type="password",
        help=f"Ingresa tu clave de {selected_provider}. Prefijo típico: {prov_cfg['key_prefix']}"
    )

    if not api_key:
        st.warning(f"⚠️ Ingresa tu API Key de {selected_provider}.")
        st.markdown(f"[👉 Obtener clave de {selected_provider}]({prov_cfg['help_url']})")
        selected_model = prov_cfg["default_model"]
    else:
        st.success(f"✅ Clave ingresada ({selected_provider})")

        # Modelos del Proveedor
        model_options = prov_cfg["models"]
        chosen_model_sel = st.selectbox(
            f"Modelo ({selected_provider})",
            options=model_options,
            index=0,
            help=f"Modelos recomendados y probados para {selected_provider}."
        )

        custom_model = st.text_input(
            "O especificar modelo personalizado (opcional):",
            value="",
            help="Deja en blanco para usar el modelo del selector arriba."
        )
        selected_model = custom_model.strip() if custom_model.strip() else chosen_model_sel

        if st.button(f"🔍 Probar Conexión con {selected_provider}", use_container_width=True):
            with st.spinner(f"Verificando conexión con {selected_provider}..."):
                ok, msg = test_provider_connection(selected_provider, api_key, selected_model)
                if ok:
                    st.success(msg)
                else:
                    st.error(f"Error de conexión: {msg}")

    st.markdown("---")

    # Catálogos Institucionales
    st.markdown("### 📚 Catálogos Institucionales")
    catalogs = get_catalogs()
    strategies = catalogs.get("estrategias", [])
    skills = catalogs.get("habilidades", [])

    st.caption(f"Cargados desde la plantilla: **{len(strategies)} estrategias** y **{len(skills)} habilidades**.")

    with st.expander("👁️ Ver Estrategias Oficiales"):
        for s in strategies:
            st.markdown(f"- {s}")

    with st.expander("👁️ Ver Habilidades Blandas"):
        for h in skills:
            st.markdown(f"- {h}")

    st.markdown("---")

    # Descarga directa de Plantilla.xlsx
    if os.path.exists("Plantilla.xlsx"):
        with open("Plantilla.xlsx", "rb") as f:
            st.download_button(
                label="📥 Descargar Plantilla.xlsx",
                data=f.read(),
                file_name="Plantilla_Oficial.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    # Créditos del creador y botón de apoyo
    st.markdown("---")
    st.markdown(
        '<div class="creator-card">👨‍🏫 Creado por<br><b>Javier Almeida</b></div>',
        unsafe_allow_html=True
    )
    if st.button("☕ Regálame un café", use_container_width=True, type="primary", key="btn_cafe_sidebar"):
        show_donation_dialog()


# ==========================================
# ÁREA PRINCIPAL
# ==========================================
st.markdown('<div class="main-title">📅 Automatizador de Planificación Semestral (16 Semanas / 4 Meses)</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="sub-title">Genera automáticamente el Plan de Clase Completo del Semestre en formato <b>Excel (.xlsx)</b> '
    'con 4 pestañas (<b>MES 1, MES 2, MES 3 y MES 4</b>), a partir de tu PEA (Word, PDF o Excel) '
    'conectado a los catálogos oficiales de la institución.</div>',
    unsafe_allow_html=True
)
st.markdown('<div class="creator-badge">👨‍🏫 Desarrollado por Javier Almeida</div>', unsafe_allow_html=True)

# Inicializar estados de sesión
if "pea_markdown" not in st.session_state:
    st.session_state["pea_markdown"] = ""
if "detected_units" not in st.session_state:
    st.session_state["detected_units"] = []
if "full_semester_bytes" not in st.session_state:
    st.session_state["full_semester_bytes"] = None
if "all_months_data" not in st.session_state:
    st.session_state["all_months_data"] = None
if "semester_md" not in st.session_state:
    st.session_state["semester_md"] = ""
if "unreplaced_tags" not in st.session_state:
    st.session_state["unreplaced_tags"] = []


# Si existe PEA.md en local y no se ha cargado uno nuevo, ofrecer cargarlo como base
if not st.session_state["pea_markdown"] and os.path.exists("PEA.md"):
    with open("PEA.md", "r", encoding="utf-8", errors="ignore") as f:
        st.session_state["pea_markdown"] = f.read()
        st.session_state["detected_units"] = detect_units(st.session_state["pea_markdown"])


col1, col2 = st.columns([1, 1], gap="large")

# ----------------------------------------------------
# COLUMNA 1: Carga de PEA y Parámetros Pedagógicos
# ----------------------------------------------------
with col1:
    st.markdown("### 📄 Paso 1: Documento Rector (PEA)")

    if os.path.exists("PEA.pdf") or os.path.exists("PEA.md"):
        st.markdown('<div class="badge-info">📘 PEA detectado en la carpeta del proyecto (PMCT-204: Sistemas Digitales)</div>', unsafe_allow_html=True)

    pea_file = st.file_uploader(
        "Sube tu PEA (Word .docx, PDF .pdf o Excel .xlsx):",
        type=["docx", "pdf", "xlsx", "xls", "md"],
        help="Soporta cualquier archivo curricular. Si no subes uno nuevo, se utilizará el PEA detectado en tu carpeta."
    )

    if pea_file is not None:
        file_bytes = pea_file.read()
        try:
            with st.spinner("Procesando PEA y analizando estructura curricular..."):
                md_content = parse_pea_file(file_bytes, pea_file.name)
                units = detect_units(md_content)
                st.session_state["pea_markdown"] = md_content
                st.session_state["detected_units"] = units

            st.success(f"✅ PEA procesado con éxito ({len(units)} unidades/secciones detectadas)")

        except Exception as e:
            st.error(f"Error al procesar el archivo PEA: {e}")

    if st.session_state["pea_markdown"]:
        with st.expander("👁️ Vista previa del contenido estructurado del PEA"):
            st.markdown(st.session_state["pea_markdown"][:2500] + "\n\n*(Continuación del PEA en memoria...)*")

    st.markdown("---")
    st.markdown("### 🎯 Paso 2: Configuración Pedagógica")

    col_ped1, col_ped2 = st.columns(2)
    with col_ped1:
        complexity = st.selectbox(
            "Nivel de Complejidad (Bloom):",
            options=[
                "Intermedio (Aplicar y Analizar)",
                "Inicial (Recordar y Comprender)",
                "Avanzado (Evaluar y Crear)"
            ],
            index=0
        )
        modality = st.selectbox(
            "Modalidad de la Sesión:",
            options=["Presencial", "Virtual / Sincrónico", "Híbrida"],
            index=0
        )

    with col_ped2:
        methodology = st.selectbox(
            "Metodología Predilecta:",
            options=[
                "Aprendizaje Basado en Problemas / Prácticas de Laboratorio",
                "Aula Invertida (Flipped Classroom)",
                "Estudio de Casos",
                "Aprendizaje Basado en Proyectos",
                "Taller Práctico y Simulación",
                "A criterio de la IA según el tema de cada semana"
            ],
            index=0
        )
        special_instructions = st.text_input(
            "Instrucciones particulares para la IA (opcional):",
            placeholder="Ej. Énfasis en prácticas de simulación Proteus/Tinkercad y guías Floyd"
        )


# ----------------------------------------------------
# COLUMNA 2: Plantilla Excel, Calendario de 16 Semanas y Metadatos
# ----------------------------------------------------
with col2:
    st.markdown("### 📝 Paso 3: Plantilla Excel y Calendario")

    template_source_mode = "local"
    uploaded_template = None

    if os.path.exists("Plantilla.xlsx"):
        st.markdown('<div class="badge-info">✅ Plantilla local detectada: Plantilla.xlsx (7 hojas con catálogos)</div>', unsafe_allow_html=True)
        use_custom = st.checkbox("Subir una plantilla Excel diferente", value=False)
        if use_custom:
            uploaded_template = st.file_uploader("Sube tu plantilla .xlsx personalizada:", type=["xlsx"])
            if uploaded_template:
                template_source_mode = "uploaded"
    else:
        uploaded_template = st.file_uploader("Sube la Plantilla Excel (.xlsx):", type=["xlsx"])
        template_source_mode = "uploaded"

    # Calendario automático de 16 Semanas (Lunes a Viernes)
    st.markdown("#### 📅 Calendario Semestral de 16 Semanas:")
    semester_start_date = st.date_input(
        "Fecha de inicio del Semestre (Lunes de la Semana 1):",
        value=datetime.now().date()
    )

    # Calcular los 16 intervalos de lunes a viernes
    calendar_dates = {}
    current_monday = semester_start_date

    # Si la fecha elegida no es lunes, ajustar al lunes más cercano
    if current_monday.weekday() != 0:
        current_monday = current_monday - timedelta(days=current_monday.weekday())

    for m in [1, 2, 3, 4]:
        calendar_dates[m] = []
        for w_idx in range(4):
            monday_w = current_monday
            friday_w = current_monday + timedelta(days=4)
            calendar_dates[m].append({
                "ini": monday_w.strftime("%d/%m/%Y"),
                "fin": friday_w.strftime("%d/%m/%Y")
            })
            current_monday = current_monday + timedelta(days=7)

    with st.expander("👁️ Ver cronograma calculado de las 16 semanas"):
        for m in [1, 2, 3, 4]:
            st.markdown(f"**Mes {m}:**")
            start_w = (m - 1) * 4 + 1
            for idx in range(4):
                w_num = start_w + idx
                st.caption(f"Semana {w_num}: {calendar_dates[m][idx]['ini']} hasta {calendar_dates[m][idx]['fin']}")

    st.markdown("#### 🏢 Metadatos Administrativos de la Asignatura:")
    with st.expander("Modificar datos de cabecera", expanded=False):
        mc1, mc2 = st.columns(2)
        with mc1:
            carrera_val = st.text_input("CARRERA:", value="Mecatrónica")
            asignatura_val = st.text_input("ASIGNATURA:", value="Sistemas Digitales")
            docente_val = st.text_input("DOCENTE:", value="Javier Almeida")
            horas_val = st.text_input("HORAS SEMANALES:", value="5")
            titulo3_val = st.text_input("TÍTULO 3er NIVEL:", value="Ingeniero Mecatrónico")
        with mc2:
            titulo4_val = st.text_input("TÍTULO 4to NIVEL:", value="Máster en Investigación en Educación")
            periodo_lec_val = st.text_input("PERIODO LECTIVO:", value="2026-II")
            periodo_acad_val = st.text_input("PERIODO ACADÉMICO:", value="2")
            paralelo_val = st.text_input("PARALELO(S):", value="A")
            jornada_val = st.text_input("JORNADA(S):", value="Matutina")
            aprobado_por_val = st.text_input("APROBADO POR:", value="Ing. Roberto Ortega")

    st.markdown("---")
    st.markdown("### 🚀 Paso 4: Generación Semestral")

    generate_all_btn = st.button("⚡ GENERAR PLANIFICACIÓN COMPLETA (4 MESES / 16 SEMANAS)", type="primary", use_container_width=True)

    if generate_all_btn:
        if not api_key:
            st.error("❌ Por favor ingresa tu API Key de Gemini en la barra lateral.")
        elif not st.session_state["pea_markdown"]:
            st.error("❌ Por favor sube un archivo PEA (.docx, .pdf o .xlsx) en el Paso 1.")
        else:
            try:
                progress_bar = st.progress(0, text="Iniciando planificación de las 16 semanas...")

                def update_progress(m_num, msg):
                    pct = int(m_num * 24)
                    progress_bar.progress(pct, text=msg)

                # Generar los 4 meses encadenados
                with st.spinner(f"Procesando con {selected_provider} ({selected_model}) y catálogos institucionales..."):
                    all_months_data = generate_full_semester_ai(
                        api_key=api_key,
                        pea_content=st.session_state["pea_markdown"],
                        calendar_dates=calendar_dates,
                        asignatura=asignatura_val,
                        complexity=complexity,
                        methodology=methodology,
                        modality=modality,
                        special_instructions=special_instructions,
                        model_name=selected_model,
                        provider=selected_provider,
                        progress_callback=update_progress
                    )
                    st.session_state["all_months_data"] = all_months_data

                    progress_bar.progress(95, text="Maquetando las 4 hojas en Excel (MES 1 a 4) y la RÚBRICA de evaluación...")

                    metadata_dict = {
                        "carrera": carrera_val,
                        "asignatura": asignatura_val,
                        "docente": docente_val,
                        "horas_semanales": horas_val,
                        "titulo_3": titulo3_val,
                        "titulo_4": titulo4_val,
                        "periodo_lectivo": periodo_lec_val,
                        "periodo_academico": periodo_acad_val,
                        "paralelo": paralelo_val,
                        "jornada": jornada_val,
                        "aprobado_por": aprobado_por_val
                    }

                    template_to_use = uploaded_template if (template_source_mode == "uploaded" and uploaded_template) else "Plantilla.xlsx"
                    excel_stream = generate_full_semester_excel(
                        template_source=template_to_use,
                        all_months_data=all_months_data,
                        metadata=metadata_dict,
                        rubrica_path="Rubrica.md"
                    )

                    # Auditoría de Integridad: Convertir a Markdown y verificar 0 etiquetas {{...}}
                    semester_md = convert_semester_excel_to_markdown(excel_stream)
                    unreplaced_tags = audit_markdown_for_tags(semester_md)

                    st.session_state["full_semester_bytes"] = excel_stream
                    st.session_state["semester_md"] = semester_md
                    st.session_state["unreplaced_tags"] = unreplaced_tags

                    # Guardar automáticamente copia local en Excel y Markdown
                    clean_subj = re.sub(r'[^a-zA-Z0-9_]', '_', asignatura_val or 'Asignatura')
                    with open(f"Plan_Semestral_16_Semanas_{clean_subj}.xlsx", "wb") as f_x:
                        f_x.write(excel_stream.getvalue())
                    with open(f"Plan_Semestral_16_Semanas_{clean_subj}.md", "w", encoding="utf-8") as f_m:
                        f_m.write(semester_md)

                    progress_bar.progress(100, text="✨ ¡Planificación Semestral de 16 Semanas generada y auditada con éxito!")

            except Exception as e:
                st.error(f"Ocurrió un error durante la generación semestral: {e}")


# ==========================================
# PASO 5: DESCARGA Y VISTA PREVIA SEMESTRAL
# ==========================================
if st.session_state["full_semester_bytes"] is not None and st.session_state["all_months_data"] is not None:
    st.markdown("---")
    st.markdown("## 📥 Descarga del Plan Semestral Completo (4 Meses / 16 Semanas + Rúbrica)")

    clean_subj = re.sub(r'[^a-zA-Z0-9_]', '_', asignatura_val or 'Asignatura')
    filename_xlsx = f"Plan_Semestral_16_Semanas_{clean_subj}.xlsx"
    filename_md = f"Plan_Semestral_16_Semanas_{clean_subj}.md"

    # Banner de Auditoría de Integridad
    unreplaced = st.session_state.get("unreplaced_tags", [])
    if unreplaced:
        st.warning(f"⚠️ Atención: Se detectaron {len(unreplaced)} etiquetas sin reemplazar: {unreplaced[:5]}")
    else:
        st.success("✅ **Auditoría de Integridad Exitosa:** 0 etiquetas residuales `{{...}}` en todo el documento semestral (16 semanas verificadas al 100%).")

    col_down1, col_down2 = st.columns([1, 1])
    with col_down1:
        st.download_button(
            label=f"💾 Descargar en Excel ({filename_xlsx})",
            data=st.session_state["full_semester_bytes"].getvalue(),
            file_name=filename_xlsx,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
    with col_down2:
        st.download_button(
            label=f"📄 Descargar Auditoría en Markdown ({filename_md})",
            data=st.session_state["semester_md"],
            file_name=filename_md,
            mime="text/markdown",
            use_container_width=True
        )

    # Pestañas interactivas de inspección para los 4 Meses y la Rúbrica
    st.markdown("### 📋 Vista Previa de los 4 Meses Planificados y Rúbrica:")
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📅 MES 1 (Semanas 1 a 4)",
        "📅 MES 2 (Semanas 5 a 8)",
        "📅 MES 3 (Semanas 9 a 12)",
        "📅 MES 4 (Semanas 13 a 16)",
        "📊 RÚBRICA DE EVALUACIÓN"
    ])

    all_data = st.session_state["all_months_data"]

    for m_idx, (tab, m_num) in enumerate(zip([tab1, tab2, tab3, tab4], [1, 2, 3, 4])):
        with tab:
            st.markdown(f"#### Contenido Didáctico - MES {m_num}")
            m_dict = all_data.get(m_num, {})
            start_w = (m_num - 1) * 4 + 1

            for w_local in range(1, 5):
                w_global = start_w + w_local - 1
                with st.expander(f"📌 Semana {w_global}: {m_dict.get(f'Tema-Subtemas{w_local}', '')[:60]}..."):
                    st.markdown(f"**Fechas:** {m_dict.get(f'fecha_ini{w_local}', '')} hasta {m_dict.get(f'fecha_fin{w_local}', '')}")
                    st.markdown(f"**Temas y Subtemas:**\n> {m_dict.get(f'Tema-Subtemas{w_local}', '')}")
                    st.markdown(f"**Resultado de Aprendizaje:**\n> {m_dict.get(f'Resultados_aprendizaje{w_local}', '')}")

                    c1, c2 = st.columns(2)
                    with c1:
                        st.markdown("**Estrategias Metodológicas (Catálogo Institucional):**")
                        for met_i in range(1, 6):
                            st.caption(f"{met_i}. {m_dict.get(f'Metodo{w_local}.{met_i}', '')}")
                    with c2:
                        st.markdown("**Habilidades Blandas (Catálogo Institucional):**")
                        for hab_i in range(1, 4):
                            st.caption(f"• {m_dict.get(f'Habilidad{w_local}.{hab_i}', '')}")

                    st.markdown("**Secuencia de Actividades:**")
                    a1, a2, a3 = st.columns(3)
                    with a1:
                        st.info(f"**Inicio:**\n{m_dict.get(f'Act_ini{w_local}', '')}")
                    with a2:
                        st.success(f"**Desarrollo:**\n{m_dict.get(f'Act_des{w_local}', '')}")
                    with a3:
                        st.warning(f"**Final:**\n{m_dict.get(f'Act_fin{w_local}', '')}")

                    st.markdown(f"**Actividad Autónoma:**\n> {m_dict.get(f'Act_aut{w_local}', '')}")

    with tab5:
        st.markdown("#### 📊 Rúbrica de Evaluación para Actividades Autónomas / Asincrónicas (10 Puntos)")
        st.caption("Esta rúbrica ha sido incluida como pestaña oficial **'RÚBRICA'** en tu archivo Excel inmediatamente después de MES 4.")
        if os.path.exists("Rubrica.md"):
            with open("Rubrica.md", "r", encoding="utf-8", errors="ignore") as f_rub:
                st.markdown(f_rub.read())
        else:
            st.info("Instrumento institucional de 4 criterios (Contenido, Aplicación, Análisis, Organización) generado con éxito en el Excel.")


# ==========================================
# PIE DE PÁGINA (Créditos y Apoyo)
# ==========================================
st.markdown("---")
f1, f2, f3 = st.columns([1, 1, 1])
with f2:
    if st.button("☕ ¿Te fue útil? Regálame un café", use_container_width=True, key="btn_cafe_footer"):
        show_donation_dialog()
st.markdown(
    '<div class="app-footer">© PlanClase AI · Creado por <b>Javier Almeida</b> · '
    'Herramienta gratuita para docentes</div>',
    unsafe_allow_html=True
)
