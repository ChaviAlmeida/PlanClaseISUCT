"""
Aplicación Principal Streamlit: Automatizador de Planificación Semestral (16 Semanas / 4 Meses) en Excel.
Basado en Plantilla.xlsx, catálogos institucionales y Google Gemini.
Soporta carga de PEA en Word (.docx), PDF (.pdf) y Excel (.xlsx).
"""

import hashlib
import os
import re
from datetime import datetime, timedelta
from pathlib import Path
import streamlit as st
from dotenv import load_dotenv

load_dotenv()

from pea_parser import detect_subject, detect_units, extract_word_week_requirements, parse_pea_file
from gemini_service import (
    AI_PROVIDERS,
    AUTO_PROVIDERS,
    ModelAvailability,
    generate_full_semester_ai,
    get_automatic_models,
    test_provider_connection,
)
from excel_generator import (
    generate_full_semester_excel,
    convert_semester_excel_to_markdown,
    audit_markdown_for_tags
)
from catalog_service import get_catalogs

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

    api_key = api_key.strip()
    selected_model = prov_cfg["default_model"]
    candidate_models = None
    key_identity = (selected_provider, hashlib.sha256(api_key.encode()).hexdigest())
    health_by_key = st.session_state.setdefault("ai_model_health", {})
    availability = health_by_key.setdefault(key_identity, ModelAvailability()) if api_key else None

    if not api_key:
        st.warning(f"Ingresa tu API Key de {selected_provider}.")
        st.markdown(f"[Obtener clave de {selected_provider}]({prov_cfg['help_url']})")
    else:
        automatic = False
        available = []
        eligible = []
        if selected_provider in AUTO_PROVIDERS:
            automatic = st.radio(
                "Selección del modelo",
                ["Automático · nivel gratuito", "Manual"],
                horizontal=True,
            ).startswith("Automático")
            refresh = st.button("Actualizar catálogo de modelos", use_container_width=True)
            catalogs_by_key = st.session_state.setdefault("ai_catalogs_by_key", {})
            catalog = catalogs_by_key.get(key_identity)
            if refresh or catalog is None:
                with st.spinner("Consultando el catálogo del proveedor..."):
                    try:
                        models = get_automatic_models(selected_provider, api_key)
                        catalog = {"models": models, "error": ""}
                    except Exception:
                        catalog = {
                            "models": catalog["models"] if catalog else [],
                            "error": "No se pudo consultar el catálogo. Comprueba la clave o la conexión.",
                        }
                catalogs_by_key[key_identity] = catalog
            available = [model for model in catalog["models"] if model not in availability.unavailable]
            eligible = availability.ready(available)
            if availability.preferred in eligible:
                eligible = [availability.preferred, *[model for model in eligible if model != availability.preferred]]

            if automatic:
                candidate_models = eligible
                selected_model = eligible[0] if eligible else ""
                if selected_provider in {"Google Gemini", "Groq Cloud"}:
                    st.caption("Los modelos admiten nivel gratuito. El proveedor aplica el plan de tu cuenta.")
                if not eligible:
                    st.warning(catalog["error"] or "No hay un modelo gratuito disponible en este momento.")
            if availability.unavailable:
                st.caption("Retirados para esta clave (404): " + ", ".join(sorted(availability.unavailable)))
            cooling = [model for model in available if model not in eligible]
            if cooling:
                st.caption("En pausa por saturación o cuota: " + ", ".join(cooling))

        if not automatic:
            defaults = [] if selected_provider == "Google Gemini" else prov_cfg["models"]
            options = list(dict.fromkeys([
                *available, *[model for model in defaults if model not in availability.unavailable],
            ]))
            selected_model = st.selectbox(f"Modelo ({selected_provider})", options) if options else ""
            custom = st.text_input("Modelo personalizado (opcional)", key=f"custom_model_{selected_provider}")
            selected_model = custom.strip() or selected_model
            if selected_provider == "Google Gemini":
                selected_model = selected_model.removeprefix("models/")
            if selected_model in availability.unavailable:
                st.warning(f"{selected_model} devolvió 404 para esta clave. Elige otro modelo.")
                selected_model = ""
            if selected_model and eligible and st.checkbox("Cambiar a un modelo gratuito si falla el seleccionado", value=True):
                candidate_models = [selected_model, *[model for model in eligible if model != selected_model]]

        if candidate_models:
            st.caption("Orden de respaldo: " + " → ".join(candidate_models))
        if selected_model and st.button("Comprobar modelo seleccionado", use_container_width=True):
            with st.spinner(f"Comprobando salida JSON con {selected_model}..."):
                ok, message = test_provider_connection(selected_provider, api_key, selected_model, availability)
            if ok:
                st.success(message)
            else:
                st.warning(message)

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
if "full_semester_bytes" not in st.session_state:
    st.session_state["full_semester_bytes"] = None
if "all_months_data" not in st.session_state:
    st.session_state["all_months_data"] = None
if "semester_md" not in st.session_state:
    st.session_state["semester_md"] = ""
if "unreplaced_tags" not in st.session_state:
    st.session_state["unreplaced_tags"] = []


col1, col2 = st.columns([1, 1], gap="large")

# ----------------------------------------------------
# COLUMNA 1: Carga de PEA y Parámetros Pedagógicos
# ----------------------------------------------------
with col1:
    st.markdown("### 📄 Paso 1: Documento Rector (PEA)")

    pea_file = st.file_uploader(
        "Sube tu PEA (Word, PDF, Excel o Markdown)",
        type=["docx", "pdf", "xlsx", "md"],
        help="Si no subes un archivo, se usa el PEA local cuando está disponible.",
    )
    pea_markdown = ""
    pea_identity = None
    asignatura = ""
    week_requirements = {}
    local_pea = next((Path(name) for name in ("PEA.md", "PEA.pdf") if Path(name).is_file()), None)
    if pea_file is not None or local_pea is not None:
        try:
            if pea_file is not None:
                filename, content = pea_file.name, pea_file.getvalue()
            else:
                filename, content = local_pea.name, local_pea.read_bytes()
            identity = (filename, hashlib.sha256(content).hexdigest())
            loaded = st.session_state.get("parsed_pea")
            if loaded is None or loaded["identity"] != identity or "week_requirements" not in loaded:
                with st.spinner("Procesando el PEA..."):
                    markdown = parse_pea_file(content, filename)
                    if not markdown.strip():
                        raise ValueError("El archivo no contiene texto curricular legible.")
                    loaded = {
                        "identity": identity,
                        "markdown": markdown,
                        "subject": detect_subject(markdown, filename),
                        "units": len(detect_units(markdown)),
                        "week_requirements": extract_word_week_requirements(content)
                        if filename.lower().endswith(".docx") else {},
                    }
                    st.session_state["parsed_pea"] = loaded
            pea_identity, pea_markdown, asignatura = identity, loaded["markdown"], loaded["subject"]
            week_requirements = loaded["week_requirements"]
            st.caption(f"PEA activo: {filename} · {loaded['units']} secciones detectadas")
            if asignatura:
                st.write(f"Asignatura: {asignatura}")
            with st.expander("Vista previa del contenido del PEA"):
                st.markdown(pea_markdown[:2500])
        except Exception as exc:
            st.error(f"Error al procesar el PEA seleccionado: {exc}")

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
            placeholder="Ej. Priorizar prácticas con los recursos indicados en el PEA"
        )


# ----------------------------------------------------
# COLUMNA 2: Plantilla Excel y calendario de 16 semanas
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
    metadata = {}
    with st.expander("Modificar datos de cabecera"):
        left, right = st.columns(2)
        with left:
            metadata["carrera"] = st.text_input("CARRERA:").strip()
            metadata["asignatura"] = st.text_input("ASIGNATURA:").strip()
            metadata["docente"] = st.text_input("DOCENTE:").strip()
            metadata["horas_semanales"] = st.text_input("HORAS SEMANALES:").strip()
            metadata["titulo_3"] = st.text_input("TÍTULO 3er NIVEL:").strip()
        with right:
            metadata["titulo_4"] = st.text_input("TÍTULO 4to NIVEL:").strip()
            metadata["periodo_lectivo"] = st.text_input("PERIODO LECTIVO:").strip()
            metadata["periodo_academico"] = st.text_input("PERIODO ACADÉMICO:").strip()
            metadata["paralelo"] = st.text_input("PARALELO(S):").strip()
            metadata["jornada"] = st.text_input("JORNADA(S):").strip()
            metadata["aprobado_por"] = st.text_input("APROBADO POR:").strip()

    st.markdown("---")
    st.markdown("### 🚀 Paso 4: Generación Semestral")

    generation_subject = asignatura or metadata["asignatura"] or "Asignatura del PEA"
    run_identity = hashlib.sha256(
        repr((
            pea_identity, calendar_dates, generation_subject, complexity,
            methodology, modality, special_instructions,
        )).encode()
    ).hexdigest()
    run = st.session_state.get("generation_checkpoint")
    if run and run["identity"] != run_identity:
        run = None
    saved_weeks = len(run["models"]) if run else 0
    if saved_weeks:
        st.info(f"Hay {saved_weeks} semanas validadas. Puedes reanudar con otro modelo, clave o proveedor.")
    button_label = "Reanudar planificación" if saved_weeks else "Generar planificación completa (16 semanas)"
    generate_all_btn = st.button(button_label, type="primary", use_container_width=True, key="generate_semester")

    if generate_all_btn:
        if not api_key:
            st.error(f"Ingresa una API Key de {selected_provider} en la barra lateral.")
        elif not selected_model:
            st.error("No hay un modelo disponible. Actualiza el catálogo o selecciona otro proveedor o modelo.")
        elif not pea_markdown:
            st.error("Sube un archivo PEA (.docx, .pdf o .xlsx) en el Paso 1.")
        else:
            try:
                if run is None:
                    run = {"identity": run_identity, "months": {}, "models": {}}
                    st.session_state["generation_checkpoint"] = run

                progress_bar = st.progress(0, text="Iniciando planificación de las 16 semanas...")

                def update_progress(m_num, msg):
                    pct = int(m_num * 24)
                    progress_bar.progress(pct, text=msg)

                # Generar los 4 meses encadenados
                with st.spinner(f"Procesando el PEA con {selected_provider}..."):
                    all_months_data = generate_full_semester_ai(
                        api_key=api_key,
                        pea_content=pea_markdown,
                        calendar_dates=calendar_dates,
                        asignatura=generation_subject,
                        complexity=complexity,
                        methodology=methodology,
                        modality=modality,
                        special_instructions=special_instructions,
                        model_name=selected_model,
                        provider=selected_provider,
                        progress_callback=update_progress,
                        candidate_models=candidate_models,
                        checkpoint=run["months"],
                        model_log=run["models"],
                        availability=availability,
                        week_requirements=week_requirements,
                    )
                    progress_bar.progress(95, text="Preparando los cuatro planes mensuales y las rúbricas por actividad...")

                    template_to_use = uploaded_template if (template_source_mode == "uploaded" and uploaded_template) else "Plantilla.xlsx"
                    excel_stream = generate_full_semester_excel(
                        template_source=template_to_use,
                        all_months_data=all_months_data,
                        metadata=metadata,
                        rubrica_path="Rubrica.md",
                        clear_administrative=True,
                    )

                    # Auditoría de Integridad: Convertir a Markdown y verificar 0 etiquetas {{...}}
                    semester_md = convert_semester_excel_to_markdown(excel_stream)
                    unreplaced_tags = audit_markdown_for_tags(semester_md)

                    # Guardar automáticamente copia local en Excel y Markdown
                    output_subject = metadata["asignatura"] or asignatura
                    clean_subj = re.sub(r"[^\w]+", "_", output_subject).strip("_") or "Asignatura"
                    plan_name = f"Plan_Semestral_16_Semanas_{clean_subj}"
                    output_name = plan_name
                    version = 2
                    while os.path.exists(f"{output_name}.xlsx") or os.path.exists(f"{output_name}.md"):
                        output_name = f"{plan_name}_v{version}"
                        version += 1
                    with open(f"{output_name}.xlsx", "wb") as f_x:
                        f_x.write(excel_stream.getvalue())
                    with open(f"{output_name}.md", "w", encoding="utf-8") as f_m:
                        f_m.write(semester_md)

                    st.session_state["all_months_data"] = all_months_data
                    st.session_state["plan_models"] = dict(run["models"])
                    st.session_state["full_semester_bytes"] = excel_stream
                    st.session_state["semester_md"] = semester_md
                    st.session_state["unreplaced_tags"] = unreplaced_tags

                    st.session_state["plan_pea_identity"] = pea_identity
                    st.session_state["plan_output_name"] = output_name
                    st.session_state.pop("generation_checkpoint", None)
                    progress_bar.progress(100, text="✨ ¡Planificación Semestral de 16 Semanas generada y auditada con éxito!")

            except Exception as e:
                st.error(f"Ocurrió un error durante la generación semestral: {e}")
                saved = st.session_state.get("generation_checkpoint", {}).get("models", {})
                if saved:
                    st.info(f"Se conservaron {len(saved)} semanas verificadas. Puedes reanudar en esta pestaña incluso si cambias de proveedor.")


# ==========================================
# PASO 5: DESCARGA Y VISTA PREVIA SEMESTRAL
# ==========================================
if (
    st.session_state["full_semester_bytes"] is not None
    and st.session_state["all_months_data"] is not None
    and pea_identity == st.session_state.get("plan_pea_identity")
):
    st.markdown("---")
    st.markdown("## 📥 Descarga del plan semestral con rúbricas por actividad")

    output_name = st.session_state["plan_output_name"]
    filename_xlsx = f"{output_name}.xlsx"
    filename_md = f"{output_name}.md"

    # Banner de Auditoría de Integridad
    unreplaced = st.session_state.get("unreplaced_tags", [])
    if unreplaced:
        st.warning(f"⚠️ Atención: Se detectaron {len(unreplaced)} etiquetas sin reemplazar: {unreplaced[:5]}")
    else:
        st.success("✅ El documento generado no contiene etiquetas pendientes de la plantilla.")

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

    st.markdown("### 📋 Vista previa de los cuatro meses")
    st.caption("En el Excel, selecciona una actividad para abrir su rúbrica o usa «Ver rúbricas de la semana» para consultar las cuatro.")
    month_tabs = st.tabs([
        "📅 MES 1 (Semanas 1 a 4)",
        "📅 MES 2 (Semanas 5 a 8)",
        "📅 MES 3 (Semanas 9 a 12)",
        "📅 MES 4 (Semanas 13 a 16)",
    ])

    all_data = st.session_state["all_months_data"]

    for m_num, tab in enumerate(month_tabs, start=1):
        with tab:
            st.markdown(f"#### Contenido Didáctico - MES {m_num}")
            m_dict = all_data.get(m_num, {})
            start_w = (m_num - 1) * 4 + 1
            model_log = st.session_state.get("plan_models", {})
            used = [
                f"semana {week}: {model_log[week]}"
                for week in range(start_w, start_w + 4) if week in model_log
            ]
            if used:
                st.caption("Modelos utilizados · " + " | ".join(used))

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
