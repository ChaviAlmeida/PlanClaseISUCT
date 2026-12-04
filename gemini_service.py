"""
Módulo de integración con la API de Google Gemini para la generación semestral (16 semanas / 4 meses).
Conecta con los catálogos oficiales institucionales y genera progresivamente cada mes
con 5 estrategias y 3 habilidades blandas oficiales por semana.
"""

import json
import os
import re
from typing import Dict, Any, Optional, List, Callable, Tuple
import requests
from catalog_service import get_strategies_list, get_soft_skills_list

GENAI_SDK = None
try:
    from google import genai
    from google.genai import types as genai_types
    GENAI_SDK = "google-genai"
except ImportError:
    try:
        import google.generativeai as legacy_genai
        GENAI_SDK = "legacy"
    except ImportError:
        GENAI_SDK = None


# Catálogo de Proveedores de IA soportados
AI_PROVIDERS = {
    "Google Gemini": {
        "default_model": "gemini-flash-lite-latest",
        "models": [
            "gemini-flash-lite-latest",
            "gemini-flash-latest",
            "gemini-2.0-flash",
            "gemini-1.5-flash",
            "gemini-2.0-flash-lite",
        ],
        "key_prefix": "AIza...",
        "help_url": "https://aistudio.google.com/app/apikey",
        "info": "Gratuito y rápido con Google AI Studio.",
    },
    "Groq Cloud": {
        "default_model": "llama-3.3-70b-versatile",
        "models": [
            "llama-3.3-70b-versatile",
            "llama-3.1-8b-instant",
            "mixtral-8x7b-32768",
        ],
        "key_prefix": "gsk_...",
        "help_url": "https://console.groq.com/keys",
        "info": "Ultra rápido y con nivel gratuito generoso.",
    },
    "OpenRouter": {
        "default_model": "deepseek/deepseek-chat",
        "models": [
            "deepseek/deepseek-chat",
            "meta-llama/llama-3.3-70b-instruct",
            "anthropic/claude-3.5-sonnet",
            "openai/gpt-4o-mini",
            "google/gemini-2.0-flash-001",
        ],
        "key_prefix": "sk-or-...",
        "help_url": "https://openrouter.ai/keys",
        "info": "Agregador universal: modelos gratuitos y con créditos (DeepSeek, Llama, Claude).",
    },
    "OpenAI": {
        "default_model": "gpt-4o-mini",
        "models": [
            "gpt-4o-mini",
            "gpt-4o",
        ],
        "key_prefix": "sk-...",
        "help_url": "https://platform.openai.com/api-keys",
        "info": "Modelos de OpenAI (requiere saldo/créditos en la cuenta).",
    },
    "Anthropic Claude": {
        "default_model": "claude-3-5-haiku-20241022",
        "models": [
            "claude-3-5-haiku-20241022",
            "claude-3-5-sonnet-20241022",
        ],
        "key_prefix": "sk-ant-...",
        "help_url": "https://console.anthropic.com/settings/keys",
        "info": "Modelos Claude de Anthropic (requiere saldo en la consola).",
    },
}

# Modelos oficiales válidos de Google Gemini (priorizando el modelo activo y validado en pruebas)
DEFAULT_MODEL = "gemini-flash-lite-latest"
VERIFIED_FREE_MODELS = AI_PROVIDERS["Google Gemini"]["models"]

# Modelos descontinuados por Google o restringidos en v1beta que deben excluirse
DEPRECATED_OR_RESTRICTED_MODELS = {
    "gemini-2.5-flash",
    "gemini-1.5-pro",
    "gemini-3.8-flash",
}


def get_available_models(api_key: str) -> List[str]:
    """
    Consulta a la API de Google Gemini qué modelos están habilitados
    específicamente para la API Key provista por el docente, filtrando
    modelos retirados o restringidos.
    """
    if not api_key or not api_key.strip():
        return VERIFIED_FREE_MODELS

    clean_key = api_key.strip()
    try:
        if GENAI_SDK == "google-genai":
            from google import genai
            client = genai.Client(api_key=clean_key)
            found_models = []
            for m in client.models.list():
                actions = getattr(m, "supported_actions", []) or []
                if not actions or "generateContent" in actions:
                    name = m.name.replace("models/", "") if m.name else ""
                    if (
                        name
                        and ("gemini" in name.lower())
                        and ("embed" not in name.lower())
                        and ("vision" not in name.lower())
                        and (name not in DEPRECATED_OR_RESTRICTED_MODELS)
                    ):
                        found_models.append(name)
            if found_models:
                # Ordenar poniendo primero los modelos prioritarios recomendados
                prioritized = [m for m in VERIFIED_FREE_MODELS if m in found_models]
                others = [m for m in found_models if m not in prioritized]
                result = prioritized + others
                return result if result else VERIFIED_FREE_MODELS
    except Exception as e:
        print(f"Aviso: No se pudo consultar la lista dinámica de modelos ({e}). Usando lista estándar.")

    return VERIFIED_FREE_MODELS


def call_provider_api(
    provider: str,
    api_key: str,
    model_name: str,
    system_prompt: str,
    user_prompt: str
) -> str:
    """
    Despacha la petición a la API correspondiente según el proveedor seleccionado:
    Google Gemini, Groq Cloud, OpenRouter, OpenAI o Anthropic Claude.
    """
    clean_key = api_key.strip()

    if provider == "Google Gemini":
        if GENAI_SDK == "google-genai":
            from google import genai
            from google.genai import types
            client = genai.Client(api_key=clean_key)
            response = client.models.generate_content(
                model=model_name,
                contents=user_prompt,
                config=types.GenerateContentConfig(
                    system_instruction=system_prompt,
                    response_mime_type="application/json",
                    temperature=0.3,
                )
            )
            return response.text or ""
        elif GENAI_SDK == "legacy":
            import google.generativeai as legacy_genai
            legacy_genai.configure(api_key=clean_key)
            model = legacy_genai.GenerativeModel(
                model_name=model_name,
                system_instruction=system_prompt,
                generation_config={
                    "response_mime_type": "application/json",
                    "temperature": 0.3,
                }
            )
            resp = model.generate_content(user_prompt)
            return resp.text or ""
        else:
            raise RuntimeError("SDK de Google GenAI no disponible en este entorno.")

    elif provider in ["Groq Cloud", "OpenRouter", "OpenAI"]:
        if provider == "Groq Cloud":
            endpoint = "https://api.groq.com/openai/v1/chat/completions"
        elif provider == "OpenRouter":
            endpoint = "https://openrouter.ai/api/v1/chat/completions"
        else:
            endpoint = "https://api.openai.com/v1/chat/completions"

        headers = {
            "Authorization": f"Bearer {clean_key}",
            "Content-Type": "application/json"
        }
        if provider == "OpenRouter":
            headers["HTTP-Referer"] = "https://github.com/PlanClaseAI"
            headers["X-Title"] = "PlanClase AI"

        payload = {
            "model": model_name,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt}
            ],
            "temperature": 0.3,
            "response_format": {"type": "json_object"}
        }

        resp = requests.post(endpoint, headers=headers, json=payload, timeout=120)
        if resp.status_code != 200:
            raise RuntimeError(f"Error {resp.status_code} desde {provider}: {resp.text}")
        data = resp.json()
        return data["choices"][0]["message"]["content"]

    elif provider == "Anthropic Claude":
        endpoint = "https://api.anthropic.com/v1/messages"
        headers = {
            "x-api-key": clean_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json"
        }
        payload = {
            "model": model_name,
            "system": system_prompt,
            "messages": [
                {"role": "user", "content": user_prompt + "\n\nResponde ÚNICAMENTE con el objeto JSON solicitado, sin explicaciones ni markdown."}
            ],
            "max_tokens": 4096,
            "temperature": 0.3
        }
        resp = requests.post(endpoint, headers=headers, json=payload, timeout=120)
        if resp.status_code != 200:
            raise RuntimeError(f"Error {resp.status_code} desde Anthropic: {resp.text}")
        data = resp.json()
        content_blocks = data.get("content", [])
        text_parts = [b.get("text", "") for b in content_blocks if b.get("type") == "text"]
        return "".join(text_parts)

    else:
        raise ValueError(f"Proveedor de IA no reconocido: {provider}")


def test_provider_connection(provider: str, api_key: str, model_name: str) -> Tuple[bool, str]:
    """Prueba la conexión con cualquier proveedor enviando un saludo simple."""
    try:
        if not api_key or not api_key.strip():
            return False, "La API Key no puede estar vacía."

        clean_key = api_key.strip()
        if provider == "Google Gemini":
            avail = get_available_models(clean_key)
            from google import genai
            test_client = genai.Client(api_key=clean_key)
            test_models = [model_name] + [m for m in avail if m != model_name]
            for m in test_models:
                try:
                    test_client.models.generate_content(model=m, contents="hola")
                    return True, f"¡Conexión verificada exitosamente con Google Gemini ({m})!"
                except Exception:
                    continue
            return False, "No se pudo conectar con ningún modelo de Gemini disponible."

        elif provider in ["Groq Cloud", "OpenRouter", "OpenAI"]:
            if provider == "Groq Cloud":
                endpoint = "https://api.groq.com/openai/v1/chat/completions"
            elif provider == "OpenRouter":
                endpoint = "https://openrouter.ai/api/v1/chat/completions"
            else:
                endpoint = "https://api.openai.com/v1/chat/completions"

            headers = {
                "Authorization": f"Bearer {clean_key}",
                "Content-Type": "application/json"
            }
            if provider == "OpenRouter":
                headers["HTTP-Referer"] = "https://github.com/PlanClaseAI"
                headers["X-Title"] = "PlanClase AI"

            payload = {
                "model": model_name,
                "messages": [{"role": "user", "content": "hola"}],
                "max_tokens": 10
            }
            resp = requests.post(endpoint, headers=headers, json=payload, timeout=20)
            if resp.status_code == 200:
                return True, f"¡Conexión verificada exitosamente con {provider} ({model_name})!"
            else:
                return False, f"Error {resp.status_code} desde {provider}: {resp.text}"

        elif provider == "Anthropic Claude":
            endpoint = "https://api.anthropic.com/v1/messages"
            headers = {
                "x-api-key": clean_key,
                "anthropic-version": "2023-06-01",
                "content-type": "application/json"
            }
            payload = {
                "model": model_name,
                "messages": [{"role": "user", "content": "hola"}],
                "max_tokens": 10
            }
            resp = requests.post(endpoint, headers=headers, json=payload, timeout=20)
            if resp.status_code == 200:
                return True, f"¡Conexión verificada exitosamente con Anthropic ({model_name})!"
            else:
                return False, f"Error {resp.status_code} desde Anthropic: {resp.text}"

        return False, f"Proveedor desconocido: {provider}"
    except Exception as e:
        return False, str(e)


SYSTEM_INSTRUCTION_SEMESTRE = """
Eres un especialista senior en Planificación Curricular y Docencia Universitaria en Ingeniería y Ciencias Aplicadas.
Tu misión es estructurar la planificación didáctica oficial para un mes específico (bloque de 4 semanas)
a partir del documento rector PEA (Proceso de Enseñanza-Aprendizaje).

REGLAS INSTITUCIONALES CRÍTICAS:
1. Debes seleccionar las Estrategias Metodológicas (MetodoX.Y) EXCLUSIVAMENTE de la lista de estrategias oficiales provista.
2. Debes seleccionar las Habilidades Blandas (HabilidadX.Y) EXCLUSIVAMENTE de la lista de habilidades oficiales provista.
3. Debes detallar los contenidos del PEA específicos para las 4 semanas asignadas a este mes.
4. Para cada una de las 4 semanas debes formular:
   - Tema-Subtemas: Contenidos temáticos precisos según el PEA.
   - Resultados_aprendizaje: Resultado observable redactado en tercera persona.
   - 5 Métodos del catálogo oficial.
   - 3 Habilidades blandas del catálogo oficial.
   - Actividades de Inicio (activación de saberes previos y motivación con tiempos).
   - Actividades de Desarrollo (exposición dialogada, prácticas de laboratorio y trabajo colaborativo).
   - Actividades Finales (evaluación formativa, retroalimentación y síntesis).
   - Actividad Autónoma (trabajo independiente, preparación de reportes o ejercicios).

REGLA DE FORMATO:
Debes responder ÚNICAMENTE con un objeto JSON válido, sin delimitadores explicativos adicionales.
"""


PROMPT_TEMPLATE_MONTH = """
A continuación tienes el contenido del PEA oficial a planificar:

```markdown
{pea_content}
```

Parámetros de este Bloque Mensual:
- Mes a Planificar: MES {month_number} (Semanas del Semestre: {start_week} a {end_week})
- Asignatura: {asignatura}
- Nivel de Complejidad: {complexity}
- Metodología sugerida: {methodology}
- Modalidad: {modality}
- Instrucciones particulares del docente: {special_instructions}

CATÁLOGO OFICIAL DE ESTRATEGIAS METODOLÓGICAS (Selecciona exactamente 5 por semana de aquí):
{strategies_catalog}

CATÁLOGO OFICIAL DE HABILIDADES BLANDAS (Selecciona exactamente 3 por semana de aquí):
{skills_catalog}

Genera la planificación de las 4 semanas de este mes y responde con un JSON que tenga EXACTAMENTE esta estructura:

{{
  "semana_1": {{
    "Tema-Subtemas1": "Temas y subtemas de la semana {start_week}",
    "Resultados_aprendizaje1": "Resultado de aprendizaje de la semana {start_week}",
    "Metodo1.1": "Estrategia 1",
    "Metodo1.2": "Estrategia 2",
    "Metodo1.3": "Estrategia 3",
    "Metodo1.4": "Estrategia 4",
    "Metodo1.5": "Estrategia 5",
    "Habilidad1.1": "Habilidad blanda 1",
    "Habilidad1.2": "Habilidad blanda 2",
    "Habilidad1.3": "Habilidad blanda 3",
    "Act_ini1": "Actividades de inicio",
    "Act_des1": "Actividades de desarrollo",
    "Act_fin1": "Actividades de cierre/final",
    "Act_aut1": "Actividad autónoma asignada"
  }},
  "semana_2": {{
    "Tema-Subtemas2": "Temas y subtemas de la semana {w2}",
    "Resultados_aprendizaje2": "Resultado de aprendizaje de la semana {w2}",
    "Metodo2.1": "Estrategia 1",
    "Metodo2.2": "Estrategia 2",
    "Metodo2.3": "Estrategia 3",
    "Metodo2.4": "Estrategia 4",
    "Metodo2.5": "Estrategia 5",
    "Habilidad2.1": "Habilidad blanda 1",
    "Habilidad2.2": "Habilidad blanda 2",
    "Habilidad2.3": "Habilidad blanda 3",
    "Act_ini2": "Actividades de inicio",
    "Act_des2": "Actividades de desarrollo",
    "Act_fin2": "Actividades de cierre/final",
    "Act_aut2": "Actividad autónoma asignada"
  }},
  "semana_3": {{
    "Tema-Subtemas3": "Temas y subtemas de la semana {w3}",
    "Resultados_aprendizaje3": "Resultado de aprendizaje de la semana {w3}",
    "Metodo3.1": "Estrategia 1",
    "Metodo3.2": "Estrategia 2",
    "Metodo3.3": "Estrategia 3",
    "Metodo3.4": "Estrategia 4",
    "Metodo3.5": "Estrategia 5",
    "Habilidad3.1": "Habilidad blanda 1",
    "Habilidad3.2": "Habilidad blanda 2",
    "Habilidad3.3": "Habilidad blanda 3",
    "Act_ini3": "Actividades de inicio",
    "Act_des3": "Actividades de desarrollo",
    "Act_fin3": "Actividades de cierre/final",
    "Act_aut3": "Actividad autónoma asignada"
  }},
  "semana_4": {{
    "Tema-Subtemas4": "Temas y subtemas de la semana {w4}",
    "Resultados_aprendizaje4": "Resultado de aprendizaje de la semana {w4}",
    "Metodo4.1": "Estrategia 1",
    "Metodo4.2": "Estrategia 2",
    "Metodo4.3": "Estrategia 3",
    "Metodo4.4": "Estrategia 4",
    "Metodo4.5": "Estrategia 5",
    "Habilidad4.1": "Habilidad blanda 1",
    "Habilidad4.2": "Habilidad blanda 2",
    "Habilidad4.3": "Habilidad blanda 3",
    "Act_ini4": "Actividades de inicio",
    "Act_des4": "Actividades de desarrollo",
    "Act_fin4": "Actividades de cierre/final",
    "Act_aut4": "Actividad autónoma asignada"
  }}
}}
"""


def clean_json_response(raw_text: str) -> Dict[str, Any]:
    """Limpia y parsea la respuesta JSON recibida desde la API de Gemini."""
    text = raw_text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\s*```$", "", text)
        text = text.strip()

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        match = re.search(r"(\{.*\})", text, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(1))
            except json.JSONDecodeError:
                pass
        raise ValueError(f"No se pudo decodificar la respuesta JSON de Gemini:\n{text[:500]}")


def flatten_monthly_plan(nested_plan: Dict[str, Any], month_number: int = 1) -> Dict[str, str]:
    """
    Aplana y normaliza el diccionario mensual devuelto por la IA.
    Detecta automáticamente las 4 semanas del mes, resuelve discrepancias de nombrado
    (con o sin sufijo numérico, subobjetos de actividades o listas) y asegura que
    ninguna etiqueta quede vacía o sin mapear.
    """
    flat: Dict[str, str] = {}
    official_strategies = get_strategies_list()
    official_skills = get_soft_skills_list()

    # Identificar las claves de las semanas (semana_1..4, semana 1..4, etc.)
    sorted_week_keys = []
    for k in nested_plan.keys():
        nums = re.findall(r"\d+", str(k))
        if nums:
            sorted_week_keys.append((int(nums[0]), k))
        else:
            sorted_week_keys.append((999, k))
    sorted_week_keys.sort(key=lambda x: x[0])

    week_items = []
    if sorted_week_keys:
        for _, wk in sorted_week_keys[:4]:
            week_items.append(nested_plan[wk])
    else:
        week_items = list(nested_plan.values())[:4]

    start_sem_num = (month_number - 1) * 4 + 1

    for idx in range(1, 5):
        sem_data = week_items[idx - 1] if idx - 1 < len(week_items) and isinstance(week_items[idx - 1], dict) else {}
        sem_curr_num = start_sem_num + idx - 1

        # 1. Copiar primero todos los pares literales primitivos
        for k, v in sem_data.items():
            if not isinstance(v, (dict, list)):
                flat[str(k)] = str(v).strip()

        # 2. Extraer o normalizar Tema-Subtemas
        tema_val = None
        for k, v in sem_data.items():
            if isinstance(v, str) and ("tema" in k.lower() or "subtema" in k.lower()):
                tema_val = v.strip()
                break
        if not tema_val:
            tema_val = flat.get(f"Tema-Subtemas{idx}", f"Unidad Temática Semana {sem_curr_num}")
        flat[f"Tema-Subtemas{idx}"] = tema_val

        # 3. Extraer o normalizar Resultado de Aprendizaje
        ra_val = None
        for k, v in sem_data.items():
            if isinstance(v, str) and ("resultado" in k.lower() or "aprendizaje" in k.lower()):
                ra_val = v.strip()
                break
        if not ra_val:
            ra_val = flat.get(f"Resultados_aprendizaje{idx}", f"Aplica los conceptos y técnicas de la semana {sem_curr_num} en la resolución de problemas prácticos.")
        flat[f"Resultados_aprendizaje{idx}"] = ra_val

        # 4. Estrategias Metodológicas (Metodo{idx}.1 a Metodo{idx}.5)
        found_methods = []
        for k, v in sem_data.items():
            if isinstance(v, list) and ("metodo" in k.lower() or "estrategia" in k.lower()):
                found_methods.extend([str(item).strip() for item in v if item])
            elif isinstance(v, str) and ("metodo" in k.lower() or "método" in k.lower() or "estrategia" in k.lower()):
                found_methods.append(v.strip())
        for m_idx in range(1, 6):
            target_key = f"Metodo{idx}.{m_idx}"
            if target_key not in flat or not flat[target_key]:
                if m_idx - 1 < len(found_methods) and found_methods[m_idx - 1]:
                    flat[target_key] = found_methods[m_idx - 1]
                else:
                    cat_idx = (sem_curr_num * 5 + m_idx) % len(official_strategies) if official_strategies else 0
                    flat[target_key] = official_strategies[cat_idx] if official_strategies else "Clase expositiva"

        # 5. Habilidades Blandas (Habilidad{idx}.1 a Habilidad{idx}.3)
        found_skills = []
        for k, v in sem_data.items():
            if isinstance(v, list) and ("habilidad" in k.lower() or "skill" in k.lower()):
                found_skills.extend([str(item).strip() for item in v if item])
            elif isinstance(v, str) and "habilidad" in k.lower():
                found_skills.append(v.strip())
        for h_idx in range(1, 4):
            target_key = f"Habilidad{idx}.{h_idx}"
            if target_key not in flat or not flat[target_key]:
                if h_idx - 1 < len(found_skills) and found_skills[h_idx - 1]:
                    flat[target_key] = found_skills[h_idx - 1]
                else:
                    cat_idx = (sem_curr_num * 3 + h_idx) % len(official_skills) if official_skills else 0
                    flat[target_key] = official_skills[cat_idx] if official_skills else "Responsabilidad"

        # 6. Actividades Pedagógicas (Inicio, Desarrollo, Final, Autónoma)
        act_dict: Dict[str, str] = {}
        for k, v in sem_data.items():
            if isinstance(v, dict):
                for sub_k, sub_v in v.items():
                    act_dict[f"{k}_{sub_k}".lower()] = str(sub_v).strip()
                    act_dict[sub_k.lower()] = str(sub_v).strip()
            elif isinstance(v, str):
                act_dict[k.lower()] = v.strip()

        # a) Actividad de Inicio
        act_ini_val = None
        for k, v in act_dict.items():
            if any(term in k for term in ["act_ini", "act_inicio", "inicio", "apertura", "activacion"]):
                nums = re.findall(r"\d+", k)
                if not nums or int(nums[-1]) in [idx, sem_curr_num]:
                    if v and v.strip():
                        act_ini_val = v.strip()
                        break
        if not act_ini_val or not act_ini_val.strip():
            raw_f = flat.get(f"Act_ini{idx}", "")
            act_ini_val = raw_f.strip() if raw_f else ""
        if not act_ini_val or not act_ini_val.strip():
            act_ini_val = f"Presentación motivacional y activación de saberes previos sobre {tema_val} (15 minutos)."
        flat[f"Act_ini{idx}"] = act_ini_val.strip()

        # b) Actividad de Desarrollo
        act_des_val = None
        for k, v in act_dict.items():
            if any(term in k for term in ["act_des", "act_desarrollo", "desarrollo", "trabajo_practico", "taller", "laboratorio"]):
                nums = re.findall(r"\d+", k)
                if not nums or int(nums[-1]) in [idx, sem_curr_num]:
                    if v and v.strip():
                        act_des_val = v.strip()
                        break
        if not act_des_val or not act_des_val.strip():
            raw_f = flat.get(f"Act_des{idx}", "")
            act_des_val = raw_f.strip() if raw_f else ""
        if not act_des_val or not act_des_val.strip():
            act_des_val = f"Exposición dialogada de los fundamentos y resolución guiada de ejercicios/práctica sobre {tema_val} (150 minutos)."
        flat[f"Act_des{idx}"] = act_des_val.strip()

        # c) Actividad Final
        act_fin_val = None
        for k, v in act_dict.items():
            if any(term in k for term in ["act_fin", "act_cierre", "cierre", "final", "sintesis", "evaluacion"]):
                nums = re.findall(r"\d+", k)
                if not nums or int(nums[-1]) in [idx, sem_curr_num]:
                    if v and v.strip():
                        act_fin_val = v.strip()
                        break
        if not act_fin_val or not act_fin_val.strip():
            raw_f = flat.get(f"Act_fin{idx}", "")
            act_fin_val = raw_f.strip() if raw_f else ""
        if not act_fin_val or not act_fin_val.strip():
            act_fin_val = f"Evaluación formativa, retroalimentación grupal y síntesis de los conceptos clave sobre {tema_val} (30 minutos)."
        flat[f"Act_fin{idx}"] = act_fin_val.strip()

        # d) Actividad Autónoma
        act_aut_val = None
        for k, v in act_dict.items():
            if any(term in k for term in ["act_aut", "act_autonoma", "autonoma", "independiente", "tarea"]):
                nums = re.findall(r"\d+", k)
                if not nums or int(nums[-1]) in [idx, sem_curr_num]:
                    if v and v.strip():
                        act_aut_val = v.strip()
                        break
        if not act_aut_val or not act_aut_val.strip():
            raw_f = flat.get(f"Act_aut{idx}", "")
            act_aut_val = raw_f.strip() if raw_f else ""
        if not act_aut_val or not act_aut_val.strip():
            act_aut_val = f"Lectura comprensiva, resolución de problemas prácticos y elaboración de un organizador gráfico sobre {tema_val}."
        flat[f"Act_aut{idx}"] = act_aut_val.strip()

    return flat


def generate_single_month_ai(
    api_key: str,
    pea_content: str,
    month_number: int,
    asignatura: str = "Sistemas Digitales",
    complexity: str = "Intermedio (Aplicar y Analizar)",
    methodology: str = "Aprendizaje Basado en Problemas / Prácticas de Laboratorio",
    modality: str = "Presencial",
    special_instructions: str = "",
    model_name: str = DEFAULT_MODEL,
    provider: str = "Google Gemini"
) -> Dict[str, str]:
    """Genera la planificación correspondiente a un mes específico (4 semanas)."""
    if not api_key or not api_key.strip():
        raise ValueError(f"Debe ingresar una API Key válida para el proveedor {provider}.")

    clean_key = api_key.strip()

    strategies = get_strategies_list()
    skills = get_soft_skills_list()
    strat_str = ", ".join(strategies) if strategies else "Clase expositiva, Prácticas de laboratorio, Aprendizaje colaborativo, Simulación, Taller"
    skills_str = ", ".join(skills) if skills else "Pensamiento crítico, Trabajo en equipo, Creatividad, Comunicación, Análisis"

    start_w = (month_number - 1) * 4 + 1
    w2 = start_w + 1
    w3 = start_w + 2
    w4 = start_w + 3

    # Recorte prudente del PEA si es muy extenso, para no saturar tokens por minuto
    content_to_send = pea_content
    if len(pea_content) > 30000:
        # Si tiene más de 30KB, buscar si hay secciones por semana o enviar los primeros 25KB
        content_to_send = pea_content[:25000] + "\n\n...[Contenido curricular complementario]..."

    prompt = PROMPT_TEMPLATE_MONTH.format(
        pea_content=content_to_send,
        month_number=month_number,
        start_week=start_w,
        end_week=w4,
        w2=w2,
        w3=w3,
        w4=w4,
        asignatura=asignatura,
        complexity=complexity,
        methodology=methodology,
        modality=modality,
        special_instructions=special_instructions if special_instructions else "Planificación semestral rigurosa acorde al PEA",
        strategies_catalog=strat_str,
        skills_catalog=skills_str
    )

    # Si se usa un proveedor distinto a Google Gemini (Groq, OpenRouter, OpenAI, Anthropic)
    if provider != "Google Gemini":
        try:
            raw_text = call_provider_api(
                provider=provider,
                api_key=clean_key,
                model_name=model_name,
                system_prompt=SYSTEM_INSTRUCTION_SEMESTRE,
                user_prompt=prompt
            )
            if not raw_text:
                raise ValueError(f"La respuesta de {provider} vino vacía.")
            nested_dict = clean_json_response(raw_text)
            flat_dict = flatten_monthly_plan(nested_dict, month_number=month_number)
            return flat_dict
        except Exception as e_prov:
            raise RuntimeError(f"Error al generar Mes {month_number} con {provider} ({model_name}): {e_prov}")

    # Para Google Gemini: bucle de modelos a intentar con respaldo automático
    raw_models = [model_name] + [m for m in VERIFIED_FREE_MODELS if m != model_name]
    models_to_try = [m for m in raw_models if m not in DEPRECATED_OR_RESTRICTED_MODELS]

    attempt_errors = []

    for current_model in models_to_try:
        try:
            raw_text = ""
            if GENAI_SDK == "google-genai":
                from google import genai
                from google.genai import types
                client = genai.Client(api_key=clean_key)
                response = client.models.generate_content(
                    model=current_model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_INSTRUCTION_SEMESTRE,
                        response_mime_type="application/json",
                        temperature=0.3,
                    )
                )
                raw_text = response.text
            elif GENAI_SDK == "legacy":
                import google.generativeai as legacy_genai
                legacy_genai.configure(api_key=clean_key)
                model = legacy_genai.GenerativeModel(
                    model_name=current_model,
                    system_instruction=SYSTEM_INSTRUCTION_SEMESTRE,
                    generation_config={
                        "response_mime_type": "application/json",
                        "temperature": 0.3,
                    }
                )
                response = model.generate_content(prompt)
                raw_text = response.text

            if not raw_text:
                raise ValueError(f"La respuesta del modelo '{current_model}' vino vacía.")

            nested_dict = clean_json_response(raw_text)
            flat_dict = flatten_monthly_plan(nested_dict, month_number=month_number)
            return flat_dict

        except Exception as e:
            attempt_errors.append(f"[{current_model}: {e}]")
            continue

    detailed_errors = " -> ".join(attempt_errors)
    raise RuntimeError(f"Error al generar Mes {month_number} con Gemini. Intentos realizados:\n{detailed_errors}")


def generate_full_semester_ai(
    api_key: str,
    pea_content: str,
    calendar_dates: Dict[int, List[Dict[str, str]]],
    asignatura: str = "Sistemas Digitales",
    complexity: str = "Intermedio (Aplicar y Analizar)",
    methodology: str = "Aprendizaje Basado en Problemas / Prácticas de Laboratorio",
    modality: str = "Presencial",
    special_instructions: str = "",
    model_name: str = DEFAULT_MODEL,
    provider: str = "Google Gemini",
    progress_callback: Optional[Callable[[int, str], None]] = None
) -> Dict[int, Dict[str, Any]]:
    """
    Genera secuencialmente los 4 meses del semestre (16 semanas en total),
    inyectando las fechas calculadas y reportando progreso.
    Soporta múltiples proveedores de IA (Gemini, Groq, OpenRouter, OpenAI, Anthropic).
    """
    all_months_data = {}

    for m in [1, 2, 3, 4]:
        if progress_callback:
            start_w = (m - 1) * 4 + 1
            progress_callback(m, f"Generando Mes {m} (Semanas {start_w} a {start_w + 3}) con {provider}...")

        month_flat = generate_single_month_ai(
            api_key=api_key,
            pea_content=pea_content,
            month_number=m,
            asignatura=asignatura,
            complexity=complexity,
            methodology=methodology,
            modality=modality,
            special_instructions=special_instructions,
            model_name=model_name,
            provider=provider
        )

        m_dates = calendar_dates.get(m, [])
        for idx in range(4):
            sem_idx = idx + 1
            if idx < len(m_dates):
                month_flat[f"fecha_ini{sem_idx}"] = m_dates[idx].get("ini", "")
                month_flat[f"fecha_fin{sem_idx}"] = m_dates[idx].get("fin", "")

        all_months_data[m] = month_flat

    return all_months_data


def generate_plan_mensual_ai(
    api_key: str,
    unit_content: str,
    asignatura: str = "Sistemas Digitales",
    complexity: str = "Intermedio (Aplicar y Analizar)",
    methodology: str = "Aprendizaje Basado en Problemas / Aula Invertida",
    modality: str = "Presencial",
    special_instructions: str = "",
    model_name: str = DEFAULT_MODEL,
    provider: str = "Google Gemini"
) -> Dict[str, str]:
    """Compatibilidad para generar un único mes individual."""
    return generate_single_month_ai(
        api_key=api_key,
        pea_content=unit_content,
        month_number=1,
        asignatura=asignatura,
        complexity=complexity,
        methodology=methodology,
        modality=modality,
        special_instructions=special_instructions,
        model_name=model_name,
        provider=provider
    )
