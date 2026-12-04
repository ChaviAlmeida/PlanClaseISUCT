"""
Módulo de integración con la API de Google Gemini para la generación semestral (16 semanas / 4 meses).
Conecta con los catálogos oficiales institucionales y genera progresivamente cada mes
con 5 estrategias y 3 habilidades blandas oficiales por semana.
"""

import json
import re
import time
import unicodedata
from urllib.parse import quote
from typing import Dict, Any, Optional, List, Callable, Tuple
import requests
from catalog_service import get_strategies_list, get_soft_skills_list

# Catálogo de Proveedores de IA soportados
AI_PROVIDERS = {
    "Google Gemini": {
        "default_model": "gemini-3.5-flash-lite",
        "models": [
            "gemini-3.5-flash-lite",
            "gemini-3.1-flash-lite",
            "gemini-3.6-flash",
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

DEFAULT_MODEL = AI_PROVIDERS["Google Gemini"]["default_model"]
FREE_MODEL_PREFERENCES = {
    "Google Gemini": tuple(AI_PROVIDERS["Google Gemini"]["models"]),
    "Groq Cloud": ("llama-3.3-70b-versatile", "llama-3.1-8b-instant"),
}
AUTO_PROVIDERS = {*FREE_MODEL_PREFERENCES, "OpenRouter"}
OPENROUTER_MAX_MODELS = 3
GEMINI_MODELS_URL = "https://generativelanguage.googleapis.com/v1beta/models"


class IncompleteModelResponse(ValueError):
    """La API respondió, pero el contenido no permite completar el bloque."""


class TruncatedModelResponse(IncompleteModelResponse):
    """La salida llegó al límite de tokens del modelo."""


class ProviderError(RuntimeError):
    def __init__(self, status, message, retry_after=None, shared=False):
        super().__init__(message)
        self.status = status
        self.retry_after = retry_after
        self.shared = shared


def check_provider_response(response, provider: str) -> dict:
    try:
        data = response.json()
    except ValueError:
        data = {}
    if not isinstance(data, dict):
        data = {}
    error = data.get("error") or {}
    if response.ok and not error and data:
        return data
    if response.ok and not data:
        raise IncompleteModelResponse("La API devolvió una respuesta vacía o fuera del formato JSON.")
    if not isinstance(error, dict):
        error = {"message": str(error)}
    metadata = error.get("metadata") or {}
    limit_source = metadata.get("limit_source", "")
    shared = isinstance(limit_source, str) and limit_source.startswith("openrouter_free_tier")
    try:
        headers = metadata.get("headers") or {}
        retry_after = float(response.headers.get("Retry-After") or headers.get("Retry-After") or headers.get("retry-after", ""))
    except (TypeError, ValueError):
        retry_after = None
    if retry_after is None:
        for detail in error.get("details") or []:
            delay = detail.get("retryDelay", "")
            if isinstance(delay, str) and re.fullmatch(r"\d+(?:\.\d+)?s", delay):
                retry_after = float(delay[:-1])
                break
    status = error.get("code") if response.ok else response.status_code
    if not isinstance(status, int):
        status = response.status_code
    message = error.get("message") or response.reason or "Error de API"
    raise ProviderError(status, f"{provider} ({status}): {message}", retry_after, shared)


def get_automatic_models(provider: str, api_key: str) -> List[str]:
    """Consulta el catálogo del proveedor y devuelve candidatos del nivel gratuito."""
    if provider == "Google Gemini":
        available = set()
        params = {"pageSize": 1000}
        while True:
            response = requests.get(
                GEMINI_MODELS_URL, params=params,
                headers={"x-goog-api-key": api_key.strip()}, timeout=(4, 10),
            )
            data = check_provider_response(response, provider)
            available.update(
                item["name"].removeprefix("models/") for item in data.get("models", [])
                if "generateContent" in item.get("supportedGenerationMethods", [])
            )
            next_page = data.get("nextPageToken")
            if not next_page or next_page == params.get("pageToken"):
                break
            params["pageToken"] = next_page
    elif provider in {"OpenRouter", "Groq Cloud"}:
        endpoint = (
            "https://openrouter.ai/api/v1/models"
            if provider == "OpenRouter" else "https://api.groq.com/openai/v1/models"
        )
        response = requests.get(
            endpoint, headers={"Authorization": f"Bearer {api_key.strip()}"}, timeout=15,
        )
        data = check_provider_response(response, provider)
        if provider == "OpenRouter":
            candidates = []
            for item in data.get("data", []):
                model = item.get("id", "")
                price = item.get("pricing") or {}
                parameters = item.get("supported_parameters") or []
                architecture = item.get("architecture") or {}
                if (
                    model.endswith(":free")
                    and all(str(price.get(key)) in {"0", "0.0"} for key in ("prompt", "completion"))
                    and "response_format" in parameters
                    and "text" in (architecture.get("output_modalities") or ["text"])
                ):
                    candidates.append(item)
            # A partir de un contexto suficiente, evita priorizar modelos por su ventana máxima.
            candidates.sort(key=lambda item: (
                (item.get("context_length") or 0) < 24000,
                "reasoning" in (item.get("supported_parameters") or []),
                bool(re.search(r"(?:preview|experimental|(?:^|[-/])vl(?:[-:]|$))", item["id"])),
                -min(item.get("context_length") or 0, 24000),
                item["id"],
            ))
            return [item["id"] for item in candidates[:OPENROUTER_MAX_MODELS]]
        available = {item["id"] for item in data.get("data", []) if item.get("active", True)}
    else:
        return []
    return [model for model in FREE_MODEL_PREFERENCES[provider] if model in available]


def provider_error_details(exc):
    status = getattr(exc, "status", None)
    if not isinstance(status, int):
        status = getattr(exc, "status_code", None) or getattr(exc, "code", None)
    message = str(exc).casefold()
    if status is None:
        match = re.search(r"\b(400|401|402|403|404|429|500|502|503|504)\b", message)
        status = int(match.group(1)) if match else None
    if callable(status):
        status = None
    retry_after = getattr(exc, "retry_after", None)
    if retry_after is None:
        match = re.search(r"(?:retrydelay['\"]?\s*:\s*['\"]|retry in\s+)([\d.]+)s", message)
        if match:
            retry_after = float(match.group(1))
    shared = getattr(exc, "shared", False) or any(
        marker in message for marker in (
            "openrouter_free_tier", "free-models-per-day", "free-models-per-min",
            "spend cap", "project spend", "daily free model", "free model daily",
        )
    )
    return status, retry_after, shared


def describe_model_error(exc, status) -> str:
    if isinstance(exc, requests.exceptions.ConnectTimeout):
        return "tiempo agotado al abrir la conexión"
    if isinstance(exc, requests.exceptions.ReadTimeout):
        return "el modelo no respondió a tiempo"
    if isinstance(exc, requests.exceptions.SSLError):
        return "error de certificado TLS"
    if isinstance(exc, requests.exceptions.ConnectionError):
        return "fallo de red al conectar con el proveedor"
    if isinstance(exc, IncompleteModelResponse):
        return str(exc)
    if status == 429:
        return "HTTP 429: cuota o capacidad del modelo agotada"
    if status == 404:
        return "HTTP 404: modelo no disponible para esta clave"
    if status == 503:
        return "HTTP 503: modelo temporalmente saturado"
    if status:
        return f"HTTP {status}: {str(exc)[:160]}"
    return f"respuesta no procesable ({type(exc).__name__})"


class ModelAvailability:
    """Conserva disponibilidad y último modelo válido por proveedor y clave."""
    def __init__(self):
        self.unavailable = set()
        self.retry_at = {}
        self.provider_retry_at = 0.0
        self.preferred = ""

    def ready(self, models):
        now = time.monotonic()
        if self.provider_retry_at > now:
            return []
        return [model for model in models if model not in self.unavailable and self.retry_at.get(model, 0) <= now]

    def failed(self, model, status, wait):
        if status == 404:
            self.unavailable.add(model)
        elif status in {429, 502, 503, 504}:
            delay = max(wait or 0, 60 if status == 429 else 30)
            self.retry_at[model] = time.monotonic() + delay


class ModelRouter:
    """Conserva el modelo activo y las cuotas detectadas durante un semestre."""
    def __init__(self, provider, api_key, models, availability=None):
        self.provider = provider
        self.api_key = api_key
        self.models = list(dict.fromkeys(models))
        self.active = self.models[0] if self.models else ""
        self.exhausted = set()
        self.availability = availability if availability is not None else ModelAvailability()

    def request(self, system, prompt, validate, *, notify=None, split_on_truncation=False, probe=False):
        errors = []
        order = list(dict.fromkeys([self.active, *self.models]))
        ready = self.availability.ready(order)
        for index, model in enumerate(ready):
            if not model or model in self.exhausted:
                continue
            retried_rate_limit = False
            for _ in range(2):
                try:
                    if notify:
                        notify(model)
                    options = {"probe": probe} if self.provider in {"OpenRouter", "Google Gemini"} else {}
                    raw = call_provider_api(self.provider, self.api_key, model, system, prompt, **options)
                except Exception as exc:
                    status, wait, shared = provider_error_details(exc)
                    if isinstance(exc, TruncatedModelResponse):
                        if split_on_truncation:
                            self.active = model
                            raise
                    if status in {401, 402, 403}:
                        raise RuntimeError(f"{self.provider}: revisa la clave, el permiso o el saldo de la cuenta.") from exc
                    if isinstance(exc, (requests.exceptions.ConnectTimeout, requests.exceptions.ConnectionError)):
                        raise RuntimeError(f"{self.provider}: {describe_model_error(exc, status)}.") from exc
                    can_retry = shared or not any(option not in self.exhausted for option in ready[index + 1:])
                    if status == 429 and can_retry and not retried_rate_limit and wait is not None and 0 <= wait <= 8:
                        retried_rate_limit = True
                        time.sleep(wait)
                        continue
                    if status == 429 and shared:
                        self.availability.provider_retry_at = time.monotonic() + max(wait or 0, 30)
                        raise RuntimeError(f"{self.provider}: se alcanzó un límite compartido. Puedes reanudar cuando se restablezca.") from exc
                    self.availability.failed(model, status, wait)
                    if status in {404, 429, 502, 503, 504} or isinstance(exc, requests.exceptions.ReadTimeout):
                        self.exhausted.add(model)
                    errors.append(f"{model}: {describe_model_error(exc, status)}")
                    break
                try:
                    result = validate(clean_json_response(raw))
                except (ValueError, TypeError, AttributeError) as exc:
                    errors.append(f"{model}: {exc}")
                    break
                self.active = model
                self.availability.preferred = model
                return result, model
        details = "; ".join(errors) or "No hay un modelo activo. Espera a que se recupere la cuota o selecciona otro proveedor."
        raise RuntimeError(details)


def test_provider_connection(provider: str, api_key: str, model_name: str,
                             availability: Optional[ModelAvailability] = None) -> Tuple[bool, str]:
    """Comprueba el modelo exacto con el formato JSON que usa PlanClase."""
    def validate_probe(data):
        if not isinstance(data, dict) or data.get("conexion") != "ok":
            raise ValueError("El modelo no devolvió el JSON esperado.")
        return data

    try:
        ModelRouter(provider, api_key, [model_name], availability).request(
            "Devuelve solo un objeto JSON.",
            'Responde exactamente con {"conexion":"ok"}.',
            validate_probe,
            probe=True,
        )
    except RuntimeError as exc:
        return False, str(exc)
    return True, f"Conexión y salida JSON verificadas con {model_name}."


def call_provider_api(
    provider: str,
    api_key: str,
    model_name: str,
    system_prompt: str,
    user_prompt: str,
    *,
    probe: bool = False,
) -> str:
    """
    Despacha la petición a la API correspondiente según el proveedor seleccionado:
    Google Gemini, Groq Cloud, OpenRouter, OpenAI o Anthropic Claude.
    """
    clean_key = api_key.strip()

    if provider == "Google Gemini":
        name = model_name.removeprefix("models/")
        generation_config = {"responseMimeType": "application/json", "temperature": 0.3}
        if name in FREE_MODEL_PREFERENCES[provider]:
            generation_config["thinkingConfig"] = {"thinkingLevel": "MINIMAL"}
        payload = {
            "systemInstruction": {"parts": [{"text": system_prompt}]},
            "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
            "generationConfig": generation_config,
        }
        response = requests.post(
            f"{GEMINI_MODELS_URL}/{quote(name, safe='')}:generateContent",
            headers={"x-goog-api-key": clean_key},
            json=payload, timeout=(4, 12 if probe else 45),
        )
        data = check_provider_response(response, provider)
        candidates = data.get("candidates") or []
        candidate = candidates[0] if candidates else {}
        if candidate.get("finishReason") == "MAX_TOKENS":
            raise TruncatedModelResponse("Gemini informó que el modelo alcanzó su límite de salida.")
        parts = (candidate.get("content") or {}).get("parts") or []
        content = "".join(part.get("text", "") for part in parts if not part.get("thought"))
        if not content.strip():
            raise IncompleteModelResponse("El modelo respondió sin texto utilizable.")
        return content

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
        if provider == "OpenRouter":
            payload["provider"] = {"require_parameters": True}

        timeout = (4, 15 if probe else 40) if provider == "OpenRouter" else 120
        resp = requests.post(endpoint, headers=headers, json=payload, timeout=timeout)
        data = check_provider_response(resp, provider)
        choices = data.get("choices") or []
        choice = choices[0] if choices else {}
        if choice.get("finish_reason") == "length":
            raise TruncatedModelResponse("OpenRouter informó que el modelo alcanzó su límite de salida.")
        content = (choice.get("message") or {}).get("content")
        if not isinstance(content, str) or not content.strip():
            raise IncompleteModelResponse("El modelo respondió sin texto utilizable.")
        return content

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
        data = check_provider_response(resp, provider)
        content_blocks = data.get("content", [])
        text_parts = [b.get("text", "") for b in content_blocks if b.get("type") == "text"]
        return "".join(text_parts)

    else:
        raise ValueError(f"Proveedor de IA no reconocido: {provider}")


SYSTEM_INSTRUCTION_SEMESTRE = """
Eres especialista en planificación curricular. Usa el PEA como fuente de datos.
Conserva los temas y resultados de aprendizaje de la semana según el documento.
Si el PEA no asigna semanas explícitas, distribuye sus contenidos en el semestre
siguiendo el orden de las unidades. Omite valores institucionales, bibliografía
y ejemplos ajenos a los contenidos de la asignatura.

Para cada semana formula actividades concretas de inicio, desarrollo, cierre y
trabajo autónomo. Indica qué hará el estudiante y qué evidencia producirá.
Describe cada actividad en una o dos frases concretas.
Respeta la modalidad y el resultado de aprendizaje. En referencias_pea, copia
una frase breve del PEA para el tema y otra para el resultado (al menos dos palabras).
Redacta cada consigna con naturalidad y menciona los conceptos técnicos de la
semana que el estudiante usará en esa actividad. No añadas citas por actividad.
Selecciona cinco estrategias y tres habilidades de los catálogos indicados.
Devuelve exclusivamente el objeto JSON solicitado. Si falta información
curricular para una semana, devuelve sus campos curriculares vacíos.
"""

ACTIVITY_FIELDS = ("Act_ini", "Act_des", "Act_fin", "Act_aut")

CURRICULAR_WEEK = re.compile(
    r"^\s*(?:#{1,6}\s*)?(?:\|\s*)?(?:semana\s+(0?[1-9]|1[0-6])(?=[\s:|.\-–—]|$)"
    r"|(0?[1-9]|1[0-6])\s*(?=\|))",
    re.IGNORECASE | re.MULTILINE,
)
CURRICULAR_UNIT = re.compile(
    r"^\s*(?:#{1,6}\s*)?(?:\|\s*)?unidad\s+(?:[IVXLCDM]+|\d+)(?=\W|$)",
    re.IGNORECASE | re.MULTILINE,
)
END_CURRICULUM = re.compile(
    r"^[ \t]*(?:#{1,6}[ \t]*)?estrategias metodol[oó]gicas[ \t]*$",
    re.IGNORECASE | re.MULTILINE,
)


def extract_week_sources(pea_content: str) -> Dict[int, str]:
    """Identifica semanas explícitas o filas numeradas dentro de unidades."""
    units = list(CURRICULAR_UNIT.finditer(pea_content))
    if units:
        # Descarta menciones semanales de valores y de otras secciones iniciales.
        content = pea_content[units[0].start():]
    elif re.search(r"valores institucionales", pea_content, re.IGNORECASE):
        return {}
    else:
        content = pea_content

    markers = list(CURRICULAR_WEEK.finditer(content))
    numbers = [int(marker.group(1) or marker.group(2)) for marker in markers]
    # Las repeticiones o el desorden impiden asignar bloques con confianza.
    if len(numbers) < 2 or numbers != list(range(numbers[0], numbers[-1] + 1)):
        return {}

    sources = {}
    for idx, marker in enumerate(markers):
        end = markers[idx + 1].start() if idx + 1 < len(markers) else len(content)
        next_unit = CURRICULAR_UNIT.search(content, marker.end(), end)
        if next_unit:
            end = next_unit.start()
        sources[numbers[idx]] = content[marker.start():end].strip()
    return sources


def extract_unit_sources(curriculum: str) -> Dict[int, str]:
    """Usa unidades completas si el PDF separó el número de semana de su fila."""
    units = list(CURRICULAR_UNIT.finditer(curriculum))
    if len(units) < 2:
        return {}
    markers = re.compile(r"^[ \t]*(?:\|[ \t]*(\d{1,2})(?=[ \t|])|(\d{1,2})(?=[ \t]{2,}[^\W\d_]))", re.MULTILINE)
    sources = {}
    for index, unit in enumerate(units):
        end = units[index + 1].start() if index + 1 < len(units) else len(curriculum)
        block = curriculum[unit.start():end].strip()
        before = len(sources)
        for match in markers.finditer(block):
            number = int(match.group(1) or match.group(2))
            if 1 <= number <= 16 and number == len(sources) + 1:
                sources[number] = block
        if len(sources) == before:
            return {}
    return sources if len(sources) == 16 else {}


def compact_curriculum(content: str) -> str:
    """Suprime separadores visuales de tablas sin quitar contenido curricular."""
    lines = []
    for line in content.splitlines():
        line = " ".join(line.split())
        if line and any(char.isalnum() for char in line):
            lines.append(line)
    return "\n".join(lines)


def week_fields(slot: int) -> List[str]:
    return [
        f"Tema-Subtemas{slot}",
        f"Resultados_aprendizaje{slot}",
        *[f"Metodo{slot}.{index}" for index in range(1, 6)],
        *[f"Habilidad{slot}.{index}" for index in range(1, 4)],
        *[f"{activity}{slot}" for activity in ACTIVITY_FIELDS],
    ]


def normalize_source(value: str) -> str:
    folded = unicodedata.normalize("NFKD", value.casefold())
    plain = "".join(char for char in folded if not unicodedata.combining(char))
    return " " + " ".join(re.findall(r"[^\W_]+", plain)) + " "


def curricular_fields(slot: int) -> Tuple[str, str]:
    return f"Tema-Subtemas{slot}", f"Resultados_aprendizaje{slot}"


def validate_week(week: Any, slot: int, source: str, other_curriculum: str = "",
                  authoritative: Optional[Dict[str, str]] = None) -> Tuple[Dict[str, str], List[str]]:
    """Comprueba campos y referencias antes de pasar los datos a Excel."""
    if not isinstance(week, dict):
        return {}, ["bloque semanal ausente"]
    values = {
        key: value.strip()
        for key in week_fields(slot)
        if isinstance(value := week.get(key), str)
        and value.strip()
        and value.strip().casefold() not in {"n/a", "null", "none", "sin información", "-", "—"}
        and not re.search(r"\{\{.*?\}\}", value)
    }
    issues = [key for key in week_fields(slot) if key not in values]
    references = week.get("referencias_pea")
    if not isinstance(references, dict):
        references = {}
    normalized_source = normalize_source(source)
    source_words = set(normalized_source.split())
    curricular_keys = curricular_fields(slot)
    anchors = {}
    for key in curricular_keys:
        if key not in values:
            continue
        reference = references.get(key)
        phrase = normalize_source(reference) if isinstance(reference, str) else ""
        authored = normalize_source(values[key])
        if len(phrase.split()) >= 2 and phrase in normalized_source:
            anchors[key] = phrase
        elif len(authored.split()) >= 2 and authored in normalized_source:
            anchors[key] = authored
        else:
            issues.append(f"{key}: falta una cita verificable del PEA")
    curriculum_text = " ".join([*anchors.values(), *(values[key] for key in anchors)])
    acronyms = {token.casefold() for token in re.findall(r"\b[A-Z][A-Z0-9]{1,6}\b", source)} - {"pea", "unidad", "semana"}
    generic_words = {
        "actividad", "actividades", "analizar", "analisis", "aprendizaje", "aplicar", "aplica",
        "cierre", "comprender", "concepto", "conceptos", "contenido", "contenidos", "desarrollo",
        "describe", "describir", "ejercicio", "ejercicios", "estudiante", "estudiantes", "evalua",
        "evaluar", "evidencia", "explica", "explicar", "forma", "identifica", "identificar", "inicio",
        "informacion", "informe", "modulo", "objetivo", "parte", "practica", "presentar", "proceso",
        "realiza", "realizar", "resultado", "resultados", "semana", "sobre", "tema", "temas",
        "tiene", "trabaja", "trabajo", "unidad", "usar", "utiliza", "utilizar", "verifica", "verificar",
    }
    technical_words = {
        word for word in (set(normalize_source(curriculum_text).split()) & source_words) - generic_words
        if (len(word) >= 4 and word.isalpha()) or word in acronyms
    }
    activity_keys = [f"{activity}{slot}" for activity in ACTIVITY_FIELDS]
    normalized_other = (
        normalize_source(other_curriculum)
        if other_curriculum and other_curriculum != source and any(references.get(key) for key in activity_keys)
        else ""
    )
    for key in activity_keys:
        if key not in values or (authoritative and key in authoritative):
            continue
        reference = references.get(key)
        phrase = normalize_source(reference) if isinstance(reference, str) else ""
        activity_text = normalize_source(values[key])
        activity_words = set(activity_text.split())
        overlaps = {
            word for word in technical_words
            if word in activity_words or f"{word}s" in activity_words or f"{word}es" in activity_words
            or (word.endswith("s") and word[:-1] in activity_words)
            or (word.endswith("es") and word[:-2] in activity_words)
        }
        if len(phrase.split()) >= 2 and phrase in normalized_other and phrase not in normalized_source:
            issues.append(f"{key}: la cita corresponde a otro bloque del PEA")
        elif not (
            any(anchor in activity_text and technical_words.intersection(anchor.split()) for anchor in anchors.values())
            or len(overlaps) >= 2
            or bool(overlaps & acronyms)
            or any(len(word) >= 7 for word in overlaps)
        ):
            issues.append(f"{key}: incluye en la consigna un concepto técnico del tema o resultado de esta semana")
    return values, issues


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
        raise ValueError("El modelo devolvió un JSON incompleto o inválido.")


def generate_single_month_ai(
    api_key: str,
    pea_content: str,
    month_number: int,
    asignatura: str = "Asignatura del PEA",
    complexity: str = "Intermedio (Aplicar y Analizar)",
    methodology: str = "Aprendizaje Basado en Problemas / Prácticas de Laboratorio",
    modality: str = "Presencial",
    special_instructions: str = "",
    model_name: str = DEFAULT_MODEL,
    provider: str = "Google Gemini",
    router: Optional[ModelRouter] = None,
    completed: Optional[Dict[str, str]] = None,
    on_model: Optional[Callable[[int, str], None]] = None,
    on_week_complete: Optional[Callable[[int, str], None]] = None,
    week_requirements: Optional[Dict[int, Dict[str, str]]] = None,
) -> Dict[str, str]:
    """Genera la planificación correspondiente a un mes específico (4 semanas)."""
    if not api_key or not api_key.strip():
        raise ValueError(f"Debe ingresar una API Key válida para el proveedor {provider}.")

    strategies = get_strategies_list() or [
        "Clase expositiva", "Prácticas de laboratorio", "Aprendizaje colaborativo", "Simulación", "Taller"
    ]
    skills = get_soft_skills_list() or [
        "Pensamiento crítico", "Trabajo en equipo", "Creatividad", "Comunicación", "Análisis"
    ]
    start_week = (month_number - 1) * 4 + 1
    curriculum = pea_content
    first_unit = CURRICULAR_UNIT.search(pea_content)
    if first_unit:
        end = END_CURRICULUM.search(pea_content, first_unit.end())
        if end:
            curriculum = pea_content[first_unit.start():end.start()].strip()
    week_sources = extract_week_sources(curriculum)
    unit_sources = extract_unit_sources(curriculum) if len(week_sources) < 16 else {}
    router = router or ModelRouter(provider, api_key, [model_name])
    requirements = week_requirements or {}
    authored = {}
    structured_sources = {}
    for slot in range(1, 5):
        week = start_week + slot - 1
        row = requirements.get(week)
        if not row:
            continue
        topic_key, result_key = curricular_fields(slot)
        fixed = {topic_key: row["temas"], result_key: row["resultado"]}
        development = [row[key] for key in ("docencia", "practica") if row.get(key)]
        if development:
            if row.get("evidencia"):
                development.append(f"Evidencia del PEA: {row['evidencia']}")
            fixed[f"Act_des{slot}"] = "\n\n".join(development)
        if row.get("autonoma"):
            fixed[f"Act_aut{slot}"] = row["autonoma"]
        authored[slot] = fixed
        structured_sources[week] = "\n".join(f"{key}: {value}" for key, value in row.items())

    def source_for(week: int) -> str:
        return structured_sources.get(week) or week_sources.get(week) or unit_sources.get(week, curriculum)

    def validate_candidate(block, slot: int):
        fixed = authored.get(slot)
        if fixed and isinstance(block, dict):
            block = {**block, **fixed}
        return validate_week(block, slot, source_for(start_week + slot - 1), curriculum, fixed)

    def request_weeks(slots: List[int], feedback: str = "", strict: bool = False,
                      retained: Optional[Dict[str, Any]] = None):
        weeks = [start_week + slot - 1 for slot in slots]
        retained = retained or {}
        schema = {}
        for slot, week in zip(slots, weeks):
            fixed = authored.get(slot, {})
            schema[f"semana_{slot}"] = {
                key: f"Texto de la semana {week}" for key in week_fields(slot)
                if key not in retained and key not in fixed
            }
            if not fixed and "referencias_pea" not in retained:
                schema[f"semana_{slot}"]["referencias_pea"] = {
                    key: "Frase literal del tema o resultado en el PEA"
                    for key in curricular_fields(slot)
                }
        blocks = [
            f"Semana {week} del semestre:\n{compact_curriculum(source_for(week))}"
            for week in weeks if week in structured_sources or week in week_sources
        ]
        pending_sources = {}
        for week in weeks:
            if week not in structured_sources and week not in week_sources:
                pending_sources.setdefault(source_for(week), []).append(week)
        for block, related_weeks in pending_sources.items():
            blocks.append(f"Contenido curricular para las semanas {related_weeks}:\n{compact_curriculum(block)}")
        source = "\n\n".join(blocks)
        confirmed = ""
        if retained:
            topic_and_result = {key: retained[key] for key in curricular_fields(slots[0])}
            confirmed = (
                "Tema y resultado ya verificados. Vincula cada consigna pedida con estos conceptos: "
                + json.dumps(topic_and_result, ensure_ascii=False)
            )
        prompt = f"""
Asignatura: {asignatura}
Mes: {month_number}. Semanas del semestre solicitadas: {weeks}.
Complejidad: {complexity}. Metodología: {methodology}. Modalidad: {modality}.
Instrucciones del docente: {special_instructions or 'Seguir el PEA.'}
Estrategias: {', '.join(strategies)}
Habilidades: {', '.join(skills)}

Usa el bloque específico de cada semana cuando esté disponible. Si recibes el
contenido curricular general, identifica primero la fila o sección de cada semana.
No uses actividades, temas o resultados asignados a otra semana en el PEA.
Si el esquema omite algún campo, se incorporará directamente del PEA.
Las consignas de inicio y cierre deben acompañar las actividades y evidencias indicadas.
<pea>
{source}
</pea>

Devuelve las claves de este esquema con los datos reales:
{json.dumps(schema, ensure_ascii=False, separators=(',', ':'))}

{feedback}
{confirmed}
"""
        def validate_response(response):
            if not isinstance(response, dict):
                raise ValueError("Se esperaba un objeto JSON.")
            if strict:
                slot = slots[0]
                block_key = f"semana_{slot}"
                block = response.get(block_key)
                if retained and isinstance(block, dict):
                    block = {**block, **retained}
                    response = {**response, block_key: block}
                _, issues = validate_candidate(block, slot)
                if issues:
                    raise ValueError(", ".join(issues))
            return response

        return router.request(
            SYSTEM_INSTRUCTION_SEMESTRE, prompt, validate_response,
            notify=(lambda model: on_model(weeks[0], model)) if on_model else None,
            split_on_truncation=len(slots) > 1,
        )

    monthly_data = completed if completed is not None else {}
    pending = [slot for slot in range(1, 5) if not all(key in monthly_data for key in week_fields(slot))]
    if not pending:
        return monthly_data
    repairs = []

    def collect(slots: List[int]) -> None:
        try:
            monthly_plan, used_model = request_weeks(slots)
        except TruncatedModelResponse:
            middle = len(slots) // 2
            collect(slots[:middle])
            collect(slots[middle:])
            return
        except RuntimeError as exc:
            weeks = [start_week + slot - 1 for slot in slots]
            raise RuntimeError(f"Mes {month_number}, semanas {weeks}: {exc}") from exc
        for slot in slots:
            week = start_week + slot - 1
            block = monthly_plan.get(f"semana_{slot}")
            values, issues = validate_candidate(block, slot)
            if issues:
                repairs.append((slot, issues, block, values))
            else:
                monthly_data.update(values)
                if on_week_complete:
                    on_week_complete(week, used_model)

    collect(pending)

    for slot, issues, block, values in repairs:
        week = start_week + slot - 1
        faulty = {issue.split(":", 1)[0] for issue in issues}
        activity_keys = {f"{activity}{slot}" for activity in ACTIVITY_FIELDS}
        retained = {}
        if faulty <= activity_keys:
            retained = {key: value for key, value in values.items() if key not in faulty}
            refs = block.get("referencias_pea")
            retained["referencias_pea"] = {
                key: refs[key] for key in curricular_fields(slot) if isinstance(refs, dict) and key in refs
            }
        try:
            retry, used_model = request_weeks(
                [slot],
                "Corrige los campos observados y devuelve exactamente las claves del esquema: " + ", ".join(issues),
                strict=True,
                retained=retained,
            )
        except RuntimeError as exc:
            raise RuntimeError(f"Semana {week} (mes {month_number}): {exc}") from exc
        values, _ = validate_candidate(retry[f"semana_{slot}"], slot)
        monthly_data.update(values)
        if on_week_complete:
            on_week_complete(week, used_model)
    return monthly_data


def generate_full_semester_ai(
    api_key: str,
    pea_content: str,
    calendar_dates: Dict[int, List[Dict[str, str]]],
    asignatura: str = "Asignatura del PEA",
    complexity: str = "Intermedio (Aplicar y Analizar)",
    methodology: str = "Aprendizaje Basado en Problemas / Prácticas de Laboratorio",
    modality: str = "Presencial",
    special_instructions: str = "",
    model_name: str = DEFAULT_MODEL,
    provider: str = "Google Gemini",
    progress_callback: Optional[Callable[[int, str], None]] = None,
    candidate_models: Optional[List[str]] = None,
    checkpoint: Optional[Dict[int, Dict[str, Any]]] = None,
    model_log: Optional[Dict[int, str]] = None,
    availability: Optional[ModelAvailability] = None,
    week_requirements: Optional[Dict[int, Dict[str, str]]] = None,
) -> Dict[int, Dict[str, Any]]:
    """
    Genera secuencialmente los 4 meses del semestre (16 semanas en total),
    inyectando las fechas calculadas y reportando progreso.
    Soporta múltiples proveedores de IA (Gemini, Groq, OpenRouter, OpenAI, Anthropic).
    """
    all_months_data = checkpoint if checkpoint is not None else {}
    router = ModelRouter(
        provider, api_key, candidate_models if candidate_models is not None else [model_name], availability,
    )

    def report_model(week: int, model: str) -> None:
        if progress_callback:
            month = (week - 1) // 4 + 1
            progress_callback(month, f"Procesando Mes {month} desde la semana {week} con {provider} · {model}.")

    def record_model(week: int, model: str) -> None:
        if model_log is not None:
            model_log[week] = model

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
            provider=provider,
            router=router,
            completed=all_months_data.setdefault(m, {}),
            on_model=report_model,
            on_week_complete=record_model,
            week_requirements=week_requirements,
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
    asignatura: str = "Asignatura del PEA",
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
