"""Extractor IA para ingesta de correos documental.

Usa el SDK `anthropic` con tool use / structured output forzado (tool_choice)
para extraer datos estructurados de un correo con adjuntos.

La API key NUNCA se hardcodea: se lee de la env var ANTHROPIC_API_KEY (en .env local).
El modelo es configurable con ANTHROPIC_MODEL (default: claude-sonnet-4-6).

Módulo: tools/ingesta/ai_extractor.py
"""
from __future__ import annotations

import os
import time
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

from tools.ingesta.normalizers import (
    normalizar_nombre_servicio,
    normalizar_oficio,
)

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

TOOL_NAME = "extraer_datos_correo"
DEFAULT_MODEL = "claude-sonnet-4-6"
MAX_REINTENTOS = 3
BACKOFF_BASE = 2.0  # segundos; cada reintento = BACKOFF_BASE ** intento

# Máximo de caracteres del cuerpo que se manda a la IA (ahorro de tokens)
BODY_MAX_CHARS = 8_000

# ---------------------------------------------------------------------------
# JSON Schema de salida (input_schema para Anthropic tool use)
# Fuente de verdad: design #271 sección 3.
# ---------------------------------------------------------------------------

INPUT_SCHEMA: dict[str, Any] = {
    "type": "object",
    "required": ["nombre_servicio", "nombre_servicio_normalizado", "tipo", "documentos"],
    "properties": {
        "nombre_servicio": {
            "type": "string",
            "description": "Nombre completo del servicio o bien a adquirir.",
        },
        "nombre_servicio_normalizado": {
            "type": "string",
            "description": (
                "Nombre de servicio normalizado: lowercase, sin acentos, "
                "sin stopwords ('servicio de', 'contratación de', etc.)."
            ),
        },
        "numero_oficio_principal": {
            "type": ["string", "null"],
            "description": (
                "Número de oficio PRINCIPAL emitido por OTIN "
                "(ej. 'OFICIO N°267-2026-INEI/OTIN'). "
                "NO incluir INF/EMAIL/CARTA internos. "
                "null si no se encuentra."
            ),
        },
        "oss": {
            "type": "array",
            "items": {"type": "string"},
            "description": "Lista de números de Orden de Servicio detectados.",
        },
        "siaf": {
            "type": ["string", "null"],
            "description": "Número SIAF si aparece. null si no.",
        },
        "proveedor": {
            "type": ["string", "null"],
            "description": "Nombre del proveedor o remitente corporativo. null si no se puede determinar.",
        },
        "fechas": {
            "type": "object",
            "properties": {
                "fecha_documento": {
                    "type": ["string", "null"],
                    "format": "date",
                    "description": "Fecha del documento principal (YYYY-MM-DD). null si no aparece.",
                },
                "fecha_recepcion": {
                    "type": ["string", "null"],
                    "format": "date",
                    "description": "Fecha de recepción indicada en el correo (YYYY-MM-DD). null si no aparece.",
                },
            },
        },
        "tipo": {
            "type": "string",
            "enum": ["BIEN", "SERVICIO"],
            "description": "Clasificación de la adquisición: BIEN (producto físico) o SERVICIO.",
        },
        "documentos": {
            "type": "array",
            "description": "Clasificación de cada adjunto del correo.",
            "items": {
                "type": "object",
                "required": ["nombre", "tipo_clasificado", "confianza"],
                "properties": {
                    "nombre": {
                        "type": "string",
                        "description": "Nombre del archivo adjunto (tal como viene).",
                    },
                    "tipo_clasificado": {
                        "type": "string",
                        "enum": [
                            "TDR", "COTIZACION", "ORDEN_SERVICIO", "CONFORMIDAD",
                            "INFORME", "OFICIO", "CRONOGRAMA", "SIAF", "OTRO",
                        ],
                    },
                    "confianza": {
                        "type": "number",
                        "minimum": 0,
                        "maximum": 1,
                        "description": "Nivel de confianza de la clasificación (0.0–1.0).",
                    },
                },
            },
        },
    },
}

# ---------------------------------------------------------------------------
# Modelo de entrada al extractor
# ---------------------------------------------------------------------------


@dataclass
class ExtractionRequest:
    """Datos de un correo que se pasan al extractor IA."""
    subject: str
    sender_name: str
    sender_email: str
    received_at: datetime
    body_clean: str
    attachment_names: list[str] = field(default_factory=list)
    entry_id: str = ""  # EntryID de Outlook — incluido para logging/tracing
    referencias: str = ""  # datos clave extraídos del cuerpo CRUDO con regex


# ---------------------------------------------------------------------------
# Excepción tipada
# ---------------------------------------------------------------------------


class ExtraccionError(Exception):
    """Lanzada cuando el extractor no puede obtener datos estructurados.

    Incluye el número de intentos realizados y la causa original.
    """
    def __init__(self, mensaje: str, intentos: int = 0, causa: Exception | None = None):
        super().__init__(mensaje)
        self.intentos = intentos
        self.causa = causa


# ---------------------------------------------------------------------------
# Helpers internos
# ---------------------------------------------------------------------------


def _sleep(segundos: float) -> None:
    """Wrapper de time.sleep (reemplazable en tests vía monkeypatch)."""
    time.sleep(segundos)


def _construir_mensajes(req: ExtractionRequest) -> list[dict]:
    """Construye la lista de mensajes para la API de Anthropic.

    El mensaje del sistema indica el rol de extractor documental.
    El mensaje del usuario incluye todos los datos del correo.
    """
    # Truncar cuerpo para no exceder el budget de tokens
    cuerpo = req.body_clean[:BODY_MAX_CHARS]

    # Formatear lista de adjuntos
    adj_str = (
        "\n".join(f"  - {n}" for n in req.attachment_names)
        if req.attachment_names
        else "  (sin adjuntos)"
    )

    recibido_str = (
        req.received_at.strftime("%Y-%m-%d %H:%M")
        if req.received_at
        else "(fecha desconocida)"
    )

    # Sección de referencias detectadas en el cuerpo crudo (pre-limpieza)
    # Solo se incluye si hay datos detectados, para no agregar ruido al prompt.
    referencias_str = ""
    if req.referencias:
        referencias_str = (
            f"\nDATOS DETECTADOS EN EL CUERPO (úsalos como referencia, "
            f"NO inventes otros):\n{req.referencias}\n"
            f"IMPORTANTE: si aparece un OFICIO de INEI/OTIN en los datos "
            f"detectados, usalo como numero_oficio_principal.\n"
        )

    prompt_usuario = (
        f"Asunto: {req.subject}\n"
        f"Remitente: {req.sender_name} <{req.sender_email}>\n"
        f"Recibido: {recibido_str}\n"
        f"\nAdjuntos:\n{adj_str}\n"
        f"{referencias_str}"
        f"\nCuerpo del correo:\n{cuerpo}"
    )

    return [
        {"role": "user", "content": prompt_usuario},
    ]


def _get_model() -> str:
    """Lee el modelo desde env var o usa el default."""
    return os.environ.get("ANTHROPIC_MODEL", DEFAULT_MODEL)


def _parsear_respuesta(response: Any) -> dict[str, Any]:
    """Extrae el bloque tool_use de la respuesta y devuelve su .input.

    Raises:
        ExtraccionError: Si la respuesta no tiene un bloque tool_use.
    """
    for bloque in response.content:
        if getattr(bloque, "type", None) == "tool_use":
            return dict(bloque.input)

    raise ExtraccionError(
        f"La respuesta de la IA no contiene un bloque tool_use. "
        f"stop_reason={getattr(response, 'stop_reason', '?')}",
        intentos=1,
    )


def _aplicar_normalizacion(datos: dict[str, Any]) -> dict[str, Any]:
    """Aplica normalización post-extracción al resultado de la IA.

    - normalizar_oficio sobre numero_oficio_principal → numero_oficio + numero_oficio_raw.
    - normalizar_nombre_servicio sobre nombre_servicio_normalizado (re-normaliza
      por si la IA usó stopwords o acentos).

    No modifica otros campos.
    """
    # Oficio
    oficio_raw = datos.get("numero_oficio_principal")
    datos["numero_oficio_raw"] = oficio_raw
    datos["numero_oficio"] = normalizar_oficio(oficio_raw)

    # Nombre de servicio normalizado (re-normalizar para garantizar determinismo)
    nombre_norm = datos.get("nombre_servicio_normalizado") or datos.get("nombre_servicio", "")
    datos["nombre_servicio_normalizado"] = normalizar_nombre_servicio(nombre_norm)

    return datos


# ---------------------------------------------------------------------------
# Función principal
# ---------------------------------------------------------------------------


def extraer_datos_correo(
    req: ExtractionRequest,
    cliente: Any = None,
) -> dict[str, Any]:
    """Extrae datos estructurados de un correo usando tool use de Anthropic.

    Args:
        req: Datos del correo (subject, sender, body, adjuntos).
        cliente: Instancia del SDK anthropic.Anthropic (inyectable para tests).
                 Si es None, se crea uno con ANTHROPIC_API_KEY del entorno.

    Returns:
        dict con los campos del JSON Schema más numero_oficio y numero_oficio_raw.

    Raises:
        ExtraccionError: Si no se puede obtener una respuesta válida tras
                         MAX_REINTENTOS intentos.
    """
    # Creación lazy del cliente (no importar anthropic al nivel de módulo
    # para que los tests puedan inyectar un stub)
    if cliente is None:
        try:
            import anthropic  # noqa: PLC0415
        except ImportError as e:
            raise ExtraccionError(
                "El SDK 'anthropic' no está instalado. "
                "Instalalo con: pip install anthropic",
                causa=e,
            ) from e
        cliente = anthropic.Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY", ""))

    # Importar las clases de excepción desde el módulo (real o stub)
    import anthropic as ant_mod  # noqa: PLC0415
    APITimeoutError = ant_mod.APITimeoutError
    RateLimitError = ant_mod.RateLimitError
    APIError = ant_mod.APIError

    mensajes = _construir_mensajes(req)
    modelo = _get_model()

    herramienta = {
        "name": TOOL_NAME,
        "description": (
            "Extrae datos estructurados de un correo de adquisiciones públicas del INEI/OTIN. "
            "NO inventés datos: si un campo no está en el correo, devolvé null."
        ),
        "input_schema": INPUT_SCHEMA,
    }

    ultimo_error: Exception | None = None

    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            response = cliente.messages.create(
                model=modelo,
                max_tokens=2048,
                system=(
                    "Sos un asistente de gestión documental de adquisiciones públicas del INEI/OTIN. "
                    "Extraés datos estructurados de correos. "
                    "NO inventás: si un dato no está en el correo, devolvés null. "
                    "El oficio PRINCIPAL es el emitido por OTIN "
                    "(ej. OFICIO N°267-2026-INEI/OTIN); "
                    "los INF/EMAIL/CARTA internos NO son el oficio principal."
                ),
                tools=[herramienta],
                tool_choice={"type": "tool", "name": TOOL_NAME},
                messages=mensajes,
            )

            datos = _parsear_respuesta(response)
            datos = _aplicar_normalizacion(datos)
            return datos

        except (APITimeoutError, RateLimitError) as err:
            # Errores retriables: timeout y rate limit
            ultimo_error = err
            if intento < MAX_REINTENTOS:
                espera = BACKOFF_BASE ** intento
                _sleep(espera)
            continue

        except APIError as err:
            # Errores de API no retriables (auth, bad request, etc.)
            raise ExtraccionError(
                f"Error de API Anthropic: {err}",
                intentos=intento,
                causa=err,
            ) from err

        except ExtraccionError:
            # Re-levantar errores propios sin wrap adicional
            raise

    # Agotados los reintentos
    raise ExtraccionError(
        f"No se pudo extraer datos tras {MAX_REINTENTOS} reintentos. "
        f"Último error: {ultimo_error}",
        intentos=MAX_REINTENTOS,
        causa=ultimo_error,
    )
